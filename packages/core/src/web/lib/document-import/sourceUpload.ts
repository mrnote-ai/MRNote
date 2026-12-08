/*!
 * MR Office - https://mroffice.ai
 * Copyright (C) 2026 MRNote. SPDX-License-Identifier: AGPL-3.0-only
 * Licensed under the GNU AGPL v3 with the additional terms in NOTICE.md.
 */
/**
 * A large file uploaded in parts: a source file becoming a page, made into its
 * page on the server (`app/services/source_imports.py`), or an editor's file
 * (a stored file, or a page's attachment) past what one request body carries.
 *
 * The file is cut into the parts the server asks for and six are sent at a
 * time. Where the server allows it (`direct_parts`) each part goes straight to
 * object storage, to an address signed for that part and its exact length, so
 * no server carries the bytes; otherwise, and for any part that could not go
 * that way, it is a PUT of the upload proxy route on the file host
 * (`lib/private-file-routes.json`). Both write the same upload. A part that
 * fails in transit is sent again; the upload fails only when one part has
 * failed four times, or the server refuses it for a reason a retry cannot
 * change. The import then starts and is followed until its page exists.
 *
 * What a file becomes is the server's decision: an editable page, a
 * read-only preview of its leading part with the original to download, or a
 * page offering the original alone.
 */

import {
  ApiRequestError,
  apiDelete,
  apiFetchRaw,
  apiGet,
  apiPost,
  isApiRequestError,
} from "../api";
import { reportDirectUploadOutcome, type DirectUploadFallback } from "./direct-upload-report";
import { lazyFileReader } from "./lazy-file";
import { desktopLocalFileToken, linkDesktopOriginal } from "../desktop-local-files";
import { FILE_ACCESS_REQUIRED_CODE } from "../file-access-repair";
import { invalidatePageWritable } from "../collab/page-writable";
import { beginTransfer } from "../transfer-store";
import { fetchWithUploadProgress, reportUploadTo } from "../upload-progress-fetch";

/**
 * The largest file sent as one upload request: anything larger goes up in
 * parts, each retried, and straight to object storage where that is open.
 */
export const SINGLE_REQUEST_UPLOAD_MAX_BYTES = 8 * 1024 * 1024;

/** The file kinds the server keeps (and may convert), by its own declaration. */
export interface SourceUploadSession {
  upload_id: string;
  data_item_id: string;
  size_bytes: number;
  part_size: number;
  part_count: number;
  expires_at: string | null;
  /** Whether this page may send the parts straight to object storage. */
  direct_parts?: boolean;
  /** The workspace the upload lives in (its notebook's), named by every
   * later request of the session. */
  workspace_id?: string;
}








function sessionInit(session: Pick<SourceUploadSession, "workspace_id">, init: RequestInit = {}): RequestInit {
  if (!session.workspace_id) return init;
  const headers = new Headers(init.headers);
  headers.set("X-Workspace-ID", session.workspace_id);
  return { ...init, headers };
}

export type SourceImportOutcome = "pdf" | "editable" | "preview" | "original";

export interface SourceImportJob {
  job_id: string;
  upload_id: string | null;
  status: "queued" | "running" | "succeeded" | "failed" | "cancelled";
  /** `streaming_parts`: a deck's page is made from its first slides and the
   * import is still writing its later parts (INTERFACE-deck-parts.md 13.3). */
  phase: "queued" | "reading" | "creating_page" | "streaming_parts" | "done";
  /** While the import still runs: its page exists and opens (a deck held as
   * parts whose later parts are still being written), `page_id` naming it. */
  page_ready?: boolean;
  revision: number;
  page_id: string | null;
  page_type: string | null;
  outcome: SourceImportOutcome | null;
  outcome_reason: "too_large" | "not_convertible" | "unreadable" | `encrypted:${string}` | null;
  title: string | null;
  folder_id: string | null;
  filename: string | null;
  size_bytes: number | null;
  source_kind: string | null;
  /** While a long deck is imported: its first slides, read beside the import
   * and kept for the import preview window (lib/document-import/pptx-first-slides). */
  first_slides?: { kept_slides: number; total_slides: number } | null;
  error: {
    code: string;
    message: string;
    status: number;
    details?: Record<string, unknown> | null;
  } | null;
}

export interface SourceImportProgress {
  /** ``uploading`` while parts are sent, then ``converting`` until the page exists. */
  readonly phase: "uploading" | "converting";
  /** Bytes the server has accepted (uploading). */
  readonly sentBytes: number;
  readonly totalBytes: number;
  /** While converting: the step the server reports for the import
   * (``SourceImportJob.phase``: waiting its turn, reading the file, writing
   * the page). Absent until the server has answered once. */
  readonly serverPhase?: SourceImportJob["phase"];
  /** While converting a long deck: the import's job, once its first slides
   * are kept for the preview window (`GET .../source-imports/{job}/first-slides`). */
  readonly firstSlides?: { readonly jobId: string; readonly keptSlides: number; readonly totalSlides: number };
}

/** A refusal or failure of one source import, with the file it was for. */
export class SourceImportError extends Error {
  readonly code: string;
  readonly status: number;
  readonly details: Record<string, unknown>;
  readonly fileName: string;
  readonly fileSize: number;

  constructor(
    message: string,
    options: {
      code: string;
      status: number;
      details?: Record<string, unknown> | null;
      fileName: string;
      fileSize: number;
      cause?: unknown;
    },
  ) {
    super(message, { cause: options.cause });
    this.name = "SourceImportError";
    this.code = options.code;
    this.status = options.status;
    this.details = options.details ?? {};
    this.fileName = options.fileName;
    this.fileSize = options.fileSize;
  }
}

// Six parts in flight: the file host speaks HTTP/1.1, so each part gets its
// own TCP connection and they really run side by side (browsers open six
// per host). Over the ~90 ms path one connection alone reached ~5 MiB/s.
const PARALLEL_PARTS = 6;
const PART_ATTEMPTS = 4;
const RETRY_DELAYS_MS = [1000, 3000, 9000];

function delay(ms: number, signal?: AbortSignal): Promise<void> {
  return new Promise((resolve, reject) => {
    if (signal?.aborted) {
      reject(signal.reason ?? new DOMException("Aborted", "AbortError"));
      return;
    }
    const timer = window.setTimeout(() => {
      signal?.removeEventListener("abort", onAbort);
      resolve();
    }, ms);
    const onAbort = () => {
      window.clearTimeout(timer);
      reject(signal?.reason ?? new DOMException("Aborted", "AbortError"));
    };
    signal?.addEventListener("abort", onAbort, { once: true });
  });
}

function isAbort(error: unknown): boolean {
  return error instanceof DOMException && error.name === "AbortError";
}

/** Whether sending the same part again can succeed. */
function retryable(error: unknown): boolean {
  if (!isApiRequestError(error)) return true; // the connection itself failed
  // The file host's own session, already reconnected once by the request
  // itself (lib/file-access-repair): asking again only repeats the refusal.
  if (error.code === FILE_ACCESS_REQUIRED_CODE) return false;
  if (error.status === 0 || error.status >= 500) return true;
  return error.status === 408 || error.status === 429;
}

function asImportError(error: unknown, file: SourceFileLike): unknown {
  if (isAbort(error) || error instanceof SourceImportError) return error;
  if (isApiRequestError(error)) {
    return new SourceImportError(error.message, {
      code: error.code || (error.status === 0 ? "network" : "request_failed"),
      status: error.status,
      details: error.details,
      fileName: file.name,
      fileSize: file.size,
      cause: error,
    });
  }
  return new SourceImportError(
    error instanceof Error ? error.message : "Upload failed",
    {
      code: "network",
      status: 0,
      fileName: file.name,
      fileSize: file.size,
      cause: error,
    },
  );
}

/**
 * The bytes of a file the uploader reads part by part. A browser `File` is
 * one; the desktop app hands over files it reads from disk on request.
 */
export interface SourceFileLike {
  readonly name: string;
  readonly size: number;
  readonly type: string;
  readPart(start: number, end: number): Promise<Blob>;
  /** The file itself, when one is behind this: MRNote Classic reads a file
   * on this computer where it is (lib/desktop-local-files). */
  readonly localFile?: File;
}

export function sourceFileFromFile(file: File): SourceFileLike {
  const lazy = lazyFileReader(file);
  return {
    name: file.name,
    size: file.size,
    type: file.type,
    readPart: lazy ?? (async (start, end) => file.slice(start, end)),
    localFile: file,
  };
}

/** MRNote Classic: every part of the upload read by the app's API from the
 * file on this computer. False when there is no such file (or it could not
 * be read): the parts are then sent from the page as anywhere else. */
async function fillPartsFromLocalFile(
  session: SourceUploadSession,
  file: SourceFileLike,
  signal?: AbortSignal,
): Promise<boolean> {
  const token = file.localFile ? await desktopLocalFileToken(file.localFile) : null;
  if (!token) return false;
  try {
    await apiPost(
      `/api/v1/desktop/source-uploads/${encodeURIComponent(session.upload_id)}/from-local`,
      { token },
      sessionInit(session, { signal }),
    );
    return true;
  } catch (error) {
    if (isAbort(error)) throw error;
    return false;
  }
}

/** How many addresses one request asks for, more than are sent at a time. */
const PART_URL_BATCH = PARALLEL_PARTS * 2;
const DIRECT_FAILURES_ALLOWED = 3;
const SIGNATURE_READ_BYTES = 8192;
const DIRECT_UNAVAILABLE_CODE = "direct_upload_unavailable";

/**
 * This browser could not reach object storage at all (a network that blocks
 * it): later uploads of this page do not try again part by part.
 */
let storageUnreachable = false;

export function forgetDirectUploadOutcomeForTests(): void {
  storageUnreachable = false;
}

async function firstBytesBase64(file: SourceFileLike): Promise<string> {
  const blob = await file.readPart(0, Math.min(file.size, SIGNATURE_READ_BYTES));
  let text = "";
  for (const byte of new Uint8Array(await blob.arrayBuffer())) text += String.fromCharCode(byte);
  return btoa(text);
}

/**
 * Sends parts straight to object storage. It answers `false` whenever a part
 * should take the upload route instead, so a blocked or failing road costs one
 * attempt and never the upload; only a refusal of the file itself is thrown.
 */
class DirectParts {
  private readonly urls = new Map<number, string>();
  private asking: Promise<void> | null = null;
  private usable: boolean;
  private sent = 0;
  private proxied = 0;
  private failures = 0;
  /** Why the first part that could have gone straight to storage did not. */
  private fallback: DirectUploadFallback | null = null;

  constructor(
    private readonly session: SourceUploadSession,
    private readonly file: SourceFileLike,
    private readonly signal?: AbortSignal,
  ) {
    this.usable = Boolean(session.direct_parts) && !storageUnreachable;
    if (session.direct_parts && storageUnreachable) this.fallback = "storage_unreachable_earlier";
  }

  private fellBack(reason: DirectUploadFallback): false {
    this.fallback ??= reason;
    return false;
  }

  /** A part this road did not send went through the upload route. */
  noteProxied(): void {
    this.proxied += 1;
  }

  /** Once every part is in: how the road went, where the server offered it. */
  reportOutcome(): void {
    if (!this.session.direct_parts) return;
    reportDirectUploadOutcome({ fallback: this.proxied > 0 ? this.fallback ?? "other" : null, direct: this.sent, proxied: this.proxied });
  }

  private async ask(part: number): Promise<void> {
    const parts: number[] = [];
    const last = Math.min(this.session.part_count, part + PART_URL_BATCH - 1);
    for (let number = part; number <= last; number += 1) {
      if (!this.urls.has(number)) parts.push(number);
    }
    const answer = await apiPost<{ urls: Record<string, string> }>(
      `/api/v1/source-uploads/${encodeURIComponent(this.session.upload_id)}/part-urls`,
      {
        parts,
        ...(parts.includes(1) ? { first_bytes: await firstBytesBase64(this.file) } : {}),
      },
      sessionInit(this.session, { signal: this.signal }),
    );
    for (const [number, url] of Object.entries(answer.urls)) this.urls.set(Number(number), url);
  }

  private async urlFor(part: number): Promise<string | null> {
    while (!this.urls.has(part)) {
      if (!this.asking) {
        this.asking = this.ask(part).finally(() => {
          this.asking = null;
        });
        await this.asking;
        if (!this.urls.has(part)) return null;
      } else {
        // Another part's request may carry this one too; if not, ask next.
        await this.asking.catch(() => undefined);
      }
    }
    return this.urls.get(part) ?? null;
  }

  async send(part: number, body: Blob): Promise<boolean> {
    if (!this.usable) return false;
    let url: string | null;
    try {
      url = await this.urlFor(part);
    } catch (error) {
      if (isAbort(error)) throw error;
      if (isApiRequestError(error) && !retryable(error) && error.code !== DIRECT_UNAVAILABLE_CODE) {
        throw error;
      }
      this.usable = false;
      const code = isApiRequestError(error) ? error.code || String(error.status) : "failed";
      return this.fellBack(`part_urls_${String(code).toLowerCase().replace(/[^a-z0-9_]/g, "_").slice(0, 48)}`);
    }
    if (!url) return this.fellBack("part_urls_missing");
    let reachedStorage = false;
    let status = 0;
    try {
      const response = await fetchWithUploadProgress(url, {
        method: "PUT",
        body,
        signal: this.signal,
        credentials: "omit",
        redirect: "error",
      });
      reachedStorage = true;
      status = response.status;
      if (response.ok) {
        this.sent += 1;
        return true;
      }
    } catch (error) {
      if (isAbort(error)) throw error;
    }
    // An address may have expired; a part sent again asks for a new one.
    this.urls.delete(part);
    this.failures += 1;
    if (this.sent === 0 || this.failures >= DIRECT_FAILURES_ALLOWED) this.usable = false;
    if (this.sent === 0 && !reachedStorage) storageUnreachable = true;
    return this.fellBack(reachedStorage ? `storage_${status}` : "storage_unreachable");
  }
}

async function sendPart(
  session: SourceUploadSession,
  file: SourceFileLike,
  part: number,
  direct: DirectParts,
  signal?: AbortSignal,
  onPartSent?: (sentBytes: number) => void,
): Promise<number> {
  const start = (part - 1) * session.part_size;
  const end = Math.min(file.size, start + session.part_size);
  let lastError: unknown = null;
  for (let attempt = 0; attempt < PART_ATTEMPTS; attempt += 1) {
    if (attempt > 0) await delay(RETRY_DELAYS_MS[attempt - 1] ?? 9000, signal);
    try {
      const read = await file.readPart(start, end);
      // the part's bytes as they go out, so a large part moves the line
      // while it is sent rather than when it lands
      onPartSent?.(0);
      const body = onPartSent && read instanceof Blob ? reportUploadTo(read, onPartSent) : read;
      if (await direct.send(part, body)) return end - start;
      onPartSent?.(0);
      await apiFetchRaw(
        // The upload proxy route, which the file host already carries.
        `/api/v1/uploads/proxy/${encodeURIComponent(session.upload_id)}?part=${part}`,
        sessionInit(session, { method: "PUT", body, signal }),
        { contentType: "application/octet-stream" },
      );
      direct.noteProxied();
      return end - start;
    } catch (error) {
      if (isAbort(error) || !retryable(error)) throw error;
      lastError = error;
    }
  }
  throw lastError;
}

/**
 * Send every part, six at a time, reporting the bytes accepted so far (to the
 * caller and to the window's transfer line).
 */
async function sendParts(
  session: SourceUploadSession,
  file: SourceFileLike,
  onProgress: ((sent: number) => void) | undefined,
  signal?: AbortSignal,
): Promise<void> {
  let next = 1;
  let sent = 0;
  const transfer = beginTransfer({ direction: "upload", name: file.name, totalBytes: file.size });
  const direct = new DirectParts(session, file, signal);
  // bytes of the parts still going out, by part
  const inFlight = new Map<number, number>();
  const report = () => {
    let total = sent;
    for (const bytes of inFlight.values()) total += bytes;
    transfer.update(total);
    onProgress?.(total);
  };
  const worker = async () => {
    while (next <= session.part_count) {
      const part = next;
      next += 1;
      const partSent = await sendPart(session, file, part, direct, signal, (bytes) => {
        inFlight.set(part, bytes);
        report();
      });
      inFlight.delete(part);
      sent += partSent;
      report();
    }
  };
  try {
    await Promise.all(
      Array.from({ length: Math.min(PARALLEL_PARTS, session.part_count) }, worker),
    );
    direct.reportOutcome();
  } finally {
    transfer.end();
  }
}

/** Wait for an import already started (one listed after a reload);
 * ``onJob`` hears each state the server answers with, the first included. */
export async function followSourceImport(
  notebookId: string,
  job: SourceImportJob,
  signal?: AbortSignal,
  onJob?: (job: SourceImportJob) => void,
): Promise<SourceImportJob> {
  return followImport(notebookId, job, signal, onJob);
}

/** The caller's imports into this notebook whose pages are still being made. */
export async function listActiveSourceImports(notebookId: string): Promise<SourceImportJob[]> {
  const response = await apiGet<{ items?: SourceImportJob[] }>(
    `/api/v1/notebooks/${encodeURIComponent(notebookId)}/source-imports`,
  );
  return Array.isArray(response.items) ? response.items : [];
}

/** Whether the import's page opens already, before the import ends: a
 * deck whose page is made from its first slides while the rest is still
 * written part by part (the editor reads those parts as they come). */
export function sourceImportPageReady(job: SourceImportJob): boolean {
  return (
    job.status === "running" &&
    job.page_ready === true &&
    typeof job.page_id === "string" &&
    job.page_id.length > 0
  );
}

async function followImport(
  notebookId: string,
  job: SourceImportJob,
  signal?: AbortSignal,
  onJob?: (job: SourceImportJob) => void,
  session: Pick<SourceUploadSession, "workspace_id"> = {},
): Promise<SourceImportJob> {
  let current = job;
  onJob?.(current);
  while ((current.status === "queued" || current.status === "running") && !sourceImportPageReady(current)) {
    if (signal?.aborted) {
      throw signal.reason ?? new DOMException("Aborted", "AbortError");
    }
    try {
      current = await apiGet<SourceImportJob>(
        `/api/v1/notebooks/${encodeURIComponent(notebookId)}/source-imports/${encodeURIComponent(
          current.job_id,
        )}?wait_ms=5000&since=${current.revision}`,
        sessionInit(session, { signal }),
      );
      onJob?.(current);
    } catch (error) {
      // The page is being made on the server whatever this connection does;
      // keep asking after it.
      if (isAbort(error) || (isApiRequestError(error) && error.status === 404)) throw error;
      await delay(3000, signal);
    }
  }
  return current;
}

/** What an upload in parts becomes (the server admits it under that kind's rules). */
export type SourceUploadPurpose =
  | { readonly kind: "page" }
  | { readonly kind: "file" }
  | { readonly kind: "attachment"; readonly pageId: string };

export interface UploadInPartsOptions {
  readonly signal?: AbortSignal;
  /** Bytes the server has accepted so far. */
  readonly onProgress?: (sentBytes: number, totalBytes: number) => void;
}

/**
 * Start an upload of ``file`` in parts and send every part. Resolves with
 * the session once all parts have arrived; the caller completes it into
 * what ``purpose`` names. On a failure or abort the reserved storage is
 * given back.
 */
async function uploadInParts(
  notebookId: string,
  file: SourceFileLike,
  purpose: SourceUploadPurpose,
  options: UploadInPartsOptions,
): Promise<SourceUploadSession> {
  let session: SourceUploadSession | null = null;
  try {
    session = await openSourceUpload(notebookId, file, purpose, options.signal);
    await sendWholeFile(session, file, options);
    return session;
  } catch (error) {
    if (session) cancelSourceUpload(session);
    throw asImportError(error, file);
  }
}

/** The upload's session, its storage reserved; no part sent yet. */
async function openSourceUpload(
  notebookId: string,
  file: SourceFileLike,
  purpose: SourceUploadPurpose,
  signal?: AbortSignal,
): Promise<SourceUploadSession> {
  return apiPost<SourceUploadSession>(
    `/api/v1/notebooks/${encodeURIComponent(notebookId)}/source-uploads`,
    {
      filename: file.name,
      media_type: file.type || "application/octet-stream",
      size_bytes: file.size,
      ...(purpose.kind === "page" ? {} : { purpose: purpose.kind }),
      ...(purpose.kind === "attachment" ? { page_id: purpose.pageId } : {}),
    },
    { signal },
  );
}

/** Every part of the session sent (or filled from the desktop's own copy). */
async function sendWholeFile(session: SourceUploadSession, file: SourceFileLike, options: UploadInPartsOptions): Promise<void> {
  options.onProgress?.(0, file.size);
  if (await fillPartsFromLocalFile(session, file, options.signal)) {
    options.onProgress?.(file.size, file.size);
  } else {
    await sendParts(session, file, (sent) => options.onProgress?.(sent, file.size), options.signal);
  }
}

// ── a long deck's first slides, sent ahead of the file ───────────────────────
//
// The server plans a deck's first part from byte ranges of the file
// (`app/services/pptx_first_slides_import.py`): the browser sends the
// package's tail, then whatever ranges the plan names, and never reads the
// package itself (the bundle's ooxml-package-io rule). Once the plan is
// ready the page is made from those bytes while the whole file is still
// going up; it opens at once, and the whole read completes it. Any refusal
// or failure on the way leaves the import as it always was.

/** A deck the server may make from its first slides: by name or type, and
 * past the size the server asks it for (its own rule decides the rest). */
const DECK_MEDIA_TYPE = "application/vnd.openxmlformats-officedocument.presentationml.presentation";
const FIRST_SLIDES_MIN_BYTES = 4 * 1024 * 1024;
/** The package's tail the first round sends (the server's own bound). */
const FIRST_SLIDES_TAIL_BYTES = 512 * 1024;
/** One request's frame at most (the server refuses a larger one). */
const FIRST_SLIDES_FRAME_MAX_BYTES = 16 * 1024 * 1024;
const FIRST_SLIDES_MAX_ROUNDS = 8;
/** A plan round asked ahead that carries this much of the deck waits for the upload to open and is asked with it named. */
const FIRST_SLIDES_HANDOVER_BYTES = 1024 * 1024;
/** How long such a round waits for the upload at most: past it (or once the
 * upload failed, or the import was aborted) it is asked ahead, as before. */
let firstSlidesHandoverWaitMs = 3000;

/** Tests: shorten the wait above. */
export function setFirstSlidesHandoverWaitForTests(ms: number): void {
  firstSlidesHandoverWaitMs = ms;
}

/** Resolves once the upload opened or failed, the import is aborted, or `ms`
 * passed, whichever is first; never rejects. */
function waitForUploadOpening(opening: Promise<unknown>, ms: number, signal?: AbortSignal): Promise<void> {
  return new Promise<void>((resolve) => {
    if (signal?.aborted) {
      resolve();
      return;
    }
    let timer = null as ReturnType<typeof setTimeout> | null;
    const done = () => {
      if (timer !== null) clearTimeout(timer);
      timer = null;
      signal?.removeEventListener("abort", done);
      resolve();
    };
    timer = setTimeout(done, ms);
    signal?.addEventListener("abort", done, { once: true });
    opening.then(done, done);
  });
}

export function mayImportFirstSlidesAhead(file: Pick<SourceFileLike, "name" | "type" | "size">): boolean {
  return file.size >= FIRST_SLIDES_MIN_BYTES && (/\.pptx$/i.test(file.name) || file.type === DECK_MEDIA_TYPE);
}

interface FirstSlidesPlanAnswer {
  readonly want?: readonly (readonly [number, number])[];
  readonly ready?: boolean;
  readonly declined?: string;
}

/** The frame the plan and the first part's start read: a 4-byte big-endian
 * header length, the JSON header, the tail, then each range in order. */
async function firstSlidesFrame(
  file: SourceFileLike,
  tail: Blob,
  ranges: readonly (readonly [number, number])[],
  extra: Record<string, unknown> = {},
): Promise<Blob | null> {
  const header = new TextEncoder().encode(
    JSON.stringify({ size: file.size, tail_len: tail.size, ranges: ranges.map(([start, end]) => [start, end]), ...extra }),
  );
  const length = new Uint8Array(4);
  new DataView(length.buffer).setUint32(0, header.byteLength, false);
  const pieces: Blob[] = [];
  let total = 4 + header.byteLength + tail.size;
  for (const [start, end] of ranges) {
    total += end - start;
    if (total > FIRST_SLIDES_FRAME_MAX_BYTES) return null;
    pieces.push(await file.readPart(start, end));
  }
  if (total > FIRST_SLIDES_FRAME_MAX_BYTES) return null;
  return new Blob([length, header, tail, ...pieces], { type: "application/octet-stream" });
}

async function postFirstSlidesFrame<T>(path: string, frame: Blob, session: SourceUploadSession, signal?: AbortSignal): Promise<T> {
  const response = await apiFetchRaw(
    path,
    sessionInit(session, { method: "POST", body: frame, headers: { "Content-Type": "application/octet-stream" }, signal }),
  );
  return (await response.json()) as T;
}

/** What the plan's rounds gathered before the upload was named. */
interface FirstSlidesPlanned {
  readonly tail: Blob;
  readonly have: ReadonlyMap<number, number>;
  readonly declined: boolean;
}




function startAheadOff(): boolean {
  return typeof window !== "undefined" &&
    (window as unknown as { __pptxFirstSlidesStartAheadOff?: unknown }).__pptxFirstSlidesStartAheadOff === true;
}

/** A server with no plan route that names no upload answered so once: it is
 * not asked again in this page's life. */
let planBeforeUploadUnsupported = false;

export function forgetPlanBeforeUploadForTests(): void {
  planBeforeUploadUnsupported = false;
}










async function planFirstSlidesBeforeUpload(
  notebookId: string,
  file: SourceFileLike,
  signal?: AbortSignal,
  opening?: Promise<SourceUploadSession>,
): Promise<FirstSlidesPlanned | null> {
  if (planBeforeUploadUnsupported) return null;
  // The upload opened while a round was out: the next round is the named
  // one, which asks to start (start: true) and is answered with the job once
  // the plan is whole. Asked here instead, the last round would only answer
  // "ready" and its frame (3 MB of pptx-2) go up a second time to start
  // (import speed 82: the upload open at 217-238 ms, that round at ~300).
  let opened = false;
  if (opening && !startAheadOff()) opening.then(() => { opened = true; }, () => undefined);
  try {
    const tail = await file.readPart(Math.max(0, file.size - FIRST_SLIDES_TAIL_BYTES), file.size);
    const have = new Map<number, number>();
    for (let round = 0; round < FIRST_SLIDES_MAX_ROUNDS; round += 1) {
      if (round > 0 && opening && !opened && !startAheadOff()) {
        // A round carrying a large part of the deck (pptx-2: 3 MB of
        // pictures) is the plan's last, as a rule: asked ahead, it only
        // answers "ready" and goes up again to start. The import cannot start
        // before the upload is open anyway, so it waits for it (trace 83:
        // that round left at 94 ms, the upload open at 98-163 ms). The wait
        // is bounded: an upload that fails, is aborted or is slower than
        // that lets the round be asked ahead, as before.
        let wanted = 0;
        for (const [start, end] of have) wanted += end - start;
        if (wanted >= FIRST_SLIDES_HANDOVER_BYTES) await waitForUploadOpening(opening, firstSlidesHandoverWaitMs, signal);
      }
      if (opened && round > 0) return { tail, have, declined: false };
      const frame = await firstSlidesFrame(file, tail, [...have.entries()].sort((a, b) => a[0] - b[0]));
      if (!frame) return null;
      const response = await apiFetchRaw(`/api/v1/notebooks/${encodeURIComponent(notebookId)}/first-slides-plan`, {
        method: "POST",
        body: frame,
        headers: { "Content-Type": "application/octet-stream" },
        signal,
      });
      const answer = (await response.json()) as FirstSlidesPlanAnswer;
      if (typeof answer.declined === "string") return { tail, have, declined: true };
      if (answer.ready === true) return { tail, have, declined: false };
      const want = Array.isArray(answer.want) ? answer.want : [];
      let added = 0;
      for (const [start, end] of want) {
        if (Number.isSafeInteger(start) && Number.isSafeInteger(end) && 0 <= start && start < end && end <= file.size && have.get(start) !== end) {
          have.set(start, end);
          added += 1;
        }
      }
      if (added === 0) return null;
    }
    return null;
  } catch (error) {
    const status = (error as { status?: unknown } | null)?.status;
    if (status === 404 || status === 405) planBeforeUploadUnsupported = true;
    return null;
  }
}

/**
 * The import started from the deck's first slides, the file not yet sent:
 * its job (the page made, ``page_ready``), or null when the server declines
 * or anything fails on the way (the caller imports as before). An abort is
 * thrown.
 */
async function startFromFirstSlides(
  notebookId: string,
  session: SourceUploadSession,
  file: SourceFileLike,
  importFields: Record<string, unknown>,
  signal?: AbortSignal,
  planned: FirstSlidesPlanned | null = null,
): Promise<SourceImportJob | null> {
  // Declined already, asked before the upload was named: the file goes up.
  if (planned?.declined) return null;
  const base = `/api/v1/notebooks/${encodeURIComponent(notebookId)}/source-uploads/${encodeURIComponent(session.upload_id)}/first-slides`;
  try {
    // What the rounds asked beside the upload's opening gathered is sent in
    // this one's first round: planned whole, it is answered with the job.
    const tail = planned?.tail ?? (await file.readPart(Math.max(0, file.size - FIRST_SLIDES_TAIL_BYTES), file.size));
    const have = new Map<number, number>(planned?.have ?? []);
    for (let round = 0; round < FIRST_SLIDES_MAX_ROUNDS; round += 1) {
      const ranges = [...have.entries()].sort((a, b) => a[0] - b[0]);
      // Each round carries the import's fields and asks to start once the
      // plan is ready: the round that completes it is answered with the job,
      // and the frame (3 MB of a 33 MB deck) is not sent a second time to
      // start it. A server before that answers "ready", and is sent it.
      const frame = await firstSlidesFrame(file, tail, ranges, { import: importFields, start: true });
      if (!frame) return null;
      const answer = await postFirstSlidesFrame<FirstSlidesPlanAnswer & Partial<SourceImportJob>>(`${base}/plan`, frame, session, signal);
      if (typeof answer.job_id === "string") return answer as SourceImportJob;
      if (answer.ready === true) {
        const start = await firstSlidesFrame(file, tail, ranges, { import: importFields });
        if (!start) return null;
        const job = await postFirstSlidesFrame<SourceImportJob>(base, start, session, signal);
        return job && typeof job.job_id === "string" ? job : null;
      }
      const want = Array.isArray(answer.want) ? answer.want : [];
      let added = 0;
      for (const [start, end] of want) {
        if (Number.isSafeInteger(start) && Number.isSafeInteger(end) && 0 <= start && start < end && end <= file.size && have.get(start) !== end) {
          have.set(start, end);
          added += 1;
        }
      }
      if (added === 0) return null;
    }
    return null;
  } catch (error) {
    if (isAbort(error) || signal?.aborted) throw error;
    return null;
  }
}

/** Whether a first-slides job's page opens now. */
function firstSlidesPageReady(job: SourceImportJob): boolean {
  return job.page_ready === true && typeof job.page_id === "string" && job.page_id.length > 0 &&
    (job.status === "queued" || job.status === "running");
}

/**
 * After the page opened from the first slides: the whole file sent and the
 * import completed (the server reads it all into the page), in the
 * background; the page is the author's meanwhile. A failure gives the
 * upload back: the server then removes a page nobody edited and keeps an
 * edited one, offering the same file chosen again.
 */
function completeAfterFirstSlides(
  notebookId: string,
  session: SourceUploadSession,
  file: SourceFileLike,
  importFields: Record<string, unknown>,
  pageId: string,
): Promise<void> {
  return (async () => {
    try {
      await sendWholeFile(session, file, {});
      await apiPost<SourceImportJob>(
        `/api/v1/notebooks/${encodeURIComponent(notebookId)}/source-imports`,
        { upload_id: session.upload_id, ...importFields },
        sessionInit(session),
      );
    } catch {
      await cancelSourceUpload(session);
      // The server has just removed the page if nobody edited it (or kept it,
      // naming the file to choose again): the window open on it asks now,
      // not at its next minute's check, and says the import was cancelled.
      invalidatePageWritable(pageId, session.workspace_id ?? undefined);
    }
  })();
}

function cancelSourceUpload(session: Pick<SourceUploadSession, "upload_id" | "workspace_id">): Promise<void> {
  // Give the reserved storage back; the server reclaims the parts.
  return apiDelete(
    `/api/v1/source-uploads/${encodeURIComponent(session.upload_id)}`,
    undefined,
    sessionInit(session),
  ).then(() => undefined, () => undefined);
}

/** A stored file of a notebook (a DataItem), as an editor inserts one. */
export interface StoredEditorFile {
  readonly data_item_id: string;
  readonly filename: string;
  readonly media_type: string;
  readonly size_bytes: number;
}

/**
 * Upload ``file`` in parts as a stored file of the notebook (no page): a
 * slide's video or picture, a PDF's attachment. Past one request body, which
 * the server bounds, this is how an editor's file arrives at all.
 */
export async function uploadEditorFileInParts(
  notebookId: string,
  file: SourceFileLike,
  options: UploadInPartsOptions = {},
): Promise<StoredEditorFile> {
  const session = await uploadInParts(notebookId, file, { kind: "file" }, options);
  try {
    return await apiPost<StoredEditorFile>(
      `/api/v1/source-uploads/${encodeURIComponent(session.upload_id)}/complete`,
      {},
      sessionInit(session, { signal: options.signal }),
    );
  } catch (error) {
    if (isAbort(error) || options.signal?.aborted) cancelSourceUpload(session);
    throw asImportError(error, file);
  }
}

/** A page attachment, as `POST /pages/{id}/attachments/upload` answers it. */
export interface UploadedPageAttachment {
  readonly attachment_id: string;
  readonly filename: string;
  readonly mime_type: string;
  readonly size_bytes: number;
  readonly attachment_type: string;
}

/** Upload ``file`` in parts as an attachment of ``pageId``. */
export async function uploadPageAttachmentInParts(
  notebookId: string,
  pageId: string,
  file: SourceFileLike,
  options: UploadInPartsOptions & { readonly title?: string } = {},
): Promise<UploadedPageAttachment> {
  const session = await uploadInParts(notebookId, file, { kind: "attachment", pageId }, options);
  try {
    return await apiPost<UploadedPageAttachment>(
      `/api/v1/source-uploads/${encodeURIComponent(session.upload_id)}/attach`,
      { page_id: pageId, ...(options.title ? { title: options.title } : {}) },
      sessionInit(session, { signal: options.signal }),
    );
  } catch (error) {
    if (isAbort(error) || options.signal?.aborted) cancelSourceUpload(session);
    throw asImportError(error, file);
  }
}

 
export interface ImportPlacement {
  readonly parentPageId?: string | null;
  readonly sidebarSection?: "shared" | "private";
}

/** The request fields of a placement: a parent wins over a section; nothing when none is given. */
export function importPlacementFields(placement: ImportPlacement | undefined): { parent_page_id?: string; sidebar_section?: "shared" | "private" } {
  if (placement?.parentPageId) return { parent_page_id: placement.parentPageId };
  if (placement?.sidebarSection) return { sidebar_section: placement.sidebarSection };
  return {};
}

export interface ImportSourceFileOptions {
  readonly title: string;
  readonly folderId?: string | null;
   
  readonly placement?: ImportPlacement;
  readonly signal?: AbortSignal;
  readonly onProgress?: (progress: SourceImportProgress) => void;
  /** A delimited file's Automatic Data Conversion switches, "1111" in
   *  Excel's order (lib/spreadsheet/data-conversion-options). */
  readonly csvConversions?: string;
}

/**
 * Upload ``file`` in parts and make it a page. Resolves with the finished
 * import (its page, and what the file became); rejects with a
 * {@link SourceImportError} naming the file.
 */
export async function importSourceFile(
  notebookId: string,
  file: SourceFileLike,
  options: ImportSourceFileOptions,
): Promise<SourceImportJob> {
  let session: SourceUploadSession | null = null;
  // Until every part is in, a failure gives the upload back (as
  // uploadInParts does); after, only an abort does.
  let sent = false;
  const importFields: Record<string, unknown> = {
    title: options.title,
    ...(options.folderId ? { folder_id: options.folderId } : {}),
    ...importPlacementFields(options.placement),
    ...(options.csvConversions ? { csv_conversions: options.csvConversions } : {}),
  };
  try {
    const uploading = {
      signal: options.signal,
      onProgress: (sent: number, total: number) =>
        options.onProgress?.({ phase: "uploading", sentBytes: sent, totalBytes: total }),
    };
    if (mayImportFirstSlidesAhead(file)) {
      // The plan is asked beside the upload's opening, not after it.
      const opening = openSourceUpload(notebookId, file, { kind: "page" }, options.signal);
      const planning = planFirstSlidesBeforeUpload(notebookId, file, options.signal, opening);
      session = await opening;
      const ahead = await startFromFirstSlides(notebookId, session, file, importFields, options.signal, await planning);
      if (ahead && firstSlidesPageReady(ahead)) {
        // The deck opens from its first slides; the rest goes up behind it.
        const pageId = String(ahead.page_id);
        void completeAfterFirstSlides(notebookId, session, file, importFields, pageId);
        if (file.localFile) linkDesktopOriginal(pageId, file.localFile, notebookId);
        return { ...ahead, page_type: ahead.page_type ?? "presentation", outcome: ahead.outcome ?? "editable" };
      }
      // Declined (or its page not made): the file goes up as always, and
      // its import (a first part's run waiting for it included) starts
      // once it is all there.
      await sendWholeFile(session, file, uploading);
    } else {
      session = await uploadInParts(notebookId, file, { kind: "page" }, uploading);
    }
    sent = true;
    const started = session;
    options.onProgress?.({ phase: "converting", sentBytes: file.size, totalBytes: file.size });
    const job = await apiPost<SourceImportJob>(
      `/api/v1/notebooks/${encodeURIComponent(notebookId)}/source-imports`,
      { upload_id: started.upload_id, ...importFields },
      sessionInit(started, { signal: options.signal }),
    );
    const finished = await followImport(notebookId, job, options.signal, (current) => {
      if (current.status !== "queued" && current.status !== "running") return;
      options.onProgress?.({
        phase: "converting",
        sentBytes: file.size,
        totalBytes: file.size,
        serverPhase: current.phase,
        ...(current.first_slides
          ? {
              firstSlides: {
                jobId: current.job_id,
                keptSlides: current.first_slides.kept_slides,
                totalSlides: current.first_slides.total_slides,
              },
            }
          : {}),
      });
    }, started);
    // A deck held as parts opens as soon as its page exists; the import
    // goes on writing the later parts, which the editor reads as they come.
    const opened = sourceImportPageReady(finished);
    if ((finished.status !== "succeeded" && !opened) || !finished.page_id) {
      const error = finished.error;
      throw new SourceImportError(error?.message || "Import failed", {
        code: error?.code || "source_import_failed",
        status: error?.status || 500,
        details: error?.details,
        fileName: file.name,
        fileSize: file.size,
      });
    }
    if (file.localFile) linkDesktopOriginal(finished.page_id, file.localFile, notebookId);
    // Only a deck's import opens its page early: it is that deck, editable.
    return opened
      ? { ...finished, page_type: finished.page_type ?? "presentation", outcome: finished.outcome ?? "editable" }
      : finished;
  } catch (error) {
    if (session && (isAbort(error) || options.signal?.aborted || !sent)) {
      cancelSourceUpload(session);
    }
    throw asImportError(error, file);
  }
}

/** How choosing the deck's file again went: its unread slides being read
 * from it, another file (nothing changed), or refused otherwise. */
export type DeckRefillResult = "refilling" | "mismatch" | "declined";

/**
 * A deck page kept after its file's upload stopped (``sourceMissing``),
 * completed from the same file chosen again: it goes up whole, then the
 * server checks it is that file (its first slides' entries) and reads the
 * unread slides from it. Another file is refused and its upload given back.
 */
export async function refillDeckFromFile(
  notebookId: string,
  jobId: string,
  file: SourceFileLike,
  options: UploadInPartsOptions = {},
): Promise<DeckRefillResult> {
  const session = await uploadInParts(notebookId, file, { kind: "page" }, options);
  try {
    await apiPost(
      `/api/v1/notebooks/${encodeURIComponent(notebookId)}/source-imports/${encodeURIComponent(jobId)}/refill`,
      { upload_id: session.upload_id },
      sessionInit(session, { signal: options.signal }),
    );
    return "refilling";
  } catch (error) {
    cancelSourceUpload(session);
    if (isApiRequestError(error) && error.code === "first_slides_refill_mismatch") return "mismatch";
    if (isApiRequestError(error) && error.status === 409) return "declined";
    throw asImportError(error, file);
  }
}

export function isSourceImportError(error: unknown): error is SourceImportError {
  return error instanceof SourceImportError;
}

/** Kept for callers that need to tell a plain API refusal apart. */
export { ApiRequestError };
