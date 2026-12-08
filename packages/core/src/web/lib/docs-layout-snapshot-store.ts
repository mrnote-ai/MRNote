"use client";

/*!
 * MR Office - https://mroffice.ai
 * Copyright (C) 2026 MRNote. SPDX-License-Identifier: AGPL-3.0-only
 * Licensed under the GNU AGPL v3 with the additional terms in NOTICE.md.
 */
/**
 * The layouts kept on the server for a long document
 * (app/routers/document_layout_snapshots.py): read as the page opens, written
 * once its pagination has settled. Every operation is best-effort: no layout
 * kept, or none read in time, and the page is laid out as it always was.
 */
import { apiGet, apiPut } from "./api";
import { hasSessionSignal } from "./session-signal";
import type { ProjectionNodeRecipe } from "../components/console/editor/native-document/paged/paginationProjectionReceipt";

export type LayoutEngine = "chromium" | "webkit";

export interface LayoutSnapshotRow {
  readonly layout: string;
  readonly engine: LayoutEngine;
  readonly fontsKey: string;
  readonly part: number;
  /** A part kept in segments (app/services/document_layout_snapshots): this
   * row's place, their count, the part's block it starts at, and the capture
   * all of them come from. Absent for a part kept whole. */
  readonly segment?: number;
  readonly segments?: number;
  readonly firstBlock?: number;
  readonly captureId?: string;
  readonly contentHash: string;
  readonly blockCount: number;
  readonly continues: boolean;
  readonly pages: ProjectionNodeRecipe[][];
  readonly measures: ((number[] | null)[])[];
  /** Per block of each page, the engine's line corrections its textblocks
   * drew (engineLinesKept); absent when none were noted. */
  readonly lines?: ((number[] | null)[])[];
  /** Per block of each page, per textblock, Auto line spacing's boxes it drew
   * ([digest of its model, boxes]; engineLinesKept). */
  readonly autoLines?: (unknown[] | null)[][];
  /** On a part put together from its segments (layoutSnapshot's
   * wholePartRows): each segment's first block, block count and content. */
  readonly segmentHashes?: readonly (readonly [first: number, count: number, hash: string])[];
}

/** The layout code of this build (next.config.mjs), "" outside a build. */
export const LAYOUT_CODE_VERSION: string = process.env.NEXT_PUBLIC_DOCS_LAYOUT_VERSION || "";

export function layoutEngineName(): LayoutEngine {
  if (typeof navigator === "undefined") return "chromium";
  const agent = navigator.userAgent;
  // Chrome on an iPad (CriOS) is WebKit.
  return /Chrome\/|Chromium\/|Edg\//.test(agent) ? "chromium" : "webkit";
}

const rows = new Map<string, readonly LayoutSnapshotRow[]>();
const loading = new Map<string, Promise<void>>();
const waited = new Map<string, number>();

/** How long an opening holds for the layouts it has asked for. */
const LONGEST_WAIT_MS = 2500;

/** An import's first pages (DocxFirstPagesPreview's editor, `first-pages-<preview id>`)
 * are no page: nothing is kept for them nor read (the server answered 404 to each). */
function keptPage(pageId: string): boolean {
  // (a visitor's pages are this tab's: none is kept on the server, and the reads only answered 401)
  return !!pageId && !pageId.startsWith("first-pages-") && hasSessionSignal();
}

function snapshotsPath(pageId: string, part?: number): string {
  return `/api/v1/pages/${encodeURIComponent(pageId)}/layout-snapshots?layout=${encodeURIComponent(LAYOUT_CODE_VERSION)}&engine=${layoutEngineName()}${part === undefined ? "" : `&part=${part}`}`;
}













/** When each page's read was last asked: an opening asks as it starts and
 * again once its content is in, and the second takes the first's. */
const askedAt = new Map<string, number>();
const SAME_OPENING_MS = 20_000;

/** Each later part's read of this opening, by page: asked once. */
const partReads = new Map<string, Map<number, Promise<void>>>();
/** The parts whose read has answered (or failed), by page. */
const partsRead = new Map<string, Set<number>>();
/** How many parts past the one asked for are read ahead of the reader. */
const PARTS_AHEAD = 2;

/** The rows of the parts after the body that are here. */
function later(pageId: string): LayoutSnapshotRow[] {
  return (rows.get(pageId) ?? []).filter((row) => row.part !== 0);
}

function rowsAllAtOnce(): boolean {
  return typeof window !== "undefined" && (window as { __docsLayoutRowsAllAtOnce?: boolean }).__docsLayoutRowsAllAtOnce === true;
}

export function preloadLayoutSnapshots(pageId: string): Promise<void> {
  if (!LAYOUT_CODE_VERSION || !keptPage(pageId)) return Promise.resolve();
  const pending = loading.get(pageId);
  if (pending) return pending;
  if (Date.now() - (askedAt.get(pageId) ?? -Infinity) < SAME_OPENING_MS && rows.has(pageId)) return Promise.resolve();
  askedAt.set(pageId, Date.now());
  waited.delete(pageId);
  rows.set(pageId, []);
  const reads = new Map<number, Promise<void>>();
  const answered = new Set<number>();
  partReads.set(pageId, reads);
  partsRead.set(pageId, answered);
  const current = () => partReads.get(pageId) === reads;
  const read = apiGet<{ rows?: LayoutSnapshotRow[]; accepts?: unknown }>(snapshotsPath(pageId, 0)).then((answer) => {
    noteAccepted(answer?.accepts);
    // (Beside any later part's rows already in: one asked about while this was on its way.)
    if (current()) rows.set(pageId, [...later(pageId), ...(Array.isArray(answer?.rows) ? answer.rows : [])]);
  }).catch(() => {
    if (current()) rows.set(pageId, later(pageId));
  }).finally(() => {
    loading.delete(pageId);
    answered.add(0);
    if (!current()) return;
    if (!rowsAllAtOnce()) {
      // A body with a layout kept: the parts after it are likely kept too,
      // and are looked for sooner once their rows are here (document-page-parts).
      if ((rows.get(pageId) ?? []).some((row) => row.part === 0)) void loadLayoutSnapshotPart(pageId, 1);
      return;
    }
    void apiGet<{ rows?: LayoutSnapshotRow[]; accepts?: unknown }>(snapshotsPath(pageId)).then((answer) => {
      noteAccepted(answer?.accepts);
      if (current() && Array.isArray(answer?.rows)) rows.set(pageId, answer.rows);
    }).catch(() => undefined);
  });
  reads.set(0, read);
  loading.set(pageId, read);
  return read;
}

function readPart(pageId: string, part: number): Promise<void> {
  const reads = partReads.get(pageId);
  if (!reads) return Promise.resolve();
  const known = reads.get(part);
  if (known) return known;
  const read = apiGet<{ rows?: LayoutSnapshotRow[]; accepts?: unknown }>(snapshotsPath(pageId, part)).then((answer) => {
    noteAccepted(answer?.accepts);
    // (Asked anew since -- a reopening: this answer is the earlier opening's.)
    if (partReads.get(pageId) !== reads || !Array.isArray(answer?.rows)) return;
    rows.set(pageId, [...(rows.get(pageId) ?? []).filter((row) => row.part !== part), ...answer.rows]);
  }).catch(() => undefined).finally(() => {
    if (partReads.get(pageId) === reads) partsRead.get(pageId)?.add(part);
  });
  reads.set(part, read);
  return read;
}

/**
 * The rows kept for one later part of a page this opening asked rows for,
 * read once, and the next parts' behind them. Resolves when the part's own
 * rows are in (or could not be read: the part is then laid out as ever).
 */
export function loadLayoutSnapshotPart(pageId: string, part: number): Promise<void> {
  if (!LAYOUT_CODE_VERSION || !keptPage(pageId) || !Number.isInteger(part) || part < 1 || rowsAllAtOnce()) return Promise.resolve();
  if (!partReads.has(pageId)) return Promise.resolve();
  const own = readPart(pageId, part);
  for (let ahead = 1; ahead <= PARTS_AHEAD; ahead += 1) void readPart(pageId, part + ahead);
  return own;
}

/**
 * A later part's rows, in hand before the part goes in: its read (asked now
 * if nothing asked yet), held for LONGEST_WAIT_MS at most -- as an opening
 * holds for the body's. Past that the part is laid out as ever.
 */
export function layoutSnapshotPartRead(pageId: string, part: number): Promise<void> {
  if (part < 1) return Promise.resolve();
  const read = loadLayoutSnapshotPart(pageId, part);
  if (partsRead.get(pageId)?.has(part)) return read;
  return Promise.race([read, new Promise<void>((resolve) => { setTimeout(resolve, LONGEST_WAIT_MS); })]);
}

/** The read of a later part's rows while it is on its way; null once it has
 * answered, or when nothing asked for it. */
export function layoutSnapshotPartPending(pageId: string, part: number): Promise<void> | null {
  if (partsRead.get(pageId)?.has(part)) return null;
  return partReads.get(pageId)?.get(part) ?? null;
}

/** Whether an opening should still hold for the read under way: for
 * LONGEST_WAIT_MS from the moment it first holds (the read is asked as the
 * page is, and a slow page read is no reason to give up on the rows). */
export function layoutSnapshotsAwaited(pageId: string): boolean {
  if (!loading.has(pageId)) return false;
  const now = Date.now();
  if (!waited.has(pageId)) waited.set(pageId, now);
  return now - waited.get(pageId)! < LONGEST_WAIT_MS;
}

export function layoutSnapshotRows(pageId: string, part: number): readonly LayoutSnapshotRow[] {
  // A later part asked about: its rows are read now if they were not (the
  // answer below is then what is here so far, as while any read is on its way).
  if (part > 0) void loadLayoutSnapshotPart(pageId, part);
  return (rows.get(pageId) ?? []).filter((row) => row.part === part && row.layout === LAYOUT_CODE_VERSION && row.engine === layoutEngineName());
}

export function forgetLayoutSnapshots(pageId: string): void {
  rows.delete(pageId);
  askedAt.delete(pageId);
  partReads.delete(pageId);
  partsRead.delete(pageId);
}

export interface LayoutSnapshotPartOut {
  readonly part: number;
  readonly segment?: number;
  readonly segments?: number;
  readonly firstBlock?: number;
  readonly captureId?: string;
  readonly contentHash: string;
  readonly blockCount: number;
  readonly continues: boolean;
  readonly pages: readonly (readonly ProjectionNodeRecipe[])[];
  readonly measures: readonly (readonly (readonly number[] | null)[])[];
  readonly lines?: readonly (readonly (readonly number[] | null)[])[];
  readonly autoLines?: readonly (readonly (readonly unknown[] | null)[])[];
}

/* ---- What a part may carry besides its pages ------------------------------ */




export type LayoutRowExtra = "lines" | "autoLines";
const EXTRAS: readonly LayoutRowExtra[] = ["lines", "autoLines"];
let serverAccepts: ReadonlySet<LayoutRowExtra> = new Set();
const printAccepts = new Map<string, ReadonlySet<LayoutRowExtra>>();

function acceptedOf(value: unknown): ReadonlySet<LayoutRowExtra> {
  return new Set(Array.isArray(value) ? EXTRAS.filter((extra) => value.includes(extra)) : []);
}

/** The latest answer says: a server rolled back says none. */
function noteAccepted(value: unknown): void {
  serverAccepts = acceptedOf(value);
}

/** Whether rows written for this page may carry `extra`. */
export function layoutRowExtraAccepted(pageId: string, extra: LayoutRowExtra): boolean {
  return (printAccepts.get(pageId) ?? serverAccepts).has(extra);
}

/** A part without its extras. */
function plainPart(part: LayoutSnapshotPartOut): LayoutSnapshotPartOut {
  const plain: { -readonly [K in keyof LayoutSnapshotPartOut]?: LayoutSnapshotPartOut[K] } = { ...part };
  delete plain.lines;
  delete plain.autoLines;
  return plain as LayoutSnapshotPartOut;
}

/** Tests only. */
export function setLayoutRowExtrasAcceptedForTests(value: unknown): void {
  noteAccepted(value);
  printAccepts.clear();
}

/** Keep these parts of the layout this reader reached. */
export async function storeLayoutSnapshots(pageId: string, fontsKey: string, parts: readonly LayoutSnapshotPartOut[], partCount: number): Promise<boolean> {
  if (!LAYOUT_CODE_VERSION || !parts.length || !keptPage(pageId)) return false;
  const put = (sent: readonly LayoutSnapshotPartOut[]) => apiPut(`/api/v1/pages/${encodeURIComponent(pageId)}/layout-snapshots`, {
    layout: LAYOUT_CODE_VERSION, engine: layoutEngineName(), fontsKey, parts: sent, partCount,
  });
  try {
    await put(parts);
    return true;
  } catch {
    // A server that said it keeps the extras and then refused (another of its
    // instances, older, mid-release): the pages are kept without them, and
    // nothing is sent with them again until a server says so anew.
    if (!parts.some((part) => part.lines || part.autoLines)) return false;
    serverAccepts = new Set();
    printAccepts.delete(pageId);
    try {
      await put(parts.map(plainPart));
      return true;
    } catch {
      return false;
    }
  }
}

export function traceLayoutSnapshot(entry: string): void {
  if (typeof window === "undefined") return;
  const sink = (window as Window & { __docsLayoutSnapshotTrace?: unknown[] }).__docsLayoutSnapshotTrace;
  if (Array.isArray(sink)) sink.push(`${Math.round(performance.now())} ${entry}`);
}

const documentPartOwners = new Map<string, { owners: () => ReadonlyMap<string, number> }>();

/** Which part holds each loaded block of a page held as parts (the parts hook
 * says, for as long as it holds the page). */
export function holdDocumentPartOwners(pageId: string, owners: () => ReadonlyMap<string, number>): () => void {
  const held = { owners };
  documentPartOwners.set(pageId, held);
  return () => {
    if (documentPartOwners.get(pageId) === held) documentPartOwners.delete(pageId);
  };
}

export function documentPartOwnersOf(pageId: string): ReadonlyMap<string, number> | null {
  return documentPartOwners.get(pageId)?.owners() ?? null;
}

 

const printRows = new Map<string, readonly LayoutSnapshotRow[]>();
const printParts = new Map<string, { readonly blocks: readonly (readonly unknown[])[]; readonly attrs: unknown }>();

export function handPrintLayouts(
  pageId: string,
  layouts: { readonly rows?: readonly LayoutSnapshotRow[]; readonly part_blocks?: readonly number[]; readonly accepts?: unknown } | null | undefined,
  content: unknown,
): void {
  printRows.delete(pageId);
  printParts.delete(pageId);
  printAccepts.delete(pageId);
  if (!layouts) return;
  // The server printing says what the rows it keeps from this print may carry.
  printAccepts.set(pageId, acceptedOf(layouts.accepts));
  if (layouts.rows?.length) printRows.set(pageId, layouts.rows);
  const flat = (content as { content?: unknown; attrs?: unknown } | null)?.content;
  const sizes = layouts.part_blocks;
  if (!Array.isArray(flat) || !sizes?.length) return;
  const blocks: unknown[][] = [];
  let at = 0;
  for (const size of sizes) {
    blocks.push(flat.slice(at, at + size));
    at += size;
  }
  // The server's count of what it merged: anything else names no parts.
  if (at === flat.length) printParts.set(pageId, { blocks, attrs: (content as { attrs?: unknown }).attrs });
  traceLayoutSnapshot(`print handed ${layouts.rows?.length ?? 0} rows, ${sizes.length} parts of ${at} blocks for ${flat.length}`);
}

export function printRowsOf(pageId: string): readonly LayoutSnapshotRow[] | null {
  return printRows.get(pageId) ?? null;
}

export function printPartsOf(pageId: string): { readonly blocks: readonly (readonly unknown[])[]; readonly attrs: unknown } | null {
  return printParts.get(pageId) ?? null;
}
