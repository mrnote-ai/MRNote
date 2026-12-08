/*!
 * MR Office - https://mroffice.ai
 * Copyright (C) 2026 MRNote. SPDX-License-Identifier: AGPL-3.0-only
 * Licensed under the GNU AGPL v3 with the additional terms in NOTICE.md.
 */
import { Extension, type AnyExtension } from "@tiptap/core";
import type { Node as ProseMirrorNode, Slice } from "@tiptap/pm/model";
import { Plugin, PluginKey, type Transaction } from "@tiptap/pm/state";
import { AttrStep, ReplaceAroundStep, ReplaceStep } from "@tiptap/pm/transform";
import { ySyncPluginKey } from "@tiptap/y-tiptap";
import type { EditorView } from "@tiptap/pm/view";

import { uploadPagePicture } from "./page-picture-upload";
import {
  notePendingDocumentPicture,
  pendingDocumentPictureData,
  registerDocumentPictureReferences,
} from "./document-picture-references";
import { PAGE_JSON_STRING_MAX_CHARS } from "./inline-image-source";
import {
  forgetAutoRecoverPendingPicture,
  keepAutoRecoverPendingPicture,
  listAutoRecoverPendingPictures,
} from "./autorecover-store";
import { registerUnsavedWorkHold } from "./unsaved-work-hold";
import { notePictureObjectForData } from "./page-picture-objects";
import { SAVED_WITHOUT_HISTORY_META } from "../components/console/editor/native-document/readOnlyTransactionAuthority";

/** A picture smaller than this stays in the page (an icon costs nothing). */
export const DOCUMENT_PICTURE_OBJECT_MIN_CHARS = 16 * 1024;
const CONCURRENT_UPLOADS = 2;
const RETRY_AFTER_MS = 60_000;

/** Upload one `data:` picture; its `mrai-picture:` token, or null. */
export const uploadDocumentPicture = uploadPagePicture;

/** The `data:` pictures of `doc` worth moving out, by their `src`. */
export function documentDataPictures(doc: ProseMirrorNode): Set<string> {
  const found = new Set<string>();
  doc.descendants((node) => {
    const src = (node.attrs as { src?: unknown } | null)?.src;
    if (typeof src === "string" && src.length >= DOCUMENT_PICTURE_OBJECT_MIN_CHARS && src.startsWith("data:image/")) found.add(src);
    return true;
  });
  return found;
}














export function oversizedDataPicture(src: unknown): src is string {
  return typeof src === "string" && src.length > PAGE_JSON_STRING_MAX_CHARS && src.startsWith("data:image/");
}

const PENDING_COMMENT_PREFIX = "mrai-pending ";

/**
 * The stand-in a page holds for a picture on its way to the page's picture
 * objects: a 1x1 light grey GIF (a picture every reader and writer of the
 * page takes, drawn as a grey box by a tab that does not hold the picture)
 * whose comment extension names it, `mrai-pending <id>`, so that two pending
 * pictures are two placeholders.
 */
export function pendingPicturePlaceholder(id: string): string {
  const comment = Array.from(`${PENDING_COMMENT_PREFIX}${id}`.slice(0, 200), (char) => char.charCodeAt(0) & 0x7f);
  const bytes = [
    0x47, 0x49, 0x46, 0x38, 0x39, 0x61, // GIF89a
    0x01, 0x00, 0x01, 0x00, 0x80, 0x00, 0x00, // 1x1, a global colour table of two
    0xe5, 0xe5, 0xe5, 0xff, 0xff, 0xff,
    0x21, 0xfe, comment.length, ...comment, 0x00, // comment extension
    0x2c, 0x00, 0x00, 0x00, 0x00, 0x01, 0x00, 0x01, 0x00, 0x00, // image descriptor
    0x02, 0x02, 0x44, 0x01, 0x00, // one pixel of colour 0
    0x3b,
  ];
  return `data:image/gif;base64,${btoa(String.fromCharCode(...bytes))}`;
}

/** The id a placeholder names, or null for any other source. */
export function pendingPictureId(src: unknown): string | null {
  if (typeof src !== "string" || !src.startsWith("data:image/gif;base64,") || src.length > 512) return null;
  try {
    const bytes = atob(src.slice("data:image/gif;base64,".length));
    const at = bytes.indexOf(`\x21\xfe`);
    if (at < 0) return null;
    const text = bytes.slice(at + 3, at + 3 + bytes.charCodeAt(at + 2));
    return text.startsWith(PENDING_COMMENT_PREFIX) ? text.slice(PENDING_COMMENT_PREFIX.length) : null;
  } catch {
    return null;
  }
}

function newPendingId(): string {
  const bytes = new Uint8Array(9);
  globalThis.crypto?.getRandomValues?.(bytes);
  if (bytes.every((byte) => byte === 0)) for (let i = 0; i < bytes.length; i += 1) bytes[i] = Math.floor(Math.random() * 256);
  return Array.from(bytes, (byte) => byte.toString(16).padStart(2, "0")).join("");
}

function sliceHoldsOversizedPicture(slice: Slice): boolean {
  let found = false;
  slice.content.descendants((node) => {
    if (found) return false;
    if (oversizedDataPicture((node.attrs as { src?: unknown } | null)?.src)) found = true;
    return !found;
  });
  return found;
}

/** Whether `tr` brings a picture past the bound: read from its steps' own
 * content, so a keystroke in a long document walks nothing. */
function bringsOversizedPicture(tr: Transaction): boolean {
  return tr.steps.some((step) =>
    step instanceof AttrStep
      ? step.attr === "src" && oversizedDataPicture(step.value)
      : (step instanceof ReplaceStep || step instanceof ReplaceAroundStep) &&
        sliceHoldsOversizedPicture((step as unknown as { slice: Slice }).slice),
  );
}

/** Every picture of `doc` past the bound named by a placeholder of its own in
 * `tr` (this tab draws the picture in its place); whether there was one. */
function placeOversizedPictures(
  doc: ProseMirrorNode,
  tr: Transaction,
  placed: Set<string>,
  pageId: string | undefined,
): boolean {
  let changed = false;
  doc.descendants((node, pos) => {
    const src = (node.attrs as { src?: unknown } | null)?.src;
    if (!oversizedDataPicture(src)) return true;
    const id = newPendingId();
    const placeholder = pendingPicturePlaceholder(id);
    notePendingDocumentPicture(placeholder, src);
    placed.add(placeholder);
    // Its bytes are only in this tab until the upload: kept, sealed, in
    // AutoRecover from now on, for the page's next opening in this browser
    // to store should this tab go first.
    if (pageId) void keepAutoRecoverPendingPicture(pageId, id, { placeholder, data: src }).catch(() => false);
    tr.setNodeMarkup(pos, undefined, { ...node.attrs, src: placeholder }, node.marks);
    changed = true;
    return true;
  });
  return changed;
}

/** The placeholders of `doc` this tab holds the picture of. */
function documentPendingPictures(doc: ProseMirrorNode): Set<string> {
  const found = new Set<string>();
  doc.descendants((node) => {
    const src = (node.attrs as { src?: unknown } | null)?.src;
    if (typeof src === "string" && src.length < 512 && pendingDocumentPictureData(src) !== null) found.add(src);
    return true;
  });
  return found;
}

/** `view`'s nodes whose `src` is a key of `tokens`, renamed to its token. */
function swapPictures(view: EditorView, tokens: ReadonlyMap<string, string>): boolean {
  const tr = view.state.tr;
  view.state.doc.descendants((node, pos) => {
    const src = (node.attrs as { src?: unknown } | null)?.src;
    const token = typeof src === "string" ? tokens.get(src) : undefined;
    if (token) tr.setNodeMarkup(pos, undefined, { ...node.attrs, src: token });
    return true;
  });
  if (!tr.docChanged) return false;
  // Housekeeping, not an edit: undo never brings the bytes back, and the
  // page ledger does not read it as typing at the seams around the picture
  // (corpus R279-D20: the swap of Figure 3's src, 228 positions from a page
  // seam, marked that seam edited; the paragraph was re-cut a row short and
  // kept two rows on its page where Word keeps three). Still the page's to
  // save (SAVED_WITHOUT_HISTORY_META): without it a collaborative page took
  // the swap for maintenance and never saved it -- the window drew the
  
  // 31 KB pasted picture, v3 for 90 s), so the page never left its budget.
  view.dispatch(tr.setMeta("addToHistory", false).setMeta(SAVED_WITHOUT_HISTORY_META, true));
  return true;
}

/** The sha256 (hex) of a `data:` picture's bytes, or null when it cannot be
 * read here. */
export async function dataPictureSha256(dataUrl: string): Promise<string | null> {
  const subtle = globalThis.crypto?.subtle;
  const match = /^data:[^,]*;base64,(.*)$/s.exec(dataUrl);
  if (!subtle || !match) return null;
  try {
    const binary = atob(match[1]!);
    const bytes = new Uint8Array(binary.length);
    for (let index = 0; index < binary.length; index += 1) bytes[index] = binary.charCodeAt(index);
    const digest = new Uint8Array(await subtle.digest("SHA-256", bytes));
    return Array.from(digest, (byte) => byte.toString(16).padStart(2, "0")).join("");
  } catch {
    return null;
  }
}

const PICTURE_TOKEN_PREFIX = "mrai-picture:";

export function createDocumentPictureObjectsExtension(options: {
  getPageId: () => string | undefined;
  upload?: (pageId: string, dataUrl: string) => Promise<string | null>;
  delayMs?: number;
  /** Whether this window may write the page now (its write access is held):
   * a window that may not leaves its pictures as they are. */
  canWrite?: () => boolean;
  /** A picture past the page's string bound could not be stored beside the
   * page (the page holds its placeholder, and saves everything else): said
   * once per picture and kind. `permanent`: the server's answer names other
   * bytes, no retry can store it; otherwise it is tried again every minute. */
  onPendingPictureFailed?: (failure: { permanent: boolean }) => void;
}): AnyExtension {
  const upload = options.upload ?? uploadDocumentPicture;
  return Extension.create({
    name: "documentPictureObjects",
    addProseMirrorPlugins() {
      const brought = new Set<string>();
      return [
        new Plugin({
          key: new PluginKey("documentPictureObjects"),
          // The `data:` pictures this window's own edits brought (a paste, a
          // drop, a command): only those are moved. A page that already held
          // some when it opened keeps them until a save can say it is
          // housekeeping, not the opener's edit (an autosave version and the
          // calendar's "edited" would name whoever opened it).
          appendTransaction: (transactions, oldState, newState) => {
            // A picture past the page's string bound, brought by any edit of
            // this tab's own (a paste, a command, a compression, an Undo):
            // named by its placeholder in the same step of history.
            const local = transactions.filter((tr) => {
              if (!tr.docChanged) return false;
              const sync = tr.getMeta(ySyncPluginKey) as { isChangeOrigin?: unknown } | undefined;
              return sync?.isChangeOrigin !== true;
            });
            let placing: Transaction | null = null;
            if (local.some(bringsOversizedPicture)) {
              const tr = newState.tr;
              if (placeOversizedPictures(newState.doc, tr, brought, options.getPageId())) placing = tr;
            }
            const authored = transactions.some((tr) => {
              if (!tr.docChanged || tr.getMeta("addToHistory") === false || tr.getMeta("preventUpdate") === true) return false;
              const sync = tr.getMeta(ySyncPluginKey) as { isChangeOrigin?: unknown } | undefined;
              return sync?.isChangeOrigin !== true;
            });
            if (!authored) return placing;
            const before = documentDataPictures(oldState.doc);
            for (const src of documentDataPictures(newState.doc)) if (!before.has(src)) brought.add(src);
            return placing;
          },
          view: (view) => {
            const tokens = new Map<string, string>();
            const inFlight = new Set<string>();
            const retryAt = new Map<string, number>();
            const told = new Set<string>();
            const failed = (src: string, permanent: boolean) => {
              if (pendingDocumentPictureData(src) === null) return;
              const key = `${permanent ? "permanent" : "retry"}:${src}`;
              if (told.has(key)) return;
              told.add(key);
              options.onPendingPictureFailed?.({ permanent });
            };
            let timer: ReturnType<typeof setTimeout> | null = null;
            let destroyed = false;
            const schedule = (delay = options.delayMs ?? 800) => {
              if (timer === null && !destroyed) timer = setTimeout(run, delay);
            };
            const retryLater = () => {
              setTimeout(() => { if (!destroyed) schedule(0); }, RETRY_AFTER_MS + 50);
            };
            const run = () => {
              timer = null;
              const pageId = options.getPageId();
              if (destroyed || !pageId || !view.editable || options.canWrite?.() === false) return;
              const wanted = new Set(
                [...documentDataPictures(view.state.doc), ...documentPendingPictures(view.state.doc)].filter((src) =>
                  brought.has(src),
                ),
              );
              if (wanted.size === 0) return;
              // Pictures already stored: renamed now (again, if a refused
              // transaction or an Undo brought the `data:` URI back).
              if ([...wanted].some((src) => tokens.has(src))) swapPictures(view, tokens);
              for (const src of wanted) {
                if (inFlight.size >= CONCURRENT_UPLOADS) break;
                if (tokens.has(src) || inFlight.has(src) || (retryAt.get(src) ?? 0) > Date.now()) continue;
                inFlight.add(src);
                // A placeholder's upload is of the picture it stands for.
                const picture = pendingDocumentPictureData(src) ?? src;
                void upload(pageId, picture)
                  .then(async (token) => {
                    if (!token) { retryAt.set(src, Date.now() + RETRY_AFTER_MS); retryLater(); failed(src, false); return; }
                    // Renamed only to the object holding these very bytes:
                    // the token names its object by the sha256 of its bytes.
                    const digest = await dataPictureSha256(picture);
                    if (!token.startsWith(PICTURE_TOKEN_PREFIX) || digest === null ||
                        token.slice(PICTURE_TOKEN_PREFIX.length).toLowerCase() !== digest) {
                      retryAt.set(src, Number.POSITIVE_INFINITY);
                      failed(src, true);
                      return;
                    }
                    registerDocumentPictureReferences(pageId, { src: token });
                    notePictureObjectForData(picture, token);
                    tokens.set(src, token);
                    const pendingId = pendingPictureId(src);
                    if (pendingId) void forgetAutoRecoverPendingPicture(pageId, pendingId).catch(() => undefined);
                  })
                  .catch(() => { retryAt.set(src, Date.now() + RETRY_AFTER_MS); retryLater(); failed(src, false); })
                  .finally(() => { inFlight.delete(src); schedule(0); });
              }
            };
            schedule(options.delayMs ?? 1_500);
            // A picture still on its way: leaving asks first (its bytes are
            // kept in AutoRecover too, and stored at the next opening), and the
            // page holds work its server copy lacks (lib/unsaved-work-hold).
            const pendingHere = () =>
              [...documentPendingPictures(view.state.doc)].some((src) => !tokens.has(src));
            const beforeUnload = (event: BeforeUnloadEvent) => {
              if (destroyed || !pendingHere()) return;
              event.preventDefault();
              event.returnValue = "";
            };
            const openedPageId = options.getPageId();
            const releaseHold = openedPageId
              ? registerUnsavedWorkHold(`document-pictures:${openedPageId}`, () => !destroyed && pendingHere())
              : () => undefined;
            if (typeof window !== "undefined") window.addEventListener("beforeunload", beforeUnload);
            // The pictures an earlier visit in this browser placed and could
            // not store: stored now, wherever the page still names them.
            if (openedPageId) {
              void listAutoRecoverPendingPictures(openedPageId)
                .then((kept) => {
                  if (destroyed || !kept.length) return;
                  for (const picture of kept) {
                    if (pendingDocumentPictureData(picture.placeholder) === null) {
                      notePendingDocumentPicture(picture.placeholder, picture.data);
                    }
                    brought.add(picture.placeholder);
                  }
                  schedule(0);
                })
                .catch(() => undefined);
            }
            return {
              update: (current, previous) => { if (current.state.doc !== previous.doc) schedule(); },
              destroy: () => {
                destroyed = true;
                if (timer !== null) clearTimeout(timer);
                releaseHold();
                if (typeof window !== "undefined") window.removeEventListener("beforeunload", beforeUnload);
              },
            };
          },
        }),
      ];
    },
  });
}
