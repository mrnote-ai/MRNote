/*!
 * MR Office - https://mroffice.ai
 * Copyright (C) 2026 MRNote. SPDX-License-Identifier: AGPL-3.0-only
 * Licensed under the GNU AGPL v3 with the additional terms in NOTICE.md.
 */
import type { PageItem } from "@mrnote/core/web/lib/notebook-sdk.ts";
import { pageDocumentJsonEquals } from "@mrnote/core/web/lib/page-save-acknowledgement.ts";
import { mergePageDocumentDelta, type PageContentDocument } from "@mrnote/core/web/hooks/usePageContentSync.ts";

const EMPTY_SLICES: Record<string, string | null> = {
  formFields: "form_fields", pageTransforms: "page_transforms", deletedPages: "deleted_pages",
  insertedPages: "inserted_pages", pageMoves: "page_moves", textBoxEdits: "text_box_edits",
  imageOverlays: "image_overlays", inkStrokes: "ink_strokes", pageSizes: null,
  cropBoxes: "crop_boxes", pdfFormAuthoringOperations: null,
};

function notesById(content: Record<string, unknown>): Record<string, Record<string, unknown>> | null {
  if (content.annotations !== undefined && !Array.isArray(content.annotations)) return null;
  const result: Record<string, Record<string, unknown>> = Object.create(null);
  for (const note of (content.annotations ?? []) as unknown[]) {
    if (!note || typeof note !== "object" || Array.isArray(note)) return null;
    const value = note as Record<string, unknown>;
    if (typeof value.id !== "string" || !value.id || Object.hasOwn(result, value.id)) return null;
    result[value.id] = value;
  }
  return result;
}

function withoutNotes(content: Record<string, unknown>, peers: Record<string, unknown>[]): Record<string, unknown> {
  return Object.fromEntries(Object.entries(content).filter(([key, value]) => {
    if (key === "annotations") return false;
    if (!Object.hasOwn(EMPTY_SLICES, key) || !Array.isArray(value) || value.length !== 0) return true;
    const alias = EMPTY_SLICES[key];
    return alias !== null && peers.some(peer => Object.hasOwn(peer, alias));
  }));
}

/** Semantic admission only. The caller must separately authenticate the actual
 * ResourceVersion bytes and install its prepared reader before acknowledging. */
export function preparePdfOrdinaryNoteRefresh(
  sourcePage: PageItem, incoming: PageItem, live: Record<string, unknown>,
): PageContentDocument | null {
  const before = sourcePage.content_json;
  const after = incoming.content_json;
  if (!before || !after || sourcePage.id !== incoming.id ||
    sourcePage.notebook_id !== incoming.notebook_id || sourcePage.title !== incoming.title ||
    sourcePage.page_type !== "pdf" || incoming.page_type !== "pdf" ||
    !Number.isSafeInteger(sourcePage.content_version) || Number(sourcePage.content_version) < 1 ||
    !Number.isSafeInteger(incoming.content_version) || Number(incoming.content_version) <= Number(sourcePage.content_version) ||
    typeof before.dataItemId !== "string" || before.dataItemId !== after.dataItemId) return null;
  const peers = [before, after, live];
  const native = withoutNotes(before, peers);
  if (!pageDocumentJsonEquals(native, withoutNotes(after, peers)) ||
    !pageDocumentJsonEquals(native, withoutNotes(live, peers))) return null;
  const oldNotes = notesById(before), nextNotes = notesById(after), liveNotes = notesById(live);
  if (!oldNotes || !nextNotes || !liveNotes) return null;
  for (const id of new Set([...Object.keys(oldNotes), ...Object.keys(nextNotes)])) {
    if (pageDocumentJsonEquals(oldNotes[id], nextNotes[id])) continue;
    for (const note of [oldNotes[id], nextNotes[id]]) {
      if (!note) continue;
      // This entrance cannot adopt another native writer's metadata as notes.
      if (note.managedMarkup || note.managedProofing || note.nativeSource ||
        (typeof note.text === "string" && note.text.startsWith("[[MRNOTE_") &&
          !note.text.startsWith("[[MRNOTE_NATIVE_NOTE_V1|"))) return null;
    }
    if (!pageDocumentJsonEquals(liveNotes[id], oldNotes[id]) &&
      !pageDocumentJsonEquals(liveNotes[id], nextNotes[id])) return null;
  }
  return mergePageDocumentDelta(live as PageContentDocument, after as PageContentDocument, before as PageContentDocument);
}











export function pdfOrdinaryPeerRefreshPlan(input: {
  sourcePage: PageItem; incoming: PageItem; live: Record<string, unknown>;
  requestedVersion: number; reloadedVersion: number | null;
}): { kind: "settled" } | { kind: "merge"; content: PageContentDocument } | { kind: "reload" } | { kind: "wait" } {
  const { sourcePage, incoming, live, requestedVersion, reloadedVersion } = input;
  const version = Number(incoming.content_version);
  if (!(version > Number(sourcePage.content_version))) return { kind: "settled" };
  if (version < requestedVersion) return { kind: "wait" };
  const content = preparePdfOrdinaryNoteRefresh(sourcePage, incoming, live);
  if (content) return { kind: "merge", content };
  return reloadedVersion === version ? { kind: "wait" } : { kind: "reload" };
}










export function pdfReaderCatchUpRoute(input: {
  /** The revision the reader was given its source under. */
  readerRevision: number | string | null | undefined;
  /** The page version whose bytes it is to show. */
  version: number;
}): "stage" | "url" {
  const shown = input.readerRevision;
  return typeof shown === "number" && Number.isSafeInteger(shown) && shown >= input.version ? "url" : "stage";
}

















export function pdfOrdinaryPeerReaderRoute(input: {
  requestedVersion: number;
  pageVersion: number;
  /** The page carries a receipt of a saved version (not the upload). */
  hasAcceptedReceipt: boolean;
  /** The reader's tuple names the accepted version's bytes. */
  readerAtAccepted: boolean;
  /** The reader shows this window's working copy. */
  copyCoversReader: boolean;
  /** The copy's saved base is the accepted version's bytes. */
  copyStandsOnAccepted: boolean;
  /** This accepted version's catch-up threw. */
  catchUpFailed: boolean;
}): { kind: "catch-up" | "settled" | "wait-for-copy" | "refresh"; byReload: boolean } {
  const ahead = input.requestedVersion > input.pageVersion;
  const byReload = input.copyCoversReader || (input.catchUpFailed && ahead);
  const behind = input.hasAcceptedReceipt && !input.readerAtAccepted;
  if (behind && !byReload) return { kind: "catch-up", byReload };
  if (!ahead) {
    return { kind: behind && input.copyCoversReader && !input.copyStandsOnAccepted ? "wait-for-copy" : "settled", byReload };
  }
  return { kind: "refresh", byReload };
}
















export function pdfPeerVersionPassesPendingCopy(input: {
  requestedVersion: number;
  /** The queue's failure is the peer's version. */
  failedOnPeerVersion: boolean;
  saving: boolean;
  /** This copy's peer-version rebase is running. */
  rebasing: boolean;
  /** The page version that rebase stands the copy on (null: not known yet). */
  rebaseVersion: number | null;
}): boolean {
  if (input.failedOnPeerVersion && !input.saving) return true;
  if (!input.rebasing) return false;
  return input.rebaseVersion === null || input.requestedVersion <= input.rebaseVersion;
}

/** A queue the page left behind: its edits unsaved, failing for a reason
 * of its own (not the peer's version), on a saved base the page no longer
 * names -- the page's receipt is another file of the same resource, and not
 * one the queue wrote. Its copy is not writable there and its retry asked
 * only that, for good (rw0148: "copy not writable" every 8 s for minutes).
 * Such a queue is named for the peer's version and stood on the page's. */
export function pdfNativeQueueLeftBehindByPage(input: {
  pending: number;
  saving: boolean;
  failure: string | null;
  peerVersionFailure: string;
  writable: boolean;
  savedResourceId: string;
  savedSha256: string;
  /** What the queue wrote or is writing (its publication, its first edit). */
  ownOutputSha256: readonly (string | null | undefined)[];
  receipt: { resourceId?: string | null; outputSha256?: string | null; resourceVersionId?: string | null } | null;
}): boolean {
  if (!input.pending || input.saving || !input.failure || input.failure === input.peerVersionFailure ||
    input.writable) return false;
  const output = input.receipt?.outputSha256?.toLowerCase();
  if (!output || !input.receipt?.resourceVersionId || input.receipt.resourceId !== input.savedResourceId) return false;
  if (output === input.savedSha256.toLowerCase()) return false;
  return !input.ownOutputSha256.some((sha) => typeof sha === "string" && sha.toLowerCase() === output);
}
