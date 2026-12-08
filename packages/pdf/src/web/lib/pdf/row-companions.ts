/*!
 * MR Office - https://mroffice.ai
 * Copyright (C) 2026 MRNote. SPDX-License-Identifier: AGPL-3.0-only
 * Licensed under the GNU AGPL v3 with the additional terms in NOTICE.md.
 */
import type { JsonValue } from "@mrnote/core/web/lib/collab/json-crdt.ts";
import { pageDocumentJsonEquals } from "@mrnote/core/web/lib/page-save-acknowledgement.ts";
import { pdfCollectionEditRebased, pdfRowStepTarget } from "./row-step-target";

/** Page collections an annotation-row edit of the working copy may change
 * beside its rows (pdf_row_plan ROW_PLAN_COMPANION_KEYS): ink strokes, which
 * its ink rows are written from. */
/** The page's structure as uploaded: pages deleted, moved and added. */
export const PDF_ROW_STRUCTURE_KEYS = ["deletedPages", "pageMoves", "insertedPages"] as const;
/** A page's boxes: its crop and its size. They go together (the server
 * reads from the head's crops whether a resize meets one). */
export const PDF_ROW_PAGE_BOX_KEYS = ["cropBoxes", "pageSizes"] as const;
export const PDF_ROW_COMPANION_KEYS: ReadonlySet<string> = new Set(["inkStrokes", "formFields", "imageOverlays", "pdfDecorations",
  "pageTransforms", "textBoxEdits", "pdfFormAuthoringOperations", ...PDF_ROW_STRUCTURE_KEYS, ...PDF_ROW_PAGE_BOX_KEYS,
  "pageLabelRanges", "pdfNativeFileAttachments"]);
/** Companions that are one value, not a collection of rows with ids (the
 * document's headers, footers, watermark and page numbers; the page turns;
 * its structure; its crops and sizes; its labels; its attached files): a
 * step swaps it whole. */
export const PDF_ROW_VALUE_COMPANION_KEYS: ReadonlySet<string> = new Set(["pdfDecorations", "pageTransforms",
  "pdfFormAuthoringOperations", ...PDF_ROW_STRUCTURE_KEYS, ...PDF_ROW_PAGE_BOX_KEYS, "pageLabelRanges",
  "pdfNativeFileAttachments"]);
/** Companion collections whose entries the page's reader stamps (when
 * written, when made) and fills (keys it leaves undefined). */
export const PDF_ROW_STAMPED_COMPANION_KEYS: ReadonlySet<string> = new Set(["formFields", "pageTransforms", "pageMoves",
  "insertedPages", "textBoxEdits"]);
/** What names an entry of a companion collection (a form value its field, a
 * turn its page): an entry named explicitly in an edit's "before" is told by it. */
export const PDF_ROW_COMPANION_ENTRY_KEY: Readonly<Record<string, string>> = { formFields: "id", pageTransforms: "page" };

/** A companion as the page holds it (one it does not hold: empty; labels
 * it names none of: null, the PDF's own labels holding). */
export function pdfRowCompanionValue(key: string, value: unknown): JsonValue {
  if (key === "pdfDecorations") {
    return value && typeof value === "object" && !Array.isArray(value) ? value as JsonValue : {};
  }
  if (key === "pageLabelRanges") return Array.isArray(value) ? value as JsonValue[] : null;
  return Array.isArray(value) ? value as JsonValue[] : [];
}
/** The page's content with a row edit's rows and companions (labels it
 * names none of: the key goes, as the page holds them). */
export function pdfContentWithRowCompanions(content: Record<string, unknown>,
  companions: Readonly<Record<string, unknown>> | undefined, rows: unknown): Record<string, unknown> {
  const next: Record<string, unknown> = { ...content, ...(companions ?? {}), annotations: rows };
  if (next.pageLabelRanges === null) delete next.pageLabelRanges;
  return next;
}
/** A companion collection as a step compares it: an entry's `updatedAt` or
 * `createdAt` says when it was written, not what it is, and the deleted
 * pages are a set (the page's reader stamps, fills and sorts them). */
export function pdfRowCompanionCompared(key: string, list: readonly JsonValue[]): JsonValue[] {
  if (key === "deletedPages") {
    return [...new Set(list.map(Number).filter((page) => Number.isInteger(page)))].sort((a, b) => a - b);
  }
  if (key === "pageLabelRanges") {
    // A range without a prefix or a first value has none and starts at 1
    // (the page's reader writes them out).
    return list.map((entry) => {
      if (!entry || typeof entry !== "object" || Array.isArray(entry)) return entry;
      const range = entry as Record<string, JsonValue>;
      return { start: range.start ?? null, style: range.style ?? null, prefix: range.prefix ?? "",
        firstValue: range.firstValue ?? 1 };
    });
  }
  if (!PDF_ROW_STAMPED_COMPANION_KEYS.has(key)) return [...list];
  return list.map((entry) => {
    if (!entry || typeof entry !== "object" || Array.isArray(entry)) return entry;
    const value: Record<string, JsonValue> = {};
    for (const [name, held] of Object.entries(entry as Record<string, JsonValue | undefined>)) {
      if (name !== "updatedAt" && name !== "createdAt" && held !== undefined) value[name] = held;
    }
    return value;
  });
}
/** A companion's value once a step is undone (or redone) on what the page
 * holds now: a collection by its rows (pdfRowStepTarget), one value swapped
 * whole; undefined when what the step changed no longer stands as it left
 * it (null is a value: labels the page names none of). */
export function pdfRowCompanionStepTarget(key: string, now: unknown,
  step: Readonly<{ before: JsonValue; after: JsonValue }>, direction: "undo" | "redo"): JsonValue | undefined {
  const compared = (value: unknown): JsonValue => {
    const held = pdfRowCompanionValue(key, value);
    return Array.isArray(held) ? pdfRowCompanionCompared(key, held) : held;
  };
  if (PDF_ROW_VALUE_COMPANION_KEYS.has(key)) {
    const current = compared(now);
    const [from, to] = direction === "undo" ? [compared(step.after), compared(step.before)]
      : [compared(step.before), compared(step.after)];
    if (pageDocumentJsonEquals(from, to)) return current;
    return pageDocumentJsonEquals(current, from) ? to : undefined;
  }
  const list = (value: unknown) => compared(value) as JsonValue[];
  const current = list(now);
  const before = list(step.before);
  if (direction === "redo" && pageDocumentJsonEquals(current, before)) return list(step.after);
  return pdfRowStepTarget(current, { before, after: list(step.after) }, direction) ?? undefined;
}
/** A queued row edit's companion laid onto what the head it is planned again
 * on holds there (another window's save, an edit of this queue planned again
 * before it): as its Redo leaves it where what it changed still stands, else
 * entry by entry (pdfCollectionEditRebased: a page this window deleted and a
 * page another turned, moved or deleted both stand), the edit's own entries
 * winning. One that cannot be told entry by entry is the edit's, whole. */
export function pdfRowCompanionRebased(key: string, now: unknown,
  step: Readonly<{ before: JsonValue; after: JsonValue }>): JsonValue {
  const strict = pdfRowCompanionStepTarget(key, now, step, "redo");
  if (strict !== undefined) return strict;
  const compared = (value: unknown): JsonValue => {
    const held = pdfRowCompanionValue(key, value);
    return Array.isArray(held) ? pdfRowCompanionCompared(key, held) : held;
  };
  return pdfCollectionEditRebased(key, compared(now), { before: compared(step.before), after: compared(step.after) })
    ?? step.after;
}
export type PdfRowCompanions = Readonly<Record<string, JsonValue>>;

/** The companions a row edit still queued on the working copy keeps shown
 * over a page read in meanwhile: the page's turns, its structure, its crops
 * and sizes, its headers and footers, its labels -- one value each, which
 * the window shows from the page it holds (the copy's bytes draw the rest:
 * its rows). */
export const PDF_ROW_SHOWN_AHEAD_COMPANION_KEYS: ReadonlySet<string> = new Set(["pageTransforms",
  ...PDF_ROW_STRUCTURE_KEYS, ...PDF_ROW_PAGE_BOX_KEYS, "pdfDecorations", "pageLabelRanges"]);

/** One row edit queued on the working copy, as its companions go: its id
 * (the record its save appends), what it changed them from and to, and what
 * its revision wrote beside them (the labels it renumbered). */
export type PdfQueuedRowCompanionStep = Readonly<{ id: string; before: PdfRowCompanions; after: PdfRowCompanions;
  written?: PdfRowCompanions }>;













export function pdfContentWithQueuedRowCompanions(content: Record<string, unknown>,
  steps: readonly PdfQueuedRowCompanionStep[]): Record<string, unknown> {
  if (!steps.length) return content;
  const landed = new Set<string>();
  const journal = content.pdfNativeTransactions;
  for (const entry of Array.isArray(journal) ? journal : []) {
    if (!entry || typeof entry !== "object" || Array.isArray(entry)) continue;
    const record = entry as { id?: unknown; sourceConsolidation?: { originTransactionId?: unknown } };
    if (typeof record.id === "string") landed.add(record.id);
    const origin = record.sourceConsolidation?.originTransactionId;
    if (typeof origin === "string") landed.add(origin);
  }
  const compared = (key: string, value: unknown): JsonValue => {
    const held = pdfRowCompanionValue(key, value);
    return Array.isArray(held) ? pdfRowCompanionCompared(key, held) : held;
  };
  let next: Record<string, unknown> | null = null;
  for (const step of steps) {
    if (landed.has(step.id)) continue;
    for (const [key, after] of Object.entries(step.after)) {
      if (!PDF_ROW_SHOWN_AHEAD_COMPANION_KEYS.has(key)) continue;
      next ??= { ...content };
      const before = step.before[key];
      const laid = before !== undefined ? pdfRowCompanionRebased(key, next[key], { before, after }) : after;
      // Where the edit's value stands whole, as it wrote it (its entries
      // keep the stamps the reader gave them).
      next[key] = pageDocumentJsonEquals(compared(key, laid), compared(key, after)) ? after : laid;
    }
    for (const [key, value] of Object.entries(step.written ?? {})) {
      if (!PDF_ROW_SHOWN_AHEAD_COMPANION_KEYS.has(key)) continue;
      next ??= { ...content };
      next[key] = value;
    }
  }
  if (!next) return content;
  // Labels the page names none of: the key goes, as the page holds them.
  if (next.pageLabelRanges === null) delete next.pageLabelRanges;
  return next;
}
