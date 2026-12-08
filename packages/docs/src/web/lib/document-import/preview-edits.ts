/*!
 * MR Office - https://mroffice.ai
 * Copyright (C) 2026 MRNote. SPDX-License-Identifier: AGPL-3.0-only
 * Licensed under the GNU AGPL v3 with the additional terms in NOTICE.md.
 */
import type { Editor, JSONContent } from "@tiptap/core";
import type { Node as ProseMirrorNode } from "@tiptap/pm/model";
import { TextSelection } from "@tiptap/pm/state";
import { Transform } from "@tiptap/pm/transform";

import { MRNOTE_BLOCK_ID_ATTR, MRNOTE_SOURCE_ATTR } from "@mrnote/core/web/components/console/editor/native-document/blockIds.ts";
import { isContinuationTail, mergeSplitContinuationsJson } from "@mrnote/core/web/components/console/editor/native-document/paged/blockSplitting.ts";
import { PAGE_BLOCK_NODE } from "@mrnote/core/web/components/console/editor/native-document/paged/paginationProjectionKeys.ts";

export { PAGE_HYDRATED_ATTRIBUTE } from "./page-hydrated";

/** Marks the page edit that carries a preview's edits. */
export const PREVIEW_EDITS_META = "mrnotePreviewEdits";

const IDENTITY_ATTRS = new Set([MRNOTE_BLOCK_ID_ATTR, MRNOTE_SOURCE_ATTR]);

/** The body's blocks of a document JSON: page sheets unwrapped, a block a page
 * split cut joined again, the notes list left out. */
export function previewBodyBlocks(doc: JSONContent | null | undefined): JSONContent[] {
  const out: JSONContent[] = [];
  for (const node of (doc ? mergeSplitContinuationsJson(doc) : doc)?.content ?? []) {
    if (node.type === PAGE_BLOCK_NODE) out.push(...(node.content ?? []));
    else if (node.type !== "footnoteList") out.push(node);
  }
  return out;
}

/** A block as the author sees it: its ids are the editor's, not something they edit. */
function keyOf(node: JSONContent): string {
  return JSON.stringify(node, (key, value) => (IDENTITY_ATTRS.has(key) ? undefined : value));
}

/** A block as the author's touches name it: its kind and words (the plan's
 * blocks pass through the split cut's joining, whose JSON is not the editor's). */
function touchKey(type: string | undefined, text: string): string {
  return `${type ?? ""}|${text}`;
}









export function touchedBlockKeys(doc: ProseMirrorNode, ranges: readonly (readonly [number, number])[]): Set<string> {
  const keys = new Set<string>();
  const size = doc.content.size;
  for (const [a, b] of ranges) {
    const from = Math.max(0, Math.min(a, size));
    const to = Math.max(from, Math.min(Math.max(b, a + 1), size));
    if (to <= from) continue;
    doc.nodesBetween(from, to, (node, _pos, parent) => {
      if (parent === doc && node.type.name === PAGE_BLOCK_NODE) return true;
      if (parent === doc || parent?.type.name === PAGE_BLOCK_NODE) {
        keys.add(touchKey(node.type.name, node.textContent));
        return false;
      }
      return false;
    });
  }
  return keys;
}

/**
 * `edits` kept to what the author made: a changed or added block their
 * transactions touched (`touched`, by `touchedBlockKeys`), a removed one only
 * when they removed a block. None kept (nothing recorded, or a block a split
 * cut joined again, which has another key): all of `edits`, as before.
 */
export function authorsEdits(edits: readonly PreviewEdit[], touched: ReadonlySet<string>, removedBlocks: boolean): PreviewEdit[] {
  const kept: PreviewEdit[] = [];
  for (const edit of edits) {
    if (edit.kind === "change") {
      if (touched.has(touchKey(edit.node.type, textOfJson(edit.node)))) kept.push(edit);
    } else if (edit.kind === "insert") {
      const nodes = edit.nodes.filter((node) => touched.has(touchKey(node.type, textOfJson(node))));
      if (nodes.length) kept.push({ ...edit, nodes });
    } else if (removedBlocks) {
      kept.push(edit);
    }
  }
  return kept.length ? kept : [...edits];
}

function textOfJson(node: JSONContent): string {
  if (typeof node.text === "string") return node.text;
  return (node.content ?? []).map(textOfJson).join("");
}

function sameText(a: string, b: string): boolean {
  return a.replace(/\s+/g, " ").trim() === b.replace(/\s+/g, " ").trim();
}

export type PreviewEdit =
  /** The block at `at` (in the first pages as read) becomes `node`. */
  | { readonly kind: "change"; readonly at: number; readonly node: JSONContent }
  /** `nodes` come in after the block at `after` (-1: before the first). */
  | { readonly kind: "insert"; readonly after: number; readonly nodes: readonly JSONContent[] }
  /** The block at `at` goes. */
  | { readonly kind: "delete"; readonly at: number };

/**
 * The edits that make `edited` of `initial` (both the preview's body blocks),
 * block by block: the longest run of untouched blocks is kept, and between
 * two kept blocks the removed ones are changed into the added ones in order,
 * the rest removed or added.
 */
export function planPreviewEdits(initial: readonly JSONContent[], edited: readonly JSONContent[]): PreviewEdit[] {
  const a = initial.map(keyOf);
  const b = edited.map(keyOf);
  // Longest common subsequence over block keys (the first pages: a few hundred blocks at most).
  const rows = a.length + 1;
  const cols = b.length + 1;
  const table = new Uint32Array(rows * cols);
  for (let i = a.length - 1; i >= 0; i -= 1) {
    for (let j = b.length - 1; j >= 0; j -= 1) {
      table[i * cols + j] = a[i] === b[j] ? table[(i + 1) * cols + j + 1]! + 1 : Math.max(table[(i + 1) * cols + j]!, table[i * cols + j + 1]!);
    }
  }
  const edits: PreviewEdit[] = [];
  let i = 0;
  let j = 0;
  const flush = (removed: number[], added: JSONContent[]) => {
    const paired = Math.min(removed.length, added.length);
    for (let k = 0; k < paired; k += 1) edits.push({ kind: "change", at: removed[k]!, node: added[k]! });
    for (let k = paired; k < removed.length; k += 1) edits.push({ kind: "delete", at: removed[k]! });
    if (added.length > paired) {
      const after = paired > 0 ? removed[paired - 1]! : (removed.length > 0 ? removed[0]! - 1 : i - 1);
      edits.push({ kind: "insert", after, nodes: added.slice(paired) });
    }
  };
  while (i < a.length || j < b.length) {
    if (i < a.length && j < b.length && a[i] === b[j]) {
      i += 1;
      j += 1;
      continue;
    }
    const removed: number[] = [];
    const added: JSONContent[] = [];
    const start = i;
    while (i < a.length || j < b.length) {
      if (i < a.length && j < b.length && a[i] === b[j]) break;
      if (j >= b.length || (i < a.length && table[(i + 1) * cols + j]! >= table[i * cols + j + 1]!)) {
        removed.push(i);
        i += 1;
      } else {
        added.push(edited[j]!);
        j += 1;
      }
    }
    const before = i;
    i = start;
    flush(removed, added);
    i = before;
  }
  return edits;
}

/** What the author typed, as plain text, block by block: offered to copy when it cannot be placed. */
export function previewEditsText(edits: readonly PreviewEdit[]): string {
  const lines: string[] = [];
  for (const edit of edits) {
    if (edit.kind === "change") lines.push(textOfJson(edit.node));
    else if (edit.kind === "insert") lines.push(...edit.nodes.map(textOfJson));
  }
  return lines.filter((line) => line.trim()).join("\n\n");
}

interface PageBlock {
  /** Its first fragment (the whole block unless a page split cut it). */
  readonly node: ProseMirrorNode;
  readonly pos: number;
  /** Where its last fragment ends. */
  readonly end: number;
  readonly text: string;
}

/** The page's body blocks, a block a page split cut taken whole (its fragments
 * may sit on two sheets). */
function pageBodyBlocks(editor: Editor): PageBlock[] {
  const out: PageBlock[] = [];
  const add = (node: ProseMirrorNode, pos: number) => {
    const last = out[out.length - 1];
    if (last && isContinuationTail(node)) {
      out[out.length - 1] = { ...last, end: pos + node.nodeSize, text: last.text + node.textContent };
      return;
    }
    out.push({ node, pos, end: pos + node.nodeSize, text: node.textContent });
  };
  editor.state.doc.forEach((node, offset) => {
    if (node.type.name === PAGE_BLOCK_NODE) node.forEach((child, childOffset) => add(child, offset + 1 + childOffset));
    else if (node.type.name !== "footnoteList") add(node, offset);
  });
  return out;
}

function withoutIdentity(attrs: Record<string, unknown> | undefined): Record<string, unknown> {
  const out: Record<string, unknown> = {};
  for (const [key, value] of Object.entries(attrs ?? {})) if (!IDENTITY_ATTRS.has(key)) out[key] = value;
  return out;
}

/** A block the author added: new to the page, so its ids are drawn by the page's editor. */
function freshJson(node: JSONContent): JSONContent {
  const attrs = node.attrs ? withoutIdentity(node.attrs) : undefined;
  return {
    ...node,
    ...(attrs ? { attrs } : {}),
    ...(node.content ? { content: node.content.map(freshJson) } : {}),
  };
}

export type PreviewEditsOutcome =
  /** Made in the page, in one edit. */
  | "applied"
  /** The page does not hold every block the edits need yet (a later part still being read). */
  | "wait"
  /** A block the edits need is not the same block in the page: nothing was made. */
  | "refused";

function alignKey(type: string | undefined, text: string): string {
  return `${type ?? ""}|${text.replace(/\s+/g, " ").trim().slice(0, 240)}`;
}

/**
 * Which page block each block of the preview's first pages is: the two
 * readings' blocks paired by kind and words, in order (longest common run),
 * so a block one reading has and the other does not (a reading of the first
 * pages alone differs from the whole file's here and there) shifts nothing.
 * Only the page's leading blocks are looked at.
 */
function alignToPage(initial: readonly JSONContent[], blocks: readonly PageBlock[]): Map<number, number> {
  const a = initial.map((node) => alignKey(node.type, textOfJson(node)));
  const b = blocks.slice(0, a.length * 2 + 64).map((block) => alignKey(block.node.type.name, block.text));
  const cols = b.length + 1;
  const table = new Uint32Array((a.length + 1) * cols);
  for (let i = a.length - 1; i >= 0; i -= 1) {
    for (let j = b.length - 1; j >= 0; j -= 1) {
      table[i * cols + j] = a[i] === b[j] ? table[(i + 1) * cols + j + 1]! + 1 : Math.max(table[(i + 1) * cols + j]!, table[i * cols + j + 1]!);
    }
  }
  const pairs = new Map<number, number>();
  let i = 0;
  let j = 0;
  while (i < a.length && j < b.length) {
    if (a[i] === b[j]) {
      pairs.set(i, j);
      i += 1;
      j += 1;
    } else if (table[(i + 1) * cols + j]! >= table[i * cols + j + 1]!) {
      i += 1;
    } else {
      j += 1;
    }
  }
  return pairs;
}

/**
 * Pages a first-pages preview's edits are being handed over to
 * (DocxFirstPagesPreview's hand-over, by page id, counted). The page's own
 * type-ahead (NoteEditor: the keys its window held while it opened) waits for
 * them: a held key typed into the page first changed the block the preview's
 * edits were planned against, and the hand-over refused them all (R507-D23,
 * sp41: the cover table read "⑲D1.3…" in the page, "D1.3…" in the preview;
 * ①–⑱ given back). The preview's edits go in first, its caret placed, and the
 * held keys after them. ``window.__docsPreviewHandOverFirstOff``: as before.
 */
const handOversPending = new Map<string, number>();

export function notePreviewHandOver(pageId: string, pending: boolean): void {
  const count = (handOversPending.get(pageId) ?? 0) + (pending ? 1 : -1);
  if (count > 0) handOversPending.set(pageId, count);
  else handOversPending.delete(pageId);
}

export function previewHandOverPending(pageId: string | null | undefined): boolean {
  if (!pageId || !handOversPending.has(pageId)) return false;
  try {
    return (window as Window & { __docsPreviewHandOverFirstOff?: boolean }).__docsPreviewHandOverFirstOff !== true;
  } catch {
    return true;
  }
}

/**
 * Makes `edits` (of the preview's first pages `initial`) in the page's
 * `editor`, in one transaction from the last block back, or nothing at all.
 */
export function applyPreviewEdits(
  editor: Editor,
  initial: readonly JSONContent[],
  edits: readonly PreviewEdit[],
  /** Filled, when made, with where the last edited block ends in the page (the caret's place to go on). */
  out?: { focusAt?: number; reason?: string; madeBy?: string[] },
  /** The author's caret in the preview: the body block it is in (by its order
   * among the preview's blocks) and its place inside that block. */
  caret?: { at: number; offset: number } | null,
): PreviewEditsOutcome {
  if (edits.length === 0) return "applied";
  const pageBlocks = pageBodyBlocks(editor);
  const pairs = alignToPage(initial, pageBlocks);
  const needed = new Set<number>();
  for (const edit of edits) {
    if (edit.kind === "insert") {
      if (edit.after >= 0) needed.add(edit.after);
      else if (initial.length > 0) needed.add(0);
    } else {
      needed.add(edit.at);
    }
  }
  // Every block the edits need, paired with its page block; one not paired yet
  // waits while the page may still be reading the part that holds it.
  const unpaired = [...needed].filter((at) => !pairs.has(at));
  if (unpaired.length) {
    // One the page has passed already (a later block of the preview is in it)
    // is another block there, not one still to come.
    const lastPaired = Math.max(-1, ...pairs.keys());
    if (out) out.reason = `unpaired ${unpaired.join(",")} (last paired ${lastPaired}, page ${pageBlocks.length})`;
    if (unpaired.some((at) => at < lastPaired)) return "refused";
    return pageBlocks.length < initial.length + 16 ? "wait" : "refused";
  }
  // The page's block for each of the preview's: by the pairing.
  const blocks: PageBlock[] = [];
  for (const [at, to] of pairs) blocks[at] = pageBlocks[to]!;
  for (const at of needed) {
    const page = blocks[at]!;
    const read = initial[at];
    if (!read || page.node.type.name !== read.type || !sameText(page.text, textOfJson(read))) {
      if (out) out.reason = `not the same block ${at}: ${page.node.type.name}/${read?.type}`;
      return "refused";
    }
  }
  const schema = editor.schema;
  const tr = editor.state.tr;
  try {
    // From the last block back, so every earlier position still holds.
    const ordered = [...edits].sort((x, y) => anchorOf(y) - anchorOf(x) || orderOf(y) - orderOf(x));
    for (const edit of ordered) {
      if (edit.kind === "change") {
        const page = blocks[edit.at]!;
        const from = tr.mapping.map(page.pos);
        const read = initial[edit.at]!;
        const attrs: Record<string, unknown> = { ...(page.node.attrs as Record<string, unknown>) };
        // Only the attrs the author changed, over the page's own.
        const before = withoutIdentity(read.attrs);
        for (const [key, value] of Object.entries(withoutIdentity(edit.node.attrs))) {
          if (JSON.stringify(before[key]) !== JSON.stringify(value)) attrs[key] = value;
        }
        for (const key of Object.keys(before)) if (!(key in (edit.node.attrs ?? {}))) delete attrs[key];
        const made = schema.nodeFromJSON({ ...edit.node, attrs });
        const current = tr.doc.nodeAt(from);
        // The same block with other words (what typing makes): only the words
        // that differ are replaced, as typing them in the page would. Replaced
        // whole, a page that tracks changes marked every word of the block
        // deleted and inserted a whole second copy; the caret then stood in
        // the deleted copy and the next keys went into the deletion (R404,
        // which tracks changes: sp19 a12c3 lost a key and typed the rest into
        // the deleted copy).
        //
        // Never a structure the author did not make (sp57 fin507l2, R507-D23:
        // the page's cover table rows are marked otherwise than the preview's
        // read of them, the difference was fitted in with new cells, and every
        // row of the table was saved a cell more -- a column more in the Word
        // file downloaded). What the author did not reshape keeps the page's
        // shape: the difference is made where it fits as it is, else in the
        // paragraphs the author typed in alone, else not at all.
        const readNode = schema.nodeFromJSON(freshJson(read));
        const reshaped = blockShape(readNode) !== blockShape(made);
        const start = current && current.sameMarkup(made) ? made.content.findDiffStart(current.content) : undefined;
        if (current && start === null) {
          // Nothing of it differs here.
          continue;
        }
        if (current && typeof start === "number") {
          let { a: endMade, b: endPage } = made.content.findDiffEnd(current.content)!;
          const overlap = start - Math.min(endMade, endPage);
          if (overlap > 0) {
            endMade += overlap;
            endPage += overlap;
          }
          const slice = made.slice(start, endMade);
          let fits = false;
          try {
            const trial = new Transform(tr.doc).replace(from + 1 + start, from + 1 + endPage, slice);
            const result = trial.doc.nodeAt(from);
            fits = Boolean(result) && sameText(result!.textContent, made.textContent) &&
              blockShape(result!) === (reshaped ? blockShape(made) : blockShape(current));
          } catch {
            fits = false;
          }
          if (fits) {
            tr.replace(from + 1 + start, from + 1 + endPage, slice);
            continue;
          }
        }
        if (current && !reshaped) {
          const trial = new Transform(tr.doc);
          if (typedInParagraphs(trial, from, current, readNode, made)) {
            const result = trial.doc.nodeAt(from);
            if (result && blockShape(result) === blockShape(current) && sameText(result.textContent, made.textContent)) {
              typedInParagraphs(tr, from, current, readNode, made);
              if (out) out.madeBy = [...(out.madeBy ?? []), `paragraphs ${edit.at}`];
              continue;
            }
          }
        } else if (current && blockShape(current) === blockShape(readNode) && sameBlockAttrs(current, readNode)) {
          // Reshaped by the author (a paragraph more, a row less), on a page
          // block read as the preview read it, nothing of the page's own on it.
          tr.replaceWith(from, tr.mapping.map(page.end, -1), made);
          if (out) out.madeBy = [...(out.madeBy ?? []), `whole ${edit.at}`];
          continue;
        }
        // Neither: the page's block stays as it is, and the words typed are
        // given back (the hand-over refused), never made into another shape.
        if (out) out.reason = `kept the page's block ${edit.at}: ${reshaped ? "reshaped" : "typed"} words would not fit its ${current?.type.name ?? "-"} as it is`;
        return "refused";
      } else if (edit.kind === "delete") {
        const page = blocks[edit.at]!;
        const from = tr.mapping.map(page.pos);
        tr.delete(from, tr.mapping.map(page.end, -1));
      } else {
        const made = edit.nodes.map((node) => schema.nodeFromJSON(freshJson(node)));
        const at = edit.after >= 0
          ? tr.mapping.map(blocks[edit.after]!.end)
          : tr.mapping.map(blocks[0]!.pos);
        tr.insert(at, made);
      }
    }
  } catch (error) {
    if (out) out.reason = `not made: ${String(error).slice(0, 120)}`;
    return "refused";
  }
  tr.setMeta(PREVIEW_EDITS_META, true);
  if (out) {
    const last = edits.reduce((a, b) => (anchorOf(b) > anchorOf(a) ? b : a));
    const block = blocks[last.kind === "insert" ? Math.max(0, last.after) : last.at];
    // The end of what the edit made there: a replaced block's end maps to the
    // start of its replacement read backwards (`-1`), which put the caret
    // before the block, and the next keys went before the words typed in the
    
    if (block) out.focusAt = Math.max(0, tr.mapping.map(block.end, 1) - 1);
    // One block changed, the caret in it: the caret goes where it was in it.
    const only = edits.length === 1 && edits[0]!.kind === "change" ? edits[0]! : null;
    if (only && caret && caret.at === (only as { at: number }).at && block) {
      const start = tr.mapping.map(block.pos, -1);
      const made = tr.doc.nodeAt(start);
      if (made && caret.offset > 0 && caret.offset < made.nodeSize) out.focusAt = start + caret.offset;
    }
  }
  // The caret goes there in this very transaction, so that what the page
  // appends to it (a tracked change's kept deletion, a rebalance) carries it
  // along; the place read back after is where the author goes on.
  if (out?.focusAt !== undefined) {
    try {
      tr.setSelection(TextSelection.near(tr.doc.resolve(Math.min(out.focusAt, tr.doc.content.size))));
    } catch {
      // A place the page cannot hold a caret at: its own selection stays.
    }
  }
  editor.view.dispatch(tr);
  if (out?.focusAt !== undefined) out.focusAt = editor.state.selection.head;
  return "applied";
}

/** A block's shape: its node kinds down to its paragraphs (text blocks), no
 * attrs, no words. The hand-over keeps it unless the author changed it. */
export function blockShape(node: ProseMirrorNode): string {
  if (node.isTextblock || node.isLeaf) return node.type.name;
  const kids: string[] = [];
  node.forEach((child) => kids.push(blockShape(child)));
  return `${node.type.name}(${kids.join(" ")})`;
}

function textblocksOf(node: ProseMirrorNode): { node: ProseMirrorNode; pos: number }[] {
  // A paragraph block is its own one paragraph (-1: its own place, before its content).
  if (node.isTextblock) return [{ node, pos: -1 }];
  const out: { node: ProseMirrorNode; pos: number }[] = [];
  node.descendants((child, pos) => {
    if (child.isTextblock) {
      out.push({ node: child, pos });
      return false;
    }
    return true;
  });
  return out;
}

/** The block-level nodes of two blocks of one shape carry the same attrs
 * (identity aside): made whole, the page's block loses none of its own. */
function sameBlockAttrs(a: ProseMirrorNode, b: ProseMirrorNode): boolean {
  const attrsOf = (node: ProseMirrorNode) => {
    const out: string[] = [JSON.stringify(withoutIdentity(node.attrs as Record<string, unknown>))];
    node.descendants((child) => {
      if (child.isInline) return false;
      out.push(JSON.stringify(withoutIdentity(child.attrs as Record<string, unknown>)));
      return !child.isTextblock;
    });
    return out;
  };
  const x = attrsOf(a);
  const y = attrsOf(b);
  return x.length === y.length && x.every((value, index) => value === y[index]);
}

/**
 * The author's typing in `made` (the preview's block, of `read`'s shape) made
 * in the page's `current` block at `from`, paragraph by paragraph: only the
 * words (and paragraph attrs) of the paragraphs the author changed, each in
 * the page's paragraph that reads as the preview's did -- by place where the
 * page's block is of the read's shape, else by the words of the paragraphs
 * that have words (one the page splits off later sheets ends the count).
 * False, and nothing done, when a changed paragraph has no such page paragraph.
 */
function typedInParagraphs(target: Transform, from: number, current: ProseMirrorNode, read: ProseMirrorNode, made: ProseMirrorNode): boolean {
  const readParas = textblocksOf(read);
  const madeParas = textblocksOf(made);
  const pageParas = textblocksOf(current);
  if (readParas.length !== madeParas.length) return false;
  const toPage = new Map<number, number>();
  if (blockShape(current) === blockShape(read)) {
    readParas.forEach((_para, index) => toPage.set(index, index));
  } else {
    const readWords = readParas.map((para, index) => ({ index, text: para.node.textContent })).filter((para) => para.text.trim());
    const pageWords = pageParas.map((para, index) => ({ index, text: para.node.textContent })).filter((para) => para.text.trim());
    if (pageWords.length > readWords.length) return false;
    for (let k = 0; k < pageWords.length; k += 1) {
      if (!sameText(pageWords[k]!.text, readWords[k]!.text)) return false;
      toPage.set(readWords[k]!.index, pageWords[k]!.index);
    }
  }
  const changes: { page: { node: ProseMirrorNode; pos: number }; made: ProseMirrorNode; read: ProseMirrorNode }[] = [];
  for (let index = 0; index < madeParas.length; index += 1) {
    const before = readParas[index]!.node;
    const after = madeParas[index]!.node;
    const sameWords = before.content.eq(after.content);
    const sameAttrs = JSON.stringify(withoutIdentity(before.attrs as Record<string, unknown>)) === JSON.stringify(withoutIdentity(after.attrs as Record<string, unknown>));
    if (sameWords && sameAttrs && before.type === after.type) continue;
    const at = toPage.get(index);
    if (at === undefined || before.type !== after.type) return false;
    changes.push({ page: pageParas[at]!, made: after, read: before });
  }
  // From the last back, so every earlier place still holds.
  changes.sort((x, y) => y.page.pos - x.page.pos);
  // A container's own attrs the author changed (made carries the page's with them).
  if (!current.isTextblock && !current.hasMarkup(made.type, made.attrs, current.marks)) target.setNodeMarkup(from, undefined, made.attrs);
  for (const change of changes) {
    const at = from + 1 + change.page.pos;
    const page = change.page.node;
    const stepsBefore = target.steps.length;
    const start = change.made.content.findDiffStart(page.content);
    if (start !== null) {
      let { a: endMade, b: endPage } = change.made.content.findDiffEnd(page.content)!;
      const overlap = start - Math.min(endMade, endPage);
      if (overlap > 0) {
        endMade += overlap;
        endPage += overlap;
      }
      target.replace(at + 1 + start, at + 1 + endPage, change.made.slice(start, endMade));
    }
    const before = withoutIdentity(change.read.attrs as Record<string, unknown>);
    const changed = Object.entries(withoutIdentity(change.made.attrs as Record<string, unknown>))
      .filter(([key, value]) => JSON.stringify(before[key]) !== JSON.stringify(value));
    if (changed.length) target.setNodeMarkup(target.mapping.slice(stepsBefore).map(at), undefined, { ...(page.attrs as Record<string, unknown>), ...Object.fromEntries(changed) });
  }
  return true;
}

function anchorOf(edit: PreviewEdit): number {
  return edit.kind === "insert" ? edit.after + 0.5 : edit.at;
}

function orderOf(edit: PreviewEdit): number {
  return edit.kind === "insert" ? 1 : 0;
}
