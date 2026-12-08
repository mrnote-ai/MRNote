/*!
 * MR Office - https://mroffice.ai
 * Copyright (C) 2026 MRNote. SPDX-License-Identifier: AGPL-3.0-only
 * Licensed under the GNU AGPL v3 with the additional terms in NOTICE.md.
 */
/**
 * A field is deleted whole, never by half.
 *
 * A field whose result spans paragraphs is no atom of the page: its first and
 * last paragraphs carry its begin and end (`source.nativeFieldSpan`), and the
 * save writes the field characters from the package. A selection that took
 * only one of them (a section deleted from the middle of a carrier field's
 * result, corpus R572-D21 / R557-D39) left the other on the page, and the
 * save moved the lone end to a later paragraph: the field's result grew.
 *
 * Word, asked to delete a range over only a field's begin or only its end,
 * widens the range to the whole field (Range.Delete and Selection.Delete
 * alike; a range over its result alone, separator included, is deleted as
 * words: office-truth rr74-halffield A2/A3/B1/B2/B4/B5, rr74-halffield2 C2).
 * Backspace right after a field's end first selects the field, the second
 * Backspace deletes it; Delete right before its begin deletes it at once
 * (rr74-halffield2 K1-K6). So the page now:
 *  - widens a selection over one of a cross-paragraph field's marks to the
 *    whole field (the selection itself, so a deletion, typing over it, a
 *    paste or a cut all take the whole field), and a selection inside the
 *    result is left as it is;
 *  - selects the field on Backspace right after its end, and deletes it on
 *    Delete right before its begin; a single-paragraph field (a PAGE atom,
 *    `documentField`) likewise -- pictures, equations and other atoms keep
 *    their own keys;
 *  - leaves an input method's composition alone (no widening, no keys);
 *  - takes the deleted field's marks off the paragraphs a deletion leaves,
 *    so no begin stays behind without its end.
 * Switch: `window.__docsHalfFieldSelectionOff = true` (as before).
 */
import { Extension } from "@tiptap/core";
import type { Node as ProseMirrorNode } from "@tiptap/pm/model";
import { NodeSelection, Plugin, PluginKey, TextSelection, type EditorState, type Transaction } from "@tiptap/pm/state";
import { ReplaceStep } from "@tiptap/pm/transform";
import type { EditorView } from "@tiptap/pm/view";

import { DOCUMENT_FIELD_NODE_NAME } from "@mrnote/core/web/components/console/editor/native-document/documentFieldValues.ts";
import { joinedFieldSpansKey } from "./joinedParagraphFieldSpans";

type FieldSpan = { role?: unknown; at?: unknown; offset?: unknown; then?: unknown; thenAt?: unknown };

/** A field whose begin and end stand in two different paragraphs. */
export type CrossParagraphField = {
  /** Position of its begin (the field's first character). */
  begin: number;
  /** Position of its end (right after its last character). */
  end: number;
  /** Positions of the paragraphs that carry the begin and the end. */
  beginBlock: number;
  endBlock: number;
};

export function halfFieldSelectionOn(): boolean {
  return (
    typeof window === "undefined" ||
    (window as Window & { __docsHalfFieldSelectionOff?: boolean }).__docsHalfFieldSelectionOff !== true
  );
}

function fieldSpanOf(node: ProseMirrorNode): FieldSpan | null {
  const source = node.attrs?.source as { nativeFieldSpan?: unknown } | null | undefined;
  const span = source?.nativeFieldSpan;
  return span && typeof span === "object" && !Array.isArray(span) ? (span as FieldSpan) : null;
}

/**
 * The page's cross-paragraph fields, begin paired with the next end (nested
 * fields inside out). A begin is placed by its `at`: "end" at the paragraph's
 * end, "within" at its `offset`, otherwise at the paragraph's start; an end
 * at the paragraph's start for `at: "start"`, otherwise at its end. A field
 * whose begin and end stand in one paragraph is no concern here.
 */
export function crossParagraphFields(doc: ProseMirrorNode): CrossParagraphField[] {
  const open: Array<{ pos: number; block: number }> = [];
  const fields: CrossParagraphField[] = [];
  doc.descendants((node, pos) => {
    if (!node.isTextblock) return true;
    const span = fieldSpanOf(node);
    if (!span) return false;
    const start = pos + 1;
    const end = start + node.content.size;
    const beginAt = (at: unknown, offset: unknown) =>
      at === "end"
        ? end
        : at === "within" && typeof offset === "number" && Number.isFinite(offset)
          ? Math.min(end, start + Math.max(0, Math.floor(offset)))
          : start;
    if (span.role === "begin") {
      open.push({ pos: beginAt(span.at, span.offset), block: pos });
    } else if (span.role === "end") {
      const opened = open.pop();
      const at = span.at === "start" ? start : end;
      if (opened && opened.block !== pos && opened.pos <= at) {
        fields.push({ begin: opened.pos, end: at, beginBlock: opened.block, endBlock: pos });
      }
      if (span.then) open.push({ pos: beginAt(span.thenAt, undefined), block: pos });
    }
    return false;
  });
  return fields;
}

/** Whether the range from..to takes the mark at `at` (the character there). */
const takes = (from: number, to: number, at: number) => from <= at && at < to;

/**
 * The range a selection from..to deletes: widened to every cross-paragraph
 * field one of whose marks it takes and the other not, until none is left
 * half taken. A range over a field's result alone is left as it is.
 */
export function wholeFieldRange(
  fields: readonly CrossParagraphField[],
  from: number,
  to: number,
): { from: number; to: number } {
  let a = from;
  let b = to;
  for (let pass = 0; pass < 8; pass += 1) {
    let widened = false;
    for (const field of fields) {
      const begin = takes(a, b, field.begin);
      const end = takes(a, b, field.end);
      if (begin && !end && b < field.end) {
        b = field.end;
        widened = true;
      } else if (end && !begin && a > field.begin) {
        a = field.begin;
        widened = true;
      }
    }
    if (!widened) break;
  }
  return { from: a, to: b };
}

const halfFieldSelectionKey = new PluginKey("halfFieldSelection");

function fieldAtomBefore(state: EditorState): { pos: number; node: ProseMirrorNode } | null {
  const { $from, empty } = state.selection;
  if (!empty) return null;
  const node = $from.nodeBefore;
  return node && node.type.name === DOCUMENT_FIELD_NODE_NAME ? { pos: $from.pos - node.nodeSize, node } : null;
}

function fieldAtomAfter(state: EditorState): { pos: number; node: ProseMirrorNode } | null {
  const { $from, empty } = state.selection;
  if (!empty) return null;
  const node = $from.nodeAfter;
  return node && node.type.name === DOCUMENT_FIELD_NODE_NAME ? { pos: $from.pos, node } : null;
}

/** Backspace right after a field's end: select the field (the next one deletes it). */
export function selectFieldBeforeCaret(view: EditorView): boolean {
  const { state } = view;
  // An input method composing: its keys are its own (never cut into).
  if (!halfFieldSelectionOn() || view.composing || !state.selection.empty) return false;
  const caret = state.selection.from;
  const field = crossParagraphFields(state.doc).find((candidate) => candidate.end === caret);
  if (field) {
    view.dispatch(state.tr.setSelection(TextSelection.create(state.doc, field.begin, field.end)).scrollIntoView());
    return true;
  }
  const atom = fieldAtomBefore(state);
  if (atom) {
    view.dispatch(state.tr.setSelection(NodeSelection.create(state.doc, atom.pos)).scrollIntoView());
    return true;
  }
  return false;
}

/** Delete right before a field's begin: delete the whole field. */
export function deleteFieldAfterCaret(view: EditorView): boolean {
  const { state } = view;
  // An input method composing: its keys are its own (never cut into).
  if (!halfFieldSelectionOn() || view.composing || !state.selection.empty) return false;
  const caret = state.selection.from;
  const field = crossParagraphFields(state.doc).find((candidate) => candidate.begin === caret);
  if (field) {
    view.dispatch(state.tr.delete(field.begin, field.end).scrollIntoView());
    return true;
  }
  const atom = fieldAtomAfter(state);
  if (atom) {
    view.dispatch(state.tr.delete(atom.pos, atom.pos + atom.node.nodeSize).scrollIntoView());
    return true;
  }
  return false;
}

/** The keys, ahead of the editor's own Backspace / Delete. */
export const HalfFieldKeys = Extension.create({
  name: "halfFieldKeys",
  priority: 1000,
  addKeyboardShortcuts() {
    return {
      Backspace: ({ editor }) => selectFieldBeforeCaret(editor.view),
      Delete: ({ editor }) => deleteFieldAfterCaret(editor.view),
    };
  },
});

/** The joined paragraph at `at` keeps no begin of the field deleted there
 * (a chained begin after the field before's end: only the begin goes). */
function clearDeletedFieldBegin(tr: Transaction, at: number): void {
  const $at = tr.doc.resolve(Math.max(0, Math.min(at, tr.doc.content.size)));
  let depth = $at.depth;
  while (depth > 0 && !$at.node(depth).isTextblock) depth -= 1;
  if (depth < 1) return;
  const block = $at.node(depth);
  const span = fieldSpanOf(block);
  if (!span) return;
  const source = block.attrs.source as Record<string, unknown>;
  let next: Record<string, unknown> | null = null;
  if (span.role === "begin") {
    next = { ...source };
    delete next.nativeFieldSpan;
  } else if (span.role === "end" && span.then) {
    const kept: Record<string, unknown> = { ...(span as Record<string, unknown>) };
    delete kept.then;
    delete kept.thenAt;
    next = { ...source, nativeFieldSpan: kept };
  }
  if (next) tr.setNodeMarkup($at.before(depth), undefined, { ...block.attrs, source: next }, block.marks);
}

/** The selection widened, and a deleted field's marks taken off. */
export const HalfFieldSelection = Extension.create({
  name: "halfFieldSelection",
  addProseMirrorPlugins() {
    // This editor's view, to leave an input method's composition alone, and
    // the joined paragraphs whose deleted field's marks wait for it to end.
    let editorView: EditorView | null = null;
    let pending: number[] = [];
    return [
      new Plugin({
        key: halfFieldSelectionKey,
        view(view) {
          editorView = view;
          return { destroy: () => void (editorView = null) };
        },
        appendTransaction(transactions, _oldState, newState) {
          if (!halfFieldSelectionOn()) {
            pending = [];
            return null;
          }
          // While an input method composes (Chinese, Japanese ...), a selection
          // across a field is typed over as any other: widening it, or taking
          // marks off under the composition, would break the composition --
          // the marks go once it ends.
          const composing =
            editorView?.composing === true || transactions.some((tr) => tr.getMeta("composition") !== undefined);
          if (pending.length) {
            const maps = transactions.flatMap((each) => each.mapping.maps);
            pending = pending.map((at) => maps.reduce((pos, map) => map.map(pos, -1), at));
          }
          // Another client's change (the room) and Undo/Redo hold the page as written.
          if (
            transactions.some(
              (tr) =>
                tr.getMeta("y-sync$") !== undefined ||
                tr.getMeta("history$") !== undefined ||
                tr.getMeta(halfFieldSelectionKey) !== undefined,
            )
          ) {
            return null;
          }
          let tr: Transaction | null = null;
          // 1. A deletion that took a whole cross-paragraph field leaves none
          // of its marks: the paragraph it joined into keeps no begin of it.
          const cleared: number[] = [];
          if (transactions.some((each) => each.docChanged)) {
            const maps = transactions.flatMap((each) => each.mapping.maps);
            let index = 0;
            for (const each of transactions) {
              each.steps.forEach((step, own) => {
                if (!(step instanceof ReplaceStep)) return;
                const { from, to } = step as unknown as { from: number; to: number };
                const doc = each.docs[own];
                if (from >= to || !doc) return;
                for (const field of crossParagraphFields(doc)) {
                  if (field.begin < from || field.end > to) continue;
                  let at = from;
                  for (const map of maps.slice(index + own)) at = map.map(at, -1);
                  cleared.push(at);
                }
              });
              index += each.steps.length;
            }
          }
          if (composing) {
            pending.push(...cleared);
            return null;
          }
          for (const at of [...pending, ...cleared]) {
            tr ??= newState.tr;
            clearDeletedFieldBegin(tr, at);
          }
          pending = [];
          // 2. A selection over only one of a field's marks takes the whole field.
          const doc = tr?.doc ?? newState.doc;
          const selection = tr ? newState.selection.map(doc, tr.mapping) : newState.selection;
          if (selection instanceof TextSelection && !selection.empty) {
            const fields = crossParagraphFields(doc);
            if (fields.length) {
              const { from, to } = wholeFieldRange(fields, selection.from, selection.to);
              if (from !== selection.from || to !== selection.to) {
                tr ??= newState.tr;
                const backward = selection.anchor > selection.head;
                tr.setSelection(TextSelection.create(doc, backward ? to : from, backward ? from : to));
              }
            }
          }
          if (!tr || (!tr.docChanged && !tr.selectionSet)) return null;
          tr.setMeta(halfFieldSelectionKey, true);
          // The deleted field's end is not carried onto the joined paragraph
          // (joinedParagraphFieldSpans would, its begin taken off here).
          if (tr.docChanged) tr.setMeta(joinedFieldSpansKey, true);
          return tr;
        },
      }),
    ];
  },
});
