/*!
 * MR Office - https://mroffice.ai
 * Copyright (C) 2026 MRNote. SPDX-License-Identifier: AGPL-3.0-only
 * Licensed under the GNU AGPL v3 with the additional terms in NOTICE.md.
 */
/**
 * A range deleted across a section mark, as Word deletes it.
 *
 * Word keeps a section's properties in the mark that ends it (`\f`, the last
 * paragraph mark of the section); the page holds that mark as the carrier
 * paragraph and the `sectionBreak` block right after it. Word deletes a range
 * near the mark with rules of its own (office-truth rr74-halffield A5,
 * rr74-halffield2 C5/C6/D1/D2/E1/E2/E3; Range.Delete and Selection.Delete
 * alike; Microsoft Support, "Delete a section break": the merged section takes
 * the following section's formatting):
 *
 *  1. A range that ends right before the mark (the carrier's end) keeps the
 *     section; what is left of the paragraph it starts in joins the carrier,
 *     whose paragraph properties it takes (the surviving mark is the carrier's).
 *  2. A range that ends right after the mark (the start of the paragraph after
 *     the break) and starts at a paragraph's start deletes the section, those
 *     paragraphs and the mark: the paragraph after stays as it is (D1, E1, C5).
 *     One that starts inside a paragraph keeps the section, as in 1 (D2, E2);
 *     the mark alone after the carrier's words is deleted as a paragraph mark
 *     (the section goes; Microsoft Support: select the break, press Delete).
 *  3. A range that goes on into the paragraph after deletes the section but
 *     joins nothing: the head of the paragraph it starts in stays a paragraph
 *     of its own (none when it starts at the paragraph's start), and the rest
 *     of the paragraph it ends in stays its own (C6, E3).
 *
 * A range followed by a table after the mark cannot end right after it on the
 * page (A5 ends before the table): 1 holds, and the section stays.
 *
 * Every way of deleting a range does it (Backspace, Delete, typing over the
 * selection, a cut, a paste over it, a drag): the plugin reads the batch's
 * first replacement, and when its range is one of the above, puts the page
 * the rules give in its place -- the replacement's own content inserted where
 * the range was -- before the section chains read the batch (the break kept
 * is the same node, so its layout and stories stay its own). A field widened
 * by `halfFieldSelection` is widened before: the range read is the widened one.
 * An input method's composition is left alone.
 * Switch: `window.__docsSectionMarkDeletionOff = true` (as before).
 */
import { Extension } from "@tiptap/core";
import type { Node as ProseMirrorNode, Slice } from "@tiptap/pm/model";
import {
  Plugin,
  PluginKey,
  TextSelection,
  type EditorState,
  type Transaction,
} from "@tiptap/pm/state";
import { Mapping, Transform } from "@tiptap/pm/transform";
import type { EditorView } from "@tiptap/pm/view";

import { authoredBatchRoot } from "@mrnote/core/web/components/console/editor/native-document/sectionLayoutBoundarySync.ts";

const SECTION_BREAK = "sectionBreak";
/** The per-section chains a section break carries (sectionLayoutBoundarySync,
 * sectionStoryBoundarySync). */
const SECTION_CHAIN_ATTRS = ["sectionLayouts", "sectionStoryGraph", "sectionBands", "pageNumberStartSection"] as const;

export function sectionMarkDeletionOn(): boolean {
  return (
    typeof window === "undefined" ||
    (window as Window & { __docsSectionMarkDeletionOff?: boolean }).__docsSectionMarkDeletionOff !== true
  );
}

type FlowEntry = { node: ProseMirrorNode; pos: number };

/** The body's blocks in order, page containers looked through. */
function bodyFlow(doc: ProseMirrorNode): FlowEntry[] {
  const flow: FlowEntry[] = [];
  doc.forEach((child, offset) => {
    if (child.type.name === "pageBlock") {
      child.forEach((block, inner) => flow.push({ node: block, pos: offset + 1 + inner }));
    } else {
      flow.push({ node: child, pos: offset });
    }
  });
  return flow;
}

export type SectionMarkDeletionPlan =
  /** Rule 1: delete from..to, the joined paragraph takes the carrier's properties. */
  | { kind: "into-carrier"; from: number; to: number; carrier: ProseMirrorNode }
  /** Rule 2: delete the paragraphs from `from` and the break, up to `to` (a block's start). */
  | { kind: "paragraphs-and-mark"; from: number; to: number }
  /** Rule 3: delete the break and what the range takes around it, joining nothing. */
  | {
      kind: "across-mark";
      /** The text deleted at the start (null: the whole first paragraph goes). */
      head: { from: number; to: number } | null;
      /** Whole blocks deleted between. */
      blocks: { from: number; to: number };
      /** The text deleted at the start of the last paragraph. */
      tail: { from: number; to: number };
    };

/**
 * What deleting from..to does about a section mark, or null when the range is
 * no concern here (no mark at or in it, more than one mark, a table or
 * another object in it, an end outside a body paragraph).
 */
export function sectionMarkDeletionPlan(
  doc: ProseMirrorNode,
  from: number,
  to: number,
): SectionMarkDeletionPlan | null {
  if (!(from < to)) return null;
  const flow = bodyFlow(doc);
  const indexAt = (pos: number) =>
    flow.findIndex((entry) => entry.node.isTextblock && entry.pos < pos && pos < entry.pos + entry.node.nodeSize);
  const fromIndex = indexAt(from);
  const toIndex = indexAt(to);
  if (fromIndex < 0 || toIndex < 0 || fromIndex >= toIndex) return null;
  const between = flow.slice(fromIndex + 1, toIndex);
  const breaks = between.filter((entry) => entry.node.type.name === SECTION_BREAK);
  if (between.some((entry) => !entry.node.isTextblock && entry.node.type.name !== SECTION_BREAK)) return null;
  const first = flow[fromIndex];
  const last = flow[toIndex];
  const firstStart = first.pos + 1;
  const lastStart = last.pos + 1;
  const lastEnd = last.pos + last.node.nodeSize - 1;
  if (breaks.length === 0) {
    // Rule 1: the range ends at the carrier's end, right before its mark.
    if (to !== lastEnd || flow[toIndex + 1]?.node.type.name !== SECTION_BREAK) return null;
    return { kind: "into-carrier", from, to, carrier: last.node };
  }
  if (breaks.length !== 1) return null;
  const breakIndex = flow.indexOf(breaks[0]);
  const carrier = flow[breakIndex - 1];
  if (!carrier?.node.isTextblock) return null;
  if (toIndex === breakIndex + 1 && to === lastStart) {
    if (from === firstStart) return { kind: "paragraphs-and-mark", from: first.pos, to: last.pos };
    const carrierEnd = carrier.pos + carrier.node.nodeSize - 1;
    // The mark alone, after the carrier's words: deleted as a paragraph mark
    // is (the section goes, the carrier joins the paragraph after), as the
    // page already does.
    if (from === carrierEnd) return null;
    // Rule 2 from inside a paragraph: the section stays, as rule 1.
    return { kind: "into-carrier", from, to: carrierEnd, carrier: carrier.node };
  }
  // Rule 3.
  return {
    kind: "across-mark",
    head: from === firstStart ? null : { from, to: first.pos + first.node.nodeSize - 1 },
    blocks: { from: from === firstStart ? first.pos : first.pos + first.node.nodeSize, to: last.pos },
    tail: { from: lastStart, to },
  };
}

/** Apply the plan to `tr`; the position the range's content goes to. */
export function applySectionMarkDeletion(tr: Transform, plan: SectionMarkDeletionPlan): number {
  const first = tr.steps.length;
  const map = (pos: number, assoc: number) => tr.mapping.slice(first).map(pos, assoc);
  if (plan.kind === "into-carrier") {
    const joinsCarrier = tr.doc.resolve(plan.from).parent !== plan.carrier;
    tr.delete(plan.from, plan.to);
    if (joinsCarrier) {
      const $at = tr.doc.resolve(plan.from);
      if ($at.parent.isTextblock && $at.depth > 0) {
        tr.setNodeMarkup($at.before(), plan.carrier.type, plan.carrier.attrs, plan.carrier.marks);
      }
    }
    return plan.from;
  }
  if (plan.kind === "paragraphs-and-mark") {
    tr.delete(plan.from, plan.to);
    return map(plan.to, 1) + 1;
  }
  tr.delete(plan.tail.from, plan.tail.to);
  tr.delete(plan.blocks.from, plan.blocks.to);
  if (plan.head) tr.delete(plan.head.from, plan.head.to);
  return plan.head ? plan.head.from : map(plan.tail.from, 1);
}

const sectionMarkDeletionKey = new PluginKey("sectionMarkDeletion");

/**
 * The page the batch should leave, built from `oldState` by the rules, or
 * null when the batch is no concern here. Exported for its tests.
 */
export function sectionMarkDeletionTransaction(
  transactions: readonly Transaction[],
  oldState: EditorState,
  newState: EditorState,
): Transaction | null {
  const root = transactions[0];
  if (!root?.docChanged || !authoredBatchRoot(root)) return null;
  if (
    transactions.some(
      (tr) =>
        tr.getMeta("history$") !== undefined ||
        tr.getMeta("y-sync$") !== undefined ||
        tr.getMeta(sectionMarkDeletionKey) !== undefined,
    )
  ) {
    return null;
  }
  // The range is the selection the edit replaced: the batch's first change
  // must be exactly that (a deletion, the typed text, a paste, a cut); a move
  // or any other change is no concern here.
  const selection = oldState.selection;
  if (!(selection instanceof TextSelection) || selection.empty || root.docs[0] !== oldState.doc) return null;
  const { from, to } = selection;
  const plan = sectionMarkDeletionPlan(oldState.doc, from, to);
  if (!plan) return null;
  const insertedFrom = root.mapping.map(from, -1);
  const insertedTo = root.mapping.map(to, 1);
  if (insertedFrom > insertedTo) return null;
  const inserted = root.doc.slice(insertedFrom, insertedTo);
  const replay = new Transform(oldState.doc);
  try {
    replay.replace(from, to, inserted);
  } catch {
    return null;
  }
  if (!replay.doc.eq(root.doc)) return null;

  // The page the rules give, the edit's own content where the range was;
  // then the batch's later changes (other plugins'), rebased onto it.
  const wanted = new Transform(newState.doc);
  const later = transactions.slice(1).flatMap((tr) => tr.steps.map((step, index) => ({ step, doc: tr.docs[index] })));
  const undone = [
    ...root.steps.map((step, index) => ({ step, doc: root.docs[index] })),
    ...later,
  ];
  for (let index = undone.length - 1; index >= 0; index -= 1) {
    if (wanted.maybeStep(undone[index].step.invert(undone[index].doc)).failed) return null;
  }
  if (!wanted.doc.eq(oldState.doc)) return null;
  const planStart = wanted.steps.length;
  let at: number;
  try {
    at = applySectionMarkDeletion(wanted, plan);
  } catch {
    return null;
  }
  const beforeInsert = wanted.steps.length;
  if (inserted.size) wanted.replace(at, at, inserted);
  let caret = wanted.mapping.slice(beforeInsert).map(at, 1);
  // Each later step: mapped back over its own undoing, through the rules.
  // The transform's maps, step for step, in a mapping of our own that pairs
  // each rebased step with its undoing (``appendMap``'s ``mirrors``, the
  // public form of what prosemirror-collab's rebase records).
  const mapping = new Mapping(wanted.mapping.maps);
  let mapFrom = later.length;
  for (const { step } of later) {
    const mapped = step.map(mapping.slice(mapFrom));
    mapFrom -= 1;
    if (!mapped) continue;
    const length = wanted.steps.length;
    if (wanted.maybeStep(mapped).failed) continue;
    mapping.appendMap(wanted.mapping.maps[length], mapFrom);
    caret = mapping.slice(length).map(caret, 1);
  }
  void planStart;
  if (plan.kind === "into-carrier") {
    // The break stays the same break: its section chains are as they were
    // (the batch's own deletion of it may have had them follow already).
    for (const key of SECTION_CHAIN_ATTRS) {
      const value = oldState.doc.attrs[key];
      if (key in oldState.doc.attrs && wanted.doc.attrs[key] !== value) wanted.setDocAttribute(key, value);
    }
  }
  const target = wanted.doc;

  // The smallest replacement that turns the page the batch left into it.
  const current = newState.doc;
  const start = current.content.findDiffStart(target.content);
  let tr = newState.tr;
  if (start !== null) {
    const ends = current.content.findDiffEnd(target.content);
    if (!ends) return null;
    let { a: endCurrent, b: endTarget } = ends;
    const overlap = start - Math.min(endCurrent, endTarget);
    if (overlap > 0) {
      endCurrent += overlap;
      endTarget += overlap;
    }
    tr.replace(start, endCurrent, target.slice(start, endTarget));
    if (!tr.doc.content.eq(target.content)) {
      // Not a clean fit: the whole of the top-level children around it.
      const childBounds = (doc: ProseMirrorNode, pos: number, side: -1 | 1) => {
        let at = 0;
        for (let index = 0; index < doc.childCount; index += 1) {
          const next = at + doc.child(index).nodeSize;
          if (side < 0 ? pos < next : pos <= next) return side < 0 ? at : next;
          at = next;
        }
        return at;
      };
      const from0 = childBounds(current, start, -1);
      const currentEnd = childBounds(current, endCurrent, 1);
      const targetEnd = target.content.size - (current.content.size - currentEnd);
      tr = newState.tr.replaceWith(from0, currentEnd, target.content.cut(from0, targetEnd));
    }
  }
  for (const [key, value] of Object.entries(target.attrs)) {
    if (tr.doc.attrs[key] !== value) tr.setDocAttribute(key, value);
  }
  if (!tr.doc.eq(target)) return null;
  tr.setSelection(TextSelection.near(tr.doc.resolve(Math.min(caret, tr.doc.content.size))));
  tr.setMeta(sectionMarkDeletionKey, true);
  if (root.getMeta("addToHistory") === false) tr.setMeta("addToHistory", false);
  return tr;
}

/**
 * Delete `tr`'s selection by the rules above, ahead of what an insertion puts
 * there (a paste of Word's HTML, Merge Formatting): the selection is left
 * collapsed where the content goes. False (nothing done) when the selection
 * is no concern here; the caller replaces it as before.
 */
export function deleteSelectionAcrossSectionMark(tr: Transaction): boolean {
  if (!sectionMarkDeletionOn()) return false;
  const selection = tr.selection;
  if (!(selection instanceof TextSelection) || selection.empty) return false;
  const plan = sectionMarkDeletionPlan(tr.doc, selection.from, selection.to);
  if (!plan) return false;
  const caret = applySectionMarkDeletion(tr, plan);
  tr.setSelection(TextSelection.near(tr.doc.resolve(Math.min(caret, tr.doc.content.size))));
  // Done here: the batch is not read again below.
  tr.setMeta(sectionMarkDeletionKey, true);
  return true;
}

/** A paste over the selection: deleted by the rules first, then the slice put in its place. */
export function pasteOverSectionMark(view: EditorView, slice: Slice): boolean {
  if (view.composing) return false;
  const tr = view.state.tr;
  if (!deleteSelectionAcrossSectionMark(tr)) return false;
  tr.replaceSelection(slice).setMeta("paste", true).setMeta("uiEvent", "paste");
  view.dispatch(tr.scrollIntoView());
  return true;
}

export const SectionMarkDeletion = Extension.create({
  name: "sectionMarkDeletion",
  addProseMirrorPlugins() {
    let editorView: EditorView | null = null;
    return [
      new Plugin({
        key: sectionMarkDeletionKey,
        view(view) {
          editorView = view;
          return { destroy: () => void (editorView = null) };
        },
        props: {
          // A paste (Word's HTML included) over a range across a mark: the
          // range deleted by the rules before the slice goes in.
          handlePaste: (view, _event, slice) => pasteOverSectionMark(view, slice),
        },
        appendTransaction(transactions, oldState, newState) {
          if (!sectionMarkDeletionOn()) return null;
          // An input method composing types over the range as any edit.
          if (editorView?.composing === true || transactions.some((tr) => tr.getMeta("composition") !== undefined)) {
            return null;
          }
          return sectionMarkDeletionTransaction(transactions, oldState, newState);
        },
      }),
    ];
  },
});
