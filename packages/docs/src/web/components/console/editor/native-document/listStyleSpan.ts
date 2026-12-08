/*!
 * MR Office - https://mroffice.ai
 * Copyright (C) 2026 MRNote. SPDX-License-Identifier: AGPL-3.0-only
 * Licensed under the GNU AGPL v3 with the additional terms in NOTICE.md.
 */
/**
 * Define New List Style on a selection that spans lists, paragraphs and
 * headings, applied as Word applies a list style to such a selection.
 *
 * Word (16.0.20527, truth probe rr79-liststyle: a selection from a paragraph
 * through a bulleted list with a nested level, a paragraph, a numbered list
 * with a nested level, to a Heading 3; Range.Style = the new list style, and
 * ListFormat.ApplyListTemplateWithLevel to the selection, alike) numbers every
 * selected paragraph from the new definition and KEEPS each one's level: a
 * level-2 bullet is a level-2 item of the new list ("a)"), a plain paragraph
 * is a level-1 item and keeps its Normal style, a heading stays a heading.
 * No paragraph is rebuilt and none moves to another level. The plain toggle
 * the dialog used before wrapped the selection with TipTap's toggleList,
 * which rebuilt the first item of a bulleted list as a new paragraph and
 * nested every later item one level deeper under it (corpus R575-D05 WALK1).
 *
 * Here the selected run of blocks between headings becomes one numbered list:
 * each paragraph an item of it, each list's items (with their nested lists,
 * now numbered) its items at the levels they had; the paragraphs and list
 * items themselves are the same nodes, attributes and identities. Headings
 * keep their own heading list as before. (Word also counts the headings and
 * the runs on in one numbering instance, 1) ... 8); the editor's heading
 * numbering stays separate for now.)
 */

import type { Node as PmNode, Schema } from "@tiptap/pm/model";
import { Fragment } from "@tiptap/pm/model";
import type { EditorState, Transaction } from "@tiptap/pm/state";
import { TextSelection } from "@tiptap/pm/state";

import { setHeadingListAttrs } from "@mrnote/core/web/components/console/editor/native-document/listDefinitionMarkers.ts";
import { listStyleTypeForDefinition, type ListDefinition } from "@mrnote/core/web/components/console/editor/native-document/listLevelDefinition.ts";

const LISTS = new Set(["bulletList", "orderedList"]);

/** The blocks of the span, by their place in their parent. */
export interface ListStyleSpan {
  /** Position of each selected sibling block, first to last. */
  blocks: Array<{ pos: number; node: PmNode }>;
}

function textblockEdges(node: PmNode, pos: number): { first: number; last: number } | null {
  let first = -1;
  let last = -1;
  node.descendants((child, offset) => {
    if (!child.isTextblock) return true;
    const at = pos + 1 + offset;
    if (first < 0) first = at + 1;
    last = at + 1 + child.content.size;
    return false;
  });
  return first < 0 ? null : { first, last };
}

/** Whether every node of a list is a list, a list item or what an item holds. */
function plainList(node: PmNode): boolean {
  let plain = true;
  node.descendants((child) => {
    if (!plain) return false;
    const name = child.type.name;
    if (name === "taskList" || name === "taskItem") plain = false;
    return true;
  });
  return plain;
}

/**
 * The span of sibling blocks the selection covers when it holds a whole list
 * beside other paragraphs or headings; null otherwise (inside one list, a
 * list the selection only partly covers, a block a list cannot number such as
 * a table): the dialog's ordinary toggle applies.
 */
export function listStyleSpanAtSelection(state: EditorState): ListStyleSpan | null {
  const { $from, $to, from, to } = state.selection;
  if (from === to) return null;
  const depth = $from.sharedDepth(to);
  const parent = $from.node(depth);
  if (LISTS.has(parent.type.name) || parent.type.name === "listItem" || parent.isTextblock) return null;
  const startIndex = $from.index(depth);
  const endIndex = $to.indexAfter(depth);
  if (endIndex - startIndex < 2) return null;
  const blocks: Array<{ pos: number; node: PmNode }> = [];
  let pos = $from.start(depth);
  for (let index = 0; index < startIndex; index += 1) pos += parent.child(index).nodeSize;
  let lists = 0;
  for (let index = startIndex; index < endIndex; index += 1) {
    const node = parent.child(index);
    const name = node.type.name;
    if (LISTS.has(name)) {
      const edges = textblockEdges(node, pos);
      // Word changes only the selected paragraphs: a list the selection
      // starts or ends inside is not this span.
      if (!edges || !plainList(node) || from > edges.first || to < edges.last) return null;
      lists += 1;
    } else if (!(name === "paragraph" || name === "heading")) {
      return null;
    }
    blocks.push({ pos, node });
    pos += node.nodeSize;
  }
  return lists > 0 ? { blocks } : null;
}

/** A list's nodes as items of the new numbered list: lists numbered, the rest as they are. */
function numbered(node: PmNode, schema: Schema): PmNode {
  if (node.isTextblock || node.isLeaf) return node;
  const children: PmNode[] = [];
  node.forEach((child) => children.push(numbered(child, schema)));
  if (LISTS.has(node.type.name)) return schema.nodes.orderedList.create(null, children);
  return node.copy(Fragment.from(children));
}

/**
 * Number the span from `definition` (its list style `styleId`), each
 * paragraph at the level it has, the headings as Numbering numbers them.
 */
export function applyListStyleSpan(
  tr: Transaction,
  span: ListStyleSpan,
  definition: ListDefinition,
  styleId: string,
): void {
  const schema = tr.doc.type.schema;
  const { from, to } = tr.selection;
  const mapFrom = tr.steps.length;
  const runs: Array<{ from: number; to: number; items: PmNode[] }> = [];
  const headings: Array<{ pos: number; node: PmNode }> = [];
  for (const block of span.blocks) {
    if (block.node.type.name === "heading") {
      headings.push(block);
      continue;
    }
    const items: PmNode[] = [];
    if (LISTS.has(block.node.type.name)) {
      numbered(block.node, schema).forEach((item) => items.push(item));
    } else {
      items.push(schema.nodes.listItem.create(null, block.node));
    }
    const last = runs[runs.length - 1];
    const end = block.pos + block.node.nodeSize;
    if (last && last.to === block.pos) {
      last.to = end;
      last.items.push(...items);
    } else {
      runs.push({ from: block.pos, to: end, items });
    }
  }
  const attrs = {
    listDefinition: definition,
    listStyleType: listStyleTypeForDefinition(definition),
    listStyleId: styleId,
  };
  const steps = [
    ...headings.map((heading) => ({ at: heading.pos, run: () => setHeadingListAttrs(tr, [heading], "ordered", null) })),
    ...runs.map((run) => ({
      at: run.from,
      run: () => tr.replaceWith(run.from, run.to, schema.nodes.orderedList.create(attrs, run.items)),
    })),
  ].sort((left, right) => right.at - left.at);
  // From the back: the earlier positions stay where they are.
  for (const step of steps) step.run();
  const mapping = tr.mapping.slice(mapFrom);
  tr.setSelection(TextSelection.between(tr.doc.resolve(mapping.map(from)), tr.doc.resolve(mapping.map(to))));
}

/** `window.__docsListStyleSpanOff = true` asks the older toggle (A/B of one build). */
export function listStyleSpanOff(): boolean {
  return (
    typeof window !== "undefined" &&
    (window as Window & { __docsListStyleSpanOff?: boolean }).__docsListStyleSpanOff === true
  );
}
