"use client";

/*!
 * MR Office - https://mroffice.ai
 * Copyright (C) 2026 MRNote. SPDX-License-Identifier: AGPL-3.0-only
 * Licensed under the GNU AGPL v3 with the additional terms in NOTICE.md.
 */
import { Extension } from "@tiptap/core";
import type { Node as ProseMirrorNode } from "@tiptap/pm/model";
import { Plugin, PluginKey, type Transaction } from "@tiptap/pm/state";
import { Decoration, DecorationSet } from "@tiptap/pm/view";

import { floatFlowMode, normalizeFloatAnchor } from "../../../../lib/office-float-anchor";

import { pictureFloatAnchor } from "./pictureFloat";
import { sheetwiseDecorations } from "./paged/sheetDecorationSet";

/** Transient DOM evidence that Word contextual spacing suppressed one edge. */
export const CONTEXTUAL_SPACING_BEFORE_ATTR =
  "data-contextual-spacing-before-suppressed";
export const CONTEXTUAL_SPACING_AFTER_ATTR =
  "data-contextual-spacing-after-suppressed";

const CONTEXTUAL_TEXT_BLOCK_TYPES = new Set(["paragraph", "heading"]);

function boundedIdentity(value: unknown, maxLength: number): string | null {
  if (typeof value !== "string") return null;
  const normalized = value.trim();
  return normalized &&
    normalized.length <= maxLength &&
    !/[\u0000-\u001f]/.test(normalized)
    ? normalized
    : null;
}

/** Stable paragraph-style identity used only by the live layout projection. */
export function contextualParagraphStyleIdentity(
  node: ProseMirrorNode,
): string | null {
  if (!CONTEXTUAL_TEXT_BLOCK_TYPES.has(node.type.name)) return null;

  const customId = boundedIdentity(node.attrs.customStyleId, 128);
  if (customId) return `custom:${customId}`;
  const customName = boundedIdentity(node.attrs.customStyleName, 64);
  if (customName) return `custom-name:${customName}`;
  const docxStyleId = boundedIdentity(node.attrs.docxStyleId, 128);
  if (docxStyleId) return `docx:${docxStyleId}`;

  if (node.type.name === "heading") {
    const level = Number(node.attrs.level);
    return `heading:${Number.isInteger(level) && level >= 1 && level <= 6 ? level : 1}`;
  }
  
  const builtin = boundedIdentity(node.attrs.builtinStyleId, 32);
  if (builtin) return `builtin:${builtin}`;
  // An absent w:pStyle resolves to the document's default paragraph style.
  return "paragraph:default";
}

interface PositionedChild {
  node: ProseMirrorNode;
  pos: number;
  /** A table row's end mark: a paragraph of the default style (no node). */
  rowEnd?: true;
  /** A floating object of a paragraph (`floatsBesideItsParagraph`): no
   * neighbour of the paragraphs around it. */
  float?: true;
}

/** `window.__docsContextualPastFloatsOff = true` (A/B): a floating object's
 * block stands between the paragraphs around it, as before. */
function contextualPastFloatsOff(): boolean {
  return (
    typeof window !== "undefined" &&
    (window as Window & { __docsContextualPastFloatsOff?: boolean })
      .__docsContextualPastFloatsOff === true
  );
}

/**
 * Whether `node` is the block the page draws for a floating object of a
 * paragraph, out of the text's flow: a picture, shape or text box with a
 * float anchor that the text runs under, over or around. In the file it is a
 * run INSIDE its paragraph, so the paragraphs before and after its block are
 * next to each other in Word and meet for "Don't add space between paragraphs
 * of the same style". Read as a block between them, the paragraph it is
 * anchored in kept its space after: R505-D24's page 3 (Windows Word: the last
 * line 3.6 pt above the bottom margin) drew 8 pt under the empty List
 * Paragraph holding figure 3's picture, among ten more of them, and ran 3.8 pt
 * past the foot -- the plan, which reads no room for such an object, kept
 * putting back the "Fonte" line the painted page pushed off.
 *
 * A Top and Bottom object stands in the flow (its band) and is left a block
 * of its own here, as the plan reads it.
 */
function floatsBesideItsParagraph(node: ProseMirrorNode): boolean {
  let anchor: ReturnType<typeof normalizeFloatAnchor> = null;
  switch (node.type.name) {
    case "documentShape":
      if (node.attrs.wrapMode === "inline") return false;
      anchor = normalizeFloatAnchor(node.attrs.floatAnchor);
      break;
    case "textBox":
      anchor = normalizeFloatAnchor(node.attrs.floatAnchor);
      break;
    case "image":
      if (node.isInline) return false;
      anchor = pictureFloatAnchor(node.attrs as Record<string, unknown>, "block");
      break;
    default:
      return false;
  }
  return anchor !== null && floatFlowMode(anchor) !== "band";
}

/** The identity Word's end-of-row mark meets its neighbours with: the
 * document's default paragraph style (contextualParagraphStyleIdentity of a
 * paragraph that names none). */
export const CONTEXTUAL_ROW_END_IDENTITY = "paragraph:default";

/** `window.__docsContextualRowEndOff = true` (A/B): a table is its own scope,
 * the older reading (a cell's last paragraph never meets a neighbour). */
export function contextualRowEndOff(): boolean {
  return (
    typeof window !== "undefined" &&
    (window as Window & { __docsContextualRowEndOff?: boolean })
      .__docsContextualRowEndOff === true
  );
}

const CONTEXTUAL_TABLE_NODES = new Set(["table", "tableRow"]);
const CONTEXTUAL_CELL_NODES = new Set(["tableCell", "tableHeader"]);

interface ContextualTextBlockRange {
  node: ProseMirrorNode;
}

/** Find the one represented text block whose CONTENT contains this range. */
function contextualTextBlockContainingRange(
  doc: ProseMirrorNode,
  rawFrom: number,
  rawTo: number,
): ContextualTextBlockRange | null {
  const from = Math.min(Math.max(rawFrom, 0), doc.content.size);
  const to = Math.min(Math.max(rawTo, from), doc.content.size);
  const scanFrom = Math.max(0, from - 1);
  const scanTo = Math.min(doc.content.size, Math.max(to + 1, scanFrom + 1));
  let match: ContextualTextBlockRange | null = null;
  doc.nodesBetween(scanFrom, scanTo, (node, pos) => {
    if (match || !CONTEXTUAL_TEXT_BLOCK_TYPES.has(node.type.name)) {
      return !match;
    }
    const contentFrom = pos + 1;
    const contentTo = contentFrom + node.content.size;
    if (from >= contentFrom && to <= contentTo) {
      match = { node };
      return false;
    }
    return true;
  });
  return match;
}

/**
 * True when every document step changes only inline content/marks inside one
 * existing represented paragraph. Those edits cannot change style adjacency,
 * so DecorationSet.map is both exact and dramatically cheaper than an O(n)
 * rebuild during normal typing/IME composition.
 */
function canMapContextualSpacingDecorations(tr: Transaction): boolean {
  if (!tr.docChanged || tr.steps.length === 0) return false;

  return tr.steps.every((step, index) => {
    const stepType = String(
      (step.toJSON() as { stepType?: unknown }).stepType ?? "",
    );
    if (stepType === "addMark" || stepType === "removeMark") return true;
    if (stepType !== "replace") return false;

    const oldDoc = tr.docs[index];
    const newDoc = tr.docs[index + 1] ?? tr.doc;
    if (!oldDoc || !newDoc) return false;
    let sawRange = false;
    let safe = true;
    step.getMap().forEach((oldStart, oldEnd, newStart, newEnd) => {
      sawRange = true;
      const oldBlock = contextualTextBlockContainingRange(
        oldDoc,
        oldStart,
        oldEnd,
      );
      const newBlock = contextualTextBlockContainingRange(
        newDoc,
        newStart,
        newEnd,
      );
      if (
        !oldBlock ||
        !newBlock ||
        oldBlock.node.type.name !== newBlock.node.type.name ||
        oldBlock.node.attrs.contextualSpacing !==
          newBlock.node.attrs.contextualSpacing ||
        contextualParagraphStyleIdentity(oldBlock.node) !==
          contextualParagraphStyleIdentity(newBlock.node)
      ) {
        safe = false;
      }
    });
    return sawRange && safe;
  });
}

/**
 * Derive Word's contextual-spacing paint from durable paragraph attrs.
 *
 * Decorations are deliberately non-persistent: editor JSON and DOCX continue
 * to carry only `contextualSpacing`; this projection merely suppresses the
 * relevant painted margin when the immediate sibling has the same stable
 * paragraph style. Page boundaries are different parents, where the existing
 * page-edge contract already suppresses leading/trailing paragraph margins.
 */
/** Containers a paragraph's neighbours are read through: Word's list items
 * are paragraphs one after another, whatever level they stand at. */
const CONTEXTUAL_TRANSPARENT_CONTAINERS = new Set([
  "bulletList",
  "orderedList",
  "listItem",
  "taskList",
  "taskItem",
]);







function contextualSheetsOn(): boolean {
  return typeof window === "undefined" || (window as Window & { __docsContextualSheetsOff?: boolean }).__docsContextualSheetsOff !== true;
}

const contextualSheetSets = new WeakMap<ProseMirrorNode, DecorationSet>();

export function buildContextualParagraphSpacingDecorations(
  doc: ProseMirrorNode,
): DecorationSet {
  return sheetwiseDecorations(doc, contextualSheetSets, contextualSpacingDecorations, contextualSheetsOn());
}

/** The decorations of `parent`'s content, positions relative to its start. */
function contextualSpacingDecorations(
  parent: ProseMirrorNode,
): Decoration[] {
  const decorations: Decoration[] = [];

  // The blocks of one scope in reading order: list containers are read
  // through, so the item after "1)" is its nested "a)" and the item after
  // the last nested one is the next "2)". Word compares a paragraph with
  // the paragraph next to it in the text; R12-D12's List Paragraph items
  // kept their 8pt after wherever the level changed. Any other block
  // (a table, a picture, a sheet) is its own scope and stands between.
  //
  // A table is read through too, in Word's order: each cell's paragraphs,
  // cell after cell, then the row's end mark, which meets its neighbours as
  // a paragraph of the default style (Windows Word 16, probes
  // rr/synth/ctxcell 1-3: a Normal paragraph with contextual spacing that
  // ends a cell loses its space after, a List Paragraph or a Heading 2 there
  // keeps it; a cell's first paragraph meets the paragraph above the table,
  // the paragraph below a table meets the row end). Read as a scope of its
  // own, every cell's last paragraph kept its space after (corpus R535-D64 /
  // R535-D56: 6 pt under the "Funding" cell, the cover table a page late).
  const rowEnds = !contextualRowEndOff();
  const pastFloats = !contextualPastFloatsOff();
  const flatten = (
    parent: ProseMirrorNode,
    contentStart: number,
    out: PositionedChild[],
  ): void => {
    parent.forEach((node, offset) => {
      const pos = contentStart + offset;
      if (CONTEXTUAL_TRANSPARENT_CONTAINERS.has(node.type.name)) {
        flatten(node, pos + 1, out);
      } else if (rowEnds && CONTEXTUAL_TABLE_NODES.has(node.type.name)) {
        flatten(node, pos + 1, out);
        if (node.type.name === "tableRow") out.push({ node, pos, rowEnd: true });
      } else if (rowEnds && CONTEXTUAL_CELL_NODES.has(node.type.name)) {
        flatten(node, pos + 1, out);
      } else if (pastFloats && floatsBesideItsParagraph(node)) {
        out.push({ node, pos, float: true });
      } else {
        out.push({ node, pos });
      }
    });
  };
  const identityOf = (child: PositionedChild): string | null =>
    child.rowEnd ? CONTEXTUAL_ROW_END_IDENTITY : contextualParagraphStyleIdentity(child.node);

  const visit = (parent: ProseMirrorNode, contentStart: number): void => {
    const all: PositionedChild[] = [];
    flatten(parent, contentStart, all);
    // The paragraphs meet past the floating objects anchored among them; a
    // floating object's own content (a text box's paragraphs) is its own
    // scope, read below like any other block's.
    const children = all.filter((child) => !child.float);
    for (const { node, pos, float } of all) {
      if (float && !node.isTextblock && node.childCount > 0) visit(node, pos + 1);
    }

    children.forEach(({ node, pos, rowEnd }, index) => {
      if (rowEnd) return;
      const identity = contextualParagraphStyleIdentity(node);
      if (identity && node.attrs.contextualSpacing === true) {
        const before =
          index > 0 && identityOf(children[index - 1]) === identity;
        const after =
          index + 1 < children.length &&
          identityOf(children[index + 1]) === identity;
        if (before || after) {
          // The mark alone: note-editor.css zeroes the marked edge. A margin
          // written into the decoration's style was taken off again with it,
          // and with it the paragraph's own inline space before/after: once
          // the next paragraph took another style, a 24pt space after was
          // drawn at the stylesheet's default until the page reloaded
          // (WUA 030).
          const attrs: Record<string, string> = {};
          if (before) attrs[CONTEXTUAL_SPACING_BEFORE_ATTR] = "true";
          if (after) attrs[CONTEXTUAL_SPACING_AFTER_ATTR] = "true";
          decorations.push(Decoration.node(pos, pos + node.nodeSize, attrs));
        }
      }

      if (!node.isTextblock && node.childCount > 0) {
        visit(node, pos + 1);
      }
    });
  };

  visit(parent, 0);
  return decorations;
}

const contextualParagraphSpacingKey = new PluginKey<DecorationSet>(
  "contextualParagraphSpacing",
);

/** Word/WPS same-style paragraph spacing as a pure ProseMirror projection. */
export const ContextualParagraphSpacing = Extension.create({
  name: "contextualParagraphSpacing",

  addProseMirrorPlugins() {
    return [
      new Plugin<DecorationSet>({
        key: contextualParagraphSpacingKey,
        state: {
          init: (_config, state) =>
            buildContextualParagraphSpacingDecorations(state.doc),
          apply(tr: Transaction, value: DecorationSet, _oldState, newState) {
            return tr.docChanged
              ? canMapContextualSpacingDecorations(tr)
                ? value.map(tr.mapping, newState.doc)
                : buildContextualParagraphSpacingDecorations(newState.doc)
              : value;
          },
        },
        props: {
          decorations(state) {
            return (
              contextualParagraphSpacingKey.getState(state) ??
              DecorationSet.empty
            );
          },
        },
      }),
    ];
  },
});
