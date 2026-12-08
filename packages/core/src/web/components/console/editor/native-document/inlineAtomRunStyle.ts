/*!
 * MR Office - https://mroffice.ai
 * Copyright (C) 2026 MRNote. SPDX-License-Identifier: AGPL-3.0-only
 * Licensed under the GNU AGPL v3 with the additional terms in NOTICE.md.
 */
import { Extension } from "@tiptap/core";
import type { Mark, Node as ProseMirrorNode, Schema } from "@tiptap/pm/model";
import { Plugin, PluginKey, type Transaction } from "@tiptap/pm/state";
import {
  AddMarkStep,
  AddNodeMarkStep,
  AttrStep,
  Mapping,
  RemoveMarkStep,
  RemoveNodeMarkStep,
  type Step,
  type StepMap,
} from "@tiptap/pm/transform";

import { normalizeDocumentShapeRunStyle } from "../../../../lib/document-shape-text-runs";
import {
  fontSizeToPx,
  normalizeFontFamily,
  normalizeFontSize,
  normalizeTextColor,
} from "../extensions/TextStyling";

import { imeSafeAppendTransaction } from "./imeCompositionGuard";
import { trustReadOnlyDocumentMutation } from "./readOnlyTransactionAuthority";
import {
  carriesInlineAtomRunStyle,
  RUN_STYLE_INLINE_ATOM_NAMES,
} from "./inlineAtomText";





























export const INLINE_ATOM_RUN_STYLE_ATTR = "runStyle";

/** Set on the plugin's own transactions. */
export const INLINE_ATOM_RUN_STYLE_META = "inlineAtomRunStyleMirror";

export type InlineAtomRunStyle = {
  bold?: boolean;
  italic?: boolean;
  underline?: boolean;
  strike?: boolean;
  color?: string;
  fontSize?: number;
  fontFamily?: string;
  /** Font > Superscript / Subscript (`w:vertAlign`): an EndNote citation's
   * result raised small above the line (corpus R366-D13). */
  superscript?: boolean;
  subscript?: boolean;
  /** Reading 540: the colour's Word theme reference (`w:color/@w:themeColor`,
   * `@w:themeShade`, `@w:themeTint`), kept beside `color` so the file keeps a
   * theme colour. */
  themeColor?: string;
  themeShade?: string;
  themeTint?: string;
  /** Reading 540: the East Asian face (`w:rFonts/@w:eastAsia`) on its own,
   * kept for the file -- never folded into `fontFamily`, so Latin letters are
   * not drawn in it. */
  fontFamilyEastAsia?: string;
  /** Reading 540: the keys whose values the run's styles give it (drawn, not
   * its own formatting). */
  inherited?: string[];
};

const THEME_COLORS: ReadonlySet<string> = new Set([
  "dark1", "light1", "dark2", "light2", "accent1", "accent2", "accent3", "accent4", "accent5", "accent6",
  "hyperlink", "followedHyperlink", "none", "background1", "text1", "background2", "text2",
]);
const THEME_KEYS = ["themeColor", "themeShade", "themeTint"] as const;

/** `window.__docsAtomRunStyle540Off = true`: the atom's run style drops the
 * reading-540 keys (theme colour, East Asian face, inherited), as before. */
function runStyle540Off(): boolean {
  return typeof window !== "undefined" &&
    (window as Window & { __docsAtomRunStyle540Off?: boolean }).__docsAtomRunStyle540Off === true;
}

/** The reading-540 keys of `value` that are well formed, `{}` for none. */
function runStyle540Keys(value: unknown, base: Record<string, unknown>): Partial<InlineAtomRunStyle> {
  if (runStyle540Off() || !value || typeof value !== "object" || Array.isArray(value)) return {};
  const raw = value as Record<string, unknown>;
  const out: Partial<InlineAtomRunStyle> = {};
  if (typeof raw.themeColor === "string" && THEME_COLORS.has(raw.themeColor) && base.color !== undefined) {
    out.themeColor = raw.themeColor;
    for (const key of ["themeShade", "themeTint"] as const) {
      const level = raw[key];
      if (typeof level === "string" && /^[0-9A-F]{2}$/.test(level)) out[key] = level;
    }
  }
  const eastAsia = raw.fontFamilyEastAsia;
  if (typeof eastAsia === "string" && eastAsia.trim() && eastAsia.length <= 64) out.fontFamilyEastAsia = eastAsia;
  if (Array.isArray(raw.inherited)) {
    const present: Record<string, unknown> = { ...base, ...out };
    const kept = [...new Set(raw.inherited.filter(
      (key): key is string => typeof key === "string" && key !== "inherited" && present[key] !== undefined,
    ))].sort();
    if (kept.length) out.inherited = kept;
  }
  return out;
}

/** The editor marks that carry the run-style vocabulary (an atom's room
 * carrier of its other marks leaves these to runStyle: atom-room-marks.ts). */
export const INLINE_ATOM_RUN_STYLE_VOCABULARY_MARKS: ReadonlySet<string> = new Set([
  "bold",
  "italic",
  "underline",
  "strike",
  "fontSize",
  "fontFamily",
  "textColor",
  "superscript",
  "subscript",
]);




const BASELINE_MARKS: ReadonlySet<string> = new Set(["superscript", "subscript"]);

/** `window.__docsAtomBaselineOff = true` draws a field's result on the line
 * whatever its runStyle states (the reading before), for an A/B of one build. */
function atomBaselineOff(): boolean {
  return typeof window !== "undefined" &&
    (window as Window & { __docsAtomBaselineOff?: boolean }).__docsAtomBaselineOff === true;
}

const MAX_ENCODED_RUN_STYLE = 1024;

/** The atom's run style in canonical form, `null` for none. */
export function normalizeInlineAtomRunStyle(value: unknown): InlineAtomRunStyle | null {
  if (value === null || value === undefined) return null;
  const style = (normalizeDocumentShapeRunStyle(value) ?? {}) as Record<string, unknown>;
  const extra = runStyle540Keys(value, style);
  const out = { ...style, ...extra } as InlineAtomRunStyle;
  return Object.keys(out).length ? out : null;
}

/**
 * `marks` read back into a run style after a command changed them (Bold,
 * Grow Font, a colour), keeping from `previous` what the marks cannot hold:
 * the colour's theme reference while the colour is the same, and a key its
 * styles give it while its value is the same (reading 540).
 */
export function inlineAtomRunStyleAfterMarks(
  marks: readonly Mark[],
  previous: InlineAtomRunStyle | null,
): InlineAtomRunStyle | null {
  const fromMarks = inlineAtomRunStyleFromMarks(marks);
  // The East Asian face the atom's marks state (fontCjkFamily: the caret's
  // face a field was inserted with, or one a command gave the selection).
  // The writers put it on the result run's w:rFonts/@w:eastAsia; without it
  // a field inserted in Chinese text was written in its Latin face for East
  // Asian text too (corpus R567-D77 WALK1: a TIME field in SimSun body text
  // written eastAsia "Times New Roman").
  const cjk = cjkFaceOfMarks(marks);
  // No mark left (Clear Formatting): nothing of the old style stays.
  if (!fromMarks || runStyle540Off()) return fromMarks;
  if (!previous) return cjk ? normalizeInlineAtomRunStyle({ ...fromMarks, fontFamilyEastAsia: cjk }) : fromMarks;
  const merged: Record<string, unknown> = { ...(fromMarks ?? {}) };
  // No run-style mark holds the East Asian face (the atom's room marks leave
  // only the run-style vocabulary to runStyle): it stays as the attribute
  // states it unless a fontCjkFamily mark states another, and a result that
  // states only it draws its Latin letters in the face around it, as Word
  // does (corpus R554-D09: not in MS Mincho).
  if (cjk) merged.fontFamilyEastAsia = cjk;
  else if (previous.fontFamilyEastAsia !== undefined) merged.fontFamilyEastAsia = previous.fontFamilyEastAsia;
  if (previous.themeColor && merged.color !== undefined && merged.color === previous.color) {
    for (const key of THEME_KEYS) if (previous[key] !== undefined) merged[key] = previous[key];
  }
  if (previous.inherited?.length) {
    merged.inherited = previous.inherited.filter(
      (key) => merged[key] !== undefined && merged[key] === (previous as Record<string, unknown>)[key],
    );
  }
  return normalizeInlineAtomRunStyle(merged);
}

/** The first face of an atom's fontCjkFamily mark, or null (none, or
 * `__docsAtomCjkFaceFromMarkOff` set: the mark is left to the room, as
 * before). */
function cjkFaceFromMarkOff(): boolean {
  return typeof window !== "undefined" &&
    (window as Window & { __docsAtomCjkFaceFromMarkOff?: boolean }).__docsAtomCjkFaceFromMarkOff === true;
}

function cjkFaceOfMarks(marks: readonly Mark[]): string | null {
  if (cjkFaceFromMarkOff()) return null;
  const mark = marks.find((item) => item.type.name === "fontCjkFamily");
  const family = normalizeFontFamily((mark?.attrs as Record<string, unknown> | undefined)?.family);
  if (!family) return null;
  const first = family.split(",")[0]?.trim().replace(/^["']|["']$/g, "");
  return first && first.length <= 64 ? first : null;
}

/** What the atom's marks state, in the run-style vocabulary. */
export function inlineAtomRunStyleFromMarks(marks: readonly Mark[]): InlineAtomRunStyle | null {
  const raw: Record<string, unknown> = {};
  for (const mark of marks) {
    const attrs = mark.attrs as Record<string, unknown>;
    switch (mark.type.name) {
      case "bold":
      case "italic":
        // undefined/true: on; false: Word's explicit off; null: inherit.
        if (attrs.value === false) raw[mark.type.name] = false;
        else if (attrs.value !== null) raw[mark.type.name] = true;
        break;
      case "underline":
      case "strike":
        raw[mark.type.name] = true;
        break;
      case "fontSize": {
        const px = fontSizeToPx(normalizeFontSize(attrs.size));
        if (px !== null) raw.fontSize = px;
        break;
      }
      case "fontFamily": {
        const family = normalizeFontFamily(attrs.family);
        if (family) raw.fontFamily = family;
        break;
      }
      case "textColor": {
        const color = normalizeTextColor(attrs.color);
        if (color) raw.color = color;
        break;
      }
      case "superscript":
      case "subscript":
        if (!atomBaselineOff()) raw[mark.type.name] = true;
        break;
    }
  }
  return normalizeInlineAtomRunStyle(raw);
}

function stateMarks(schema: Schema, style: InlineAtomRunStyle): Mark[] {
  const out: Mark[] = [];
  for (const spec of runStyleMarkSpecs(style)) {
    const type = schema.marks[spec.type];
    if (type) out.push(type.create(spec.attrs));
  }
  return out;
}

/**
 * The marks `runStyle` draws an atom with, as JSON (`stateMarks` makes them
 * from these): what a kept layout's name takes for an atom stored without its
 * marks (paginationProjectionReceipt `inSchemaForm`), so the stored body and
 * the editor that drew them name one layout.
 */
export function inlineAtomRunStyleMarksJson(runStyle: unknown): Array<{ type: string; attrs?: Record<string, unknown> }> | null {
  const style = normalizeInlineAtomRunStyle(runStyle);
  return style ? runStyleMarkSpecs(style) : null;
}

function runStyleMarkSpecs(style: InlineAtomRunStyle): Array<{ type: string; attrs?: Record<string, unknown> }> {
  const out: Array<{ type: string; attrs?: Record<string, unknown> }> = [];
  const add = (name: string, attrs?: Record<string, unknown>) => {
    out.push(attrs ? { type: name, attrs } : { type: name });
  };
  // A runStyle's "on" is the atom's look -- its own w:b / w:i or its style's
  // (the reading states both, corpus R93-D24) -- so the mark is the plain one
  // a text run of that look carries, not a stated override: text typed right
  // after the atom takes these marks, and an override "on" is written as the
  // run's own w:i even where the paragraph's style gives it (corpus R492-D79
  // E60: words typed after a caption's SEQ number gained a direct italic in the
  // italic Caption style). `false` stays Word's explicit off.
  if (style.bold !== undefined) add("bold", style.bold ? undefined : { value: false });
  if (style.italic !== undefined) add("italic", style.italic ? undefined : { value: false });
  if (style.underline === true) add("underline");
  if (style.strike === true) add("strike");
  if (style.fontSize !== undefined) {
    const size = normalizeFontSize(`${style.fontSize}px`);
    if (size) add("fontSize", { size });
  }
  if (style.fontFamily !== undefined) {
    const family = normalizeFontFamily(style.fontFamily);
    if (family) add("fontFamily", { family });
  }
  if (style.color !== undefined) {
    const color = normalizeTextColor(style.color);
    if (color) add("textColor", { color });
  }
  if (!atomBaselineOff()) {
    if (style.superscript === true) add("superscript");
    else if (style.subscript === true) add("subscript");
  }
  return out;
}

/**
 * The atom's marks with the vocabulary marks replaced by what `style` states.
 * A value no editor mark can hold (a size outside the Font Size range) stays
 * in the attribute only.
 */
export function inlineAtomMarksFromRunStyle(
  schema: Schema,
  style: InlineAtomRunStyle | null,
  current: readonly Mark[],
  parent: ProseMirrorNode,
): readonly Mark[] {
  let marks: readonly Mark[] = current.filter(
    (mark) => !INLINE_ATOM_RUN_STYLE_VOCABULARY_MARKS.has(mark.type.name) || BASELINE_MARKS.has(mark.type.name),
  );
  if (!style) return marks;
  for (const mark of stateMarks(schema, style)) {
    if (parent.type.allowsMarkType(mark.type)) marks = mark.addToSet(marks);
  }
  return marks;
}

export function inlineAtomRunStylesEqual(
  left: InlineAtomRunStyle | null,
  right: InlineAtomRunStyle | null,
): boolean {
  if (left === null || right === null) return left === right;
  const keys = new Set([...Object.keys(left), ...Object.keys(right)]);
  for (const key of keys) {
    const a = left[key as keyof InlineAtomRunStyle];
    const b = right[key as keyof InlineAtomRunStyle];
    if (Array.isArray(a) && Array.isArray(b)) {
      if (a.length !== b.length || a.some((item, index) => item !== b[index])) return false;
      continue;
    }
    if (a !== b) return false;
  }
  return true;
}

function storedStyleIsCanonical(value: unknown, style: InlineAtomRunStyle | null): boolean {
  if (value === null || value === undefined) return style === null;
  return (
    style !== null &&
    typeof value === "object" &&
    inlineAtomRunStylesEqual(value as InlineAtomRunStyle, style) &&
    Object.keys(value).length === Object.keys(style).length
  );
}

function stepIsVocabularyMarkStep(step: Step): boolean {
  if (
    step instanceof AddMarkStep ||
    step instanceof RemoveMarkStep ||
    step instanceof AddNodeMarkStep ||
    step instanceof RemoveNodeMarkStep
  ) {
    if (INLINE_ATOM_RUN_STYLE_VOCABULARY_MARKS.has(step.mark.type.name)) return true;
    // The East Asian face a command gives the atom is its runStyle's
    // fontFamilyEastAsia (inlineAtomRunStyleAfterMarks).
    return step.mark.type.name === "fontCjkFamily" && !cjkFaceFromMarkOff();
  }
  return false;
}

/** The ranges of the step's result document a step wrote to. */
function stepRanges(step: Step): Array<[number, number]> {
  if (step instanceof AddMarkStep || step instanceof RemoveMarkStep) {
    return [[step.from, step.to]];
  }
  if (
    step instanceof AddNodeMarkStep ||
    step instanceof RemoveNodeMarkStep ||
    step instanceof AttrStep
  ) {
    return [[step.pos, step.pos + 1]];
  }
  const ranges: Array<[number, number]> = [];
  step.getMap().forEach((_oldStart, _oldEnd, newStart, newEnd) => {
    if (newEnd > newStart) ranges.push([newStart, newEnd]);
  });
  return ranges;
}

type Direction = "marks" | "attrs";

/**
 * Every text-bearing atom the transactions wrote to, at its position in
 * `doc`, with the direction its two representations reconcile in.
 */
function touchedAtoms(
  transactions: readonly Transaction[],
  doc: ProseMirrorNode,
): Map<number, Direction> {
  const steps: Step[] = [];
  const maps: StepMap[] = [];
  for (const transaction of transactions) {
    transaction.steps.forEach((step, index) => {
      steps.push(step);
      maps.push(transaction.mapping.maps[index]);
    });
  }
  const touched = new Map<number, Direction>();
  const size = doc.content.size;
  steps.forEach((step, index) => {
    const direction: Direction = stepIsVocabularyMarkStep(step) ? "marks" : "attrs";
    const later = new Mapping(maps.slice(index + 1));
    for (const [rawFrom, rawTo] of stepRanges(step)) {
      const from = Math.max(0, later.map(rawFrom, -1));
      const to = Math.min(size, later.map(rawTo, 1));
      if (to <= from) continue;
      doc.nodesBetween(from, to, (node, pos) => {
        if (!node.isInline) return true;
        if (carriesInlineAtomRunStyle(node) && touched.get(pos) !== "marks") {
          touched.set(pos, direction);
        }
        return false;
      });
    }
  });
  return touched;
}

/**
 * The transaction that makes every touched atom's marks and `runStyle` say
 * the same thing, or `null` when they already do.
 */
export function reconcileInlineAtomRunStyles(
  transactions: readonly Transaction[],
  tr: Transaction,
): Transaction | null {
  return reconcileAtoms(tr, touchedAtoms(transactions, tr.doc));
}

/**
 * The same for every atom of the document, the attribute stating the truth:
 * a document an editor is created with arrives in no transaction.
 */
export function reconcileDocumentInlineAtomRunStyles(tr: Transaction): Transaction | null {
  const atoms = new Map<number, Direction>();
  tr.doc.descendants((node, pos) => {
    if (!node.isInline) return true;
    if (carriesInlineAtomRunStyle(node)) atoms.set(pos, "attrs");
    return false;
  });
  return reconcileAtoms(tr, atoms);
}

function reconcileAtoms(tr: Transaction, touched: Map<number, Direction>): Transaction | null {
  const doc = tr.doc;
  if (!touched.size) return null;
  for (const [pos, direction] of [...touched].sort((a, b) => a[0] - b[0])) {
    const node = tr.doc.nodeAt(pos);
    if (!node || !carriesInlineAtomRunStyle(node)) continue;
    const stored = node.attrs[INLINE_ATOM_RUN_STYLE_ATTR];
    const attrStyle = normalizeInlineAtomRunStyle(stored);
    const markStyle = inlineAtomRunStyleFromMarks(node.marks);
    if (direction === "marks" || attrStyle === null) {
      // The user's command changed the marks, or the atom has no attribute
      // yet: the attribute takes what the marks say (with the theme
      // reference and the inherited keys the marks cannot hold, unchanged).
      const next = inlineAtomRunStyleAfterMarks(node.marks, attrStyle);
      if (storedStyleIsCanonical(stored, next)) continue;
      tr.setNodeAttribute(pos, INLINE_ATOM_RUN_STYLE_ATTR, next);
      continue;
    }
    if (inlineAtomRunStylesEqual(markStyle, withoutUnmarkedKeys(attrStyle))) continue;
    const parent = tr.doc.resolve(pos).parent;
    const marks = inlineAtomMarksFromRunStyle(doc.type.schema, attrStyle, node.marks, parent);
    if (!sameMarkSet(marks, node.marks)) {
      tr.setNodeMarkup(pos, undefined, node.attrs, marks);
    }
  }
  if (!tr.docChanged) return null;
  return tr.setMeta(INLINE_ATOM_RUN_STYLE_META, true);
}

/** `style` without the keys no mark holds (theme reference, inherited list):
 * what the atom's marks state when they agree with it. */
function withoutUnmarkedKeys(style: InlineAtomRunStyle | null): InlineAtomRunStyle | null {
  if (!style) return style;
  const out: Record<string, unknown> = { ...style };
  for (const key of [...THEME_KEYS, "fontFamilyEastAsia", "inherited"]) delete out[key];
  return Object.keys(out).length ? (out as InlineAtomRunStyle) : null;
}

function sameMarkSet(left: readonly Mark[], right: readonly Mark[]): boolean {
  return left.length === right.length && left.every((mark, index) => mark.eq(right[index]));
}

export const inlineAtomRunStyleKey = new PluginKey("inlineAtomRunStyle");

export const DocumentInlineAtomRunStyle = Extension.create({
  name: "documentInlineAtomRunStyle",
  onCreate({ editor }) {
    const tr = reconcileDocumentInlineAtomRunStyles(editor.state.tr);
    if (!tr) return;
    // A representation sync, not an edit: no Undo step, and a read-only
    // viewer still sees the atom drawn in its own format.
    trustReadOnlyDocumentMutation(tr, "layout-normalization");
    if (editor.state.storedMarks) tr.setStoredMarks(editor.state.storedMarks);
    editor.view.dispatch(tr);
  },
  addGlobalAttributes() {
    return [
      {
        types: [...RUN_STYLE_INLINE_ATOM_NAMES],
        attributes: {
          [INLINE_ATOM_RUN_STYLE_ATTR]: {
            default: null,
            // Rich copy and paste keep the atom's own formatting even where
            // the receiving editor does not read the mark spans around it.
            parseHTML: (element: HTMLElement) => {
              const encoded = element.getAttribute("data-run-style");
              if (!encoded || encoded.length > MAX_ENCODED_RUN_STYLE) return null;
              try {
                return normalizeInlineAtomRunStyle(JSON.parse(encoded));
              } catch {
                return null;
              }
            },
            renderHTML: (attrs: Record<string, unknown>) => {
              const style = normalizeInlineAtomRunStyle(attrs[INLINE_ATOM_RUN_STYLE_ATTR]);
              return style ? { "data-run-style": JSON.stringify(style) } : {};
            },
          },
        },
      },
    ];
  },
  addProseMirrorPlugins() {
    const editor = this.editor;
    return [
      new Plugin({
        key: inlineAtomRunStyleKey,
        // Never while an IME composes (a mark write would redraw the
        // composing line). A composition inserts text, not atoms; an atom a
        // skipped batch did touch is reconciled the next time one touches it.
        // ProseMirror never hands a plugin its own appended transaction, so
        // the reconcile cannot feed itself.
        appendTransaction: imeSafeAppendTransaction((transactions, _oldState, newState) => {
          if (!transactions.some((transaction) => transaction.docChanged)) return null;
          const tr = reconcileInlineAtomRunStyles(transactions, newState.tr);
          // A document loaded while the editor is read-only (a Word page's
          // first layout settling, a viewer): the sync is a representation's,
          // as onCreate's, and the read-only authority refused it untrusted --
          // the atoms kept their runStyle but drew without its marks (a bold
          // coloured REF field result drawn plain, its line measured
          
          if (tr && !editor.isEditable) trustReadOnlyDocumentMutation(tr, "layout-normalization");
          return tr;
        }),
      }),
    ];
  },
});
