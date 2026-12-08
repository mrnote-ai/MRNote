/*!
 * MR Office - https://mroffice.ai
 * Copyright (C) 2026 MRNote. SPDX-License-Identifier: AGPL-3.0-only
 * Licensed under the GNU AGPL v3 with the additional terms in NOTICE.md.
 */
/**
 * Word's Modify Style on a paragraph style the file brought (Home > Styles >
 * right-click > Modify, the Styles pane's Modify): the style's own Font group
 * -- font, size, colour, bold, italic, underline -- changes in the document's
 * style graph (`doc.attrs.styleDefinitions`, which the save writes into
 * styles.xml), and every paragraph in that style follows: each run whose
 * formatting was the style's takes the new value, a run formatted directly
 * keeps its own (Word: direct formatting wins over the style). The page
 * states a run's look on the run, so following is that change on each run.
 *
 * One implementation for the Styles pane's dialog and the AI's
 * `document.style.modify` (H98 B10).
 */

import type { Editor } from "@tiptap/core";

import { TRACK_CHANGES_SKIP_META } from "./trackChangesExtension";
import { normalizeFontFamily, normalizeFontSize, normalizeTextColor } from "../extensions/TextStyling";

/** Word's "Heading" in the languages its built-in style names are shown in. */
export const HEADING_WORDS = new Set([
  "heading", "标题", "標題", "見出し", "제목", "titre", "überschrift", "título", "titolo", "заголовок",
  "kop", "rubrik", "nagłówek", "başlık", "tiêuđề", "judul", "หัวเรื่อง", "عنوان", "nadpis", "otsikko",
]);

export const compactStyleName = (value: string) => value.normalize("NFC").toLowerCase().replace(/\s+/g, "");

export type ImportedParagraphStyle = Record<string, unknown> & {
  styleId: string;
  name?: string;
  type?: string;
  rPr?: Record<string, unknown>;
};

/** The Font group fields a Modify Style changes; undefined = unchanged, null = removed. */
export interface ImportedStyleFontChange {
  fontFamily?: string | null;
  sizePt?: number | null;
  color?: string | null;
  bold?: boolean;
  italic?: boolean;
  underline?: boolean;
}

function importedParagraphStyles(editor: Editor): ImportedParagraphStyle[] {
  const definitions = (editor.state.doc.attrs as { styleDefinitions?: { styles?: unknown } }).styleDefinitions;
  const styles = (Array.isArray(definitions?.styles) ? definitions.styles : []) as ImportedParagraphStyle[];
  return styles.filter((style) => style && style.type === "paragraph" && typeof style.styleId === "string");
}

/** The imported Word paragraph style `name` names: by its name or id, or a
 *  heading level's name in Word's languages ("标题 1" is `heading 1`). */
export function importedParagraphStyleNamed(editor: Editor, name: string): ImportedParagraphStyle | null {
  const paragraphs = importedParagraphStyles(editor);
  const wanted = compactStyleName(name);
  const byName = paragraphs.find(
    (style) =>
      compactStyleName(style.styleId) === wanted ||
      (typeof style.name === "string" && compactStyleName(style.name) === wanted),
  );
  if (byName) return byName;
  const match = /^(.+?)(\d)$/.exec(wanted);
  if (!match || !HEADING_WORDS.has(match[1])) return null;
  const level = `heading${match[2]}`;
  return (
    paragraphs.find(
      (style) =>
        compactStyleName(style.styleId) === level ||
        (typeof style.name === "string" && compactStyleName(style.name) === level),
    ) ?? null
  );
}

export function importedParagraphStyleById(editor: Editor, styleId: string): ImportedParagraphStyle | null {
  return importedParagraphStyles(editor).find((style) => style.styleId === styleId) ?? null;
}

const px = (points: number) => `${Math.round(((points * 4) / 3) * 10000) / 10000}px`;
const pointsOf = (size: unknown): number | null => {
  const value = typeof size === "string" ? Number.parseFloat(size) : Number.NaN;
  if (!Number.isFinite(value)) return null;
  return typeof size === "string" && size.trim().endsWith("pt") ? value : (value * 3) / 4;
};
const bareFamily = (value: unknown) =>
  typeof value === "string" ? value.split(",")[0].trim().replace(/^['"]|['"]$/g, "").toLowerCase() : "";

/** The style's own Font group, as the Modify Style dialog shows it. */
export function importedStyleFontGroup(style: ImportedParagraphStyle): {
  fontFamily: string;
  sizePt: string;
  textColor: string;
  bold: boolean;
  italic: boolean;
  underline: boolean;
} {
  const rPr = (style.rPr ?? {}) as Record<string, unknown>;
  const fonts = (rPr.fonts ?? {}) as Record<string, unknown>;
  const color = (rPr.color as { val?: unknown } | undefined)?.val;
  return {
    fontFamily: typeof fonts.ascii === "string" ? fonts.ascii : typeof fonts.hAnsi === "string" ? fonts.hAnsi : "",
    sizePt: typeof rPr.fontSizeHalfPoints === "number" ? String(rPr.fontSizeHalfPoints / 2) : "",
    textColor: typeof color === "string" && /^[0-9a-f]{6}$/i.test(color) ? `#${color.toLowerCase()}` : "",
    bold: rPr.bold === true,
    italic: rPr.italic === true,
    underline: typeof rPr.underline === "string" && rPr.underline !== "none",
  };
}

/** `globalThis.__docsModifyNormalMirrorsOff = true`: Modify Style on Normal
 *  gives each run of a Normal paragraph the new value as a mark, as before. */
function modifyNormalMirrorsOff(): boolean {
  return (globalThis as { __docsModifyNormalMirrorsOff?: boolean }).__docsModifyNormalMirrorsOff === true;
}

/** `globalThis.__docsModifyStyleChainOff = true`: a run follows the style
 *  only where it holds the style's OWN size, colour or face, as before (a
 *  value the style inherits along w:basedOn read as the run's own). */
function styleChainOff(): boolean {
  return (globalThis as { __docsModifyStyleChainOff?: boolean }).__docsModifyStyleChainOff === true;
}

/** The size, colour and Latin face a paragraph in `style` draws: the style's
 *  own, else the nearest style along w:basedOn that states it (a loop or a
 *  missing style ends the walk), else the document defaults' (w:rPrDefault). */
function inheritedFontGroup(
  definitions: { styles: ImportedParagraphStyle[]; docDefaults?: unknown },
  style: ImportedParagraphStyle,
): Record<string, unknown> {
  const byId = new Map(definitions.styles.map((item) => [item.styleId, item] as const));
  const chain: Record<string, unknown>[] = [];
  const seen = new Set<string>();
  for (let item: ImportedParagraphStyle | undefined = style; item && !seen.has(item.styleId); ) {
    seen.add(item.styleId);
    chain.push((item.rPr ?? {}) as Record<string, unknown>);
    item = typeof item.basedOn === "string" ? byId.get(item.basedOn) : undefined;
  }
  const defaults = (definitions.docDefaults as { rPr?: unknown } | undefined)?.rPr;
  if (defaults && typeof defaults === "object") chain.push(defaults as Record<string, unknown>);
  const out: Record<string, unknown> = {};
  const first = (pick: (rPr: Record<string, unknown>) => unknown) => chain.map(pick).find((value) => value !== undefined);
  const size = first((rPr) => (typeof rPr.fontSizeHalfPoints === "number" ? rPr.fontSizeHalfPoints : undefined));
  if (size !== undefined) out.fontSizeHalfPoints = size;
  const color = first((rPr) => (typeof (rPr.color as { val?: unknown } | undefined)?.val === "string" ? rPr.color : undefined));
  if (color !== undefined) out.color = color;
  // A theme face (w:asciiTheme) wins over w:ascii where both are named
  // (ECMA-376 17.3.2.26); its name is not known here, so it ends the walk.
  const fonts = first((rPr) => {
    const group = (rPr.fonts ?? {}) as Record<string, unknown>;
    if (typeof group.asciiTheme === "string") return null;
    return typeof group.ascii === "string" ? group : undefined;
  });
  if (fonts) out.fonts = fonts;
  return out;
}

/** Applies `change` to the imported paragraph style `styleId` and every
 *  paragraph in it, in one transaction; false when nothing would change or
 *  the style is not there. */
export function modifyImportedParagraphStyle(
  editor: Editor,
  styleId: string,
  change: ImportedStyleFontChange,
): boolean {
  const style = importedParagraphStyleById(editor, styleId);
  if (!style) return false;
  const doc = editor.state.doc;
  const definitions = (doc.attrs as { styleDefinitions?: Record<string, unknown> }).styleDefinitions;
  if (!definitions || !Array.isArray(definitions.styles)) return false;
  const before = (style.rPr ?? {}) as Record<string, unknown>;
  const rPr: Record<string, unknown> = { ...before };
  // What a run that follows the style drew before the change: the style's
  // value, or the one it inherits along w:basedOn and then the document's
  // defaults (Word). A Heading 1 that states no size draws its toc 1's 11 pt;
  // a run of it marked 11 pt follows the style and takes the new size
  // (corpus R549-D01 WALK1: Heading 1 set to 18 pt, its runs kept 11 pt on
  // the page while the save -- and Word -- drew them at 18 pt).
  const inherited = styleChainOff()
    ? before
    : inheritedFontGroup(definitions as { styles: ImportedParagraphStyle[]; docDefaults?: unknown }, style);
  const oldColor =
    typeof (inherited.color as { val?: unknown } | undefined)?.val === "string"
      ? `#${String((inherited.color as { val: string }).val).toLowerCase()}`
      : null;
  const oldPoints = typeof inherited.fontSizeHalfPoints === "number" ? inherited.fontSizeHalfPoints / 2 : null;
  const oldFamily = bareFamily(((inherited.fonts ?? {}) as Record<string, unknown>).ascii);
  if (change.color !== undefined) {
    if (change.color === null) delete rPr.color;
    else rPr.color = { val: change.color.replace(/^#/, "").toUpperCase() };
  }
  if (change.sizePt !== undefined) {
    if (change.sizePt === null) {
      delete rPr.fontSizeHalfPoints;
      delete rPr.fontSizeCsHalfPoints;
    } else {
      const half = Math.round(change.sizePt * 2);
      rPr.fontSizeHalfPoints = half;
      rPr.fontSizeCsHalfPoints = half;
    }
  }
  if (change.fontFamily !== undefined) {
    // Word's Modify Style font box is the Latin text font (w:ascii / w:hAnsi);
    // the East Asian and complex-script faces stay the style's own.
    const fonts = { ...((before.fonts ?? {}) as Record<string, unknown>) };
    if (change.fontFamily === null) {
      delete fonts.ascii;
      delete fonts.hAnsi;
    } else {
      fonts.ascii = change.fontFamily;
      fonts.hAnsi = change.fontFamily;
      // A theme font named beside it wins over the face (ECMA-376 17.3.2.26:
      // w:ascii is ignored when w:asciiTheme is present), so the new face
      // takes the theme's place, as Word's Modify Style writes it (a Heading
      // 1 on +Headings kept drawing the theme font after the change).
      delete fonts.asciiTheme;
      delete fonts.hAnsiTheme;
    }
    if (Object.keys(fonts).length) rPr.fonts = fonts;
    else delete rPr.fonts;
  }
  if (change.bold !== undefined) rPr.bold = change.bold;
  if (change.italic !== undefined) rPr.italic = change.italic;
  if (change.underline !== undefined) {
    if (change.underline) rPr.underline = "single";
    else delete rPr.underline;
  }
  if (JSON.stringify(rPr) === JSON.stringify(before)) return false;
  const styles = (definitions.styles as ImportedParagraphStyle[]).map((item) =>
    item.styleId === style.styleId ? { ...item, rPr } : item,
  );
  const schema = editor.schema;
  const tr = editor.state.tr.setDocAttribute("styleDefinitions", { ...definitions, styles });
  // The document's default paragraph style (Normal): a run that follows it
  // states no font, size or colour on the page -- it draws the document's
  // mirrors of Normal (`defaultFontFamily`, `defaultFontSize`,
  // `defaultTextColor`), as the import reads them. Those mirrors change and
  // no run is given a mark: a mark is the run's own (direct) formatting, and
  // the save wrote every such run's paragraph again with the new font as
  // direct formatting (corpus R555-D18 E47: Normal set to Georgia 12 pt, each
  // untouched paragraph written with w:rFonts Georgia and w:sz 24). Every
  // paragraph that follows Normal takes the new value this way -- an unstyled
  // one too, which the per-style walk below never reached -- and a run with
  // its own value keeps it, as in Word. The save writes the change into
  // Normal only: the mirrors changing with the default style's definition is
  // Modify Style, not Set As Default (`patchback_settings`). A value taken
  // away from Normal (null) goes the run-by-run way below.
  const mirrored = new Set<"fontFamily" | "sizePt" | "color">();
  if (style.default === true && !modifyNormalMirrorsOff()) {
    if (change.fontFamily) {
      const family = normalizeFontFamily(`"${change.fontFamily}"`);
      if (family) {
        tr.setDocAttribute("defaultFontFamily", family);
        mirrored.add("fontFamily");
      }
    }
    if (typeof change.sizePt === "number") {
      const size = normalizeFontSize(px(change.sizePt));
      if (size) {
        tr.setDocAttribute("defaultFontSize", size);
        mirrored.add("sizePt");
      }
    }
    if (change.color) {
      const color = normalizeTextColor(change.color.toLowerCase());
      if (color) {
        tr.setDocAttribute("defaultTextColor", color);
        mirrored.add("color");
      }
    }
  }
  doc.descendants((node, position) => {
    if (!node.isTextblock || (node.attrs as { docxStyleId?: unknown }).docxStyleId !== style.styleId) return true;
    node.forEach((child, offset) => {
      if (!child.isText) return;
      const from = position + 1 + offset;
      const to = from + child.nodeSize;
      const mark = (name: string) => child.marks.find((item) => item.type.name === name);
      if (change.color !== undefined && schema.marks.textColor && !mirrored.has("color")) {
        const current = mark("textColor");
        const value = String(current?.attrs.color ?? "").toLowerCase();
        // "auto" where the style states no colour is the style's own (the
        // import marks a link run so, that it draws the text colour, not a
        // link's blue): it follows (corpus R549-D01 WALK1, a citation link
        // in Heading 1 stayed black while the save drew it red, as Word does).
        const own = current && value !== (oldColor ?? "") && !(value === "auto" && oldColor === null && !styleChainOff());
        if (!own) {
          tr.removeMark(from, to, schema.marks.textColor);
          if (change.color !== null) tr.addMark(from, to, schema.marks.textColor.create({ color: change.color.toLowerCase() }));
        }
      }
      if (change.sizePt !== undefined && schema.marks.fontSize && !mirrored.has("sizePt")) {
        const current = mark("fontSize");
        const points = current ? pointsOf(current.attrs.size) : null;
        const own = current && (oldPoints === null || points === null || Math.abs(points - oldPoints) > 0.05);
        if (!own) {
          tr.removeMark(from, to, schema.marks.fontSize);
          if (change.sizePt !== null) tr.addMark(from, to, schema.marks.fontSize.create({ size: px(change.sizePt) }));
        }
      }
      if (change.fontFamily !== undefined && schema.marks.fontFamily && !mirrored.has("fontFamily")) {
        const current = mark("fontFamily");
        const own = current && bareFamily(current.attrs.family) !== oldFamily;
        if (!own) {
          tr.removeMark(from, to, schema.marks.fontFamily);
          if (change.fontFamily !== null) {
            tr.addMark(from, to, schema.marks.fontFamily.create({ family: `"${change.fontFamily}"` }));
          }
        }
      }
      for (const [field, markName] of [["bold", "bold"], ["italic", "italic"], ["underline", "underline"]] as const) {
        const wanted = change[field];
        const type = schema.marks[markName];
        if (wanted === undefined || !type) continue;
        const current = mark(markName);
        // A direct choice (bold's value true/false) is the run's own.
        if (current && typeof current.attrs.value === "boolean") continue;
        if (wanted && !current) tr.addMark(from, to, type.create());
        if (!wanted && current) tr.removeMark(from, to, type);
      }
    });
    return false;
  });
  // Modify Style is no tracked change: Word records none for it, with Track
  // Changes on or off (a style's definition is not a revision), and the runs
  // that follow the style are still the style's. Recorded, every run of the
  // style became a formatting revision of its own -- direct formatting the
  // save then had to write run by run, and declined where it could not
  // (corpus R547-D10 E47: Normal modified in a tracked document).
  tr.setMeta(TRACK_CHANGES_SKIP_META, true);
  editor.view.dispatch(tr);
  return true;
}
