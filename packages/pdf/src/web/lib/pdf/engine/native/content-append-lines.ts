/*!
 * MR Office - https://mroffice.ai
 * Copyright (C) 2026 MRNote. SPDX-License-Identifier: AGPL-3.0-only
 * Licensed under the GNU AGPL v3 with the additional terms in NOTICE.md.
 */
/**
 * The line breaks of a content append's words (content-append-wrap.ts): at
 * spaces, between CJK characters, and inside a word only when the word
 * alone is wider than the line; spaces hang past the edge, and a line does
 * not start with the spaces it broke at. Each piece is measured with
 * `measure` -- the planner's glyph advances on the server, the browser's
 * measure of the same face in the editor.
 */

/** CJK ideographs, kana, hangul and their punctuation: a line may break
 * before or after any of them. */
const CJK = /[⺀-鿿가-힯豈-﫿＀-￯　-〿]/u;

export function breakPdfContentAppendLines(
  pieces: readonly Readonly<{ text: string; width: number }>[],
  maxWidth: number,
): string[] {
  const lines: string[] = [];
  let start = 0;
  while (start < pieces.length) {
    let width = 0;
    let end = start;
    // The last place the line may end (exclusive piece index), if any.
    let lastBreak = -1;
    while (end < pieces.length) {
      const piece = pieces[end]!;
      const isSpace = /^\s+$/u.test(piece.text);
      // Spaces hang past the edge; anything else must fit.
      if (!isSpace && width + piece.width > maxWidth && end > start) break;
      width += piece.width;
      end += 1;
      if (isSpace) lastBreak = end;
      else if (CJK.test(piece.text) || (end < pieces.length && CJK.test(pieces[end]!.text))) lastBreak = end;
    }
    const stop = end >= pieces.length || lastBreak <= start ? end : lastBreak;
    lines.push(pieces.slice(start, stop).map((piece) => piece.text).join("").trimEnd());
    start = stop;
    while (start < pieces.length && /^\s+$/u.test(pieces[start]!.text)) start += 1;
  }
  return lines;
}

/** The text broken into the lines `maxWidth` holds, each character measured
 * by `measure`; its own line breaks kept, an empty paragraph kept empty. */
export function wrapPdfContentAppendTextByMeasure(
  text: string,
  maxWidth: number,
  measure: (character: string) => number,
): string {
  if (!(maxWidth > 0)) return text;
  return text.split(/\r?\n/u).map((paragraph) => paragraph.trim()
    ? breakPdfContentAppendLines(Array.from(paragraph, (character) => ({ text: character, width: measure(character) })), maxWidth).join("\n")
    : "").join("\n");
}

/**
 * How far the last line of `text` runs once appended: every character at
 * its own advance (`measure`), as the append sets them -- no pair kerning,
 * no ligature, which a browser's measure of the whole string would add.
 * Words appended after it on the same line start there.
 */
export function pdfContentAppendLastLineAdvance(
  text: string,
  measure: (character: string) => number,
): number {
  const line = text.slice(Math.max(text.lastIndexOf("\n"), text.lastIndexOf("\r")) + 1);
  let advance = 0;
  for (const character of line) {
    const width = measure(character);
    if (Number.isFinite(width) && width > 0) advance += width;
  }
  return advance;
}

// The names newer editors read from this module, which the frozen engine
// predates: inert, as the frozen engine behaves (a block of added lines is
// measured by its line height alone and written where it was put).

export const PDF_CONTENT_APPEND_FACE_EM = Object.freeze({ ascent: 1, descent: 0 });
export const PDF_CONTENT_APPEND_SHAPED_FACE_EM = Object.freeze({ ascent: 1, descent: 0 });

/** How far a block of `rows` rows reaches below its top: a line height for each row. */
export function pdfContentAppendBlockHeight(
  rows: number,
  _fontSize: number,
  lineHeight: number,
  _face: Readonly<{ ascent: number; descent: number }> = PDF_CONTENT_APPEND_FACE_EM,
): number {
  return Math.max(0, rows) * lineHeight;
}

/** Where a block of added lines stands: where it was put. */
export function fitPdfContentAppendBlockOnPage(block: Readonly<{
  x: number; top: number; width: number; height: number;
}>): Readonly<{ x: number; top: number; moved: boolean }> | null {
  return Object.freeze({ x: block.x, top: block.top, moved: false });
}
