/*!
 * MR Office - https://mroffice.ai
 * Copyright (C) 2026 MRNote. SPDX-License-Identifier: AGPL-3.0-only
 * Licensed under the GNU AGPL v3 with the additional terms in NOTICE.md.
 */
/** Word's theme font references (ST_Theme, ECMA-376 17.18.96): the values of
 * a run's `w:asciiTheme` / `w:hAnsiTheme` / `w:eastAsiaTheme` / `w:cstheme`,
 * which the font marks keep as `theme` so the run follows Design > Fonts. */
export const WORD_THEME_FONT_TOKENS = [
  "majorAscii", "majorHAnsi", "majorEastAsia", "majorBidi",
  "minorAscii", "minorHAnsi", "minorEastAsia", "minorBidi",
] as const;
export type WordThemeFontToken = (typeof WORD_THEME_FONT_TOKENS)[number];

export function normalizeWordThemeFontToken(value: unknown): WordThemeFontToken | null {
  return typeof value === "string" && (WORD_THEME_FONT_TOKENS as readonly string[]).includes(value)
    ? (value as WordThemeFontToken)
    : null;
}
