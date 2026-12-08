/*!
 * MR Office - https://mroffice.ai
 * Copyright (C) 2026 MRNote. SPDX-License-Identifier: AGPL-3.0-only
 * Licensed under the GNU AGPL v3 with the additional terms in NOTICE.md.
 */
// Part of the PDF native rewriting engine, a free compiled component of MR
// Office and not open source. Without it a line changed in two windows at
// once is not merged: the window that saves second keeps its words as the
// line's draft and says so.

export type PdfPeerLineMerge = Readonly<{
  text: string;
  oursOffsets: readonly number[];
}>;

export function mergePdfPeerLineWords(_base: string, _theirs: string, _ours: string): PdfPeerLineMerge | null {
  return null;
}

export function grownLineSelectionOn<Selection>(
  _boxes: readonly unknown[],
  _sourceSha256: string,
  _selection: Selection,
): Readonly<{ selection: Selection; text: string }> | null {
  return null;
}

export function pdfPeerMergeOptions(_options: unknown, _merge: PdfPeerLineMerge): Record<string, unknown> | undefined | null {
  return null;
}
