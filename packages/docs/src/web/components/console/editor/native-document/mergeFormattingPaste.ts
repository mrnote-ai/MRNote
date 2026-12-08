/*!
 * MR Office - https://mroffice.ai
 * Copyright (C) 2026 MRNote. SPDX-License-Identifier: AGPL-3.0-only
 * Licensed under the GNU AGPL v3 with the additional terms in NOTICE.md.
 */
/**
 * Paste Special > Merge Formatting (and the HTML modes of the toolbar's
 * one-shot paste): the slice replaces the selection, and the pasted text
 * takes the formatting of the text at the insertion point (WUA 127). A
 * selection across a section mark is deleted as Word deletes it first
 * (sectionMarkDeletion), then the slice goes where the range was.
 */
import type { Mark, Slice } from "@tiptap/pm/model";
import type { EditorState, Transaction } from "@tiptap/pm/state";

import { deleteSelectionAcrossSectionMark } from "./sectionMarkDeletion";

export function mergeFormattingPasteTransaction(
  state: EditorState,
  slice: Slice,
  destination: readonly Mark[],
): Transaction {
  const tr = state.tr;
  deleteSelectionAcrossSectionMark(tr);
  const insertFrom = tr.selection.from;
  tr.replaceSelection(slice);
  const insertTo = tr.selection.from;
  if (insertTo > insertFrom) {
    for (const mark of destination) tr.addMark(insertFrom, insertTo, mark);
  }
  return tr;
}
