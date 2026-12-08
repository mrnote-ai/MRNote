/*!
 * MR Office - https://mroffice.ai
 * Copyright (C) 2026 MRNote. SPDX-License-Identifier: AGPL-3.0-only
 * Licensed under the GNU AGPL v3 with the additional terms in NOTICE.md.
 */
import {
  isInsertedReaderPage,
  storedPageOfReaderPage,
  type PdfInsertedReaderPages,
} from "@mrnote/core/web/lib/pdf/inserted-page-identity.ts";
import type { KeyedEditHistoryEntry } from "../../../../../lib/pdf/edit-history";

import type { PdfTextBoxEdit, PdfTextBoxSelection } from "../PdfTextBoxOverlay";
import type { PdfViewerTextBoxAuthoring } from "./PDFViewerProps";


















/** A box as the reader's layers show it: one on an inserted page under that
 * page's reader number (0-based); null for one whose page is gone. The same
 * object for the same box and page. */
const shownBoxes = new WeakMap<PdfTextBoxEdit, { page: number; shown: PdfTextBoxEdit }>();
export function textBoxOnReaderPage(
  edit: PdfTextBoxEdit,
  pages: PdfInsertedReaderPages,
): PdfTextBoxEdit | null {
  if (!edit.insertedPageId) return edit;
  const reader = pages.readerPageOf.get(edit.insertedPageId);
  if (reader === undefined) return null;
  const kept = shownBoxes.get(edit);
  if (kept && kept.page === reader - 1) return kept.shown;
  const shown = { ...edit, page: reader - 1 };
  shownBoxes.set(edit, { page: reader - 1, shown });
  return shown;
}

/** A box handed back by a layer as the window keeps it: one on an inserted
 * page's reader number on the page before it, with the page's id. One made
 * there names no id yet; it takes the page's. Any other is unchanged. */
export function textBoxOnStoredPage(
  edit: PdfTextBoxEdit,
  pages: PdfInsertedReaderPages,
): PdfTextBoxEdit {
  const stored = storedPageOfReaderPageIndex(edit.page, pages);
  if (!stored) return edit;
  return { ...edit, page: stored.page, insertedPageId: stored.insertedPageId };
}

/** The 0-based page a 0-based reader page index is kept under, with the
 * inserted page's id; null for an upload page's (kept as it is). */
function storedPageOfReaderPageIndex(
  pageIndex: number,
  pages: PdfInsertedReaderPages,
): { page: number; insertedPageId: string } | null {
  if (!isInsertedReaderPage(pageIndex + 1)) return null;
  const stored = storedPageOfReaderPage(pageIndex + 1, pages);
  return stored?.insertedPageId ? { page: stored.page - 1, insertedPageId: stored.insertedPageId } : null;
}

/** The window's boxes as the reader shows them (a box whose inserted page
 * is gone is not shown: it went with its page). The same list back when no
 * box is on an inserted page, and the same list for the same list and pages. */
const shownLists = new WeakMap<ReadonlyArray<PdfTextBoxEdit>, { pages: PdfInsertedReaderPages; shown: ReadonlyArray<PdfTextBoxEdit> }>();
export function textBoxesOnReaderPages(
  edits: ReadonlyArray<PdfTextBoxEdit>,
  pages: PdfInsertedReaderPages,
): ReadonlyArray<PdfTextBoxEdit> {
  if (!edits.some((edit) => edit.insertedPageId)) return edits;
  const kept = shownLists.get(edits);
  if (kept && kept.pages === pages) return kept.shown;
  const shown = edits.flatMap((edit) => {
    const box = textBoxOnReaderPage(edit, pages);
    return box ? [box] : [];
  });
  shownLists.set(edits, { pages, shown });
  return shown;
}

type Callbacks = Pick<PdfViewerTextBoxAuthoring, "onEditsChange" | "onTextBoxHistory" | "onSelectionChange">;
/** The turned callbacks of the window's own, by them and the pages. */
const turnedCallbacks = new WeakMap<PdfViewerTextBoxAuthoring["onEditsChange"], {
  pages: PdfInsertedReaderPages;
  from: Callbacks;
  turned: Callbacks;
}>();

function callbacksOnReaderPages(authoring: PdfViewerTextBoxAuthoring, pages: PdfInsertedReaderPages): Callbacks {
  const kept = turnedCallbacks.get(authoring.onEditsChange);
  if (kept && kept.pages === pages && kept.from.onTextBoxHistory === authoring.onTextBoxHistory &&
    kept.from.onSelectionChange === authoring.onSelectionChange) return kept.turned;
  const { onEditsChange, onTextBoxHistory, onSelectionChange } = authoring;
  const toStored = (edit: PdfTextBoxEdit) => textBoxOnStoredPage(edit, pages);
  const toStoredList = (list: PdfTextBoxEdit[]) => list.map(toStored);
  // A function update is given the window's whole list as the layers see it,
  // the boxes of a page no longer shown kept as they are (not dropped by the
  // update), and its answer turned back.
  const asSeen = (current: PdfTextBoxEdit[]) => current.map((edit) => textBoxOnReaderPage(edit, pages) ?? edit);
  const historyToStored = (entry: KeyedEditHistoryEntry<PdfTextBoxEdit>): KeyedEditHistoryEntry<PdfTextBoxEdit> => ({
    ...entry,
    page: storedPageOfReaderPageIndex(entry.page, pages)?.page ?? entry.page,
    changes: entry.changes.map((change) => ({
      ...change,
      ...(change.before ? { before: toStored(change.before) } : {}),
      ...(change.after ? { after: toStored(change.after) } : {}),
    })),
  });
  const turned: Callbacks = {
    onEditsChange: (update) =>
      onEditsChange(typeof update === "function"
        ? (current) => toStoredList(update(asSeen(current)))
        : toStoredList(update)),
    onTextBoxHistory: onTextBoxHistory
      ? (entry: KeyedEditHistoryEntry<PdfTextBoxEdit>) => onTextBoxHistory(historyToStored(entry))
      : undefined,
    onSelectionChange: onSelectionChange
      ? (selection: PdfTextBoxSelection | null) => onSelectionChange(selection
          ? { ...selection, page: storedPageOfReaderPageIndex(selection.page, pages)?.page ?? selection.page }
          : null)
      : undefined,
  };
  turnedCallbacks.set(onEditsChange, { pages, from: { onEditsChange, onTextBoxHistory, onSelectionChange }, turned });
  return turned;
}

/** The ribbon's command on a box the reader shows on an inserted page, under
 * that page's reader number; the same object for the same command. */
const turnedCommands = new WeakMap<object, { page: number; turned: NonNullable<PdfViewerTextBoxAuthoring["contextCommand"]> }>();
function commandOnReaderPage(
  command: PdfViewerTextBoxAuthoring["contextCommand"],
  edits: ReadonlyArray<PdfTextBoxEdit>,
): PdfViewerTextBoxAuthoring["contextCommand"] {
  if (!command) return command;
  const page = edits.find((edit) => edit.id === command.id && isInsertedReaderPage(edit.page + 1))?.page;
  if (page === undefined) return command;
  const kept = turnedCommands.get(command);
  if (kept && kept.page === page) return kept.turned;
  const turned = { ...command, page };
  turnedCommands.set(command, { page, turned });
  return turned;
}

/**
 * The window's text-box authoring as the reader's layers use it: boxes on
 * inserted pages under their reader numbers, and every box, history entry
 * and selection they hand back on the window's pages. The same object when
 * no page is inserted; its list, boxes and callbacks the same objects while
 * the window's are.
 */
export function textBoxAuthoringOnReaderPages(
  authoring: PdfViewerTextBoxAuthoring | undefined,
  pages: PdfInsertedReaderPages,
): PdfViewerTextBoxAuthoring | undefined {
  if (!authoring || pages.readerPageOf.size === 0) return authoring;
  const edits = textBoxesOnReaderPages(authoring.edits, pages);
  const callbacks = callbacksOnReaderPages(authoring, pages);
  return {
    ...authoring,
    edits,
    onEditsChange: callbacks.onEditsChange,
    ...(callbacks.onTextBoxHistory ? { onTextBoxHistory: callbacks.onTextBoxHistory } : {}),
    ...(callbacks.onSelectionChange ? { onSelectionChange: callbacks.onSelectionChange } : {}),
    // The window's ribbon names the box on the page it keeps it on.
    contextCommand: commandOnReaderPage(authoring.contextCommand, edits),
  };
}
