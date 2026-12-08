/*!
 * MR Office - https://mroffice.ai
 * Copyright (C) 2026 MRNote. SPDX-License-Identifier: AGPL-3.0-only
 * Licensed under the GNU AGPL v3 with the additional terms in NOTICE.md.
 */
/**
 * The editor an imported file opens in, loaded while the import is still on
 * its way. A first opening after an import waited for the editor's code
 * (the workbook editor alone is 4 MB) after the import's seconds, when the
 * browser had been idle through them; started with the upload, it is in
 * place by the time the page opens. Best effort, once per editor: a failed
 * load leaves the window to load it as it always did.
 */

import { preloadEditorWindow, preloadPageWindowParts, readFontFacesWhenIdle } from "./document-window-preload";

export type PreloadedEditorKind = "pdf" | "docx" | "xlsx" | "pptx";

const started = new Set<PreloadedEditorKind>();

/**
 * `window.__importWindowAheadOff = true`: a deck's or a workbook's window is
 * loaded as before (its code asked for with the upload only, the window
 * mounting through `lazy`).
 */
function importWindowAheadOff(): boolean {
  return (globalThis as { __importWindowAheadOff?: boolean }).__importWindowAheadOff === true;
}

/** The window a deck or a workbook opens in (document-window-preload). */
function importedWindowKind(kind: PreloadedEditorKind): "presentation" | "spreadsheet" | null {
  return kind === "pptx" ? "presentation" : kind === "xlsx" ? "spreadsheet" : null;
}













export function preloadImportedFileWindows(files: readonly { name: string }[]): void {
  if (typeof window === "undefined" || process.env.NODE_ENV === "test" || importWindowAheadOff()) return;
  for (const file of files) {
    const extension = /\.(pptx|xlsx)$/i.exec(file.name)?.[1]?.toLowerCase();
    if (extension === "pptx" || extension === "xlsx") preloadEditorWindow(importedWindowKind(extension)!);
  }
}

export function preloadPageEditorCode(kind: PreloadedEditorKind): void {
  // Not under a test runner: a unit test of an import would compile the editor.
  if (typeof window === "undefined" || process.env.NODE_ENV === "test" || started.has(kind)) return;
  const windowKind = importedWindowKind(kind);
  if (windowKind && !importWindowAheadOff()) {
    // As the window mounts it (preloadImportedFileWindows), not a bare module.
    preloadEditorWindow(windowKind);
    return;
  }
  started.add(kind);
  preloadPageWindowParts(kind === "xlsx" ? "spreadsheet" : kind === "pptx" ? "presentation" : kind === "pdf" ? "pdf" : "document");
  const load = kind === "xlsx"
    ? () => import("@mrnote/sheets/web/components/notebook/contents/SpreadsheetWindow.tsx")
    : kind === "pptx"
      ? () => import("@mrnote/slides/web/components/notebook/contents/PresentationWindow.tsx")
      : kind === "pdf"
        ? () => import("@mrnote/pdf/web/components/notebook/contents/PdfPageWindow.tsx")
        : () => import("../components/notebook/contents/NoteWindow");
  void load().then(() => {
    // A Word import's window is here seconds before its page: the page's
    // @font-face rules are read meanwhile, not by its first layout pass
    // (document-window-preload `preloadDocumentWindow`; same switch).
    if (kind === "docx" &&
      (globalThis as { __docsFaceIndexAheadOff?: boolean }).__docsFaceIndexAheadOff !== true) readFontFacesWhenIdle();
  }).catch(() => {
    started.delete(kind);
  });
}

let firstPagesViewStarted = false;

/**
 * A Word import's first pages: their view and the editor in it, loaded while
 * the server reads them, so they are drawn and take input the moment they
 * arrive (no empty frame for React to hold them behind). Best effort, once;
 * `window.__docsFirstPagesViewAheadOff = true` leaves them to load as they
 * are drawn.
 */
export function preloadDocxFirstPagesView(): void {
  if (typeof window === "undefined" || process.env.NODE_ENV === "test" || firstPagesViewStarted) return;
  if ((globalThis as { __docsFirstPagesViewAheadOff?: boolean }).__docsFirstPagesViewAheadOff === true) return;
  firstPagesViewStarted = true;
  void import("../components/notebook/LocalFilePreviewLayer")
    .then((module) => module.preloadDocxFirstPagesView())
    .catch(() => {
      firstPagesViewStarted = false;
    });
}
