/*!
 * MR Office - https://mroffice.ai
 * Copyright (C) 2026 MRNote. SPDX-License-Identifier: AGPL-3.0-only
 * Licensed under the GNU AGPL v3 with the additional terms in NOTICE.md.
 */
import { onPdfOpeningPaintEnd } from "./pdf/first-page-paint";
import { PRESENTATION_FIRST_SLIDE_PAINTED_EVENT } from "./presentation/first-slide-painted";

const listeners = new Set<() => void>();
let lastEditableAt = 0;

/** An editor's opened document takes input now. Cheap; safe to call more than once. */
export function noteDocumentEditable(): void {
  lastEditableAt = Date.now();
  for (const listener of [...listeners]) {
    try {
      listener();
    } catch {
      // a listener's failure is its own
    }
  }
}

/** When a document of this tab last became editable (Date.now() ms; 0 = none yet). */
export function lastDocumentEditableAt(): number {
  return lastEditableAt;
}

/** Told each time a document of this tab becomes editable. Returns the unsubscribe. */
export function onDocumentEditable(listener: () => void): () => void {
  listeners.add(listener);
  return () => {
    listeners.delete(listener);
  };
}

if (typeof window !== "undefined") {
  window.addEventListener(PRESENTATION_FIRST_SLIDE_PAINTED_EVENT, () => noteDocumentEditable());
  onPdfOpeningPaintEnd(() => noteDocumentEditable());
}

export function resetDocumentEditableForTest(): void {
  lastEditableAt = 0;
  listeners.clear();
}
