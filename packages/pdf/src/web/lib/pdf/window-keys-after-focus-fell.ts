/*!
 * MR Office - https://mroffice.ai
 * Copyright (C) 2026 MRNote. SPDX-License-Identifier: AGPL-3.0-only
 * Licensed under the GNU AGPL v3 with the additional terms in NOTICE.md.
 */
import { resolveEditHistoryShortcut } from "./edit-history";

/** The PDF window the last press was made in. */
let lastPressedRoot: HTMLElement | null = null;














export function bindPdfWindowHistoryKeysAfterFocusFell(
  root: HTMLElement,
  press: (shortcut: "undo" | "redo") => void,
): () => void {
  const doc = root.ownerDocument;
  const onPointerDown = (event: Event) => {
    if (event.target instanceof Node && root.contains(event.target)) lastPressedRoot = root;
    else if (lastPressedRoot === root) lastPressedRoot = null;
  };
  const onKeyDown = (event: KeyboardEvent) => {
    if (lastPressedRoot !== root || !root.isConnected || event.defaultPrevented || event.isComposing) return;
    if (doc.activeElement !== doc.body || event.target !== doc.body) return;
    const shortcut = resolveEditHistoryShortcut(event);
    if (!shortcut) return;
    event.preventDefault();
    press(shortcut);
  };
  doc.addEventListener("pointerdown", onPointerDown, true);
  doc.addEventListener("keydown", onKeyDown);
  return () => {
    doc.removeEventListener("pointerdown", onPointerDown, true);
    doc.removeEventListener("keydown", onKeyDown);
    if (lastPressedRoot === root) lastPressedRoot = null;
  };
}
