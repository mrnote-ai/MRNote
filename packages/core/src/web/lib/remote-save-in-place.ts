/*!
 * MR Office - https://mroffice.ai
 * Copyright (C) 2026 MRNote. SPDX-License-Identifier: AGPL-3.0-only
 * Licensed under the GNU AGPL v3 with the additional terms in NOTICE.md.
 */
const held = new Map<string, number>();

export function holdRemoteSavesInPlace(pageId: string): () => void {
  held.set(pageId, (held.get(pageId) ?? 0) + 1);
  let released = false;
  return () => {
    if (released) return;
    released = true;
    const left = (held.get(pageId) ?? 1) - 1;
    if (left <= 0) held.delete(pageId); else held.set(pageId, left);
  };
}

export function followsRemoteSavesInPlace(pageId: string): boolean {
  return held.has(pageId);
}
