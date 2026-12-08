/*!
 * MR Office - https://mroffice.ai
 * Copyright (C) 2026 MRNote. SPDX-License-Identifier: AGPL-3.0-only
 * Licensed under the GNU AGPL v3 with the additional terms in NOTICE.md.
 */
import type * as Y from "yjs";
import type { Awareness } from "y-protocols/awareness";











const awarenessByDoc = new WeakMap<Y.Doc, Awareness>();

export function registerDocAwareness(doc: Y.Doc, awareness: Awareness): void {
  awarenessByDoc.set(doc, awareness);
}

export function docAwareness(doc: Y.Doc | null | undefined): Awareness | null {
  return doc ? awarenessByDoc.get(doc) ?? null : null;
}
