/*!
 * MR Office - https://mroffice.ai
 * Copyright (C) 2026 MRNote. SPDX-License-Identifier: AGPL-3.0-only
 * Licensed under the GNU AGPL v3 with the additional terms in NOTICE.md.
 */
// Part of the pagination engine, a free compiled component of MR Office and
// not open source. Without it a measurement keeps the node it measured for as
// long as the measurement is kept.
import type { Node as PmNode } from "@tiptap/pm/model";

export type Held<T extends object> = T | WeakRef<T>;
export type HeldNode = Held<PmNode>;

export function hold<T extends object>(value: T): Held<T> {
  return value;
}

export const holdNode: (node: PmNode) => HeldNode = hold;

export function heldIs<T extends object>(held: Held<T> | null | undefined, value: T | null | undefined): boolean {
  return held === value;
}

export const heldNodeIs: (held: HeldNode | null | undefined, node: PmNode | null | undefined) => boolean = heldIs;

export function holdsNodeStrongly(held: Held<object> | null | undefined): boolean {
  return held !== undefined && held !== null;
}
