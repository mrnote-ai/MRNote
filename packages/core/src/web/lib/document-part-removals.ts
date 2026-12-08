/*!
 * MR Office - https://mroffice.ai
 * Copyright (C) 2026 MRNote. SPDX-License-Identifier: AGPL-3.0-only
 * Licensed under the GNU AGPL v3 with the additional terms in NOTICE.md.
 */
import type { Node as ProseMirrorNode } from "@tiptap/pm/model";
import type { Transaction } from "@tiptap/pm/state";
import { ReplaceAroundStep, ReplaceStep } from "@tiptap/pm/transform";

const removedByPage = new Map<string, Set<string>>();

function idOf(node: ProseMirrorNode): string | null {
  const id = (node.attrs as { block_id?: unknown } | null)?.block_id;
  return typeof id === "string" && id ? id : null;
}

/** Whether a transaction is the system's own (layout, a part's arrival). */
function systemTransaction(tr: Transaction): boolean {
  return tr.getMeta("structuralRebalance") !== undefined ||
    tr.getMeta("mrnoteReadOnlyTrustedDocumentMutation") !== undefined;
}

/** Note the blocks `tr` took out of the document of `pageId`. */
export function noteRemovedBlocks(pageId: string, tr: Transaction): void {
  if (!pageId || !tr.docChanged || systemTransaction(tr)) return;
  let taken: Set<string> | null = null;
  const put = new Set<string>();
  tr.steps.forEach((step, index) => {
    if (!(step instanceof ReplaceStep || step instanceof ReplaceAroundStep)) return;
    const { from, to } = step as unknown as { from: number; to: number };
    const before = tr.docs[index];
    if (to > from && before) {
      before.nodesBetween(from, to, (node, pos) => {
        if (pos < from || pos + node.nodeSize > to) return true;
        const id = idOf(node);
        if (id) (taken ??= new Set()).add(id);
        return true;
      });
    }
    (step as unknown as { slice: { content: { descendants(f: (node: ProseMirrorNode) => boolean | void): void } } }).slice.content.descendants((node) => {
      const id = idOf(node);
      if (id) put.add(id);
      return true;
    });
  });
  if (!taken) return;
  let removed = removedByPage.get(pageId);
  for (const id of taken as Set<string>) {
    if (put.has(id)) continue;
    if (!removed) removedByPage.set(pageId, (removed = new Set()));
    removed.add(id);
  }
}

/** Note blocks an edit of `pageId` took out, by id (a caller that knows). */
export function noteBlocksRemoved(pageId: string, ids: Iterable<string>): void {
  let removed = removedByPage.get(pageId);
  for (const id of ids) {
    if (!removed) removedByPage.set(pageId, (removed = new Set()));
    removed.add(id);
  }
}

/** Whether an edit of `pageId` took out the block `id`. */
export function blockRemovedByEdit(pageId: string, id: string): boolean {
  return removedByPage.get(pageId)?.has(id) === true;
}

/** Forget what was taken out of `pageId` (its view closed, or tests). */
export function forgetRemovedBlocks(pageId: string): void {
  removedByPage.delete(pageId);
}

/** The block id of each block of a part as saved (its JSON, one string a
 * block): the first `block_id` of a block's JSON is its own (a node's attrs
 * come before its content). */
export function savedBlockIds(savedBlocks: readonly string[]): string[] {
  const ids: string[] = [];
  for (const json of savedBlocks) {
    const match = /"block_id":"((?:[^"\\]|\\.)*)"/.exec(json.slice(0, 4096));
    if (match && json.indexOf('"content"') !== -1 && json.indexOf('"content"') < match.index) {
      // A block whose content comes before its attrs: read it whole.
      try {
        const id = (JSON.parse(json) as { attrs?: { block_id?: unknown } }).attrs?.block_id;
        if (typeof id === "string" && id) ids.push(id);
      } catch { /* no id */ }
      continue;
    }
    if (match) ids.push(JSON.parse(`"${match[1]}"`) as string);
  }
  return ids;
}
