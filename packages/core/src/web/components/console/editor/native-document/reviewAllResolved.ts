/*!
 * MR Office - https://mroffice.ai
 * Copyright (C) 2026 MRNote. SPDX-License-Identifier: AGPL-3.0-only
 * Licensed under the GNU AGPL v3 with the additional terms in NOTICE.md.
 */
import type { Editor } from "@tiptap/core";
import type { Transaction } from "@tiptap/pm/state";

export const REVIEW_ALL_RESOLVED_ATTR = "reviewAllResolved";

export type ReviewAllDecision = "accept" | "reject";

/**
 * The same decision as a transaction meta, always on: it rides the command's
 * own transaction to the save, which says it as the request's `review_all`
 * (lib/document-save-kind), not as anything in the document or its room, so
 * an older page or server never meets it (an older server ignores the
 * field). The server follows it where the saved words agree.
 */
export const REVIEW_ALL_META = "mrai:reviewAll";

export interface ReviewAllResolved {
  readonly decision: ReviewAllDecision;
  readonly source: string;
}

type ReviewAllSwitch = typeof globalThis & { __docsReviewAllResolvedOn?: unknown };

const SOURCE_IDENTITY = /^[A-Za-z0-9][A-Za-z0-9_.:-]{0,127}$/;
const SOURCES = new WeakMap<Editor, () => string | null | undefined>();

/** Whether the whole-document commands state their decision (default: no). */
export function reviewAllResolvedWritesOn(): boolean {
  if ((globalThis as ReviewAllSwitch).__docsReviewAllResolvedOn === true) return true;
  return typeof process !== "undefined" && process.env?.MRAI_DOCS_REVIEW_ALL_RESOLVED === "1";
}

/**
 * Tell the editor which Word package its page stands on: `source` returns the
 * source file's resource version id, or nothing for a page of no Word file
 * (the command host states it as MRAI_DOCS_REVIEW_ALL_SOURCE). Read when a
 * whole-document command runs, so a getter over a ref stays current.
 */
export function bindReviewAllSource(editor: Editor, source: () => string | null | undefined): () => void {
  SOURCES.set(editor, source);
  return () => {
    if (SOURCES.get(editor) === source) SOURCES.delete(editor);
  };
}

function sourceOf(editor: Editor): string | null {
  const bound = SOURCES.get(editor)?.();
  const stated =
    bound ?? (typeof process !== "undefined" ? process.env?.MRAI_DOCS_REVIEW_ALL_SOURCE : undefined) ?? null;
  return typeof stated === "string" && SOURCE_IDENTITY.test(stated) ? stated : null;
}

/**
 * State the whole-document decision on `tr`, the command's own transaction:
 * always as its REVIEW_ALL_META; as the document attribute only while the
 * switch is on and the page's Word package is known (no file to settle
 * anything in otherwise).
 */
export function stateReviewAllResolved(editor: Editor, tr: Transaction, decision: ReviewAllDecision): void {
  tr.setMeta(REVIEW_ALL_META, decision);
  if (!reviewAllResolvedWritesOn()) return;
  const source = sourceOf(editor);
  if (source === null) return;
  const current = (tr.doc.attrs as Record<string, unknown>)[REVIEW_ALL_RESOLVED_ATTR] as
    | Partial<ReviewAllResolved>
    | null
    | undefined;
  if (current && current.decision === decision && current.source === source) return;
  tr.setDocAttribute(REVIEW_ALL_RESOLVED_ATTR, { decision, source });
}

/** The attribute's value when it is a well-formed statement, else null. */
export function readReviewAllResolved(value: unknown): ReviewAllResolved | null {
  if (!value || typeof value !== "object" || Array.isArray(value)) return null;
  const { decision, source } = value as Record<string, unknown>;
  if ((decision !== "accept" && decision !== "reject") || typeof source !== "string" || !SOURCE_IDENTITY.test(source)) {
    return null;
  }
  return { decision, source };
}
