/*!
 * MR Office - https://mroffice.ai
 * Copyright (C) 2026 MRNote. SPDX-License-Identifier: AGPL-3.0-only
 * Licensed under the GNU AGPL v3 with the additional terms in NOTICE.md.
 */
export type DeferredDocumentDraft = (() => void) & {
  /** Every update it carries is the member's own (not a projection only). */
  readonly authored: boolean;
  /** The same draft made of the editor's document as it is when run. */
  readonly live: () => void;
  /** Already reads the live document. */
  readonly readsLive?: boolean;
};

/** `window.__docsPartLoadDraftLiveOff = true`: a waiting draft keeps the
 * document of its update through a part's load (old). */
export function partLoadDraftLiveOff(): boolean {
  return typeof window !== "undefined" &&
    (window as Window & { __docsPartLoadDraftLiveOff?: boolean }).__docsPartLoadDraftLiveOff === true;
}

export function deferredDocumentDraft(atUpdate: () => void, live: () => void, authored: boolean): DeferredDocumentDraft {
  return Object.assign(() => atUpdate(), { authored, live });
}

/** The draft waiting (if any) once a part's blocks went in: one that reads the live document. */
export function deferredDraftAfterPartLoad(pending: (() => void) | null): (() => void) | null {
  const draft = pending as Partial<DeferredDocumentDraft> | null;
  if (!pending || !draft || typeof draft.live !== "function" || draft.readsLive || partLoadDraftLiveOff()) return pending;
  const live = draft.live;
  return Object.assign(() => live(), { authored: draft.authored === true, live, readsLive: true });
}
