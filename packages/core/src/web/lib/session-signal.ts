/*!
 * MR Office - https://mroffice.ai
 * Copyright (C) 2026 MRNote. SPDX-License-Identifier: AGPL-3.0-only
 * Licensed under the GNU AGPL v3 with the additional terms in NOTICE.md.
 */
import { readCookie } from "./cookie";

/** lib/auth-state's own event, sent when the hint is written or cleared. */
export const AUTH_STATE_EVENT = "auth-state-change";

/** Set by lib/auth-state markEmbedSessionSignedIn: an embedded editor's frame, signed in for its whole life. */
export const EMBED_SIGNED_IN_GLOBAL = "__mroEmbedSessionSignedIn";

export function hasSessionSignal(): boolean {
  return (
    (globalThis as Record<string, unknown>)[EMBED_SIGNED_IN_GLOBAL] === true ||
    readCookie("auth_state") === "1"
  );
}

export function onSessionSignalChange(listener: () => void): () => void {
  if (typeof window === "undefined") return () => undefined;
  window.addEventListener(AUTH_STATE_EVENT, listener);
  return () => window.removeEventListener(AUTH_STATE_EVENT, listener);
}
