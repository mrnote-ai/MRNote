/*!
 * MR Office - https://mroffice.ai
 * Copyright (C) 2026 MRNote. SPDX-License-Identifier: AGPL-3.0-only
 * Licensed under the GNU AGPL v3 with the additional terms in NOTICE.md.
 */
import { reloadAfterEditorHandover } from "./editor-draft-handover";
import { reportClientError } from "./errors/report-beacon";
import { noteAppReload } from "./reload-reason";
import { WEB_BUILD_RELOAD_NEEDED_EVENT } from "./web-build";

const RELOAD_KEY = "mrnote:stale-code-reload-at";
export const STALE_CODE_RELOAD_GAP_MS = 10 * 60_000;

export function isChunkLoadFailure(error: unknown): boolean {
  if (!error || typeof error !== "object") return false;
  const { name, message } = error as { name?: unknown; message?: unknown };
  return (
    name === "ChunkLoadError" ||
    /Loading (?:CSS )?chunk|Failed to load chunk|Failed to fetch dynamically imported module|Importing a module script failed/i.test(
      String(message ?? ""),
    )
  );
}


















export const LEAVING_GRACE_MS = 30_000;
let leavingAt = 0;
let deferredReload: ReturnType<typeof setTimeout> | null = null;
let leaveWatched = false;

/** The page has started to go to another document (or is going away). */
export function noteLeavingPage(at: number = Date.now()): void {
  leavingAt = at;
}

function watchLeaving(): void {
  if (leaveWatched || typeof window === "undefined") return;
  leaveWatched = true;
  const mark = () => noteLeavingPage();
  window.addEventListener("beforeunload", mark);
  window.addEventListener("pagehide", mark);
  // Back from the back/forward cache: the page did not go after all.
  window.addEventListener("pageshow", (event) => {
    if ((event as PageTransitionEvent).persisted) leavingAt = 0;
  });
  const navigation = (window as unknown as { navigation?: EventTarget }).navigation;
  navigation?.addEventListener?.("navigate", (event) => {
    const e = event as Event & { destination?: { sameDocument?: boolean }; downloadRequest?: string | null };
    if (e.destination && !e.destination.sameDocument && !e.downloadRequest) mark();
  });
}

if (typeof window !== "undefined") watchLeaving();

/** For tests: forget any leave and any reload waiting on one. */
export function resetLeavingForTests(): void {
  leavingAt = 0;
  if (deferredReload !== null) clearTimeout(deferredReload);
  deferredReload = null;
}

/**
 * Reload now unless an automatic reload was tried a moment ago; true when it
 * reloads, or when it waits on a navigation the page has begun (see
 * {@link LEAVING_GRACE_MS}: nothing to tell the visitor about meanwhile).
 */
export function reloadForMissingCode(now: number = Date.now(), reload: () => void = reloadAfterEditorHandover): boolean {
  if (leavingAt > 0 && now - leavingAt >= 0 && now - leavingAt < LEAVING_GRACE_MS) {
    if (deferredReload === null) {
      deferredReload = setTimeout(() => {
        deferredReload = null;
        // Still here: either the leave was called off, or the next page is slow to come (a navigation can stay
        // pending longer than any grace). A reload now could still take the visitor back from where they are going,
        // so the page only offers it: the notice with its Reload button.
        window.dispatchEvent(new CustomEvent(WEB_BUILD_RELOAD_NEEDED_EVENT));
      }, LEAVING_GRACE_MS - (now - leavingAt));
    }
    return true;
  }
  try {
    const last = Number(window.sessionStorage.getItem(RELOAD_KEY) ?? 0);
    if (now - last < STALE_CODE_RELOAD_GAP_MS) return false;
    window.sessionStorage.setItem(RELOAD_KEY, String(now));
  } catch {
    // Without storage there is no way to tell a loop: never reload by itself.
    return false;
  }
  noteAppReload("missing_code");
  reload();
  return true;
}

/** Set by BuildAssetGuard once it watches the page; until then the early watch answers. */
export const ASSET_GUARD_MOUNTED_GLOBAL = "__mraiBuildAssetGuardMounted";
let earlyInstalled = false;








export function installEarlyChunkFailureReload(
  report: (error: Error) => void = reportClientError,
  reload: () => boolean = () => reloadForMissingCode(),
): void {
  if (earlyInstalled || typeof window === "undefined") return;
  earlyInstalled = true;
  const onFailure = (error: unknown) => {
    if ((window as unknown as Record<string, unknown>)[ASSET_GUARD_MOUNTED_GLOBAL] === true) return;
    // A print page is left to its driver (as BuildAssetGuard leaves it).
    if (window.location.pathname.includes("/render/")) return;
    if (!isChunkLoadFailure(error)) return;
    try {
      report(error instanceof Error ? error : new Error(String((error as { message?: unknown })?.message ?? error)));
    } catch {
      // Reporting never stands in the way of mending the page.
    }
    reload();
  };
  window.addEventListener("unhandledrejection", (event) => onFailure(event.reason));
  window.addEventListener("error", (event) => onFailure(event.error ?? { message: event.message }));
}
