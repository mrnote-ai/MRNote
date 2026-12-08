/*!
 * MR Office - https://mroffice.ai
 * Copyright (C) 2026 MRNote. SPDX-License-Identifier: AGPL-3.0-only
 * Licensed under the GNU AGPL v3 with the additional terms in NOTICE.md.
 */
import { createContext, useContext, useMemo, useSyncExternalStore } from "react";
import { onSessionSignalChange } from "./session-signal";

export type RibbonLayout = "classic" | "single";
export type RibbonShow = "always" | "tabs" | "auto";

export interface RibbonDisplay {
  layout: RibbonLayout;
  show: RibbonShow;
}

export const DEFAULT_RIBBON_DISPLAY: RibbonDisplay = Object.freeze({ layout: "classic", show: "always" });
export const RIBBON_DISPLAY_STORAGE_KEY = "mrai.ribbon.display";
const EVENT = "mrai:ribbon-display";

let memory: RibbonDisplay | null = null;
let cached: { raw: string | null; value: RibbonDisplay } | null = null;
let serverAsked = false;

export function normalizeRibbonDisplay(value: unknown): RibbonDisplay {
  const record = value && typeof value === "object" ? (value as Record<string, unknown>) : {};
  return {
    layout: record.layout === "single" ? "single" : "classic",
    show: record.show === "tabs" || record.show === "auto" ? record.show : "always",
  };
}

 
export function readRibbonDisplay(): RibbonDisplay {
  return DEFAULT_RIBBON_DISPLAY;
}

export function writeRibbonDisplay(patch: Partial<RibbonDisplay>): RibbonDisplay {
  return DEFAULT_RIBBON_DISPLAY;
}

/**
 * Once per page load: take the account's choice when it differs from this
 * browser's. Asked after the first screen (CONTRACTS 11.2 / 11.2.1): the
 * ribbon is drawn from what this browser already holds, and a request that
 * only serves another device's choice does not stand before the page.
 */
function askServerOnce(): void {
  return;
}

function subscribe(listener: () => void): () => void {
  if (typeof window === "undefined") return () => {};
  askServerOnce();
  const onStorage = (event: StorageEvent) => {
    if (event.key === null || event.key === RIBBON_DISPLAY_STORAGE_KEY) listener();
  };
  window.addEventListener(EVENT, listener);
  window.addEventListener("storage", onStorage);
  const stopSession = onSessionSignalChange(askServerOnce);
  return () => {
    window.removeEventListener(EVENT, listener);
    window.removeEventListener("storage", onStorage);
    stopSession();
  };
}

/** The person's ribbon display, live across editors, windows and tabs. */





export const RibbonLayoutOverrideContext = createContext<RibbonLayout | null>(null);






export const RibbonShowOverrideContext = createContext<RibbonShow | null>(null);

export function useRibbonDisplay(): RibbonDisplay {
  const chosen = useSyncExternalStore(subscribe, readRibbonDisplay, () => DEFAULT_RIBBON_DISPLAY);
  const forced = useContext(RibbonLayoutOverrideContext);
  const shown = useContext(RibbonShowOverrideContext);
  return useMemo(() => {
    const laid = forced && forced !== chosen.layout ? { ...chosen, layout: forced } : chosen;
    return shown && shown !== laid.show ? { ...laid, show: shown } : laid;
  }, [chosen, forced, shown]);
}

// --- single-line priorities ---------------------------------------------------

/**
 * A command's place in the single-line ribbon: 1 stays on the line first,
 * 2 next, 3 goes to the "…" overflow first. An editor marks its commands
 * either in JSX (`data-ribbon-priority="1"` on the control or any wrapper
 * around it) or by registering a resolver for its ribbon, which is how a
 * large existing ribbon is marked without touching its markup.
 */
export type RibbonPriority = 1 | 2 | 3;
export type RibbonPriorityResolver = (unit: HTMLElement, tab: string) => RibbonPriority | null;

const resolvers = new Map<string, RibbonPriorityResolver>();

/** `ribbonId` is the ribbon's test id prefix ("note-editor", "spreadsheet", …). */
/** Fired on `window` when an editor registers (or withdraws) its priorities: a line already laid out is laid out again. */
export const RIBBON_PRIORITIES_EVENT = "mrai:ribbon-priorities";

function announcePriorities(): void {
  if (typeof window !== "undefined") window.dispatchEvent(new Event(RIBBON_PRIORITIES_EVENT));
}

export function registerRibbonPriorities(ribbonId: string, resolver: RibbonPriorityResolver): () => void {
  resolvers.set(ribbonId, resolver);
  // An editor registers after its first screen; the tab in view was laid out before that, in the ribbon's own
  // order (the workbook's Home kept Cut and Format Painter and left out alignment, the number format, AutoSum).
  announcePriorities();
  return () => {
    if (resolvers.get(ribbonId) === resolver) {
      resolvers.delete(ribbonId);
      announcePriorities();
    }
  };
}

/** Whether an editor has registered priorities under this ribbon id. */
export function hasRibbonPriorities(ribbonId: string | undefined): boolean {
  return ribbonId !== undefined && resolvers.has(ribbonId);
}

/** A resolver from lists of test ids / control ids, in Microsoft's order of keeping. */
export function ribbonPrioritiesFromIds(table: Record<string, { 1?: readonly string[]; 2?: readonly string[] }>): RibbonPriorityResolver {
  const lookup = new Map<string, Map<string, RibbonPriority>>();
  for (const [tab, levels] of Object.entries(table)) {
    const map = new Map<string, RibbonPriority>();
    for (const id of levels[1] ?? []) map.set(id, 1);
    for (const id of levels[2] ?? []) if (!map.has(id)) map.set(id, 2);
    lookup.set(tab, map);
  }
  return (unit, tab) => {
    const map = lookup.get(tab) ?? lookup.get("*");
    if (!map) return null;
    let best: RibbonPriority | null = null;
    const consider = (element: Element) => {
      for (const id of [element.getAttribute("data-testid"), element.getAttribute("data-control-id"), element.getAttribute("data-ribbon")]) {
        const level = id ? map.get(id) : undefined;
        if (level && (best === null || level < best)) best = level;
      }
    };
    consider(unit);
    unit.querySelectorAll("[data-testid], [data-control-id]").forEach(consider);
    return best;
  };
}

export function ribbonPriorityOf(ribbonId: string | undefined, unit: HTMLElement, tab: string): RibbonPriority {
  const own = unit.closest<HTMLElement>("[data-ribbon-priority]")?.getAttribute("data-ribbon-priority") ?? unit.querySelector("[data-ribbon-priority]")?.getAttribute("data-ribbon-priority");
  if (own === "1" || own === "2" || own === "3") return Number(own) as RibbonPriority;
  const resolved = ribbonId ? resolvers.get(ribbonId)?.(unit, tab) : null;
  return resolved ?? 3;
}

export function resetRibbonDisplayForTest(): void {
  memory = null;
  cached = null;
  serverAsked = false;
  resolvers.clear();
}
