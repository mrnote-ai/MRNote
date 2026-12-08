/*!
 * MR Office - https://mroffice.ai
 * Copyright (C) 2026 MRNote. SPDX-License-Identifier: AGPL-3.0-only
 * Licensed under the GNU AGPL v3 with the additional terms in NOTICE.md.
 */
import { useSyncExternalStore } from "react";

import { apiGet, apiPatch } from "@/lib/api";
import { MRNOTE_WORKSPACE_ENABLED } from "@/lib/feature-flags";
import { afterFirstScreen } from "@/lib/mrnote-workspace/after-first-screen";

export const SIDEBAR_SECTION_IDS = ["upcoming", "recents", "favorites", "shared", "private"] as const;
export type SidebarSectionId = (typeof SIDEBAR_SECTION_IDS)[number];
export type SidebarSort = "manual" | "edited";

export interface SidebarSectionPref {
  readonly id: SidebarSectionId;
  readonly hidden: boolean;
  readonly limit: number;
  readonly sort: SidebarSort;
}

export interface SidebarPrefs {
  readonly sections: readonly SidebarSectionPref[];
  readonly favorites: readonly string[];
  readonly invite_dismissed: boolean;
}

export const SIDEBAR_LIMIT_MIN = 3;
export const SIDEBAR_LIMIT_MAX = 50;
const DEFAULT_LIMITS: Record<SidebarSectionId, number> = { upcoming: 5, recents: 5, favorites: 20, shared: 50, private: 50 };

export const DEFAULT_SIDEBAR_PREFS: SidebarPrefs = Object.freeze({
  sections: SIDEBAR_SECTION_IDS.map((id) => ({ id, hidden: false, limit: DEFAULT_LIMITS[id], sort: "manual" as SidebarSort })),
  favorites: [],
  invite_dismissed: false,
});

export const SIDEBAR_PREFS_STORAGE_KEY = "mrai.mrnote-workspace.sidebar";
const MODE_STORAGE_KEY = "mrai.mrnote-workspace.sidebar.mode";
const EVENT = "mrai:mrnote-workspace:sidebar-prefs";

function clampLimit(value: unknown, id: SidebarSectionId): number {
  const number = typeof value === "number" && Number.isFinite(value) ? Math.round(value) : DEFAULT_LIMITS[id];
  return Math.min(SIDEBAR_LIMIT_MAX, Math.max(SIDEBAR_LIMIT_MIN, number));
}

/** Any stored or received value as a whole, valid set of choices: unknown sections dropped, every
 * section present once (one missing is added at its default place), favourites deduplicated. */
export function normalizeSidebarPrefs(value: unknown): SidebarPrefs {
  const record = value && typeof value === "object" ? (value as Record<string, unknown>) : {};
  const given = Array.isArray(record.sections) ? record.sections : [];
  const sections: SidebarSectionPref[] = [];
  for (const entry of given) {
    if (!entry || typeof entry !== "object") continue;
    const raw = entry as Record<string, unknown>;
    const id = raw.id as SidebarSectionId;
    if (!SIDEBAR_SECTION_IDS.includes(id) || sections.some((section) => section.id === id)) continue;
    sections.push({ id, hidden: raw.hidden === true, limit: clampLimit(raw.limit, id), sort: raw.sort === "edited" ? "edited" : "manual" });
  }
  SIDEBAR_SECTION_IDS.forEach((id, index) => {
    if (sections.some((section) => section.id === id)) return;
    const at = Math.min(index, sections.length);
    sections.splice(at, 0, { id, hidden: false, limit: DEFAULT_LIMITS[id], sort: "manual" });
  });
  const favorites: string[] = [];
  for (const item of Array.isArray(record.favorites) ? record.favorites : []) {
    if (typeof item === "string" && item.startsWith("mr://") && item.length <= 300 && !favorites.includes(item)) favorites.push(item);
  }
  return { sections, favorites: favorites.slice(0, 200), invite_dismissed: record.invite_dismissed === true };
}

let cached: { raw: string | null; value: SidebarPrefs } | null = null;
let memory: SidebarPrefs | null = null;
let serverAsked = false;

function readStored(): SidebarPrefs {
  if (typeof window === "undefined") return DEFAULT_SIDEBAR_PREFS;
  let raw: string | null = null;
  try {
    raw = window.localStorage.getItem(SIDEBAR_PREFS_STORAGE_KEY);
  } catch {
    return memory ?? DEFAULT_SIDEBAR_PREFS;
  }
  if (cached && cached.raw === raw) return cached.value;
  let value = DEFAULT_SIDEBAR_PREFS;
  if (raw) {
    try {
      value = normalizeSidebarPrefs(JSON.parse(raw));
    } catch {
      value = DEFAULT_SIDEBAR_PREFS;
    }
  }
  cached = { raw, value };
  return value;
}

export function readSidebarPrefs(): SidebarPrefs {
  return MRNOTE_WORKSPACE_ENABLED ? readStored() : DEFAULT_SIDEBAR_PREFS;
}

function store(next: SidebarPrefs): void {
  memory = next;
  try {
    window.localStorage.setItem(SIDEBAR_PREFS_STORAGE_KEY, JSON.stringify(next));
  } catch {
    cached = { raw: null, value: next };
  }
  window.dispatchEvent(new CustomEvent(EVENT));
}

/** Change the choices: here at once, then in the account. */
export function writeSidebarPrefs(change: (current: SidebarPrefs) => SidebarPrefs): SidebarPrefs {
  if (typeof window === "undefined" || !MRNOTE_WORKSPACE_ENABLED) return DEFAULT_SIDEBAR_PREFS;
  const next = normalizeSidebarPrefs(change(readStored()));
  store(next);
  void apiPatch("/api/v1/me/ui-preferences/sidebar", { value: next }).catch(() => undefined);
  return next;
}

export function toggleFavorite(address: string): SidebarPrefs {
  return writeSidebarPrefs((current) => ({
    ...current,
    favorites: current.favorites.includes(address)
      ? current.favorites.filter((item) => item !== address)
      : [...current.favorites, address],
  }));
}

function askServerOnce(): void {
  if (serverAsked || typeof window === "undefined" || !MRNOTE_WORKSPACE_ENABLED) return;
  serverAsked = true;
  afterFirstScreen(() => {
    void apiGet<{ value?: unknown }>("/api/v1/me/ui-preferences/sidebar")
      .then((answer) => {
        if (!answer || answer.value == null) return;
        const remote = normalizeSidebarPrefs(answer.value);
        if (JSON.stringify(remote) !== JSON.stringify(readStored())) store(remote);
      })
      .catch(() => undefined);
  });
}

function subscribe(listener: () => void): () => void {
  if (typeof window === "undefined") return () => {};
  askServerOnce();
  const onStorage = (event: StorageEvent) => {
    if (event.key === null || event.key === SIDEBAR_PREFS_STORAGE_KEY || event.key === MODE_STORAGE_KEY) listener();
  };
  window.addEventListener(EVENT, listener);
  window.addEventListener("storage", onStorage);
  return () => {
    window.removeEventListener(EVENT, listener);
    window.removeEventListener("storage", onStorage);
  };
}

const noSubscribe = () => () => undefined;
const readDefaultPrefs = () => DEFAULT_SIDEBAR_PREFS;

/** The person's choices; `enabled` false (a visitor's sidebar: no account) the defaults, nothing read or asked. */
export function useSidebarPrefs(enabled = true): SidebarPrefs {
  return useSyncExternalStore(enabled ? subscribe : noSubscribe, enabled ? readSidebarPrefs : readDefaultPrefs, readDefaultPrefs);
}

// --- the mode: Home / Chat / Calendar / Messages (this browser only) ---------------------------------

export const SIDEBAR_MODES = ["home", "chat", "calendar", "messages"] as const;
export type SidebarMode = (typeof SIDEBAR_MODES)[number];

export function readSidebarMode(): SidebarMode {
  if (typeof window === "undefined" || !MRNOTE_WORKSPACE_ENABLED) return "home";
  try {
    const value = window.localStorage.getItem(MODE_STORAGE_KEY) as SidebarMode | null;
    return value && SIDEBAR_MODES.includes(value) ? value : "home";
  } catch {
    return "home";
  }
}

export function writeSidebarMode(mode: SidebarMode): void {
  if (typeof window === "undefined" || !MRNOTE_WORKSPACE_ENABLED) return;
  try {
    window.localStorage.setItem(MODE_STORAGE_KEY, mode);
  } catch {
    // a private window: the mode lasts as long as the page
  }
  window.dispatchEvent(new CustomEvent(EVENT));
}

const readHomeMode = (): SidebarMode => "home";

/** The view shown; `enabled` false (a visitor's sidebar) always Home, nothing read or asked. */
export function useSidebarMode(enabled = true): SidebarMode {
  return useSyncExternalStore(enabled ? subscribe : noSubscribe, enabled ? readSidebarMode : readHomeMode, readHomeMode);
}
