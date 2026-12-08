/*!
 * MR Office - https://mroffice.ai
 * Copyright (C) 2026 MRNote. SPDX-License-Identifier: AGPL-3.0-only
 * Licensed under the GNU AGPL v3 with the additional terms in NOTICE.md.
 */
import { useEffect, useState, useSyncExternalStore } from "react";

import { apiGet, apiPut } from "@/lib/api";
import { afterFirstScreen } from "@/lib/mrnote-workspace/after-first-screen";

export interface PageCover {
  readonly kind: "gallery" | "attachment";
  readonly id: string;
   
  readonly position: number;
}

export interface PageAppearance {
  readonly icon: string | null;
  readonly cover: PageCover | null;
}

const NONE: PageAppearance = Object.freeze({ icon: null, cover: null });

const known = new Map<string, PageAppearance>();
// icons the sidebar's answer named (its notebook's pages), until the page's own read
const seeded = new Map<string, string>();
const wanted = new Set<string>();
const asked = new Set<string>();
// a change made here since a read was sent: that read's older answer does not overwrite it
const writes = new Map<string, number>();
const listeners = new Set<() => void>();
let version = 0;
let flushing = false;

function changed(): void {
  version += 1;
  listeners.forEach((listener) => listener());
}

function subscribe(listener: () => void): () => void {
  listeners.add(listener);
  return () => listeners.delete(listener);
}

const CHANNEL = "mrai:mrnote-workspace:page-appearance";
let channel: BroadcastChannel | null | undefined;
function broadcast(): BroadcastChannel | null {
  if (channel !== undefined) return channel;
  channel = null;
  if (typeof window === "undefined" || typeof BroadcastChannel === "undefined") return channel;
  try {
    channel = new BroadcastChannel(CHANNEL);
    channel.onmessage = (event: MessageEvent<{ pageId?: unknown; appearance?: unknown }>) => {
      const { pageId, appearance } = event.data ?? {};
      if (typeof pageId !== "string") return;
      const next = normal(appearance);
      if (next) {
        known.set(pageId, next);
        changed();
      }
    };
  } catch {
    channel = null;
  }
  return channel;
}

function normalCover(value: unknown): PageCover | null {
  if (!value || typeof value !== "object") return null;
  const { kind, id, position } = value as Record<string, unknown>;
  if ((kind !== "gallery" && kind !== "attachment") || typeof id !== "string" || !id) return null;
  const at = typeof position === "number" && Number.isFinite(position) ? Math.min(100, Math.max(0, position)) : 50;
  return { kind, id, position: at };
}

function normal(value: unknown): PageAppearance | null {
  if (!value || typeof value !== "object") return null;
  const { icon, cover } = value as Record<string, unknown>;
  return { icon: typeof icon === "string" && icon ? icon : null, cover: normalCover(cover) };
}

function flush(): void {
  if (flushing) return;
  flushing = true;
  afterFirstScreen(() => {
    flushing = false;
    // at most 100 a request (the route's cap); the rest stay wanted for the next one (a gallery shows 120 cards at once)
    const pending = [...wanted].filter((id) => !asked.has(id));
    const ids = pending.slice(0, 100);
    wanted.clear();
    pending.slice(100).forEach((id) => wanted.add(id));
    if (wanted.size) flush();
    if (!ids.length) return;
    ids.forEach((id) => asked.add(id));
    const generations = new Map(ids.map((id) => [id, writes.get(id) ?? 0]));
    void apiGet<{ items?: Record<string, unknown> }>(`/api/v1/mrnote-workspace/pages/appearance?ids=${ids.map(encodeURIComponent).join(",")}`).then(
      (answer) => {
        const items = answer.items ?? {};
        for (const id of ids) {
          if ((writes.get(id) ?? 0) !== generations.get(id)) continue;
          known.set(id, normal(items[id]) ?? NONE);
        }
        changed();
      },
      () => ids.forEach((id) => asked.delete(id)),
    );
  });
}

/** Ask for a page's icon and cover (batched; once per page until `refreshPageAppearance`). */
export function wantPageAppearance(pageId: string | null | undefined): void {
  if (!pageId || asked.has(pageId) || known.has(pageId)) return;
  broadcast();
  wanted.add(pageId);
  flush();
}

/** The address of a cover picture uploaded to the page (null for MR's gallery, none, or until it is read). */
export function usePagePictureUrl(cover: PageCover | null): string | null {
  const [read, setRead] = useState<{ id: string; url: string } | null>(null);
  const id = cover?.kind === "attachment" ? cover.id : null;
  useEffect(() => {
    if (!id) return undefined;
    let live = true;
    pagePictureUrl(id).then((url) => live && setRead({ id, url }), () => undefined);
    return () => {
      live = false;
    };
  }, [id]);
  return id && read?.id === id ? read.url : null;
}

/** Read a page's again (a window of it opened: another person may have changed it). */
export function refreshPageAppearance(pageId: string): void {
  asked.delete(pageId);
  wanted.add(pageId);
  flush();
}

/** The icons a notebook's sidebar answer named, shown until the pages' own reads. */
export function seedPageIcons(icons: Readonly<Record<string, string>>): void {
  let any = false;
  for (const [pageId, icon] of Object.entries(icons)) {
    if (seeded.get(pageId) !== icon) {
      seeded.set(pageId, icon);
      any = true;
    }
  }
  if (any) changed();
}

/** What is known of a page now (no read). */
export function pageAppearanceNow(pageId: string): PageAppearance | undefined {
  const own = known.get(pageId);
  if (own) return own;
  const icon = seeded.get(pageId);
  return icon ? { icon, cover: null } : undefined;
}

/** The page's icon token, or null (asks for it). */
export function usePageIcon(pageId: string | null | undefined): string | null {
  useEffect(() => wantPageAppearance(pageId), [pageId]);
  return useSyncExternalStore(subscribe, () => (pageId ? pageAppearanceNow(pageId)?.icon ?? null : null), () => null);
}

/** The page's icon and cover (asks for them). */
export function usePageAppearance(pageId: string | null | undefined): PageAppearance {
  useEffect(() => wantPageAppearance(pageId), [pageId]);
  return useSyncExternalStore(subscribe, () => (pageId ? pageAppearanceNow(pageId) ?? NONE : NONE), () => NONE);
}

/** A number that moves whenever any page's look changes (for a list that reads many with pageAppearanceNow). */
export function usePageAppearanceVersion(): number {
  return useSyncExternalStore(subscribe, () => version, () => 0);
}

function put(pageId: string, next: PageAppearance, request: () => Promise<unknown>): Promise<void> {
  const before = pageAppearanceNow(pageId) ?? NONE;
  writes.set(pageId, (writes.get(pageId) ?? 0) + 1);
  known.set(pageId, next);
  if (next.icon) seeded.set(pageId, next.icon);
  else seeded.delete(pageId);
  changed();
  return request().then(
    () => {
      broadcast()?.postMessage({ pageId, appearance: next });
    },
    (error: unknown) => {
      known.set(pageId, before);
      if (before.icon) seeded.set(pageId, before.icon);
      else seeded.delete(pageId);
      changed();
      throw error;
    },
  );
}

/** Wear an icon (a token above), or none. Rejects (and puts the old one back) when the server refuses. */
export function setPageIcon(pageId: string, icon: string | null): Promise<void> {
  const now = pageAppearanceNow(pageId) ?? NONE;
  return put(pageId, { ...now, icon }, () => apiPut(`/api/v1/mrnote-workspace/pages/${encodeURIComponent(pageId)}/icon`, { icon }));
}

/** Wear a cover, move its focus, or take it off (null). */
export function setPageCover(pageId: string, cover: PageCover | null): Promise<void> {
  const now = pageAppearanceNow(pageId) ?? NONE;
  return put(pageId, { ...now, cover }, () => apiPut(`/api/v1/mrnote-workspace/pages/${encodeURIComponent(pageId)}/cover`, { cover }));
}

// ---- a page's uploaded pictures: their signed addresses, kept until shortly before they lapse -------------------

const pictureUrls = new Map<string, { url: string; until: number }>();
const pictureAsks = new Map<string, Promise<string>>();

export function pagePictureUrl(attachmentId: string): Promise<string> {
  const kept = pictureUrls.get(attachmentId);
  if (kept && kept.until > Date.now()) return Promise.resolve(kept.url);
  const asking = pictureAsks.get(attachmentId);
  if (asking) return asking;
  const ask = apiGet<{ url: string; expires_in_seconds?: number }>(`/api/v1/attachments/${encodeURIComponent(attachmentId)}/url`)
    .then((answer) => {
      const seconds = typeof answer.expires_in_seconds === "number" ? answer.expires_in_seconds : 300;
      pictureUrls.set(attachmentId, { url: answer.url, until: Date.now() + Math.max(30, seconds - 30) * 1000 });
      return answer.url;
    })
    .finally(() => pictureAsks.delete(attachmentId));
  pictureAsks.set(attachmentId, ask);
  return ask;
}

/** The pictures a page may wear (the server's PAGE_IMAGE_TYPES) and how large each may be. */
export const PAGE_PICTURE_TYPES = ["image/png", "image/jpeg", "image/gif", "image/webp", "image/avif"] as const;
export const ICON_PICTURE_MAX_MB = 5;
export const COVER_PICTURE_MAX_MB = 10;



const HIDDEN_KEY = "mrai:mrnote-workspace:hidden-covers";
let hidden: Set<string> | null = null;
function hiddenCovers(): Set<string> {
  if (hidden) return hidden;
  hidden = new Set();
  try {
    const raw = window.localStorage.getItem(HIDDEN_KEY);
    const list = raw ? (JSON.parse(raw) as unknown) : [];
    if (Array.isArray(list)) list.forEach((id) => typeof id === "string" && hidden?.add(id));
  } catch {
    /* private mode or a broken entry: nothing is put away */
  }
  return hidden;
}

export function coverHidden(pageId: string): boolean {
  return typeof window !== "undefined" && hiddenCovers().has(pageId);
}

export function setCoverHidden(pageId: string, putAway: boolean): void {
  const set = hiddenCovers();
  if (putAway) set.add(pageId);
  else set.delete(pageId);
  try {
    window.localStorage.setItem(HIDDEN_KEY, JSON.stringify([...set].slice(-500)));
  } catch {
    /* private mode: kept for this visit */
  }
  changed();
}

/** Whether the page's window shows its cover band (it has one, and the person has not put it away here). */
export function useCoverShown(pageId: string | null | undefined): boolean {
  useEffect(() => wantPageAppearance(pageId), [pageId]);
  return useSyncExternalStore(
    subscribe,
    () => Boolean(pageId && pageAppearanceNow(pageId)?.cover && !coverHidden(pageId)),
    () => false,
  );
}

export function resetPageAppearanceForTest(): void {
  known.clear();
  seeded.clear();
  wanted.clear();
  asked.clear();
  writes.clear();
  pictureUrls.clear();
  pictureAsks.clear();
  hidden = null;
  flushing = false;
  changed();
}
