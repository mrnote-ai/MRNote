/*!
 * MR Office - https://mroffice.ai
 * Copyright (C) 2026 MRNote. SPDX-License-Identifier: AGPL-3.0-only
 * Licensed under the GNU AGPL v3 with the additional terms in NOTICE.md.
 */
export type PdfPeerLetGoNotice = Readonly<{
  /** The words of the edit not saved (a line retyped), when it had any. */
  words: string | null;
  /** They are kept as the line's draft: opening the line shows them. */
  retained: boolean;
  at: number;
}>;

const STORAGE_KEY = "mrai.pdf.peerLetGoNotice.v1";
/** A notice older than a day is not shown again. */
const MAX_AGE_MS = 24 * 60 * 60_000;
const MAX_WORDS = 2_000;
const MAX_PAGES = 20;

function readAll(): Record<string, PdfPeerLetGoNotice> {
  try {
    if (typeof sessionStorage === "undefined") return {};
    const parsed = JSON.parse(sessionStorage.getItem(STORAGE_KEY) ?? "{}") as unknown;
    return parsed && typeof parsed === "object" && !Array.isArray(parsed) ? parsed as Record<string, PdfPeerLetGoNotice> : {};
  } catch {
    return {};
  }
}

function writeAll(all: Record<string, PdfPeerLetGoNotice>): void {
  try {
    if (typeof sessionStorage === "undefined") return;
    const entries = Object.entries(all).sort((left, right) => right[1].at - left[1].at).slice(0, MAX_PAGES);
    if (!entries.length) sessionStorage.removeItem(STORAGE_KEY);
    else sessionStorage.setItem(STORAGE_KEY, JSON.stringify(Object.fromEntries(entries)));
  } catch {
    // Blocked or full storage: the bar stands until the window goes.
  }
}

export function keepPdfPeerLetGoNotice(pageId: string,
  notice: Readonly<{ words: string | null; retained: boolean }>, now = Date.now()): PdfPeerLetGoNotice {
  const kept: PdfPeerLetGoNotice = Object.freeze({
    words: notice.words?.trim() ? notice.words.slice(0, MAX_WORDS) : null, retained: notice.retained, at: now });
  if (pageId) writeAll({ ...readAll(), [pageId]: kept });
  return kept;
}

export function readPdfPeerLetGoNotice(pageId: string, now = Date.now()): PdfPeerLetGoNotice | null {
  if (!pageId) return null;
  const kept = readAll()[pageId];
  if (!kept || typeof kept !== "object" || typeof kept.at !== "number" || now - kept.at > MAX_AGE_MS) return null;
  return Object.freeze({ words: typeof kept.words === "string" ? kept.words : null, retained: kept.retained === true, at: kept.at });
}

export function clearPdfPeerLetGoNotice(pageId: string): void {
  const all = readAll();
  if (!(pageId in all)) return;
  delete all[pageId];
  writeAll(all);
}
