/*!
 * MR Office - https://mroffice.ai
 * Copyright (C) 2026 MRNote. SPDX-License-Identifier: AGPL-3.0-only
 * Licensed under the GNU AGPL v3 with the additional terms in NOTICE.md.
 */
import { apiGet } from "@/lib/api";
import { COLLAB_INBOX_REFRESH_EVENT, readAlertsDnd } from "@/lib/workspace-alerts";
import { afterFirstScreen } from "@/lib/mrnote-workspace/after-first-screen";
import { hasSessionSignal } from "@/lib/session-signal";

const KEY = "mrai.mrnote-workspace.reminders.announced";
const EVERY_MS = 60_000;
const FRESH_MS = 60 * 60_000;

interface InboxItem {
  readonly id: string;
  readonly kind: string;
  readonly occurred_at: string | null;
  readonly page_title?: string | null;
  readonly payload: Record<string, unknown>;
}

function announced(): Set<string> {
  try {
    const raw = window.localStorage.getItem(KEY);
    return new Set(Array.isArray(JSON.parse(raw ?? "[]")) ? (JSON.parse(raw ?? "[]") as string[]) : []);
  } catch {
    return new Set();
  }
}

function remember(ids: Set<string>): void {
  try {
    window.localStorage.setItem(KEY, JSON.stringify([...ids].slice(-200)));
  } catch {
    // not kept: at worst one is shown again
  }
}

export async function announceDueReminders(now = Date.now()): Promise<number> {
  const answer = await apiGet<{ items?: InboxItem[] }>("/api/v1/mrnote-workspace/inbox?filter=unread&limit=20");
  const seen = announced();
  let shown = 0;
  for (const item of answer.items ?? []) {
    if (item.kind !== "reminder" || seen.has(item.id)) continue;
    seen.add(item.id);
    if (now - (Date.parse(item.occurred_at ?? "") || 0) > FRESH_MS) continue;
    shown += 1;
    if (typeof Notification !== "undefined" && Notification.permission === "granted" && !readAlertsDnd()) {
      try {
        const at = Date.parse(String(item.payload.at ?? ""));
        const when = Number.isFinite(at) ? new Date(at).toLocaleString(undefined, { dateStyle: "medium", timeStyle: "short" }) : "";
        new Notification(String(item.payload.title || item.page_title || "MR Office"), { body: [item.page_title, when].filter(Boolean).join(" · "), tag: `mrai-reminder-${item.id}` });
      } catch {
        // a browser that only notifies from a service worker: the inbox has it
      }
    }
  }
  remember(seen);
  if (shown) window.dispatchEvent(new Event(COLLAB_INBOX_REFRESH_EVENT));
  return shown;
}

let installed = false;

export function installReminderAlerts(): () => void {
  if (installed || typeof window === "undefined") return () => undefined;
  installed = true;
  // a visitor has no inbox (each look only answered 401); a session that comes later is looked for at the next tick
  const run = () => {
    if (hasSessionSignal()) void announceDueReminders().catch(() => undefined);
  };
  // The first look waits for the first screen (CONTRACTS 11.2.2): a reminder due now shows a moment later, never
  // ahead of the page being opened.
  const cancelFirst = afterFirstScreen(run);
  const timer = window.setInterval(run, EVERY_MS);
  return () => {
    installed = false;
    cancelFirst();
    window.clearInterval(timer);
  };
}
