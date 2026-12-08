"use client";








/*!
 * MR Office - https://mroffice.ai
 * Copyright (C) 2026 MRNote. SPDX-License-Identifier: AGPL-3.0-only
 * Licensed under the GNU AGPL v3 with the additional terms in NOTICE.md.
 */
import { useEffect, useRef, useState } from "react";
import { useLocale, useTranslations } from "next-intl";

import { SidebarGlyph } from "./SidebarGlyph";
import { SidebarRow } from "./SidebarRow";
import { apiGet, personalWorkspaceId } from "@/lib/api";
import { readAlertsDnd } from "@/lib/workspace-alerts";
import { parseObjectAddress } from "@/lib/workspace-objects/address";
import { revealObjectByLocate } from "@/lib/workspace-objects/references";
import { listFirstClassCalendarEvents, type FirstClassCalendarEvent } from "@/lib/calendar-api";
import { recurrenceCadence } from "@/lib/calendar/recurrence-cadence";
import { FIRST_CLASS_CALENDAR_REFRESH_EVENT } from "@/hooks/useFirstClassCalendar";
import { Camera, Mic, NotebookPen } from "@/components/office-ribbon/icons/houseIcons";
import { CalendarEventIcon } from "@/components/console/calendar/CalendarEventIcon";
import { calendarEventFacts, calendarEventGlyph, type CalendarEventGlyph } from "@/lib/calendar/event-glyph";
import { newMeetingNotesPage } from "@/components/mrnote-workspace/meetings/newMeetingNotes";
import { isMeetingEvent, joinableMeetingUrl, meetingNoteKey, type MeetingEvent } from "@/lib/mrnote-workspace/workspace/meeting-notes";
import { transcribable, useMeetingNotes, type MeetingNotesState } from "@/components/mrnote-workspace/meetings/useMeetingNotes";

import styles from "./UpcomingList.module.css";

// the last answer, kept on this device per account: the list is drawn from it on its first frame (no
// empty "loading" box that would move the rows under it when the answer comes)
const CACHE_PREFIX = "mrai.mrnote-workspace.upcoming.";
type CachedEvent = MeetingEvent &
  Pick<
    FirstClassCalendarEvent,
    "status" | "recurrence_rule" | "location_name" | "location_address" | "location_latitude" | "location_longitude" | "metadata_json"
  >;

const DEADLINE_GLYPH: CalendarEventGlyph = { kind: "deadline", repeating: false, ai: false };
const MEETING_NOTES_GLYPH: CalendarEventGlyph = { kind: "meetingNotes", repeating: false, ai: false };

 
export const UPCOMING_MAX_ROWS = 5;

function cacheKey(days: number): string {
  return `${CACHE_PREFIX}${personalWorkspaceId() ?? "anonymous"}.${days}`;
}

function cachedEvents(days: number): CachedEvent[] | null {
  if (typeof window === "undefined") return null;
  try {
    const raw = window.localStorage.getItem(cacheKey(days));
    const value = raw ? (JSON.parse(raw) as unknown) : null;
    if (!Array.isArray(value)) return null;
    const now = Date.now();
    return oneRowPerSeries((value as CachedEvent[]).filter((item) => Date.parse(item.end_at ?? item.start_at) >= now));
  } catch {
    return null;
  }
}

function keepEvents(days: number, events: readonly FirstClassCalendarEvent[]): void {
  try {
    const kept: CachedEvent[] = events.slice(0, 30).map((event) => ({
      id: event.id,
      event_group_id: event.event_group_id,
      title: event.title,
      start_at: event.start_at,
      end_at: event.end_at,
      all_day: event.all_day,
      status: event.status,
      meeting_url: event.meeting_url ?? null,
      attendees: (event.attendees ?? []).slice(0, 20),
      series_master_id: event.series_master_id ?? null,
      is_occurrence: event.is_occurrence ?? false,
      occurrence_original_start: event.occurrence_original_start ?? null,
      recurrence_rule: event.recurrence_rule ?? null,
      
      organizer_user_id: event.organizer_user_id ?? null,
      description: (event.description ?? "").slice(0, 4000) || null,
      location_name: event.location_name ?? null,
      location_address: event.location_address ?? null,
      location_latitude: event.location_latitude ?? null,
      location_longitude: event.location_longitude ?? null,
      // only what the icon reads: where it came from, and whether an AI wrote it
      metadata_json: {
        ...(event.metadata_json?.ics_uid ? { ics_uid: true } : {}),
        ...(event.metadata_json?.ai_write ? { ai_write: true } : {}),
      },
    }));
    window.localStorage.setItem(cacheKey(days), JSON.stringify(kept));
  } catch {
    // not kept: the next first frame waits for the answer
  }
}





export function oneRowPerSeries<T extends Pick<FirstClassCalendarEvent, "id" | "series_master_id">>(events: readonly T[]): T[] {
  const seen = new Set<string>();
  const rows: T[] = [];
  for (const event of events) {
    // an occurrence names its series; one that does not (a list kept before it did) is known by its id's own
    
    const series = event.series_master_id || event.id.split(":occ:")[0];
    if (seen.has(series)) continue;
    seen.add(series);
    rows.push(event);
  }
  return rows;
}

function dayKey(date: Date): string {
  return `${date.getFullYear()}-${date.getMonth()}-${date.getDate()}`;
}

export function UpcomingList({
  limit,
  days,
  onOpenCalendar,
  notebookId,
  offerOpenCalendar = true,
  onCount,
  visitor,
}: {
  readonly limit: number;
  readonly days: number;
  readonly onOpenCalendar: () => void;
  /** The notebook an event's meeting notes are kept in; without it the rows offer no notes. */
  readonly notebookId?: string;
  /** Nothing planned: also offer "Open calendar" -- not where the host already has that row (the sidebar's calendar mode). */
  readonly offerOpenCalendar?: boolean;
  /** How many events and tasks there are (null: not known yet): the home shows its card only with some. */
  readonly onCount?: (count: number | null) => void;
  /** A visitor's list (signed out, GuestRegisterGate): nothing is read -- it is a new account's, empty -- and its
   * meeting-notes row is the host's (it asks for an account); "Open calendar" is onOpenCalendar as ever. */
  readonly visitor?: { readonly onNewMeetingNotes: () => void };
}) {
  const t = useTranslations("console-notebooks");
  const tc = useTranslations("console");
  const locale = useLocale();
  const shown = Math.min(limit, UPCOMING_MAX_ROWS);
  const [events, setEvents] = useState<CachedEvent[] | null>(() => (visitor ? [] : cachedEvents(days)));
  // a save in the calendar (new, changed, deleted) says so: read the list again
  const [reload, setReload] = useState(0);
  useEffect(() => {
    const onChanged = () => setReload((value) => value + 1);
    window.addEventListener(FIRST_CLASS_CALENDAR_REFRESH_EVENT, onChanged);
    return () => window.removeEventListener(FIRST_CLASS_CALENDAR_REFRESH_EVENT, onChanged);
  }, []);
  const reads = !visitor;
  useEffect(() => {
    if (!reads) return undefined;
    let live = true;
    const start = new Date();
    const end = new Date(start.getTime() + days * 86_400_000);
    const zone = Intl.DateTimeFormat().resolvedOptions().timeZone || "UTC";
    listFirstClassCalendarEvents({ rangeStart: start.toISOString(), rangeEnd: end.toISOString(), displayTimezone: zone })
      .then((items) => {
        if (!live) return;
        const now = Date.now();
        const next = oneRowPerSeries(
          items
            .filter((item) => item.status !== "cancelled" && item.status !== "superseded")
            .filter((item) => Date.parse(item.end_at ?? item.start_at) >= now)
            .sort((a, b) => Date.parse(a.start_at) - Date.parse(b.start_at)),
        );
        keepEvents(days, next);
        setEvents(next);
      })
      // the calendar not offered here (its feature off, no access): as if nothing were planned
      .catch(() => live && setEvents([]));
    return () => {
      live = false;
    };
  }, [days, reload, reads]);
  const tasks = useUpcomingTasks(days, reload, reads);
  const count = events === null ? null : events.length + tasks.length;
  useEffect(() => onCount?.(count), [count, onCount]);
  const notes = useMeetingNotes(notebookId, events, shown);
  useMeetingStartAlerts(notebookId ? events : null, notes.open);
  if (events === null) return <div className={styles.loadingRow} aria-busy="true" />;
  if (events.length === 0 && tasks.length === 0) {
    return (
      <div className={styles.empty} data-testid="workspace-sidebar-upcoming-empty">
        <p className={styles.emptyNote}>{t("mrnoteWorkspace.workspace.upcoming.none")}</p>
        {offerOpenCalendar ? (
          <SidebarRow
            data-testid="workspace-sidebar-open-calendar"
            icon={<SidebarGlyph kind="calendar" />}
            label={t("mrnoteWorkspace.workspace.upcoming.openCalendar")}
            onClick={onOpenCalendar}
          />
        ) : null}
        {notebookId ? <NewMeetingNotesRow notebookId={notebookId} onPress={visitor?.onNewMeetingNotes} /> : null}
      </div>
    );
  }
  const today = dayKey(new Date());
  const tomorrow = dayKey(new Date(Date.now() + 86_400_000));
  const day = new Intl.DateTimeFormat(locale, { weekday: "short", month: "short", day: "numeric" });
  const time = new Intl.DateTimeFormat(locale, { hour: "numeric", minute: "2-digit" });
  
  const all = [
    ...events.map((event) => ({ at: Date.parse(event.start_at), event, task: null as UpcomingTask | null })),
    ...tasks.map((task) => ({ at: taskMoment(task), event: null as CachedEvent | null, task })),
  ].sort((a, b) => a.at - b.at);
  const rows = all.slice(0, shown);
  return (
    <ul className={styles.events} data-testid="workspace-sidebar-upcoming">
      {rows.map(({ event, task }) => {
        if (task) {
          const due = new Date(taskMoment(task));
          const key = dayKey(due);
          const when = key === today ? t("mrnoteWorkspace.workspace.upcoming.today") : key === tomorrow ? t("mrnoteWorkspace.workspace.upcoming.tomorrow") : day.format(due);
          return (
            <li key={`task:${task.address}`}>
              <SidebarRow
                icon={<CalendarEventIcon glyph={DEADLINE_GLYPH} />}
                label={task.title || t("common.untitled")}
                trailing={`${when}${(task.due?.start ?? "").length > 10 ? ` ${time.format(due)}` : ""}`}
                title={[task.notebook_title, task.database_title ?? task.page_title].filter(Boolean).join(" · ")}
                onClick={() => {
                  const address = parseObjectAddress(task.address);
                  if (address) revealObjectByLocate(address, { mode: "classic", select: true });
                }}
                data-testid="workspace-sidebar-upcoming-task"
              />
            </li>
          );
        }
        if (!event) return null;
        const start = new Date(event.start_at);
        const key = dayKey(start);
        const when = key === today ? t("mrnoteWorkspace.workspace.upcoming.today") : key === tomorrow ? t("mrnoteWorkspace.workspace.upcoming.tomorrow") : day.format(start);
        const at = `${when}${event.all_day ? "" : ` ${time.format(start)}`}`;
        const title = event.title || t("common.untitled");
        // a series' next occurrence, marked with how often it repeats
        const cadence = event.series_master_id || event.recurrence_rule ? recurrenceCadence(event.recurrence_rule, (k, values) => tc(k as never, values as never)) : null;
        return (
          // (the row's time gives way on hover only to buttons it has: a reminder has none)
          <li key={event.id} className={notebookId && offersActions(event, notes) ? styles.item : undefined}>
            <SidebarRow
              icon={<CalendarEventIcon glyph={calendarEventGlyph(calendarEventFacts(event))} />}
              label={
                cadence ? (
                  <>
                    {title}
                    <span className={styles.cadence} data-testid="workspace-sidebar-event-cadence">
                      {` · ${cadence}`}
                    </span>
                  </>
                ) : (
                  title
                )
              }
              trailing={at}
              title={cadence ? `${title} · ${cadence} · ${at}` : undefined}
              onClick={onOpenCalendar}
              data-testid="workspace-sidebar-event"
            />
            {notebookId ? <EventActions event={event} notes={notes} cadence={cadence} /> : null}
          </li>
        );
      })}
      {all.length > rows.length && offerOpenCalendar ? (
        <li>
          <SidebarRow
            data-testid="workspace-sidebar-upcoming-more"
            icon={<SidebarGlyph kind="calendar" />}
            label={t("mrnoteWorkspace.workspace.upcoming.openCalendar")}
            onClick={onOpenCalendar}
          />
        </li>
      ) : null}
      {notebookId ? (
        <li>
          <NewMeetingNotesRow notebookId={notebookId} />
        </li>
      ) : null}
    </ul>
  );
}

interface UpcomingTask {
  readonly address: string;
  readonly title: string;
  readonly due: { readonly start?: string } | null;
  readonly database_title?: string;
  readonly page_title?: string;
  readonly notebook_title?: string;
}

function localIso(date: Date): string {
  const pad = (value: number) => String(value).padStart(2, "0");
  return `${date.getFullYear()}-${pad(date.getMonth() + 1)}-${pad(date.getDate())}`;
}

/** A task's due moment on this device: its time, or the start of its day. */
function taskMoment(task: UpcomingTask): number {
  const start = task.due?.start ?? "";
  return start.length > 10 ? Date.parse(start) : new Date(`${start.slice(0, 10)}T00:00:00`).getTime();
}

/** My tasks of every workspace due from today through the list's days (the same query as My tasks; item 20). */
function useUpcomingTasks(days: number, reload: number, reads: boolean): UpcomingTask[] {
  const [tasks, setTasks] = useState<UpcomingTask[]>([]);
  useEffect(() => {
    if (process.env.NEXT_PUBLIC_MRNOTE_WORKSPACE !== "1" || !reads) return;
    let live = true;
    const from = new Date();
    const to = new Date(from.getTime() + days * 86_400_000);
    void apiGet<{ items?: UpcomingTask[] }>(`/api/v1/mrnote-workspace/my-tasks?scope=all&due_from=${localIso(from)}&due_to=${localIso(to)}`)
      .then((answer) => live && setTasks(Array.isArray(answer?.items) ? answer.items : []))
      .catch(() => undefined);
    return () => {
      live = false;
    };
  }, [days, reload, reads]);
  return tasks;
}

 
function NewMeetingNotesRow({ notebookId, onPress }: { readonly notebookId: string; readonly onPress?: () => void }) {
  const t = useTranslations("console-notebooks");
  
  const locale = useLocale();
  const [busy, setBusy] = useState(false);
  if (process.env.NEXT_PUBLIC_MRNOTE_WORKSPACE !== "1") return null;
  return (
    <SidebarRow
      data-testid="workspace-sidebar-new-meeting-notes"
      icon={<CalendarEventIcon glyph={MEETING_NOTES_GLYPH} />}
      label={t("mrnoteWorkspace.meeting.title.default")}
      onClick={() => {
        if (onPress) {
          onPress();
          return;
        }
        if (busy) return;
        setBusy(true);
        newMeetingNotesPage(notebookId, t("mrnoteWorkspace.meeting.title.default"), { t: (key, values) => t(key as never, values as never), locale })
          .catch(() => undefined)
          .finally(() => setBusy(false));
      }}
    />
  );
}




const STARTING_KEY = "mrai.mrnote-workspace.meetings.starting-announced";
const STARTING_LEAD_MS = 5 * 60_000;

function announcedStarts(): Set<string> {
  try {
    const raw = JSON.parse(window.localStorage.getItem(STARTING_KEY) ?? "[]") as unknown;
    return new Set(Array.isArray(raw) ? (raw as string[]) : []);
  } catch {
    return new Set();
  }
}

/**
 * Five minutes before a meeting of the list starts, a system notification (the app's own, as a due reminder's:
 * where they are allowed and alerts are not turned off) says so; pressed, it opens the meeting's notes. Each start
 * once on this device. A reminder, a task or a time block says nothing.
 */
function useMeetingStartAlerts(events: readonly CachedEvent[] | null, open: (event: MeetingEvent) => void): void {
  const t = useTranslations("console-notebooks");
  const locale = useLocale();
  const openRef = useRef(open);
  useEffect(() => {
    openRef.current = open;
  }, [open]);
  useEffect(() => {
    if (!events?.length || process.env.NEXT_PUBLIC_MRNOTE_WORKSPACE !== "1") return undefined;
    const look = () => {
      if (typeof Notification === "undefined" || Notification.permission !== "granted" || readAlertsDnd()) return;
      const now = Date.now();
      const seen = announcedStarts();
      const time = new Intl.DateTimeFormat(locale, { hour: "numeric", minute: "2-digit" });
      for (const event of events) {
        const start = Date.parse(event.start_at);
        const key = `${meetingNoteKey(event)}@${event.start_at}`;
        if (event.all_day || !Number.isFinite(start) || start - now > STARTING_LEAD_MS || start - now < -60_000 || seen.has(key) || !isMeetingEvent(event)) continue;
        seen.add(key);
        try {
          const shown = new Notification(t("mrnoteWorkspace.workspace.meetingNotes.startingTitle", { title: event.title || t("common.untitled") }), {
            body: t("mrnoteWorkspace.workspace.meetingNotes.startingBody", { time: time.format(new Date(start)) }),
            tag: `mrai-meeting-${key}`,
          });
          shown.onclick = () => {
            window.focus();
            openRef.current(event);
            shown.close();
          };
        } catch {
          // a browser that only notifies from a service worker: the row is in Upcoming
        }
      }
      try {
        window.localStorage.setItem(STARTING_KEY, JSON.stringify([...seen].slice(-100)));
      } catch {
        // at worst one is said again
      }
    };
    look();
    const timer = window.setInterval(look, 30_000);
    return () => window.clearInterval(timer);
  }, [events, locale, t]);
}

function offersActions(event: MeetingEvent, notes: MeetingNotesState): boolean {
  return isMeetingEvent(event) || notes.pages.has(meetingNoteKey(event)) || Boolean(joinableMeetingUrl(event));
}






function EventActions({ event, notes, cadence }: { readonly event: MeetingEvent; readonly notes: MeetingNotesState; readonly cadence: string | null }) {
  const t = useTranslations("console-notebooks");
  const key = meetingNoteKey(event);
  const has = notes.pages.has(key);
  const meeting = isMeetingEvent(event);
  const join = joinableMeetingUrl(event);
  const notesLabel = has
    ? t(meeting ? "mrnoteWorkspace.workspace.meetingNotes.open" : "mrnoteWorkspace.workspace.meetingNotes.openNotes")
    : t("mrnoteWorkspace.workspace.meetingNotes.take");
  const transcribeLabel = t("mrnoteWorkspace.meeting.upcoming.transcribe");
  if (!offersActions(event, notes)) return null;
  return (
    <span className={styles.actions} data-has-notes={has || undefined}>
      {meeting && transcribable(event, Date.now()) ? (
        <button
          type="button"
          className={styles.action}
          aria-label={transcribeLabel}
          title={transcribeLabel}
          disabled={notes.busy !== null}
          onClick={() => {
            if (join) window.open(join, "_blank", "noopener,noreferrer");
            notes.open(event, true);
          }}
          data-testid="workspace-sidebar-event-transcribe"
        >
          <Mic size={16} aria-hidden="true" />
        </button>
      ) : null}
      {join ? (
        <a
          className={styles.action}
          href={join}
          target="_blank"
          rel="noopener noreferrer"
          aria-label={t("mrnoteWorkspace.workspace.meetingNotes.join")}
          title={t("mrnoteWorkspace.workspace.meetingNotes.join")}
          data-testid="workspace-sidebar-event-join"
        >
          <Camera size={16} aria-hidden="true" />
        </a>
      ) : null}
      {meeting || has ? (
        <button
          type="button"
          className={styles.action}
          aria-label={notesLabel}
          title={notesLabel}
          aria-busy={notes.busy === key || undefined}
          disabled={notes.busy !== null}
          onClick={() => notes.open(event, false, cadence)}
          data-testid="workspace-sidebar-event-notes"
        >
          <NotebookPen size={16} aria-hidden="true" />
        </button>
      ) : null}
    </span>
  );
}
