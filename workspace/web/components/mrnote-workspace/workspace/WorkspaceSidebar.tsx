"use client";














/*!
 * MR Office - https://mroffice.ai
 * Copyright (C) 2026 MRNote. SPDX-License-Identifier: AGPL-3.0-only
 * Licensed under the GNU AGPL v3 with the additional terms in NOTICE.md.
 */
import { useEffect, useMemo, useRef, useState, useSyncExternalStore, type ComponentType, type MouseEvent as ReactMouseEvent, type ReactNode, type Ref } from "react";
import { useMenuPresence } from "@/lib/use-menu-presence";
import { useTranslations } from "next-intl";

import { Star } from "@/components/office-ribbon/icons/houseIcons";
import { AUTH_SESSION_RESTORED_EVENT, apiGet, isApiRequestError } from "@/lib/api";
import { afterFirstScreen, firstScreenIsIn } from "@/lib/mrnote-workspace/after-first-screen";
import { SIDEBAR_SNAPSHOT_VERSION, keepSidebarSnapshot, type SidebarSnapshot, type SidebarSnapshotRow } from "@/lib/mrnote-workspace/workspace/sidebar-snapshot";
import { desktopBridge } from "@/lib/open-files/desktop";
import { COLLAB_INBOX_REFRESH_EVENT } from "@/lib/workspace-alerts";
import { QUICK_FIND_OPEN_EVENT, attachQuickFindHost, detachQuickFindHost, heldQuickFindRequest, hideOfficeHome, officeHomeShown, openQuickFind, showOfficeHome, startNewAiChat, subscribeOfficeHomeShown } from "@/lib/mrnote-workspace/workspace/events";
import {
  toggleFavorite,
  useSidebarMode,
  useSidebarPrefs,
  writeSidebarMode,
  writeSidebarPrefs,
} from "@/lib/mrnote-workspace/workspace/sidebar-prefs";
import { useSidebarSharing } from "@/lib/mrnote-workspace/workspace/sidebar-sharing";
import { openLibraryWindow } from "@/lib/mrnote-workspace/workspace/library";
import { useWindowManagerActions } from "@/components/notebook/WindowManager";
import type { PageMove, TreePage } from "@/lib/workspace-objects/page-tree";

import {
  WORKSPACE_SIDEBAR_DEFAULT_WIDTH,
  WORKSPACE_SIDEBAR_MAX_WIDTH,
  WORKSPACE_SIDEBAR_MIN_WIDTH,
  clampWorkspaceSidebarWidth,
  keepWorkspaceSidebarWidth,
} from "@/lib/mrnote-workspace/workspace/sidebar-width";

import styles from "./WorkspaceSidebar.module.css";
import agentStyles from "../agents/Agents.module.css";
import { ButtonGlyph, SidebarGlyph } from "./SidebarGlyph";
import { SidebarRow, sidebarRowStyles as rowStyles } from "./SidebarRow";
import { SidebarModeStrip } from "./SidebarModeStrip";
import { PlusCreditsSidebarRow } from "./PlusCreditsSidebarRow";
import { PLUS_GATEWAY_ENABLED } from "@/lib/feature-flags";
import { WorkspaceSections } from "./WorkspaceSections";
import { isSidebarGround } from "./WorkspaceTree";
import { INBOX_EXIT_MS, isInboxShortcut, readInboxPinned } from "@/lib/mrnote-workspace/workspace/inbox-panel-prefs";
import { announceVibeEntrance, cardRect } from "@/lib/mrnote-workspace/vibe/window-entrance";
import type { GuestGateReason } from "@/components/console/GuestRegisterGate";
import type { SidebarFootVisitor } from "./WorkspaceSidebarLate";

// The parts drawn late, as modules held once fetched: a part whose module is here draws on its very
// first render (next/dynamic draws nothing for a frame even when its chunk is in -- at the entry's
// hand-over that frame moved every row under Upcoming by its height).
type UpcomingModule = typeof import("./UpcomingList");
type LateModule = typeof import("./WorkspaceSidebarLate");
const held: { upcoming: UpcomingModule | null; late: LateModule | null } = { upcoming: null, late: null };
const loadUpcoming = () => import("./UpcomingList").then((module) => (held.upcoming = module));
const loadLate = () => import("./WorkspaceSidebarLate").then((module) => (held.late = module));

type CalendarPaneModule = typeof import("./SidebarCalendarPane");
let heldCalendarPane: CalendarPaneModule | null = null;
const loadCalendarPane = () => import("./SidebarCalendarPane").then((module) => (heldCalendarPane = module));

type MessagesPaneModule = typeof import("./SidebarMessagesPane");
let heldMessagesPane: MessagesPaneModule | null = null;
const loadMessagesPane = () => import("./SidebarMessagesPane").then((module) => (heldMessagesPane = module));

function heldPart<M, P>(read: () => M | null, load: () => Promise<M>, pick: (module: M) => ComponentType<P>, Waiting?: ComponentType<P>): ComponentType<P> {
  return function HeldPart(props: P) {
    const [module, setModule] = useState<M | null>(read);
    useEffect(() => {
      if (module) return undefined;
      let live = true;
      void load().then((value) => live && setModule(value));
      return () => {
        live = false;
      };
    }, [module]);
    if (!module) {
      if (!Waiting) return null;
      const Shown = Waiting as unknown as ComponentType<Record<string, unknown>>;
      return <Shown {...(props as unknown as Record<string, unknown>)} />;
    }
    const Part = pick(module) as unknown as ComponentType<Record<string, unknown>>;
    return <Part {...(props as unknown as Record<string, unknown>)} />;
  };
}


type AgentsModule = typeof import("@/components/mrnote-workspace/agents/AgentsSidebarSection");
let heldAgents: AgentsModule | null = null;
const loadAgents = () => new Promise<void>((resolve) => { afterFirstScreen(resolve); })
  .then(() => import("@/components/mrnote-workspace/agents/AgentsSidebarSection")).then((module) => (heldAgents = module));

const AGENTS_CLOSED_KEY = "mrai.mrnote-workspace.sidebar.agents-closed"; // AgentsSidebarSection's own



function AgentsWaiting() {
  const t = useTranslations("console-notebooks");
  const [closed] = useState(() => {
    try { return window.localStorage.getItem(AGENTS_CLOSED_KEY) === "1"; } catch { return false; }
  });
  return (
    <section className={rowStyles.group} data-testid="workspace-sidebar-section-agents" data-waiting="true" aria-label={t("mrnoteWorkspace.agents.section")} aria-busy="true">
      <div className={styles.sectionHead}>
        <span className={styles.sectionToggle}><span>{t("mrnoteWorkspace.agents.section")}</span></span>
      </div>
      {closed ? null : (
        <div aria-hidden="true" data-testid="agents-loading">
          <div className={agentStyles.skeletonRow} />
          <div className={agentStyles.skeletonRow} />
        </div>
      )}
    </section>
  );
}

const Late = {
  Agents: heldPart(() => heldAgents, loadAgents, (module) => module.default, AgentsWaiting),
  Upcoming: heldPart(() => held.upcoming, loadUpcoming, (module) => module.UpcomingList),
  CalendarPane: heldPart(() => heldCalendarPane, loadCalendarPane, (module) => module.SidebarCalendarPane),
  Messages: heldPart(() => heldMessagesPane, loadMessagesPane, (module) => module.SidebarMessagesPane),
  Chats: heldPart(() => held.late, loadLate, (module) => module.ChatList),
  Foot: heldPart(() => held.late, loadLate, (module) => module.SidebarFootLate),
  QuickFind: heldPart(() => held.late, loadLate, (module) => module.QuickFind),
  Invite: heldPart(() => held.late, loadLate, (module) => module.InviteCard),
};

/** A page as the host's list has it (NotebookSidebar's SidebarPage). */
export interface WorkspaceSidebarPage extends TreePage {
  readonly title: string;
  readonly page_type: string;
  readonly page_variant?: string | null;
  readonly last_edited_at?: string;
  readonly updated_at?: string;
  readonly pending?: boolean;
}

/** The host's New menu (CreatePageMenu with its own handlers), drawn with the sidebar's look. */
export type RenderCreateMenu = (look: {
  readonly label: string;
  readonly buttonClassName: string;
  readonly testId: string;
  /** the button's icon (an MR icon) in place of the create menu's plus */
  readonly icon?: ReactNode;
  /** the button shows its label beside the icon (a row); else the icon alone, the label its name and tip */
  readonly labelled?: boolean;
  /** opened by the sidebar at a point, with no button (its + buttons: one menu for all of them) */
  readonly controlled?: { readonly open: boolean; readonly onOpenChange: (open: boolean) => void; readonly anchor: DOMRect | null };
  /** where the new page goes: inside a page (its access), or the section it is made from (§13) */
  readonly parentPageId?: string | null;
  readonly sidebarSection?: "shared" | "private";
}) => ReactNode;







export interface WorkspaceSidebarGuest {
  readonly askAccount: (reason: GuestGateReason) => void;
}

/** The host's ways to the notebook's own surfaces (NotebookSidebar's handleTabClick). */
export type WorkspaceSidebarTool = "ai_panel" | "memory_graph" | "calendar" | "messages" | "search" | "vibe_library";

export interface WorkspaceSidebarProps<P extends WorkspaceSidebarPage> {
  readonly notebookId: string;
  /** The pages the list shows (not filed in a folder), in the list's order. */
  readonly pages: readonly P[];
  /** Every page of the notebook (favourites may be filed). */
  readonly allPages: readonly P[];
  readonly treeClosed: ReadonlySet<string>;
  readonly setTreeClosed: (update: (closed: ReadonlySet<string>) => ReadonlySet<string>) => void;
  /** The notebook's folders (NotebookFolders), drawn at the head of "Private". */
  readonly folders: ReactNode;
  /** The list's loading / empty notes, drawn in "Private". */
  readonly notes: ReactNode;
   
  readonly extraSections?: readonly { readonly id: string; readonly label: string; readonly content: ReactNode }[];
  readonly renderCreateMenu: RenderCreateMenu;
  readonly onOpenTool: (tool: WorkspaceSidebarTool) => void;
  readonly onOpenPage: (page: P) => void;
  /** The host's own move (shown at once, the server's answer stays); resolves false when refused. */
  readonly onMovePages: (moves: readonly PageMove[]) => Promise<boolean>;
  readonly onRenamePage: (page: P, title: string) => Promise<boolean>;
  /** Open files into the notebook (the files panel's upload card). */
  readonly onImport: () => void;
  /** The scrolling sections: the host's list ref and its marquee (selecting rows by dragging). */
  readonly sectionsRef?: Ref<HTMLDivElement>;
  readonly onSectionsMouseDown?: (event: ReactMouseEvent<HTMLDivElement>) => void;
  /** Kept mounted (and warm) while the sidebar is narrowed to its rail: the host's files list then
   * holds the list's id. */
  readonly concealed?: boolean;
  /** A visitor's sidebar (WorkspaceSidebarGuest): unset for an account's. */
  readonly guest?: WorkspaceSidebarGuest;
}

function useLateReady(): boolean {
  // in already (the entry loads this module after the first screen): drawn at once, no placeholder frame
  const [ready, setReady] = useState(() => firstScreenIsIn() || (held.upcoming !== null && held.late !== null));
  useEffect(() => (ready ? undefined : afterFirstScreen(() => setReady(true))), [ready]);
  return ready;
}

/** The parts drawn late inside the sidebar, fetched before the entry hands over so they are there on its
 * first frame (an Upcoming list or a menu row appearing after the hand-over would move the rows). */
export function preloadWorkspaceSidebarLate(): Promise<unknown> {
  return Promise.all([loadUpcoming(), loadLate()]).catch(() => undefined);
}

/** What the reader did on the entry's rows before this module was in (WorkspaceSidebarEntry): done in order on
 * the rows now drawn -- a row by its place (when its words still match), a page's arrow / menu / "+" by the
 * page -- and the focus put back where it was. */
export type HeldSidebarAction = { readonly k: "row" | "toggle" | "more" | "add"; readonly n: number; readonly i?: string; readonly l: string };

export function replayHeldActions(root: ParentNode, acts: readonly HeldSidebarAction[], focusedAt: number): void {
  const rows = Array.from(root.querySelectorAll<HTMLElement>("[data-workspace-sidebar] [data-snap]"));
  const words = (element: Element | undefined) => (element?.querySelector("[data-snap-text]") ?? element)?.textContent?.trim().slice(0, 120);
  for (const act of acts) {
    if (act.k === "row") {
      const row = rows[act.n];
      if (row && words(row) === act.l) (row.matches("button") ? row : (row.querySelector<HTMLElement>("button") ?? row)).click();
      continue;
    }
    const row = root.querySelector(`[data-testid='workspace-tree-row'][data-page-id="${CSS.escape(act.i ?? "")}"]`);
    row?.querySelector<HTMLElement>(`[data-testid='workspace-tree-${act.k}']`)?.click();
  }
  if (focusedAt >= 0) rows[focusedAt]?.focus();
}

/** The panel's opening / narrowing (WorkspaceSidebarEntry: the host's panel class once this module is in). */
export const WORKSPACE_SIDEBAR_REVEAL_CLASS = styles.reveal;

/** The rows drawn at the top of the list, as the first-screen entry will draw them again next time. */
function captureSnapshot(root: HTMLElement): SidebarSnapshot | null {
  // the Home list is a fixed column (its buttons, the sections' own scroll, the utilities): a row is kept
  // where it stands in the column, and only while its scroll shows it
  const scroller = root.querySelector<HTMLElement>("[data-sidebar-list]");
  if (!scroller) return null;
  const rootBox = root.getBoundingClientRect();
  const box = scroller.getBoundingClientRect();
  const limit = scroller.clientHeight;
  const rows: SidebarSnapshotRow[] = [];
  for (const element of Array.from(scroller.querySelectorAll<HTMLElement>("[data-snap]"))) {
    const at = element.getBoundingClientRect();
    if (!at.height) continue;
    const clip = element.parentElement?.closest<HTMLElement>("[data-sidebar-scroller]");
    if (clip && clip !== scroller) {
      const shown = clip.getBoundingClientRect();
      if (at.bottom <= shown.top || at.top >= shown.bottom) continue;
    }
    const y = Math.round(at.top - box.top + scroller.scrollTop);
    if (y > limit) continue;
    const kind = element.dataset.snap as SidebarSnapshotRow["k"];
    const words = (element.querySelector("[data-snap-text]") ?? element).textContent?.trim().slice(0, 120) ?? "";
    const inset = Math.round(parseFloat(getComputedStyle(element).paddingLeft) || 0) || 8;
    const trail = element.querySelector("[data-snap-trail]")?.textContent?.trim();
    rows.push({
      k: kind,
      y,
      h: Math.round(at.height),
      d: inset,
      l: words,
      ...(kind === "p"
        ? { t: element.dataset.pageType, v: element.dataset.pageVariant, i: element.dataset.pageId, ...(element.querySelector("[data-has-children]") ? { x: 1 as const } : {}) }
        : {}),
      ...(element.dataset.current !== undefined || element.dataset.active !== undefined ? { c: 1 as const } : {}),
      ...(element.dataset.open !== undefined ? { o: 1 as const } : {}),
      ...(trail ? { a: trail.slice(0, 40) } : {}),
    });
  }
  const modes = Array.from(root.querySelectorAll<HTMLElement>("[data-testid='workspace-sidebar-modes'] button"), (button) => button.textContent?.trim() ?? "");
  return {
    ver: SIDEBAR_SNAPSHOT_VERSION,
    top: Math.round(box.top - rootBox.top),
    search: root.querySelector("[data-testid='workspace-sidebar-search'] [data-snap-text]")?.textContent?.trim() ?? "",
    modes,
    rows,
  };
}

/** Kept while the sidebar shows its Home list: after each change settles, and when the page is left. */
function useKeepSnapshot(rootRef: { readonly current: HTMLElement | null }, notebookId: string, active: boolean): void {
  useEffect(() => {
    const root = rootRef.current;
    if (!active || !root) return undefined;
    let timer: number | null = null;
    const keep = () => {
      timer = null;
      const snapshot = captureSnapshot(root);
      if (snapshot && snapshot.rows.length) keepSidebarSnapshot(notebookId, snapshot);
    };
    const later = () => {
      if (timer !== null) window.clearTimeout(timer);
      timer = window.setTimeout(keep, 700);
    };
    const observer = new MutationObserver(later);
    observer.observe(root, { subtree: true, childList: true, characterData: true, attributes: true, attributeFilter: ["data-current", "style"] });
    later();
    window.addEventListener("pagehide", keep);
    return () => {
      observer.disconnect();
      window.removeEventListener("pagehide", keep);
      if (timer !== null) window.clearTimeout(timer);
    };
  }, [active, notebookId, rootRef]);
}





function SearchRow({ renderCreateMenu, guest }: { readonly renderCreateMenu: RenderCreateMenu; readonly guest?: WorkspaceSidebarGuest }) {
  const t = useTranslations("console-notebooks");
  // a visitor: the field and Cmd/Ctrl+K (CommandPalette's Quick Find) ask for an account, as the inbox and its shortcut do
  const ask = guest?.askAccount;
  useEffect(() => {
    if (!ask) return undefined;
    const search = () => ask("search");
    window.addEventListener(QUICK_FIND_OPEN_EVENT, search);
    attachQuickFindHost();
    return () => {
      window.removeEventListener(QUICK_FIND_OPEN_EVENT, search);
      detachQuickFindHost();
    };
  }, [ask]);
  
  const [inboxOpen, setInboxOpen] = useState(false);
  const [inboxPinned, setInboxPinned] = useState(readInboxPinned);
  const inboxPresence = useMenuPresence(inboxOpen, INBOX_EXIT_MS);
  const inboxButtonRef = useRef<HTMLButtonElement | null>(null);
  useEffect(() => {
    const shortcut = (event: KeyboardEvent) => {
      if (!isInboxShortcut(event)) return;
      event.preventDefault();
      event.stopPropagation();
      if (ask) ask("inbox");
      else setInboxOpen((open) => !open);
    };
    document.addEventListener("keydown", shortcut, true);
    // a pinned inbox is there again on the next visit
    const stop = !ask && readInboxPinned() ? afterFirstScreen(() => setInboxOpen(true)) : () => undefined;
    return () => {
      document.removeEventListener("keydown", shortcut, true);
      stop();
    };
  }, [ask]);
  // the inbox's unread count, read after the first screen and on the inbox's own refresh nudges: one badge for
  
  // unread @mentions in groups (ordinary group traffic is not counted); the conversations' lists load with it,
  // not in the first screen's chunk
  const [unread, setUnread] = useState(0);
  useEffect(() => {
    // a visitor has no inbox to count
    if (ask) return undefined;
    let live = true;
    let timer: number | null = null;
    // a tab whose session has ended (signed out elsewhere, expired) stops asking every minute -- each ask was one
    
    // session is back
    const pause = () => {
      if (timer) window.clearInterval(timer);
      timer = null;
    };
    const notices = () =>
      apiGet<{ count?: number }>("/api/v1/mrnote-workspace/inbox/unread-count")
        .then((answer) => (typeof answer?.count === "number" ? answer.count : 0))
        .catch((error: unknown) => {
          if (isApiRequestError(error) && error.status === 401) pause();
          return 0;
        });
    const conversations = () =>
      Promise.all([import("@/lib/messaging-sdk"), import("@/lib/mrnote-workspace/workspace/inbox-messages")])
        .then(([sdk, inbox]) =>
          Promise.all([sdk.listChatThreads(), sdk.listChatMentionReminders().then((answer) => answer.items)]).then(([threads, mentions]) =>
            inbox.conversationUnreadCount(threads, mentions),
          ),
        )
        .catch(() => 0);
    const read = () =>
      void Promise.all([notices(), conversations()]).then(([own, talk]) => {
        if (live) setUnread(own + talk);
      });
    const start = () => {
      read();
      if (!timer) timer = window.setInterval(read, 60_000);
    };
    const stop = afterFirstScreen(start);
    window.addEventListener(COLLAB_INBOX_REFRESH_EVENT, read);
    window.addEventListener(AUTH_SESSION_RESTORED_EVENT, start);
    return () => {
      live = false;
      stop();
      pause();
      window.removeEventListener(COLLAB_INBOX_REFRESH_EVENT, read);
      window.removeEventListener(AUTH_SESSION_RESTORED_EVENT, start);
    };
  }, [inboxOpen, ask]);
  return (
    <div className={styles.searchRow} data-testid="workspace-sidebar-search-row">
      <button type="button" className={styles.search} onClick={() => (ask ? ask("search") : openQuickFind())} data-testid="workspace-sidebar-search">
        <ButtonGlyph kind="search" size={16} />
        <span className={styles.searchLabel} data-snap-text="">
          {t("mrnoteWorkspace.workspace.searchOrAsk")}
        </span>
        <kbd className={styles.kbd}>{typeof navigator !== "undefined" && /Mac|iPhone|iPad/.test(navigator.platform) ? "⌘K" : "Ctrl K"}</kbd>
      </button>
      <span className={styles.searchActions}>
        <button
          type="button"
          className={styles.iconButton}
          aria-label={unread > 0 ? `${t("mrnoteWorkspace.workspace.inboxTitle")} (${unread})` : t("mrnoteWorkspace.workspace.inboxTitle")}
          title={t("mrnoteWorkspace.workspace.inboxTitle")}
          aria-expanded={inboxOpen}
          aria-keyshortcuts="Meta+Alt+U Control+Alt+U"
          ref={inboxButtonRef}
          onClick={() => (ask ? ask("inbox") : setInboxOpen((open) => !open))}
          data-testid="workspace-sidebar-inbox"
        >
          <ButtonGlyph kind="inbox" />
          {unread > 0 ? (
            <span className={styles.badge} data-testid="workspace-sidebar-inbox-badge">
              {unread > 99 ? "99+" : unread}
            </span>
          ) : null}
        </button>
        <span className={styles.newPage} title={t("mrnoteWorkspace.workspace.newPage")}>
          {renderCreateMenu({
            label: t("mrnoteWorkspace.workspace.newPage"),
            buttonClassName: `${styles.iconButton} ${styles.newPageButton}`,
            icon: <ButtonGlyph kind="compose" />,
            testId: "workspace-sidebar-new",
          })}
        </span>
        {inboxPresence.mounted && !ask ? (
          <InboxPanel
            open={inboxOpen}
            motion={inboxPresence.state}
            anchor={inboxButtonRef.current}
            pinned={inboxPinned}
            onPinned={setInboxPinned}
            onClose={() => setInboxOpen(false)}
          />
        ) : null}
      </span>
    </div>
  );
}

const InboxPanel = heldPart(() => held.late, loadLate, (module) => module.InboxSidePanel);

export function WorkspaceSidebar<P extends WorkspaceSidebarPage>({
  notebookId,
  pages,
  allPages,
  treeClosed,
  setTreeClosed,
  folders,
  notes,
  extraSections,
  renderCreateMenu,
  onOpenTool,
  onOpenPage,
  onMovePages,
  onRenamePage,
  onImport,
  sectionsRef,
  onSectionsMouseDown,
  concealed = false,
  guest,
}: WorkspaceSidebarProps<P>) {
  const t = useTranslations("console-notebooks");
  const tc = useTranslations("console");
  const homeShown = useSyncExternalStore(subscribeOfficeHomeShown, officeHomeShown, () => false);
  // a visitor: Home, the default sections, nothing read or kept in an account (the invite card's dismissal: this tab)
  const mode = useSidebarMode(!guest);
  const storedPrefs = useSidebarPrefs(!guest);
  const [guestInviteDismissed, setGuestInviteDismissed] = useState(false);
  const prefs = guest ? { ...storedPrefs, invite_dismissed: guestInviteDismissed } : storedPrefs;
  const late = useLateReady();
  const pagesVersion = useMemo(
    () => `${allPages.length}:${allPages.reduce((sum, page) => sum + (page.sort_order ?? 0), 0)}:${allPages.map((page) => page.id.slice(0, 4)).join("")}`,
    [allPages],
  );
  const sharing = useSidebarSharing(notebookId, pagesVersion, !guest);
  const rootRef = useRef<HTMLDivElement | null>(null);
  useKeepSnapshot(rootRef, notebookId, mode === "home" && !concealed && !guest);
  const { openWindow } = useWindowManagerActions();
  const openLibrary = (tab?: "recents") =>
    guest ? guest.askAccount("library") : openLibraryWindow(openWindow, notebookId, t("mrnoteWorkspace.library.title"), tab);
  const newChat = () => {
    if (guest) {
      guest.askAccount("chat");
      return;
    }
    onOpenTool("ai_panel");
    startNewAiChat(notebookId);
  };

  // the utilities under the sections: import and Trash (no Templates or Customize sidebar, owner
  
  const beforeTrash = (
    <>
      <SidebarRow data-testid="workspace-sidebar-import" icon={<SidebarGlyph kind="import" />} label={t("mrnoteWorkspace.workspace.import")} onClick={onImport} />
    </>
  );

  return (
    <div ref={rootRef} className={styles.root} data-testid="workspace-sidebar" data-workspace-sidebar="" data-mode={mode}>
      <SearchRow renderCreateMenu={renderCreateMenu} guest={guest} />
      <SidebarModeStrip
        value={mode}
        onChange={(next) => {
          // a visitor stays on Home: the other views ask for an account
          if (guest) {
            if (next !== "home") guest.askAccount(next === "chat" ? "chat" : next === "calendar" ? "calendar" : "messages");
            return;
          }
          writeSidebarMode(next);
          
          
          if (next === "messages") onOpenTool("messages");
          if (next === "calendar") onOpenTool("calendar");
        }}
        className={styles.modes}
      />
      {

}
      <div
        id={concealed ? undefined : "sidebar-pages-list"}
        ref={sectionsRef}
        onMouseDown={(event) => {
          // a selection box starts only on the list's blank ground: a press on a row is the row's own
          
          if (isSidebarGround(event.target)) onSectionsMouseDown?.(event);
        }}
        className={mode === "home" ? styles.column : styles.scroller}
        data-sidebar-scroller={mode === "home" ? undefined : ""}
        data-sidebar-list=""
        data-testid={concealed ? undefined : "sidebar-pages-list"}
      >
        {mode === "home" ? (
          <>
            <div className={rowStyles.group}>
              <span className={styles.createRow} data-snap="r">
                {renderCreateMenu({
                  label: t("mrnoteWorkspace.workspace.newPage"),
                  buttonClassName: `${rowStyles.row} ${styles.createRowButton}`,
                  icon: (
                    <span className={rowStyles.icon}>
                      <SidebarGlyph kind="newPage" />
                    </span>
                  ),
                  testId: "workspace-sidebar-new-page",
                })}
              </span>
              <SidebarRow
                data-testid="workspace-sidebar-new-chat"
                icon={<SidebarGlyph kind="newChat" />}
                label={t("mrnoteWorkspace.workspace.newChat")}
                onClick={newChat}
              />
              {
}
              <SidebarRow
                data-testid="workspace-sidebar-library"
                icon={<SidebarGlyph kind="library" />}
                label={t("mrnoteWorkspace.library.title")}
                onClick={() => openLibrary()}
              />
              {

}
              <SidebarRow
                data-testid="workspace-sidebar-home-page"
                icon={<SidebarGlyph kind="homePage" active={homeShown} />}
                label={t("mrnoteWorkspace.workspace.homePage")}
                active={homeShown}
                aria-current={homeShown ? "page" : undefined}
                
                onClick={() => (homeShown ? hideOfficeHome() : showOfficeHome())}
              />
            </div>
            <WorkspaceSections
              notebookId={notebookId}
              prefs={prefs}
              pages={pages}
              allPages={allPages}
              sharedPageIds={sharing.sharedPageIds}
              treeClosed={treeClosed}
              setTreeClosed={setTreeClosed}
              folders={folders}
              notes={notes}
              upcoming={(limit) =>
                late ? (
                  <Late.Upcoming
                    limit={limit}
                    days={7}
                    notebookId={notebookId}
                    onOpenCalendar={() => (guest ? guest.askAccount("calendar") : onOpenTool("calendar"))}
                    visitor={guest ? { onNewMeetingNotes: () => guest.askAccount("ai") } : undefined}
                  />
                ) : (
                  <div className={rowStyles.note} />
                )
              }
              startCollaborating={
                late ? <Late.Invite notebookId={notebookId} variant="row" onInvite={guest ? () => guest.askAccount("shared") : undefined} /> : null
              }
              late={late}
              onViewAllRecents={() => openLibrary("recents")}
              onOpenPage={onOpenPage}
              onMovePages={onMovePages}
              onRenamePage={onRenamePage}
              icons={sharing.icons}
              editors={sharing.editors}
              sharedWith={sharing.sharedWith}
              people={sharing.people}
              beforeTrash={beforeTrash}
              extraSections={extraSections}
              renderCreateMenu={renderCreateMenu}
              guest={guest}
            />
          </>
        ) : mode === "chat" ? (
          <div className={rowStyles.group}>
            <SidebarRow
              data-testid="workspace-sidebar-chat-new"
              icon={<SidebarGlyph kind="newChat" />}
              label={t("mrnoteWorkspace.workspace.newChat")}
              onClick={() => {
                onOpenTool("ai_panel");
                startNewAiChat(notebookId);
              }}
            />
            <SidebarRow
              data-testid="workspace-sidebar-memory"
              icon={<SidebarGlyph kind="memory" />}
              label={tc("nav.memoryGraph")}
              onClick={() => onOpenTool("memory_graph")}
            />
            { }
            <SidebarRow
              data-testid="workspace-sidebar-vibe-library"
              icon={<SidebarGlyph kind="vibeLibrary" />}
              label={tc("nav.vibeLibrary")}
              onClick={(event) => {
                
                // grown from this row, or, already open, flown to and lit (window-entrance.ts)
                if (notebookId) {
                  announceVibeEntrance({ notebookId, pageId: "", windowType: "vibe_library", from: cardRect(event.currentTarget) });
                }
                onOpenTool("vibe_library");
              }}
            />
            { }
            {PLUS_GATEWAY_ENABLED ? <PlusCreditsSidebarRow /> : null}
            { }
            <Late.Agents notebookId={notebookId} />
            {late ? <Late.Chats notebookId={notebookId} /> : null}
          </div>
        ) : mode === "messages" ? (
          late && !concealed ? <Late.Messages onOpenMessages={() => onOpenTool("messages")} /> : null
        ) : (
          <div className={rowStyles.group}>
            { }
            {late ? <Late.CalendarPane onOpenCalendar={() => onOpenTool("calendar")} /> : null}
            {late ? <Late.Upcoming limit={5} days={30} notebookId={notebookId} offerOpenCalendar={false} onOpenCalendar={() => onOpenTool("calendar")} /> : null}
          </div>
        )}
      </div>
      {late && !prefs.invite_dismissed && sharing.memberCount <= 1 ? (
        <Late.Invite
          notebookId={notebookId}
          variant="card"
          onDismiss={() => (guest ? setGuestInviteDismissed(true) : writeSidebarPrefs((current) => ({ ...current, invite_dismissed: true })))}
          onInvite={guest ? () => guest.askAccount("shared") : undefined}
        />
      ) : null}
    </div>
  );
}

/**
 * "Search or ask" (Quick Find), open from the sidebar's field or Cmd/Ctrl+K whether the sidebar is
 * open or narrowed to its rail; the host mounts it once for the notebook.
 */
export function WorkspaceQuickFindHost<P extends WorkspaceSidebarPage>({
  notebookId,
  pages,
  onOpenPage,
}: {
  readonly notebookId: string;
  readonly pages: readonly P[];
  readonly onOpenPage: (page: P) => void;
}) {
  // asked for before this host came (Cmd/Ctrl+K while the sidebar was still loading): it opens with it
  const [quickFind, setQuickFind] = useState<{ query: string } | null>(heldQuickFindRequest);
  useEffect(() => {
    const open = (event: Event) => setQuickFind({ query: (event as CustomEvent<{ query?: string }>).detail?.query ?? "" });
    window.addEventListener(QUICK_FIND_OPEN_EVENT, open);
    attachQuickFindHost();
    
    const onKey = (event: KeyboardEvent) => {
      
      
      if ((event.metaKey || event.ctrlKey) && !event.shiftKey && !event.altKey && event.key.toLowerCase() === "n" && desktopBridge()) {
        const compose = document.querySelector<HTMLButtonElement>("[data-testid='workspace-sidebar-new']");
        if (compose) {
          event.preventDefault();
          compose.click();
        }
        return;
      }
      if (!(event.metaKey || event.ctrlKey) || event.shiftKey || event.altKey || event.key.toLowerCase() !== "p") return;
      const target = event.target as HTMLElement | null;
      const outside = !target || target === document.body || Boolean(target.closest?.("[data-workspace-sidebar], [data-testid='office-home']"));
      if (!outside) return;
      event.preventDefault();
      setQuickFind({ query: "" });
    };
    document.addEventListener("keydown", onKey);
    return () => {
      window.removeEventListener(QUICK_FIND_OPEN_EVENT, open);
      detachQuickFindHost();
      document.removeEventListener("keydown", onKey);
    };
  }, []);
  if (!quickFind) return null;
  return (
    <Late.QuickFind
      notebookId={notebookId}
      initialQuery={quickFind.query}
      pages={pages}
      onOpenPage={(page) => {
        const found = pages.find((entry) => entry.id === page.id);
        if (found) onOpenPage(found);
      }}
      onClose={() => setQuickFind(null)}
    />
  );
}

/** The foot: the workspace (switch, account), help, the apps. Drawn after the first screen; until
 * then the host's own foot stands (`fallback`). */
export function WorkspaceSidebarFoot({
  notebookId,
  fallback,
  visitor,
}: {
  readonly notebookId: string;
  readonly fallback: ReactNode;
  /** A visitor's foot (WorkspaceSidebarLate's SidebarFootVisitor). */
  readonly visitor?: SidebarFootVisitor;
}) {
  const late = useLateReady();
  return late ? <Late.Foot notebookId={notebookId} visitor={visitor} /> : <>{fallback}</>;
}

/** Favourite toggle for a page row's trailing actions. */
export function FavoriteToggle({ address, title }: { readonly address: string; readonly title: string }) {
  const t = useTranslations("console-notebooks");
  const prefs = useSidebarPrefs();
  const on = prefs.favorites.includes(address);
  const label = t(on ? "mrnoteWorkspace.workspace.favorite.remove" : "mrnoteWorkspace.workspace.favorite.add");
  return (
    <button
      type="button"
      className={`sidebar-row-action ${styles.favorite}`}
      data-on={on || undefined}
      aria-pressed={on}
      aria-label={`${label}: ${title}`}
      title={label}
      onClick={(event) => {
        event.stopPropagation();
        toggleFavorite(address);
      }}
      data-testid="workspace-sidebar-favorite"
    >
      <Star size={13} strokeWidth={1.8} aria-hidden="true" />
    </button>
  );
}


/** The handle on the sidebar's right edge: drag (or ←/→) to resize, double-click for the default. */
export function WorkspaceSidebarResizer({ width, onWidth }: { readonly width: number; readonly onWidth: (width: number) => void }) {
  const t = useTranslations("console-notebooks");
  return (
    <div
      role="separator"
      aria-orientation="vertical"
      aria-valuemin={WORKSPACE_SIDEBAR_MIN_WIDTH}
      aria-valuemax={WORKSPACE_SIDEBAR_MAX_WIDTH}
      aria-valuenow={width}
      aria-label={t("mrnoteWorkspace.workspace.resize")}
      tabIndex={0}
      className={styles.resizer}
      data-testid="workspace-sidebar-resizer"
      onPointerDown={(event) => {
        if (event.button !== 0) return;
        event.preventDefault();
        const handle = event.currentTarget;
        handle.setPointerCapture(event.pointerId);
        const startX = event.clientX;
        const start = width;
        let last = start;
        const moveTo = (moveEvent: PointerEvent) => {
          last = clampWorkspaceSidebarWidth(start + (moveEvent.clientX - startX));
          onWidth(last);
        };
        const end = () => {
          handle.removeEventListener("pointermove", moveTo);
          handle.removeEventListener("pointerup", end);
          handle.removeEventListener("pointercancel", end);
          keepWorkspaceSidebarWidth(last);
        };
        handle.addEventListener("pointermove", moveTo);
        handle.addEventListener("pointerup", end);
        handle.addEventListener("pointercancel", end);
      }}
      onDoubleClick={() => {
        onWidth(WORKSPACE_SIDEBAR_DEFAULT_WIDTH);
        keepWorkspaceSidebarWidth(WORKSPACE_SIDEBAR_DEFAULT_WIDTH);
      }}
      onKeyDown={(event) => {
        if (event.key !== "ArrowLeft" && event.key !== "ArrowRight") return;
        event.preventDefault();
        const next = clampWorkspaceSidebarWidth(width + (event.key === "ArrowRight" ? 10 : -10));
        onWidth(next);
        keepWorkspaceSidebarWidth(next);
      }}
    />
  );
}
