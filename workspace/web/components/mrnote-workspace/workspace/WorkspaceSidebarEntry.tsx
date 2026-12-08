"use client";













/*!
 * MR Office - https://mroffice.ai
 * Copyright (C) 2026 MRNote. SPDX-License-Identifier: AGPL-3.0-only
 * Licensed under the GNU AGPL v3 with the additional terms in NOTICE.md.
 */
import { useEffect, useState, useSyncExternalStore, type CSSProperties, type ReactNode } from "react";
import { useTranslations } from "next-intl";

import { readSidebarSnapshot, type SidebarSnapshot } from "@/lib/mrnote-workspace/workspace/sidebar-snapshot";
import type { HeldSidebarAction, WorkspaceSidebarPage, WorkspaceSidebarProps } from "./WorkspaceSidebar";
import type { SidebarFootVisitor } from "./WorkspaceSidebarLate";
import { loadQuickAnswerWhenQuiet } from "@/components/mrnote-workspace/quick-answer/load";
import { afterFirstScreen } from "@/lib/mrnote-workspace/after-first-screen";

import styles from "./WorkspaceSidebarEntry.module.css";

export type { RenderCreateMenu, WorkspaceSidebarGuest, WorkspaceSidebarPage, WorkspaceSidebarProps, WorkspaceSidebarTool } from "./WorkspaceSidebar";
export {
  WORKSPACE_SIDEBAR_DEFAULT_WIDTH,
  WORKSPACE_SIDEBAR_MAX_WIDTH,
  WORKSPACE_SIDEBAR_MIN_WIDTH,
  readWorkspaceSidebarWidth,
} from "@/lib/mrnote-workspace/workspace/sidebar-width";








export function useWorkspaceSidebarRevealClass(enabled: boolean): string | undefined {
  // the host calls this hook unconditionally: with the lab off it must ask for nothing (main's requests)
  const sidebar = useSidebarModule(enabled);
  return enabled ? sidebar?.WORKSPACE_SIDEBAR_REVEAL_CLASS : undefined;
}
export const WORKSPACE_SIDEBAR_OPEN_MS = 240;
export const WORKSPACE_SIDEBAR_CLOSE_MS = 200;

/** Kept mounted and warm while not shown (the rail's parts while open, the sidebar while narrowed):
 * no remount, no request, no fade on the way back; nothing in it is reachable while hidden. */
export function Concealed({ hidden, children }: { readonly hidden: boolean; readonly children: ReactNode }) {
  return (
    <div style={{ display: hidden ? "none" : "contents" }} inert={hidden} aria-hidden={hidden || undefined}>
      {children}
    </div>
  );
}

type SidebarModule = typeof import("./WorkspaceSidebar");
let loaded: SidebarModule | null = null;
let loading: Promise<SidebarModule | null> | null = null;
const waiting = new Set<() => void>();
// A chunk that does not come (a deploy renamed it, the network dropped, a dev rebuild) used to leave the

// and 30 s, and on coming back online; after that the placeholder offers a reload.
const RETRY_MS = [1000, 3000, 10000, 30000] as const;
let failures = 0;
let gaveUp = false;

function load(): Promise<SidebarModule | null> {
  // webpackPrefetch: the browser fetches the chunk at idle priority as soon as this one is in, so the
  // import below reads it from the cache without competing with the first screen's requests
  
  // sidebar was slow on every entry); preloadWorkspaceSidebarLate then finds them here
  loading ??= Promise.all([
    import(/* webpackPrefetch: true */ "./WorkspaceSidebar"),
    import("./UpcomingList"),
    import("./WorkspaceSidebarLate"),
  ]).then(async ([module]) => {
    await module.preloadWorkspaceSidebarLate();
    loaded = module;
    gaveUp = false;
    waiting.forEach((tell) => tell());
    // ⌘K's AI answer (AI-3, CONTRACTS 15.5): its module, at a quiet moment once the sidebar is in
    loadQuickAnswerWhenQuiet();
    return module;
  }).catch(() => {
    loading = null;
    if (failures < RETRY_MS.length) {
      window.setTimeout(() => void load(), RETRY_MS[failures]);
      failures += 1;
    } else if (!gaveUp) {
      gaveUp = true;
      window.addEventListener("online", () => { failures = 0; void load(); }, { once: true });
      waiting.forEach((tell) => tell());
    }
    return null;
  });
  return loading;
}

/** Whether the full sidebar could not be brought after every retry (the placeholder then offers a reload). */
function useSidebarGaveUp(): boolean {
  return useSyncExternalStore(subscribeLoaded, () => gaveUp, () => false);
}

let asked = false;
/** The longest a snapshot stands in for the full sidebar (see askAfterFirstPaint). */
const SNAPSHOT_STANDS_MS = 2_000;
/** Once per page: the full sidebar is run on the first idle moment after the first painted frame (at most
 * 300 ms later) -- not after the first screen's quiet: its rows are what the reader reaches for first. */
function askAfterFirstPaint(): void {
  if (asked || typeof window === "undefined") return;
  asked = true;
  // after the open page's first screen (CONTRACTS 11.2.2: an editor drawing its first screen holds it; the reader's
  // first input, or the cap, lets it through at once), not 300 ms after the first frame: the full sidebar (inbox,
  // quick find, favourites, credits, calendar) came before a deck's first slide -- 56 more modules than main on a
  
  // for the first screen's whole 8 s cap: with windows open on the desk the cap was what let it through on every
  
  // measured in WebKit on an isolated stack). SNAPSHOT_STANDS_MS after the entry mounts it is brought anyway.
  afterFirstScreen(() => void load());
  window.setTimeout(() => {
    if (!loaded) void load();
  }, SNAPSHOT_STANDS_MS);
}




function loadNow(): void {
  if (typeof window === "undefined") return;
  asked = true;
  void load();
}

function subscribeLoaded(tell: () => void): () => void {
  waiting.add(tell);
  return () => waiting.delete(tell);
}

/** WorkspaceSidebar's module once it (and its late parts) are here; null until then. */
function useSidebarModule(enabled = true): SidebarModule | null {
  useEffect(() => {
    if (enabled) askAfterFirstPaint();
  }, [enabled]);
  return useSyncExternalStore(subscribeLoaded, () => loaded, () => null);
}

const noSubscribe = () => () => undefined;

/** The page kind's colour on the placeholder's corner, as the rail's badges (blue doc, green sheet ...). */
const KIND: Record<string, string> = { spreadsheet: "#2fa36b", presentation: "#e07b2f", pdf: "#d9443a", code: "#6d5bd0", database: "#1aa39a", handwriting: "#0d9488" };
const kindOf = (type?: string, variant?: string) => ({ "--k": KIND[variant ?? ""] ?? KIND[type ?? ""] ?? "#3593d9" }) as CSSProperties;

// What the reader does before the full sidebar is in: a page opens at once (the host's own open); anything
// else (a row, a heading, a page's arrow, "+" or menu) is held, shown pressed, and done in order once the
// full sidebar has taken over -- nothing is lost.
type Held = HeldSidebarAction;
const held: Held[] = [];
let focusedAt = -1;

function Snapshot({ snapshot, onOpen }: { readonly snapshot: SidebarSnapshot; readonly onOpen: (row: SidebarSnapshot["rows"][number]) => void }) {
  const last = snapshot.rows[snapshot.rows.length - 1];
  const hold = (act: Held, element: HTMLElement) => {
    held.push(act);
    element.setAttribute("data-pressed", "");
  };
  return (
    <div className={styles.frame} aria-busy="true" data-testid="workspace-sidebar-frame" data-snapshot="">
      <div className={styles.head} style={{ height: snapshot.top }}>
        <div className={styles.field}>{snapshot.search}</div>
        <div className={styles.bar}>
          {snapshot.modes.map((mode, index) => (
            <span key={index}>{mode}</span>
          ))}
        </div>
      </div>
      <div
        className={styles.list}
        style={{ height: last ? last.y + last.h : 0 }}
        role="tree"
        onKeyDown={(event) => {
          const rows = Array.from(event.currentTarget.querySelectorAll<HTMLElement>("[data-snapshot-row]"));
          const at = rows.indexOf(document.activeElement as HTMLElement);
          const next = event.key === "ArrowDown" ? rows[at + 1] : event.key === "ArrowUp" ? rows[at - 1] : null;
          if (event.key === "Enter" && at >= 0) {
            event.preventDefault();
            rows[at].click();
          } else if (next) {
            event.preventDefault();
            next.focus();
          }
        }}
      >
        {snapshot.rows.map((row, index) => (
          <div
            key={index}
            className={row.k === "h" ? styles.kh : undefined}
            style={{ top: row.y, height: row.h, paddingLeft: row.d }}
            data-current={row.c ? "" : undefined}
            data-snapshot-row={row.k}
            data-page-id={row.i}
            role="treeitem"
            tabIndex={index === 0 ? 0 : -1}
            onFocus={() => {
              focusedAt = index;
            }}
            onClick={(event) => {
              if (row.k === "p" && row.i) onOpen(row);
              else hold({ k: "row", n: index, l: row.l }, event.currentTarget);
            }}
          >
            {row.k === "p" ? <span className={styles.paper} style={kindOf(row.t, row.v)} /> : row.k === "r" ? <span className={styles.slot} /> : null}
            <span className={styles.words}>{row.l}</span>
            {row.o && !row.c ? <span className={styles.dot} /> : null}
            {row.k === "p" ? (
              <span className={styles.acts}>
                {(row.x ? (["toggle", "more", "add"] as const) : (["more", "add"] as const)).map((k) => (
                  <span
                    key={k}
                    data-act={k}
                    onClick={(event) => {
                      event.stopPropagation();
                      hold({ k, n: index, i: row.i, l: row.l }, event.currentTarget);
                    }}
                  >
                    {k === "toggle" ? "›" : k === "more" ? "···" : "+"}
                  </span>
                ))}
              </span>
            ) : null}
          </div>
        ))}
      </div>
    </div>
  );
}

/** The sidebar's structure while its code comes, where no snapshot is kept here (a first visit): the search field, the
 * views and the rows at the head of the Home list, in the words and at the places the full sidebar draws them
 * (SidebarRow: 30 px rows) -- a press on one is held and done once it is in, as on a snapshot's. */
function Structure({ onOpen }: { readonly onOpen: (row: SidebarSnapshot["rows"][number]) => void }) {
  const t = useTranslations("console-notebooks");
  const tc = useTranslations("console");
  const rows = [t("mrnoteWorkspace.workspace.newPage"), t("mrnoteWorkspace.workspace.newChat"), t("mrnoteWorkspace.library.title"), t("mrnoteWorkspace.workspace.homePage")];
  const structure: SidebarSnapshot = {
    ver: 0,
    top: 88,
    search: t("mrnoteWorkspace.workspace.searchOrAsk"),
    modes: [t("mrnoteWorkspace.workspace.mode.home"), t("mrnoteWorkspace.workspace.mode.chat"), tc("nav.calendar"), tc("messages.title")],
    rows: rows.map((words, index) => ({ k: "r" as const, y: index * 30, h: 30, d: 8, l: words })),
  };
  return <Snapshot snapshot={structure} onOpen={onOpen} />;
}

export function WorkspaceSidebar<P extends WorkspaceSidebarPage>(props: WorkspaceSidebarProps<P>) {
  const sidebar = useSidebarModule();
  const snapshot = useSyncExternalStore(noSubscribe, () => readSidebarSnapshot(props.notebookId), () => null);
  useEffect(() => {
    if (!readSidebarSnapshot(props.notebookId)) loadNow();
  }, [props.notebookId]);
  // the hand-over waits for the host's pages when the snapshot drew some (an empty tree for a moment
  // would move every row under it), at most 4 s
  const [waited, setWaited] = useState(false);
  const pagesIn = props.allPages.length > 0 || !snapshot?.rows.some((row) => row.k === "p");
  useEffect(() => {
    if (!sidebar || pagesIn) return undefined;
    const timer = window.setTimeout(() => setWaited(true), 4000);
    return () => window.clearTimeout(timer);
  }, [sidebar, pagesIn]);
  const handed = Boolean(sidebar && (pagesIn || waited));
  useEffect(() => {
    if (!handed || (held.length === 0 && focusedAt < 0)) return undefined;
    const frame = window.requestAnimationFrame(() => {
      sidebar?.replayHeldActions(document, held.splice(0), focusedAt);
      focusedAt = -1;
    });
    return () => window.cancelAnimationFrame(frame);
  }, [handed, sidebar]);
  if (handed && sidebar) return <sidebar.WorkspaceSidebar {...props} />;
  const open = (row: SidebarSnapshot["rows"][number]) => {
    const page = props.allPages.find((entry) => entry.id === row.i);
    // the host's own open (its dedupe and focus); a page the list has not brought yet, from the snapshot
    props.onOpenPage(page ?? ({ id: row.i ?? "", title: row.l, page_type: row.t ?? "document", page_variant: row.v ?? null } as P));
  };
  return (
    <>
      {snapshot ? <Snapshot snapshot={snapshot} onOpen={open} /> : <Structure onOpen={open} />}
      <ReloadWhenGaveUp />
    </>
  );
}

function ReloadWhenGaveUp() {
  // the words are asked for only then: the placeholder draws before (and without) the messages
  return useSidebarGaveUp() ? <ReloadButton /> : null;
}

function ReloadButton() {
  const t = useTranslations("common");
  return (
    <button type="button" className={styles.reload} data-testid="workspace-sidebar-reload" onClick={() => window.location.reload()}>
      {t("webBuild.reload")}
    </button>
  );
}

export function WorkspaceQuickFindHost<P extends WorkspaceSidebarPage>(props: {
  readonly notebookId: string;
  readonly pages: readonly P[];
  readonly onOpenPage: (page: P) => void;
}) {
  const sidebar = useSidebarModule();
  return sidebar ? <sidebar.WorkspaceQuickFindHost {...props} /> : null;
}

/** The foot; until the sidebar is in, the host's own foot stands (`fallback`). A visitor's: its workspace row and
 * signed-out row (WorkspaceSidebarLate's SidebarFootVisitor). */
export function WorkspaceSidebarFoot({
  notebookId,
  fallback,
  visitor,
}: {
  readonly notebookId: string;
  readonly fallback: ReactNode;
  readonly visitor?: SidebarFootVisitor;
}) {
  const sidebar = useSidebarModule();
  return sidebar ? <sidebar.WorkspaceSidebarFoot notebookId={notebookId} fallback={fallback} visitor={visitor} /> : <>{fallback}</>;
}

export function FavoriteToggle(props: { readonly address: string; readonly title: string }) {
  const sidebar = useSidebarModule();
  return sidebar ? <sidebar.FavoriteToggle {...props} /> : null;
}

export function WorkspaceSidebarResizer(props: { readonly width: number; readonly onWidth: (width: number) => void }) {
  const sidebar = useSidebarModule();
  return sidebar ? <sidebar.WorkspaceSidebarResizer {...props} /> : null;
}
