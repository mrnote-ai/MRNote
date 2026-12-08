"use client";








/*!
 * MR Office - https://mroffice.ai
 * Copyright (C) 2026 MRNote. SPDX-License-Identifier: AGPL-3.0-only
 * Licensed under the GNU AGPL v3 with the additional terms in NOTICE.md.
 */
import dynamic from "next/dynamic";
import { useCallback, useEffect, useMemo, useRef, useState, type ReactNode } from "react";
import { usePublishingAvailable } from "@/lib/mrnote-workspace/workspace/publishing";
import { useTranslations } from "next-intl";

import { useWindowManagerActions, useWindows } from "@/components/notebook/WindowManager";
import { Plus } from "@/components/office-ribbon/icons/houseIcons";
import { ToastAction } from "@/components/ui/toast";
import { toast } from "@/hooks/use-toast";
import { pageAppearanceNow, seedPageIcons, usePageAppearanceVersion } from "@/lib/mrnote-workspace/workspace/page-appearance";
import {
  copyPageLink,
  createPageInside,
  duplicatePage,
  moveToTrash,
  openPageInNewTab,
  pushSidebarUndo,
  restoreFromTrash,
  undoSidebar,
} from "@/lib/mrnote-workspace/workspace/page-actions";
import { listDatabases } from "@/lib/databases/api";
import { toggleFavorite, type SidebarPrefs, type SidebarSectionId } from "@/lib/mrnote-workspace/workspace/sidebar-prefs";
import type { PageEditor, SharedPerson, SharedWith } from "@/lib/mrnote-workspace/workspace/sidebar-sharing";
import { inverseMoves, pagesGone, sectionRows, subtreeIds } from "@/lib/mrnote-workspace/workspace/tree-model";
import { flushPendingDocuments } from "@/lib/notebook-events";
import { PAGE_TREE_DRAG_MIME, planPageDrop, type PageMove } from "@/lib/workspace-objects/page-tree";
import { publishState, publishWithToast, unpublishWithToast } from "@/lib/workspace-objects/publish";

import { publishPageChildren } from "@/lib/mrnote-workspace/workspace/page-children";
import { DisclosureChevron, SectionDisclosure } from "./SectionDisclosure";
import { WorkspaceTree, noteDraggedPage, type WorkspaceTreeHost } from "./WorkspaceTree";
import type { RenderCreateMenu, WorkspaceSidebarGuest, WorkspaceSidebarPage } from "./WorkspaceSidebar";
import styles from "./WorkspaceSidebar.module.css";
import { SidebarGlyph } from "./SidebarGlyph";
import { SidebarRow } from "./SidebarRow";
import { viewFavoriteOf, type ViewFavorite } from "@/lib/mrnote-workspace/workspace/favorite-views";
import { useRecentPageIds } from "@/lib/mrnote-workspace/workspace/library";
import FavoriteViewRows from "./FavoriteViewRows";

const Menus = {
  PageMenu: dynamic(() => import("./WorkspaceTreeMenus").then((module) => module.PageMenu), { ssr: false }),
  MoveTo: dynamic(() => import("./WorkspaceTreeMenus").then((module) => module.MoveToPicker), { ssr: false }),
  Trash: dynamic(() => import("./WorkspaceTreeMenus").then((module) => module.TrashPanel), { ssr: false }),
  Automations: dynamic(() => import("./AutomationsDialog"), { ssr: false }),
  Analytics: dynamic(() => import("./PageAnalyticsDialog"), { ssr: false }),
  Share: dynamic(() => import("./WorkspaceSidebarLate").then((module) => module.PageShareSheet), { ssr: false }),
};

const CLOSED_SECTIONS_KEY = "mrai.mrnote-workspace.sidebar.closed-sections";

function readClosedSections(): ReadonlySet<SidebarSectionId> {
  try {
    const raw = window.localStorage.getItem(CLOSED_SECTIONS_KEY);
    const ids = raw ? (JSON.parse(raw) as unknown) : [];
    return new Set(Array.isArray(ids) ? (ids.filter((id) => typeof id === "string") as SidebarSectionId[]) : []);
  } catch {
    return new Set();
  }
}

export interface WorkspaceSectionsProps<P extends WorkspaceSidebarPage> {
  readonly notebookId: string;
  readonly prefs: SidebarPrefs;
  /** The pages the list shows (not in a folder). */
  readonly pages: readonly P[];
  readonly allPages: readonly P[];
  readonly sharedPageIds: ReadonlySet<string>;
  /** a shared page's other readers and who they are (useSidebarSharing; one batch, no read per row) */
  readonly sharedWith?: Readonly<Record<string, SharedWith>>;
  readonly people?: Readonly<Record<string, SharedPerson>>;
  readonly treeClosed: ReadonlySet<string>;
  readonly setTreeClosed: (update: (closed: ReadonlySet<string>) => ReadonlySet<string>) => void;
  readonly folders: ReactNode;
  readonly notes: ReactNode;
  readonly upcoming: (limit: number) => ReactNode;
  readonly startCollaborating: ReactNode;
  readonly onOpenPage: (page: P) => void;
  readonly onMovePages: (moves: readonly PageMove[]) => Promise<boolean>;
  readonly onRenamePage: (page: P, title: string) => Promise<boolean>;
  /** Icons the person chose, by page id (useSidebarSharing). */
  readonly icons: Readonly<Record<string, string>>;
  /** Who last saved each page (useSidebarSharing). */
  readonly editors: Readonly<Record<string, PageEditor>>;
  /** The utility before Trash (Import). */
  readonly beforeTrash?: ReactNode;
  

  readonly extraSections?: readonly { readonly id: string; readonly label: string; readonly content: ReactNode }[];
   
  readonly renderCreateMenu?: RenderCreateMenu;
  /** The first screen is in: the parts that ask the server (Recents) may ask. */
  readonly late?: boolean;
   
  readonly onViewAllRecents?: () => void;
  /** A visitor's sidebar (WorkspaceSidebarGuest): the same sections, the visitor's files under Private, and what
   * needs an account (a page's menu, a page inside a page, sharing, Trash) asking for one. */
  readonly guest?: WorkspaceSidebarGuest;
}

export function WorkspaceSections<P extends WorkspaceSidebarPage>(props: WorkspaceSectionsProps<P>) {
  const { notebookId, prefs, pages, allPages, sharedPageIds, treeClosed, setTreeClosed, onOpenPage, onMovePages, onRenamePage, guest } = props;
  const t = useTranslations("console-notebooks");
  const { openWindow, closeWindow } = useWindowManagerActions();
  const windows = useWindows();
  
  // when this sidebar trashed it, after its pending edits are saved; and whenever a page leaves the
  // notebook's list some other way (another window, another device, another member): windowsRef keeps
  // the latest windows for both without re-running them on every window change.
  const windowsRef = useRef(windows);
  windowsRef.current = windows;
  const closePageWindows = useCallback(
    (pageIds: ReadonlySet<string>) => {
      if (!pageIds.size) return;
      for (const windowState of windowsRef.current) {
        const pageId = windowState.meta?.pageId;
        const notebook = windowState.meta?.notebookId;
        if (pageId && pageIds.has(pageId) && (!notebook || notebook === notebookId)) closeWindow(windowState.id);
      }
    },
    [closeWindow, notebookId],
  );
  const knownPages = useRef<ReadonlySet<string>>(new Set());
  useEffect(() => {
    closePageWindows(pagesGone(knownPages.current, allPages));
    if (allPages.length) knownPages.current = new Set(allPages.map((page) => page.id));
  }, [allPages, closePageWindows]);
  
  useEffect(() => publishPageChildren(allPages), [allPages]);
  const [closedSections, setClosedSections] = useState<ReadonlySet<SidebarSectionId>>(() => new Set());
  const [menu, setMenu] = useState<{ page: P; at: { x: number; y: number } } | null>(null);
  // whether the menu's page is published (asked when its menu opens: 取消发布 is offered only then)
  const [menuPublished, setMenuPublished] = useState<{ id: string; published: boolean } | null>(null);
  const menuPageId = menu?.page.id ?? null;
  useEffect(() => {
    if (!menuPageId) return;
    let live = true;
    void publishState({ notebookId, pageId: menuPageId })
      .then((answer) => { if (live) setMenuPublished({ id: menuPageId, published: answer.status === "ok" && Boolean(answer.published) }); })
      .catch(() => undefined);
    return () => { live = false; };
  }, [menuPageId, notebookId]);
  const [moving, setMoving] = useState<P | null>(null);
  const [trashOpen, setTrashOpen] = useState(false);
  const [automationsFor, setAutomationsFor] = useState<string | null>(null);
  const [analyticsFor, setAnalyticsFor] = useState<{ id: string; title: string } | null>(null);
  
  const canPublish = usePublishingAvailable(!guest);
  // the + buttons' choice of what to make: one New menu, opened at the + pressed
  const [closedExtras, setClosedExtras] = useState<ReadonlySet<string>>(() => new Set());
  const [picker, setPicker] = useState<{ anchor: DOMRect; parentId: string | null; section?: "shared" | "private" } | null>(null);
  const [shareFor, setShareFor] = useState<P | null>(null);
  // a page row is being dragged: the sections' headings take drops (Favorites shows while empty)
  const [dragging, setDragging] = useState(false);
  const [headDrop, setHeadDrop] = useState<SidebarSectionId | null>(null);
  useEffect(() => {
    const start = (event: DragEvent) => {
      if (event.dataTransfer && Array.from(event.dataTransfer.types).includes(PAGE_TREE_DRAG_MIME)) setDragging(true);
    };
    const end = () => {
      setDragging(false);
      setHeadDrop(null);
    };
    document.addEventListener("dragstart", start, true);
    document.addEventListener("dragend", end, true);
    document.addEventListener("drop", end, true);
    return () => {
      document.removeEventListener("dragstart", start, true);
      document.removeEventListener("dragend", end, true);
      document.removeEventListener("drop", end, true);
    };
  }, []);
  const [trashDrop, setTrashDrop] = useState(false);
  const rootRef = useRef<HTMLDivElement | null>(null);
  const [expandedSections, setExpandedSections] = useState<ReadonlySet<SidebarSectionId>>(() => new Set());

  useEffect(() => setClosedSections(readClosedSections()), []);
  const toggleSection = (id: SidebarSectionId) =>
    setClosedSections((current) => {
      const next = new Set(current);
      if (!next.delete(id)) next.add(id);
      try {
        window.localStorage.setItem(CLOSED_SECTIONS_KEY, JSON.stringify([...next]));
      } catch {
        // remembered for this page only
      }
      return next;
    });

  // the page in front (the top window not minimized); a visitor's file is its window's guestPageId
  const currentPageId = useMemo(() => {
    let best: { z: number; id: string } | null = null;
    for (const windowState of windows) {
      const meta = windowState.meta as Record<string, unknown> | undefined;
      const pageId = meta?.pageId ?? (guest ? meta?.guestPageId : undefined);
      if (windowState.minimized || typeof pageId !== "string") continue;
      if (!best || windowState.zIndex > best.z) best = { z: windowState.zIndex, id: pageId };
    }
    return best?.id ?? null;
  }, [guest, windows]);

  const offerUndo = useCallback(
    (label: string, undo: () => Promise<void> | void) => {
      pushSidebarUndo({ label, undo });
      toast({
        title: label,
        action: (
          <ToastAction altText={t("mrnoteWorkspace.workspace.undo.action")} onClick={() => void undoSidebar()} data-testid="workspace-sidebar-undo">
            {t("mrnoteWorkspace.workspace.undo.action")}
          </ToastAction>
        ),
      });
    },
    [t],
  );

  const move = useCallback(
    (moves: readonly PageMove[]) => {
      const back = inverseMoves(allPages, moves);
      void onMovePages(moves).then((done) => {
        if (!done) {
          toast({ title: t("mrnoteWorkspace.workspace.undo.failed") });
          return;
        }
        offerUndo(t("mrnoteWorkspace.workspace.undo.moved"), () => void onMovePages(back));
      });
    },
    [allPages, offerUndo, onMovePages, t],
  );

  const trash = useCallback(
    (page: P) => {
      const subtree = subtreeIds(allPages, page.id);
      void (async () => {
        // what its windows still hold is saved first (bounded: a stuck save does not hold the Trash)
        await flushPendingDocuments(4000);
        const trashed = await moveToTrash(notebookId, page.id);
        closePageWindows(trashed.length ? new Set(trashed) : subtree);
      })().then(
        () => offerUndo(t("mrnoteWorkspace.workspace.undo.trashed"), () => restoreFromTrash(notebookId, page.id)),
        () => toast({ title: t("mrnoteWorkspace.workspace.trash.failed") }),
      );
    },
    [allPages, closePageWindows, notebookId, offerUndo, t],
  );

  const openNew = useCallback(
    (created: { id: string; title: string; page_type?: string }) =>
      openWindow({ type: "note", title: created.title || t("common.untitled"), meta: { notebookId, pageId: created.id, pageType: created.page_type || "document" } }),
    [notebookId, openWindow, t],
  );

  
  useEffect(() => seedPageIcons(props.icons), [props.icons]);
  usePageAppearanceVersion();
  const host: WorkspaceTreeHost<P> = {
    notebookId,
    pages: allPages,
    closed: treeClosed,
    toggle: (pageId, open) =>
      setTreeClosed((closed) => {
        const isClosed = closed.has(pageId);
        const wantOpen = open ?? isClosed;
        if (wantOpen === !isClosed) return closed;
        const next = new Set(closed);
        if (wantOpen) next.delete(pageId);
        else next.add(pageId);
        return next;
      }),
    currentPageId,
    open: onOpenPage,
    openAt: (page, at) => {
      // a visitor's file opens as its host opens it
      if (guest) {
        onOpenPage(page);
        return;
      }
      // over the canvas's free desk: a new window there (dedupe still brings an open one forward,
      // in its own frame); anywhere else (the tabs, a bar) the ordinary open
      const hit = document.elementFromPoint(at.x, at.y);
      const viewport = hit?.closest<HTMLElement>("[data-testid='notebook-canvas-viewport']");
      const world = viewport?.querySelector<HTMLElement>(".wm-canvas-world");
      if (!viewport || !world || hit?.closest("[data-window-id]")) {
        if (viewport) onOpenPage(page);
        return;
      }
      const scale = Number(viewport.dataset.canvasZoom) > 0 ? Number(viewport.dataset.canvasZoom) : 1;
      const origin = world.getBoundingClientRect();
      openWindow({
        type: "note",
        title: page.title || t("common.untitled"),
        meta: {
          notebookId,
          pageId: page.id,
          pageType: page.page_type || "document",
          ...(page.page_variant ? { pageVariant: page.page_variant } : {}),
        },
        // the window's title bar under the pointer, as a tab torn off the strip
        frame: { x: Math.round((at.x - origin.left) / scale - 120), y: Math.round((at.y - origin.top) / scale - 16), width: 780, height: 600 },
      });
    },
    rename: (page, title) => void onRenamePage(page, title),
    move,
    createInside: (parent, at) => {
      // a visitor's files hold no pages inside them
      if (guest) {
        guest.askAccount("newPage");
        return;
      }
      host.toggle(parent.id, true);
      
      if (props.renderCreateMenu && at) setPicker({ anchor: at, parentId: parent.id });
      else void createPageInside(notebookId, parent.id).then(openNew, () => toast({ title: t("mrnoteWorkspace.workspace.trash.failed") }));
    },
    // a visitor's file: its menu (favourite, duplicate, link, move, Trash...) keeps files, which needs an account;
    // it is neither renamed nor dragged here, and its paper thumbnail is not asked of the server
    menu: (page, at) => (guest ? guest.askAccount("save") : setMenu({ page, at })),
    canEdit: (page) => !guest && !page.pending,
    canAdd: guest ? (page) => !page.pending : undefined,
    thumbnails: !guest,
    // the store's look (a change made in a window shows here at once), the sidebar answer's until the page's own read
    iconOf: (page) => pageAppearanceNow(page.id)?.icon ?? props.icons[page.id],
    activePageId: menu?.page.id ?? picker?.parentId ?? null,
    sharedWith: (page) => {
      if (!sharedPageIds.has(page.id)) return null;
      const entry = props.sharedWith?.[page.id];
      if (!entry || entry.count === 0) return null;
      const people = entry.ids.map((id) => props.people?.[id]).filter((person): person is SharedPerson => Boolean(person));
      return { people, count: entry.count };
    },
  };

  // Cmd/Ctrl+Z in the sidebar undoes its last move or trash (not while typing)
  useEffect(() => {
    const onKey = (event: KeyboardEvent) => {
      if (!(event.metaKey || event.ctrlKey) || event.shiftKey || event.key.toLowerCase() !== "z") return;
      const root = rootRef.current?.closest("[data-workspace-sidebar]");
      const target = event.target as HTMLElement | null;
      if (!root || !target || !root.contains(target) || /^(INPUT|TEXTAREA)$/.test(target.tagName)) return;
      event.preventDefault();
      void undoSidebar();
    };
    document.addEventListener("keydown", onKey);
    return () => document.removeEventListener("keydown", onKey);
  }, []);

  const favoriteAddress = (page: P) => `mr://${notebookId.toLowerCase()}/${page.id.toLowerCase()}`;
  const shared = pages.filter((page) => sharedPageIds.has(page.id));
  const mine = pages.filter((page) => !sharedPageIds.has(page.id));
  const favoritePages = prefs.favorites
    .map((address) => allPages.find((page) => address.endsWith(`/${page.id}`)))
    .filter((page): page is P => Boolean(page));
  
  const recentsPref = prefs.sections.find((entry) => entry.id === "recents");
  const recentIds = useRecentPageIds(notebookId, recentsPref?.limit ?? 5, !guest && Boolean(props.late) && Boolean(recentsPref && !recentsPref.hidden));
  const recentPages = (recentIds ?? [])
    .map((id) => allPages.find((page) => page.id === id))
    .filter((page): page is P => Boolean(page));
  
  const favoriteViews = prefs.favorites
    .map(viewFavoriteOf)
    .filter((favorite): favorite is ViewFavorite => Boolean(favorite) && allPages.some((page) => page.id.toLowerCase() === favorite!.pageId.toLowerCase()));

  // a page dropped on a heading: Favorites adds it; Shared / Private open its sharing, where who
  // may see it is chosen (the page's own permission rules; nothing is widened silently)
  const dropOnHead = (id: SidebarSectionId, pageId: string) => {
    const page = allPages.find((entry) => entry.id === pageId);
    if (!page) return;
    if (id === "favorites") {
      if (!prefs.favorites.includes(favoriteAddress(page))) toggleFavorite(favoriteAddress(page));
      return;
    }
    if ((id === "shared" && !sharedPageIds.has(page.id)) || (id === "private" && sharedPageIds.has(page.id))) setShareFor(page);
  };
  const head = (id: SidebarSectionId, label: string, trailing?: ReactNode) => {
    const open = !closedSections.has(id);
    return (
      <div
        className={styles.sectionHead}
        data-snap="h"
        data-drop={headDrop === id || undefined}
        onDragOver={(event) => {
          if (id === "upcoming" || id === "recents" || !Array.from(event.dataTransfer.types).includes(PAGE_TREE_DRAG_MIME)) return;
          event.preventDefault();
          event.dataTransfer.dropEffect = id === "favorites" ? "link" : "move";
          if (headDrop !== id) setHeadDrop(id);
        }}
        onDragLeave={() => headDrop === id && setHeadDrop(null)}
        onDrop={(event) => {
          if (id === "upcoming" || id === "recents") return;
          const pageId = event.dataTransfer.getData(PAGE_TREE_DRAG_MIME);
          setHeadDrop(null);
          if (!pageId) return;
          event.preventDefault();
          event.stopPropagation();
          dropOnHead(id, pageId);
        }}
      >
        <button
          type="button"
          className={styles.sectionToggle}
          aria-expanded={open}
          aria-controls={`workspace-sidebar-section-${id}`}
          onClick={() => toggleSection(id)}
          data-testid={`workspace-sidebar-section-${id}-toggle`}
        >
          <span data-snap-text="">{label}</span>
          <DisclosureChevron open={open} />
        </button>
        {trailing}
      </div>
    );
  };
  // a page made in Shared follows the notebook's members; one made in Private is the maker's own
  
  const addTop = (label: string, section: "shared" | "private") => (
    <button
      type="button"
      className={styles.sectionAdd}
      aria-label={t("mrnoteWorkspace.workspace.section.add", { section: label })}
      title={t("mrnoteWorkspace.workspace.section.add", { section: label })}
      onClick={(event) => {
        // a visitor shares nothing: Shared's + asks for an account (Private's makes the visitor's own files)
        if (guest && section === "shared") {
          guest.askAccount("shared");
          return;
        }
        
        if (props.renderCreateMenu) setPicker({ anchor: event.currentTarget.getBoundingClientRect(), parentId: null, section });
        else void createPageInside(notebookId, null, section).then(openNew, () => toast({ title: t("mrnoteWorkspace.workspace.trash.failed") }));
      }}
      data-testid="workspace-sidebar-section-add"
    >
      <Plus size={13} aria-hidden="true" />
    </button>
  );
  const moreRow = (more: number, id: SidebarSectionId) =>
    more > 0 ? (
      <button
        type="button"
        className={styles.moreRow}
        data-snap="m"
        onClick={() => setExpandedSections((current) => new Set(current).add(id))}
        data-testid={`workspace-sidebar-section-${id}-more`}
      >
        {t("mrnoteWorkspace.workspace.section.more", { count: String(more) })}
      </button>
    ) : null;

  const section = (id: SidebarSectionId): ReactNode => {
    const pref = prefs.sections.find((entry) => entry.id === id);
    if (!pref || pref.hidden) return null;
    const open = !closedSections.has(id);
    const body = (content: ReactNode) => (
      <SectionDisclosure id={`workspace-sidebar-section-${id}`} open={open} className={styles.sectionBody}>
        {content}
      </SectionDisclosure>
    );
    if (id === "upcoming") {
      return (
        <section key={id} className={styles.section} data-testid="workspace-sidebar-section-upcoming">
          {head(id, t("mrnoteWorkspace.workspace.section.upcoming"))}
          {body(props.upcoming(pref.limit))}
        </section>
      );
    }
    if (id === "recents") {
      
      if (recentPages.length === 0) return null;
      const label = t("mrnoteWorkspace.library.tab.recents");
      return (
        <section key={id} className={styles.section} data-testid="workspace-sidebar-section-recents">
          {head(id, label)}
          {body(<>
            <WorkspaceTree rows={recentPages.map((page) => ({ page, depth: 0, children: 0 }))} host={host} label={label} />
            {props.onViewAllRecents ? (
              <button type="button" className={styles.moreRow} data-snap="m" onClick={props.onViewAllRecents} data-testid="workspace-sidebar-recents-view-all">
                {t("mrnoteWorkspace.library.viewAll")}
              </button>
            ) : null}
          </>)}
        </section>
      );
    }
    if (id === "favorites") {
      if (favoritePages.length === 0 && favoriteViews.length === 0 && !dragging) return null;
      const label = t("mrnoteWorkspace.workspace.section.favorites");
      const titleOf = (pageId: string) => allPages.find((page) => page.id.toLowerCase() === pageId.toLowerCase())?.title ?? "";
      return (
        <section key={id} className={styles.section} data-testid="workspace-sidebar-section-favorites">
          {head(id, label)}
          {body(<>
            <WorkspaceTree rows={favoritePages.slice(0, pref.limit).map((page) => ({ page, depth: 0, children: 0 }))} host={host} label={label} />
            <FavoriteViewRows favorites={favoriteViews.slice(0, Math.max(0, pref.limit - favoritePages.length))} pageTitle={titleOf} />
          </>)}
        </section>
      );
    }
    if (id === "shared") {
      const label = t("mrnoteWorkspace.workspace.section.shared");
      const { rows, more } = sectionRows(shared, treeClosed, pref.sort, expandedSections.has(id) ? Number.MAX_SAFE_INTEGER : pref.limit);
      return (
        <section key={id} className={styles.section} data-testid="workspace-sidebar-section-shared">
          {head(id, label, addTop(label, "shared"))}
          {body(
            <>
              <WorkspaceTree rows={rows} host={host} label={label} emptyNote={props.startCollaborating} />
              {moreRow(more, id)}
            </>,
          )}
        </section>
      );
    }
    const label = t("mrnoteWorkspace.workspace.section.private");
    const { rows, more } = sectionRows(mine, treeClosed, pref.sort, expandedSections.has(id) ? Number.MAX_SAFE_INTEGER : pref.limit);
    return (
      <section key={id} className={styles.section} data-testid="workspace-sidebar-section-private">
        {head(id, label, addTop(label, "private"))}
        {body(
          <>
            {props.folders}
            <WorkspaceTree rows={rows} host={host} label={label} />
            {moreRow(more, id)}
            {props.notes}
          </>,
        )}
      </section>
    );
  };

  const menuPage = menu?.page;
  return (
    <div ref={rootRef} className={styles.sectionsInner}>
      { }
      <div className={styles.sectionsScroll} data-sidebar-scroller="" data-testid="workspace-sidebar-sections-scroll">
        {prefs.sections.map((entry) => section(entry.id))}
        {(props.extraSections ?? []).map((extra) => {
          const open = !closedExtras.has(extra.id);
          return (
            <section key={extra.id} className={styles.section} data-testid={`workspace-sidebar-section-${extra.id}`}>
              <div className={styles.sectionHead} data-snap="h">
                <button
                  type="button"
                  className={styles.sectionToggle}
                  aria-expanded={open}
                  aria-controls={`workspace-sidebar-section-${extra.id}`}
                  onClick={() => setClosedExtras((current) => {
                    const next = new Set(current);
                    if (next.has(extra.id)) next.delete(extra.id);
                    else next.add(extra.id);
                    return next;
                  })}
                  data-testid={`workspace-sidebar-section-${extra.id}-toggle`}
                >
                  <span data-snap-text="">{extra.label}</span>
                  <DisclosureChevron open={open} />
                </button>
              </div>
              <SectionDisclosure id={`workspace-sidebar-section-${extra.id}`} open={open} className={styles.sectionBody}>
                {extra.content}
              </SectionDisclosure>
            </section>
          );
        })}
      </div>
      {props.renderCreateMenu
        ? props.renderCreateMenu({
            label: t("mrnoteWorkspace.workspace.newPage"),
            buttonClassName: "",
            testId: "workspace-sidebar-create-picker",
            controlled: { open: picker !== null, onOpenChange: (open) => (open ? undefined : setPicker(null)), anchor: picker?.anchor ?? null },
            parentPageId: picker?.parentId ?? null,
            sidebarSection: picker?.section,
          })
        : null}
      <div className={styles.utilities}>
      {props.beforeTrash}
      <SidebarRow
        className={trashDrop ? styles.trashDrop : undefined}
        data-testid="workspace-sidebar-trash"
        icon={<SidebarGlyph kind="trash" />}
        label={t("mrnoteWorkspace.workspace.trash.title")}
        onClick={() => (guest ? guest.askAccount("trash") : setTrashOpen(true))}
        onDragOver={(event) => {
          if (!Array.from(event.dataTransfer.types).includes(PAGE_TREE_DRAG_MIME)) return;
          event.preventDefault();
          event.dataTransfer.dropEffect = "move";
          setTrashDrop(true);
        }}
        onDragLeave={() => setTrashDrop(false)}
        onDrop={(event) => {
          setTrashDrop(false);
          const id = event.dataTransfer.getData(PAGE_TREE_DRAG_MIME);
          const page = allPages.find((entry) => entry.id === id);
          noteDraggedPage(null);
          if (!page) return;
          event.preventDefault();
          trash(page);
        }}
      />
      </div>
      {menu && menuPage ? (
        <Menus.PageMenu
          page={menuPage}
          editedBy={props.editors[menuPage.id]}
          at={menu.at}
          onClose={() => setMenu(null)}
          actions={{
            favorite: prefs.favorites.includes(favoriteAddress(menuPage)),
            canEdit: host.canEdit(menuPage),
            toggleFavorite: () => toggleFavorite(favoriteAddress(menuPage)),
            duplicate: () => void duplicatePage(notebookId, menuPage.id).catch(() => toast({ title: t("mrnoteWorkspace.workspace.trash.failed") })),
            copyLink: () =>
              void copyPageLink(notebookId, menuPage.id).then((copied) =>
                toast({ title: t(copied ? "mrnoteWorkspace.workspace.link.copied" : "mrnoteWorkspace.workspace.link.failed") }),
              ),
            rename: () => {
              const row = rootRef.current?.querySelector<HTMLElement>(`[data-page-id="${CSS.escape(menuPage.id)}"]`);
              row?.dispatchEvent(new MouseEvent("dblclick", { bubbles: true }));
            },
            moveTo: () => setMoving(menuPage),
            trash: () => trash(menuPage),
            openInNewTab: () => openPageInNewTab(notebookId, menuPage.id),
            openInWindow: () => onOpenPage(menuPage),
            automations:
              menuPage.page_variant === "database"
                ? () =>
                    void listDatabases({ page_id: menuPage.id })
                      .then((answer) => {
                        const native = answer.databases.find((entry) => entry.source_kind === "native");
                        if (native) setAutomationsFor(native.id);
                      })
                      .catch(() => toast({ title: t("mrnoteWorkspace.workspace.trash.failed") }))
                : undefined,
            analytics: () => setAnalyticsFor({ id: menuPage.id, title: menuPage.title }),
            publish: canPublish ? () => void publishWithToast({ notebookId, pageId: menuPage.id }, (key) => t(key)) : undefined,
            unpublish:
              menuPublished?.id === menuPage.id && menuPublished.published
                ? () => void unpublishWithToast({ notebookId, pageId: menuPage.id }, (key) => t(key))
                : undefined,
          }}
        />
      ) : null}
      {moving ? (
        <Menus.MoveTo
          page={moving}
          pages={allPages}
          onClose={() => setMoving(null)}
          onChoose={(targetId) => {
            const page = moving;
            setMoving(null);
            const moves: PageMove[] | null = targetId
              ? planPageDrop(allPages, page.id, targetId, "inside")
              : [{ id: page.id, parent_page_id: null, sort_order: Math.max(0, ...allPages.filter((entry) => !entry.parent_page_id).map((entry) => entry.sort_order ?? 0)) + 1 }];
            if (moves) move(moves);
            if (targetId) host.toggle(targetId, true);
          }}
        />
      ) : null}
      {trashOpen ? <Menus.Trash notebookId={notebookId} onClose={() => setTrashOpen(false)} /> : null}
      {shareFor ? (
        <Menus.Share notebookId={notebookId} page={{ pageId: shareFor.id, title: shareFor.title }} onClose={() => setShareFor(null)} />
      ) : null}
      {automationsFor ? <Menus.Automations databaseId={automationsFor} onClose={() => setAutomationsFor(null)} /> : null}
      {analyticsFor ? <Menus.Analytics pageId={analyticsFor.id} title={analyticsFor.title} onClose={() => setAnalyticsFor(null)} /> : null}
    </div>
  );
}
