"use client";















/*!
 * MR Office - https://mroffice.ai
 * Copyright (C) 2026 MRNote. SPDX-License-Identifier: AGPL-3.0-only
 * Licensed under the GNU AGPL v3 with the additional terms in NOTICE.md.
 */
import { useEffect, useLayoutEffect, useRef, useState, type DragEvent, type KeyboardEvent, type MouseEvent, type ReactNode } from "react";
import { useTranslations } from "next-intl";

import { MoreHorizontal, Plus } from "@/components/office-ribbon/icons/houseIcons";
import { PageTypeArtwork } from "@/components/notebook/PageTypeArtwork";
import { PageIconGlyph } from "./PageIconGlyph";
import { TREE_INDENT_PX, TREE_ROW_PX, TREE_ROW_START_PX, treeDropTarget, type TreeRowModel } from "@/lib/mrnote-workspace/workspace/tree-model";
import { FIRST_APPEARANCE_MS, NO_ROW_MOTION, rowMotion, withLeaving, type RowMotion } from "@/lib/mrnote-workspace/workspace/row-motion";
import { MENU_EXIT_MS } from "@/lib/use-menu-presence";
import { PAGE_TREE_DRAG_MIME, planPageDrop, type DropPlace, type PageMove } from "@/lib/workspace-objects/page-tree";
import { objectTransferPayload, writeObjectTransfer } from "@/lib/workspace-objects/references";
import { pageAddress } from "@/lib/workspace-objects/address";

import { PageMiniature } from "@/components/notebook/page-thumbnails/DockThumbnail";
import UserAvatar from "@/components/console/UserAvatar";
import { avatarFromWire } from "@/lib/user-avatar";
import type { SharedPerson } from "@/lib/mrnote-workspace/workspace/sidebar-sharing";
import { DisclosureChevron } from "./SectionDisclosure";
import styles from "./WorkspaceTree.module.css";

/** How far a press may travel and still be a click (a drag past it, mouse or touch). */
export const CLICK_SLOP_PX = 4;

/** Everything in the list that is a row (a page row, a sidebar row, a heading): not blank ground. */
const SIDEBAR_ROW_SELECTOR = "[role='treeitem'], [data-snap], button, a, input, textarea, [role='button'], [role='menuitem']";

/** Whether a press is on the list's blank ground, where a selection box may start. */
export function isSidebarGround(target: EventTarget | null): boolean {
  return !(target instanceof Element && target.closest(SIDEBAR_ROW_SELECTOR));
}

/** A page row's height (WorkspaceTree.module.css .row) and the long list's window. */
const ROW_PX = TREE_ROW_PX;
const WINDOW_FROM = 120;
const OVERSCAN = 12;
const WINDOW_STEP = 10;
/** the menus' entrance length (--menu-enter): a row that comes unfolds in it */
const ROW_ENTER_MS = 150;

const rowId = (row: TreeRowModel<WorkspaceSidebarPage>) => row.page.id;

function prefersReducedMotion(): boolean {
  return typeof window !== "undefined" && typeof window.matchMedia === "function" && window.matchMedia("(prefers-reduced-motion: reduce)").matches;
}

/** A row on its way out: an inert copy where it was, folding away (never clicked, dragged or read). */





function MeetingGlyph() {
  return (
    <span style={{ display: "contents" }} data-testid="workspace-tree-meeting-icon">
      <PageTypeArtwork pageType="document" variant="meeting" className={styles.art} />
    </span>
  );
}

function LeavingRow({ row, icon, title }: { readonly row: TreeRowModel<WorkspaceSidebarPage>; readonly icon: string | undefined; readonly title: string }) {
  return (
    <div
      className={styles.row}
      data-leaving=""
      aria-hidden="true"
      inert
      style={{ paddingInlineStart: TREE_ROW_START_PX + row.depth * TREE_INDENT_PX }}
      data-testid="workspace-tree-leaving"
    >
      <span className={styles.lead}>
        <span className={styles.icon}>
          {icon ? <PageIconGlyph token={icon} className={styles.chosen} emojiClassName={styles.emoji} fallback={<PageMiniature page={row.page} pending artworkClassName={styles.art} className={styles.thumb} />} /> : row.page.page_variant === "meeting" ? <MeetingGlyph /> : <PageMiniature page={row.page} pending artworkClassName={styles.art} className={styles.thumb} />}
        </span>
      </span>
      <span className={styles.title}>{title}</span>
    </div>
  );
}
import type { WorkspaceSidebarPage } from "./WorkspaceSidebar";

const AUTO_OPEN_MS = 600;
const EDGE_SCROLL_PX = 40;

/** The page being dragged, known to every section's tree while the drag lasts (another section's
 * tree cannot read the drag's data until the drop). */
let sharedDragged: string | null = null;


/** What the host does for the tree (NotebookSidebar: its pages, its writes). */
export interface WorkspaceTreeHost<P extends WorkspaceSidebarPage> {
  readonly notebookId: string;
  /** Every page of the notebook, for drop planning and parents. */
  readonly pages: readonly P[];
  readonly closed: ReadonlySet<string>;
  readonly toggle: (pageId: string, open?: boolean) => void;
  readonly currentPageId: string | null;
  readonly open: (page: P) => void;
  /** a row dropped outside the sidebar where nothing took it: open the page there (on the canvas) */
  readonly openAt: (page: P, at: { x: number; y: number }) => void;
  readonly rename: (page: P, title: string) => void;
  readonly move: (moves: readonly PageMove[]) => void;
  /** the row's +: choose what to make inside the page (`at`: the + button, where the choice opens) */
  readonly createInside: (parent: P, at?: DOMRect) => void;
  readonly menu: (page: P, at: { x: number; y: number }) => void;
  /** Renamed (double-click) and dragged; and, unless canAdd says otherwise, offers its + */
  readonly canEdit: (page: P) => boolean;
  /** Whether the row offers its + (a visitor's file does, and the + asks for an account); unset: canEdit. */
  readonly canAdd?: (page: P) => boolean;
  /** Whether a row draws its page's paper thumbnail (asked of the server); false: its format's artwork (a visitor's
   * files, which the server does not have). Unset: true. */
  readonly thumbnails?: boolean;
  /** The icon the person chose for the page (an emoji), if any; otherwise its file-type icon. */
  readonly iconOf: (page: P) => string | undefined;
  /** A shared page's other readers (a few, and how many): avatars at the row's end until it is under
   * the pointer, when its ··· and + take their place. */
  readonly sharedWith?: (page: P) => { readonly people: readonly SharedPerson[]; readonly count: number } | null;
  /** The page whose ··· menu or + picker is open: its row keeps its actions shown while it is. */
  readonly activePageId?: string | null;
}

type DropHint = { id: string; place: DropPlace; depth: number } | null;

export function WorkspaceTree<P extends WorkspaceSidebarPage>({
  rows,
  host,
  label,
  emptyNote,
}: {
  readonly rows: readonly TreeRowModel<P>[];
  readonly host: WorkspaceTreeHost<P>;
  readonly label: string;
  readonly emptyNote?: ReactNode;
}) {
  const t = useTranslations("console-notebooks");
  const [renaming, setRenaming] = useState<string | null>(null);
  const [draft, setDraft] = useState("");
  const [hint, setHint] = useState<DropHint>(null);
  const openTimer = useRef<{ id: string; timer: number } | null>(null);
  const listRef = useRef<HTMLDivElement | null>(null);

  // A long list draws only the rows in view and a few around them (each page row is 30 px), with room
  // kept above and below: 2,000 pages scroll as 40 do. The next row up or down is always drawn, so the
  // arrow keys move through it and the focus scrolls the window along.
  const windowed = rows.length > WINDOW_FROM;
  const [range, setRange] = useState<readonly [number, number]>(() => [0, Math.min(rows.length, 48)]);
  useLayoutEffect(() => {
    if (!windowed) return undefined;
    const list = listRef.current;
    const scroller = list?.closest<HTMLElement>("[data-sidebar-scroller]");
    if (!list || !scroller) return undefined;
    let frame = 0;
    const measure = () => {
      frame = 0;
      const top = list.getBoundingClientRect().top - scroller.getBoundingClientRect().top;
      // moved in steps of WINDOW_STEP rows: a scroll re-draws the list only when it crosses a step, not
      // every frame (WebKit, 2,000 pages: each re-draw mounted and unmounted rows' thumbnail watchers)
      const seen = Math.floor(-top / ROW_PX);
      const first = Math.max(0, Math.floor(seen / WINDOW_STEP) * WINDOW_STEP - OVERSCAN);
      const shown = Math.ceil((scroller.clientHeight - top) / ROW_PX);
      const last = Math.min(rows.length, Math.max(first + 1, Math.ceil(shown / WINDOW_STEP) * WINDOW_STEP + OVERSCAN));
      setRange((current) => (current[0] === first && current[1] === last ? current : [first, last]));
    };
    const later = () => {
      if (!frame) frame = window.requestAnimationFrame(measure);
    };
    measure();
    scroller.addEventListener("scroll", later, { passive: true });
    const resized = typeof ResizeObserver === "function" ? new ResizeObserver(later) : null;
    resized?.observe(scroller);
    return () => {
      scroller.removeEventListener("scroll", later);
      resized?.disconnect();
      if (frame) window.cancelAnimationFrame(frame);
    };
  }, [windowed, rows.length]);
  const [start, end] = windowed ? [Math.min(range[0], rows.length), Math.min(range[1], rows.length)] : [0, rows.length];

  // A page's thumbnail draws the page itself, laid out at its width and scaled down: a dozen at once
  // was a 2.6 s frame in WebKit (perf2000, rows revealed then scrolled). Rows show their format's
  // artwork first; once the list has been still for 150 ms the rows in view take their thumbnail two
  // at a time, one pair per idle moment; a row keeps it once it has it.
  const [thumbed, setThumbed] = useState<ReadonlySet<string>>(() => new Set());
  useEffect(() => {
    const list = listRef.current;
    const scroller = list?.closest<HTMLElement>("[data-sidebar-scroller]") ?? null;
    if (!list) return undefined;
    let settle: number | null = null;
    let idle: number | null = null;
    const idleCall = (run: () => void) =>
      typeof window.requestIdleCallback === "function" ? window.requestIdleCallback(run, { timeout: 400 }) : window.setTimeout(run, 50);
    const cancelIdle = () => {
      if (idle === null) return;
      if (typeof window.cancelIdleCallback === "function") window.cancelIdleCallback(idle);
      else window.clearTimeout(idle);
      idle = null;
    };
    const step = () => {
      idle = null;
      const view = (scroller ?? list).getBoundingClientRect();
      const waiting = Array.from(list.querySelectorAll<HTMLElement>("[data-thumb-wait]"))
        .filter((row) => {
          const box = row.getBoundingClientRect();
          return box.bottom > view.top && box.top < view.bottom;
        })
        .slice(0, 2)
        .map((row) => row.dataset.pageId ?? "");
      if (waiting.length === 0) return;
      setThumbed((current) => new Set([...current, ...waiting]));
      idle = idleCall(step);
    };
    const later = () => {
      cancelIdle();
      if (settle !== null) window.clearTimeout(settle);
      settle = window.setTimeout(() => {
        settle = null;
        idle = idleCall(step);
      }, 150);
    };
    later();
    scroller?.addEventListener("scroll", later, { passive: true });
    return () => {
      scroller?.removeEventListener("scroll", later);
      if (settle !== null) window.clearTimeout(settle);
      cancelIdle();
    };
  }, [rows, start, end]);

  // the page in front: revealed (its ancestors opened) and scrolled to
  useEffect(() => {
    const current = host.currentPageId;
    if (!current) return;
    const byId = new Map(host.pages.map((page) => [page.id, page]));
    let parent = byId.get(current)?.parent_page_id ?? null;
    let guard = 0;
    while (parent && guard < 64) {
      if (host.closed.has(parent)) host.toggle(parent, true);
      parent = byId.get(parent)?.parent_page_id ?? null;
      guard += 1;
    }
    const row = listRef.current?.querySelector<HTMLElement>(`[data-page-id="${CSS.escape(current)}"]`);
    if (row) row.scrollIntoView?.({ block: "nearest" });
    else {
      // not drawn (a long list's window): brought to by its place
      const index = rows.findIndex((entry) => entry.page.id === current);
      const list = listRef.current;
      const scroller = list?.closest<HTMLElement>("[data-sidebar-scroller]");
      if (index >= 0 && list && scroller) {
        const top = list.getBoundingClientRect().top - scroller.getBoundingClientRect().top + scroller.scrollTop;
        scroller.scrollTop = Math.max(0, top + index * ROW_PX - scroller.clientHeight / 2);
      }
    }
    // eslint-disable-next-line react-hooks/exhaustive-deps -- only when the page in front changes
  }, [host.currentPageId]);

  const startRename = (page: P) => {
    if (!host.canEdit(page)) return;
    setRenaming(page.id);
    setDraft(page.title || "");
  };
  const commit = (page: P) => {
    const next = draft.trim();
    setRenaming(null);
    if (next && next !== (page.title || "")) host.rename(page, next);
  };

  const clearOpenTimer = () => {
    if (openTimer.current) window.clearTimeout(openTimer.current.timer);
    openTimer.current = null;
  };

  const onDragOver = (event: DragEvent<HTMLDivElement>, row: TreeRowModel<P>, dragged: string | null) => {
    if (!dragged || !Array.from(event.dataTransfer.types).includes(PAGE_TREE_DRAG_MIME)) return;
    const box = event.currentTarget.getBoundingClientRect();
    const drop = treeDropTarget(host.pages, row, event.clientY - box.top, box.height, event.clientX - box.left);
    if (!planPageDrop(host.pages, dragged, drop.targetId, drop.place)) {
      if (hint) setHint(null);
      return;
    }
    event.preventDefault();
    event.stopPropagation();
    event.dataTransfer.dropEffect = "move";
    if (!hint || hint.id !== drop.targetId || hint.place !== drop.place || hint.depth !== drop.depth) {
      setHint({ id: drop.targetId, place: drop.place, depth: drop.depth });
    }
    // a closed row held under the pointer opens
    if (drop.place === "inside" && row.children > 0 && host.closed.has(row.page.id)) {
      if (openTimer.current?.id !== row.page.id) {
        clearOpenTimer();
        openTimer.current = { id: row.page.id, timer: window.setTimeout(() => host.toggle(row.page.id, true), AUTO_OPEN_MS) };
      }
    } else if (openTimer.current && openTimer.current.id !== row.page.id) {
      clearOpenTimer();
    }
    // near the scrolling list's edges, scroll
    const scroller = listRef.current?.closest<HTMLElement>("[data-sidebar-scroller]");
    if (scroller) {
      const area = scroller.getBoundingClientRect();
      if (event.clientY < area.top + EDGE_SCROLL_PX) scroller.scrollTop -= 12;
      else if (event.clientY > area.bottom - EDGE_SCROLL_PX) scroller.scrollTop += 12;
    }
  };

  const onDrop = (event: DragEvent<HTMLDivElement>, row: TreeRowModel<P>, dragged: string | null) => {
    clearOpenTimer();
    if (!dragged || !Array.from(event.dataTransfer.types).includes(PAGE_TREE_DRAG_MIME)) return;
    const box = event.currentTarget.getBoundingClientRect();
    const drop = treeDropTarget(host.pages, row, event.clientY - box.top, box.height, event.clientX - box.left);
    const moves = planPageDrop(host.pages, dragged, drop.targetId, drop.place);
    setHint(null);
    if (!moves) return;
    event.preventDefault();
    event.stopPropagation();
    if (drop.place === "inside") host.toggle(drop.targetId, true);
    host.move(moves);
  };

  const onKeyDown = (event: KeyboardEvent<HTMLDivElement>) => {
    const items = Array.from(
      (event.currentTarget.closest("[data-workspace-sidebar]") ?? event.currentTarget).querySelectorAll<HTMLElement>('[role="treeitem"]'),
    );
    const index = items.indexOf(document.activeElement as HTMLElement);
    if (index < 0) return;
    const item = items[index];
    const id = item.dataset.pageId ?? "";
    const row = rows.find((entry) => entry.page.id === id);
    const focus = (next: HTMLElement | undefined) => {
      if (!next) return;
      event.preventDefault();
      // the least scroll that shows it (WebKit's own focus scroll moved the list by half a view)
      next.focus({ preventScroll: true });
      next.scrollIntoView?.({ block: "nearest" });
    };
    switch (event.key) {
      case "ArrowDown":
        focus(items[index + 1]);
        break;
      case "ArrowUp":
        focus(items[index - 1]);
        break;
      case "ArrowRight":
        if (row && row.children > 0 && host.closed.has(id)) {
          event.preventDefault();
          host.toggle(id, true);
        } else if (row && row.children > 0) focus(items[index + 1]);
        break;
      case "ArrowLeft":
        if (row && row.children > 0 && !host.closed.has(id)) {
          event.preventDefault();
          host.toggle(id, false);
        } else if (row?.page.parent_page_id) {
          focus(items.find((entry) => entry.dataset.pageId === row.page.parent_page_id));
        }
        break;
      case "Enter":
        if (row && renaming !== id) {
          event.preventDefault();
          host.open(row.page);
        }
        break;
      case "F2":
        if (row) {
          event.preventDefault();
          startRename(row.page);
        }
        break;
      case "Escape":
        (document.activeElement as HTMLElement | null)?.blur();
        break;
      default:
    }
  };

  const draggedRef = useRef<string | null>(null);
  
  // box and the icon's menu): past CLICK_SLOP_PX of travel -- mouse, trackpad, pen or touch -- the
  // release opens nothing (the row, its arrow).
  const pressRef = useRef<{ id: string; x: number; y: number; moved: boolean } | null>(null);
  // where a row's drag is and whether anything took its drop: dragend's own dropEffect and position are not
  // to be trusted (WebKit reports "all" and an offset point for a drop nothing took), so the document's
  // dragover / drop are watched for the length of the drag
  const dragWatch = useRef<{ x: number; y: number; dropped: boolean; stop: () => void } | null>(null);
  const watchDrag = (x: number, y: number) => {
    dragWatch.current?.stop();
    const watch = { x, y, dropped: false, stop: () => undefined };
    const over = (event: globalThis.DragEvent) => {
      if (event.clientX || event.clientY) {
        watch.x = event.clientX;
        watch.y = event.clientY;
      }
    };
    const dropped = () => {
      watch.dropped = true;
    };
    document.addEventListener("dragover", over, true);
    document.addEventListener("drop", dropped, true);
    watch.stop = () => {
      document.removeEventListener("dragover", over, true);
      document.removeEventListener("drop", dropped, true);
    };
    dragWatch.current = watch;
  };
  useEffect(() => () => dragWatch.current?.stop(), []);

  
  
  const [motion, setMotion] = useState<{ rows: readonly TreeRowModel<P>[]; filled: boolean; value: RowMotion<TreeRowModel<P>> }>(
    () => ({ rows, filled: rows.length > 0, value: NO_ROW_MOTION as RowMotion<TreeRowModel<P>> }),
  );
  if (motion.rows !== rows) {
    const next = prefersReducedMotion()
      ? (NO_ROW_MOTION as RowMotion<TreeRowModel<P>>)
      : rowMotion(motion.rows, rows, rowId, { firstFill: !motion.filled });
    setMotion({ rows, filled: motion.filled || rows.length > 0, value: next.kind === "none" ? motion.value : next });
  }
  useEffect(() => {
    if (motion.value.kind === "none") return undefined;
    const settle = motion.value.kind === "appear" ? FIRST_APPEARANCE_MS + ROW_ENTER_MS : Math.max(ROW_ENTER_MS, MENU_EXIT_MS) + 20;
    const timer = window.setTimeout(() => setMotion((current) => ({ ...current, value: NO_ROW_MOTION as RowMotion<TreeRowModel<P>> })), settle);
    return () => window.clearTimeout(timer);
  }, [motion.value]);
  let drawnRows = 0;

  return (
    <div ref={listRef} role="tree" aria-label={label} className={styles.tree} onKeyDown={onKeyDown}>
      {rows.length === 0 ? emptyNote : null}
      {start > 0 ? <div style={{ height: start * ROW_PX }} aria-hidden="true" /> : null}
      {withLeaving(rows.slice(start, end), motion.value.leaving, rowId, { atStart: start === 0 }).map(({ row, leaving }) => {
        if (leaving) return <LeavingRow key={`leaving-${row.page.id}`} row={row} icon={host.iconOf(row.page)} title={row.page.title || t("common.untitled")} />;
        const index = start + drawnRows++;
        const entering = motion.value.entering.get(row.page.id);
        const { page, depth, children } = row;
        const expanded = children > 0 ? !host.closed.has(page.id) : undefined;
        const current = host.currentPageId === page.id;
        const drop = hint && hint.id === page.id ? hint : null;
        const title = page.title || t("common.untitled");
        const menuAt = (event: MouseEvent) => {
          event.preventDefault();
          event.stopPropagation();
          host.menu(page, { x: event.clientX, y: event.clientY });
        };
        return (
          <div
            key={page.id}
            role="treeitem"
            aria-level={depth + 1}
            aria-setsize={rows.length}
            aria-posinset={index + 1}
            aria-expanded={expanded}
            aria-selected={current}
            aria-current={current ? "page" : undefined}
            tabIndex={current || (index === 0 && !rows.some((entry) => entry.page.id === host.currentPageId)) ? 0 : -1}
            className={styles.row}
            data-page-id={page.id}
            data-current={current || undefined}
            data-pending={page.pending || undefined}
            data-drop={drop?.place}
            data-menu-open={host.activePageId === page.id || undefined}
            data-thumb-wait={thumbed.has(page.id) ? undefined : ""}
            data-snap="p"
            data-page-type={page.page_type || "document"}
            data-page-variant={page.page_variant || undefined}
            style={{
              paddingInlineStart: TREE_ROW_START_PX + depth * TREE_INDENT_PX,
              ["--drop-indent" as string]: `${TREE_ROW_START_PX + (drop?.depth ?? depth) * TREE_INDENT_PX}px`,
              ...(entering ? { animationDelay: `${entering}ms` } : null),
            }}
            data-enter={entering === undefined ? undefined : motion.value.kind}
            draggable={host.canEdit(page) && renaming !== page.id}
            onPointerDown={(event) => {
              pressRef.current = event.isPrimary === false ? null : { id: page.id, x: event.clientX, y: event.clientY, moved: false };
            }}
            onPointerMove={(event) => {
              const press = pressRef.current;
              if (press && !press.moved && press.id === page.id && Math.hypot(event.clientX - press.x, event.clientY - press.y) >= CLICK_SLOP_PX) {
                press.moved = true;
              }
            }}
            onClickCapture={(event) => {
              const press = pressRef.current;
              pressRef.current = null;
              if (press?.moved) {
                event.preventDefault();
                event.stopPropagation();
              }
            }}
            onDragStart={(event) => {
              if (pressRef.current) pressRef.current.moved = true;
              draggedRef.current = page.id;
              noteDraggedPage(page.id);
              event.dataTransfer.effectAllowed = "copyMove";
              event.dataTransfer.setData(PAGE_TREE_DRAG_MIME, page.id);
              watchDrag(event.clientX, event.clientY);
              writeObjectTransfer(event.dataTransfer, objectTransferPayload(pageAddress(host.notebookId, page.id), { title, kind: "page" }));
            }}
            onDragEnd={(event) => {
              draggedRef.current = null;
              noteDraggedPage(null);
              setHint(null);
              clearOpenTimer();
              const watch = dragWatch.current;
              dragWatch.current = null;
              watch?.stop();
              // taken by something (a document inserts a reference, a window offers link / mirror /
              // co-edit, a section moves it): done
              if (!watch || watch.dropped) return;
              const panel = event.currentTarget.closest(".notebook-side-panel")?.getBoundingClientRect();
              const { x, y } = watch;
              if (panel && x >= panel.left && x <= panel.right && y >= panel.top && y <= panel.bottom) return;
              host.openAt(page, { x, y });
            }}
            onDragOver={(event) => onDragOver(event, row, draggedRef.current ?? readDragged(event))}
            onDragLeave={(event) => {
              if (event.currentTarget.contains(event.relatedTarget as Node | null)) return;
              if (hint?.id === page.id) setHint(null);
            }}
            onDrop={(event) => onDrop(event, row, draggedRef.current ?? readDragged(event))}
            onClick={() => renaming !== page.id && host.open(page)}
            onDoubleClick={(event) => {
              event.preventDefault();
              startRename(page);
            }}
            onContextMenu={menuAt}
            data-testid="workspace-tree-row"
          >
            {/* the page's paper thumbnail (or its emoji); under the pointer, a page with children
                shows its expand arrow as a small chip over it */}
            <span className={styles.lead} data-has-children={children > 0 || undefined}>
              <span className={styles.icon} data-testid="workspace-tree-icon">
                {(() => {
                  const icon = host.iconOf(page);
                  // a chosen icon (one of MR's pictures, an uploaded one, an older emoji) in the miniature's place
                  return icon ? (
                    <PageIconGlyph
                      token={icon}
                      className={styles.chosen}
                      emojiClassName={styles.emoji}
                      fallback={<PageMiniature page={page} pending={page.pending || !thumbed.has(page.id) || host.thumbnails === false} artworkClassName={styles.art} className={styles.thumb} />}
                    />
                  ) : page.page_variant === "meeting" ? (
                    <MeetingGlyph />
                  ) : (
                    // the rail's paper miniature with the format badge (its cache and queue: drawn
                    // only on screen); the rail's placeholder artwork until there is one -- and until
                    // the row's turn (above)
                    <PageMiniature page={page} pending={page.pending || !thumbed.has(page.id) || host.thumbnails === false} artworkClassName={styles.art} className={styles.thumb} />
                  );
                })()}
              </span>
              {children > 0 ? (
                <button
                  type="button"
                  tabIndex={-1}
                  className={styles.toggle}
                  aria-label={t(expanded ? "mrnoteWorkspace.heading.collapse" : "mrnoteWorkspace.heading.expand")}
                  onClick={(event) => {
                    event.stopPropagation();
                    host.toggle(page.id);
                  }}
                  data-testid="workspace-tree-toggle"
                >
                  <DisclosureChevron open={Boolean(expanded)} size={16} />
                </button>
              ) : null}
            </span>
            {renaming === page.id ? (
              <input
                className={styles.rename}
                value={draft}
                autoFocus
                maxLength={500}
                aria-label={t("mrnoteWorkspace.workspace.tree.rename")}
                onChange={(event) => setDraft(event.target.value)}
                onClick={(event) => event.stopPropagation()}
                onKeyDown={(event) => {
                  event.stopPropagation();
                  if (event.key === "Enter") commit(page);
                  else if (event.key === "Escape") setRenaming(null);
                }}
                onBlur={() => commit(page)}
                data-testid="workspace-tree-rename"
              />
            ) : (
              <span className={styles.title} data-snap-text="">
                {title}
              </span>
            )}
            {(() => {
              const readers = page.pending ? null : host.sharedWith?.(page) ?? null;
              const actions = page.pending ? null : (
              <span className={styles.actions}>
                <button
                  type="button"
                  tabIndex={-1}
                  className={styles.action}
                  aria-label={t("mrnoteWorkspace.workspace.tree.more", { title })}
                  title={t("mrnoteWorkspace.workspace.tree.moreShort")}
                  aria-haspopup="menu"
                  aria-expanded={host.activePageId === page.id}
                  onClick={menuAt}
                  data-testid="workspace-tree-more"
                >
                  <MoreHorizontal size={14} aria-hidden="true" />
                </button>
                {(host.canAdd ?? host.canEdit)(page) ? (
                  <button
                    type="button"
                    tabIndex={-1}
                    className={styles.action}
                    aria-label={t("mrnoteWorkspace.workspace.tree.addInside", { title })}
                    title={t("mrnoteWorkspace.workspace.tree.addInsideShort")}
                    onClick={(event) => {
                      event.stopPropagation();
                      host.createInside(page, event.currentTarget.getBoundingClientRect());
                    }}
                    data-testid="workspace-tree-add"
                  >
                    <Plus size={14} aria-hidden="true" />
                  </button>
                ) : null}
              </span>
              );
              if (!readers || readers.count === 0) return actions;
              const more = readers.count - readers.people.length;
              return (
                <span className={styles.trail}>
                  <span
                    className={styles.readers}
                    aria-label={t("mrnoteWorkspace.workspace.tree.sharedWith", { count: String(readers.count) })}
                    title={readers.people.map((person) => person.name).join(", ")}
                    data-testid="workspace-tree-readers"
                  >
                    {readers.people.map((person, at) => (
                      <UserAvatar
                        key={at}
                        size={18}
                        name={person.name || "?"}
                        accentColor={person.accent_color ?? null}
                        avatar={avatarFromWire(person)}
                        className={styles.reader}
                      />
                    ))}
                    {more > 0 ? <span className={styles.readersMore}>+{more}</span> : null}
                  </span>
                  {actions}
                </span>
              );
            })()}
          </div>
        );
      })}
      {end < rows.length ? <div style={{ height: (rows.length - end) * ROW_PX }} aria-hidden="true" /> : null}
    </div>
  );
}

/** The dragged page's id when the drag began in another tree (another section). */
function readDragged(event: DragEvent): string | null {
  // the id is only readable on drop; during the drag a section's own tree knows it (draggedRef)
  try {
    return event.dataTransfer.getData(PAGE_TREE_DRAG_MIME) || sharedDragged;
  } catch {
    return sharedDragged;
  }
}

export type { TreeRowModel };

export function noteDraggedPage(id: string | null): void {
  sharedDragged = id;
}
