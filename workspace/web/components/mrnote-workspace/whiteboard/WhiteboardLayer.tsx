"use client";









/*!
 * MR Office - https://mroffice.ai
 * Copyright (C) 2026 MRNote. SPDX-License-Identifier: AGPL-3.0-only
 * Licensed under the GNU AGPL v3 with the additional terms in NOTICE.md.
 */
import dynamic from "next/dynamic";
import { memo, useCallback, useEffect, useLayoutEffect, useMemo, useRef, useState, useSyncExternalStore, type ComponentType, type CSSProperties, type SVGProps } from "react";
import { createPortal, flushSync } from "react-dom";
import { useTranslations } from "next-intl";

import { beginCanvasGesture, canvasGestureActive, onCanvasGestureEnd } from "@/lib/canvas-gesture";
import { canvasPerfLegacy } from "@/components/notebook/canvas-scroll-store";
import { realtimeDown } from "@/lib/realtime-gate";
import { canvasImageHost, canvasImageUrl, fetchBoardElements, writeBoardOps } from "@/lib/mrnote-workspace/whiteboard/client";
import {
  BOARD_INSERT_EVENT,
  boardShown,
  boardToolState,
  canvasDockPresent,
  closeCanvasDockPanels,
  subscribeCanvasDock,
  newConnectorStyle,
  provideBoardBounds,
  setBoardOccupied,
  setBoardTool,
  setWhiteboardToolsOpen,
  subscribeBoardCreates,
  subscribeBoardShown,
  subscribeBoardTool,
  subscribePlacements,
  subscribeWhiteboardTools,
  subscribeSubpages,
  takeBoardCreates,
  takeSubpages,
  takePlacements,
  whiteboardToolsOpen,
  type BoardTool,
  type PendingPlacement,
  type SmartArtTextNode, provideWordArtApplier, provideBoardTypingTarget, canvasDockPanelOpen, subscribeCanvasDockPanel,
  canvasWindowOps,
  announceBoardFrames,
  canvasFrameTourOn,
  subscribeCanvasFrameTour,
  provideBoardFrames,
  pageLinesShown,
  subscribePageLinesShown,
  subscribeTabsArrange,
  takeTabsArrange,
  type TabsArrangeRequest } from "@/lib/mrnote-workspace/whiteboard/events";
import {
  FOLDERS_CHANGED_EVENT,
  collapsedFolderFrames,
  fetchFolderCatalogue,
  folderFrameMap,
  folderFramesVersion,
  folderHue,
  folderOfFrame,
  setFolderFrameCollapsed,
  setFolderFrames,
  setTabCardPages,
  subscribeFolderFrames,
  tabCardPages,
  FOLDER_CARD_SIZE,
  type FolderCatalogue,
} from "@/lib/mrnote-workspace/whiteboard/folder-frames";
import { pageTreeEdges } from "@/lib/mrnote-workspace/whiteboard/page-tree-edges";
import { FolderArtwork } from "@/components/notebook/FolderArtwork";
import { resolveObject } from "@/lib/workspace-objects/resolve";
import { newItemScale } from "@/lib/mrnote-workspace/whiteboard/new-item-scale";
import { parseObjectAddress } from "@/lib/workspace-objects/address";
import {
  docFromText,
  newElementId,
  newShapeData,
  STICKY_COLORS,
  textFromDoc,
  type BoardElement,
  type BoardOp,
  type BoardShapeType,
  type XYWH,
} from "@/lib/mrnote-workspace/whiteboard/model";
import { BoardRoom } from "@/lib/mrnote-workspace/whiteboard/board-room";
import { BoardStore } from "@/lib/mrnote-workspace/whiteboard/store";
import { currentBoardEdges, publishBoardEdges, useBoardEdges, type BoardEdge, type BoardEdgeEnd } from "@/lib/mrnote-workspace/whiteboard/board-edges";
import { PointerContextMenu } from "@/components/ui/PointerContextMenu";
import { OfficePictureStyleGraphic } from "@/components/office-ribbon/OfficePictureStyleGraphic";
import { textBoxPaint, wordArtStylePatch, type TextBoxPatch } from "@/lib/mrnote-workspace/whiteboard/text-format";
import type { ShapePatch } from "@/lib/mrnote-workspace/whiteboard/shape-format";
import { SMARTART_INDENT_EVENT, smartArtItemPaints, smartArtPaint } from "@/lib/mrnote-workspace/whiteboard/smartart-format";
import type { SmartArtStyleId } from "@/lib/office-smartart/styles-model";
import { cropToRatio, pictureEffectCss, pictureFormat, pictureOutline, uncropped, type PictureCrop } from "@/lib/mrnote-workspace/whiteboard/image-format";
import { BoardCropOverlay, boxForCrop } from "./BoardCropOverlay";
import { inkForReading, inkReadOps, inkRestyled, inkToShapeOps } from "@/lib/mrnote-workspace/whiteboard/ink-convert";
import { alignOps, rotateOps, type AlignAction, type RotateAction, type ZOrderAction } from "@/lib/mrnote-workspace/whiteboard/arrange";
import { OfficeSmartArtSeedPreview } from "@/components/office-ribbon/OfficeSmartArtSeedPreview";
import { flattenSmartArt, smartArtNodesFromOutline, smartArtOutline } from "@/lib/mrnote-workspace/whiteboard/smartart-text";
import { useMenuPresence } from "@/lib/use-menu-presence";
import { canvasPointerTool } from "@/lib/canvas-pointer-tool";
import { CANVAS_CHROME, CANVAS_INK_HOLES, CANVAS_WINDOW, WINDOW_RESIZE_HANDLE_CLASS } from "@/lib/mrnote-workspace/whiteboard/chrome";
import { freeSpot, isPlacementDrag, placementBox, type PlacementBox, type PlacementPoint } from "@/lib/mrnote-workspace/whiteboard/placement";
import { lassoPicks, type LassoPoint } from "@/lib/mrnote-workspace/whiteboard/lasso";
import { boardOwnsKey, deletionOps, focusKeepsBoardKeys, pressTakesBoardKeys } from "@/lib/mrnote-workspace/whiteboard/deletion";
import { LiveGeometry } from "@/lib/mrnote-workspace/whiteboard/live-geometry";
import { connectorGeometry, marqueeTakes, type ConnectorAnchor, type ConnectorGeometry, nearby, snap, toRect, unionRect } from "@/lib/mrnote-workspace/whiteboard/geometry";
import { endPosition, sideAnchors, sideToward, snapAngle, snapConnectorEnd, snapHeldEnd, type HeldEndHit, type SnapHit, type SnapTarget } from "@/lib/mrnote-workspace/whiteboard/connector-snap";
import type { CanvasRect } from "@/lib/canvas-connections";
import { keyBetween } from "@/lib/mrnote-workspace/whiteboard/z-key";

import { BoardCard, CARD_DEFAULT_WIDTH, CARD_MAX_SIDE, cardBoxes } from "./BoardCard";
import { CanvasSidePanelSaveHint } from "./CanvasSidePanelSaveHint";
import { CANVAS_PICKER_HOST_PAGE, CanvasSnapshotPortals } from "./CanvasSnapshotPortals";
import { INK_HIT_REACH_PX, InkArt, InkSurface } from "./BoardInk";
import { BoardToolbar } from "./BoardToolbar";
import { CONNECTOR_COLORS, CONNECTOR_ENDS, ConnectorBar, type ConnectorLook } from "./ConnectorBar";
import { BoardPins } from "./BoardEdgeEnds";
import { toast } from "@/hooks/use-toast";
import { ToastAction } from "@/components/ui/toast";
import { BoardShapeArt, shapePreviewElement } from "./BoardShapeArt";
import { blockFontPx, blockRuns, blockShapeData, blockWordsPatch, blockWritingLook, isTextBlock, boardLegacyView, boardPptObjects, canvasEquationCommands, canvasEquationState, drawnAs, isEquationBox, isShapeBlock, shapeView, subscribeCanvasEquationState, withoutWords, boardSmartArtUpgrade, hiddenInLegacyView, boardPictureUpgrade, boardConnectorUpgrade } from "@/lib/mrnote-workspace/whiteboard/ppt/block-element";
import { deckMade, eachAtOnce, equationsToRead, readUpgradeEquations, smartArtsToUpgrade, smartArtUpgradeArgs, smartArtUpgradeOps, upgradeOps } from "@/lib/mrnote-workspace/whiteboard/ppt/upgrade";
import { EMU_PER_PX, type CanvasView } from "@/lib/mrnote-workspace/whiteboard/ppt/canvas-deck-host";
import {
  deckSmartArtOf,
  isSmartArtFrameElement,
  isSmartArtLabel,
  scaledMemberBox,
  smartArtFitFloor,
  smartArtFitKey,
  smartArtFrameRepairOps,
  smartArtMembers,
  smartArtScaledOps,
  smartArtSlideBlocks,
} from "@/lib/mrnote-workspace/whiteboard/ppt/smartart";
import { resizeKeepsAspect } from "@/lib/office-resize-aspect";
import { blockPictureData, iconAsShapesOps, iconColor, isIconBlock, isPictureBlock, pictureView } from "@/lib/mrnote-workspace/whiteboard/ppt/picture";
import { blockConnectorData, connectorBox, connectorLineEnds, connectorLineEndsData, connectorView, isConnectorBlock, lineTypeOfShapeKind, shapeKindOfLine, isWire, wireOf, wireOnWindow, type ConnectorEnds } from "@/lib/mrnote-workspace/whiteboard/ppt/canvas-connectors";
import { applyDeckSmartArtPatch, convertDeckSmartArt, convertToDeckSmartArt, deckSmartArtOutline, deleteDeckSmartArtShapes, insertDeckSmartArt, resizeDeckSmartArt, smartArtRibbonView } from "@/lib/mrnote-workspace/whiteboard/ppt/smartart-commands";
import type { PresentationBlock, PresentationImageBlock, PresentationShapeBlock } from "@/components/console/editor/native-document/documentCommands";
import { normalizeShapeKind } from "@/lib/presentation-shapes";
import { regroupRecordFor, rememberUngroup, type RegroupRecord } from "@/lib/presentation-regroup";
import { fetchPresentationEquationText } from "@/lib/presentation/equation-text-client";
import { PageCards, markGrowing, shrinkCards, type PageInfo } from "./PageCards";
import { PAGE_CARD_SIZE, PageMapStore, SharedPageMap, isPageCardElement, layoutChildTree, type PageTreeNode } from "@/lib/mrnote-workspace/whiteboard/page-map";
import { childPageCount, publishedPages, subscribePageChildren } from "@/lib/mrnote-workspace/workspace/page-children";
import { WINDOWS_RESTACK_EVENT, useWindowManagerActions, useWindowManagerSemanticStateOptional, windowSizeForContent } from "@/components/notebook/WindowManager";
import { overWindow, selectionStackTokens, stackMove, stacksWithWindows, type StackAction, type StackToken, type StackWindow } from "@/lib/mrnote-workspace/whiteboard/unified-z";
import { BoardSelectionPane } from "./BoardSelectionPane";
import { BoardRichText, boardRichTextEditor, boardRichTextSelection, subscribeBoardRichText } from "./BoardRichText";
import { blockWritingBox, blockWritingBoxVersion, subscribeBlockWritingBox } from "@/lib/mrnote-workspace/whiteboard/ppt/writing-box";
import { formatRuns, runCss, runsData, runsOf, type TextRun } from "@/lib/mrnote-workspace/whiteboard/text-runs";
import { textFromRuns } from "@/lib/presentation-runs";
import { notebookSDK, type PageType } from "@/lib/notebook-sdk";
import { dispatchNotebookPagesChanged } from "@/lib/notebook-events";
import { useBoardInkPen } from "@/lib/mrnote-workspace/whiteboard/pens";
import { attachBoardStore, moveGlide, incomingDelay, settleIncoming, subscribeIncoming } from "@/lib/mrnote-workspace/whiteboard/external";
import { PortalLayerProvider } from "@/components/ui/portal-host";
import { usePenEscape } from "./usePenEscape";
import { BoardDrawRibbon, boardDrawRibbonShown } from "./BoardDrawRibbon";
import { useTitlebarMenuItems } from "@/components/notebook/WindowTitlebarMenu";
import styles from "./whiteboard.module.css";

import { announceBoardOutline, provideBoardOutline, showCanvasWorldRect } from "@/lib/mrnote-workspace/whiteboard/events";
import { boardOutlineOf } from "@/lib/mrnote-workspace/canvas-board-outline";

/** The root's width in world units: its drawn width over this is the canvas zoom. */
const MEASURE = 1000;
/** Reading the board by revision: often while the room is not there, rarely while it is. */
const SYNC_MS = 3000;
const SYNC_LIVE_MS = 15000;
/** The longest wait between reads while no socket of the page can open. */
const SYNC_DOWN_MAX_MS = 30000;
const STICKY_SIZE: XYWH = [0, 0, 200, 200];
const TEXT_SIZE: XYWH = [0, 0, 300, 56];
const ICON_SIZE: XYWH = [0, 0, 64, 64];
const SMARTART_SIZE: XYWH = [0, 0, 480, 300];
const EQUATION_SIZE: XYWH = [0, 0, 280, 80];
/** A picture's first size: its own, no wider than 480 nor taller than 360 (world units). */




function visibleBoardRect(frame: { left: number; top: number; scale: number }): { x: number; y: number; width: number; height: number } | null {
  if (typeof document === "undefined" || !(frame.scale > 0)) return null;
  const viewport = document.querySelector<HTMLElement>("[data-testid='notebook-canvas-viewport']");
  if (!viewport) return null;
  const view = viewport.getBoundingClientRect();
  const dock = document.querySelector<HTMLElement>("[data-testid='canvas-dock']");
  const covered = dock ? Number.parseFloat(getComputedStyle(dock).getPropertyValue("--canvas-dock-covered-left")) || 0 : 0;
  const bar = document.querySelector<HTMLElement>("[data-testid='canvas-topbar']")?.getBoundingClientRect();
  const dockBox = dock?.getBoundingClientRect();
  const margin = 12;
  const left = view.left + covered + margin;
  const top = (bar && bar.height > 0 ? Math.max(view.top, bar.bottom) : view.top) + margin;
  const right = view.right - margin;
  const bottom = (dockBox && dockBox.height > 0 ? Math.min(view.bottom, dockBox.top) : view.bottom) - margin;
  if (right - left < 40 || bottom - top < 40) return null;
  return { x: (left - frame.left) / frame.scale, y: (top - frame.top) / frame.scale, width: (right - left) / frame.scale, height: (bottom - top) / frame.scale };
}

function pictureSize(natural?: { w: number; h: number }): XYWH {
  if (!natural) return [0, 0, 320, 220];
  const scale = Math.min(1, 480 / natural.w, 360 / natural.h);
  return [0, 0, Math.max(24, Math.round(natural.w * scale)), Math.max(24, Math.round(natural.h * scale))];
}
type ResizeCorner = "nw" | "ne" | "sw" | "se" | "n" | "e" | "s" | "w";
type GrowSide = "right" | "down" | "left" | "up";
const GROW_SIDES: readonly GrowSide[] = ["right", "down", "left", "up"];
/** How far inside a card a pin end is stuck (world units). */
const PIN_INSET = 14;
const GROW_ANCHOR: Record<GrowSide, ConnectorAnchor> = { right: "e", down: "s", left: "w", up: "n" };
const ANCHOR_SIDES: readonly ConnectorAnchor[] = ["n", "e", "s", "w"];
/** What a line can join (not a line, a drawing or a group). */
const CONNECTABLE_KINDS: ReadonlySet<string> = new Set(["sticky", "shape", "text", "smartart", "icon", "equation", "image", "card", "frame", "block"]);
/** What a + copies beside itself (a card is an object's, a frame holds others: not copied by a +). */
const QUICK_CONNECT_KINDS: ReadonlySet<string> = new Set(["sticky", "shape", "text", "smartart", "icon", "equation", "image", "block"]);
const RESIZE_CORNERS: readonly ResizeCorner[] = ["nw", "ne", "sw", "se"];
/** An icon's side handles (PowerPoint's: an icon is an SVG picture -- a side handle stretches it on its own axis). */
const RESIZE_EDGES: readonly ResizeCorner[] = ["n", "e", "s", "w"];






function keepsRatioAtCorners(element: BoardElement): boolean {
  return element.kind === "icon" || isIconBlock(element);
}
const SHAPE_SIZE: XYWH = [0, 0, 160, 110];
const MIN_SIZE = 24;
/** A card's title bar (objectGraph.css: 30 px and its border). */
const CARD_HEAD = 31;

function useToolsOpen(): boolean {
  return useSyncExternalStore(subscribeWhiteboardTools, whiteboardToolsOpen, () => false);
}

export default function WhiteboardLayer({ notebookId }: { notebookId: string }) {
  const t = useTranslations("console-notebooks");
  const store = useMemo(
    () =>
      new BoardStore(notebookId, {
        fetch: (since) => fetchBoardElements(notebookId, since),
        write: (ops, mutationId) => writeBoardOps(notebookId, ops, mutationId),
      }),
    [notebookId],
  );
  // the outside's doors to this board's undo (CONTRACTS 18.5b registerExternalUndo)
  useEffect(() => attachBoardStore(notebookId, store), [notebookId, store]);
  const order = useSyncExternalStore(
    useCallback((listener: () => void) => store.subscribe(listener), [store]),
    () => store.order(),
    () => [],
  );
  
  const semanticWindows = useWindowManagerSemanticStateOptional()?.windows;
  const stackWindows = useMemo<StackWindow[]>(
    () => (semanticWindows ?? []).filter((window) => !window.minimized).map((window) => ({ id: window.id, zIndex: window.zIndex })),
    [semanticWindows],
  );
  const stackWindowsRef = useRef(stackWindows);
  const windowTitles = useMemo(() => new Map((semanticWindows ?? []).map((window) => [window.id, window.title] as const)), [semanticWindows]);
  // A window brought to the front (a click in it, an open) is Bring to Front in the one order: the things that stood
  // over it stay where they were, under it now (their window becomes the one that stood under it). Quiet: no step of
  // the undo, it is the click's.
  useEffect(() => {
    const before = stackWindowsRef.current;
    stackWindowsRef.current = stackWindows;
    if (!store.editable || !before.length || !stackWindows.length) return;
    const top = (list: readonly StackWindow[]) => list.reduce<StackWindow | null>((best, each) => (!best || each.zIndex > best.zIndex ? each : best), null);
    const now = top(stackWindows);
    const was = top(before);
    if (!now || now.id === was?.id || !before.some((each) => each.id === now.id)) return;
    const over = store.order().filter((id) => store.get(id)?.data.over_window === now.id);
    if (!over.length) return;
    const moved = stackMove(store, before, [{ kind: "window", id: now.id }], "bringToFront");
    if (moved.ops.length) store.performQuiet(moved.ops);
  }, [stackWindows, store]);
  /** WindowCanvas's layer after the windows (in the same world), where things over a window are drawn. */
  const [aboveHost, setAboveHost] = useState<HTMLElement | null>(null);
  useLayoutEffect(() => {
    const host = rootRef.current?.closest(".wm-canvas-world")?.querySelector<HTMLElement>(":scope > [data-board-above]") ?? null;
    setAboveHost((now) => (now === host ? now : host));
  });
  /** A thing's drawn node: in this layer, or over a window in the layer after the windows. */
  const aboveHostRef = useRef<HTMLElement | null>(null);
  aboveHostRef.current = aboveHost;
  const boardNode = useCallback(
    (id: string) =>
      rootRef.current?.querySelector<HTMLElement>(`[data-board-id="${id}"]`) ??
      aboveHostRef.current?.querySelector<HTMLElement>(`[data-board-id="${id}"]`) ??
      null,
    [],
  );
  /** What frames being moved carry: the frames wholly inside them, and the pages they hold (theirs and those frames'). */
  const carriedByFrames = useCallback(
    (elements: readonly BoardElement[]): { frames: BoardElement[]; pages: Set<string> } => {
      const frames = elements.filter((element) => element.kind === "frame");
      const pages = new Set<string>();
      const inner: BoardElement[] = [];
      if (!frames.length) return { frames: inner, pages };
      const taken = new Set(elements.map((element) => element.id));
      const inside = (outer: XYWH, box: XYWH) => box[0] >= outer[0] && box[1] >= outer[1] && box[0] + box[2] <= outer[0] + outer[2] && box[1] + box[3] <= outer[1] + outer[3];
      for (const id of store.order()) {
        const element = store.get(id);
        if (!element || element.kind !== "frame" || taken.has(id)) continue;
        if (frames.some((each) => inside(each.xywh, element.xywh))) inner.push(element);
      }
      for (const each of [...frames, ...inner]) {
        const members = Array.isArray(each.data.members) ? (each.data.members as { page_id?: unknown }[]) : [];
        for (const member of members) if (typeof member?.page_id === "string") pages.add(member.page_id);
      }
      return { frames: inner, pages };
    },
    [store],
  );
  /** The windows' new stacking (from the back), for the window manager. */
  const restackWindows = useCallback((ids: string[] | null) => {
    if (ids) window.dispatchEvent(new CustomEvent(WINDOWS_RESTACK_EVENT, { detail: { ids } }));
  }, []);
  const toolsOpen = useToolsOpen();
  const rootRef = useRef<HTMLDivElement | null>(null);
  const movingRef = useRef<ReadonlySet<string>>(new Set());
  const guidesRef = useRef<HTMLDivElement | null>(null);
  // (the room reads the layer's root and the ids moving here when frames come, never while rendering)
  const [room] = useState(() => new BoardRoom(store, { root: rootRef, moving: movingRef }));
  const [selection, setSelection] = useState<ReadonlySet<string>>(() => new Set());
  /** A connector's words being written (a double click on the line): where they stand. */
  const [labelEditing, setLabelEditing] = useState<{ id: string; at: { x: number; y: number } } | null>(null);
  // The tool is the page's (the canvas's dock and this layer's keys choose it: events.ts).
  const toolState = useSyncExternalStore(subscribeBoardTool, boardToolState, boardToolState);
  // the dock's View menu may hide the board's elements (this device's choice)
  const shown = useSyncExternalStore(subscribeBoardShown, boardShown, () => true);
  const chosenTool = toolState.tool;
  const setTool = useCallback((next: BoardTool) => setBoardTool({ tool: next }), []);
  // the tools closed: back to selecting (no armed tool waits for the next open)
  const tool: BoardTool = toolsOpen ? chosenTool : "select";
  const shapeType = toolState.shapeType as BoardShapeType;
  
  const inkPen = useBoardInkPen(toolState.penId);
  const setShapeType = useCallback((type: BoardShapeType) => setBoardTool({ shapeType: type }), []);
  const [editing, setEditing] = useState<string | null>(null);
  /** One shape of a selected SmartArt (PowerPoint: a click selects the graphic, the next one a shape in it). */
  const [smartArtNode, setSmartArtNode] = useState<{ id: string; item: number } | null>(null);
  if (smartArtNode && !(selection.size === 1 && selection.has(smartArtNode.id))) setSmartArtNode(null);
  /** The picture being cropped (Picture Format > Crop), if any. */
  const [cropping, setCropping] = useState<string | null>(null);
  const cropDraftRef = useRef<PictureCrop | null>(null);
  if (cropping && !(selection.size === 1 && selection.has(cropping))) setCropping(null);
  const commitCrop = useCallback(
    (id: string, crop: PictureCrop | null) => {
      setCropping(null);
      const stored = store.get(id);
      if (!stored || !store.editable) return;
      // (a deck picture is cropped as the canvas picture it reads as, the crop written as its block's: P3)
      const element = isPictureBlock(stored) ? pictureView(stored) : stored;
      const now = pictureFormat(element).crop;
      if (JSON.stringify(now ?? null) === JSON.stringify(crop)) return;
      store.perform([{ op: "patch", id, set: { xywh: boxForCrop(element, crop ?? { x: 0, y: 0, w: 1, h: 1 }), data: pictureData(stored, { crop }) } }]);
    },
    [store],
  );
  /** The element whose Alt Text pane is open (the context ribbon's Accessibility), if any. */
  const [altTextId, setAltTextId] = useState<string | null>(null);
  /** The deck SmartArt whose Text Pane is open (its group's id), if any. */
  const [deckPane, setDeckPane] = useState<string | null>(null);
  const [, setVersion] = useState(0);

  // ---- the server's board: read now, then while the page is in front; the room in between --
  useEffect(() => {
    let live = true;
    let last = 0;
    void store.sync(true).then(() => {
      if (!live) return;
      setVersion((value) => value + 1);
      // the board's things become the deck's own objects (CANVAS-PPT-PORT P0), behind the switch
      void upgradeBoard(store, () => live);
    });
    room.start();
    // While the room cannot open at all (every socket of the page failing,
    // lib/realtime-gate), the read by revision backs off to 30 s instead of
    // every 3 s for as long as the page is open; a return to the page or the
    // network reads at once and starts the ladder again.
    let quiet = 0;
    const again = (force = false) => {
      if (document.visibilityState !== "visible") return;
      const now = Date.now();
      if (force || room.status === "live" || !realtimeDown()) quiet = 0;
      const wait = room.status === "live" ? SYNC_LIVE_MS : Math.min(SYNC_DOWN_MAX_MS, SYNC_MS * 2 ** quiet);
      if (!force && now - last < wait - 50) return;
      last = now;
      if (!force && room.status !== "live" && realtimeDown()) quiet = Math.min(quiet + 1, 4);
      void store.sync();
    };
    const timer = window.setInterval(() => again(), SYNC_MS);
    const now = () => again(true);
    window.addEventListener("focus", now);
    window.addEventListener("online", now);
    document.addEventListener("visibilitychange", now);
    return () => {
      live = false;
      room.stop();
      window.clearInterval(timer);
      window.removeEventListener("focus", now);
      window.removeEventListener("online", now);
      document.removeEventListener("visibilitychange", now);
    };
  }, [room, store]);

  // a selection names live elements only
  useEffect(
    () =>
      store.subscribe(() =>
        setSelection((now) => {
          const kept = [...now].filter((id) => store.get(id));
          return kept.length === now.size ? now : new Set(kept);
        }),
      ),
    [store],
  );

  // ---- coordinates -------------------------------------------------------------------------
  const frame = useCallback(() => {
    const rect = rootRef.current?.getBoundingClientRect();
    const scale = rect && rect.width > 0 ? rect.width / MEASURE : 1;
    return { left: rect?.left ?? 0, top: rect?.top ?? 0, scale };
  }, []);
  const toWorld = useCallback(
    (clientX: number, clientY: number) => {
      const { left, top, scale } = frame();
      return { x: (clientX - left) / scale, y: (clientY - top) / scale };
    },
    [frame],
  );

  /** The part of the canvas in view (world px): the slide the deck's editing works on (CANVAS-PPT-PORT P1). */
  const canvasView = useCallback(() => {
    const view = document.querySelector<HTMLElement>("[data-testid='notebook-canvas-viewport']")?.getBoundingClientRect();
    const { left, top, scale } = frame();
    if (!view || !view.width) return { x: 0, y: 0, width: 1280, height: 720 };
    return { x: (view.left - left) / scale, y: (view.top - top) / scale, width: view.width / scale, height: view.height / scale };
  }, [frame]);

  const topKey = useCallback(() => {
    const ids = store.order();
    const last = ids.length ? store.get(ids[ids.length - 1] as string)?.z ?? null : null;
    return keyBetween(last, null);
  }, [store]);

  // ---- creating ----------------------------------------------------------------------------
  /** The sticky note just made (its first text is one step of the undo with its making). */
  const madeRef = useRef<string | null>(null);
  // the words of a failed insert (kept out of the creating callbacks: a new `t` must not re-arm the drawing gesture)
  const createFailedRef = useRef("");
  useEffect(() => {
    createFailedRef.current = t("pages.createFailed");
  }, [t]);
  /**
   * A sticky note, a shape, a text box or an icon whose middle is at a client point (a press with the tool, a drop
   * from the dock; an icon picked in the gallery: the view's middle).
   */
  const createAt = useCallback(
    (
      kind: "sticky" | "shape" | "text" | "icon" | "smartart" | "equation" | "image",
      clientX: number,
      clientY: number,
      type: string = shapeType,
      extra: { iconId?: string; layoutId?: string; nodes?: readonly SmartArtTextNode[]; attachmentId?: string; natural?: { w: number; h: number }; box?: XYWH } = {},
    ) => {
      if (!store.editable) return;
      if (kind === "smartart" && boardPptObjects() && !legacyViewOn() && extra.layoutId) {
        // Insert > SmartArt, PowerPoint's (CANVAS-PPT-PORT P2): laid out by the shared engine as the deck's own members
        const at = toWorld(clientX, clientY);
        
        const grow = extra.box ? 1 : newItemScale(frame().scale);
        const [, , artW, artH] = SMARTART_SIZE;
        
        
        // SmartArt landed under the Messages window, out of sight)
        const windows = [...document.querySelectorAll<HTMLElement>("[data-testid='notebook-canvas-viewport'] .wm-window")].flatMap((node) => {
          const rect = node.getBoundingClientRect();
          const { left, top, scale } = frame();
          return rect.width > 0 ? [{ x: (rect.left - left) / scale, y: (rect.top - top) / scale, width: rect.width / scale, height: rect.height / scale }] : [];
        });
        const sight = visibleBoardRect(frame());
        const box: XYWH =
          extra.box ??
          freeSpot(
            [Math.round(at.x - (artW * grow) / 2), Math.round(at.y - (artH * grow) / 2), Math.round(artW * grow), Math.round(artH * grow)],
            [
              ...store
                .order()
                .map((id) => store.get(id))
                .filter((element): element is BoardElement => Boolean(element) && !isWire(element) && element!.kind !== "group" && element!.data.layer !== "background")
                .map((element) => toRect(element.xywh)),
              ...windows,
            ],
            // in sight first: clear of everything, else at least clear of the windows (it may lie over the board's
            // things, as PowerPoint's insert does), and only then the nearest free place out of sight
            { within: sight ?? undefined, hard: windows },
          );
        // no room in sight (a view full of windows): the view glides to where it went, as Fit to it
        if (sight && !(box[0] >= sight.x && box[1] >= sight.y && box[0] + box[2] <= sight.x + sight.width && box[1] + box[3] <= sight.y + sight.height)) {
          showCanvasWorldRect({ x: box[0], y: box[1], width: box[2], height: box[3] });
        }
        void insertDeckSmartArt(store, { layoutId: extra.layoutId, nodes: extra.nodes ?? [], box, view: canvasView(), topKey, select: (ids) => setSelection(new Set(wholeGraphicIds(store, ids))), fontScale: grow }).then((made) => {
          if (!made) toast({ variant: "destructive", description: createFailedRef.current });
        });
        if (!boardToolState().locked) setTool("select");
        return;
      }
      if (kind === "equation" && canvasEquationCommands()) {
        // Insert > Equation, PowerPoint's (CANVAS-PPT-PORT P1): an equation box, written at once
        canvasEquationCommands()?.insertNew();
        if (!boardToolState().locked) setTool("select");
        return;
      }
      const at = toWorld(clientX, clientY);
      const id = newElementId();
      const base = kind === "sticky" ? STICKY_SIZE : kind === "text" ? TEXT_SIZE : kind === "icon" ? ICON_SIZE : kind === "smartart" ? SMARTART_SIZE : kind === "equation" ? EQUATION_SIZE : kind === "image" ? pictureSize(extra.natural) : SHAPE_SIZE;
      
      const grow = extra.box ? 1 : newItemScale(frame().scale);
      const size = grow === 1 ? base : ([base[0], base[1], Math.round(base[2] * grow), Math.round(base[3] * grow)] as typeof base);
      // drawn out (a press and a drag): the box dragged; a click: the default size round the point
      const xywh: XYWH = extra.box ?? [Math.round(at.x - size[2] / 2), Math.round(at.y - size[3] / 2), size[2], size[3]];
      const wordart = boardToolState().wordart;
      const op: BoardOp =
        kind === "sticky"
          ? { op: "put", id, kind: "sticky", xywh, z: topKey(), data: { doc: docFromText(""), fill: /^#[0-9a-f]{6}$/i.test(boardToolState().stickyColor) ? boardToolState().stickyColor : STICKY_COLORS[0] }, base_version: 0 }
          : kind === "text"
            ? { op: "put", id, kind: "text", xywh, z: topKey(), data: { doc: docFromText(""), font_size: Math.round((wordart ? 40 : 24) * grow), ...(wordart ? { wordart: { style: wordart } } : {}) }, base_version: 0 }
            : kind === "icon"
              ? { op: "put", id, kind: "icon", xywh, z: topKey(), data: { icon: extra.iconId ?? "", color: "#1f2328" }, base_version: 0 }
              : kind === "image"
                ? { op: "put", id, kind: "image", xywh, z: topKey(), data: { attachment: extra.attachmentId ?? "", ...(extra.natural ? { natural: extra.natural } : {}) }, base_version: 0 }
                : kind === "equation"
                ? { op: "put", id, kind: "equation", xywh, z: topKey(), data: { latex: "E = mc^2", font_size: Math.round(28 * grow) }, base_version: 0 }
                : kind === "smartart"
                ? { op: "put", id, kind: "smartart", xywh, z: topKey(), data: { layout: extra.layoutId ?? "", nodes: (extra.nodes ?? []) as unknown as Record<string, unknown>[] }, base_version: 0 }
                : {
              op: "put",
              id,
              kind: "shape",
              xywh,
              z: topKey(),
              data: newShapeData(type),
              base_version: 0,
            };
      // made as the deck's (a shape, a text box, a picture, an icon: their blocks, by the upgrade's own rule; P0-P3)
      const made = deckMade([op], store)[0] as BoardOp;
      store.perform([made]);
      setSelection(new Set([id]));
      
      if (!boardToolState().locked) setTool("select");
      if (kind === "sticky" || kind === "text" || kind === "equation") {
        madeRef.current = id;
        setEditing(id);
      }
    },
    [canvasView, frame, setTool, shapeType, store, toWorld, topKey],
  );
  /** A sticky note whose words do not fit at the smallest size grows to hold them (quietly, as a card's height). */
  const growToFit = useCallback(
    (id: string, height: number) => {
      const element = store.get(id);
      if (!element || !store.editable) return;
      const [x, y, w, h] = element.xywh;
      const next = Math.ceil(height);
      if (next <= h + 1) return;
      store.performQuiet([{ op: "patch", id, set: { xywh: [x, y, w, next] } }]);
    },
    [store],
  );
  /** The next sticky note beside one (⌘/Ctrl+Enter while writing, or its + on a side): same colour and size, 24 apart. */
  const createNextTo = useCallback(
    (id: string, side: GrowSide) => {
      const from = store.get(id);
      if (!from || !store.editable) return;
      const [x, y, w, h] = from.xywh;
      const gap = 24;
      const at: [number, number] =
        side === "right" ? [x + w + gap, y] : side === "left" ? [x - w - gap, y] : side === "down" ? [x, y + h + gap] : [x, y - h - gap];
      const next = newElementId();
      store.perform([
        {
          op: "put",
          id: next,
          kind: from.kind,
          xywh: [at[0], at[1], w, h],
          z: topKey(),
          data: from.kind === "sticky" ? { doc: docFromText(""), fill: from.data.fill ?? STICKY_COLORS[0] } : lookCopyData(from, next),
          base_version: 0,
        },
      ]);
      madeRef.current = next;
      setSelection(new Set([next]));
      setEditing(next);
    },
    [store, topKey],
  );
  const create = useCallback(
    (clientX: number, clientY: number, box?: XYWH) => {
      if (tool === "smartart") {
        // the layout picked in the dock, with its sample text
        const smartArt = boardToolState().smartArt;
        if (smartArt) createAt("smartart", clientX, clientY, shapeType, { layoutId: smartArt.layoutId, nodes: smartArt.nodes, ...(box ? { box } : {}) });
        return;
      }
      createAt(tool === "sticky" ? "sticky" : tool === "text" ? "text" : "shape", clientX, clientY, shapeType, box ? { box } : {});
    },
    [createAt, shapeType, tool],
  );
  // dropped from the dock (CONTRACTS §16): made where it was let go
  useEffect(() => {
    const take = () => {
      const view = document.querySelector<HTMLElement>("[data-testid='notebook-canvas-viewport']")?.getBoundingClientRect();
      takeBoardCreates().forEach((request, index) => {
        // no point given (icons picked in the gallery): the view's middle, one beside the other
        const x = request.clientX ?? (view ? view.left + view.width / 2 : 400) + index * 80;
        const y = request.clientY ?? (view ? view.top + view.height / 2 : 300);
        createAt(request.kind, x, y, request.shapeType ?? shapeType, {
          iconId: request.iconId,
          layoutId: request.layoutId,
          nodes: request.nodes,
          attachmentId: request.attachmentId,
          natural: request.natural ? { w: request.natural.w, h: request.natural.h } : undefined,
        });
      });
    };
    take();
    return subscribeBoardCreates(take);
  }, [createAt, shapeType]);

  // ---- connectors: from an element or a window to another (DESIGN §5.3) ----------------------
  /** What is under a point on the canvas: a board element, a window's page, or nothing. */
  const endAt = useCallback(
    (clientX: number, clientY: number): Record<string, unknown> => {
      for (const node of document.elementsFromPoint(clientX, clientY)) {
        const element = node.closest?.("[data-board-id]");
        if (element instanceof HTMLElement && element.dataset.boardId && !isWire(store.get(element.dataset.boardId))) {
          return { element: element.dataset.boardId, anchor: "auto" };
        }
        const window_ = node.closest?.(".wm-window[data-page-id]");
        if (window_ instanceof HTMLElement && window_.dataset.pageId) return { window: { page_id: window_.dataset.pageId }, anchor: "auto" };
      }
      const at = toWorld(clientX, clientY);
      return { point: [Math.round(at.x), Math.round(at.y)] };
    },
    [store, toWorld],
  );
  /** A window's box on the canvas, in world coordinates (read from the page: windows are the canvas's). */
  const windowRect = useCallback(
    (pageId: string): CanvasRect | null => {
      const node = document.querySelector<HTMLElement>(`.wm-window[data-page-id="${CSS.escape(pageId)}"]`);
      if (!node) return null;
      const rect = node.getBoundingClientRect();
      const { left, top, scale } = frame();
      return { x: (rect.left - left) / scale, y: (rect.top - top) / scale, width: rect.width / scale, height: rect.height / scale };
    },
    [frame],
  );

  /** The geometry of what is being dragged or resized (drawing, selection and lines read it alike). */
  const [liveGeometry] = useState(() => new LiveGeometry());
  
  /** Where a stored end is drawn now: a thing's box (as it is being moved, too), a window's, or a free point. */
  const endBox = useCallback(
    (end: Record<string, unknown>): CanvasRect | { x: number; y: number } | null => {
      if (typeof end.element === "string") {
        const element = store.get(end.element);
        if (!element) return null;
        return toRect(liveGeometry.get(element.id) ?? element.xywh);
      }
      if (end.window && typeof (end.window as { page_id?: unknown }).page_id === "string") return windowRect((end.window as { page_id: string }).page_id);
      if (Array.isArray(end.point)) return { x: Number(end.point[0]), y: Number(end.point[1]) };
      return null;
    },
    [liveGeometry, store, windowRect],
  );
  /** A line between two stored ends in its style, as the line layer draws it (null: an end is not on this canvas). */
  const layWire = useCallback(
    (fromEnd: Record<string, unknown>, toEnd: Record<string, unknown>, style: WireStyle, bend?: number): ConnectorGeometry | null => {
      const from = endBox(fromEnd);
      const to = endBox(toEnd);
      if (!from || !to) return null;
      return connectorGeometry(from, to, style.route ?? "straight", {
        fromAnchor: (fromEnd.anchor as ConnectorAnchor | undefined) ?? "auto",
        toAnchor: (toEnd.anchor as ConnectorAnchor | undefined) ?? "auto",
        fromPosition: endPosition(fromEnd),
        toPosition: endPosition(toEnd),
        bend: bend ?? (typeof style.bend === "number" ? style.bend : undefined),
        sag: typeof style.sag === "number" ? style.sag : undefined,
        offsets: Array.isArray(style.offsets) ? style.offsets : undefined,
        controls: Array.isArray(style.controls) ? style.controls : undefined,
        // a pin is stuck in the card, not on its edge (the string leaves from its head)
        fromInset: style.start_arrow === "pin" && "width" in from ? PIN_INSET : undefined,
        toInset: style.end_arrow === "pin" && "width" in to ? PIN_INSET : undefined,
      });
    },
    [endBox],
  );
  /** The things a line's end may join: the board's things and the windows, each with the box it is drawn in now. */
  const snapTargets = useCallback(
    (leaveOut: ReadonlySet<string>): SnapTarget[] => {
      const out: SnapTarget[] = [];
      for (const id of store.order()) {
        if (leaveOut.has(id)) continue;
        const element = store.get(id);
        if (!element || !CONNECTABLE_KINDS.has(element.kind) || isWire(element) || element.data.layer === "background") continue;
        out.push({ key: id, rect: toRect(liveGeometry.get(id) ?? element.xywh), end: { element: id } });
      }
      for (const node of document.querySelectorAll<HTMLElement>(".wm-window[data-page-id]")) {
        const pageId = node.dataset.pageId;
        if (!pageId || leaveOut.has(`window:${pageId}`)) continue;
        const rect = windowRect(pageId);
        if (rect && rect.width > 0 && rect.height > 0) out.push({ key: `window:${pageId}`, rect, end: { window: { page_id: pageId } } });
      }
      return out;
    },
    [liveGeometry, store, windowRect],
  );
  /** The thing under a screen point as the page stacks them (a window over the board), among `targets`. */
  const insideAt = useCallback(
    (clientX: number, clientY: number, leaveOut: ReadonlySet<string>, targets: readonly SnapTarget[]): SnapTarget | null => {
      const under = endAt(clientX, clientY);
      const underKey = wireEndKey(under);
      if (!underKey || leaveOut.has(underKey)) return null;
      const found = targets.find((target) => target.key === underKey);
      if (found) return found;
      if (typeof under.element !== "string") return null;
      const element = store.get(under.element);
      return element ? { key: underKey, rect: toRect(liveGeometry.get(element.id) ?? element.xywh), end: { element: element.id } } : null;
    },
    [endAt, liveGeometry, store],
  );
  /** Where an end held at a screen point goes: an anchor, a place on a border, a thing, or a free point (Shift: a free
   *  end at 45 degree steps from `origin`). */
  const snapAt = useCallback(
    (clientX: number, clientY: number, leaveOut: ReadonlySet<string>, origin: { x: number; y: number } | null, shift: boolean, start = false): SnapHit => {
      const at = toWorld(clientX, clientY);
      const { scale } = frame();
      const targets = snapTargets(leaveOut);
      const inside = insideAt(clientX, clientY, leaveOut, targets);
      const hit = snapConnectorEnd(at, targets, scale, { inside, start });
      if (!hit.target && shift && origin) {
        const p = snapAngle(origin, at);
        return { end: { point: [Math.round(p.x), Math.round(p.y)] }, target: null, point: null };
      }
      return hit;
    },
    [frame, insideAt, snapTargets, toWorld],
  );
  /** The line being drawn and the thing it would join, drawn over everything (windows included) while a hand holds it. */
  const [linkDraft, setLinkDraft] = useState<LinkDraft | null>(null);
  /**
   * An end followed under the pointer from a press until it is let go: shown from the first few pixels, snapped as it
   * goes (`snapAt`), Shift for 45 degree steps (pressed or let go mid-drag), Esc lets it go. A press that never moved
   * is a click.
   */
  const followEnd = useCallback(
    (
      start: { clientX: number; clientY: number },
      how: {
        leaveOut: ReadonlySet<string>;
        origin(): { x: number; y: number } | null;
        onMove(hit: SnapHit): void;
        onDone(result: SnapHit | "click" | "cancel"): void;
        /** Its own snapping (an existing line's end: it keeps to its thing, HeldEndHit), else a new end's. */
        snap?(clientX: number, clientY: number, keys: { shift: boolean; alt: boolean }): SnapHit;
      },
    ) => {
      let moved = false;
      let frameId = 0;
      let last: { clientX: number; clientY: number; shiftKey: boolean; altKey: boolean } | null = null;
      const endGesture = beginCanvasGesture();
      const snapHere = (at: { clientX: number; clientY: number; shiftKey: boolean; altKey: boolean }) =>
        how.snap ? how.snap(at.clientX, at.clientY, { shift: at.shiftKey, alt: at.altKey }) : snapAt(at.clientX, at.clientY, how.leaveOut, how.origin(), at.shiftKey);
      const show = () => {
        if (last) how.onMove(snapHere(last));
      };
      const move = (each: PointerEvent) => {
        if (!moved && Math.hypot(each.clientX - start.clientX, each.clientY - start.clientY) < 3) return;
        moved = true;
        last = { clientX: each.clientX, clientY: each.clientY, shiftKey: each.shiftKey, altKey: each.altKey };
        cancelAnimationFrame(frameId);
        frameId = requestAnimationFrame(show);
      };
      const finish = (result: SnapHit | "click" | "cancel") => {
        window.removeEventListener("pointermove", move, true);
        window.removeEventListener("pointerup", up, true);
        window.removeEventListener("pointercancel", up, true);
        window.removeEventListener("keydown", key, true);
        window.removeEventListener("keyup", key, true);
        cancelAnimationFrame(frameId);
        endGesture();
        how.onDone(result);
      };
      const up = (each: PointerEvent) => {
        if (each.type === "pointercancel") finish("cancel");
        else if (!moved) finish("click");
        else finish(snapHere({ clientX: each.clientX, clientY: each.clientY, shiftKey: each.shiftKey, altKey: each.altKey }));
      };
      const key = (event: KeyboardEvent) => {
        if (event.key === "Escape" && event.type === "keydown") {
          event.preventDefault();
          event.stopPropagation();
          finish("cancel");
          return;
        }
        if ((event.key === "Shift" || event.key === "Alt") && last) {
          last = { ...last, [event.key === "Shift" ? "shiftKey" : "altKey"]: event.type === "keydown" };
          show();
        }
      };
      window.addEventListener("pointermove", move, true);
      window.addEventListener("pointerup", up, true);
      window.addEventListener("pointercancel", up, true);
      window.addEventListener("keydown", key, true);
      window.addEventListener("keyup", key, true);
    },
    [snapAt],
  );
  /** A new line between two ends in the dock's line style, selected; one undo step. */
  const createWire = useCallback(
    (from: Record<string, unknown>, to: Record<string, unknown>) => {
      const id = newElementId();
      const { route } = boardToolState();
      store.perform(wiresMade(store, [{ op: "put", id, kind: "connector", xywh: [0, 0, 0, 0], z: topKey(), data: { from, to, style: newConnectorStyle(route) }, base_version: 0 }]));
      setSelection(new Set([id]));
    },
    [store, topKey],
  );
  /** Whether a let-go end would make a line of nothing: onto the thing it starts from, or a point inside it. */
  const joinsItself = useCallback(
    (from: Record<string, unknown>, to: Record<string, unknown>): boolean => {
      const fromKey = wireEndKey(from);
      if (fromKey && fromKey === wireEndKey(to)) return true;
      const box = endBox(from);
      if (Array.isArray(to.point)) {
        const [x, y] = [Number(to.point[0]), Number(to.point[1])];
        if (box && "width" in box) return x >= box.x && x <= box.x + box.width && y >= box.y && y <= box.y + box.height;
        if (box) return Math.hypot(box.x - x, box.y - y) < 4;
      }
      return false;
    },
    [endBox],
  );
  /** A line drawn from a start end, shown the whole way in the route it will take, made when it is let go. */
  const drawWireFrom = useCallback(
    (
      start: { clientX: number; clientY: number },
      from: Record<string, unknown>,
      onMade?: () => void,
      onClick?: () => void,
      /** The start as it is kept, once the other end is known (a middle press: the side dragged toward). */
      settle?: (to: SnapHit, release: { x: number; y: number }) => Record<string, unknown>,
    ) => {
      const fromKey = wireEndKey(from);
      let origin: { x: number; y: number } | null = (() => {
        const box = endBox(from);
        if (!box) return null;
        if (!("width" in box)) return box;
        const position = endPosition(from);
        const anchor = from.anchor as ConnectorAnchor | undefined;
        return position ? { x: box.x + box.width * position[0], y: box.y + box.height * position[1] } : anchor && anchor !== "auto" ? sideAnchors(box).find((each) => each.side === anchor) ?? null : { x: box.x + box.width / 2, y: box.y + box.height / 2 };
      })();
      followEnd(start, {
        leaveOut: new Set(fromKey ? [fromKey] : []),
        origin: () => origin,
        onMove: (hit) => {
          const style = newConnectorStyle(boardToolState().route) as WireStyle;
          const geometry = layWire(from, hit.end, style);
          if (geometry) origin = geometry.from;
          setLinkDraft({ geometry, style, target: hit.target?.rect ?? null, point: hit.point, view: frame() });
        },
        onDone: (result) => {
          setLinkDraft(null);
          if (result === "click") onClick?.();
          if (result === "click" || result === "cancel" || !store.editable) return;
          if (joinsItself(from, result.end)) return;
          const release = result.point ?? (Array.isArray(result.end.point) ? { x: Number(result.end.point[0]), y: Number(result.end.point[1]) } : result.target ? { x: result.target.rect.x + result.target.rect.width / 2, y: result.target.rect.y + result.target.rect.height / 2 } : null);
          createWire(settle && release ? settle(result, release) : from, result.end);
          onMade?.();
        },
      });
    },
    [createWire, endBox, followEnd, frame, joinsItself, layWire, store],
  );
  /** A press on an anchor or a +: a drag draws a connector from that side; a press that does not move is a click. */
  const beginLink = useCallback(
    (event: React.PointerEvent | PointerEvent, from: Record<string, unknown>, side: ConnectorAnchor, onClick?: () => void) => {
      if (event.button !== 0 || !store.editable) return;
      event.stopPropagation();
      event.preventDefault();
      drawWireFrom({ clientX: event.clientX, clientY: event.clientY }, { ...from, anchor: side }, undefined, onClick);
    },
    [drawWireFrom, store],
  );
  /** The connector tool's press (AFFiNE's connector tool): its start snaps as an end would (a thing's anchor, a place
   *  on its border, the thing, or a free point on the empty canvas), and the line follows from there. */
  const beginToolLink = useCallback(
    (event: PointerEvent) => {
      if (!store.editable) return;
      // (pressed inside a thing: the line starts at its connection point nearest the press -- PowerPoint's; B8)
      const start = snapAt(event.clientX, event.clientY, new Set(), null, false, true);
      // (a press in the middle, no point the nearest: the start is the side it is dragged toward, kept once let go)
      const middle = start.target && start.end.anchor === "auto" ? start.target.rect : null;
      drawWireFrom(
        { clientX: event.clientX, clientY: event.clientY },
        start.end,
        () => {
          if (!boardToolState().locked) setTool("select");
        },
        undefined,
        middle ? (_to, release) => ({ ...start.end, anchor: sideToward(middle, release) }) : undefined,
      );
    },
    [drawWireFrom, setTool, snapAt, store],
  );
  const onAnchorPointerDown = useCallback(
    (event: React.PointerEvent, id: string, side: ConnectorAnchor, onClick?: () => void) => beginLink(event, { element: id }, side, onClick),
    [beginLink],
  );
  /** A + of a selected thing (Miro's quick connect): its copy on that side, a line to it, one undo step. */
  const createLinked = useCallback(
    (id: string, side: ConnectorAnchor) => {
      const from = store.get(id);
      if (!from || !store.editable) return;
      const [x, y, w, h] = from.xywh;
      const gap = 96;
      const at: [number, number] = side === "e" ? [x + w + gap, y] : side === "w" ? [x - w - gap, y] : side === "s" ? [x, y + h + gap] : [x, y - h - gap];
      const next = newElementId();
      const link = newElementId();
      const data = lookCopyData(from, next);
      const opposite = ({ n: "s", s: "n", e: "w", w: "e" } as const)[side as "n" | "e" | "s" | "w"];
      const { route } = boardToolState();
      const top = topKey();
      store.perform(wiresMade(store, [
        { op: "put", id: next, kind: from.kind, xywh: [at[0], at[1], w, h], z: top, group_id: null, data, base_version: 0 },
        {
          op: "put",
          id: link,
          kind: "connector",
          xywh: [0, 0, 0, 0],
          z: keyBetween(top, null),
          data: { from: { element: id, anchor: side }, to: { element: next, anchor: opposite }, style: newConnectorStyle(route) },
          base_version: 0,
        },
      ]));
      setSelection(new Set([next]));
    },
    [store, topKey],
  );

  const liveOffset = useRef<{ ids: ReadonlySet<string>; dx: number; dy: number } | null>(null);
  const selectionRef = useRef<ReadonlySet<string>>(new Set());
  /** Each drawn connector's middle, where its words stand (the context bar's label command writes there). */
  const edgeMids = useRef(new Map<string, { x: number; y: number }>());
  /** The page tree's lines (sub-page cards), added to the board's when they are published. */
  const treeEdgesRef = useRef<(() => BoardEdge[]) | null>(null);
  /** The windows' actions (a frame carries its pages' windows). */
  const windowActions = useWindowManagerActions();
  /** The page map (made further down; a move reads it through here). */
  const pageMapRef = useRef<SharedPageMap | null>(null);
  /** A frame being dragged: its pages' cards and windows follow it by this much (world units) until it is let go. */
  const followRef = useRef<{ pages: ReadonlySet<string>; dx: number; dy: number } | null>(null);
  /** The pages inside a folder frame folded into its card (neither drawn nor joined). */
  const hiddenPagesRef = useRef<ReadonlySet<string>>(new Set());
  /** The line body's drag (set once it is defined below; the published edges call it). */
  const beginWireBodyRef = useRef<((event: React.PointerEvent, id: string) => void) | null>(null);
  /** A line's way being dragged (a segment, a control point, its body): its style drawn from here until it is let go. */
  const styleDrag = useRef<{ id: string; style: WireStyle } | null>(null);
   
  const wireEndDrag = useRef<{ id: string; which: "from" | "to" | "both"; end: Record<string, unknown>; from?: Record<string, unknown>; to?: Record<string, unknown> } | null>(null);
  /** Connector blocks whose box is to be laid again from the ends they are drawn between (P4), written once quietly. */
  const relayWires = useRef(new Map<string, ConnectorEnds>());
  const relayScheduled = useRef(false);
  const publishEdges = useCallback(() => {
    const edges: BoardEdge[] = [];
    edgeMids.current.clear();
    for (const id of store.order()) {
      const stored = store.get(id);
      // an older wire, or the deck's connector read as the wire it is (CANVAS-PPT-PORT P4)
      const element = wireOf(stored);
      if (!stored || !element) continue;
      const dragged = styleDrag.current?.id === id ? styleDrag.current : null;
      const style = dragged ? dragged.style : ((element.data.style ?? {}) as WireStyle);
      // an end being dragged is drawn where the hand holds it (both, when the whole line is)
      const held = wireEndDrag.current?.id === id ? wireEndDrag.current : null;
      const fromEnd = held && (held.which === "from" || held.which === "both") ? held.from ?? held.end : ((element.data.from ?? {}) as Record<string, unknown>);
      const toEnd = held && (held.which === "to" || held.which === "both") ? held.to ?? held.end : ((element.data.to ?? {}) as Record<string, unknown>);
      const geometry = layWire(fromEnd, toEnd, style);
      if (!geometry) continue; // an end that is not on this canvas (its window is closed here) is not drawn
      edgeMids.current.set(id, geometry.mid);
      const endEnd = (style.end_arrow ?? "arrow") as BoardEdgeEnd;
      const startEnd = (style.start_arrow ?? "none") as BoardEdgeEnd;
      edges.push({
        id,
        path: geometry.path,
        color: style.color,
        endArrow: endEnd !== "none",
        startArrow: startEnd !== "none",
        endEnd,
        startEnd,
        width: typeof style.width === "number" && style.width > 0 ? style.width : 2,
        dash: style.dash === "dash" || style.dash === "dot" ? style.dash : "solid",
        label: typeof element.data.label === "string" && element.data.label ? element.data.label : undefined,
        labelAt: geometry.mid,
        bendAxis: geometry.bendAxis,
        startAt: geometry.from,
        endAt: geometry.to,
        segments: geometry.segments,
        controls: geometry.controls,
        route: style.route === "elbow" || style.route === "curve" ? style.route : "straight",
        selected: selectionRef.current.has(id),
        onPointerDown: (event) => {
          if (event.button !== 0) return;
          event.stopPropagation();
          if (event.shiftKey) {
            setSelection(new Set([...selectionRef.current, id]));
            return;
          }
          setSelection(new Set([id]));
          
          beginWireBodyRef.current?.(event, id);
        },
        
        onDoubleClick: (event) => {
          event.stopPropagation();
          setSelection(new Set([id]));
          setLabelEditing({ id, at: geometry.mid });
        },
      });
      // a connector block's box and mirrors follow the ends it is drawn between (PowerPoint's connector moves with the
      // shapes it is glued to): not while an end is being dragged, nor for a wire on a window (each person's own)
      if (stored.kind === "block" && !wireOnWindow(stored) && !dragged && !held) {
        const live = ["from", "to"].some((side) => {
          const end = (element.data[side] ?? {}) as { element?: unknown };
          return typeof end.element === "string" && liveGeometry.get(end.element) !== undefined;
        });
        const box = connectorBox({ from: geometry.from, to: geometry.to });
        const block = (stored.data.block ?? {}) as { flipH?: unknown; flipV?: unknown };
        if (!live && (box.xywh.some((value, index) => Math.abs(value - stored.xywh[index]!) > 1) || (block.flipH === true) !== box.flipH || (block.flipV === true) !== box.flipV))
          relayWires.current.set(id, { from: geometry.from, to: geometry.to });
      }
    }
    publishBoardEdges([...edges, ...(treeEdgesRef.current?.() ?? [])]);
    if (relayWires.current.size && store.editable && !relayScheduled.current) {
      relayScheduled.current = true;
      window.setTimeout(() => {
        relayScheduled.current = false;
        const ops: BoardOp[] = [];
        for (const [id, ends] of relayWires.current) {
          const element = store.get(id);
          if (!element || !isConnectorBlock(element)) continue;
          const laid = blockConnectorData(element, {}, (each) => store.get(each)?.kind === "block", ends);
          ops.push({ op: "patch", id, set: { ...(laid.xywh ? { xywh: laid.xywh } : {}), data: { block: laid.data.block } } });
        }
        relayWires.current.clear();
        if (ops.length && store.editable) store.performQuiet(ops);
      }, 0);
    }
  }, [layWire, liveGeometry, store]);
  useEffect(() => {
    selectionRef.current = selection;
    publishEdges();
  }, [publishEdges, selection]);
  useEffect(() => {
    publishEdges();
    const off = store.subscribe(publishEdges);
    // windows move by the canvas's own hand: a connector to one follows it while any is on the board
    const timer = window.setInterval(() => {
      if (store.order().some((id) => isWire(store.get(id)))) publishEdges();
    }, 250);
    return () => {
      off();
      window.clearInterval(timer);
      publishBoardEdges([]);
    };
  }, [publishEdges, store]);

  // ---- remote moves that glide (CONTRACTS 18.5d animateMoves): from where it is shown to where the patch put it, by
  // the live geometry the drawing, its lines and its pins all read (lines never arrive before their card) ----------
  useEffect(() => {
    const known = new Map<string, XYWH>();
    const tweens = new Map<string, { from: XYWH; to: XYWH; start: number; ms: number }>();
    let frameId = 0;
    const seed = () => {
      for (const id of store.order()) {
        const element = store.get(id);
        if (element) known.set(id, element.xywh);
      }
    };
    seed();
    const step = (now: number) => {
      frameId = 0;
      for (const [id, tween] of tweens) {
        const t = Math.min(1, (now - tween.start) / tween.ms);
        const ease = 1 - (1 - t) ** 3;
        if (t >= 1) {
          tweens.delete(id);
          liveGeometry.set(id, null);
          continue;
        }
        liveGeometry.set(id, tween.from.map((value, index) => Math.round(value + ((tween.to[index] as number) - value) * ease)) as unknown as XYWH);
      }
      publishEdges();
      if (tweens.size) frameId = requestAnimationFrame(step);
    };
    const off = store.subscribe(() => {
      let started = false;
      for (const id of store.order()) {
        const element = store.get(id);
        if (!element) continue;
        const before = known.get(id);
        known.set(id, element.xywh);
        if (!before || before.every((value, index) => value === element.xywh[index])) continue;
        const ms = moveGlide(id);
        // a move made here (a drag, a resize) is already where the hand put it; only another's move glides
        if (ms === null || movingRef.current.has(id)) continue;
        const shown = liveGeometry.get(id) ?? before;
        tweens.set(id, { from: shown, to: element.xywh, start: performance.now(), ms });
        // held where it was shown until the first frame of the glide (never a frame at the new place first)
        liveGeometry.set(id, shown);
        started = true;
      }
      if (started && !frameId) frameId = requestAnimationFrame(step);
    });
    return () => {
      off();
      if (frameId) cancelAnimationFrame(frameId);
      for (const id of tweens.keys()) liveGeometry.set(id, null);
    };
  }, [liveGeometry, publishEdges, store]);

  // ---- groups: one group element, its members pointing at it (one step of the undo) ----------
  /** The outermost group an element is in (or the element itself). */
  const topOf = useCallback(
    (id: string): string => {
      let current = id;
      for (let depth = 0; depth < 32; depth += 1) {
        const parent = store.get(current)?.group_id;
        if (!parent || !store.get(parent)) return current;
        current = parent;
      }
      return current;
    },
    [store],
  );
  /** Everything a group holds, at any depth (and the group itself). */
  const membersOf = useCallback(
    (groupId: string): string[] => {
      const out = [groupId];
      for (let index = 0; index < out.length; index += 1) {
        for (const id of store.order()) if (store.get(id)?.group_id === out[index]) out.push(id);
      }
      return out;
    },
    [store],
  );
  /**
   * After a command on a deck SmartArt (CANVAS-PPT-PORT P2) the graphic stays selected, as PowerPoint keeps it: the
   * whole graphic again (with any shape the command added) when it was the selection, the shape picked when it still
   * stands, else the graphic; a selection that went elsewhere meanwhile is left alone.
   */
  const keepGraphicSelected = useCallback(
    (groupId: string) => {
      setSelection((now) => {
        const graphic = new Set(membersOf(groupId));
        const mine = [...now].filter((id) => graphic.has(id) || !store.get(id));
        if (!mine.length || mine.length !== now.size) return now;
        if (now.has(groupId)) return new Set(graphic);
        const alive = mine.filter((id) => store.get(id));
        return alive.length === now.size ? now : new Set(alive.length ? alive : graphic);
      });
    },
    [membersOf, store],
  );
  /** The groups an Ungroup took apart this session (the deck's Regroup memory, lib/presentation-regroup). */
  const regroupMemory = useRef<RegroupRecord[]>([]);
  /** A group of these things (their outermost groups): one step of the undo, the group selected. */
  const groupThings = useCallback(
    (ids: readonly string[]) => {
      const tops = [...new Set(ids.map(topOf))].filter((id) => store.get(id));
      if (tops.length < 2) return;
      const box = unionRect(tops.flatMap(membersOf).map((id) => toRect((store.get(id) as BoardElement).xywh)));
      if (!box) return;
      const group = newElementId();
      store.perform([
        { op: "put", id: group, kind: "group", xywh: [box.x, box.y, box.width, box.height], z: topKey(), group_id: null, data: {}, base_version: 0 },
        ...tops.map((id): BoardOp => ({ op: "patch", id, set: { group_id: group } })),
      ]);
      setSelection(new Set(membersOf(group)));
    },
    [membersOf, store, topKey, topOf],
  );
  /**
   * Regroup (PowerPoint's: Group > Regroup): the group the selection was last taken out of comes back, its members where
   * they are now -- the deck's own memory and rule (regroupRecordFor), for this editing session.
   */
  const regroupRecord = useCallback(() => {
    const blocks = store.order().map((id) => ({ id, groupId: store.get(id)?.group_id ?? undefined }));
    return regroupRecordFor(regroupMemory.current, "canvas", blocks, selection);
  }, [selection, store]);
  const regroupSelection = useCallback(() => {
    const record = regroupRecord();
    if (record) groupThings(record.memberIds);
  }, [groupThings, regroupRecord]);
  const groupSelection = useCallback(() => {
    const tops = [...new Set([...selection].map(topOf))].filter((id) => store.get(id));
    if (tops.length < 2) return;
    const box = unionRect(tops.flatMap(membersOf).map((id) => toRect((store.get(id) as BoardElement).xywh)));
    if (!box) return;
    const group = newElementId();
    store.perform([
      { op: "put", id: group, kind: "group", xywh: [box.x, box.y, box.width, box.height], z: topKey(), group_id: null, data: {}, base_version: 0 },
      ...tops.map((id): BoardOp => ({ op: "patch", id, set: { group_id: group } })),
    ]);
    setSelection(new Set(membersOf(group)));
  }, [membersOf, selection, store, topKey, topOf]);
  const ungroupSelection = useCallback(() => {
    const groups = [...new Set([...selection].map(topOf))].filter((id) => store.get(id)?.kind === "group");
    if (!groups.length) return;
    // a deck SmartArt ungroups as PowerPoint's does: first into ordinary shapes in a plain group (Convert to Shapes),
    // which a second Ungroup takes apart -- never its shapes left marked for a graphic that is gone (P5)
    const arts = groups.filter((id) => Boolean(store.get(id)?.data.smartart));
    if (arts.length) {
      for (const id of arts) void convertDeckSmartArt(store, id, "shapes", topKey).then((done) => done && setSelection(new Set(membersOf(id))));
      return;
    }
    const ops: BoardOp[] = [];
    const records: RegroupRecord[] = [];
    for (const group of groups) {
      const memberIds = store.order().filter((id) => store.get(id)?.group_id === group);
      for (const id of memberIds) ops.push({ op: "patch", id, set: { group_id: null } });
      ops.push({ op: "delete", id: group });
      records.push({ slideId: "canvas", groupId: group, memberIds });
    }
    store.perform(ops);
    regroupMemory.current = rememberUngroup(regroupMemory.current, records);
  }, [membersOf, selection, store, topKey, topOf]);

  
  // No sheet over the canvas: the canvas's own bars (dock, top bar, zoom bar, map), the board's context bar, the
  // menus and the windows' title bars take their presses as always; a right click goes back to Select.
  const editable = useSyncExternalStore(
    useCallback((listener: () => void) => store.subscribe(listener), [store]),
    () => store.editable,
    () => false,
  );
  /** The box being drawn out with the note, shape or text tool (screen px), with its size in the board's units. */
  const [placing, setPlacing] = useState<(PlacementBox & { label: string; scale: number }) | null>(null);
  const armed = toolsOpen && editable && (tool === "sticky" || tool === "shape" || tool === "text" || tool === "smartart" || tool === "connector");
  useEffect(() => {
    if (!armed) return undefined;
    const viewport = document.querySelector<HTMLElement>("[data-testid='notebook-canvas-viewport']");
    viewport?.setAttribute("data-board-armed", "");
    let pressing = false;
    const onDown = (event: PointerEvent) => {
      const target = event.target as Element | null;
      if (!target?.closest?.("[data-testid='notebook-canvas-viewport']")) return;
      if (target.closest(`${CANVAS_CHROME}, .wm-titlebar`)) return;
      // a thing on the board takes its own press -- except with the connector, which starts its line on it (PowerPoint);
      // an anchor or a + starts its own line
      if (target.closest("[data-page-card]")) return;
      const pressed = target.closest<HTMLElement>("[data-board-id]");
      
      const unseen = tool === "text" && isPlainTextBox(store.get(pressed?.dataset.boardId ?? "")) && !boardWords(store.get(pressed?.dataset.boardId ?? "")).trim();
      if (pressed && !unseen && (tool !== "connector" || target.closest(`.${styles.anchor}, .${styles.grow}, .${styles.resize}`))) return;
      if (event.button === 2) {
        setTool("select");
        return;
      }
      if (event.button !== 0) return;
      event.preventDefault();
      event.stopPropagation();
      // (stopped here, the press never reaches an open dock panel's "press outside": close it, as a press would --
      // except for a thing that is written in at once (a note, a text): its editor takes the focus, and the panel,
      
      if (tool !== "sticky" && tool !== "text") closeCanvasDockPanels();
      // the connector: its line follows the pointer from the press, snapping as it goes (beginToolLink)
      if (tool === "connector") {
        beginToolLink(event);
        return;
      }
      pressing = true;
      start = { x: event.clientX, y: event.clientY };
    };
    
    // the thing until the pointer is let go, and only then is it made; a press that never moved places the default size
    let start: PlacementPoint | null = null;
    let last: PointerEvent | null = null;
    const size = tool === "sticky" ? STICKY_SIZE : tool === "text" ? TEXT_SIZE : tool === "smartart" ? SMARTART_SIZE : SHAPE_SIZE;
    const drawn = (event: PointerEvent): PlacementBox | null =>
      start && isPlacementDrag(start, { x: event.clientX, y: event.clientY })
        ? placementBox(start, { x: event.clientX, y: event.clientY }, { proportional: event.shiftKey, fromCenter: event.altKey || event.ctrlKey, aspect: size[2] / size[3] })
        : null;
    const show = (event: PointerEvent) => {
      const box = drawn(event);
      const { scale } = frame();
      setPlacing(box ? { ...box, scale, label: `${Math.round(box.width / scale)} × ${Math.round(box.height / scale)}` } : null);
    };
    const onMove = (event: PointerEvent) => {
      if (!pressing || !start) return;
      last = event;
      show(event);
    };
    const onUp = (event: PointerEvent) => {
      if (!pressing) return;
      pressing = false;
      const from = start;
      const box = drawn(event);
      start = null;
      last = null;
      setPlacing(null);
      if (!from) return;
      if (!box) {
        create(from.x, from.y);
        return;
      }
      const a = toWorld(box.left, box.top);
      const b = toWorld(box.left + box.width, box.top + box.height);
      // never thinner than a line can be pressed on again; a text box keeps a line's height (its words set the rest)
      const width = Math.max(8, Math.round(b.x - a.x));
      const height = Math.max(tool === "text" ? TEXT_SIZE[3] : 8, Math.round(b.y - a.y));
      create(from.x, from.y, [Math.round(a.x), Math.round(a.y), width, height]);
    };
    // Shift / Alt pressed or let go mid-drag change the box at once, as PowerPoint's do; Esc lets the drawing go
    const onKey = (event: KeyboardEvent) => {
      if (!pressing || !start) return;
      if (event.key === "Escape") {
        event.preventDefault();
        event.stopPropagation();
        pressing = false;
        start = null;
        last = null;
        setPlacing(null);
        return;
      }
      if (last && (event.key === "Shift" || event.key === "Alt" || event.key === "Control")) {
        const held = { shiftKey: event.type === "keydown" ? event.key === "Shift" || last.shiftKey : event.key !== "Shift" && last.shiftKey, altKey: event.type === "keydown" ? event.key === "Alt" || last.altKey : event.key !== "Alt" && last.altKey, ctrlKey: event.type === "keydown" ? event.key === "Control" || last.ctrlKey : event.key !== "Control" && last.ctrlKey };
        last = new PointerEvent("pointermove", { clientX: last.clientX, clientY: last.clientY, ...held });
        show(last);
      }
    };
    document.addEventListener("pointerdown", onDown, true);
    document.addEventListener("pointermove", onMove, true);
    document.addEventListener("pointerup", onUp, true);
    document.addEventListener("keydown", onKey, true);
    document.addEventListener("keyup", onKey, true);
    // a touch the browser took for itself: nothing drawn
    const onCancel = () => {
      pressing = false;
      start = null;
      last = null;
      setPlacing(null);
    };
    document.addEventListener("pointercancel", onCancel, true);
    return () => {
      document.removeEventListener("pointercancel", onCancel, true);
      viewport?.removeAttribute("data-board-armed");
      document.removeEventListener("pointerdown", onDown, true);
      document.removeEventListener("pointermove", onMove, true);
      document.removeEventListener("pointerup", onUp, true);
      document.removeEventListener("keydown", onKey, true);
      document.removeEventListener("keyup", onKey, true);
      setPlacing(null);
    };
  }, [armed, beginToolLink, create, frame, setTool, store, toWorld, tool]);

  
  // wherever the focus is -- the canvas, inside a window, the dock just pressed -- as Office's "press the Esc key";
  // an open menu or dialog takes its own Esc first. Entering the pen, a small note says so for a few seconds.
  const inking = tool === "pen" || tool === "eraser";
  usePenEscape(inking || (toolsOpen && tool === "lasso"));

  
  const [lassoLoop, setLassoLoop] = useState<LassoPoint[] | null>(null);
  useEffect(() => {
    if (!(toolsOpen && shown && tool === "lasso")) return undefined;
    const viewport = document.querySelector<HTMLElement>("[data-testid='notebook-canvas-viewport']");
    viewport?.setAttribute("data-board-armed", "");
    let loop: LassoPoint[] | null = null;
    const onDown = (event: PointerEvent) => {
      const target = event.target as Element | null;
      if (event.button !== 0 || !target?.closest?.("[data-testid='notebook-canvas-viewport']")) return;
      // the controls, the windows and the sidebar keep their presses, as the pen's surface leaves them
      if (target.closest(CANVAS_INK_HOLES)) return;
      event.preventDefault();
      event.stopPropagation();
      loop = [{ x: event.clientX, y: event.clientY }];
      setLassoLoop(loop);
    };
    const onMove = (event: PointerEvent) => {
      if (!loop) return;
      const last = loop[loop.length - 1]!;
      if (Math.hypot(event.clientX - last.x, event.clientY - last.y) < 3) return;
      loop = [...loop, { x: event.clientX, y: event.clientY }];
      setLassoLoop(loop);
    };
    const onUp = () => {
      if (!loop) return;
      const drawn = loop;
      loop = null;
      setLassoLoop(null);
      const things = [...document.querySelectorAll<HTMLElement>("[data-testid='whiteboard-layer'] [data-board-id], [data-board-above] [data-board-id]")]
        .filter((node) => node.dataset.boardId)
        .map((node) => ({ id: node.dataset.boardId as string, box: node.getBoundingClientRect() }));
      const picked = lassoPicks(drawn, things);
      setSelection(new Set(picked));
      setTool("select");
    };
    document.addEventListener("pointerdown", onDown, true);
    document.addEventListener("pointermove", onMove, true);
    document.addEventListener("pointerup", onUp, true);
    return () => {
      viewport?.removeAttribute("data-board-armed");
      document.removeEventListener("pointerdown", onDown, true);
      document.removeEventListener("pointermove", onMove, true);
      document.removeEventListener("pointerup", onUp, true);
      setLassoLoop(null);
    };
  }, [setTool, shown, tool, toolsOpen]);

  



  const dragWireStyle = useCallback(
    (start: { clientX: number; clientY: number }, id: string, change: (style: WireStyle, dx: number, dy: number) => WireStyle) => {
      const wire = wireOf(store.get(id));
      if (!wire || !store.editable) return;
      const before = (wire.data.style ?? {}) as WireStyle;
      const { scale } = frame();
      let moved = false;
      let next: WireStyle = before;
      const endGesture = beginCanvasGesture();
      const move = (each: PointerEvent) => {
        if (!moved && Math.hypot(each.clientX - start.clientX, each.clientY - start.clientY) < 3) return;
        moved = true;
        next = change(before, (each.clientX - start.clientX) / scale, (each.clientY - start.clientY) / scale);
        styleDrag.current = { id, style: next };
        publishEdges();
      };
      const finish = (keep: boolean) => {
        window.removeEventListener("pointermove", move, true);
        window.removeEventListener("pointerup", up, true);
        window.removeEventListener("pointercancel", cancel, true);
        window.removeEventListener("keydown", key, true);
        endGesture();
        styleDrag.current = null;
        const current = wireOf(store.get(id));
        if (keep && moved && current && store.editable && JSON.stringify(next) !== JSON.stringify(before)) {
          store.perform([wirePatchFor(store, id, { style: { ...((current.data.style ?? {}) as Record<string, unknown>), ...next } })]);
        } else publishEdges();
      };
      const up = () => finish(true);
      const cancel = () => finish(false);
      const key = (event: KeyboardEvent) => {
        if (event.key !== "Escape") return;
        event.preventDefault();
        event.stopPropagation();
        finish(false);
      };
      window.addEventListener("pointermove", move, true);
      window.addEventListener("pointerup", up, true);
      window.addEventListener("pointercancel", cancel, true);
      window.addEventListener("keydown", key, true);
    },
    [frame, publishEdges, store],
  );
  /** An elbow's segment dragged across: its offset in `offsets` (an older line's single `bend` becomes the list). */
  const beginSegment = useCallback(
    (event: React.PointerEvent, id: string, index: number, axis: "x" | "y") => {
      if (event.button !== 0) return;
      event.stopPropagation();
      event.preventDefault();
      const edge = currentEdge(id);
      const values = new Map((edge?.segments ?? []).map((segment) => [segment.index, segment.value] as const));
      const count = Math.max(0, ...[...values.keys()].map((each) => each + 1));
      dragWireStyle(event, id, (style, dx, dy) => {
        const offsets = Array.from({ length: Math.max(count, index + 1) }, (_, each) => Math.round(values.get(each) ?? 0));
        offsets[index] = Math.round((values.get(index) ?? 0) + (axis === "x" ? dx : dy));
        return { ...style, offsets, bend: null };
      });
    },
    [dragWireStyle],
  );
  /** A curve's control point, or a straight line's middle, dragged: its offset from its automatic place. */
  const beginControl = useCallback(
    (event: React.PointerEvent, id: string, index: number) => {
      if (event.button !== 0) return;
      event.stopPropagation();
      event.preventDefault();
      const edge = currentEdge(id);
      const before = (edge?.controls ?? []).map((control) => [control.value.x, control.value.y] as [number, number]);
      dragWireStyle(event, id, (style, dx, dy) => {
        const controls = (edge?.route === "curve" ? [0, 1] : [0]).map((each) => before[each] ?? [0, 0]) as [number, number][];
        controls[index] = [Math.round((before[index]?.[0] ?? 0) + dx), Math.round((before[index]?.[1] ?? 0) + dy)];
        return { ...style, controls };
      });
    },
    [dragWireStyle],
  );
  



  const beginWireBody = useCallback(
    (event: React.PointerEvent, id: string) => {
      const wire = wireOf(store.get(id));
      if (!wire || !store.editable || event.button !== 0) return;
      const from = (wire.data.from ?? {}) as Record<string, unknown>;
      const to = (wire.data.to ?? {}) as Record<string, unknown>;
      const edge = currentEdge(id);
      if (!edge) return;
      const { scale } = frame();
      const start = { clientX: event.clientX, clientY: event.clientY };
      if (Array.isArray(from.point) && Array.isArray(to.point)) {
        const [fx, fy] = [Number(from.point[0]), Number(from.point[1])];
        const [tx, ty] = [Number(to.point[0]), Number(to.point[1])];
        let moved = false;
        let dx = 0;
        let dy = 0;
        const endGesture = beginCanvasGesture();
        const move = (each: PointerEvent) => {
          if (!moved && Math.hypot(each.clientX - start.clientX, each.clientY - start.clientY) < 3) return;
          moved = true;
          dx = Math.round((each.clientX - start.clientX) / scale);
          dy = Math.round((each.clientY - start.clientY) / scale);
          wireEndDrag.current = { id, which: "both", end: {}, from: { point: [fx + dx, fy + dy] }, to: { point: [tx + dx, ty + dy] } };
          publishEdges();
        };
        const up = (each: PointerEvent) => {
          window.removeEventListener("pointermove", move, true);
          window.removeEventListener("pointerup", up, true);
          window.removeEventListener("pointercancel", up, true);
          endGesture();
          wireEndDrag.current = null;
          if (each.type !== "pointercancel" && moved && (dx || dy) && store.editable) {
            store.perform([wirePatchFor(store, id, { from: { point: [fx + dx, fy + dy] }, to: { point: [tx + dx, ty + dy] } })]);
          } else publishEdges();
        };
        window.addEventListener("pointermove", move, true);
        window.addEventListener("pointerup", up, true);
        window.addEventListener("pointercancel", up, true);
        return;
      }
      const at = toWorld(event.clientX, event.clientY);
      if (edge.route === "elbow" && edge.segments?.length) {
        // the segment nearest the press (the one along a window: its distance from the window)
        const nearest = edge.segments.reduce((best, each) => (Math.hypot(each.at.x - at.x, each.at.y - at.y) < Math.hypot(best.at.x - at.x, best.at.y - at.y) ? each : best));
        beginSegment(event, id, nearest.index, nearest.axis);
        return;
      }
      if (edge.route === "curve") {
        const before = (edge.controls ?? []).map((control) => [control.value.x, control.value.y] as [number, number]);
        dragWireStyle(start, id, (style, dx, dy) => ({ ...style, controls: [0, 1].map((each) => [Math.round((before[each]?.[0] ?? 0) + dx), Math.round((before[each]?.[1] ?? 0) + dy)]) as [number, number][] }));
        return;
      }
      beginControl(event, id, 0);
    },
    [beginControl, beginSegment, dragWireStyle, frame, publishEdges, store, toWorld],
  );
  useEffect(() => {
    beginWireBodyRef.current = beginWireBody;
  }, [beginWireBody]);
  




  const beginWireEnd = useCallback(
    (event: React.PointerEvent, id: string, which: "from" | "to") => {
      const wire = wireOf(store.get(id));
      if (event.button !== 0 || !wire || !store.editable) return;
      event.stopPropagation();
      event.preventDefault();
      const other = (wire.data[which === "from" ? "to" : "from"] ?? {}) as Record<string, unknown>;
      const otherKey = wireEndKey(other);
      const before = (wire.data[which] ?? {}) as Record<string, unknown>;
      const style = (wire.data.style ?? {}) as WireStyle;
      const origin = () => {
        const geometry = which === "from" ? layWire(before, other, style) : layWire(other, before, style);
        return geometry ? (which === "from" ? geometry.to : geometry.from) : null;
      };
      const leaveOut = new Set(otherKey ? [otherKey] : []);
      const beforeKey = wireEndKey(before);
      // it keeps to the thing it is on, sliding along its border, until it is dragged well off it (or Alt is held)
      const snap = (clientX: number, clientY: number, keys: { shift: boolean; alt: boolean }): HeldEndHit => {
        const at = toWorld(clientX, clientY);
        const { scale } = frame();
        const targets = snapTargets(leaveOut);
        const stick = beforeKey ? (targets.find((target) => target.key === beforeKey) ?? null) : null;
        const hit = snapHeldEnd(at, targets, scale, { inside: insideAt(clientX, clientY, leaveOut, targets), stick, alt: keys.alt });
        const from = origin();
        if (!hit.target && keys.shift && from) {
          const p = snapAngle(from, at);
          return { ...hit, end: { point: [Math.round(p.x), Math.round(p.y)] } };
        }
        return hit;
      };
      const sideName = { n: t("mrnoteWorkspace.whiteboard.connectorSideTop"), e: t("mrnoteWorkspace.whiteboard.connectorSideRight"), s: t("mrnoteWorkspace.whiteboard.connectorSideBottom"), w: t("mrnoteWorkspace.whiteboard.connectorSideLeft") };
      followEnd(
        { clientX: event.clientX, clientY: event.clientY },
        {
          leaveOut,
          origin,
          snap,
          onMove: (found) => {
            const hit = found as HeldEndHit;
            wireEndDrag.current = { id, which, end: hit.end };
            publishEdges();
            setLinkDraft({
              geometry: null,
              style,
              target: hit.target?.rect ?? null,
              point: hit.point,
              view: frame(),
              side: hit.side,
              detached: hit.detached,
              note: hit.detached
                ? t("mrnoteWorkspace.whiteboard.connectorWillDetach")
                : hit.side && hit.along !== null
                  ? `${sideName[hit.side]} · ${Math.round(hit.along * 100)}%`
                  : null,
              noteAt: hit.point ?? (Array.isArray(hit.end.point) ? { x: Number(hit.end.point[0]), y: Number(hit.end.point[1]) } : null),
            });
          },
          onDone: (result) => {
            wireEndDrag.current = null;
            setLinkDraft(null);
            const current = wireOf(store.get(id));
            if (typeof result === "object" && current && store.editable && JSON.stringify(result.end) !== JSON.stringify(before) && !joinsItself(other, result.end)) {
              store.perform([wirePatchFor(store, id, { [which]: result.end })]);
            } else publishEdges();
          },
        },
      );
    },
    [followEnd, frame, insideAt, joinsItself, layWire, publishEdges, snapTargets, store, t, toWorld],
  );
  /** The window under the pointer while the board's tools are out: its four anchors (a window is a thing to join too). */
  const [hoverWindow, setHoverWindow] = useState<{ pageId: string; rect: DOMRect } | null>(null);
  useEffect(() => {
    if (!(toolsOpen && editable && shown)) return undefined;
    let frameId = 0;
    const onMove = (event: PointerEvent) => {
      if (event.buttons) return;
      const target = event.target as Element | null;
      if (target?.closest?.("[data-window-anchor]")) return;
      cancelAnimationFrame(frameId);
      frameId = requestAnimationFrame(() => {
        const node = target?.closest?.(".wm-window[data-page-id]");
        if (!(node instanceof HTMLElement) || !node.dataset.pageId) {
          setHoverWindow((now) => (now ? null : now));
          return;
        }
        const rect = node.getBoundingClientRect();
        setHoverWindow((now) =>
          now && now.pageId === node.dataset.pageId && Math.abs(now.rect.x - rect.x) < 1 && Math.abs(now.rect.y - rect.y) < 1 && Math.abs(now.rect.width - rect.width) < 1 ? now : { pageId: node.dataset.pageId as string, rect },
        );
      });
    };
    document.addEventListener("pointermove", onMove, true);
    return () => {
      cancelAnimationFrame(frameId);
      document.removeEventListener("pointermove", onMove, true);
    };
  }, [editable, shown, toolsOpen]);

  
  // Shift needed (the drag panned, and its glide threw the board out of sight); with Shift it adds to the selection ----
  const [marquee, setMarquee] = useState<CanvasRect | null>(null);
  useEffect(() => {
    if (!shown) return undefined;
    const viewport = document.querySelector<HTMLElement>("[data-testid='notebook-canvas-viewport']");
    if (!viewport) return undefined;
    const onDown = (event: PointerEvent) => {
      if (event.button !== 0 || tool !== "select" || canvasPointerTool() === "pan") return;
      const target = event.target as Element | null;
      // (the canvas's own bars, its home card, a window with its resize edges, a page card: theirs -- a window's edges
      
      // (and a line: the canvas's lines lie over the surface, their hit paths take their own presses)
      if (target?.closest?.(`${CANVAS_CHROME}, ${CANVAS_WINDOW}, .wm-canvas-home, [data-page-card], [data-wire-handle], [data-board-connector], .wm-connection, .wm-edge-layer, .wm-minimized-tray, [data-workspace-sidebar], button, a, input, select, textarea, [role='button']`)) return;
      const hit = target?.closest?.("[data-board-id], [data-whiteboard-toolbar]");
      // inside a frame's empty body a marquee starts too -- its body itself, not what stands on it: its title bar moves
      
      if (hit && !(hit.getAttribute("data-board-kind") === "frame" && target === hit)) return;
      event.preventDefault();
      event.stopPropagation();
      const root = rootRef.current?.getBoundingClientRect();
      if (!root) return;
      const start = toWorld(event.clientX, event.clientY);
      const startClient = { x: event.clientX, y: event.clientY };
      // (with Shift, what was selected when the drag began: the press has already cleared it, "a press anywhere else")
      const adding = event.shiftKey ? [...selectionRef.current] : null;
      const endGesture = beginCanvasGesture();
      let area: CanvasRect = { x: start.x, y: start.y, width: 0, height: 0 };
      const onMove = (move: PointerEvent) => {
        const at = toWorld(move.clientX, move.clientY);
        area = { x: Math.min(start.x, at.x), y: Math.min(start.y, at.y), width: Math.abs(at.x - start.x), height: Math.abs(at.y - start.y) };
        setMarquee({
          x: Math.min(startClient.x, move.clientX),
          y: Math.min(startClient.y, move.clientY),
          width: Math.abs(move.clientX - startClient.x),
          height: Math.abs(move.clientY - startClient.y),
        });
      };
      const onUp = () => {
        window.removeEventListener("pointermove", onMove, true);
        window.removeEventListener("pointerup", onUp, true);
        endGesture();
        setMarquee(null);
        const taken = store.order().filter((id) => {
          const element = store.get(id);
          return element && !isWire(element) && element.kind !== "group" && element.data.layer !== "background" && !isPageCardElement(element) && marqueeTakes(element, area);
        });
        // a line comes too when both its ends are in the box (a thing taken, or a free end inside it), as AFFiNE's and
        
        const takenSet = new Set(taken);
        const endIn = (end: unknown) => {
          const value = (end ?? {}) as { element?: unknown; point?: unknown };
          if (typeof value.element === "string") return takenSet.has(value.element);
          if (Array.isArray(value.point)) {
            const [px, py] = value.point.map(Number);
            return px! >= area.x && px! <= area.x + area.width && py! >= area.y && py! <= area.y + area.height;
          }
          return false;
        };
        const lines = store.order().filter((id) => {
          const line = wireOf(store.get(id));
          return Boolean(line) && store.get(id)?.data.layer !== "background" && endIn(line!.data.from) && endIn(line!.data.to);
        });
        const took = [...taken, ...lines].flatMap((id) => membersOf(topOf(id)));
        setSelection(new Set([...(adding ?? []), ...took]));
      };
      window.addEventListener("pointermove", onMove, true);
      window.addEventListener("pointerup", onUp, true);
    };
    viewport.addEventListener("pointerdown", onDown, true);
    return () => viewport.removeEventListener("pointerdown", onDown, true);
  }, [membersOf, shown, store, tool, toWorld, topOf]);

  // ---- moving and sizing -------------------------------------------------------------------
  const onItemPointerDown = useCallback(
    (event: React.PointerEvent, id: string) => {
      if (event.button !== 0) return;
      // while writing in a note its words take the press; its border moves it (D), the writing goes on
      if (editing === id && (event.target as Element | null)?.closest?.("[contenteditable='true']")) return;
      event.stopPropagation();
      // A card is moved by its title bar only (CONTRACTS §11.6): its body is the object's -- an
      // active card's editor gets every press, an inactive card's body a click that selects it.
      const target = event.target as Element | null;
      const card = store.get(id)?.kind === "card";
      // (the title is both: a click opens the original, a drag moves the card -- as in a document)
      const control = target?.closest?.(".mr-object__menu, .mr-object__action");
      const onHead = Boolean(target?.closest?.(".mr-object__head")) && !control;
      if (card && (target?.closest?.("[data-mr-active]") || control)) return;
      if (card && !onHead) {
        if (!selection.has(id)) setSelection(new Set([id]));
        return;
      }
      let ids: string[];
      // an element of a group is picked with its whole (outermost) group
      const picked = membersOf(topOf(id));
      if (event.shiftKey) {
        const next = new Set(selection);
        const on = !next.has(id);
        for (const each of picked) {
          if (on) next.add(each);
          else next.delete(each);
        }
        setSelection(next);
        return;
      }
      // a SmartArt already selected: a press on one of its shapes selects that shape (not a move); elsewhere on it,
      // the graphic again
      if (store.get(id)?.kind === "smartart" && selection.size === 1 && selection.has(id)) {
        const item = target?.closest?.("[data-smartart-item]")?.getAttribute("data-smartart-item");
        if (item !== null && item !== undefined && Number.isInteger(Number(item))) {
          setSmartArtNode({ id, item: Number(item) });
          return;
        }
        setSmartArtNode(null);
      }
      // a deck SmartArt (CANVAS-PPT-PORT P2), PowerPoint's: the first press picks the graphic, a press on one of its
      // shapes once the graphic (or a shape of it) is selected picks that shape -- to move, format or write in
      const graphic = store.get(topOf(id));
      const inGraphic = graphic && graphic.id !== id && graphic.kind === "group" && Boolean(graphic.data.smartart);
      const graphicPicked = inGraphic && (selection.has(graphic.id) || [...selection].some((each) => store.get(each)?.group_id === graphic.id));
      // the graphic's frame (its frame member, drawn by nothing) is the graphic's own, as PowerPoint's SmartArt frame:
      // a press on it, between the shapes, is a press on the whole graphic -- never a pick of the frame alone, which a
      
      const framePress = Boolean(inGraphic && isSmartArtFrameElement(store, store.get(id)));
      if (inGraphic && store.editable) {
        // a frame taken away so before this: seated round the graphic's shapes again (what the board learned, quietly)
        const repair = smartArtFrameRepairOps(store, graphic.id);
        if (repair.length) store.performQuiet(repair);
      }
      
      // a press that does not move picks the shape under it (PowerPoint's second click), to move, format or write in
      const graphicWhole = inGraphic && (framePress || (graphicPicked && (selection.has(graphic.id) || picked.every((each) => each === graphic.id || selection.has(each)))));
      let pickOnClick: string | null = null;
      if (graphicWhole) {
        ids = picked;
        pickOnClick = framePress ? null : id;
        if (!selection.has(graphic.id)) setSelection(new Set(ids));
      } else if (inGraphic && graphicPicked && !(selection.size === 1 && selection.has(id))) {
        ids = [id];
        setSelection(new Set(ids));
      } else if (selection.has(id)) ids = [...selection];
      else {
        ids = picked;
        setSelection(new Set(ids));
      }
      // a group moves with all it holds, however it was selected (a graphic selected by its group alone moved its
      // frame and left its shapes where they were)
      ids = [...new Set(ids.flatMap((each) => (store.get(each)?.kind === "group" ? membersOf(each) : [each])))];
      // a SmartArt shape moves with its words (a label stands for its shape, interaction-model): pressed on its
      
      ids = [...new Set(ids.flatMap((each) => smartArtItemPartners(store, each)))];
      if (!store.editable) return;
      // Arrange > Lock: a locked thing is selected, never moved (PowerPoint's)
      if (ids.some((each) => store.get(each)?.data.lock === true)) return;
      const root = rootRef.current;
      if (!root) return;
      const { scale } = frame();
      const startX = event.clientX;
      const startY = event.clientY;
      const moving = ids
        .map((each) => ({ id: each, element: store.get(each), node: boardNode(each) }))
        .filter((item): item is { id: string; element: BoardElement; node: HTMLElement } => Boolean(item.element && item.node));
      // a frame carries what it holds (as AFFiNE's and Miro's do): the frames inside it, and its pages' cards and
      
      const carried = carriedByFrames(moving.map((item) => item.element));
      for (const element of carried.frames) moving.push({ id: element.id, element, node: boardNode(element.id) ?? document.createElement("div") });
      const followCards = carried.pages.size
        ? [...carried.pages].flatMap((pageId) => {
            const cardId = pageMapRef.current?.elementOf(pageId);
            const card = cardId ? store.get(cardId) : undefined;
            return card && !moving.some((item) => item.id === card.id) ? [{ pageId, element: card }] : [];
          })
        : [];
      const followWindows = carried.pages.size
        ? windowActions.readWindows().flatMap((each) => {
            const pageId = each.meta?.pageId;
            const box = pageId && carried.pages.has(pageId) ? windowActions.readWindowFrame(each.id) : null;
            return box ? [{ id: each.id, x: box.x, y: box.y, node: document.querySelector<HTMLElement>(`.wm-window[data-window-id="${CSS.escape(each.id)}"]`) }] : [];
          })
        : [];
      const followNodes = () => [
        ...followCards.map((card) => document.querySelector<HTMLElement>(`[data-page-card="${CSS.escape(card.pageId)}"]`)),
        ...followWindows.map((each) => each.node),
      ].filter((node): node is HTMLElement => Boolean(node));
      const releaseFollowers = () => {
        followRef.current = null;
        const nodes = followNodes();
        // after the places are written (the next frame draws them there), never a frame back where they were
        requestAnimationFrame(() => requestAnimationFrame(() => nodes.forEach((node) => node.style.removeProperty("translate"))));
      };
      let dx = 0;
      let dy = 0;
      let moved = false;
      const movingIds = new Set(moving.map((item) => item.id));
      movingRef.current = movingIds;
      // alignment: the moving boxes snap to the edges and centres of what is near them
      const movingBox = unionRect(moving.filter((item) => !isWire(item.element) && item.element.kind !== "group").map((item) => toRect(item.element.xywh)));
      const others = store
        .order()
        .filter((each) => !movingIds.has(each))
        .map((each) => store.get(each) as BoardElement)
        .filter((element) => !isWire(element) && element.kind !== "group")
        .map((element) => toRect(element.xywh));
      const candidates = movingBox ? nearby(others, movingBox, 2000) : [];
      let edgeFrame: number | null = null;
      const drawGuides = (guides: { x?: number; y?: number }[]) => {
        const host = guidesRef.current;
        if (!host) return;
        host.replaceChildren(
          ...guides.map((guide) => {
            const line = document.createElement("div");
            line.className = guide.x !== undefined ? styles.guideV : styles.guideH;
            if (guide.x !== undefined) {
              line.style.left = `${guide.x}px`;
              line.style.top = `${(movingBox?.y ?? 0) - 1000}px`;
            } else {
              line.style.top = `${guide.y}px`;
              line.style.left = `${(movingBox?.x ?? 0) - 1000}px`;
            }
            return line;
          }),
        );
      };
      const endGesture = beginCanvasGesture();
      const onMove = (move: PointerEvent) => {
        dx = (move.clientX - startX) / scale;
        dy = (move.clientY - startY) / scale;
        if (!moved && Math.hypot(move.clientX - startX, move.clientY - startY) < 3) return;
        moved = true;
        if (movingBox && !(move.metaKey || move.ctrlKey)) {
          const snapped = snap(movingBox, dx, dy, candidates, 6 / scale);
          dx = snapped.dx;
          dy = snapped.dy;
          drawGuides(snapped.guides);
        } else drawGuides([]);
        liveOffset.current = { ids: movingIds, dx, dy };
        if (carried.pages.size) {
          followRef.current = { pages: carried.pages, dx, dy };
          for (const node of followNodes()) node.style.translate = `${dx}px ${dy}px`;
        }
        if (edgeFrame === null) {
          edgeFrame = requestAnimationFrame(() => {
            edgeFrame = null;
            publishEdges();
          });
        }
        for (const item of moving) {
          const [x, y, w, h] = item.element.xywh;
          liveGeometry.set(item.id, [x + dx, y + dy, w, h]);
          room.sendFrame(item.id, [x + dx, y + dy, w, h]);
        }
      };
      const onUp = () => {
        window.removeEventListener("pointermove", onMove);
        window.removeEventListener("pointerup", onUp);
        window.removeEventListener("pointercancel", onUp);
        endGesture();
        movingRef.current = new Set();
        drawGuides([]);
        if (edgeFrame !== null) cancelAnimationFrame(edgeFrame);
        liveOffset.current = null;
        if (!moved) {
          for (const { id: each } of moving) liveGeometry.set(each, null);
          if (carried.pages.size) releaseFollowers();
          if (pickOnClick) setSelection(new Set([pickOnClick]));
          return;
        }
        // the press that moved the card is not also a click on its title (which opens the original)
        const swallow = (click: MouseEvent) => click.stopPropagation();
        window.addEventListener("click", swallow, { capture: true, once: true });
        window.setTimeout(() => window.removeEventListener("click", swallow, { capture: true }), 60);
        for (const { id: each, element } of moving) {
          const [x, y, w, h] = element.xywh;
          room.sendFrame(each, [Math.round(x + dx), Math.round(y + dy), w, h], true);
        }
        store.perform([
          ...moving.map(({ element }) => movedOp(store, element, dx, dy)),
          // a SmartArt's frame takes in a shape moved out of it (PowerPoint's graphic frame grows), in the same step
          ...smartArtFramesAfterMove(
            store,
            new Map(moving.map(({ id: each, element }) => [each, [Math.round(element.xywh[0] + dx), Math.round(element.xywh[1] + dy), element.xywh[2], element.xywh[3]] as XYWH])),
          ),
          // the cards a frame carried, in the same step
          ...followCards.map(({ element }) => ({
            op: "patch" as const,
            id: element.id,
            set: { xywh: [Math.round(element.xywh[0] + dx), Math.round(element.xywh[1] + dy), element.xywh[2], element.xywh[3]] as XYWH },
          })),
        ]);
        // and its windows, through the canvas's own moves
        for (const each of followWindows) canvasWindowOps()?.move(each.id, Math.round(each.x + dx), Math.round(each.y + dy));
        if (carried.pages.size) releaseFollowers();
        // the value kept is the last frame's (both rounded alike): the drawing does not move on release
        for (const { id: each } of moving) liveGeometry.set(each, null);
        publishEdges();
      };
      window.addEventListener("pointermove", onMove);
      window.addEventListener("pointerup", onUp);
      window.addEventListener("pointercancel", onUp);
    },
    [boardNode, carriedByFrames, editing, frame, liveGeometry, membersOf, publishEdges, room, selection, store, topOf, windowActions],
  );

  const onResizePointerDown = useCallback(
    (event: React.PointerEvent, id: string, corner: ResizeCorner = "se") => {
      if (event.button !== 0 || !store.editable) return;
      event.stopPropagation();
      event.preventDefault();
      const element = store.get(id);
      const node = boardNode(id);
      if (!element || !node || element.data.lock === true) return;
      const { scale } = frame();
      const startX = event.clientX;
      const startY = event.clientY;
      const [x0, y0, w0, h0] = element.xywh;
      
      const graphicMembers = element.kind === "group" && element.data.smartart ? smartArtMembers(store, id) : [];
      // any corner (D, owner's sticky audit): the opposite corner stays where it is; a side handle moves its side only
      const west = corner === "nw" || corner === "sw" || corner === "w";
      const north = corner === "nw" || corner === "ne" || corner === "n";
      const edge = corner.length === 1;
      const alongX = !edge || corner === "e" || corner === "w";
      const alongY = !edge || corner === "n" || corner === "s";
      let x = x0;
      let y = y0;
      let w = w0;
      let h = h0;
      const endGesture = beginCanvasGesture();
      let edgeFrame: number | null = null;
      const onMove = (move: PointerEvent) => {
        const dx = (move.clientX - startX) / scale;
        const dy = (move.clientY - startY) / scale;
        w = alongX ? Math.max(element.kind === "card" ? 160 : MIN_SIZE, w0 + (west ? -dx : dx)) : w0;
        if (element.kind === "card") {
          // the object keeps its proportion: the width decides, the height is the card's own
          h = node.getBoundingClientRect().height / scale;
        } else {
          h = alongY ? Math.max(MIN_SIZE, h0 + (north ? -dy : dy)) : h0;
          if (resizeKeepsAspect(corner, keepsRatioAtCorners(element), move.shiftKey) && w0 > 0 && h0 > 0) {
            // proportional: the side the pointer took further decides, as PowerPoint's corner of a locked picture
            const factor = Math.max(MIN_SIZE / Math.min(w0, h0), Math.max(w / w0, h / h0));
            w = w0 * factor;
            h = h0 * factor;
          }
        }
        x = west ? x0 + w0 - w : x0;
        y = north && element.kind !== "card" ? y0 + h0 - h : y0;
        liveGeometry.set(id, [x, y, w, h]);
        // a SmartArt graphic resized whole: its shapes drawn scaled with it until it is laid out again
        for (const member of graphicMembers) liveGeometry.set(member.id, scaledMemberBox(member.xywh, element.xywh, [x, y, w, h]));
        if (edgeFrame === null) {
          edgeFrame = requestAnimationFrame(() => {
            edgeFrame = null;
            publishEdges();
          });
        }
        room.sendFrame(id, [x, y, w, h]);
      };
      movingRef.current = new Set([id]);
      const onUp = () => {
        window.removeEventListener("pointermove", onMove);
        window.removeEventListener("pointerup", onUp);
        window.removeEventListener("pointercancel", onUp);
        endGesture();
        movingRef.current = new Set();
        if (edgeFrame !== null) cancelAnimationFrame(edgeFrame);
        const final: XYWH = [Math.round(x), Math.round(y), Math.round(w), Math.round(h)];
        room.sendFrame(id, final, true);
        const changed = !(final[0] === x0 && final[1] === y0 && final[2] === w0 && final[3] === h0);
        if (graphicMembers.length) {
          const settle = () => {
            liveGeometry.set(id, null);
            for (const member of graphicMembers) liveGeometry.set(member.id, null);
            publishEdges();
          };
          if (!changed) {
            settle();
            return;
          }
          // laid out again by the shared engine in the new frame (its words fitted as one); if it cannot, scaled
          void resizeDeckSmartArt(store, id, final, topKey)
            .then(async (done) => {
              if (done || !store.editable) return;
              const { scaleSlideSizeBlockFonts } = await import("@/lib/presentation-slide-size");
              const ops = smartArtScaledOps(store, id, final, (block, factor) => scaleSlideSizeBlockFonts(block, factor));
              if (ops.length) store.perform(ops);
            })
            .finally(settle);
          return;
        }
        if (changed) store.perform([{ op: "patch", id, set: { xywh: final } }]);
        liveGeometry.set(id, null);
        publishEdges();
      };
      window.addEventListener("pointermove", onMove);
      window.addEventListener("pointerup", onUp);
      window.addEventListener("pointercancel", onUp);
    },
    [frame, liveGeometry, publishEdges, room, store, topKey],
  );

  // the selection's context bar comes and goes with the shared menu motion (office-menu 150 / 110 ms)
  const contextBar = useMenuPresence(shown && selection.size > 0);
  
  // ribbon, not a panel of the pen's own): it takes the context ribbon's place, its anchor and its popups' layer
  const drawRibbon = boardDrawRibbonShown({ toolsOpen, editable, shown, tool });
  // the deck's own objects (CANVAS-PPT-PORT): read once, when the board is mounted
  const [pptObjects] = useState(() => boardPptObjects() && !legacyViewOn());
  const selectOne = useCallback((id: string) => setSelection(new Set([id])), []);
  // the Equation tab stands at the bottom: the context bar gives way to it (CANVAS-PPT-PORT P1)
  const equationTab = useSyncExternalStore(subscribeCanvasEquationState, () => canvasEquationState().tab, () => false);
  // the context bars' menus, palettes and dialogs open in a layer of their own over the bars (which stand at 3100): portalled
  
  // Horizontal could not be pressed)
  const [contextPopups, setContextPopups] = useState<HTMLDivElement | null>(null);
  
  
  const dockPanel = useSyncExternalStore(subscribeCanvasDockPanel, canvasDockPanelOpen, () => false);
  const ribbonElements = useMemo(() => {
    if (selection.size === 0) return null;
    // a deck SmartArt (its members or itself) is formatted by the SmartArt ribbon, read as a canvas SmartArt (P2)
    const deckArt = pptObjects ? deckSmartArtOf(store, selection) : null;
    if (deckArt) return { kind: "smartart" as const, elements: [smartArtRibbonView(deckArt.group, deckArt.members)] };
    // a deck shape is formatted by the Shape Format ribbon, read as a canvas shape (CANVAS-PPT-PORT P1)
    return formattedSelection([...selection].map((id) => store.get(id)).filter((element): element is BoardElement => Boolean(element)));
    // (read again whenever the board changes: `order` is new then)
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [selection, store, order, pptObjects]);
  
  const selectedLineEnds = useMemo(() => {
    const lines = [...selection].map((id) => store.get(id));
    if (!lines.length || !lines.every((line) => isConnectorBlock(line))) return undefined;
    const values = lines.map((line) => connectorLineEnds(line));
    const value = values.every((each) => JSON.stringify(each) === JSON.stringify(values[0])) ? (values[0] ?? null) : null;
    
    const kinds = lines.map((line) => shapeKindOfLine(line));
    return {
      value,
      kind: kinds.every((each) => each === kinds[0]) ? (kinds[0] ?? undefined) : undefined,
      onChange: (next: { headEnd: string; tailEnd: string }) => {
        if (!store.editable) return;
        const ops: BoardOp[] = [];
        for (const id of selection) {
          const line = store.get(id);
          if (line && isConnectorBlock(line) && line.data.lock !== true) ops.push({ op: "patch", id, set: { data: connectorLineEndsData(line, next) } });
        }
        if (ops.length) store.perform(ops);
      },
    };
    // (read again whenever the board changes: `order` is new then)
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [selection, store, order]);
  
  // selection), kept there as the dock moves (the sidebar, the window resized)
  // It is placed as the dock is (the canvas's middle, moved by half the sidebar's reach) and glides the same way
  // when the sidebar opens or narrows: the same transform, the sidebar's own curve and time.
  const [barAnchor, setBarAnchor] = useState<{ left: number; offset: number; bottom: number; width: number } | null>(null);
  // the dock comes after the first screen (530cd28ddde, CONTRACTS 11.2.2): a bar or ribbon opened before it -- the
  // page's first press selected something -- is placed again the moment the dock is there
  const dockPresent = useSyncExternalStore(subscribeCanvasDock, canvasDockPresent, () => false);
  useEffect(() => {
    if (!contextBar.mounted && !drawRibbon) return undefined;
    const dock = document.querySelector<HTMLElement>("[data-testid='canvas-dock']");
    const host = dock?.offsetParent as HTMLElement | null;
    if (!dock || !host) {
      setBarAnchor(null);
      return undefined;
    }
    const place = () => {
      const area = host.getBoundingClientRect();
      const covered = Number.parseFloat(getComputedStyle(dock).getPropertyValue("--canvas-dock-covered-left")) || 0;
      setBarAnchor({ left: Math.round(area.left + area.width / 2), offset: Math.round(covered / 2), bottom: Math.round(window.innerHeight - area.bottom + 14 + dock.offsetHeight + 8), width: Math.round(Math.min(area.right, window.innerWidth) - Math.max(area.left, 0) - covered) });
    };
    place();
    const resized = typeof ResizeObserver !== "undefined" ? new ResizeObserver(place) : null;
    resized?.observe(host);
    // the sidebar's reach is the variable on the dock's wrapper: told the moment it changes
    const reach = dock.parentElement ? new MutationObserver(place) : null;
    if (dock.parentElement) reach?.observe(dock.parentElement, { attributes: true, attributeFilter: ["style"] });
    window.addEventListener("resize", place);
    return () => {
      resized?.disconnect();
      reach?.disconnect();
      window.removeEventListener("resize", place);
    };
  }, [contextBar.mounted, drawRibbon, dockPresent]);

  // the canvas with elements on it is not empty: the notebook's home card gives way (WindowCanvas)
  const occupiedNow = shown && order.length > 0;
  useEffect(() => {
    setBoardOccupied(occupiedNow);
  }, [occupiedNow]);
  useEffect(() => () => setBoardOccupied(false), []);

  // ---- commands on the selection -------------------------------------------------------------
  const selected = useCallback(() => [...selection].filter((id) => store.get(id)), [selection, store]);
  const removeSelection = useCallback(() => {
    // (a locked thing is not deleted until it is unlocked)
    const ids = selected().filter((id) => store.get(id)?.data.lock !== true);
    // shapes of a deck SmartArt (not the graphic): their points taken out and the rest laid out again, PowerPoint's
    const art = pptObjects && ids.length ? deckSmartArtOf(store, ids) : null;
    if (art && !ids.includes(art.group.id) && store.editable) {
      const groupId = art.group.id;
      setSelection(new Set([groupId, ...art.members.map((member) => member.id)]));
      void deleteDeckSmartArtShapes(store, groupId, ids, topKey).then((done) => {
        if (!done && store.editable) store.perform(deletionOps(store, ids.filter((id) => store.get(id))));
        setSelection(new Set(wholeGraphicIds(store, smartArtMembers(store, groupId).map((member) => member.id))));
      });
      return;
    }
    // with what it takes along: a group's members, the connectors to anything deleted (one step of the undo)
    if (ids.length) store.perform(deletionOps(store, ids));
    setSelection(new Set());
  }, [pptObjects, selected, store, topKey]);
  // ---- the right-click menu of an element: it is selected (with its group), the menu acts on the selection ----
  const [itemMenu, setItemMenu] = useState<{ x: number; y: number } | null>(null);
  const [convertLayouts, setConvertLayouts] = useState<typeof import("@/lib/presentation-convert-to-smartart") | null>(null);
  // the canvas's Selection Pane (the board's things and the windows), and a window's title bar menu (unified-z.ts)
  const [selectionPaneOpen, setSelectionPaneOpen] = useState(false);
  // a window's place in the canvas's one stacking order, in its title-bar menu's lower group (CONTRACTS §11.3c; the
  // page's own commands above): Bring Forward / to Front, Send Backward / to Back, past the board's things too
  useTitlebarMenuItems({
    id: "whiteboard-stacking",
    group: "arrange",
    items: (context) =>
      (
        [
          ["bringForward", "presentation.contextMenu.bringForward"],
          ["bringToFront", "presentation.contextMenu.bringToFront"],
          ["sendBackward", "presentation.contextMenu.sendBackward"],
          ["sendToBack", "presentation.contextMenu.sendToBack"],
        ] as const
      ).map(([action, key]) => ({
        id: action,
        label: t(key),
        testId: `window-stack-menu-${action}`,
        onSelect: () => stackSelection(action, [{ kind: "window", id: context.windowId }]),
      })),
  });
  /** A right click on the canvas over the board's backdrop: its menu (unlock it). */
  const [backdropMenu, setBackdropMenu] = useState<{ x: number; y: number; id: string } | null>(null);
  const setBackground = useCallback(
    (ids: readonly string[], on: boolean) => {
      const ops: BoardOp[] = ids
        .filter((id) => { const e = store.get(id); return e && !isWire(e) && e.kind !== "group" && (e.data.layer === "background") !== on; })
        .map((id) => ({ op: "patch", id, set: { data: { layer: on ? "background" : null } } }));
      store.perform(ops);
      if (on) setSelection(new Set());
      else setSelection(new Set(ids));
    },
    [store],
  );
  useEffect(() => {
    if (!editable || !shown) return undefined;
    const onContextMenu = (event: MouseEvent) => {
      const target = event.target as Element | null;
      if (!target?.closest?.("[data-testid='notebook-canvas-viewport']")) return;
      if (target.closest(`${CANVAS_CHROME}, ${CANVAS_WINDOW}, [data-board-id]`)) return;
      const at = toWorld(event.clientX, event.clientY);
      const order_ = store.order();
      for (let index = order_.length - 1; index >= 0; index -= 1) {
        const element = store.get(order_[index] as string);
        if (!element || element.data.layer !== "background") continue;
        const [x, y, w, h] = element.xywh;
        if (at.x >= x && at.x <= x + w && at.y >= y && at.y <= y + h) {
          event.preventDefault();
          event.stopPropagation();
          setBackdropMenu({ x: event.clientX, y: event.clientY, id: element.id });
          return;
        }
      }
    };
    document.addEventListener("contextmenu", onContextMenu, true);
    return () => document.removeEventListener("contextmenu", onContextMenu, true);
  }, [editable, shown, store, toWorld]);
  // ---- sub-pages on the canvas (SUBPAGES-ON-CANVAS-DESIGN): cards kept on this device, the tree's lines ----------
  
  const pageMap = useMemo(() => new SharedPageMap(store, notebookId, newElementId), [notebookId, store]);
  pageMapRef.current = pageMap;
  useEffect(() => () => pageMap.dispose(), [pageMap]);
  // a map this device kept before (PageMapStore, localStorage) goes onto the board once, then is gone
  useEffect(() => {
    let done = false;
    const migrate = () => {
      if (done || store.revision === null || !store.editable) return;
      done = true;
      const local = new PageMapStore(notebookId);
      const kept = Object.entries(local.all()).filter(([pageId]) => !pageMap.get(pageId));
      if (kept.length) pageMap.perform(Object.fromEntries(kept));
      try {
        window.localStorage.removeItem(`mrai.mrnote-workspace.canvas.page-map.${notebookId}`);
      } catch {
        // private mode: nothing kept
      }
    };
    migrate();
    const off = store.subscribe(migrate);
    return off;
  }, [notebookId, pageMap, store]);
  const publishedList = useSyncExternalStore(subscribePageChildren, publishedPages, publishedPages);
  const pageInfo = useMemo(() => new Map<string, PageInfo>(publishedList.map((page) => [page.id, page])), [publishedList]);
  const [pageSelected, setPageSelected] = useState<string | null>(null);
  const { openWindow, focusWindow } = useWindowManagerActions();
  /** A page's box on the canvas now: its card, else its window. */
  const pageRect = useCallback(
    (pageId: string): CanvasRect | null => {
      const place = pageMap.get(pageId);
      if (place) return { x: place.x, y: place.y, width: place.w, height: place.h };
      return windowRect(pageId);
    },
    [pageMap, windowRect],
  );
  const expandSubpages = useCallback(
    (pageId: string, all: boolean) => {
      const parent = pageRect(pageId);
      if (!parent) return;
      const pages = publishedPages();
      const childrenOf = (id: string): string[] => pages.filter((page) => page.parent_page_id === id).map((page) => page.id);
      let budget = 200;
      const tree = (id: string, level: number): PageTreeNode[] =>
        childrenOf(id).flatMap((child) => (budget-- > 0 ? [{ id: child, children: level < (all ? 4 : 1) ? tree(child, level + 1) : [] }] : []));
      const children = tree(pageId, 1);
      if (!children.length) return;
      const occupied: CanvasRect[] = [
        ...[...document.querySelectorAll<HTMLElement>(".wm-window[data-page-id]")].map((node) => windowRect(node.dataset.pageId as string)).filter((rect): rect is CanvasRect => Boolean(rect)),
        ...store.order().map((id) => store.get(id)).filter((element): element is BoardElement => Boolean(element) && !isWire(element)).map((element) => toRect(element.xywh)),
        ...Object.values(pageMap.all()).map((place) => ({ x: place.x, y: place.y, width: place.w, height: place.h })),
      ].filter((rect) => !(rect.x === parent.x && rect.y === parent.y));
      const placed = new Set(Object.keys(pageMap.all()).concat([...document.querySelectorAll<HTMLElement>(".wm-window[data-page-id]")].map((node) => node.dataset.pageId as string)));
      const rects = layoutChildTree(parent, children, { depth: all ? 4 : 1, occupied, placed });
      const changes: Record<string, { x: number; y: number; w: number; h: number; view: "card"; expandedFrom: string }> = {};
      for (const [id, rect] of Object.entries(rects)) changes[id] = { x: rect.x, y: rect.y, w: rect.width, h: rect.height, view: "card", expandedFrom: pageId };
      if (Object.keys(changes).length) {
        // each grows out of the parent's right edge, in turn (none with reduced motion)
        markGrowing(Object.keys(changes), { x: parent.x + parent.width, y: parent.y + parent.height / 2 });
        pageMap.perform(changes);
        // one step: undone from the notice too, as the canvas's spread is (the same notice)
        toast({
          description: t("mrnoteWorkspace.whiteboard.subpagesExpanded", { count: Object.keys(changes).length }),
          action: (
            <ToastAction altText={t("mrnoteWorkspace.canvasDock.spreadUndo")} onClick={() => pageMap.undo()} data-testid="whiteboard-subpages-undo">
              {t("mrnoteWorkspace.canvasDock.spreadUndo")}
            </ToastAction>
          ),
        });
      }
    },
    [pageMap, pageRect, store, t, windowRect],
  );
  const collapseSubpages = useCallback(
    (pageId: string) => {
      // the cards this page's expanding made, and theirs below them (a card placed by hand stays)
      const gone = new Set<string>();
      let grew = true;
      const places = pageMap.all();
      while (grew) {
        grew = false;
        for (const [id, place] of Object.entries(places)) {
          if (!gone.has(id) && place.expandedFrom && (place.expandedFrom === pageId || gone.has(place.expandedFrom))) {
            gone.add(id);
            grew = true;
          }
        }
      }
      if (!gone.size) return;
      const parent = pageRect(pageId);
      const done = () => pageMap.perform(Object.fromEntries([...gone].map((id) => [id, null])));
      // back into the parent's right edge, then gone (at once with reduced motion)
      if (parent) void shrinkCards([...gone], { x: parent.x + parent.width, y: parent.y + parent.height / 2 }).then(done);
      else done();
    },
    [pageMap, pageRect],
  );
  useEffect(() => {
    // the cards are the board's elements: a request waits until the board is read and can be written (a layer just
    // loaded for the request has not read it yet)
    const take = () => {
      if (store.revision === null || !store.editable) return;
      for (const request of takeSubpages()) {
        if (request.action === "expand") expandSubpages(request.pageId, request.all);
        else collapseSubpages(request.pageId);
      }
    };
    take();
    const offStore = store.subscribe(take);
    const offRequests = subscribeSubpages(take);
    return () => {
      offStore();
      offRequests();
    };
  }, [collapseSubpages, expandSubpages, store]);
  const openPageCard = useCallback(
    (pageId: string, place: { x: number; y: number }) => {
      // a tab's card (the switch from the tabs made it): its own window comes back where the card is, the card goes
      if (tabCardPages(notebookId).has(pageId)) {
        setTabCardPages(notebookId, [], [pageId]);
        pageMap.perform({ [pageId]: null });
        const own = windowActions.readWindows().find((each) => each.type === "note" && each.meta?.pageId === pageId);
        const ops = canvasWindowOps();
        if (own && ops) {
          ops.move(own.id, Math.round(place.x), Math.round(place.y));
          if (own.minimized) ops.lifecycle(own.id, "restore");
          focusWindow(own.id);
          return;
        }
      }
      const page = pageInfo.get(pageId);
      const meta = { notebookId, pageId, pageType: page?.page_type || "document" };
      const size = windowSizeForContent("note", meta);
      openWindow({ type: "note", title: page?.title || t("common.untitled"), meta, frame: { x: place.x, y: place.y, width: size.width, height: size.height } });
    },
    [focusWindow, notebookId, openWindow, pageInfo, pageMap, t, windowActions],
  );
  const newChildPage = useCallback(
    async (pageId: string) => {
      const parent = pageInfo.get(pageId);
      try {
        const page = await notebookSDK.createPage(notebookId, { title: t("common.untitled"), page_type: (parent?.page_type || "document") as PageType, parent_page_id: pageId });
        dispatchNotebookPagesChanged(notebookId);
        const from = pageRect(pageId);
        if (!from) return;
        const siblings = Object.entries(pageMap.all()).filter(([, place]) => place.expandedFrom === pageId);
        const low = siblings.reduce((y, [, place]) => Math.max(y, place.y + place.h + 24), from.y);
        const size = PAGE_CARD_SIZE.card;
        pageMap.perform({ [page.id]: { x: Math.round(from.x + from.width + 96), y: Math.round(siblings.length ? low : from.y), w: size.w, h: size.h, view: "card", expandedFrom: pageId } });
        setPageSelected(page.id);
      } catch {
        // the sidebar's own create reports failures; nothing placed
      }
    },
    [notebookId, pageInfo, pageMap, pageRect, t],
  );
  
  // (its nearest ancestor there), parent to child; a card being carried by its frame where it is shown; none while
  // the Lines menu has them off, none to a page folded into its folder's card
  const publishTreeEdges = useCallback((): BoardEdge[] => {
    if (!pageLinesShown()) return [];
    const hidden = hiddenPagesRef.current;
    const follow = followRef.current;
    const rects = new Map<string, CanvasRect>();
    for (const [id, place] of Object.entries(pageMap.all())) {
      if (hidden.has(id)) continue;
      const shift = follow?.pages.has(id) ? follow : null;
      rects.set(id, { x: place.x + (shift?.dx ?? 0), y: place.y + (shift?.dy ?? 0), width: place.w, height: place.h });
    }
    for (const node of document.querySelectorAll<HTMLElement>(".wm-window[data-page-id]")) {
      const id = node.dataset.pageId;
      if (!id || rects.has(id) || hidden.has(id)) continue;
      const rect = windowRect(id);
      if (rect) rects.set(id, rect);
    }
    return pageTreeEdges(rects, (id) => pageInfo.get(id)?.parent_page_id ?? null);
  }, [pageInfo, pageMap, windowRect]);
  useEffect(() => {
    treeEdgesRef.current = publishTreeEdges;
    publishEdges();
    const offLines = subscribePageLinesShown(publishEdges);
    const offFolders = subscribeFolderFrames(publishEdges);
    const offMap = pageMap.subscribe(() => publishEdges());
    return () => {
      offLines();
      offFolders();
      offMap();
    };
  }, [pageMap, publishEdges, publishTreeEdges]);
  // the arrows follow the windows: every frame while a window is dragged (a press on one, until it is let go), and
  // whenever a window's box changed by the canvas's own hand (a layout, an arrangement, a restore)
  useEffect(() => {
    let frameId = 0;
    let pressed = false;
    let last = "";
    const signature = () =>
      [...document.querySelectorAll<HTMLElement>(".wm-window[data-page-id]")]
        .map((node) => {
          const rect = node.getBoundingClientRect();
          return `${node.dataset.pageId}:${Math.round(rect.left)},${Math.round(rect.top)},${Math.round(rect.width)},${Math.round(rect.height)}`;
        })
        .join("|");
    const tick = () => {
      frameId = 0;
      publishEdges();
      if (pressed) frameId = requestAnimationFrame(tick);
    };
    const onDown = (event: PointerEvent) => {
      // (a page window's shell, or its resize edges beside it in the same host: a resize moves the lines too)
      const target = event.target as Element | null;
      const host = target?.closest?.(`.${WINDOW_RESIZE_HANDLE_CLASS}`)?.closest?.(".react-draggable") ?? null;
      if (!pageLinesShown() || !(target?.closest?.(".wm-window[data-page-id]") || host?.querySelector(":scope > .wm-window[data-page-id]"))) return;
      pressed = true;
      if (!frameId) frameId = requestAnimationFrame(tick);
    };
    const onUp = () => {
      if (!pressed) return;
      pressed = false;
      window.setTimeout(publishEdges, 60);
    };
    const timer = window.setInterval(() => {
      if (pressed || !pageLinesShown()) return;
      const now = signature();
      if (now !== last) {
        last = now;
        publishEdges();
      }
    }, 250);
    document.addEventListener("pointerdown", onDown, true);
    window.addEventListener("pointerup", onUp, true);
    window.addEventListener("pointercancel", onUp, true);
    return () => {
      if (frameId) cancelAnimationFrame(frameId);
      window.clearInterval(timer);
      document.removeEventListener("pointerdown", onDown, true);
      window.removeEventListener("pointerup", onUp, true);
      window.removeEventListener("pointercancel", onUp, true);
    };
  }, [publishEdges]);
  // ---- the frames in their show order, for the canvas's frame tour (a frame with an `order`; a folded one's inside
  // frames are not shown) ------------------------------------------------------------------------------------------
  useEffect(
    () =>
      provideBoardFrames(() =>
        store
          .order()
          .map((id) => store.get(id))
          .filter((element): element is BoardElement => element?.kind === "frame" && typeof element.data.order === "string" && element.data.order !== "")
          .map((element) => ({
            id: element.id,
            title: String(element.data.title ?? ""),
            order: String(element.data.order),
            x: element.xywh[0],
            y: element.xywh[1],
            width: element.xywh[2],
            height: element.xywh[3],
          }))
          .sort((a, b) => (a.order < b.order ? -1 : a.order > b.order ? 1 : a.y - b.y || a.x - b.x)),
      ),
    [store],
  );
  useEffect(() => announceBoardFrames(), [order]);

  
  // and a folder frame's title grow by 1 / zoom (2.2 at most), their boxes as they are; read off the drawn scale, set
  // on the layer's root as a variable (no render: the zoom changes by the wheel, the keys, the bar, a fit) ----------
  
  // was choppy): the variable is inherited, so each write restyled the whole board, and under 60 % the boost changes
  // with every step of a pinch -- a restyle of every element of the board and a layout of its titles each frame. The
  // titles keep the size they had while the zoom moves (drawn scaled with everything else) and take the new one
  // when the gesture rests. `titleboost` in the per-device legacy list writes it every step again.
  useEffect(() => {
    let frameId = 0;
    let last = "";
    const legacy = canvasPerfLegacy("titleboost");
    const measure = () => {
      frameId = 0;
      const node = rootRef.current;
      if (!node) return;
      if (!legacy && canvasGestureActive()) return; // onCanvasGestureEnd measures again
      const { scale } = frame();
      const boost = scale > 0 && scale < 0.6 ? Math.min(2.2, 1 / scale) : 1;
      const key = boost.toFixed(2);
      if (key === last) return;
      last = key;
      if (boost > 1) {
        node.style.setProperty("--title-boost", key);
        node.setAttribute("data-title-boost", "");
      } else {
        node.style.removeProperty("--title-boost");
        node.removeAttribute("data-title-boost");
      }
    };
    const soon = () => {
      if (!frameId) frameId = requestAnimationFrame(measure);
    };
    soon();
    const options = { capture: true, passive: true } as const;
    window.addEventListener("wheel", soon, options);
    window.addEventListener("pointerup", soon, options);
    window.addEventListener("keyup", soon, options);
    window.addEventListener("resize", soon, options);
    const timer = window.setInterval(soon, 400);
    const offGestureEnd = onCanvasGestureEnd(soon);
    return () => {
      if (frameId) cancelAnimationFrame(frameId);
      window.clearInterval(timer);
      offGestureEnd();
      window.removeEventListener("wheel", soon, options);
      window.removeEventListener("pointerup", soon, options);
      window.removeEventListener("keyup", soon, options);
      window.removeEventListener("resize", soon, options);
    };
  }, [frame]);

  
  // drawn with the folder's icon, name and tint; the frame folds into a folder card and opens again ----------------
  const [catalogue, setCatalogue] = useState<FolderCatalogue | null>(null);
  useEffect(() => {
    let live = true;
    const load = () =>
      void fetchFolderCatalogue(notebookId)
        .then((next) => {
          if (live) setCatalogue(next);
        })
        .catch(() => undefined);
    load();
    const onChanged = (event: Event) => {
      const detail = (event as CustomEvent<{ notebookId?: string }>).detail;
      if (!detail?.notebookId || detail.notebookId === notebookId) load();
    };
    window.addEventListener(FOLDERS_CHANGED_EVENT, onChanged);
    return () => {
      live = false;
      window.removeEventListener(FOLDERS_CHANGED_EVENT, onChanged);
    };
  }, [notebookId]);
  const folderVersion = useSyncExternalStore(subscribeFolderFrames, folderFramesVersion, () => 0);
  /**
   * Each folder frame on the board: its folder, its pages and whether it is folded. The frame's own `folder_id` and
   * `collapsed` (shared: every member and device draws it alike) first; a frame from before them is known by this
   * device's record or by its title, and is given them when it can be written.
   */
  const folderFrames = useMemo(() => {
    void folderVersion;
    const out = new Map<string, { folderId: string; name: string; hue: string; pages: string[]; collapsed: boolean; stored: boolean }>();
    const map = folderFrameMap(notebookId);
    const legacyFolded = collapsedFolderFrames(notebookId);
    for (const id of order) {
      const element = store.get(id);
      if (!element || element.kind !== "frame") continue;
      const pages = (Array.isArray(element.data.members) ? (element.data.members as { page_id?: unknown }[]) : []).flatMap((member) => (typeof member?.page_id === "string" ? [member.page_id] : []));
      const title = String(element.data.title ?? "");
      const own = typeof element.data.folder_id === "string" ? element.data.folder_id : null;
      if (own) {
        const folder = catalogue?.folders.find((each) => each.id === own);
        out.set(id, { folderId: own, name: folder?.name ?? title, hue: folderHue(own), pages, collapsed: element.data.collapsed === true, stored: true });
        continue;
      }
      if (!catalogue) continue;
      const folder = folderOfFrame({ id, title, members: pages }, catalogue.folders, catalogue.pageFolders, map);
      if (folder) out.set(id, { folderId: folder.id, name: folder.name, hue: folderHue(folder.id), pages, collapsed: element.data.collapsed === true || legacyFolded.has(id), stored: false });
    }
    return out;
  }, [catalogue, folderVersion, notebookId, order, store]);
  // what a folded frame hides: its pages' cards (and their arrows), and the frames inside it
  const { hiddenPages, hiddenFrames } = useMemo(() => {
    const pages = new Set<string>();
    const frames = new Set<string>();
    for (const [id, view] of folderFrames) {
      if (!view.collapsed) continue;
      const element = store.get(id);
      if (!element) continue;
      const carried = carriedByFrames([element]);
      view.pages.forEach((page) => pages.add(page));
      carried.pages.forEach((page) => pages.add(page));
      carried.frames.forEach((inner) => frames.add(inner.id));
    }
    return { hiddenPages: pages, hiddenFrames: frames };
  }, [carriedByFrames, folderFrames, store]);
  hiddenPagesRef.current = hiddenPages;
  useEffect(() => publishEdges(), [hiddenPages, publishEdges]);
  // a folder renamed in the sidebar: its frame's title follows; a frame from before the shared fields is given its
  // folder and its fold (quietly, not a step of anyone's undo)
  useEffect(() => {
    if (!editable || !catalogue) return;
    const ops: BoardOp[] = [];
    for (const [id, view] of folderFrames) {
      const element = store.get(id);
      if (!element) continue;
      const folder = catalogue.folders.find((each) => each.id === view.folderId);
      const data: Record<string, unknown> = {};
      if (folder && String(element.data.title ?? "") !== folder.name) data.title = folder.name;
      if (!view.stored) {
        data.folder_id = view.folderId;
        if (view.collapsed) data.collapsed = true;
      }
      if (Object.keys(data).length) ops.push({ op: "patch", id, set: { data } });
    }
    if (ops.length) store.performQuiet(ops);
  }, [catalogue, editable, folderFrames, store]);
  /** Fold a folder frame into its card or open it again: shared on the frame, one step of the board's undo. */
  const toggleFolderFrame = useCallback(
    (frameId: string) => {
      const view = folderFrames.get(frameId);
      if (!view || !store.get(frameId) || !store.editable) return;
      store.perform([{ op: "patch", id: frameId, set: { data: { collapsed: !view.collapsed, folder_id: view.folderId } } }]);
      if (!view.collapsed) setSelection(new Set([frameId]));
    },
    [folderFrames, store],
  );
  // this device's windows follow a frame's fold, however it came (here, another member, another device, an undo): its
  // pages' windows are minimized when it folds and the ones minimized for it come back when it opens
  const foldSeen = useRef(new Map<string, boolean>());
  useEffect(() => {
    const ops = canvasWindowOps();
    if (!ops) return;
    const minimizedFor = collapsedFolderFrames(notebookId);
    for (const [id, view] of folderFrames) {
      const was = foldSeen.current.get(id);
      foldSeen.current.set(id, view.collapsed);
      if (view.collapsed && was !== true) {
        const element = store.get(id);
        if (!element) continue;
        const pages = new Set([...view.pages, ...carriedByFrames([element]).pages]);
        const windows = windowActions
          .readWindows()
          .filter((each) => !each.minimized && typeof each.meta?.pageId === "string" && pages.has(each.meta.pageId))
          .map((each) => each.id);
        const kept = [...new Set([...(minimizedFor.get(id) ?? []), ...windows])];
        setFolderFrameCollapsed(notebookId, id, kept);
        for (const each of windows) ops.lifecycle(each, "minimize");
      } else if (!view.collapsed && was === true) {
        for (const each of minimizedFor.get(id) ?? []) ops.lifecycle(each, "restore");
        setFolderFrameCollapsed(notebookId, id, null);
      }
    }
  }, [carriedByFrames, folderFrames, notebookId, store, windowActions]);

  
  // folders' frames are made (one step of the board's undo), and taken away again on the notice's "Undo" --------
  const tabsArrangeRecords = useRef(new Map<string, { created: string[]; inverse: BoardOp[]; cards: string[]; frames: string[] }>());
  const applyTabsArrange = useCallback(
    (request: TabsArrangeRequest) => {
      const records = tabsArrangeRecords.current;
      if (request.action === "undo") {
        const record = records.get(request.key);
        if (!record) return;
        records.delete(request.key);
        const ops: BoardOp[] = [...record.created.filter((id) => store.get(id)).map((id) => ({ op: "delete" as const, id })), ...record.inverse];
        if (ops.length) store.perform(ops);
        setTabCardPages(notebookId, [], record.cards);
        if (record.frames.length) setFolderFrames(notebookId, Object.fromEntries(record.frames.map((folderId) => [folderId, null])));
        return;
      }
      const ops: BoardOp[] = [];
      const created: string[] = [];
      const inverse: BoardOp[] = [];
      const cards: string[] = [];
      const mapped: Record<string, string> = {};
      const order = store.order();
      let top = order.length ? (store.get(order[order.length - 1] as string)?.z ?? null) : null;
      for (const card of request.cards ?? []) {
        if (pageMap.get(card.pageId)) continue; // a card of it already on the canvas is its card
        top = keyBetween(top, null);
        const id = newElementId();
        ops.push({
          op: "put",
          id,
          kind: "card",
          xywh: [card.x, card.y, card.w, card.h],
          z: top,
          group_id: null,
          data: { address: `mr://${notebookId}/${card.pageId}`, mode: "snapshot", page_view: "card" },
          base_version: 0,
        });
        created.push(id);
        cards.push(card.pageId);
      }
      // the frames under everything else on the board, an outer one under the ones inside it
      const lowest = order.length ? (store.get(order[0] as string)?.z ?? null) : null;
      let under: string | null = null;
      const frames = order.map((id) => store.get(id)).filter((element): element is BoardElement => element?.kind === "frame");
      let lastOrder = frames.map((element) => String(element.data.order ?? "")).filter(Boolean).sort().pop() ?? null;
      const map = folderFrameMap(notebookId);
      for (const folder of request.folders ?? []) {
        const members = folder.pageIds.map((page_id) => ({ page_id }));
        const existing =
          frames.find((element) => element.data.folder_id === folder.folderId) ??
          (map[folder.folderId] ? frames.find((element) => element.id === map[folder.folderId]) : undefined) ??
          frames.find((element) => {
            const held = Array.isArray(element.data.members) ? (element.data.members as { page_id?: unknown }[]) : [];
            return String(element.data.title ?? "") === folder.name && held.some((member) => typeof member?.page_id === "string" && folder.pageIds.includes(member.page_id));
          });
        if (existing) {
          // one frame a folder: the frame it has grows round what came
          const [x, y, w, h] = existing.xywh;
          const left = Math.min(x, folder.x);
          const topEdge = Math.min(y, folder.y);
          const union: XYWH = [left, topEdge, Math.max(x + w, folder.x + folder.w) - left, Math.max(y + h, folder.y + folder.h) - topEdge];
          const before = Array.isArray(existing.data.members) ? (existing.data.members as { page_id: string }[]) : [];
          const merged = [...before, ...members.filter((member) => !before.some((each) => each.page_id === member.page_id))];
          ops.push({ op: "patch", id: existing.id, set: { xywh: union, data: { title: folder.name, members: merged, folder_id: folder.folderId, collapsed: false } } });
          inverse.push({
            op: "patch",
            id: existing.id,
            set: { xywh: existing.xywh, data: { title: String(existing.data.title ?? ""), members: before.length ? before : null, folder_id: typeof existing.data.folder_id === "string" ? existing.data.folder_id : null, collapsed: existing.data.collapsed === true } },
          });
          if (map[folder.folderId] !== existing.id) mapped[folder.folderId] = existing.id;
          continue;
        }
        under = keyBetween(under, lowest);
        lastOrder = keyBetween(lastOrder, null);
        const id = newElementId();
        ops.push({
          op: "put",
          id,
          kind: "frame",
          xywh: [folder.x, folder.y, folder.w, folder.h],
          z: under,
          group_id: null,
          data: { title: folder.name, order: lastOrder, background: folderHue(folder.folderId), members, folder_id: folder.folderId },
          base_version: 0,
        });
        created.push(id);
        mapped[folder.folderId] = id;
      }
      if (!ops.length) return;
      // the cards come in at their places one after another (none with reduced motion)
      const first = (request.cards ?? []).find((card) => cards.includes(card.pageId));
      if (first) markGrowing(cards, { x: first.x, y: first.y + first.h / 2 });
      store.perform(ops);
      records.set(request.key, { created, inverse, cards, frames: Object.keys(mapped).filter((folderId) => created.includes(mapped[folderId]!)) });
      if (cards.length) setTabCardPages(notebookId, cards);
      if (Object.keys(mapped).length) setFolderFrames(notebookId, mapped);
    },
    [notebookId, pageMap, store],
  );
  useEffect(() => {
    const take = () => {
      if (store.revision === null || !store.editable) return;
      for (const request of takeTabsArrange()) applyTabsArrange(request);
    };
    take();
    const offStore = store.subscribe(take);
    const offRequests = subscribeTabsArrange(take);
    return () => {
      offStore();
      offRequests();
    };
  }, [applyTabsArrange, store]);
  // a tab's card goes when its window comes back by another way (the tray, the sidebar, the notice's Undo)
  const minimizedSeen = useRef(new Map<string, boolean>());
  useEffect(() => {
    const cards = tabCardPages(notebookId);
    const gone: string[] = [];
    for (const each of semanticWindows ?? []) {
      const was = minimizedSeen.current.get(each.id);
      minimizedSeen.current.set(each.id, each.minimized);
      const pageId = each.meta?.pageId;
      if (pageId && cards.has(pageId) && was === true && !each.minimized) gone.push(pageId);
    }
    if (!gone.length) return;
    setTabCardPages(notebookId, [], gone);
    if (store.editable) pageMap.forget(gone.filter((pageId) => pageMap.get(pageId)));
  }, [notebookId, pageMap, semanticWindows, store]);

  // a frame holds the pages inside it -- sub-page cards and page windows whose middle is in it -- in reading order
  // (top to bottom, left to right), kept on the frame for a show and a deck made of it (④); written quietly, only
  // when it changed
  useEffect(() => {
    if (!editable) return undefined;
    let timer: ReturnType<typeof setTimeout> | null = null;
    const recount = () => {
      timer = null;
      const pages: { id: string; x: number; y: number }[] = [
        ...Object.entries(pageMap.all()).map(([id, place]) => ({ id, x: place.x + place.w / 2, y: place.y + place.h / 2 })),
        ...[...document.querySelectorAll<HTMLElement>(".wm-window[data-page-id]")].flatMap((node) => {
          const rect = windowRect(node.dataset.pageId as string);
          return rect ? [{ id: node.dataset.pageId as string, x: rect.x + rect.width / 2, y: rect.y + rect.height / 2 }] : [];
        }),
      ];
      const ops: BoardOp[] = [];
      // a folded folder frame (and a frame inside one) keeps its pages: its windows are minimized, not gone
      const folded = store
        .order()
        .map((id) => store.get(id))
        .filter((element): element is BoardElement => element?.kind === "frame" && (element.data.collapsed === true || collapsedFolderFrames(notebookId).has(element.id)));
      const inFolded = (box: XYWH) => folded.some(({ xywh: [fx, fy, fw, fh] }) => box[0] >= fx && box[1] >= fy && box[0] + box[2] <= fx + fw && box[1] + box[3] <= fy + fh);
      for (const id of store.order()) {
        const frameElement = store.get(id);
        if (!frameElement || frameElement.kind !== "frame" || inFolded(frameElement.xywh)) continue;
        const [x, y, w, h] = frameElement.xywh;
        const inside = pages
          .filter((page) => page.x >= x && page.x <= x + w && page.y >= y && page.y <= y + h)
          .sort((a, b) => (Math.abs(a.y - b.y) < 48 ? a.x - b.x : a.y - b.y));
        const members = [...new Set(inside.map((page) => page.id))].map((pageId) => ({ page_id: pageId }));
        const before = Array.isArray(frameElement.data.members) ? (frameElement.data.members as { page_id: string }[]) : [];
        if (members.length === before.length && members.every((member, index) => member.page_id === before[index]?.page_id)) continue;
        ops.push({ op: "patch", id, set: { data: { members: members.length ? members : null } } });
      }
      if (ops.length) store.performQuiet(ops);
    };
    const soon = () => {
      if (!timer) timer = setTimeout(recount, 600);
    };
    soon();
    const offStore = store.subscribe(soon);
    const offPages = pageMap.subscribe(soon);
    const interval = window.setInterval(soon, 3000); // windows move by the canvas's own hand
    return () => {
      if (timer) clearTimeout(timer);
      offStore();
      offPages();
      window.clearInterval(interval);
    };
  }, [editable, notebookId, pageMap, store, windowRect]);
  // a press anywhere but on a page card lets the card go
  useEffect(() => {
    if (!pageSelected) return undefined;
    const onDown = (event: PointerEvent) => {
      if (!(event.target as Element | null)?.closest?.("[data-page-card]")) setPageSelected(null);
    };
    document.addEventListener("pointerdown", onDown, true);
    return () => document.removeEventListener("pointerdown", onDown, true);
  }, [pageSelected]);

  const openItemMenu = useCallback(
    (event: React.MouseEvent, id: string) => {
      const target = event.target as Element | null;
      // a card's object, a text being written: their own menu
      if (editing === id || target?.closest?.(".mr-object__body, [data-mr-active], [contenteditable='true']")) return;
      event.preventDefault();
      event.stopPropagation();
      if (!selection.has(id)) setSelection(new Set(membersOf(topOf(id))));
      setItemMenu({ x: event.clientX, y: event.clientY });
      // its Convert to SmartArt ▸ lists the deck's layouts (loaded with the first menu)
      if (!convertLayouts) void import("@/lib/presentation-convert-to-smartart").then((module) => setConvertLayouts(() => module));
    },
    [convertLayouts, editing, membersOf, selection, topOf],
  );
  /**
   * Home > Paragraph > Convert to SmartArt, and the text's right-click Convert to SmartArt ▸ (PowerPoint's; the deck's
   * rule, presentationBlockConvertsToSmartArt): the one text box's or shape's paragraphs as the graphic's items, their
   * list levels its outline, laid out by the shared engine in the text's box, in its place in the order, selected; one
   * undo step (P5).
   */
  const convertSelectionToSmartArt = (layoutId: string) => {
    const id = selected().length === 1 ? selected()[0]! : null;
    const element = id ? store.get(id) : undefined;
    if (!element || element.kind !== "block" || element.group_id || element.data.lock === true || !store.editable) return;
    void convertToDeckSmartArt(store, element.id, { layoutId, view: canvasView(), select: (ids) => setSelection(new Set(wholeGraphicIds(store, ids))) }).then((made) => {
      if (!made) toast({ variant: "destructive", description: createFailedRef.current });
    });
  };
  const nudge = useCallback(
    (dx: number, dy: number) => {
      // a group's members go with it (a SmartArt selected by its frame alone)
      
      // page cards a frame holds, a line's free ends
      let ids = [...new Set(selected().flatMap((id) => (store.get(id)?.kind === "group" ? membersOf(id) : [id])))];
      ids = [...new Set(ids.flatMap((id) => smartArtItemPartners(store, id)))];
      if (ids.some((id) => store.get(id)?.data.lock === true)) return;
      const elements = ids.map((id) => store.get(id)).filter((element): element is BoardElement => Boolean(element));
      const carried = carriedByFrames(elements);
      const cards = [...carried.pages].flatMap((pageId) => {
        const cardId = pageMapRef.current?.elementOf(pageId);
        const card = cardId ? store.get(cardId) : undefined;
        return card && !ids.includes(card.id) ? [card] : [];
      });
      const all = [...elements, ...carried.frames.filter((frameElement) => !ids.includes(frameElement.id)), ...cards];
      if (all.length) store.perform(all.map((element) => movedOp(store, element, dx, dy)));
    },
    [carriedByFrames, membersOf, selected, store],
  );
  /** The selection's things as the one order's tokens (a group stands for its members). */
  const selectionTokens = useCallback((): StackToken[] => selectionStackTokens(store, selected()), [selected, store]);
  /** A move in the one order: the things' ops (one step of the undo) and the windows' stacking. */
  const stackSelection = useCallback(
    (action: StackAction, tokens: StackToken[] = selectionTokens()) => {
      if (!tokens.length) return;
      try {
        const moved = stackMove(store, stackWindowsRef.current, tokens, action);
        if (moved.ops.length) store.perform(moved.ops);
        restackWindows(moved.windows);
      } catch (error) {
        
        // nothing and nothing said why)
        console.warn("[whiteboard] the stacking move was refused", action, error);
      }
    },
    [restackWindows, selectionTokens, store],
  );
  const restack = useCallback((to: "front" | "back") => stackSelection(to === "front" ? "bringToFront" : "sendToBack"), [stackSelection]);
  const recolor = useCallback(
    (fill: string) => {
      const ids = selected().filter((id) => ["sticky", "shape", "text"].includes((store.get(id) as BoardElement).kind) || isIconBlock(store.get(id)));
      // a text box's colour is its words' fill, over a WordArt style's (PowerPoint's Font Color / Text Fill); an icon's
      // its Graphics Fill (CANVAS-PPT-PORT P3)
      store.perform(
        ids.map((id) => {
          const element = store.get(id) as BoardElement;
          if (isIconBlock(element)) return { op: "patch", id, set: { data: { block: { ...(element.data.block as Record<string, unknown>), graphicFill: fill } } } };
          return { op: "patch", id, set: { data: element.kind === "text" ? { text_fill: fill } : { fill } } };
        }),
      );
    },
    [selected, store],
  );
  // one note, shape or text box selected and nothing being written: a character typed is its words (the dock's letter
  // keys leave it to the board's typing -- events.boardTakesTyping)
  const editingNowRef = useRef<string | null>(null);
  useEffect(() => {
    editingNowRef.current = editing ?? null;
  }, [editing]);
  useEffect(
    () =>
      provideBoardTypingTarget(() => {
        const ids = selected();
        return ids.length === 1 && !editingNowRef.current && store.editable && writtenByKeys(store.get(ids[0] as string));
      }),
    [selected, store],
  );
  // the dock's WordArt gallery applies its style to selected text boxes (events.applyWordArtToSelection)
  useEffect(
    () =>
      provideWordArtApplier((style) => {
        const ids = selected().filter((id) => store.get(id)?.kind === "text");
        if (!ids.length || !store.editable) return false;
        store.perform(ids.map((id) => ({ op: "patch", id, set: { data: wordArtStylePatch(style) as Record<string, unknown> } })));
        return true;
      }),
    [selected, store],
  );
  
  const arrangeSelection = useMemo(
    () => ({
      // past the canvas's windows as past the board's things (unified-z.ts)
      zOrder: (action: ZOrderAction) => stackSelection(action),
      align: (action: AlignAction) => {
        const ops = alignOps(store, [...new Set(selected().map(topOf))], action);
        if (ops.length) store.perform(ops);
      },
      rotate: (action: RotateAction) => {
        const ops = rotateOps(store, selected().filter((id) => store.get(id)?.data.lock !== true && store.get(id)?.kind !== "group" && !isWire(store.get(id))), action);
        if (ops.length) store.perform(ops);
      },
      size: (axis: "width" | "height", value: number, keepAspect: boolean) => {
        const ops: BoardOp[] = [];
        for (const id of selected()) {
          const element = store.get(id);
          if (!element || element.data.lock === true || isWire(element) || element.kind === "group") continue;
          const [x, y, w, h] = element.xywh;
          const next = Math.max(8, Math.min(20000, value));
          const width = axis === "width" ? next : keepAspect && h > 0 ? Math.round((next * w) / h) : w;
          const height = axis === "height" ? next : keepAspect && w > 0 ? Math.round((next * h) / w) : h;
          ops.push({ op: "patch", id, set: { xywh: [x, y, width, height] } });
        }
        if (ops.length) store.perform(ops);
      },
      lock: (on: boolean) => {
        const ids = selected().filter((id) => store.get(id)?.kind !== "group");
        if (ids.length) store.perform(ids.map((id) => ({ op: "patch", id, set: { data: { lock: on ? true : null } } })));
      },
      group: groupSelection,
      ungroup: ungroupSelection,
    }),
    [groupSelection, selected, stackSelection, store, topOf, ungroupSelection],
  );
  
  const [inkNotice, setInkNotice] = useState<string | null>(null);
  useEffect(() => setInkNotice(null), [selection]);
  const convertInk = useCallback(
    async (mode: "shape" | "text" | "math") => {
      const elements = selected().map((id) => store.get(id)).filter((element): element is BoardElement => element?.kind === "ink");
      if (!elements.length || !store.editable) return;
      let top = store.order().length ? (store.get(store.order()[store.order().length - 1] as string)?.z ?? null) : null;
      const nextKey = () => (top = keyBetween(top, null));
      if (mode === "shape") {
        const ops = inkToShapeOps(elements, newElementId, nextKey);
        if (!ops) {
          setInkNotice(t("presentation.objectGraph.inkUnread"));
          return;
        }
        // (the shapes and lines the ink becomes are the deck's)
        store.perform(deckMade(ops, store));
        setSelection(new Set());
        return;
      }
      const reading = inkForReading(elements);
      if (!reading) return;
      setInkNotice(null);
      try {
        const [{ readOfficeInkStrokes }, pageId] = await Promise.all([import("@/lib/office-ink-recognition"), canvasImageHost(notebookId)]);
        const outcome = await readOfficeInkStrokes(pageId, mode, reading.strokes, { language: document.documentElement.lang || null });
        if (outcome.kind !== "read") {
          setInkNotice(t("presentation.objectGraph.inkUnread"));
          return;
        }
        if (elements.some((element) => !store.get(element.id))) return;
        store.perform(deckMade(inkReadOps(elements, mode, outcome.value, reading.box, newElementId, nextKey), store));
        setSelection(new Set());
      } catch {
        setInkNotice(t("presentation.objectGraph.inkUnread"));
      }
    },
    [notebookId, selected, store, t],
  );
  /** The context ribbon's format, each selected element its own patch (one undo step). */
  const formatEach = useCallback(
    (patch: (element: BoardElement) => Record<string, unknown>) => {
      // (a group's format is its members': the group itself keeps none)
      const ids = selected().filter((id) => !isPlainGroup(store.get(id)));
      if (ids.length)
        store.perform(
          ids.map((id) => {
            const element = store.get(id) as BoardElement;
            // a deck shape: the ribbon reads it as a canvas shape, its patch goes into its block (CANVAS-PPT-PORT P1)
            // (a deck picture: read as a canvas picture, its patch into its block; P3)
            return { op: "patch", id, set: { data: isShapeBlock(element) ? blockShapeData(element, patch(shapeView(element))) : isPictureBlock(element) ? blockPictureData(element, patch(pictureView(element))) : patch(element) } };
          }),
        );
    },
    [selected, store],
  );
  /** The context ribbon's format: the same data patch on every selected element, one undo step. */
  const formatSelection = useCallback(
    (patch: TextBoxPatch | ShapePatch | Record<string, unknown>) => {
      const ids = selected().filter((id) => !isPlainGroup(store.get(id)));
      // writing in a text box with words selected: the format is theirs (PowerPoint's), the box's own stays
      if (editing && ids.length === 1 && ids[0] === editing && store.get(editing)?.kind === "text") {
        if (boardRichTextEditor(editing)?.format(patch as TextBoxPatch)) return;
      }
      if (!ids.length) return;
      // a deck text box: the deck's Home and paragraph paths on the box selected whole (ppt/text-box, loaded with the
      // ribbon); being written in, the words' own format goes on the words selected, as a canvas text box's does
      if (ids.some((id) => isTextBlock(store.get(id)))) {
        const wordKeys = ["font", "bold", "italic", "underline", "color", "text_fill", "wordart", "text_outline", "text_outline_width", "text_effect"];
        if (editing && ids.length === 1 && ids[0] === editing && Object.keys(patch).every((key) => wordKeys.includes(key))) {
          if (boardRichTextEditor(editing)?.format(patch as TextBoxPatch)) return;
        }
        void import("@/lib/mrnote-workspace/whiteboard/ppt/text-box").then(({ deckTextData }) => {
          const ops: BoardOp[] = [];
          for (const id of ids) {
            const element = store.get(id);
            if (!element) continue;
            if (isTextBlock(element)) {
              const data = deckTextData(element, patch as TextBoxPatch);
              if (data) ops.push({ op: "patch", id, set: { data } });
            } else ops.push({ op: "patch", id, set: { data: patch as Record<string, unknown> } });
          }
          if (ops.length) store.perform(ops);
        });
        return;
      }
      // a deck SmartArt: its design is done the deck's way, through the shared engine (CANVAS-PPT-PORT P2)
      const deckArt = deckSmartArtOf(store, ids);
      if (deckArt) {
        void applyDeckSmartArtPatch(store, deckArt.group.id, patch as Record<string, unknown>, topKey).then(() => keepGraphicSelected(deckArt.group.id));
        return;
      }
      store.perform(
        ids.map((id) => {
          const element = store.get(id);
          if (element && isShapeBlock(element)) return { op: "patch" as const, id, set: { data: blockShapeData(element, patch as Record<string, unknown>) } };
          // (a picture's or an icon's: Picture / Graphics Effects into its block)
          if (element && (isPictureBlock(element) || isIconBlock(element))) return { op: "patch" as const, id, set: { data: blockPictureData(element, patch as Record<string, unknown>) } };
          // a box selected whole: its own format, and on every run of its words (a run's own would hide the box's)
          if (element?.kind === "text" && Array.isArray(element.data.runs)) {
            const runs = runsOf(element);
            const next = formatRuns(runs, 0, textFromRuns(runs).length, patch as TextBoxPatch);
            if (next) return { op: "patch" as const, id, set: { data: { ...(patch as Record<string, unknown>), ...(runsData(next) as unknown as Record<string, unknown>) } } };
          }
          return { op: "patch" as const, id, set: { data: patch as Record<string, unknown> } };
        }),
      );
    },
    [editing, keepGraphicSelected, selected, store, topKey],
  );
  /** The one selected connector's look (the context bar's connector part), or null. */
  const connectorId = selection.size === 1 ? [...selection][0] : null;
  const connectorElement = connectorId ? (wireOf(store.get(connectorId)) ?? undefined) : undefined;
  const connectorLook: ConnectorLook | null =
    connectorElement?.kind === "connector"
      ? (() => {
          const style = (connectorElement.data.style ?? {}) as Record<string, unknown>;
          const end = (value: unknown, fallback: BoardEdgeEnd) => (CONNECTOR_ENDS.includes(value as BoardEdgeEnd) ? (value as BoardEdgeEnd) : fallback);
          return {
            route: style.route === "elbow" || style.route === "curve" ? style.route : "straight",
            start: end(style.start_arrow, "none"),
            end: end(style.end_arrow, "arrow"),
            width: typeof style.width === "number" && style.width > 0 ? style.width : 2,
            dash: style.dash === "dash" || style.dash === "dot" ? style.dash : "solid",
            color: typeof style.color === "string" ? style.color : CONNECTOR_COLORS[0],
            sag: typeof style.sag === "number" ? style.sag : 0,
          };
        })()
      : null;
  const restyleConnector = useCallback(
    (next: Partial<ConnectorLook>) => {
      if (!connectorId) return;
      const element = wireOf(store.get(connectorId));
      if (!element) return;
      const style = { ...((element.data.style ?? {}) as Record<string, unknown>) };
      if (next.route) {
        style.route = next.route;
        // a new line type starts from its own automatic way (stated as none: a connector block merges the style)
        style.bend = null;
        style.sag = null;
        style.offsets = null;
        style.controls = null;
      }
      if (next.sag !== undefined) {
        if (next.sag > 0) style.sag = next.sag;
        else delete style.sag;
      }
      if (next.start) style.start_arrow = next.start;
      if (next.end) style.end_arrow = next.end;
      if (next.width) style.width = next.width;
      if (next.dash) style.dash = next.dash;
      if (next.color) style.color = next.color;
      store.perform([wirePatchFor(store, connectorId, { style })]);
    },
    [connectorId, store],
  );
  

  const relineSelection = useCallback(
    (route: "straight" | "elbow" | "curve" | "next", ends?: { start: string; end: string }) => {
      const ids = [...selectionRef.current].filter((id) => wireOf(store.get(id)) && store.get(id)?.data.lock !== true);
      if (!ids.length || ids.length !== selectionRef.current.size || !store.editable) return false;
      const routes = ["straight", "elbow", "curve"] as const;
      const ops = ids.map((id) => {
        const style = { ...(((wireOf(store.get(id)) as BoardElement).data.style ?? {}) as Record<string, unknown>) };
        const now = style.route === "elbow" || style.route === "curve" ? style.route : "straight";
        style.route = route === "next" ? routes[(routes.indexOf(now) + 1) % routes.length] : route;
        // a new line type starts from its own automatic way (stated as none: a connector block merges the style)
        style.bend = null;
        style.sag = null;
        style.offsets = null;
        style.controls = null;
        if (ends) {
          style.start_arrow = ends.start;
          style.end_arrow = ends.end;
        }
        return wirePatchFor(store, id, { style });
      });
      store.perform(ops);
      return true;
    },
    [store],
  );
  // C with only lines selected: their type goes to the next (straight, elbow, curve), before the dock's C arms the tool
  useEffect(() => {
    if (!shown) return undefined;
    const onKey = (event: KeyboardEvent) => {
      if (event.defaultPrevented || event.isComposing || event.metaKey || event.ctrlKey || event.altKey || event.key.toLowerCase() !== "c") return;
      if (!boardOwnsKey(event.target, document.activeElement)) return;
      if (relineSelection("next")) event.preventDefault();
    };
    window.addEventListener("keydown", onKey, true);
    return () => window.removeEventListener("keydown", onKey, true);
  }, [relineSelection, shown]);
  
  // a group with what it holds, and the lines whose two ends are among them -- as the board's own clipboard type (and
  // their words as plain text); a paste puts copies of them, each paste a step further down and right, one undo step
  const clipboardElements = useCallback(() => {
    const chosen = new Set(selected().flatMap((id) => (store.get(id)?.kind === "group" ? membersOf(id) : [id])));
    for (const id of store.order()) {
      const wire = wireOf(store.get(id));
      if (!wire || chosen.has(id)) continue;
      const end = (side: "from" | "to") => ((wire.data[side] ?? {}) as { element?: unknown }).element;
      const from = end("from");
      const to = end("to");
      if (typeof from === "string" && typeof to === "string" && chosen.has(from) && chosen.has(to)) chosen.add(id);
    }
    return store.order().filter((id) => chosen.has(id)).map((id) => store.get(id) as BoardElement);
  }, [membersOf, selected, store]);
  useEffect(() => {
    if (!shown) return undefined;
    const owned = (event: ClipboardEvent) => !editing && boardOwnsKey(event.target, document.activeElement);
    const copyOut = (event: ClipboardEvent, cut: boolean) => {
      if (!owned(event) || !selectionRef.current.size) return;
      const elements = clipboardElements();
      if (!elements.length) return;
      event.preventDefault();
      boardClipboard = { elements: JSON.parse(JSON.stringify(elements)) as BoardElement[], pasted: 0 };
      event.clipboardData?.setData(BOARD_ELEMENTS_MIME, JSON.stringify({ v: 1, elements }));
      event.clipboardData?.setData("text/plain", elements.map((element) => boardWords(element)).filter((words) => words.trim()).join("\n"));
      if (cut && store.editable) removeSelection();
    };
    const onCopy = (event: ClipboardEvent) => copyOut(event, false);
    const onCut = (event: ClipboardEvent) => copyOut(event, true);
    const onPaste = (event: ClipboardEvent) => {
      if (!owned(event) || !store.editable) return;
      let elements: BoardElement[] | null = null;
      try {
        const parsed = JSON.parse(event.clipboardData?.getData(BOARD_ELEMENTS_MIME) || "null") as { elements?: unknown } | null;
        if (parsed && Array.isArray(parsed.elements)) elements = parsed.elements as BoardElement[];
      } catch {
        elements = null;
      }
      // the clipboard gave nothing of the board's (a browser that keeps only text): what was copied here last
      if (!elements && boardClipboard && !event.clipboardData?.getData("text/plain")?.trim()) elements = boardClipboard.elements;
      if (!elements?.length) return;
      event.preventDefault();
      const paste = boardClipboard ?? { elements, pasted: 0 };
      paste.pasted += 1;
      boardClipboard = paste;
      let low = store.get(store.order()[store.order().length - 1] as string)?.z ?? null;
      const { ops, ids } = pastedOps(elements, 24 * paste.pasted, () => (low = keyBetween(low, null)), newElementId);
      store.perform(ops);
      setSelection(new Set(ids));
    };
    document.addEventListener("copy", onCopy);
    document.addEventListener("cut", onCut);
    document.addEventListener("paste", onPaste);
    return () => {
      document.removeEventListener("copy", onCopy);
      document.removeEventListener("cut", onCut);
      document.removeEventListener("paste", onPaste);
    };
  }, [clipboardElements, editing, removeSelection, shown, store]);
  const duplicate = useCallback(() => {
    // a group copied with what it holds (a SmartArt whole: its group and its shapes), in the board's order, the copies
    // in a group of their own (each shape's SmartArt marker naming the new graphic); a shape copied out of a group it
    
    const chosen = new Set(selected().flatMap((id) => (store.get(id)?.kind === "group" ? membersOf(id) : [id])));
    const ids = store.order().filter((id) => chosen.has(id));
    const copyOf = new Map(ids.map((id) => [id, newElementId()] as const));
    let low = store.get(store.order()[store.order().length - 1] as string)?.z ?? null;
    const ops: BoardOp[] = ids.map((id) => {
      const element = store.get(id) as BoardElement;
      const copy = copyOf.get(id) as string;
      low = keyBetween(low, null);
      const [x, y, w, h] = element.xywh;
      const group = element.group_id ? (copyOf.get(element.group_id) ?? null) : null;
      return { op: "put", id: copy, kind: element.kind, xywh: [x + 24, y + 24, w, h], z: low, group_id: group, data: copiedData(element, copy, group), base_version: 0 };
    });
    store.perform(ops);
    setSelection(new Set(copyOf.values()));
  }, [membersOf, selected, store]);

  const commitText = useCallback(
    (id: string, text: string, how: "blur" | "escape" | "next" = "blur") => {
      setEditing((now) => (now === id ? null : now));
      const made = madeRef.current === id;
      if (made) madeRef.current = null;
      // Esc ends the writing and keeps the note selected (D)
      if (how === "escape") setSelection(new Set([id]));
      const element = store.get(id);
      if (element && textFromDoc(element.data.doc) !== text) {
        const ops: BoardOp[] = [{ op: "patch", id, set: { data: { doc: docFromText(text) } } }];
        // a new note's first text is one step with its making (one undo takes the note away)
        if (made) store.performJoined(ops, id);
        else store.perform(ops);
      }
      if (how === "next") createNextTo(id, "right");
    },
    [createNextTo, store],
  );

  /** A text box's runs at the writing's end (as commitText: Esc keeps it selected, a new box's first words join its making). */
  const commitRuns = useCallback(
    (id: string, runs: TextRun[], how: "blur" | "escape" | "next" = "blur") => {
      setEditing((now) => (now === id ? null : now));
      const made = madeRef.current === id;
      if (made) madeRef.current = null;
      if (how === "escape") setSelection(new Set([id]));
      const element = store.get(id);
      
      // took the presses meant for the canvas): one step of the undo with what it had; a box just made, with its making
      if (element && isPlainTextBox(element) && !textFromRuns(runs).trim()) {
        const ops = deletionOps(store, [id]);
        if (made) store.performJoined(ops, id);
        else store.perform(ops);
        setSelection((now) => (now.has(id) ? new Set([...now].filter((each) => each !== id)) : now));
        return;
      }
      const before = element?.kind === "block" ? blockRuns(element) : element ? runsOf(element) : null;
      if (element && before && JSON.stringify(before) !== JSON.stringify(runs)) {
        // a deck block keeps its words in its block (CANVAS-PPT-PORT P1)
        const data = element.kind === "block" ? blockWordsPatch(element, runs) : (runsData(runs) as unknown as Record<string, unknown>);
        const ops: BoardOp[] = [{ op: "patch", id, set: { data } }];
        if (made) store.performJoined(ops, id);
        else store.perform(ops);
      }
      if (how === "next") createNextTo(id, "right");
    },
    [createNextTo, store],
  );
  // writing whose box is no longer selected ends (the focus went to the ribbon, then a press elsewhere): its words kept
  useEffect(() => {
    if (editing && (store.get(editing)?.kind === "text" || store.get(editing)?.kind === "block") && !selection.has(editing)) setEditing(null);
  }, [editing, selection, store]);
  /** A format the ribbon put on the words selected while writing: kept now, one step of the undo. */
  const keepRuns = useCallback(
    (id: string, runs: TextRun[]) => {
      const element = store.get(id);
      store.perform([{ op: "patch", id, set: { data: element?.kind === "block" ? blockWordsPatch(element, runs) : (runsData(runs) as unknown as Record<string, unknown>) } }]);
    },
    [store],
  );

  const commitSmartArt = useCallback(
    (id: string, outline: string, how: "blur" | "escape" | "next" = "blur") => {
      setEditing((now) => (now === id ? null : now));
      if (how === "escape") setSelection(new Set([id]));
      const element = store.get(id);
      if (!element) return;
      const nodes = smartArtNodesFromOutline(outline);
      if (JSON.stringify(nodes) === JSON.stringify(element.data.nodes ?? [])) return;
      store.perform([{ op: "patch", id, set: { data: { nodes: nodes as unknown as Record<string, unknown>[] } } }]);
    },
    [store],
  );

  const commitLatex = useCallback(
    (id: string, latex: string, how: "blur" | "escape" | "next" = "blur") => {
      setEditing((now) => (now === id ? null : now));
      const made = madeRef.current === id;
      if (made) madeRef.current = null;
      if (how === "escape") setSelection(new Set([id]));
      const element = store.get(id);
      const next = latex.trim().slice(0, 4000) || "E = mc^2";
      if (!element || element.data.latex === next) return;
      const ops: BoardOp[] = [{ op: "patch", id, set: { data: { latex: next } } }];
      if (made) store.performJoined(ops, id);
      else store.perform(ops);
    },
    [store],
  );

  // ---- objects placed as cards (dropped on the canvas, "Place on canvas", the picker) --------
  const place = useCallback(
    async (items: PendingPlacement[]) => {
      await store.sync();
      if (!store.editable) return;
      const viewport = document.querySelector<HTMLElement>("[data-testid='notebook-canvas-viewport']")?.getBoundingClientRect();
      const ops: BoardOp[] = [];
      const ids: string[] = [];
      let low = store.order().length ? store.get(store.order()[store.order().length - 1] as string)?.z ?? null : null;
      for (const [index, item] of items.entries()) {
        const parsed = parseObjectAddress(item.address);
        if (!parsed) continue;
        let box: { width: number; height: number } | null = null;
        try {
          box = (await resolveObject(parsed)).box ?? null;
        } catch {
          box = null;
        }
        // A box with a height only (width 0: "as wide as its column" -- a database view, a block of code; resolve.ts)
        // is no shape to scale: the card takes its default width and that height. Scaled as a shape it was 0 wide
        // and NaN tall, the server refused the card (422 canvas_op_invalid) and nothing was placed -- a database's
        
        const tall = box && !(box.width > 0) ? (box.height > 0 ? Math.min(box.height, CARD_MAX_SIDE) : null) : null;
        if (box && !(box.width > 0 && box.height > 0)) box = null;
        const scale = box ? Math.min(1, CARD_MAX_SIDE / Math.max(box.width, box.height)) : 1;
        const width = box ? Math.round(box.width * scale) : CARD_DEFAULT_WIDTH;
        const height = box ? Math.round((width * box.height) / box.width) + CARD_HEAD : tall !== null ? Math.round(tall) + CARD_HEAD : 320;
        const clientX = item.clientX ?? (viewport ? viewport.left + viewport.width / 2 : 400);
        const clientY = item.clientY ?? (viewport ? viewport.top + viewport.height / 2 : 300);
        const at = toWorld(clientX, clientY);
        const id = newElementId();
        low = keyBetween(low, null);
        ops.push({
          op: "put",
          id,
          kind: "card",
          xywh: [Math.round(at.x - width / 2 + index * 24), Math.round(at.y - (item.clientY === undefined ? height / 2 : CARD_HEAD / 2) + index * 24), width, height],
          z: low,
          data: { address: item.address, mode: "snapshot", ...(box ? { box: { w: box.width, h: box.height } } : {}) },
          base_version: 0,
        });
        ids.push(id);
      }
      if (!ops.length) return;
      store.perform(ops);
      setSelection(new Set(ids));
    },
    [store, toWorld],
  );
  useEffect(() => {
    const run = () => {
      const items = takePlacements();
      // a page of this notebook dropped on the canvas (a sidebar row): its sub-page card, kept on this device, put in
      // its parent's child column when let go within 160 px of the parent (SUBPAGES-ON-CANVAS-DESIGN ③)
      const rest = items.filter((item) => {
        const address = parseObjectAddress(item.address);
        if (!address || address.anchor || address.notebookId !== notebookId || typeof item.clientX !== "number" || typeof item.clientY !== "number") return true;
        const at = toWorld(item.clientX, item.clientY);
        const size = PAGE_CARD_SIZE.card;
        let x = Math.round(at.x - size.w / 2);
        let y = Math.round(at.y - size.h / 2);
        const parentId = pageInfo.get(address.pageId)?.parent_page_id;
        const parent = parentId ? pageRect(parentId) : null;
        if (parent && at.x >= parent.x - 160 && at.x <= parent.x + parent.width + 160 + size.w && at.y >= parent.y - 160 && at.y <= parent.y + parent.height + 160) {
          x = Math.round(parent.x + parent.width + 96);
          const column = Object.values(pageMap.all()).filter((place) => place.x === x);
          y = column.length ? Math.max(...column.map((place) => place.y + place.h + 24)) : Math.round(parent.y + parent.height / 2 - size.h / 2);
        }
        pageMap.perform({ [address.pageId]: { x, y, w: size.w, h: size.h, view: "card" } });
        return false;
      });
      if (rest.length) void place(rest);
    };
    run();
    return subscribePlacements(run);
  }, [notebookId, pageInfo, pageMap, pageRect, place, toWorld]);

  // the reference picker every host uses (object-graph objectPicker), to place any object as a card
  const pickObject = useCallback(async () => {
    const { openObjectPicker } = await import("@/components/console/editor/native-document/object-graph/objectPicker");
    const picked = await openObjectPicker({
      ownerDocument: document,
      host: { notebookId, pageId: CANVAS_PICKER_HOST_PAGE },
      translate: (key, values) => t(key, values),
      title: t("mrnoteWorkspace.whiteboard.pickerTitle"),
      modes: ["coedit"],
      defaultMode: "coedit",
    });
    if (picked) void place([{ address: picked.address, title: picked.title }]);
  }, [notebookId, place, t]);

  // the canvas's dock: "Embed" opens the picker here; "Fit" reads where the board's elements are
  useEffect(() => {
    const onInsert = () => {
      if (store.editable) void pickObject();
    };
    window.addEventListener(BOARD_INSERT_EVENT, onInsert);
    const release = provideBoardBounds(() =>
      unionRect(
        store
          .order()
          .map((id) => store.get(id))
          .filter((element): element is BoardElement => Boolean(element) && !isWire(element) && element!.kind !== "group")
          .map((element) => toRect(element.xywh)),
      ),
    );
    return () => {
      window.removeEventListener(BOARD_INSERT_EVENT, onInsert);
      release();
    };
  }, [pickObject, store]);
  
  // changes, at most every 250 ms (events.ts announceBoardOutline)
  useEffect(() => {
    const release = provideBoardOutline(() => boardOutlineOf(store));
    const unwatch = store.subscribe(announceBoardOutline);
    return () => {
      unwatch();
      release();
    };
  }, [store]);

  
  // The press selected the board's things and left the focus where it was -- a window's editor (a spreadsheet's cell,
  // a document) -- and that window kept Delete, Backspace, the arrows and the undo. As a click on a shape in
  // PowerPoint puts the keys on the slide, the press, once let go (after the browser's own focus move), brings the
  // focus to the board when something is selected and nothing on the board is being written.
  const editingRef = useRef<string | null>(null);
  useEffect(() => {
    editingRef.current = editing ?? labelEditing?.id ?? null;
  }, [editing, labelEditing]);
  useEffect(() => {
    if (!shown) return undefined;
    let pressed: EventTarget | null = null;
    const onDown = (event: PointerEvent) => {
      pressed = event.button === 0 && pressTakesBoardKeys(event.target) ? event.target : null;
    };
    const onUp = () => {
      if (!pressed) return;
      pressed = null;
      const root = rootRef.current;
      const active = document.activeElement;
      // with nothing selected too: a press on the empty canvas (or a stroke of ink) takes the keys back from the
      
      if (!root || editingRef.current) return;
      if (active && (root.contains(active) || aboveHostRef.current?.contains(active))) return;
      if (focusKeepsBoardKeys(active)) return;
      root.focus({ preventScroll: true });
    };
    document.addEventListener("pointerdown", onDown, true);
    document.addEventListener("pointerup", onUp, true);
    return () => {
      document.removeEventListener("pointerdown", onDown, true);
      document.removeEventListener("pointerup", onUp, true);
    };
  }, [shown]);

  // ---- keyboard: only when the board has the person's attention --------------------------
  useEffect(() => {
    const onKey = (event: KeyboardEvent) => {
      if (event.defaultPrevented || event.isComposing) return;
      // a field, an editor, a card's object, a window, a menu keep their keys; so does a focus resting elsewhere on
      // the page. The focus resting on the canvas's own bars (a tool just chosen on the dock) does not take them away.
      if (!boardOwnsKey(event.target, document.activeElement)) return;
      const mod = event.metaKey || event.ctrlKey;
      const key = event.key.toLowerCase();
      // the board's undo and redo stay at hand after a deletion (nothing selected, the tools closed)
      const history = mod && (key === "z" || key === "y") && shown && (store.canUndo() || store.canRedo());
      if (!toolsOpen && selection.size === 0 && !history) return;
      // a focused button's own Enter and Space (the dock's, the context bar's) are the button's
      const onButton = Boolean((event.target as Element | null)?.closest?.("button, [role='button']"));
      if (mod && key === "z") {
        event.preventDefault();
        if (event.shiftKey) store.redo();
        else store.undo();
      } else if (mod && key === "y") {
        event.preventDefault();
        store.redo();
      } else if (mod && key === "g" && selection.size) {
        event.preventDefault();
        if (event.shiftKey) ungroupSelection();
        else groupSelection();
      } else if (mod && key === "d" && selection.size) {
        event.preventDefault();
        duplicate();
      } else if ((key === "delete" || key === "backspace") && selection.size) {
        event.preventDefault();
        removeSelection();
      } else if (key.startsWith("arrow") && selection.size) {
        event.preventDefault();
        const step = event.shiftKey ? 10 : 1;
        nudge(key === "arrowleft" ? -step : key === "arrowright" ? step : 0, key === "arrowup" ? -step : key === "arrowdown" ? step : 0);
      } else if (selection.size === 1 && !mod && !event.altKey && store.editable && (typedCharacter(event) || (!onButton && (key === "enter" || key === "f2"))) && writtenByKeys(store.get([...selection][0] as string))) {
        // (a letter is never a button's key: after the "+" that made the shape, the focus rests on that "+", and the
        
        // focused button stay the button's)
        // a shape, a note or a text box selected: typing writes in it, its words replaced by what is typed, and Enter or
        // F2 writes in it as they are (PowerPoint's: a selected shape takes what is typed; Esc goes back to the shape
        
        const id = [...selection][0] as string;
        flushSync(() => setEditing(id));
        const editor = boardNode(id)?.querySelector<HTMLElement>("[contenteditable='true']");
        if (!editor) return;
        editor.focus();
        const range = document.createRange();
        range.selectNodeContents(editor);
        if (!typedCharacter(event)) range.collapse(false);
        const chosen = document.getSelection();
        chosen?.removeAllRanges();
        chosen?.addRange(range);
        // (a character is not stopped: the browser puts it -- or an input method's composition -- into the editor that
        // has the focus now, over the words selected)
        if (!typedCharacter(event)) event.preventDefault();
      } else if (key === "enter" && selection.size === 1 && !onButton) {
        const only = [...selection][0] as string;
        const box = store.get(only)?.kind === "card" ? cardBoxes.get(only) : undefined;
        if (!box) return;
        event.preventDefault();
        // Enter edits the card's object (CONTRACTS 11.6b): a layout object in the canvas's side panel, its window when
        // it cannot be edited beside; an object edited in place (a database view, a synced block) takes the focus there
        void box.editAside();
      } else if (key === "escape") {
        // an active card's Esc is its own (it returns the card to its snapshot)
        if (rootRef.current?.querySelector("[data-mr-active]")) return;
        if (tool !== "select" || boardToolState().locked) setBoardTool({ tool: "select", locked: false });
        else if (selection.size) setSelection(new Set());
        else return;
        event.preventDefault();
      } else if (toolsOpen && !mod && !event.altKey) {
        if (key === "v") setTool("select");
        else if (key === "n") setTool("sticky");
        else if (key === "r") setTool("shape");
        else if (key === "c") setTool("connector");
        else if (key === "p") setTool("pen");
        else if (key === "e") setTool("eraser");
        else if (key === "/") {
          event.preventDefault();
          void pickObject();
        }
      }
    };
    document.addEventListener("keydown", onKey);
    return () => document.removeEventListener("keydown", onKey);
  }, [boardNode, duplicate, groupSelection, nudge, pickObject, removeSelection, selection, shown, store, tool, toolsOpen, ungroupSelection]);

  // a press anywhere else clears the selection -- not with Shift held (PowerPoint's: Shift and a press or a marquee adds;
  
  useEffect(() => {
    if (selection.size === 0) return undefined;
    const onDown = (event: PointerEvent) => {
      if (event.shiftKey) return;
      const target = event.target as Element | null;
      // (the element's own right-click menu acts on the selection)
      // (nor a press in the context ribbon's menus, pickers and palettes: they are portalled out of the ribbon)
      // (nor a selected line's own handles: drawn beside the items, a press on one cleared the line, its handles went
      
      if (target?.closest?.("[data-board-id],[data-wire-handle],[data-whiteboard-toolbar],[data-pointer-menu-panel],[data-radix-popper-content-wrapper],[role='menu'],[role='listbox'],[role='dialog'],[data-testid='canvas-dock']")) return;
      setSelection(new Set());
    };
    document.addEventListener("pointerdown", onDown, true);
    return () => document.removeEventListener("pointerdown", onDown, true);
  }, [selection]);

  // the object editors' own adapters, for a board with cards (snapshots and in-place editing)
  const hasCards = order.some((id) => store.get(id)?.kind === "card");
  useEffect(() => {
    if (!hasCards) return;
    void import("@/lib/workspace-objects/install").then((module) => module.installWorkspaceObjectDefaults());
    void import("@/components/console/editor/native-document/object-graph/documentAdapter").then((module) => module.registerDocumentObjectAdapter());
    void import("@/lib/pdf-objects/install").then((module) => module.installPdfObjectGraph());
  }, [hasCards]);

  const single = selection.size === 1 ? [...selection][0] ?? null : null;

  // the board's things in the one order: under every window (this layer), or just over a window (the "above" layer
  // WindowCanvas draws after the windows, each thing at its window's z-index: over it, under the next one up)
  const stackedOver = (id: string) => {
    const element = store.get(id);
    return element && stacksWithWindows(element) ? overWindow(element, stackWindows) : null;
  };
  const drawnIds = order.filter((id) => !isPageCardElement(store.get(id)) && !hiddenFrames.has(id));
  // a deck SmartArt selected whole (its group with it): its frame has the resize handles (the graphic resized as one)
  const wholeGraphic = (() => {
    const art = pptObjects ? deckSmartArtOf(store, selection) : null;
    return art && selection.has(art.group.id) ? art.group.id : null;
  })();
  // the deck SmartArts being worked on (their group or a shape of them selected): their empty shapes show "[Text]"
  const activeGraphics = new Set<string>();
  for (const each of selection) {
    const element = store.get(each);
    if (element?.kind === "group" && element.data.smartart) activeGraphics.add(element.id);
    else if (element?.group_id) activeGraphics.add(element.group_id);
  }
  const baseIds = aboveHost ? drawnIds.filter((id) => !stackedOver(id)) : drawnIds;
  const aboveIds = aboveHost ? drawnIds.filter((id) => stackedOver(id)) : [];
  const windowZ = new Map(stackWindows.map((window) => [window.id, window.zIndex] as const));
  const renderItem = (id: string, zAbove?: number) => (
    <BoardItem
      key={id}
      zAbove={zAbove}
      store={store}
      id={id}
      selected={selection.has(id)}
      smartArtItem={smartArtNode?.id === id ? smartArtNode.item : null}
      smartArtActive={activeGraphics.has(store.get(id)?.group_id ?? "")}
      cropping={cropping === id}
      cropScale={() => frame().scale}
      onCropCommit={commitCrop}
      onCropDraft={(crop) => (cropDraftRef.current = crop)}
      resizable={(single === id || wholeGraphic === id) && store.editable && !folderFrames.get(id)?.collapsed}
      folder={(() => {
        const view = folderFrames.get(id);
        if (!view) return undefined;
        const collapsed = view.collapsed;
        return {
          name: view.name,
          hue: view.hue,
          collapsed,
          countLabel: t("mrnoteWorkspace.whiteboard.folderPages", { count: view.pages.length }),
          toggleLabel: t(collapsed ? "mrnoteWorkspace.whiteboard.folderOpen" : "mrnoteWorkspace.whiteboard.folderFold"),
          onToggle: () => toggleFolderFrame(id),
        };
      })()}
      editing={editing === id}
      onPointerDown={onItemPointerDown}
      onResizePointerDown={onResizePointerDown}
      onEdit={(each) => {
        if (!store.editable) return;
        // an equation box is written in the deck's equation editor (CANVAS-PPT-PORT P1)
        if (isEquationBox(store.get(each)) && canvasEquationCommands()?.edit(each)) return;
        setEditing(each);
      }}
      onCommitText={commitText}
      onCommitRuns={commitRuns}
      onRuns={keepRuns}
      onGrow={createNextTo}
      onAnchorPointerDown={onAnchorPointerDown}
      onLinked={createLinked}
      connectable={store.editable}
      connectLabel={t("mrnoteWorkspace.whiteboard.connectHandle")}
      onCommitSmartArt={commitSmartArt}
      onCommitLatex={commitLatex}
      onNeedHeight={growToFit}
      growLabel={t("mrnoteWorkspace.whiteboard.tool.sticky")}
      textPlaceholder={t("mrnoteWorkspace.whiteboard.stickyPlaceholder")}
      onContextMenu={openItemMenu}
      live={liveGeometry}
      placeholder={t("mrnoteWorkspace.whiteboard.stickyPlaceholder")}
      notebookId={notebookId}
    />
  );
  return (
    <>
      <div
        ref={rootRef}
        className={styles.board}
        data-testid="whiteboard-layer"
        hidden={!shown}
        // the keys' place when a press selects on the board (it takes them from a window's editor)
        tabIndex={-1}
        // while writing, the ink layer draws the board's ink itself
        data-inking={toolsOpen && (tool === "pen" || tool === "eraser") ? "" : undefined}
        aria-label={t("mrnoteWorkspace.whiteboard.layer")}
        role="group"
      >
        <div ref={guidesRef} className={styles.guides} aria-hidden="true" />
        {single && editable && isWire(store.get(single)) && !linkDraft ? (
          <WireHandles
            id={single}
            labels={{ end: t("mrnoteWorkspace.whiteboard.connectorEndHandle"), segment: t("mrnoteWorkspace.whiteboard.connectorSegmentHandle"), control: t("mrnoteWorkspace.whiteboard.connectorControlHandle") }}
            onEnd={beginWireEnd}
            onSegment={beginSegment}
            onControl={beginControl}
          />
        ) : null}
        {labelEditing && store.get(labelEditing.id)
          ? (() => {
              const editor = (
              <input
                className={styles.connectorLabelEditor}
                style={{ left: labelEditing.at.x, top: labelEditing.at.y }}
                defaultValue={String(wireOf(store.get(labelEditing.id))?.data.label ?? "")}
                autoFocus
                aria-label={t("mrnoteWorkspace.whiteboard.connectorLabel")}
                data-testid="whiteboard-connector-label"
                onPointerDown={(event) => event.stopPropagation()}
                onKeyDown={(event) => {
                  event.stopPropagation();
                  if (event.key === "Escape") setLabelEditing(null);
                  else if (event.key === "Enter" && !event.nativeEvent.isComposing) event.currentTarget.blur();
                }}
                onBlur={(event) => {
                  const id = labelEditing.id;
                  const next = event.currentTarget.value.trim().slice(0, 500);
                  setLabelEditing(null);
                  const element = wireOf(store.get(id));
                  if (!element || String(element.data.label ?? "") === next) return;
                  store.perform([wirePatchFor(store, id, { label: next || null })]);
                }}
              />
              );
              
              // unseen under the window): the layer drawn above the windows, at the top of it
              return aboveHost ? createPortal(<div className={styles.labelEditorAbove}>{editor}</div>, aboveHost) : editor;
            })()
          : null}
        {baseIds.map((id) => renderItem(id))}
        {/* pins over the cards they are stuck in (the lines themselves run under the things) */}
        <BoardPins className={styles.pins} />
        <PageCards
          store={pageMap}
          notebookId={notebookId}
          pages={pageInfo}
          childCount={childPageCount}
          selected={pageSelected}
          scale={() => frame().scale}
          onSelect={setPageSelected}
          onOpen={openPageCard}
          hidden={hiddenPages}
          opensOnClick={(pageId) => tabCardPages(notebookId).has(pageId)}
          onNewChild={(pageId) => void newChildPage(pageId)}
        />
      </div>
      {/* a save the canvas's side panel could not make, shown above the board (CONTRACTS 11.6b) */}
      <CanvasSidePanelSaveHint />
      {/* editors drawn with React in the canvas's side panel (a PDF page's) are drawn through this tree */}
      <CanvasSnapshotPortals />
      {aboveHost && shown && aboveIds.length ? createPortal(<>{aboveIds.map((id) => renderItem(id, windowZ.get(stackedOver(id) as string)))}</>, aboveHost) : null}
      {toolsOpen && (tool === "pen" || tool === "eraser") && store.editable
        ? createPortal(<InkSurface store={store} notebookId={notebookId} tool={tool} color="#1f2328" pen={inkPen} eraser={toolState.eraser} inkToShape={toolState.inkToShape} toWorld={toWorld} frame={frame} topKey={topKey} />, document.body)
        : null}


      {selectionPaneOpen && shown
        ? createPortal(
            <BoardSelectionPane
              board={store}
              windows={stackWindows}
              windowTitles={windowTitles}
              selection={selection}
              onSelect={(id, additive) => setSelection((now) => (additive ? new Set(now.has(id) ? [...now].filter((each) => each !== id) : [...now, id]) : new Set([id])))}
              onWindow={(id) => focusWindow(id)}
              onMoved={(moved) => {
                if (moved.ops.length) store.perform(moved.ops);
                restackWindows(moved.windows);
              }}
              onClose={() => setSelectionPaneOpen(false)}
            />,
            document.body,
          )
        : null}
      {itemMenu ? (
        <PointerContextMenu
          x={itemMenu.x}
          y={itemMenu.y}
          label={t("mrnoteWorkspace.whiteboard.layer")}
          testId="whiteboard-item-menu"
          onClose={() => setItemMenu(null)}
          entries={[
            ...(store.editable
              ? [
                  ...(selection.size > 1 ? [{ id: "group", label: t("mrnoteWorkspace.whiteboard.group"), shortcut: "⌘G", onSelect: groupSelection, testId: "whiteboard-item-menu-group" }] : []),
                  { id: "front", label: t("mrnoteWorkspace.whiteboard.front"), onSelect: () => restack("front"), testId: "whiteboard-item-menu-front" },
                  { id: "back", label: t("mrnoteWorkspace.whiteboard.back"), onSelect: () => restack("back"), testId: "whiteboard-item-menu-back" },
                  // the board's backdrop (a cork board, a map): under everything, no longer pressed or caught
                  { id: "background", label: t("mrnoteWorkspace.whiteboard.setBackground"), onSelect: () => setBackground(selected(), true), testId: "whiteboard-item-menu-background" },
                  ...(convertLayouts && selection.size === 1 && pptObjects && !legacyViewOn()
                    ? (() => {
                        const element = store.get([...selection][0]!);
                        const block = element?.kind === "block" && !element.group_id && element.data.lock !== true ? (element.data.block as PresentationBlock | undefined) : undefined;
                        if (!block || (block.type !== "text" && block.type !== "shape")) return [];
                        const can = convertLayouts.presentationBlockConvertsToSmartArt(block);
                        return [
                          {
                            id: "convertToSmartArt",
                            label: t("presentation.home.convertToSmartArt"),
                            disabled: !can,
                            ...(can ? {} : { disabledReason: t("presentation.home.convertToSmartArtNeedsText") }),
                            onSelect: () => undefined,
                            testId: "whiteboard-item-menu-convert-to-smartart",
                            submenu: convertLayouts.POWERPOINT_CONVERT_TO_SMARTART_LAYOUTS.map(({ office, layoutId }) => ({
                              id: `convertToSmartArt-${office}`,
                              label: t(`presentation.convertToSmartArt.layout.${office}` as "presentation.convertToSmartArt.layout.process1"),
                              disabled: !layoutId,
                              ...(layoutId ? {} : { disabledReason: t("presentation.home.convertToSmartArtUnavailable") }),
                              onSelect: () => {
                                if (layoutId) convertSelectionToSmartArt(layoutId);
                              },
                              testId: `whiteboard-item-menu-convert-to-smartart-${office}`,
                            })),
                          },
                        ];
                      })()
                    : []),
                  { id: "separator", separator: true as const },
                  { id: "delete", label: t("mrnoteWorkspace.whiteboard.delete"), shortcut: "Delete", danger: true, onSelect: removeSelection, testId: "whiteboard-item-menu-delete" },
                ]
              : [{ id: "readOnly", label: t("mrnoteWorkspace.whiteboard.readOnly"), disabled: true, onSelect: () => undefined }]),
          ]}
        />
      ) : null}
      {/* the line being drawn or an end being moved, over everything (the windows too): the line in the style it will
          take, the thing it would join outlined with its four anchors, and the point it takes */}
      {linkDraft && shown ? createPortal(<LinkOverlay draft={linkDraft} />, document.body) : null}
      {hoverWindow && !linkDraft && toolsOpen && editable && shown
        ? createPortal(
            <div className={styles.windowAnchors} data-window-anchor="" style={{ left: hoverWindow.rect.left, top: hoverWindow.rect.top, width: hoverWindow.rect.width, height: hoverWindow.rect.height }}>
              {ANCHOR_SIDES.map((side) => (
                <span
                  key={side}
                  className={styles.anchor}
                  data-side={side}
                  data-window-anchor=""
                  title={t("mrnoteWorkspace.whiteboard.connectHandle")}
                  data-testid={`whiteboard-window-anchor-${side}`}
                  onPointerDown={(event) => {
                    const pageId = hoverWindow.pageId;
                    beginLink(event, { window: { page_id: pageId } }, side);
                  }}
                />
              ))}
            </div>,
            document.body,
          )
        : null}
      {backdropMenu ? (
        <PointerContextMenu
          x={backdropMenu.x}
          y={backdropMenu.y}
          label={t("mrnoteWorkspace.whiteboard.layer")}
          testId="whiteboard-backdrop-menu"
          onClose={() => setBackdropMenu(null)}
          entries={[{ id: "unlock", label: t("mrnoteWorkspace.whiteboard.unlockBackground"), onSelect: () => setBackground([backdropMenu.id], false), testId: "whiteboard-backdrop-menu-unlock" }]}
        />
      ) : null}
      {marquee
        ? createPortal(<div className={styles.marquee} style={{ left: marquee.x, top: marquee.y, width: marquee.width, height: marquee.height }} />, document.body)
        : null}
      {/* mounted afresh each time the pen is taken: it says so for a few seconds, then goes */}
      {inking && shown ? <PenEscHint label={t("mrnoteWorkspace.whiteboard.penEscHint")} /> : null}
      {lassoLoop && lassoLoop.length > 1
        ? createPortal(
            <svg className={styles.lassoLoop} data-testid="whiteboard-lasso" aria-hidden="true">
              <polyline points={lassoLoop.map((point) => `${point.x},${point.y}`).join(" ")} />
            </svg>,
            document.body,
          )
        : null}
      {placing
        ? createPortal(
            <div
              className={styles.placing}
              data-testid="whiteboard-placing"
              data-shape={tool === "shape" ? "" : undefined}
              style={{ left: placing.left, top: placing.top, width: placing.width, height: placing.height }}
            >
              {/* a shape is drawn out as itself (PowerPoint's Insert > Shapes), by the placed shape's own renderer */}
              {tool === "shape" ? <BoardShapeArt element={shapePreviewElement(shapeType, placing.width, placing.height, placing.scale)} /> : null}
              <span className={styles.placingSize} data-testid="whiteboard-placing-size">{placing.label}</span>
            </div>,
            document.body,
          )
        : null}
      {
}
      {contextBar.mounted || drawRibbon || pptObjects ? createPortal(<div ref={setContextPopups} className={styles.contextPopups} data-whiteboard-popups="" />, document.body) : null}
      {pptObjects && shown ? (
        <CanvasEquationLayer
          store={store}
          rootRef={rootRef}
          selection={selection}
          select={selectOne}
          topKey={topKey}
          view={canvasView}
          anchor={barAnchor}
          popups={contextPopups}
          otherRibbon={Boolean(ribbonElements) || drawRibbon}
        />
      ) : null}
      {drawRibbon
        ? createPortal(
            <PortalLayerProvider layer={contextPopups}>
              <BoardDrawRibbon anchor={barAnchor} editable={store.editable} inkPresent={order.some((id) => store.get(id)?.kind === "ink")} />
            </PortalLayerProvider>,
            document.body,
          )
        : null}
      {(() => {
        // the Text Pane of the deck SmartArt selected (closed when the graphic is no longer the selection)
        const group = deckPane ? store.get(deckPane) : undefined;
        const shown = group && ribbonElements?.kind === "smartart" && ribbonElements.elements[0]?.id === deckPane;
        // (the board's own: a press or a key in it keeps the graphic selected and is not the canvas's)
        return shown ? (
          <div data-whiteboard-toolbar="" style={{ display: "contents" }}>
          <DeckSmartArtTextPane
            key={group.id}
            store={store}
            group={group}
            outline={deckSmartArtOutline(store, group)}
            writable={store.editable}
            topKey={topKey}
            onDone={() => keepGraphicSelected(group.id)}
            onClose={() => setDeckPane(null)}
          />
          </div>
        ) : null;
      })()}
      {contextBar.mounted && ribbonElements && !drawRibbon && !dockPanel
        ? createPortal(
            <PortalLayerProvider layer={contextPopups}>
            <BoardRibbon
              kind={ribbonElements.kind}
              elements={ribbonElements.elements}
              editable={store.editable}
              onPatch={formatSelection}
              onPatchEach={formatEach}
              onInkStyle={(change) => formatEach((element) => inkRestyled(element, change))}
              onInkConvert={(mode) => void convertInk(mode)}
              inkNotice={inkNotice}
              cropping={cropping !== null && ribbonElements.elements.some((element) => element.id === cropping)}
              onCropMode={() => {
                const only = ribbonElements.elements.length === 1 ? ribbonElements.elements[0]! : null;
                if (!only || only.kind !== "image" || only.data.lock === true || !store.editable) return;
                // pressed again: what was cropped is kept (commitCrop ends the mode)
                if (cropping === only.id) commitCrop(only.id, cropDraftRef.current ?? pictureFormat(only).crop);
                else {
                  cropDraftRef.current = null;
                  setCropping(only.id);
                }
              }}
              onChangeShape={(preset) => {
                
                const lineType = lineTypeOfShapeKind(normalizeShapeKind(preset));
                if (lineType && relineSelection(lineType.route, lineType)) return;
                // Change Shape (PowerPoint's, the deck's rule): a new preset on each selected shape that can change --
                // its words, fill and line kept, its text frame fitted to the new outline
                void import("@/lib/presentation-shape-style-adapter").then(({ presentationCanChangeShape, presentationCanChangeToShape, presentationShapeConversionPatch }) => {
                  const kind = normalizeShapeKind(preset);
                  if (!presentationCanChangeToShape(kind)) return;
                  const ops: BoardOp[] = [];
                  for (const id of selected()) {
                    const element = store.get(id);
                    if (!element || !isShapeBlock(element) || element.data.lock === true) continue;
                    const block = element.data.block as PresentationShapeBlock;
                    if (!presentationCanChangeShape(block) || block.shape === kind) continue;
                    const next: Record<string, unknown> = { ...block, ...presentationShapeConversionPatch(kind, block), id };
                    for (const key of Object.keys(next)) if (next[key] === undefined) delete next[key];
                    ops.push({ op: "patch", id, set: { data: { block: next } } });
                  }
                  if (ops.length && store.editable) store.perform(ops);
                });
              }}
              onSmartArtConvert={(target) => {
                const art = deckSmartArtOf(store, selection);
                if (!art || !store.editable) return;
                const id = art.group.id;
                void convertDeckSmartArt(store, id, target, topKey).then((done) => {
                  if (done && target === "shapes") setSelection(new Set(membersOf(id)));
                  else if (done) setSelection(new Set());
                });
              }}
              onConvertToSmartArt={pptObjects ? convertSelectionToSmartArt : undefined}
              lineEnds={selectedLineEnds}
              onTextList={
                pptObjects
                  ? (command) => {
                      // Bullets, Numbering, list level on each selected deck text box (the deck's writers), one step
                      void import("@/lib/mrnote-workspace/whiteboard/ppt/text-box").then(({ deckTextListData }) => {
                        const ops: BoardOp[] = [];
                        for (const id of selected()) {
                          const element = store.get(id);
                          if (!element || !isTextBlock(element) || element.data.lock === true) continue;
                          const data = deckTextListData(element, command);
                          if (data) ops.push({ op: "patch", id, set: { data } });
                        }
                        if (ops.length && store.editable) store.perform(ops);
                      });
                    }
                  : undefined
              }
              convertToSmartArtSource={(() => {
                const only = selection.size === 1 ? store.get([...selection][0]!) : undefined;
                return only?.kind === "block" && !only.group_id && only.data.lock !== true ? ((only.data.block as PresentationBlock | undefined) ?? null) : null;
              })()}
              onGraphicConvert={() => {
                // Graphics Format > Convert to Shape (the deck's rule, lib/presentation-office-graphic-shapes): the icon's
                // pieces as freeform shapes where it stood, selected, ungrouped as Office leaves them (P5)
                const id = selected().length === 1 ? selected()[0]! : null;
                const element = id ? store.get(id) : undefined;
                if (!element || !isIconBlock(element) || element.data.lock === true || !store.editable) return;
                void Promise.all([import("@/lib/office-icons/catalog"), import("@/lib/office-icons/icon-svg"), import("@/lib/presentation-office-graphic-shapes")]).then(([catalog, svg, shapes]) => {
                  const entry = catalog.officeIconCatalog().find((each) => each.id === element.data.icon);
                  const markup = entry ? svg.officeIconSvg(entry, iconColor(element)) : null;
                  if (!markup) return;
                  const order = store.order();
                  const at = order.indexOf(element.id);
                  const nextZ = at >= 0 && at + 1 < order.length ? (store.get(order[at + 1]!)?.z ?? null) : null;
                  const made = iconAsShapesOps(element, markup, (graphic, newId) => shapes.officeGraphicAsShapes(graphic as PresentationImageBlock, [graphic], undefined, newId), shapes.officeGraphicSvgSrc, nextZ, newElementId, keyBetween);
                  if (!made) {
                    toast({ description: t("presentation.officeGraphic.convertToShapeUnavailable") });
                    return;
                  }
                  store.perform(made.ops as BoardOp[]);
                  setSelection(new Set(made.ids));
                });
              }}
              onGraphic={(edit) => {
                // Graphics Format on each selected icon (one undo step): the deck's own graphic helpers
                const ops: BoardOp[] = [];
                for (const id of selected()) {
                  const element = store.get(id);
                  if (!element || !isIconBlock(element) || element.data.lock === true) continue;
                  const block = element.data.block as Record<string, unknown>;
                  const next = edit({ ...block, id } as unknown as PresentationImageBlock) as unknown as Record<string, unknown> | null;
                  if (next) ops.push({ op: "patch", id, set: { data: { block: { ...next, id } } } });
                }
                if (ops.length && store.editable) store.perform(ops);
              }}
              onCropToRatio={(ratio) => {
                const ops: BoardOp[] = [];
                for (const element of ribbonElements.elements) {
                  if (element.kind !== "image" || element.data.lock === true) continue;
                  const stored = store.get(element.id);
                  if (!stored) continue;
                  if (ratio === null) ops.push({ op: "patch", id: element.id, set: { xywh: uncropped(element), data: pictureData(stored, { crop: null }) } });
                  else {
                    const cropped = cropToRatio(element, ratio);
                    ops.push({ op: "patch", id: element.id, set: { xywh: cropped.xywh, data: pictureData(stored, { crop: cropped.crop }) } });
                  }
                }
                if (ops.length && store.editable) store.perform(ops);
              }}
              textPaneOpen={ribbonElements.elements.length === 1 && (editing === ribbonElements.elements[0]!.id || deckPane === ribbonElements.elements[0]!.id)}
              smartArtItem={smartArtNode && ribbonElements.elements.length === 1 && smartArtNode.id === ribbonElements.elements[0]!.id ? smartArtNode.item : null}
              onSmartArtNodes={(nodes, item) => {
                const only = ribbonElements.elements.length === 1 ? ribbonElements.elements[0]! : null;
                if (!only || !store.editable) return;
                store.perform([{ op: "patch", id: only.id, set: { data: { nodes: nodes as unknown as Record<string, unknown>[] } } }]);
                setSmartArtNode(item === null ? null : { id: only.id, item });
              }}
              altTextOpen={altTextId !== null && ribbonElements.elements.some((element) => element.id === altTextId)}
              onAltText={() => setAltTextId(ribbonElements.elements.length === 1 ? ribbonElements.elements[0]!.id : null)}
              onSelectionPane={() => setSelectionPaneOpen((open) => !open)}
              editingId={editing}
              onToggleTextPane={() => {
                const only = ribbonElements.elements.length === 1 ? ribbonElements.elements[0] : null;
                if (!only) return;
                // a deck graphic: PowerPoint's Text Pane beside it (CANVAS-PPT-PORT P2)
                if (only.data.deck) {
                  setDeckPane((open) => (open === only.id ? null : only.id));
                  return;
                }
                if (!store.editable) return;
                // open: its outline is written in place; open already: written, and closed (as a blur commits it)
                if (editing === only.id) (document.activeElement as HTMLElement | null)?.blur();
                else setEditing(only.id);
              }}
              arrange={arrangeSelection}
              regroup={regroupRecord() ? regroupSelection : undefined}
              grouped={[...selection].some((id) => Boolean(store.get(id)?.group_id))}
              onEditText={() => {
                const only = ribbonElements.elements.length === 1 ? ribbonElements.elements[0] : null;
                if (!only || !store.editable) return;
                // a line's words are its label, written where it is drawn and moving with it (PowerPoint keeps a
                
                if (wireOf(store.get(only.id))) {
                  const at = edgeMids.current.get(only.id);
                  if (at) setLabelEditing({ id: only.id, at });
                  return;
                }
                setEditing(only.id);
              }}
              onFront={() => restack("front")}
              onBack={() => restack("back")}
              onDelete={removeSelection}
              anchor={barAnchor}
              motionState={contextBar.state}
              compact
            />
            </PortalLayerProvider>,
            document.body,
          )
        : null}
      {altTextId && store.get(altTextId)
        ? createPortal(
            <BoardAltText element={store.get(altTextId) as BoardElement} editable={store.editable} onClose={() => setAltTextId(null)} onPatch={(data) => store.perform([{ op: "patch", id: altTextId, set: { data } }])} />,
            document.body,
          )
        : null}
      {contextBar.mounted && !ribbonElements && !drawRibbon && !equationTab
        ? createPortal(
            <PortalLayerProvider layer={contextPopups}>
            <BoardToolbar
              contextOnly
              motionState={contextBar.state}
              anchor={barAnchor}
              tool={tool}
              shapeType={shapeType}
              editable={store.editable}
              hasSelection={selection.size > 0}
              connector={
                connectorLook && connectorId ? (
                  <ConnectorBar
                    look={connectorLook}
                    onChange={restyleConnector}
                    onLabel={() => {
                      const edge = edgeMids.current.get(connectorId);
                      if (edge) setLabelEditing({ id: connectorId, at: edge });
                    }}
                  />
                ) : undefined
              }
              canUndo={store.canUndo()}
              canRedo={store.canRedo()}
              onTool={setTool}
              onInsert={() => void pickObject()}
              onGroup={groupSelection}
              onShapeType={(type) => {
                setShapeType(type);
                setTool("shape");
              }}
              onColor={recolor}
              onDelete={removeSelection}
              onUndo={() => store.undo()}
              onRedo={() => store.redo()}
              onFront={() => restack("front")}
              onBack={() => restack("back")}
              onClose={() => {
                setTool("select");
                setWhiteboardToolsOpen(false);
              }}
            />
            </PortalLayerProvider>,
            document.body,
          )
        : null}
    </>
  );
}


 
interface FolderFrameView {
  name: string;
  hue: string;
  collapsed: boolean;
  countLabel: string;
  toggleLabel: string;
  onToggle(): void;
}

interface BoardItemProps {
  /** A frame drawn for a sidebar folder. */
  folder?: FolderFrameView;
  /** A text box's runs at the writing's end, and a format put on the words selected while writing. */
  onCommitRuns(id: string, runs: TextRun[], how: "blur" | "escape" | "next"): void;
  onRuns(id: string, runs: TextRun[]): void;
  /** Over a window in the one order: drawn in the "above" layer at that window's z-index. */
  zAbove?: number;
  store: BoardStore;
  notebookId: string;
  id: string;
  selected: boolean;
  /** A SmartArt's one shape selected (its outline item's index), or null. */
  smartArtItem?: number | null;
  /** A deck SmartArt's member whose graphic is being worked on (something of it selected): its "[Text]" prompts show. */
  smartArtActive?: boolean;
  /** A picture being cropped (Picture Format > Crop): its crop handles shown. */
  cropping?: boolean;
  cropScale?(): number;
  onCropCommit?(id: string, crop: PictureCrop | null): void;
  onCropDraft?(crop: PictureCrop): void;
  resizable: boolean;
  editing: boolean;
  placeholder: string;
  onPointerDown(event: React.PointerEvent, id: string): void;
  onResizePointerDown(event: React.PointerEvent, id: string, corner?: ResizeCorner): void;
  onEdit(id: string): void;
  onCommitText(id: string, text: string, how?: "blur" | "escape" | "next"): void;
  onGrow(id: string, side: GrowSide): void;
  /** A press on a side's anchor or + (a drag connects from that side; a press alone calls onClick). */
  onAnchorPointerDown(event: React.PointerEvent, id: string, side: ConnectorAnchor, onClick?: () => void): void;
  /** A selected thing's + (not a sticky note's): its copy on that side, joined by a line. */
  onLinked(id: string, side: ConnectorAnchor): void;
  /** Its anchors show on hover (the board can be written). */
  connectable: boolean;
  connectLabel: string;
  onCommitSmartArt(id: string, outline: string, how?: "blur" | "escape" | "next"): void;
  onCommitLatex(id: string, latex: string, how?: "blur" | "escape" | "next"): void;
  onNeedHeight(id: string, height: number): void;
  growLabel: string;
  textPlaceholder: string;
  onContextMenu(event: React.MouseEvent, id: string): void;
  live: LiveGeometry;
}

/** A group of things (not a SmartArt graphic's): formatted as the things it holds. */
function isPlainGroup(element: BoardElement | undefined): boolean {
  return element?.kind === "group" && !element.data.smartart;
}







export function formattedSelection(selected: readonly BoardElement[]): { kind: "graphic" | "text" | "shape" | "smartart" | "ink" | "image" | "sticky"; elements: BoardElement[] } | null {
  const elements = selected
    .filter((element) => !isPlainGroup(element))
    .map((element) => (isShapeBlock(element) ? shapeView(element) : isPictureBlock(element) ? pictureView(element) : element));
  if (!elements.length) return null;
  // icons only: PowerPoint's Graphics Format (P3, the deck's graphic fields)
  if (elements.every((element) => isIconBlock(element))) return { kind: "graphic", elements };
  // a deck text box: the text box ribbon (its Font and Paragraph groups read and write the deck's block, P5)
  const kindOf = (element: BoardElement) => (isTextBlock(element) ? "text" : element.kind);
  const kind = kindOf(elements[0]!);
  return (kind === "text" || kind === "shape" || kind === "smartart" || kind === "ink" || kind === "image" || kind === "sticky") && elements.every((element) => kindOf(element) === kind) ? { kind, elements } : null;
}

/** A key that types a character into what has the focus (not Space: Space held pans the canvas). */
function typedCharacter(event: KeyboardEvent): boolean {
  return event.key.length === 1 && event.key !== " " && !event.metaKey && !event.ctrlKey && !event.altKey;
}

/** Whether a selected thing is written in from the keys: a note, a shape, a text box (not a picture, a line, an
 *  equation, a card, a group, a locked thing) -- the things a double click writes in. */
function writtenByKeys(element: BoardElement | undefined): boolean {
  if (!element || element.data.lock === true) return false;
  if (element.kind === "sticky" || element.kind === "shape" || element.kind === "text") return true;
  if (element.kind !== "block" || isConnectorBlock(element) || isEquationBox(element)) return false;
  return (element.data.block as { type?: unknown } | undefined)?.type !== "image";
}

const NO_MEMBERS: readonly BoardElement[] = [];

/** The deck's SmartArt label fit, loaded with the deck's text drawing (the canvas's blocks bring it). */
let labelFitScale: ((block: PresentationBlock, siblings: readonly PresentationBlock[], minScale?: number) => number | null) | null = null;

/** The one scale a SmartArt label's words are drawn at with its graphic (null: not a label, or not known yet). */
function useLabelFitScale(id: string, blocks: readonly PresentationBlock[] | undefined): number | null {
  const [fit, setFit] = useState(() => labelFitScale);
  useEffect(() => {
    if (!blocks || fit) return undefined;
    let live = true;
    void import("@/lib/presentation/text-layout-css").then((module) => {
      labelFitScale = module.smartArtLabelFitScale;
      if (live) setFit(() => module.smartArtLabelFitScale);
    });
    return () => {
      live = false;
    };
  }, [blocks, fit]);
  return useMemo(() => {
    const own = blocks?.find((block) => block.id === id);
    return own && fit ? fit(own, blocks!, smartArtFitFloor(blocks!)) : null;
  }, [blocks, fit, id]);
}

const BoardItem = memo(function BoardItem(props: BoardItemProps) {
  const { store, id } = props;
  const stored = useSyncExternalStore(
    useCallback((listener: () => void) => store.subscribeElement(id, listener), [store, id]),
    () => store.get(id),
    () => undefined,
  );
  // an equation box being written is drawn by the deck's editor alone (CANVAS-PPT-PORT P1)
  const equationState = useSyncExternalStore(subscribeCanvasEquationState, canvasEquationState, canvasEquationState);
  // an empty SmartArt shape's "[Text]": drawn whenever the board is being edited, as PowerPoint's Normal view draws it
  
  // or on a board that cannot be edited (a public link)
  const touring = useSyncExternalStore(subscribeCanvasFrameTour, canvasFrameTourOn, () => false);
  const promptHidden = touring || !store.editable;
  // the revert view (CANVAS-PPT-PORT, `?board-legacy=1`): an upgraded element drawn as it was
  // (a connector block is drawn by the line layer as the wire it is, its item empty as an older wire's: P4)
  const element = useMemo(() => {
    const shown = stored && legacyViewOn() ? drawnAs(stored, true) : stored;
    return shown && isConnectorBlock(shown) ? { ...connectorView(shown), xywh: [0, 0, 0, 0] as XYWH } : shown;
  }, [stored]);
  const live = useSyncExternalStore(
    useCallback((listener: () => void) => props.live.subscribe(id, listener), [props.live, id]),
    () => props.live.get(id),
    () => undefined,
  );
  const incoming = useSyncExternalStore(
    subscribeIncoming,
    () => incomingDelay(id),
    () => null,
  );
  const nodeRef = useRef<HTMLDivElement | null>(null);
  // a card's height is laid out by its object; the board keeps it (quietly) for what reads it
  useEffect(() => {
    const node = nodeRef.current;
    if (!node || element?.kind !== "card" || typeof ResizeObserver === "undefined") return undefined;
    let timer: ReturnType<typeof setTimeout> | null = null;
    const observer = new ResizeObserver(() => {
      if (timer) clearTimeout(timer);
      timer = setTimeout(() => {
        const current = store.get(id);
        if (!current || !store.editable) return;
        const scale = node.offsetHeight;
        if (scale > 0 && Math.abs(scale - current.xywh[3]) > 2) {
          const [cx, cy, cw] = current.xywh;
          store.performQuiet([{ op: "patch", id, set: { xywh: [cx, cy, cw, scale] } }]);
        }
      }, 400);
    });
    observer.observe(node);
    return () => {
      if (timer) clearTimeout(timer);
      observer.disconnect();
    };
  }, [element?.kind, id, store]);
  const groupOf = element?.group_id ?? null;
  const smartArtSiblings = useCallback(() => (groupOf ? smartArtMembers(store, groupOf) : []), [groupOf, store]);
  // a SmartArt label's words are drawn at the graphic's one size: the largest at which every label's words fit its shape
  // (PowerPoint's SmartArt autofit; the deck's smartArtLabelFitScale) -- worked out again when any label's words or box
  
  // was drawn at the graphic's largest size, a character a line, out of the shape)
  const labelGroup = stored && isSmartArtLabel(stored) ? groupOf : null;
  const graphicRef = useRef<{ key: string; members: readonly BoardElement[] }>({ key: "", members: NO_MEMBERS });
  const graphic = useSyncExternalStore(
    useCallback((listener: () => void) => (labelGroup ? store.subscribe(listener) : () => undefined), [labelGroup, store]),
    () => {
      if (!labelGroup) return NO_MEMBERS;
      const members = smartArtMembers(store, labelGroup);
      const key = smartArtFitKey(members);
      if (key !== graphicRef.current.key) graphicRef.current = { key, members };
      return graphicRef.current.members;
    },
    () => NO_MEMBERS,
  );
  const drafts = useSyncExternalStore(
    useCallback(
      (listener: () => void) => {
        const offs = graphic.filter(isSmartArtLabel).map((member) => subscribeBoardRichText(member.id, listener));
        return () => offs.forEach((off) => off());
      },
      [graphic],
    ),
    () => JSON.stringify(graphic.flatMap((member) => {
      const writing = boardRichTextSelection(member.id);
      return writing ? [[member.id, textFromRuns([...writing.runs])]] : [];
    })),
    () => "[]",
  );
  const t = useTranslations("console-notebooks");
  const promptWords = promptHidden ? undefined : t("office.smartArtTextPane.placeholder");
  const slideBlocks = useMemo(
    () => (graphic.length ? smartArtSlideBlocks(graphic, new Map(JSON.parse(drafts) as [string, string][]), promptWords) : undefined),
    [drafts, graphic, promptWords],
  );
  const labelFit = useLabelFitScale(id, slideBlocks);
  // the box a deck object's words are drawn in, for the editor that writes them in place (ppt/writing-box); read
  // again when the drawing says it (a box made and written in at once is drawn in the same pass)
  // (heard only by the one element being written in: a board's every item is not drawn again as blocks come and go)
  const writesBlock = props.editing && element?.kind === "block";
  const writingBoxVersion = useSyncExternalStore(
    useCallback((listener: () => void) => (writesBlock ? subscribeBlockWritingBox(id, listener) : () => undefined), [id, writesBlock]),
    () => (writesBlock ? blockWritingBoxVersion(id) : 0),
    () => 0,
  );
  const writingBox = useMemo(
    () => (writesBlock ? blockWritingBox(id) : null),
    // eslint-disable-next-line react-hooks/exhaustive-deps -- the version is the store's change; the element's words and size change the box
    [id, writesBlock, writingBoxVersion, element],
  );
  if (!element) return null;
  // the revert view: an upgraded SmartArt is drawn by its group as it was, its laid-out members not at all
  if (stored && legacyViewOn() && hiddenInLegacyView(stored, (each) => store.get(each))) return null;
  // while dragged or resized, the gesture's geometry (whole units, the value the release keeps)
  const geometry = live ?? element.xywh;
  const [x, y, w, h] = geometry;
  const drawn = live ? { ...element, xywh: geometry } : element;
  const writingLook = element.kind === "block" && props.editing ? blockWritingLook(element) : null;
  const writingPaint = writingLook
    ? (() => {
        // (the size is the box's own -- the graphic's fitted one for a SmartArt label -- not the style's)
        const { fontSize: _size, ...look } = runCss(writingLook.style);
        void _size;
        // in the box its words are drawn in (their face, their line, the box's margins: ppt/writing-box), so they
        
        const box = writingBox ?? {};
        return writingLook.align === "center" && writingLook.middle ? { ...look, ...box } : { ...look, ...box, textAlign: writingLook.align };
      })()
    : undefined;
  const fill = typeof element.data.fill === "string" ? element.data.fill : undefined;
  // turned about its middle (CONTRACTS 18.5b): the selection box and the handles are its own, so they turn with it
  const rotation = typeof element.data.rotation === "number" && element.data.rotation ? element.data.rotation : 0;
  const background = element.data.layer === "background";
  return (
    <div
      ref={nodeRef}
      className={`${styles.item} ${styles[`item_${element.kind}`] ?? ""}${props.folder ? ` ${styles.item_folder}` : ""}`}
      data-folder-frame={props.folder ? "" : undefined}
      data-folder-collapsed={props.folder?.collapsed ? "" : undefined}
      data-board-id={id}
      data-board-kind={element.kind}
      data-selected={props.selected ? "" : undefined}
      // Arrange > Flip (the drawing mirrored, its words not) and Lock
      data-flip-h={element.data.flip_h === true ? "" : undefined}
      data-flip-v={element.data.flip_v === true ? "" : undefined}
      data-locked={element.data.lock === true ? "" : undefined}
      // its Alt Text is what a screen reader says for it; a decorative one is skipped
      aria-label={typeof element.data.alt_text === "string" && element.data.decorative !== true ? element.data.alt_text : undefined}
      aria-hidden={element.data.decorative === true ? true : undefined}
      // the board's backdrop: under everything, never pressed or caught (unlocked from the canvas's menu)
      data-layer={background ? "background" : undefined}
      // its shadow: none, pinned paper, picked up (CONTRACTS 18.5c); none stated, the board's own
      data-shadow={(() => {
        const shadow = (element.data.style as { shadow?: unknown } | undefined)?.shadow;
        return shadow === "none" || shadow === "paper" || shadow === "lifted" ? shadow : undefined;
      })()}
      // coming in (the canvas AI's batch, animateIncoming): after its delay
      data-incoming={incoming !== null ? "" : undefined}
      onAnimationEnd={incoming !== null ? () => settleIncoming(id) : undefined}
      // a card's height is its object's (the title bar and the body in the object's proportion)
      style={{
        transform: `translate(${x}px, ${y}px)${rotation ? ` rotate(${rotation}deg)` : ""}`,
        ...(props.zAbove !== undefined ? { zIndex: props.zAbove } : {}),
        width: props.folder?.collapsed ? FOLDER_CARD_SIZE.width : w,
        height: element.kind === "card" ? undefined : props.folder?.collapsed ? FOLDER_CARD_SIZE.height : h,
        ...(props.folder ? ({ "--folder-hue": props.folder.hue } as CSSProperties) : {}),
        ...(element.kind === "sticky" && fill ? { background: fill } : {}),
        ...(incoming !== null ? ({ "--incoming-delay": `${incoming}ms` } as CSSProperties) : {}),
      }}
      onPointerDown={(event) => props.onPointerDown(event, id)}
      onContextMenu={(event) => props.onContextMenu(event, id)}
      // a press on the border of a note being written keeps the writing's focus (the press moves the note)
      onMouseDown={props.editing ? (event) => {
        if (!(event.target as Element).closest("[contenteditable='true']")) event.preventDefault();
      } : undefined}
      onDoubleClick={(event) => {
        if (element.kind === "sticky" || element.kind === "shape" || element.kind === "text" || element.kind === "smartart" || element.kind === "equation" || (element.kind === "block" && (element.data.block as { type?: unknown } | undefined)?.type !== "image")) {
          event.stopPropagation();
          props.onEdit(id);
        }
      }}
    >
      {element.kind === "shape" ? <BoardShapeArt element={drawn} /> : null}
      {element.kind === "sticky" || element.kind === "shape" ? (
        <ItemText
          text={textFromDoc(element.data.doc)}
          editing={props.editing}
          placeholder={element.kind === "sticky" ? props.placeholder : ""}
          onCommit={(text, how) => props.onCommitText(id, text, how)}
          fit={element.kind === "sticky" && typeof element.data.font_size !== "number"}
          onNeedHeight={element.kind === "sticky" ? (height) => props.onNeedHeight(id, height) : undefined}
          size={typeof element.data.font_size === "number" ? element.data.font_size : element.kind === "sticky" ? 18 : 16}
          centered={element.kind === "shape"}
          paint={
            element.kind === "shape" && typeof element.data.text_color === "string"
              ? { color: element.data.text_color }
              : element.kind === "sticky" && element.data.bold === true
                ? { fontWeight: 700 }
                : undefined
          }
        />
      ) : null}
      {element.kind === "text" ? (
        // its words as runs (the deck's run model): a format on the words selected while writing (BoardRichText)
        <BoardRichText
          id={id}
          runs={runsOf(element)}
          editing={props.editing}
          placeholder={props.textPlaceholder}
          onCommit={(runs, how) => props.onCommitRuns(id, runs, how)}
          onRuns={(runs) => props.onRuns(id, runs)}
          onNeedHeight={(height) => props.onNeedHeight(id, height)}
          size={typeof element.data.font_size === "number" ? element.data.font_size : 24}
          centered={element.data.align === "center"}
          paint={textBoxPaint(element)}
        />
      ) : null}
      {element.kind === "block" && equationState.editing !== id ? (
        <CanvasBlock
          element={props.editing && !isEquationBox(element) ? withoutWords(drawn) : drawn}
          promptSiblings={element.group_id ? smartArtSiblings : undefined}
          // a shape being written in shows no "[Text]" under the caret (PowerPoint takes it away as the writing starts;
          
          promptHidden={promptHidden || props.editing}
          fitScale={labelFit}
        />
      ) : null}
      {element.kind === "block" && props.editing && !isEquationBox(element) ? (
        // its words written in place (the deck's run model), over the deck's drawing of the rest (CANVAS-PPT-PORT P1)
        <BoardRichText
          id={id}
          runs={blockRuns(element)}
          editing
          placeholder=""
          onCommit={(runs, how) => props.onCommitRuns(id, runs, how)}
          onRuns={(runs) => props.onRuns(id, runs)}
          onNeedHeight={() => undefined}
          size={labelFit !== null ? Math.max(1, blockFontPx(element) * labelFit) : blockFontPx(element)}
          
          centered={writingLook?.align === "center" && Boolean(writingLook?.middle)}
          paint={writingPaint}
        />
      ) : null}
      {element.kind === "icon" ? <BoardIcon element={element} /> : null}
      {element.kind === "smartart" ? <BoardSmartArt element={drawn} selectedItem={props.smartArtItem ?? null} /> : null}
      {element.kind === "image" ? <BoardPicture element={element} /> : null}
      {(element.kind === "image" || isPictureBlock(element)) && props.cropping && props.cropScale && props.onCropCommit ? (
        <BoardCropOverlay element={isPictureBlock(element) ? pictureView(element) : element} scale={props.cropScale} onCommit={(crop) => props.onCropCommit?.(id, crop)} onDraft={props.onCropDraft} />
      ) : null}
      {element.kind === "equation" && !props.editing ? (
        <BoardEquation latex={String(element.data.latex ?? "")} size={typeof element.data.font_size === "number" ? element.data.font_size : 28} color={typeof element.data.color === "string" ? element.data.color : undefined} />
      ) : null}
      {element.kind === "equation" && props.editing ? (
        // its LaTeX, written in place (the drawing comes back when the writing ends)
        <ItemText
          text={String(element.data.latex ?? "")}
          editing
          placeholder=""
          size={15}
          centered={false}
          onCommit={(text, how) => props.onCommitLatex(id, text, how)}
        />
      ) : null}
      {element.kind === "smartart" && props.editing ? (
        // its words as an outline, one node a line, a tab deeper for a child (Office's text pane, in short)
        <div className={styles.smartArtEditor}>
          <ItemText
            text={smartArtOutline(element.data.nodes)}
            editing
            placeholder=""
            size={15}
            centered={false}
            tabs
            onCommit={(text, how) => props.onCommitSmartArt(id, text, how)}
          />
        </div>
      ) : null}
      {element.kind === "ink" ? <InkArt element={drawn} reach={INK_HIT_REACH_PX / Math.max(0.05, props.cropScale?.() ?? 1)} /> : null}
      {element.kind === "card" ? <BoardCard store={store} element={element} notebookId={props.notebookId} /> : null}
      {element.kind === "frame" && props.folder ? (
        <FolderFrameHead folder={props.folder} />
      ) : element.kind === "frame" ? (
        <div className={styles.frameTitle}>{String(element.data.title ?? "")}</div>
      ) : null}
      {
}
      {props.resizable && !props.cropping
        ? (element.kind === "card" ? (["se"] as const) : keepsRatioAtCorners(element) ? [...RESIZE_CORNERS, ...RESIZE_EDGES] : RESIZE_CORNERS).map((corner) => (
            <div
              key={corner}
              className={styles.resize}
              data-corner={corner}
              data-testid={corner === "se" ? "whiteboard-resize" : `whiteboard-resize-${corner}`}
              onPointerDown={(event) => props.onResizePointerDown(event, id, corner)}
            />
          ))
        : null}
      {props.connectable && !props.editing && !props.cropping && CONNECTABLE_KINDS.has(element.kind)
        ? // four anchors on hover (Miro, AFFiNE): a drag from one draws a line from that side
          ANCHOR_SIDES.map((side) => (
            <span
              key={side}
              className={styles.anchor}
              data-side={side}
              title={props.connectLabel}
              data-testid={`whiteboard-anchor-${side}`}
              onPointerDown={(event) => props.onAnchorPointerDown(event, id, side)}
            />
          ))
        : null}
      {props.resizable && !props.editing && !props.cropping && QUICK_CONNECT_KINDS.has(element.kind)
        ? GROW_SIDES.map((side) => (
            // a note's + puts the next note beside it (D); anything else's, its copy joined by a line (Miro); a drag from
            // either draws a line from that side
            <button
              key={side}
              type="button"
              className={styles.grow}
              data-side={side}
              aria-label={element.kind === "sticky" ? props.growLabel : props.connectLabel}
              title={element.kind === "sticky" ? props.growLabel : props.connectLabel}
              data-testid={`whiteboard-grow-${side}`}
              onPointerDown={(event) =>
                props.onAnchorPointerDown(event, id, GROW_ANCHOR[side], () => (element.kind === "sticky" ? props.onGrow(id, side) : props.onLinked(id, GROW_ANCHOR[side])))
              }
              onClick={(event) => event.stopPropagation()}
            >
              +
            </button>
          ))
        : null}
    </div>
  );
});

/**
 * A folder frame's title bar: the folder's icon, its name, how many pages it holds and the fold / open button. Folded,
 * the same parts make the folder card (a click on it, or its button, opens the frame again).
 */
function FolderFrameHead({ folder }: { folder: FolderFrameView }) {
  return (
    <div
      className={styles.folderHead}
      data-testid="whiteboard-folder-head"
      onClick={folder.collapsed ? (event) => {
        event.stopPropagation();
        folder.onToggle();
      } : undefined}
      onDoubleClick={(event) => {
        event.stopPropagation();
        folder.onToggle();
      }}
    >
      <FolderArtwork className={styles.folderIcon} open={!folder.collapsed} />
      <span className={styles.folderName} title={folder.name}>
        {folder.name}
      </span>
      <span className={styles.folderCount}>{folder.countLabel}</span>
      <button
        type="button"
        className={styles.folderToggle}
        aria-label={folder.toggleLabel}
        title={folder.toggleLabel}
        aria-expanded={!folder.collapsed}
        data-testid="whiteboard-folder-toggle"
        onPointerDown={(event) => event.stopPropagation()}
        onClick={(event) => {
          event.stopPropagation();
          folder.onToggle();
        }}
      >
        <svg viewBox="0 0 16 16" width="18" height="18" aria-hidden="true">
          <path d="M4 6l4 4 4-4" fill="none" stroke="currentColor" strokeWidth="1.6" strokeLinecap="round" strokeLinejoin="round" />
        </svg>
      </button>
    </div>
  );
}

/** A text box of its own (not a shape's words, a SmartArt's label or an equation): goes when it is left with no words. */
function isPlainTextBox(element: BoardElement | undefined): boolean {
  if (!element || element.group_id) return false;
  if (element.kind === "text") return true;
  const block = element.data.block as { type?: unknown; smartArtRole?: unknown; groupId?: unknown } | undefined;
  return element.kind === "block" && block?.type === "text" && !block.smartArtRole && !block.groupId && !isEquationBox(element);
}

/** A text box's words as they are stored. */
function boardWords(element: BoardElement | undefined): string {
  if (!element) return "";
  return textFromRuns(element.kind === "block" ? blockRuns(element) : runsOf(element));
}






function WireHandles(props: {
  id: string;
  labels: { end: string; segment: string; control: string };
  onEnd(event: React.PointerEvent, id: string, which: "from" | "to"): void;
  onSegment(event: React.PointerEvent, id: string, index: number, axis: "x" | "y"): void;
  onControl(event: React.PointerEvent, id: string, index: number): void;
}) {
  const edge = useBoardEdges().find((each) => each.id === props.id);
  if (!edge?.startAt || !edge.endAt) return null;
  const { id } = props;
  return (
    <>
      {edge.route === "elbow"
        ? (edge.segments ?? []).map((segment) => (
            <span
              key={`s${segment.index}`}
              className={styles.wireSegment}
              data-axis={segment.axis}
              style={{ left: segment.at.x, top: segment.at.y }}
              title={props.labels.segment}
              data-wire-handle=""
              data-testid={`whiteboard-connector-segment-${segment.index}`}
              onPointerDown={(event) => props.onSegment(event, id, segment.index, segment.axis)}
            />
          ))
        : (edge.controls ?? []).map((control, index) => (
            <span
              key={`c${index}`}
              className={edge.route === "curve" ? styles.wireControl : styles.wireTurn}
              style={{ left: control.at.x, top: control.at.y }}
              title={props.labels.control}
              data-wire-handle=""
              data-testid={`whiteboard-connector-control-${index}`}
              onPointerDown={(event) => props.onControl(event, id, index)}
            />
          ))}
      {(["from", "to"] as const).map((which) => {
        const at = which === "from" ? edge.startAt! : edge.endAt!;
        return (
          <span
            key={which}
            className={styles.wireEnd}
            style={{ left: at.x, top: at.y }}
            title={props.labels.end}
            data-end={which}
            data-wire-handle=""
            data-testid={`whiteboard-connector-end-${which}`}
            onPointerDown={(event) => props.onEnd(event, id, which)}
          />
        );
      })}
    </>
  );
}

/** A connector's style keys as the line layer reads them. */
type WireStyle = {
  route?: string;
  end_arrow?: string;
  start_arrow?: string;
  color?: string;
  width?: number;
  dash?: string;
  bend?: number | null;
  sag?: number;
  /** An elbow's segments moved by hand, each automatic segment's offset across it. */
  offsets?: number[];
  /** A curve's control points' offsets, a straight line's turn (world units). */
  controls?: [number, number][];
};

/** A line as last published (a gesture on it reads its handles there). */
function currentEdge(id: string): BoardEdge | undefined {
  return currentBoardEdges().find((each) => each.id === id);
}

/** What the hand holds while it draws a line or moves an end: the line (null when the line itself is drawn live), the
 *  thing it would join and the point it takes there (world). */
interface LinkDraft {
  geometry: ConnectorGeometry | null;
  style: WireStyle;
  target: CanvasRect | null;
  point: { x: number; y: number } | null;
  /** The board's frame on the screen when it was taken (world origin, zoom). */
  view: { left: number; top: number; scale: number };
  /** An existing end held: the side of the thing it is on, whether it lets go here, and what is said beside it. */
  side?: "n" | "e" | "s" | "w" | null;
  detached?: boolean;
  note?: string | null;
  noteAt?: { x: number; y: number } | null;
}

/** The key of the thing an end is on ("<id>" or "window:<page id>"), or null for a free point. */
function wireEndKey(end: Record<string, unknown>): string | null {
  if (typeof end.element === "string") return end.element;
  const pageId = (end.window as { page_id?: unknown } | undefined)?.page_id;
  return typeof pageId === "string" ? `window:${pageId}` : null;
}

/** The line being drawn over the whole page, in screen coordinates from the board's frame (world origin and zoom). */
function LinkOverlay({ draft }: { draft: LinkDraft }) {
  const { left, top, scale } = draft.view;
  const sx = (x: number) => left + x * scale;
  const sy = (y: number) => top + y * scale;
  const color = typeof draft.style.color === "string" && draft.style.color ? draft.style.color : "var(--console-accent, #0d9488)";
  const width = typeof draft.style.width === "number" && draft.style.width > 0 ? draft.style.width : 2;
  const dash = draft.style.dash === "dash" ? `${width * 4} ${width * 3}` : draft.style.dash === "dot" ? `0.01 ${width * 2.5}` : undefined;
  const arrow = (draft.style.end_arrow ?? "arrow") !== "none";
  return (
    <svg className={styles.linkOverlay} aria-hidden="true" data-testid="whiteboard-link-preview">
      <defs>
        <marker id="whiteboard-link-arrow" viewBox="0 0 10 10" refX="9" refY="5" markerWidth="5" markerHeight="5" orient="auto-start-reverse" markerUnits="strokeWidth">
          <path d="M0,0 L10,5 L0,10 z" fill={color} />
        </marker>
      </defs>
      {draft.target ? (
        <g data-testid="whiteboard-link-target">
          <rect className={styles.linkTarget} x={sx(draft.target.x)} y={sy(draft.target.y)} width={draft.target.width * scale} height={draft.target.height * scale} rx={4} />
          {sideAnchors(draft.target).map((each) => (
            <circle key={each.side} className={styles.linkAnchor} cx={sx(each.x)} cy={sy(each.y)} r={5} />
          ))}
        </g>
      ) : null}
      {draft.geometry ? (
        <g transform={`translate(${left} ${top}) scale(${scale})`}>
          <path d={draft.geometry.path} fill="none" stroke={color} strokeWidth={width} strokeDasharray={dash} strokeLinecap="round" strokeLinejoin="round" markerEnd={arrow ? "url(#whiteboard-link-arrow)" : undefined} />
        </g>
      ) : null}
      {draft.target && draft.side ? (
        // the side it is on, drawn over the outline
        (() => {
          const { x, y, width, height } = draft.target;
          const [x1, y1, x2, y2] =
            draft.side === "n" ? [x, y, x + width, y] : draft.side === "s" ? [x, y + height, x + width, y + height] : draft.side === "w" ? [x, y, x, y + height] : [x + width, y, x + width, y + height];
          return <line className={styles.linkSide} x1={sx(x1)} y1={sy(y1)} x2={sx(x2)} y2={sy(y2)} data-testid="whiteboard-link-side" />;
        })()
      ) : null}
      {draft.point ? <circle className={styles.linkPoint} cx={sx(draft.point.x)} cy={sy(draft.point.y)} r={5} data-testid="whiteboard-link-point" /> : null}
      {draft.note && draft.noteAt ? (
        <g className={styles.linkNote} data-detached={draft.detached ? "" : undefined} data-testid="whiteboard-link-note" transform={`translate(${sx(draft.noteAt.x) + 12} ${sy(draft.noteAt.y) - 28})`}>
          <rect x={0} y={0} rx={6} height={22} width={Math.max(40, [...draft.note].reduce((sum, ch) => sum + (/[\u2e80-\u9fff]/u.test(ch) ? 12 : 7), 0) + 16)} />
          <text x={8} y={15}>{draft.note}</text>
        </g>
      ) : null}
    </svg>
  );
}

/** A picture: its notebook attachment's signed address (kept until it nearly expires), filling the element's box. */
function BoardPicture({ element }: { element: BoardElement }) {
  const attachment = String(element.data.attachment ?? "");
  const [url, setUrl] = useState<string | null>(null);
  useEffect(() => {
    let live = true;
    if (!attachment) return undefined;
    void canvasImageUrl(attachment)
      .then((next) => {
        if (live) setUrl(next);
      })
      .catch(() => undefined);
    return () => {
      live = false;
    };
  }, [attachment]);
  const format = pictureFormat(element);
  const alt = typeof element.data.alt_text === "string" ? element.data.alt_text : typeof element.data.alt === "string" ? element.data.alt : "";
  if (!url) return <span className={styles.picturePending} aria-hidden="true" />;
  const [, , w, h] = element.xywh;
  const effect = pictureEffectCss(format);
  // a Picture Style: the one drawing of Office picture styles every editor uses (its frame, shadow, reflection,
  // bevel and camera), with the crop and the Picture Border over it
  if (format.style)
    return (
      <span className={styles.pictureArt} style={effect}>
        <OfficePictureStyleGraphic styleId={format.style} src={url} widthPx={w} heightPx={h} cropRect={format.crop} outline={pictureOutline(format)} alt={alt} decorative={element.data.decorative === true} fillParent />
      </span>
    );
  if (!format.crop && !format.border && !effect)
    // eslint-disable-next-line @next/next/no-img-element -- a signed attachment address, not an optimisable asset
    return <img className={styles.pictureArt} src={url} alt={alt} draggable={false} />;
  // cropped (the part shown fills the box), with a border and an effect of its own
  const crop = format.crop ?? { x: 0, y: 0, w: 1, h: 1 };
  const border = format.border && format.border.color !== "none" && format.border.width > 0 ? format.border : null;
  return (
    <span
      className={styles.pictureArt}
      style={{ overflow: "hidden", position: "absolute", inset: 0, ...(border ? { outline: `${Math.max(0.5, (border.width * 4) / 3)}px ${border.dash} ${border.color}` } : {}), ...effect }}
    >
      {/* eslint-disable-next-line @next/next/no-img-element -- a signed attachment address, not an optimisable asset */}
      <img
        src={url}
        alt={alt}
        draggable={false}
        style={{ position: "absolute", maxWidth: "none", width: `${100 / crop.w}%`, height: `${100 / crop.h}%`, left: `${(-crop.x / crop.w) * 100}%`, top: `${(-crop.y / crop.h) * 100}%` }}
      />
    </span>
  );
}

/** An equation's drawing (KaTeX), loaded with the first equation. */
const BoardEquation = dynamic(() => import("./BoardEquation"), { ssr: false, loading: () => null });
/** The deck's own objects (CANVAS-PPT-PORT): their renderer is loaded with the first one drawn. */
const CanvasBlock = dynamic(() => import("./ppt/CanvasBlock"), { ssr: false, loading: () => null });
// a deck SmartArt's Text Pane (PowerPoint's), loaded when first opened
const DeckSmartArtTextPane = dynamic(() => import("./ppt/DeckSmartArtTextPane"), { ssr: false, loading: () => null });
/** The deck's equations on the canvas (CANVAS-PPT-PORT P1), loaded with the switch on. */
const CanvasEquationLayer = dynamic(() => import("./ppt/CanvasEquationLayer"), { ssr: false, loading: () => null });
/** A new graphic's shapes as the whole graphic: its group and every shape of it (selected as one, PowerPoint's). */
/** A SmartArt member with its item's other members (its shape and its words: node and label of one item); any other
 *  element alone. */
function smartArtItemPartners(store: BoardStore, id: string): string[] {
  const element = store.get(id);
  const block = element?.kind === "block" ? ((element.data.block ?? {}) as Record<string, unknown>) : null;
  const role = block?.smartArtRole;
  const itemId = block?.smartArtItemId;
  if (!element || !element.group_id || (role !== "node" && role !== "label") || typeof itemId !== "string" || !itemId) return [id];
  return smartArtMembers(store, element.group_id)
    .filter((member) => {
      const own = (member.data.block ?? {}) as Record<string, unknown>;
      return member.id === id || ((own.smartArtRole === "node" || own.smartArtRole === "label") && own.smartArtItemId === itemId);
    })
    .map((member) => member.id);
}

/** The frames of the SmartArt graphics whose members `moved` holds, grown to take them in where they now stand. */
function smartArtFramesAfterMove(store: BoardStore, moved: ReadonlyMap<string, XYWH>): BoardOp[] {
  const groups = new Set<string>();
  for (const id of moved.keys()) {
    const element = store.get(id);
    const group = element?.group_id ? store.get(element.group_id) : undefined;
    if (group?.kind === "group" && group.data.smartart && !moved.has(group.id)) groups.add(group.id);
  }
  const ops: BoardOp[] = [];
  for (const groupId of groups) {
    const group = store.get(groupId)!;
    const boxes = [group.xywh, ...smartArtMembers(store, groupId).map((member) => moved.get(member.id) ?? member.xywh)];
    const left = Math.min(...boxes.map((box) => box[0]));
    const top = Math.min(...boxes.map((box) => box[1]));
    const right = Math.max(...boxes.map((box) => box[0] + box[2]));
    const bottom = Math.max(...boxes.map((box) => box[1] + box[3]));
    const next: XYWH = [left, top, right - left, bottom - top];
    if (next.some((value, index) => value !== group.xywh[index])) ops.push({ op: "patch", id: groupId, set: { xywh: next } });
  }
  return ops;
}

function wholeGraphicIds(store: BoardStore, ids: readonly string[]): string[] {
  const out = new Set<string>();
  for (const id of ids) {
    const groupId = store.get(id)?.group_id;
    if (groupId && store.get(groupId)) {
      out.add(groupId);
      for (const member of smartArtMembers(store, groupId)) out.add(member.id);
    } else out.add(id);
  }
  return [...out];
}

/**
 * Wires made in a step as the deck's connectors while their switch is on (P4): each connector put becomes a connector
 * block, glued to the step's own new things as to the board's.
 */
function wiresMade(store: BoardStore, ops: BoardOp[]): BoardOp[] {
  return deckMade(ops, store);
}

/**
 * A wire patch (the line layer's and the connector ribbon's: `style`, `label`, `from`, `to`) as the element keeps it:
 * an older wire's data as it is, a connector block's into its block and beside it (P4; its box is laid again when drawn).
 */
function wirePatchFor(store: BoardStore, id: string, patch: Record<string, unknown>): BoardOp {
  const element = store.get(id);
  if (element && isConnectorBlock(element)) return { op: "patch", id, set: { data: blockConnectorData(element, patch, (each) => store.get(each)?.kind === "block").data } };
  return { op: "patch", id, set: { data: patch } };
}






export function movedOp(store: BoardStore, element: BoardElement, dx: number, dy: number): BoardOp {
  const xywh: XYWH = [Math.round(element.xywh[0] + dx), Math.round(element.xywh[1] + dy), element.xywh[2], element.xywh[3]];
  const wire = wireOf(element);
  if (!wire) return { op: "patch", id: element.id, set: { xywh } };
  const ends: Record<string, unknown> = {};
  for (const side of ["from", "to"] as const) {
    const end = (wire.data[side] ?? {}) as { point?: unknown };
    if (Array.isArray(end.point) && end.point.length >= 2) ends[side] = { ...end, point: [Math.round(Number(end.point[0]) + dx), Math.round(Number(end.point[1]) + dy)] };
  }
  if (!Object.keys(ends).length) return { op: "patch", id: element.id, set: { xywh } };
  const patch = wirePatchFor(store, element.id, ends) as { op: "patch"; id: string; set: Record<string, unknown> };
  return { ...patch, set: { ...patch.set, xywh } };
}

/** A picture's data patch as the element keeps it: a deck picture's into its block (P3), a canvas picture's as it is. */
function pictureData(element: BoardElement, patch: Record<string, unknown>): Record<string, unknown> {
  return isPictureBlock(element) ? blockPictureData(element, patch) : patch;
}

/** A copy's data: the deck's block under the copy's own id, and never the original's upgrade record (data.legacy). */
/** The board's own clipboard type: the things copied, whole (a paste on any board of this site puts copies of them). */
export const BOARD_ELEMENTS_MIME = "application/x-mrai-board-elements";
 
let boardClipboard: { elements: BoardElement[]; pasted: number } | null = null;

/**
 * Copies of `elements` as puts, every id they hold among each other given the copy's own (their groups, a line's two
 * ends, a SmartArt's marker), `shift` world units down and right, the first at `z` and up.
 */
export function pastedOps(elements: readonly BoardElement[], shift: number, nextKey: () => string, newId: () => string): { ops: BoardOp[]; ids: string[] } {
  const copyOf = new Map(elements.map((element) => [element.id, newId()] as const));
  const ops: BoardOp[] = elements.map((element) => {
    const copy = copyOf.get(element.id) as string;
    const group = element.group_id ? (copyOf.get(element.group_id) ?? null) : null;
    let json = JSON.stringify(copiedData(element, copy, group));
    for (const [from, to] of copyOf) json = json.split(from).join(to);
    const [x, y, w, h] = element.xywh;
    return { op: "put", id: copy, kind: element.kind, xywh: [x + shift, y + shift, w, h], z: nextKey(), group_id: group, data: JSON.parse(json) as Record<string, unknown>, base_version: 0 };
  });
  return { ops, ids: [...copyOf.values()] };
}





function lookCopyData(element: BoardElement, copyId: string): Record<string, unknown> {
  const data = copiedData(element, copyId);
  if ("doc" in data) data.doc = docFromText("");
  if (Array.isArray(data.runs)) data.runs = [];
  if (data.block && typeof data.block === "object") {
    const { paragraphs: _paragraphs, ...block } = data.block as Record<string, unknown>;
    void _paragraphs;
    data.block = { ...block, text: "", runs: [] };
  }
  return data;
}

function copiedData(element: BoardElement, copyId: string, groupCopy: string | null = null): Record<string, unknown> {
  const { legacy: _legacy, ...data } = JSON.parse(JSON.stringify(element.data)) as Record<string, unknown>;
  void _legacy;
  if (element.kind === "block" && data.block && typeof data.block === "object") {
    const block: Record<string, unknown> = { ...(data.block as Record<string, unknown>), id: copyId };
    if (typeof block.groupId === "string") {
      // the SmartArt marker names the copy's own graphic; a shape copied alone is a plain shape (PowerPoint's paste)
      if (groupCopy) block.groupId = groupCopy;
      else for (const key of Object.keys(block)) if (key === "groupId" || key.startsWith("smartArt")) delete block[key];
    }
    data.block = block;
  }
  return data;
}

/**
 * A board's upgrade to the deck's own objects (CANVAS-PPT-PORT P0): while the switch is on and the person can edit,
 * the board's shapes, text boxes and equations become blocks under their own ids, the originals kept (ppt/upgrade.ts).
 * Not a step of the person's undo (nothing they did); an equation whose line text the server cannot read stays.
 */
async function upgradeBoard(store: BoardStore, live: () => boolean): Promise<void> {
  if (!boardPptObjects() || legacyViewOn() || !store.editable) return;
  const elements = () => store.order().map((id) => store.get(id)).filter((element): element is BoardElement => Boolean(element));
  const equations = await readUpgradeEquations(equationsToRead(elements()), (latex) => fetchPresentationEquationText(latex, true));
  // its SmartArt (P2): each laid out by the shared engine as the deck's graphic, in its own box
  const graphics = boardSmartArtUpgrade() ? await upgradedSmartArts(smartArtsToUpgrade(elements())) : [];
  if (!live() || !store.editable) return;
  const ops = upgradeOps(elements(), equations, { pictures: boardPictureUpgrade(), connectors: boardConnectorUpgrade() });
  for (let start = 0; start < ops.length; start += 400) store.performQuiet(ops.slice(start, start + 400));
  const order = store.order();
  for (const { element, kind, members } of graphics) {
    const now = store.get(element.id);
    // (changed meanwhile, by this person or another: left for the next upgrade)
    if (!now || now.kind !== "smartart" || now.version !== element.version) continue;
    const at = order.indexOf(element.id);
    const nextZ = at >= 0 && at + 1 < order.length ? (store.get(order[at + 1]!)?.z ?? null) : null;
    const graphicOps = smartArtUpgradeOps(now, kind, members, nextZ);
    if (graphicOps.length) store.performQuiet(graphicOps);
  }
}

/** Older SmartArt laid out by the shared engine as the deck lays it out (`presentation.build`), four at a time. */
async function upgradedSmartArts(elements: readonly BoardElement[]): Promise<{ element: BoardElement; kind: string; members: PresentationBlock[] }[]> {
  if (!elements.length) return [];
  const [{ smartArtEngine }, { officeSmartArtSeed, canonicalSmartArtKind }, { DEFAULT_SMARTART_STYLE }] = await Promise.all([
    import("@/lib/office-smartart/remote"),
    import("@/lib/office-smartart/catalog"),
    import("@/lib/office-smartart/model"),
  ]);
  const out: { element: BoardElement; kind: string; members: PresentationBlock[] }[] = [];
  await eachAtOnce(elements, 4, async (element) => {
    const layout = String(element.data.layout);
    const seed = officeSmartArtSeed(layout, () => "", "");
    const kind = seed?.kind ?? canonicalSmartArtKind(layout);
    if (!kind) return;
    const answer = await smartArtEngine("presentation.build", smartArtUpgradeArgs(element, kind, seed, DEFAULT_SMARTART_STYLE) as never);
    const members = answer.nodes as unknown as PresentationBlock[];
    if (members.length) out.push({ element, kind, members });
  });
  return out;
}
let legacyView: boolean | null = null;
function legacyViewOn(): boolean {
  if (legacyView === null) legacyView = boardLegacyView();
  return legacyView;
}
// the shared Alt Text pane (Office's), for the one selected thing; loaded when first opened
const BoardAltText = dynamic(() => import("./BoardAltText").then((module) => module.BoardAltText), { ssr: false, loading: () => null });
// the context ribbon carries the editors' ribbon parts (font picker, WordArt gallery): loaded when first needed
/** "Press Esc to stop drawing", at the canvas's lower left for four seconds after the pen is taken. */
function PenEscHint({ label }: { label: string }) {
  const [on, setOn] = useState(true);
  useEffect(() => {
    const timer = window.setTimeout(() => setOn(false), 4000);
    return () => window.clearTimeout(timer);
  }, []);
  if (!on || typeof document === "undefined") return null;
  // the canvas's lower left, clear of the workspace sidebar that floats over it
  const viewLeft = document.querySelector("[data-testid='notebook-canvas-viewport']")?.getBoundingClientRect().left ?? 0;
  const sidebarRight = document.querySelector("[data-workspace-sidebar]")?.getBoundingClientRect().right ?? 0;
  const left = Math.max(viewLeft, sidebarRight) + 16;
  return createPortal(
    <div className={styles.penHint} role="status" data-testid="whiteboard-pen-esc-hint" style={{ left }}>
      {label}
    </div>,
    document.body,
  );
}

const BoardRibbon = dynamic(() => import("./BoardRibbon").then((module) => module.BoardRibbon), { ssr: false, loading: () => null });

/** A SmartArt graphic drawn by the shared seed preview (the layout engine), its words the board's text tree. */
function BoardSmartArt({ element, selectedItem = null }: { element: BoardElement; selectedItem?: number | null }) {
  const t = useTranslations("console-notebooks");
  const [, , w, h] = element.xywh;
  const { items: words, levels } = flattenSmartArt(element.data.nodes);
  // an empty shape shows Office's "[Text]" prompt (dgm:prSet phldr): drawn only, never written into the board's data
  // (so never in a copy, an export or a print); typing into the shape replaces it
  const prompt = t("office.smartArtTextPane.placeholder");
  const wordsKey = words.join("\u0000");
  const levelsKey = levels.join(",");
  const items = useMemo(() => words.map((word) => (word.trim() ? word : prompt)), [wordsKey, prompt]); // eslint-disable-line react-hooks/exhaustive-deps
  const levelList = useMemo(() => levels, [levelsKey]); // eslint-disable-line react-hooks/exhaustive-deps
  // its colours and its SmartArt Style, drawn by the shared renderer with the style's own gradient, shadow and 3-D
  // (the Style gallery's drawing); the same object while they stay, so a pan never draws it again
  const paintKey = JSON.stringify(element.data.paint ?? null);
  const style = useMemo(() => smartArtPaint(element), [paintKey]); // eslint-disable-line react-hooks/exhaustive-deps
  const bounds = useMemo(() => ({ width: w * EMU_PER_PX, height: h * EMU_PER_PX }), [w, h]);
  const styleId = typeof element.data.style === "string" ? (element.data.style as SmartArtStyleId) : undefined;
  // each shape's own Fill / Outline (a selected shape's SmartArt Format), over the style's
  const nodesKey = JSON.stringify(element.data.nodes ?? null);
  const itemPaint = useMemo(() => smartArtItemPaints(element.data.nodes), [nodesKey]); // eslint-disable-line react-hooks/exhaustive-deps
  // one shape of it selected (a second click): its outline drawn over the shape
  const hostRef = useRef<HTMLSpanElement | null>(null);
  const [outline, setOutline] = useState<{ left: number; top: number; width: number; height: number } | null>(null);
  useLayoutEffect(() => {
    const host = hostRef.current;
    if (selectedItem === null || !host) {
      setOutline(null);
      return;
    }
    const parts = [...host.querySelectorAll(`[data-smartart-item="${selectedItem}"]`)];
    const own = host.getBoundingClientRect();
    if (!parts.length || !own.width) {
      setOutline(null);
      return;
    }
    const rects = parts.map((part) => part.getBoundingClientRect());
    const scale = host.offsetWidth ? own.width / host.offsetWidth : 1;
    const left = Math.min(...rects.map((r) => r.left));
    const top = Math.min(...rects.map((r) => r.top));
    const right = Math.max(...rects.map((r) => r.right));
    const bottom = Math.max(...rects.map((r) => r.bottom));
    setOutline({ left: (left - own.left) / scale, top: (top - own.top) / scale, width: (right - left) / scale, height: (bottom - top) / scale });
  }, [selectedItem, items, levelList, style, styleId, bounds]);
  return (
    <span ref={hostRef} className={styles.smartArtArt} aria-hidden="true">
      <OfficeSmartArtSeedPreview
        layoutId={String(element.data.layout)}
        {...(typeof element.data.layout_urn === "string" ? { layoutUrn: element.data.layout_urn } : {})}
        items={items}
        levels={levelList}
        bounds={bounds}
        style={style}
        {...(styleId ? { styleId } : {})}
        itemAttributes
        itemPaint={itemPaint}
        fit="content"
        labels="text"
      />
      {outline ? <span className={styles.smartArtNodeOutline} style={outline} data-smartart-node-selected={selectedItem ?? undefined} /> : null}
    </span>
  );
}


/** An icon of the shared gallery (OfficeIconGalleryDialog's glyphs, loaded when the first icon is drawn). */
function BoardIcon({ element }: { element: BoardElement }) {
  const [glyphs, setGlyphs] = useState<Readonly<Record<string, ComponentType<SVGProps<SVGSVGElement>>>> | null>(null);
  useEffect(() => {
    let live = true;
    // the gallery gives an icon its catalog id (`alarm-clock`); the glyphs are keyed by their component's name
    
    void Promise.all([import("@/lib/office-icons/glyphs"), import("@/lib/office-icons/catalog")]).then(([module, catalog]) => {
      if (!live) return;
      const byName = module.OFFICE_ICON_GLYPHS as unknown as Readonly<Record<string, ComponentType<SVGProps<SVGSVGElement>>>>;
      const byId: Record<string, ComponentType<SVGProps<SVGSVGElement>>> = { ...byName };
      for (const entry of catalog.officeIconCatalog()) if (byName[entry.glyph]) byId[entry.id] = byName[entry.glyph] as ComponentType<SVGProps<SVGSVGElement>>;
      setGlyphs(byId);
    });
    return () => {
      live = false;
    };
  }, []);
  const Icon = glyphs?.[String(element.data.icon)];
  const color = typeof element.data.color === "string" ? element.data.color : "#1f2328";
  return <span className={styles.iconArt} aria-hidden="true" style={{ color }}>{Icon ? <Icon width="100%" height="100%" strokeWidth={1.5} /> : null}</span>;
}

/**
 * One line deeper (+1: a tab at its start) or less deep (-1: its leading tab taken away) -- the line the caret is on,
 * wherever on it the caret stands (Office's text pane Promote / Demote).
 */
function indentCaretLine(delta: 1 | -1): void {
  const selection = window.getSelection() as (Selection & { modify?: (alter: string, direction: string, granularity: string) => void }) | null;
  if (!selection?.modify) {
    if (delta > 0) document.execCommand("insertText", false, "\t");
    return;
  }
  selection.collapseToStart();
  selection.modify("move", "backward", "lineboundary");
  if (delta > 0) {
    document.execCommand("insertText", false, "\t");
    return;
  }
  selection.modify("extend", "forward", "character");
  if (selection.toString() === "\t") document.execCommand("delete");
  else selection.collapseToStart();
}

/** The steps a sticky note's words take before the note grows (D: shrink to 12 px first, then grow). */
const FIT_SIZES = [18, 16, 15, 14, 13, 12] as const;

function ItemText(props: {
  text: string;
  editing: boolean;
  placeholder: string;
  size: number;
  centered: boolean;
  onCommit(text: string, how: "blur" | "escape" | "next"): void;
  /** Shrink the words to fit (a sticky note without a chosen size), then ask for height. */
  fit?: boolean;
  onNeedHeight?(height: number): void;
  /** A text box's WordArt paint (officeTextPaintCss of its style's recipe). */
  paint?: CSSProperties;
  /** Tab writes a tab (a SmartArt outline's depth) instead of leaving the words. */
  tabs?: boolean;
}) {
  const ref = useRef<HTMLDivElement | null>(null);
  const howRef = useRef<"blur" | "escape" | "next">("blur");
  const [fitSize, setFitSize] = useState<number | null>(null);
  useEffect(() => {
    const node = ref.current;
    if (!props.editing || !node) return;
    node.innerText = props.text;
    node.focus();
    const range = document.createRange();
    range.selectNodeContents(node);
    range.collapse(false);
    const picked = window.getSelection();
    picked?.removeAllRanges();
    picked?.addRange(range);
    // eslint-disable-next-line react-hooks/exhaustive-deps -- the text when editing starts
  }, [props.editing]);
  // the words fit the note: the largest step that holds them; past 12 px the note grows
  const { fit, onNeedHeight } = props;
  const measure = useCallback(() => {
    const node = ref.current;
    if (!node) return;
    if (!fit) {
      // a text box: its height follows its words (it only grows here; a resize makes it smaller)
      if (onNeedHeight && node.scrollHeight > node.clientHeight + 1) {
        const item = node.closest<HTMLElement>("[data-board-id]");
        onNeedHeight(node.scrollHeight + (item ? item.offsetHeight - node.clientHeight : 0));
      }
      return;
    }
    let chosen: number = FIT_SIZES[FIT_SIZES.length - 1];
    for (const size of FIT_SIZES) {
      node.style.fontSize = `${size}px`;
      if (node.scrollHeight <= node.clientHeight + 1) {
        chosen = size;
        break;
      }
    }
    node.style.fontSize = `${chosen}px`;
    setFitSize((now) => (now === chosen ? now : chosen));
    if (chosen === FIT_SIZES[FIT_SIZES.length - 1] && node.scrollHeight > node.clientHeight + 1 && onNeedHeight) {
      const item = node.closest<HTMLElement>("[data-board-id]");
      const padding = item ? item.offsetHeight - node.clientHeight : 28;
      onNeedHeight(node.scrollHeight + padding);
    }
  }, [fit, onNeedHeight]);
  useLayoutEffect(() => {
    measure();
  }, [measure, props.text, props.editing]);
  // the SmartArt ribbon's Promote / Demote act on the line being written (the ribbon keeps the focus here)
  useEffect(() => {
    if (!props.editing || !props.tabs) return undefined;
    const onIndent = (event: Event) => {
      const node = ref.current;
      if (!node || document.activeElement !== node) return;
      indentCaretLine((event as CustomEvent<{ delta: 1 | -1 }>).detail.delta);
      measure();
    };
    window.addEventListener(SMARTART_INDENT_EVENT, onIndent);
    return () => window.removeEventListener(SMARTART_INDENT_EVENT, onIndent);
  }, [measure, props.editing, props.tabs]);
  const size = props.fit ? (fitSize ?? props.size) : props.size;
  if (props.editing) {
    return (
      <div
        ref={ref}
        className={`${styles.text} ${props.centered ? styles.textCentered : ""}`}
        style={{ fontSize: size, ...props.paint }}
        contentEditable
        suppressContentEditableWarning
        role="textbox"
        aria-multiline="true"
        onPointerDown={(event) => event.stopPropagation()}
        onInput={measure}
        onBlur={(event) => {
          const how = howRef.current;
          howRef.current = "blur";
          props.onCommit(event.currentTarget.innerText.replace(/\n$/u, ""), how);
        }}
        onKeyDown={(event) => {
          event.stopPropagation();
          if (event.nativeEvent.isComposing) return;
          if (event.key === "Tab" && props.tabs) {
            // the line's depth (Office's text pane: Tab demotes the line the caret is on, Shift+Tab promotes it)
            event.preventDefault();
            indentCaretLine(event.shiftKey ? -1 : 1);
            measure();
          } else if (event.key === "Escape") {
            howRef.current = "escape";
            event.currentTarget.blur();
          } else if (event.key === "Enter" && (event.metaKey || event.ctrlKey)) {
            // the next note to the right, writing in it (D)
            event.preventDefault();
            howRef.current = "next";
            event.currentTarget.blur();
          }
        }}
      />
    );
  }
  return (
    <div ref={ref} className={`${styles.text} ${props.centered ? styles.textCentered : ""}`} style={{ fontSize: size, ...props.paint }}>
      {props.text || <span className={styles.placeholder}>{props.placeholder}</span>}
    </div>
  );
}
