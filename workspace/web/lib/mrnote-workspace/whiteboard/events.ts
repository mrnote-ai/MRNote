/*!
 * MR Office - https://mroffice.ai
 * Copyright (C) 2026 MRNote. SPDX-License-Identifier: AGPL-3.0-only
 * Licensed under the GNU AGPL v3 with the additional terms in NOTICE.md.
 */
export const PLACE_ON_CANVAS_EVENT = "mrai:mrnote-workspace:place-on-canvas";

export interface PlaceOnCanvasDetail {
  /** A canonical object address (mr://…). */
  address: string;
  title?: string;
}

/**
 * Ask the open notebook's canvas to place the object as a card. False: no canvas took it now (the
 * notebook is in its tabs) -- the object waits, and is placed when the canvas is next shown.
 */
export function placeOnCanvas(detail: PlaceOnCanvasDetail): boolean {
  if (typeof window === "undefined") return false;
  const event = new CustomEvent<PlaceOnCanvasDetail>(PLACE_ON_CANVAS_EVENT, { detail, cancelable: true });
  if (!window.dispatchEvent(event)) return true;
  queuePlacement({ address: detail.address, title: detail.title });
  return false;
}

export function hasPendingPlacements(): boolean {
  return placements.length > 0;
}

// ---- whether the whiteboard tools are open (one per page) ----------------------------------

let toolsOpen = false;
const listeners = new Set<() => void>();

export function whiteboardToolsOpen(): boolean {
  return toolsOpen;
}

export function setWhiteboardToolsOpen(next: boolean): void {
  if (toolsOpen === next) return;
  toolsOpen = next;
  listeners.forEach((listener) => listener());
}

export function subscribeWhiteboardTools(listener: () => void): () => void {
  listeners.add(listener);
  return () => listeners.delete(listener);
}

// ---- objects waiting to be placed as cards (taken by the layer once it is in) -------------

export interface PendingPlacement {
  address: string;
  title?: string;
  /** Where it was dropped (client px); none: the middle of the canvas. */
  clientX?: number;
  clientY?: number;
}

const placements: PendingPlacement[] = [];
const placementListeners = new Set<() => void>();

export function queuePlacement(placement: PendingPlacement): void {
  placements.push(placement);
  placementListeners.forEach((listener) => listener());
}

/** Take every placement waiting (the layer calls this when it is in and when told). */
export function takePlacements(): PendingPlacement[] {
  return placements.splice(0, placements.length);
}

export function subscribePlacements(listener: () => void): () => void {
  placementListeners.add(listener);
  return () => placementListeners.delete(listener);
}

// ---- the tool the canvas's dock has chosen (CONTRACTS §16; one per page) -------------------

 
/** "lasso": Lasso Select, a loop drawn round things selects them (the Draw tab's). */
export type BoardTool = "select" | "sticky" | "shape" | "connector" | "pen" | "eraser" | "text" | "smartart" | "lasso";
/** How a new connector is drawn: elbowed (the default), straight or curved. */
export type ConnectorRoute = "elbow" | "straight" | "curve";
export const CONNECTOR_ROUTES: readonly ConnectorRoute[] = ["elbow", "straight", "curve"];

export interface BoardToolState {
  readonly tool: BoardTool;
  /** The shape the shape tool draws (a `BoardShapeType`). */
  readonly shapeType: string;
  readonly route: ConnectorRoute;
  /** The fill a new sticky note gets (one of the board's STICKY_COLORS; the dock's sticky panel). */
  readonly stickyColor: string;
  /** The text tool's WordArt style (a gallery recipe id), or null for plain text. */
  readonly wordart: string | null;
  /** The pen of the pen box (one of the shared DOCUMENT_INK_PRESETS: pen, pencil, highlighter, colours, widths). */
  readonly penId: string;
  




  readonly locked: boolean;
  /** The connector's arrowheads (the Lines of the connector's menu): none, at its end, at both ends. */
  readonly arrows: "none" | "end" | "both";
  /** The eraser: Stroke takes whole strokes; Small and Medium rub out the ink under it (the editors' three). */
  readonly eraser: "stroke" | "small" | "medium";
  /** Ink to Shape (the Draw tab's): each stroke the pen draws becomes the shape it is, when it is one. */
  readonly inkToShape: boolean;
  /** The SmartArt the "smartart" tool places: the layout picked in the dock and its sample text. */
  readonly smartArt: { readonly layoutId: string; readonly nodes: readonly SmartArtTextNode[] } | null;
}

let toolState: BoardToolState = { tool: "select", shapeType: "rect", route: "elbow", stickyColor: "#ffe58a", wordart: null, penId: "pen-black", locked: false, arrows: "end", smartArt: null, eraser: "stroke", inkToShape: false };
/** The sticky note's colour is remembered on this device (D: the next note takes the last one chosen). */
const STICKY_COLOR_KEY = "mrai.mrnote-workspace.board.sticky-color";
let stickyColorRead = false;
const toolListeners = new Set<() => void>();

export function boardToolState(): BoardToolState {
  if (!stickyColorRead) {
    stickyColorRead = true;
    try {
      const kept = typeof window === "undefined" ? null : window.localStorage.getItem(STICKY_COLOR_KEY);
      if (kept && /^#[0-9a-f]{6}$/u.test(kept)) toolState = { ...toolState, stickyColor: kept };
    } catch {
      // private mode: the first colour
    }
  }
  return toolState;
}

export function setBoardTool(next: Partial<BoardToolState>): void {
  const merged = { ...boardToolState(), ...next };
  // another tool (or Select) is never locked unless asked
  if (next.tool !== undefined && next.tool !== toolState.tool && next.locked === undefined) merged.locked = false;
  if (merged.tool === "select") merged.locked = false;
  if (next.stickyColor && next.stickyColor !== toolState.stickyColor) {
    try {
      window.localStorage.setItem(STICKY_COLOR_KEY, next.stickyColor);
    } catch {
      // private mode: for this visit
    }
  }
  if (merged.tool === toolState.tool && merged.shapeType === toolState.shapeType && merged.route === toolState.route && merged.stickyColor === toolState.stickyColor && merged.wordart === toolState.wordart && merged.penId === toolState.penId && merged.locked === toolState.locked && merged.arrows === toolState.arrows && merged.smartArt === toolState.smartArt && merged.eraser === toolState.eraser && merged.inkToShape === toolState.inkToShape) return;
  toolState = merged;
  toolListeners.forEach((listener) => listener());
}

export function subscribeBoardTool(listener: () => void): () => void {
  toolListeners.add(listener);
  return () => toolListeners.delete(listener);
}



export interface ConnectorDefaults {
  /** Its ends (BoardEdgeEnd: none, arrow, triangle, ..., pin). */
  readonly start: string;
  readonly end: string;
  readonly dash: "solid" | "dash" | "dot";
  readonly width: number;
  readonly color: string;
  /** A curve's droop (the string preset: 36). */
  readonly sag: number;
}

/** A line's width, as the connector panels' slider sets it (world units). */
export const CONNECTOR_WIDTH_MIN = 0.5;
export const CONNECTOR_WIDTH_MAX = 12;
export const DEFAULT_CONNECTOR: ConnectorDefaults = { start: "none", end: "arrow", dash: "solid", width: 2, color: "#1f2328", sag: 0 };
const CONNECTOR_DEFAULTS_KEY = "mrai.mrnote-workspace.board.connector-defaults";
const CONNECTOR_END_VALUES = new Set(["none", "arrow", "triangle", "triangle_hollow", "dot", "circle_hollow", "diamond", "diamond_hollow", "bar", "pin"]);
let connectorLook: ConnectorDefaults | null = null;
const connectorListeners = new Set<() => void>();

function cleanConnectorDefaults(value: unknown): ConnectorDefaults {
  const raw = (value && typeof value === "object" ? value : {}) as Record<string, unknown>;
  return {
    start: typeof raw.start === "string" && CONNECTOR_END_VALUES.has(raw.start) ? raw.start : DEFAULT_CONNECTOR.start,
    end: typeof raw.end === "string" && CONNECTOR_END_VALUES.has(raw.end) ? raw.end : DEFAULT_CONNECTOR.end,
    dash: raw.dash === "dash" || raw.dash === "dot" ? raw.dash : "solid",
    
    width: typeof raw.width === "number" && Number.isFinite(raw.width) ? Math.min(CONNECTOR_WIDTH_MAX, Math.max(CONNECTOR_WIDTH_MIN, Math.round(raw.width * 2) / 2)) : DEFAULT_CONNECTOR.width,
    color: typeof raw.color === "string" && /^#[0-9a-f]{6}$/iu.test(raw.color) ? raw.color.toLowerCase() : DEFAULT_CONNECTOR.color,
    sag: typeof raw.sag === "number" && raw.sag > 0 && raw.sag <= 400 ? raw.sag : 0,
  };
}

/** The look the next connector is drawn with (kept on this device for this person). */
export function connectorDefaults(): ConnectorDefaults {
  if (connectorLook) return connectorLook;
  try {
    const kept = typeof window === "undefined" ? null : window.localStorage.getItem(CONNECTOR_DEFAULTS_KEY);
    connectorLook = cleanConnectorDefaults(kept ? JSON.parse(kept) : null);
  } catch {
    connectorLook = DEFAULT_CONNECTOR;
  }
  return connectorLook;
}

export function setConnectorDefaults(next: Partial<ConnectorDefaults>): void {
  const merged = cleanConnectorDefaults({ ...connectorDefaults(), ...next });
  connectorLook = merged;
  try {
    window.localStorage.setItem(CONNECTOR_DEFAULTS_KEY, JSON.stringify(merged));
  } catch {
    // private mode: for this visit
  }
  connectorListeners.forEach((listener) => listener());
}

export function subscribeConnectorDefaults(listener: () => void): () => void {
  connectorListeners.add(listener);
  return () => connectorListeners.delete(listener);
}

/** A new connector's `style` on this route, in the look of the defaults (a droop only on a curve). */
export function newConnectorStyle(route: ConnectorRoute): Record<string, unknown> {
  const look = connectorDefaults();
  return {
    route,
    start_arrow: look.start,
    end_arrow: look.end,
    color: look.color,
    width: look.width,
    ...(look.dash !== "solid" ? { dash: look.dash } : {}),
    ...(route === "curve" && look.sag > 0 ? { sag: look.sag } : {}),
  };
}

// ---- whether the canvas's dock is on the page (it then holds the tools: the board's own bar keeps only its context) ----

let docks = 0;
const dockListeners = new Set<() => void>();

export function canvasDockPresent(): boolean {
  return docks > 0;
}

/** The dock is shown: returns its release. */
export function holdCanvasDock(): () => void {
  docks += 1;
  dockListeners.forEach((listener) => listener());
  let released = false;
  return () => {
    if (released) return;
    released = true;
    docks -= 1;
    dockListeners.forEach((listener) => listener());
  };
}

export function subscribeCanvasDock(listener: () => void): () => void {
  dockListeners.add(listener);
  return () => dockListeners.delete(listener);
}

// ---- what the dock asks of the board, and what it reads of it ------------------------------

export const BOARD_INSERT_EVENT = "mrai:mrnote-workspace:board-insert";

/** "Embed": the object picker, the picked object a card in the middle of the view. */
export function requestBoardInsert(): void {
  if (typeof window !== "undefined") window.dispatchEvent(new CustomEvent(BOARD_INSERT_EVENT));
}

export interface WorldRect {
  x: number;
  y: number;
  width: number;
  height: number;
}

let boundsProvider: (() => WorldRect | null) | null = null;

/** The board's elements, as one box in world coordinates (none: nothing on the board), for "fit to view". */
export function boardBounds(): WorldRect | null {
  try {
    return boundsProvider?.() ?? null;
  } catch {
    return null;
  }
}

export function provideBoardBounds(provider: () => WorldRect | null): () => void {
  boundsProvider = provider;
  return () => {
    if (boundsProvider === provider) boundsProvider = null;
  };
}

// ---- whether the board's elements are shown (the dock's View menu; this device's choice) -----

const SHOWN_KEY = "mrnote.canvas.boardShown";
let shown: boolean | null = null;
const shownListeners = new Set<() => void>();

export function boardShown(): boolean {
  if (shown === null) {
    try {
      shown = typeof window === "undefined" || window.localStorage.getItem(SHOWN_KEY) !== "0";
    } catch {
      shown = true;
    }
  }
  return shown;
}

export function setBoardShown(next: boolean): void {
  if (boardShown() === next) return;
  shown = next;
  try {
    window.localStorage.setItem(SHOWN_KEY, next ? "1" : "0");
  } catch {
    // private mode: for this visit
  }
  shownListeners.forEach((listener) => listener());
}

export function subscribeBoardShown(listener: () => void): () => void {
  shownListeners.add(listener);
  return () => shownListeners.delete(listener);
}

// ---- whether the board shows anything (the canvas is not empty then: the notebook's home card gives way) ----

let occupied = false;
const occupiedListeners = new Set<() => void>();

export function boardOccupied(): boolean {
  return occupied;
}

/** The board layer says whether it shows any element (shown and not empty). */
export function setBoardOccupied(next: boolean): void {
  if (occupied === next) return;
  occupied = next;
  occupiedListeners.forEach((listener) => listener());
}

export function subscribeBoardOccupied(listener: () => void): () => void {
  occupiedListeners.add(listener);
  return () => occupiedListeners.delete(listener);
}

// ---- things dragged out of the dock onto the canvas (taken by the layer once it is in) -------

/** A SmartArt graphic's text: each node its words and its children (validate.py _smartart_nodes). */
export interface SmartArtTextNode {
  readonly text: string;
  readonly children?: readonly SmartArtTextNode[];
}

export interface BoardCreateRequest {
  readonly kind: "sticky" | "shape" | "icon" | "smartart" | "equation" | "image";
  /** For a shape: its `BoardShapeType` or an Office preset. */
  readonly shapeType?: string;
  /** For an icon: the shared icon gallery's id (OfficeIconGalleryDialog). */
  readonly iconId?: string;
  /** For a SmartArt graphic: its layout (the shared gallery's id) and its text tree (the layout's sample). */
  readonly layoutId?: string;
  readonly nodes?: readonly SmartArtTextNode[];
   
  readonly attachmentId?: string;
  readonly natural?: { readonly w: number; readonly h: number };
  /** Where it was dropped (client px): its middle. Null: the middle of the view (an icon picked in the gallery). */
  readonly clientX: number | null;
  readonly clientY: number | null;
}

const creates: BoardCreateRequest[] = [];
const createListeners = new Set<() => void>();

export function queueBoardCreate(request: BoardCreateRequest): void {
  creates.push(request);
  createListeners.forEach((listener) => listener());
}

export function takeBoardCreates(): BoardCreateRequest[] {
  return creates.splice(0, creates.length);
}

export function subscribeBoardCreates(listener: () => void): () => void {
  createListeners.add(listener);
  return () => createListeners.delete(listener);
}

// ---- sub-pages on the canvas (SUBPAGES-ON-CANVAS-DESIGN; a page window's Expand / Collapse sub-pages) ----------------
// The request waits for the board's layer, which is loaded for it (WhiteboardEntry), as a placement does.

export interface SubpagesRequest {
  readonly pageId: string;
  readonly action: "expand" | "collapse";
  readonly all: boolean;
}

let subpageRequests: SubpagesRequest[] = [];
const subpageListeners = new Set<() => void>();

export function queueSubpages(request: SubpagesRequest): void {
  subpageRequests = [...subpageRequests, request];
  subpageListeners.forEach((listener) => listener());
}

export function takeSubpages(): SubpagesRequest[] {
  const taken = subpageRequests;
  subpageRequests = [];
  return taken;
}

export function subscribeSubpages(listener: () => void): () => void {
  subpageListeners.add(listener);
  return () => subpageListeners.delete(listener);
}

// ---- someone starts making something on the canvas (a tool chosen on the dock, a dock action such as the canvas AI):

export const CANVAS_CREATING_EVENT = "mrai:mrnote-workspace:canvas-creating";

export function announceCanvasCreating(): void {
  if (typeof window !== "undefined") window.dispatchEvent(new Event(CANVAS_CREATING_EVENT));
}

/** The board took a press to make something (its capture handler stops the press, so a dock panel open over the
 * canvas would not see it as a press outside): the dock closes its panel. */
export const CANVAS_DOCK_CLOSE_PANELS_EVENT = "mrai:mrnote-workspace:canvas-dock-close-panels";

export function closeCanvasDockPanels(): void {
  if (typeof window !== "undefined") window.dispatchEvent(new Event(CANVAS_DOCK_CLOSE_PANELS_EVENT));
}


// A dock panel open (the connector's styles, the shapes, SmartArt ...) puts the selection's context ribbon away until
// it closes; the selection stays.
let dockPanelOpen = false;
const dockPanelListeners = new Set<() => void>();

export function setCanvasDockPanelOpen(open: boolean): void {
  if (dockPanelOpen === open) return;
  dockPanelOpen = open;
  dockPanelListeners.forEach((listener) => listener());
}

export function canvasDockPanelOpen(): boolean {
  return dockPanelOpen;
}

export function subscribeCanvasDockPanel(listener: () => void): () => void {
  dockPanelListeners.add(listener);
  return () => dockPanelListeners.delete(listener);
}


// The dock's gallery arms the text tool for a new box; with text boxes selected, the style is applied to them instead
// (PowerPoint's WordArt Styles act on the selection). The board layer provides the applier while it is shown.
let wordArtApplier: ((style: string) => boolean) | null = null;

/** The board's applier of a WordArt style to the selected text boxes (true: it applied it). */
export function provideWordArtApplier(applier: (style: string) => boolean): () => void {
  wordArtApplier = applier;
  return () => {
    if (wordArtApplier === applier) wordArtApplier = null;
  };
}

/** Applies a WordArt style to the board's selected text boxes; false when none are selected. */
export function applyWordArtToSelection(style: string): boolean {
  return wordArtApplier?.(style) ?? false;
}


let typingTarget: (() => boolean) | null = null;

/** The board says whether a character typed now writes in its selection (one note, shape or text box selected). */
export function provideBoardTypingTarget(reader: () => boolean): () => void {
  typingTarget = reader;
  return () => {
    if (typingTarget === reader) typingTarget = null;
  };
}

/** Whether a character typed now writes in the board's selection (the dock's letter keys leave it to the board). */
export function boardTakesTyping(): boolean {
  return typingTarget?.() ?? false;
}


// cards and the folders' frames (it alone writes the board), and takes them back on "Undo" ------------------------

export interface TabsArrangeCard {
  pageId: string;
  x: number;
  y: number;
  w: number;
  h: number;
}

export interface TabsArrangeFolder {
  folderId: string;
  parentFolderId: string | null;
  name: string;
  x: number;
  y: number;
  w: number;
  h: number;
  /** Its pages, in reading order (the frame's members). */
  pageIds: string[];
}

export interface TabsArrangeRequest {
  /** This switch's own key (its "Undo" names it). */
  key: string;
  action: "apply" | "undo";
  cards?: TabsArrangeCard[];
  folders?: TabsArrangeFolder[];
}

const arrangeRequests: TabsArrangeRequest[] = [];
const arrangeListeners = new Set<() => void>();

export function queueTabsArrange(request: TabsArrangeRequest): void {
  arrangeRequests.push(request);
  arrangeListeners.forEach((listener) => listener());
}

export function takeTabsArrange(): TabsArrangeRequest[] {
  return arrangeRequests.splice(0, arrangeRequests.length);
}

export function subscribeTabsArrange(listener: () => void): () => void {
  arrangeListeners.add(listener);
  return () => arrangeListeners.delete(listener);
}

/** What the board may ask of the canvas's windows (its own guarded moves; a minimize hands the editor's work first). */
export interface CanvasWindowOps {
  move(windowId: string, x: number, y: number): void;
  lifecycle(windowId: string, action: "minimize" | "restore"): void;
}

let windowOps: CanvasWindowOps | null = null;

export function canvasWindowOps(): CanvasWindowOps | null {
  return windowOps;
}

export function provideCanvasWindowOps(ops: CanvasWindowOps): () => void {
  windowOps = ops;
  return () => {
    if (windowOps === ops) windowOps = null;
  };
}

// ---- whether the page tree's arrows are shown (the top bar's Lines menu; this device's choice, on by default) -------

const PAGE_LINES_KEY = "mrnote.canvas.pageLinesShown";
let pageLines: boolean | null = null;
const pageLineListeners = new Set<() => void>();

export function pageLinesShown(): boolean {
  if (pageLines === null) {
    try {
      pageLines = typeof window === "undefined" || window.localStorage.getItem(PAGE_LINES_KEY) !== "0";
    } catch {
      pageLines = true;
    }
  }
  return pageLines;
}

export function setPageLinesShown(next: boolean): void {
  if (pageLinesShown() === next) return;
  pageLines = next;
  try {
    window.localStorage.setItem(PAGE_LINES_KEY, next ? "1" : "0");
  } catch {
    // private mode: for this visit
  }
  pageLineListeners.forEach((listener) => listener());
}

export function subscribePageLinesShown(listener: () => void): () => void {
  pageLineListeners.add(listener);
  return () => pageLineListeners.delete(listener);
}



export interface BoardFrameInfo {
  id: string;
  title: string;
  order: string;
  x: number;
  y: number;
  width: number;
  height: number;
}

let framesProvider: (() => BoardFrameInfo[]) | null = null;
const frameListeners = new Set<() => void>();
let framesVersion = 0;

/** The board's frames that have a place in the show, in its order (none: no board, or no frames). */
export function boardFrames(): BoardFrameInfo[] {
  try {
    return framesProvider?.() ?? [];
  } catch {
    return [];
  }
}

export function provideBoardFrames(provider: () => BoardFrameInfo[]): () => void {
  framesProvider = provider;
  announceBoardFrames();
  return () => {
    if (framesProvider === provider) {
      framesProvider = null;
      announceBoardFrames();
    }
  };
}

/** The frames changed (the layer says so when its elements do). */
export function announceBoardFrames(): void {
  framesVersion += 1;
  frameListeners.forEach((listener) => listener());
}

export function boardFramesVersion(): number {
  return framesVersion;
}

export function subscribeBoardFrames(listener: () => void): () => void {
  frameListeners.add(listener);
  return () => frameListeners.delete(listener);
}

/** Whether the frame tour is playing (the canvas shown as a show: what is drawn only for editing is not drawn). */
let frameTourOn = false;
const frameTourListeners = new Set<() => void>();
export function setCanvasFrameTour(on: boolean): void {
  if (frameTourOn === on) return;
  frameTourOn = on;
  frameTourListeners.forEach((listener) => listener());
}
export function canvasFrameTourOn(): boolean {
  return frameTourOn;
}
export function subscribeCanvasFrameTour(listener: () => void): () => void {
  frameTourListeners.add(listener);
  return () => frameTourListeners.delete(listener);
}

/** Ask the canvas to show a box of the world (the frame tour's step): the canvas fits it in view. */
export const CANVAS_FIT_RECT_EVENT = "mrai:mrnote-workspace:canvas-fit-rect";

export function fitCanvasToWorldRect(rect: WorldRect): void {
  if (typeof window !== "undefined") window.dispatchEvent(new CustomEvent<WorldRect>(CANVAS_FIT_RECT_EVENT, { detail: rect }));
}



export function showCanvasWorldRect(rect: WorldRect): void {
  if (typeof window !== "undefined") window.dispatchEvent(new CustomEvent<WorldRect & { keepZoom: true }>(CANVAS_FIT_RECT_EVENT, { detail: { ...rect, keepZoom: true } }));
}



/** One thing on the board as the map draws it: its box in world coordinates, and a sticky's paper colour. */
export interface BoardOutlineShape extends WorldRect {
  readonly fill?: string;
}

/** The board's things (each one's box) and its lines (each one's points), in world coordinates. */
export interface BoardOutline {
  readonly shapes: readonly BoardOutlineShape[];
  readonly wires: readonly (readonly { readonly x: number; readonly y: number }[])[];
}

/** The map is told at most this often while the board changes (a drag does not redraw it every frame). */
export const BOARD_OUTLINE_THROTTLE_MS = 250;

let outlineProvider: (() => BoardOutline | null) | null = null;
const outlineListeners = new Set<() => void>();
let outlineVersion = 0;
let outlineTimer: ReturnType<typeof setTimeout> | null = null;
let outlineDirty = false;

/** What is on the board now (none: no board on this canvas). */
export function boardOutline(): BoardOutline | null {
  try {
    return outlineProvider?.() ?? null;
  } catch {
    return null;
  }
}

export function provideBoardOutline(provider: () => BoardOutline | null): () => void {
  outlineProvider = provider;
  announceBoardOutline();
  return () => {
    if (outlineProvider === provider) {
      outlineProvider = null;
      announceBoardOutline();
    }
  };
}

function tellOutline(): void {
  outlineVersion += 1;
  outlineListeners.forEach((listener) => listener());
}

/** The board's things changed: the map hears it at once, then at most once per BOARD_OUTLINE_THROTTLE_MS. */
export function announceBoardOutline(): void {
  if (outlineTimer !== null) {
    outlineDirty = true;
    return;
  }
  tellOutline();
  const settle = () => {
    if (outlineDirty) {
      outlineDirty = false;
      tellOutline();
      outlineTimer = setTimeout(settle, BOARD_OUTLINE_THROTTLE_MS);
    } else outlineTimer = null;
  };
  outlineTimer = setTimeout(settle, BOARD_OUTLINE_THROTTLE_MS);
}

export function boardOutlineVersion(): number {
  return outlineVersion;
}

export function subscribeBoardOutline(listener: () => void): () => void {
  outlineListeners.add(listener);
  return () => outlineListeners.delete(listener);
}



/** A member's pointer on the board, in world coordinates. */
export interface BoardPeerPointer {
  readonly userId: string;
  readonly worldX: number;
  readonly worldY: number;
}

/** A pointer not heard of for this long is gone (its page sends where it is every BOARD_POINTER_KEEP_MS while it rests). */
export const BOARD_POINTER_STALE_MS = 6_000;
export const BOARD_POINTER_KEEP_MS = 2_000;

let boardPointerSender: ((at: { x: number; y: number } | null) => void) | null = null;
const boardPeers = new Map<string, { worldX: number; worldY: number; at: number }>();
const boardPeerListeners = new Set<() => void>();
let boardPeerSnapshot: readonly BoardPeerPointer[] = [];
let boardPeerSweep: ReturnType<typeof setInterval> | null = null;
const peerClock = (): number => (typeof performance !== "undefined" ? performance.now() : Date.now());

function tellBoardPeers(): void {
  boardPeerSnapshot = [...boardPeers].map(([userId, at]) => ({ userId, worldX: at.worldX, worldY: at.worldY }));
  boardPeerListeners.forEach((listener) => listener());
  if (boardPeers.size === 0 && boardPeerSweep !== null) {
    clearInterval(boardPeerSweep);
    boardPeerSweep = null;
  } else if (boardPeers.size > 0 && boardPeerSweep === null) {
    boardPeerSweep = setInterval(() => {
      const now = peerClock();
      let dropped = false;
      for (const [userId, at] of boardPeers) {
        if (now - at.at > BOARD_POINTER_STALE_MS) dropped = boardPeers.delete(userId) || dropped;
      }
      if (dropped) tellBoardPeers();
    }, BOARD_POINTER_KEEP_MS);
  }
}

/** The board room says where this page's pointer is (null: off the board); the canvas calls it as the pointer moves. */
export function provideBoardPointerSender(send: ((at: { x: number; y: number } | null) => void) | null): void {
  boardPointerSender = send;
}

export function tellBoardPointer(at: { x: number; y: number } | null): void {
  boardPointerSender?.(at);
}

/** A member's pointer was heard of: who is drawn changes only when someone appears (moves go to the pointer feed). */
export function noteBoardPeerPointer(userId: string, worldX: number, worldY: number): void {
  const known = boardPeers.has(userId);
  boardPeers.set(userId, { worldX, worldY, at: peerClock() });
  if (!known) tellBoardPeers();
}

export function forgetBoardPeerPointer(userId: string): void {
  if (boardPeers.delete(userId)) tellBoardPeers();
}

export function forgetBoardPeerPointers(): void {
  if (boardPeers.size === 0) return;
  boardPeers.clear();
  tellBoardPeers();
}

export function boardPeerPointers(): readonly BoardPeerPointer[] {
  return boardPeerSnapshot;
}

export function subscribeBoardPeerPointers(listener: () => void): () => void {
  boardPeerListeners.add(listener);
  return () => boardPeerListeners.delete(listener);
}
