/*!
 * MR Office - https://mroffice.ai
 * Copyright (C) 2026 MRNote. SPDX-License-Identifier: AGPL-3.0-only
 * Licensed under the GNU AGPL v3 with the additional terms in NOTICE.md.
 */
import { apiPost } from "@/lib/api";
import { realtimeSocketOrigin } from "@/lib/realtime/socket-origin";
import {
  LIVE_FRAME_SEND_INTERVAL_MS,
  LIVE_FRAME_SMOOTHING_MS,
  LIVE_FRAME_STALE_MS,
} from "@/lib/collaboration-windows/live-window-frame";

import type { BoardElement, XYWH } from "./model";
import type { BoardStore } from "./store";
import { trackRealtimeSocket, whenRealtimeTurn } from "@/lib/realtime-gate";
import { noteDeskPeerPointer } from "@/lib/collaboration-windows/peer-pointer-glide";
import {
  BOARD_POINTER_KEEP_MS,
  forgetBoardPeerPointer,
  forgetBoardPeerPointers,
  noteBoardPeerPointer,
  provideBoardPointerSender,
} from "./events";



const POINTER_SEND_INTERVAL_MS = LIVE_FRAME_SEND_INTERVAL_MS;

export interface BoardRoomTicket {
  ticket: string;
  expires_in_seconds: number;
  descriptor_id: string;
  authority_epoch: number;
  may_write: boolean;
}

export type BoardRoomStatus = "connecting" | "live" | "offline" | "unavailable";

export interface BoardRoomDependencies {
  ticket(notebookId: string): Promise<BoardRoomTicket>;
  socket(url: string): WebSocket;
  origin(): string | null;
}

const defaults: BoardRoomDependencies = {
  ticket: (notebookId) => apiPost<BoardRoomTicket>(`/api/v1/mrnote-workspace/canvas/${encodeURIComponent(notebookId)}/room-ticket`, {}),
  socket: (url) => trackRealtimeSocket(new WebSocket(url)),
  origin: realtimeSocketOrigin,
};

/** A remote frame, eased toward. */
interface LiveFrame {
  from: XYWH;
  to: XYWH;
  at: number;
  seen: number;
  end: boolean;
}

const TERMINAL_CODES = new Set([4401, 4403, 4404]);
const MAX_BACKOFF_MS = 30_000;

export class BoardRoom {
  status: BoardRoomStatus = "connecting";
  private socket: WebSocket | null = null;
  private stopped = false;
  private backoff = 1000;
  private retry: ReturnType<typeof setTimeout> | null = null;
  private readonly frames = new Map<string, LiveFrame>();
  private raf: number | null = null;
  private lastSent = new Map<string, number>();
  private pendingSend = new Map<string, { xywh: XYWH; timer: ReturnType<typeof setTimeout> }>();
  private readonly statusListeners = new Set<(status: BoardRoomStatus) => void>();

  constructor(
    private readonly store: BoardStore,
    /** The layer's root (where an element's box is found to draw a remote frame on), and the ids this browser is moving itself (its own drag wins). */
    private readonly page: { root: { readonly current: HTMLElement | null }; moving: { readonly current: ReadonlySet<string> } },
    private readonly deps: BoardRoomDependencies = defaults,
  ) {}

  private nodeOf(id: string): HTMLElement | null {
    const root = this.page.root.current;
    if (!root) return null;
    for (const node of root.querySelectorAll<HTMLElement>("[data-board-id]")) if (node.dataset.boardId === id) return node;
    // a thing over a window is drawn in the canvas's layer after the windows (unified-z.ts)
    const above = root.closest(".wm-canvas-world")?.querySelector<HTMLElement>(":scope > [data-board-above]");
    if (above) for (const node of above.querySelectorAll<HTMLElement>("[data-board-id]")) if (node.dataset.boardId === id) return node;
    return null;
  }

  private movingHere(id: string): boolean {
    return this.page.moving.current.has(id);
  }

  onStatus(listener: (status: BoardRoomStatus) => void): () => void {
    this.statusListeners.add(listener);
    return () => this.statusListeners.delete(listener);
  }

  private setStatus(status: BoardRoomStatus): void {
    if (this.status === status) return;
    this.status = status;
    this.statusListeners.forEach((listener) => listener(status));
  }

  start(): void {
    this.stopped = false;
    provideBoardPointerSender(this.sendPointer);
    void this.connect();
  }

  // ---- this page's pointer on the board, told to the others -------------------------------

  private pointerAt: { x: number; y: number } | null = null;
  private pointerSentAt = 0;
  private pointerTimer: ReturnType<typeof setTimeout> | null = null;
  private pointerKeep: ReturnType<typeof setInterval> | null = null;
  private pointerTold = false;

  private flushPointer = (): void => {
    this.pointerTimer = null;
    const socket = this.socket;
    if (!socket || socket.readyState !== 1) return;
    const at = this.pointerAt;
    if (at === null) {
      if (!this.pointerTold) return;
      this.pointerTold = false;
      socket.send(JSON.stringify({ t: "board-pointer", gone: true }));
      return;
    }
    this.pointerTold = true;
    this.pointerSentAt = performance.now();
    socket.send(JSON.stringify({ t: "board-pointer", x: Math.round(at.x * 10) / 10, y: Math.round(at.y * 10) / 10 }));
  };

  /** Where this page's pointer is on the board (world coordinates), or null when it is off it. */
  sendPointer = (at: { x: number; y: number } | null): void => {
    if (this.stopped) return;
    this.pointerAt = at;
    if (at === null) {
      if (this.pointerTimer) clearTimeout(this.pointerTimer);
      this.pointerTimer = null;
      if (this.pointerKeep) clearInterval(this.pointerKeep);
      this.pointerKeep = null;
      this.flushPointer();
      return;
    }
    // a resting pointer is said again now and then, so it stays for the others (events.BOARD_POINTER_STALE_MS)
    if (!this.pointerKeep) this.pointerKeep = setInterval(() => { if (this.pointerAt) this.flushPointer(); }, BOARD_POINTER_KEEP_MS);
    if (this.pointerTimer) return;
    const wait = this.pointerSentAt + POINTER_SEND_INTERVAL_MS - performance.now();
    if (wait <= 0) this.flushPointer();
    else this.pointerTimer = setTimeout(this.flushPointer, wait);
  };

  stop(): void {
    this.stopped = true;
    // a connect still waiting for its ticket is no longer this room's (see connect)
    this.attempt += 1;
    if (this.retry) clearTimeout(this.retry);
    this.retry = null;
    provideBoardPointerSender(null);
    if (this.pointerTimer) clearTimeout(this.pointerTimer);
    this.pointerTimer = null;
    if (this.pointerKeep) clearInterval(this.pointerKeep);
    this.pointerKeep = null;
    this.pointerAt = null;
    this.pointerTold = false;
    forgetBoardPeerPointers();
    this.socket?.close(1000, "left");
    this.socket = null;
    for (const pending of this.pendingSend.values()) clearTimeout(pending.timer);
    this.pendingSend.clear();
    if (this.raf !== null && typeof cancelAnimationFrame !== "undefined") cancelAnimationFrame(this.raf);
    this.raf = null;
    for (const id of [...this.frames.keys()]) this.settle(id);
  }

  private schedule(): void {
    if (this.stopped || this.retry) return;
    const wait = this.backoff;
    this.backoff = Math.min(MAX_BACKOFF_MS, this.backoff * 2);
    this.retry = setTimeout(() => {
      this.retry = null;
      // While no socket of the page can open: the page's turn (lib/realtime-gate).
      whenRealtimeTurn(() => {
        if (this.stopped) return false;
        void this.connect();
        return true;
      });
    }, wait);
  }

  










  private attempt = 0;

  private async connect(): Promise<void> {
    if (this.stopped) return;
    this.attempt += 1;
    const attempt = this.attempt;
    const origin = this.deps.origin();
    if (!origin) {
      this.setStatus("unavailable");
      return;
    }
    this.setStatus("connecting");
    let ticket: BoardRoomTicket;
    try {
      ticket = await this.deps.ticket(this.store.notebookId);
    } catch (error) {
      // 404: not a member of the notebook (no room; the board is read by revision)
      const status = (error as { status?: number } | null)?.status;
      if (status === 404 || status === 403) {
        this.setStatus("unavailable");
        return;
      }
      this.setStatus("offline");
      this.schedule();
      return;
    }
    if (this.stopped || attempt !== this.attempt) return;
    // never a second socket beside one the room still holds
    const held = this.socket;
    if (held) {
      this.socket = null;
      held.close(1000, "replaced");
    }
    const url = `${origin}/api/v1/mrnote-workspace/ws/canvas-board/${encodeURIComponent(this.store.notebookId)}?ticket=${encodeURIComponent(ticket.ticket)}`;
    const socket = this.deps.socket(url);
    this.socket = socket;
    socket.onmessage = (event) => {
      if (this.socket === socket) this.receive(typeof event.data === "string" ? event.data : "");
    };
    socket.onclose = (event) => {
      if (this.socket !== socket) return;
      this.socket = null;
      for (const id of [...this.frames.keys()]) this.settle(id);
      // nobody's pointer is heard of without the room
      forgetBoardPeerPointers();
      this.pointerTold = false;
      if (this.stopped) return;
      if (TERMINAL_CODES.has(event.code)) {
        this.setStatus("unavailable");
        return;
      }
      this.setStatus("offline");
      // what happened while away is read by revision
      void this.store.sync();
      this.schedule();
    };
  }

  private receive(raw: string): void {
    let message: { t?: string; [key: string]: unknown };
    try {
      message = JSON.parse(raw) as typeof message;
    } catch {
      return;
    }
    if (message.t === "ready") {
      this.backoff = 1000;
      this.setStatus("live");
      if (this.pointerAt) this.flushPointer();
      // anything committed between the last read and the socket's opening
      void this.store.sync();
      return;
    }
    if (message.t === "board") {
      const revision = Number(message.revision);
      const elements = Array.isArray(message.elements) ? (message.elements as (BoardElement & { deleted?: boolean })[]) : [];
      const held = this.store.revision;
      if (held !== null && revision > held + 1) {
        // a batch in between was missed: read by revision instead
        void this.store.sync();
        return;
      }
      this.store.merge({ revision, elements });
      for (const element of elements) this.settle(element.id);
      return;
    }
    if (message.t === "board-pointer") {
      const by = String(message.by ?? "");
      if (!by) return;
      const x = Number(message.x);
      const y = Number(message.y);
      if (message.gone === true || !Number.isFinite(x) || !Number.isFinite(y)) {
        forgetBoardPeerPointer(by);
        return;
      }
      // who is drawn (events) and where the drawn pointer eases to (the pointer feed the desk layer reads)
      noteBoardPeerPointer(by, x, y);
      noteDeskPeerPointer(by, x, y);
      return;
    }
    if (message.t === "board-frame") {
      const id = String(message.id ?? "");
      const xywh = message.xywh as XYWH | undefined;
      if (!id || !Array.isArray(xywh) || xywh.length !== 4 || this.movingHere(id)) return;
      this.showFrame(id, xywh, Boolean(message.end));
    }
  }

  // ---- the others' frames ----------------------------------------------------------------

  private showFrame(id: string, to: XYWH, end: boolean): void {
    const now = performance.now();
    const current = this.frames.get(id);
    const element = this.store.get(id);
    const from = current ? this.position(current, now) : element?.xywh ?? to;
    this.frames.set(id, { from, to, at: now, seen: now, end });
    this.tick();
  }

  private position(frame: LiveFrame, now: number): XYWH {
    const t = Math.min(1, (now - frame.at) / LIVE_FRAME_SMOOTHING_MS);
    return frame.from.map((value, index) => value + ((frame.to[index] as number) - value) * t) as XYWH;
  }

  private tick(): void {
    if (this.raf !== null || typeof requestAnimationFrame === "undefined") return;
    this.raf = requestAnimationFrame(() => {
      this.raf = null;
      const now = performance.now();
      let again = false;
      for (const [id, frame] of this.frames) {
        const node = this.nodeOf(id);
        if (!node) continue;
        const [x, y, w, h] = this.position(frame, now);
        node.style.transform = `translate(${x}px, ${y}px)`;
        node.style.width = `${w}px`;
        node.style.height = `${h}px`;
        if (now - frame.at < LIVE_FRAME_SMOOTHING_MS) again = true;
        else if (now - frame.seen > LIVE_FRAME_STALE_MS) this.settle(id);
        else again = again || !frame.end;
      }
      if (again) this.tick();
    });
  }

  /** The element's box goes back to what the store holds (the committed batch, or nothing came). */
  private settle(id: string): void {
    if (!this.frames.delete(id)) return;
    const node = this.nodeOf(id);
    const element = this.store.get(id);
    if (!node || !element) return;
    const [x, y, w, h] = element.xywh;
    node.style.transform = `translate(${x}px, ${y}px)`;
    node.style.width = `${w}px`;
    node.style.height = `${h}px`;
  }

  // ---- this browser's frames ---------------------------------------------------------------

  /** A frame of this person's drag: sent about once a display frame, the last one always. */
  sendFrame(id: string, xywh: XYWH, end = false): void {
    const socket = this.socket;
    if (!socket || socket.readyState !== 1) return;
    const now = performance.now();
    const last = this.lastSent.get(id) ?? 0;
    const waiting = this.pendingSend.get(id);
    if (waiting) clearTimeout(waiting.timer);
    const send = (box: XYWH, isEnd: boolean) => {
      this.pendingSend.delete(id);
      this.lastSent.set(id, performance.now());
      if (socket.readyState === 1) socket.send(JSON.stringify({ t: "board-frame", id, xywh: box.map((value) => Math.round(value * 10) / 10), end: isEnd }));
    };
    if (end || now - last >= LIVE_FRAME_SEND_INTERVAL_MS) {
      send(xywh, end);
      return;
    }
    this.pendingSend.set(id, { xywh, timer: setTimeout(() => send(xywh, false), LIVE_FRAME_SEND_INTERVAL_MS - (now - last)) });
  }
}
