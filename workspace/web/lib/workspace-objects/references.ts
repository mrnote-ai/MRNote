/*!
 * MR Office - https://mroffice.ai
 * Copyright (C) 2026 MRNote. SPDX-License-Identifier: AGPL-3.0-only
 * Licensed under the GNU AGPL v3 with the additional terms in NOTICE.md.
 */
import { OPEN_CITED_PLACE_EVENT, type OpenCitedPlaceDetail } from "@/lib/answer-citation-links";
import { localizedAppHref } from "@/lib/chat-memory";
import { requestPageLocate, type PageLocateTarget } from "@/lib/page-locate";

import { parseObjectAddress, serializeObjectAddress, type ObjectAddress, type ObjectKind } from "./address";
import type { ObjectRevealOptions, ObjectRevealView, ReferenceMode } from "./adapters";

export const REFERENCE_MODES: readonly ReferenceMode[] = ["link", "mirror", "coedit"];
export const DEFAULT_REFERENCE_MODE: ReferenceMode = "link";

/** Clipboard and DataTransfer type carrying an object reference. */
export const MR_OBJECT_MIME = "application/x-mroffice-object";

export interface ObjectTransferPayload {
  v: 1;
  /** Canonical address. */
  address: string;
  /** What the source knew when it was copied (the receiver resolves again). */
  title?: string;
  kind?: ObjectKind;
  /** Modes the source object supports; absent = all. */
  modes?: ReferenceMode[];
  /** "cut": the source removed the object (a moved block keeps its id). */
  operation?: "copy" | "cut";
}

export function objectTransferPayload(address: ObjectAddress | string, extra: Omit<ObjectTransferPayload, "v" | "address"> = {}): ObjectTransferPayload | null {
  const parsed = typeof address === "string" ? parseObjectAddress(address) : address;
  if (!parsed) return null;
  return { v: 1, address: serializeObjectAddress(parsed), ...extra };
}

/** Put an object reference on a clipboard or drag DataTransfer. */
export function writeObjectTransfer(data: DataTransfer | null | undefined, payload: ObjectTransferPayload | null): boolean {
  if (!data || !payload) return false;
  try {
    data.setData(MR_OBJECT_MIME, JSON.stringify(payload));
    // A plain-text form for anything outside MR Office.
    if (!data.getData("text/plain")) data.setData("text/plain", payload.title || payload.address);
    return true;
  } catch {
    return false;
  }
}

export function readObjectTransfer(data: DataTransfer | null | undefined): ObjectTransferPayload | null {
  if (!data) return null;
  let raw = "";
  try {
    raw = data.getData(MR_OBJECT_MIME);
  } catch {
    return null;
  }
  if (!raw) {
    // An address pasted as text (from a chat answer, another app) is one too.
    let text = "";
    try {
      text = data.getData("text/plain").trim();
    } catch {
      return null;
    }
    const address = /^mr:\/\/\S+$/u.test(text) ? parseObjectAddress(text) : null;
    return address ? { v: 1, address: serializeObjectAddress(address) } : null;
  }
  if (raw.length > 8192) return null;
  try {
    const parsed = JSON.parse(raw) as Partial<ObjectTransferPayload> | null;
    const address = parseObjectAddress(parsed?.address);
    if (!parsed || parsed.v !== 1 || !address) return null;
    const modes = Array.isArray(parsed.modes) ? parsed.modes.filter((mode): mode is ReferenceMode => REFERENCE_MODES.includes(mode as ReferenceMode)) : undefined;
    return {
      v: 1,
      address: serializeObjectAddress(address),
      title: typeof parsed.title === "string" ? parsed.title.slice(0, 240) : undefined,
      kind: typeof parsed.kind === "string" ? (parsed.kind as ObjectKind) : undefined,
      modes: modes && modes.length > 0 ? modes : undefined,
      operation: parsed.operation === "cut" ? "cut" : "copy",
    };
  } catch {
    return null;
  }
}

export function hasObjectTransfer(data: DataTransfer | null | undefined): boolean {
  if (!data) return false;
  try {
    return Array.from(data.types ?? []).includes(MR_OBJECT_MIME);
  } catch {
    return false;
  }
}

/** Write an object reference to the system clipboard (async API), with a text twin. */
export async function copyObjectReference(payload: ObjectTransferPayload | null, text?: string): Promise<boolean> {
  if (!payload || typeof navigator === "undefined" || !navigator.clipboard) return false;
  const plain = text ?? payload.title ?? payload.address;
  try {
    if (typeof ClipboardItem !== "undefined" && navigator.clipboard.write) {
      // Custom formats need the "web " prefix in the async clipboard API;
      // the in-app paste handler reads both spellings.
      const item = new ClipboardItem({
        "text/plain": new Blob([plain], { type: "text/plain" }),
        [`web ${MR_OBJECT_MIME}`]: new Blob([JSON.stringify(payload)], { type: MR_OBJECT_MIME }),
      });
      await navigator.clipboard.write([item]);
      lastCopied = { payload, plain, at: Date.now() };
      return true;
    }
  } catch {
    // fall through to text
  }
  try {
    await navigator.clipboard.writeText(plain);
    lastCopied = { payload, plain, at: Date.now() };
    return true;
  } catch {
    return false;
  }
}

let lastCopied: { payload: ObjectTransferPayload; plain: string; at: number } | null = null;

/**
 * The object most recently copied in this tab, when the clipboard's text is
 * still what that copy wrote. Covers engines whose paste event cannot carry a
 * custom type written through the async clipboard API (WebKit).
 */
export function recentlyCopiedObject(plainText: string | null | undefined): ObjectTransferPayload | null {
  if (!lastCopied || Date.now() - lastCopied.at > 10 * 60_000) return null;
  return plainText != null && plainText.trim() === lastCopied.plain.trim() ? lastCopied.payload : null;
}

// --- reveal -------------------------------------------------------------

/** The page-locate target an address means (lib/page-locate does the rest). */
export function locateTargetForAddress(address: ObjectAddress): PageLocateTarget {
  const target: PageLocateTarget = { pageId: address.pageId, blockId: null, paragraphIndex: null, snippet: null, announceMiss: true };
  const anchor = address.anchor;
  if (!anchor) return { ...target, announceMiss: false };
  switch (anchor.kind) {
    case "document.block":
      return { ...target, blockId: anchor.blockId };
    case "spreadsheet.range":
      return { ...target, cell: { sheet: "", ref: anchor.range, sheetId: anchor.sheetId } };
    case "presentation.slide":
      return { ...target, slideId: anchor.slideId };
    case "presentation.shape":
      return { ...target, slideId: anchor.slideId, blockId: anchor.shapeId };
    case "pdf.page":
    case "pdf.annotation":
    case "pdf.region":
      return { ...target, pdfPage: anchor.page };
    default:
      // A place no editor locates yet (a table's row, a chart, a name, lines of code): the file opens,
      // which is what was asked for. Announcing a miss here told someone who pressed a task in
      
      // answer's source, about a row the task list itself had named.
      return { ...target, announceMiss: false };
  }
}

/** Custom event an editor may take over to reveal one of its own objects exactly. */
export const OBJECT_REVEAL_EVENT = "mrai:object-reveal";
export interface ObjectRevealDetail {
  address: string;
  mode: "canvas" | "classic";
  select: boolean;
  /** The view asked for with the reveal, when one was (ObjectRevealOptions.view). */
  view?: ObjectRevealView;
}

/**
 * The default reveal every adapter can fall back to: open the page's window
 * (canvas window or classic tab: the open notebook decides), then locate and
 * flash the object. In another notebook, navigate there with the place in the
 * address.
 */
export function revealObjectByLocate(address: ObjectAddress, options: ObjectRevealOptions): boolean {
  if (typeof window === "undefined") return false;
  const select = options.select !== false;
  const exact = new CustomEvent<ObjectRevealDetail>(OBJECT_REVEAL_EVENT, {
    detail: { address: serializeObjectAddress(address), mode: options.mode, select, ...(options.view ? { view: options.view } : {}) },
    cancelable: true,
  });
  // An editor that already shows the object reveals it itself (and cancels).
  if (!window.dispatchEvent(exact)) return true;
  const target = locateTargetForAddress(address);
  const detail: OpenCitedPlaceDetail = {
    notebookId: address.notebookId,
    pageId: address.pageId,
    target,
    ...(options.besideWindowId ? { besideWindowId: options.besideWindowId } : {}),
  };
  const event = new CustomEvent<OpenCitedPlaceDetail>(OPEN_CITED_PLACE_EVENT, { detail, cancelable: true });
  if (!window.dispatchEvent(event)) return true;
  // No open notebook took it: go to the page's notebook; the pending locate
  // is parked for the editor that mounts there.
  requestPageLocate(target);
  const query = new URLSearchParams({ openPage: address.pageId });
  if (address.anchor) query.set("object", serializeObjectAddress(address));
  window.location.assign(localizedAppHref(`/app/notebooks/${encodeURIComponent(address.notebookId)}?${query}`));
  return true;
}

/** The address an exported file's hyperlink carries (opens the app at the object). */
/** The view parameters of a link: `view`, `vf` (frame), `vxywh`, `vz`. Empty when no view is given. */
export function revealViewQuery(view: ObjectRevealView | null | undefined): Array<[string, string]> {
  if (!view) return [];
  const out: Array<[string, string]> = [["view", view.mode === "classic" ? "classic" : "canvas"]];
  if (view.frame) out.push(["vf", view.frame]);
  if (view.xywh && view.xywh.length === 4 && view.xywh.every((n) => Number.isFinite(n))) out.push(["vxywh", view.xywh.map((n) => String(Math.round(n * 100) / 100)).join(",")]);
  if (typeof view.zoom === "number" && Number.isFinite(view.zoom) && view.zoom > 0) out.push(["vz", String(Math.round(view.zoom * 1000) / 1000)]);
  return out;
}

/** The view a link's query asks for, or null (the reading of `revealViewQuery`). */
export function revealViewOfQuery(query: URLSearchParams): ObjectRevealView | null {
  const mode = query.get("view");
  if (mode !== "canvas" && mode !== "classic") return null;
  const view: { mode: "canvas" | "classic"; xywh?: [number, number, number, number]; zoom?: number; frame?: string } = { mode };
  const frame = query.get("vf");
  if (frame && /^[A-Za-z0-9._~-]{1,128}$/u.test(frame)) view.frame = frame;
  const box = (query.get("vxywh") ?? "").split(",").map(Number);
  if (box.length === 4 && box.every((n) => Number.isFinite(n)) && box[2] > 0 && box[3] > 0) view.xywh = [box[0], box[1], box[2], box[3]];
  const zoom = Number(query.get("vz"));
  if (query.get("vz") && Number.isFinite(zoom) && zoom > 0) view.zoom = zoom;
  return view;
}










export function objectHref(address: ObjectAddress, origin?: string, view?: ObjectRevealView | null): string {
  const base = origin ?? (typeof window !== "undefined" ? window.location.origin : "");
  const query = new URLSearchParams({ openPage: address.pageId });
  if (address.anchor) query.set("object", serializeObjectAddress(address));
  const shown = view ?? (address.anchor?.kind === "canvas.frame" ? { mode: "canvas" as const, frame: address.anchor.frameId } : null);
  for (const [key, value] of revealViewQuery(shown)) query.set(key, value);
  return `${base}${localizedAppHref(`/app/notebooks/${encodeURIComponent(address.notebookId)}?${query}`)}`;
}
