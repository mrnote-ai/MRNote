/*!
 * MR Office - https://mroffice.ai
 * Copyright (C) 2026 MRNote. SPDX-License-Identifier: AGPL-3.0-only
 * Licensed under the GNU AGPL v3 with the additional terms in NOTICE.md.
 */
/**
 * SmartArt on the canvas is the deck's (CANVAS-PPT-PORT P2). PURE.
 *
 * A SmartArt graphic is laid out by the shared engine (`smartArtEngine("presentation.build" | "presentation.rebuild" |
 * "presentation.restyle")`), whose answer is the deck's own members: shapes and text boxes carrying the SmartArt marker
 * (`groupId`, `smartArtKind`, `smartArtRole`, `smartArtItemId`, ...), in EMU on the slide. On the canvas the graphic is
 * a board `group` element (its id the members' `groupId`; `data.smartart`: its kind, layout alias, colours and style)
 * and each member a block element in that group -- so a shape of it is selected, written in and formatted as any deck
 * shape, the whole moves as one, and the outline operations (lib/office-smartart/outline.ts) and a relayout read and
 * write the members as the deck does.
 */

import type { PresentationBlock } from "@/components/console/editor/native-document/documentCommands";

import type { BoardElement, BoardOp, XYWH } from "../model";
import { EMU_PER_PX, type CanvasView } from "./canvas-deck-host";

/** What the canvas keeps on a SmartArt graphic's group (the members say the rest). */
export interface CanvasSmartArt {
  readonly kind: string;
  readonly layoutUrn?: string | null;
  readonly colorsId?: string | null;
  readonly styleId?: string | null;
}

function memberBox(block: PresentationBlock, view: CanvasView): XYWH {
  const record = block as unknown as Record<string, unknown>;
  const n = (key: string) => (typeof record[key] === "number" && Number.isFinite(record[key]) ? (record[key] as number) / EMU_PER_PX : 0);
  return [Math.round(n("left") + view.x), Math.round(n("top") + view.y), Math.max(1, Math.round(n("width"))), Math.max(1, Math.round(n("height")))];
}

function stored(block: PresentationBlock): Record<string, unknown> {
  const { left: _l, top: _t, width: _w, height: _h, rotation: _r, ...rest } = block as unknown as Record<string, unknown>;
  void _l;
  void _t;
  void _w;
  void _h;
  void _r;
  return rest;
}

function union(boxes: readonly XYWH[]): XYWH {
  const left = Math.min(...boxes.map((box) => box[0]));
  const top = Math.min(...boxes.map((box) => box[1]));
  const right = Math.max(...boxes.map((box) => box[0] + box[2]));
  const bottom = Math.max(...boxes.map((box) => box[1] + box[3]));
  return [left, top, Math.max(1, right - left), Math.max(1, bottom - top)];
}

/**
 * The ops that put a laid-out graphic on the canvas: its group, then its members in the engine's order (the order
 * keys from `nextKey`), each member's id its own block id. The members' `groupId` names the group.
 */
export function smartArtInsertOps(members: readonly PresentationBlock[], view: CanvasView, smartArt: CanvasSmartArt, nextKey: () => string): BoardOp[] {
  if (!members.length) return [];
  const groupId = String((members[0] as unknown as { groupId?: unknown }).groupId ?? "");
  if (!groupId) return [];
  const boxes = members.map((member) => memberBox(member, view));
  const ops: BoardOp[] = [
    { op: "put", id: groupId, kind: "group", xywh: union(boxes), z: nextKey(), data: { smartart: { ...smartArt } }, base_version: 0 },
  ];
  ops.push(...smartArtMemberOps(members, view, groupId, nextKey));
  return ops;
}

/** The puts of a graphic's members in the group `groupId` (their marker naming it), in the engine's order. */
export function smartArtMemberOps(members: readonly PresentationBlock[], view: CanvasView, groupId: string, nextKey: () => string): BoardOp[] {
  return members.map((member) => ({
    op: "put" as const,
    id: member.id,
    kind: "block",
    xywh: memberBox(member, view),
    z: nextKey(),
    group_id: groupId,
    data: { block: { ...stored(member), id: member.id, groupId } },
    base_version: 0,
  }));
}

/** The members of a graphic on the board (its group's block elements), in the board's order. */
export function smartArtMembers(board: { get(id: string): BoardElement | undefined; order(): readonly string[] }, groupId: string): BoardElement[] {
  return board
    .order()
    .map((id) => board.get(id))
    .filter((element): element is BoardElement => Boolean(element) && element!.kind === "block" && element!.group_id === groupId);
}

/** The deck SmartArt the selected ids belong to (all of them members of one graphic, or the graphic itself). */
export function deckSmartArtOf(board: { get(id: string): BoardElement | undefined; order(): readonly string[] }, ids: Iterable<string>): { group: BoardElement; members: BoardElement[] } | null {
  let groupId: string | null = null;
  for (const id of ids) {
    const element = board.get(id);
    const owner = element?.kind === "group" && element.data.smartart ? element.id : element?.kind === "block" ? element.group_id : null;
    if (!owner || (groupId !== null && owner !== groupId)) return null;
    groupId = owner;
  }
  const group = groupId ? board.get(groupId) : undefined;
  if (!group || group.kind !== "group" || !group.data.smartart) return null;
  return { group, members: smartArtMembers(board, group.id) };
}

/** Where a member stands when its graphic's frame `from` becomes `to` (each box scaled about the frame's corner). */
export function scaledMemberBox(member: XYWH, from: XYWH, to: XYWH): XYWH {
  const sx = from[2] > 0 ? to[2] / from[2] : 1;
  const sy = from[3] > 0 ? to[3] / from[3] : 1;
  return [
    Math.round(to[0] + (member[0] - from[0]) * sx),
    Math.round(to[1] + (member[1] - from[1]) * sy),
    Math.max(1, Math.round(member[2] * sx)),
    Math.max(1, Math.round(member[3] * sy)),
  ];
}






export function smartArtScaledOps(
  board: { get(id: string): BoardElement | undefined; order(): readonly string[] },
  groupId: string,
  to: XYWH,
  scaleFonts: (block: Record<string, unknown>, factor: number) => Record<string, unknown>,
): BoardOp[] {
  const group = board.get(groupId);
  if (!group) return [];
  const from = group.xywh;
  const factor = Math.min(from[2] > 0 ? to[2] / from[2] : 1, from[3] > 0 ? to[3] / from[3] : 1);
  const ops: BoardOp[] = [{ op: "patch", id: groupId, set: { xywh: to } }];
  for (const member of smartArtMembers(board, groupId)) {
    const block = (member.data.block ?? {}) as Record<string, unknown>;
    ops.push({ op: "patch", id: member.id, set: { xywh: scaledMemberBox(member.xywh, from, to), data: { block: scaleFonts(block, factor) } } });
  }
  return ops;
}

/** A graphic's members on its own slide: the group's frame (so the engine reads the graphic where it stands). */
export function graphicView(group: BoardElement): CanvasView {
  const [x, y, w, h] = group.xywh;
  return { x, y, width: Math.max(1, w), height: Math.max(1, h) };
}

interface OutlineRow {
  readonly id: string;
  readonly text: string;
  readonly level: number;
}

/** An outline (the deck's rows: text and level) as the canvas ribbon's node tree ({ text, children }). */
export function nodesFromOutline(outline: readonly OutlineRow[]): { text: string; children?: unknown[] }[] {
  const roots: { text: string; children?: unknown[] }[] = [];
  const stack: { level: number; node: { text: string; children?: unknown[] } }[] = [];
  for (const row of outline) {
    const node: { text: string; children?: unknown[] } = { text: row.text };
    while (stack.length && stack[stack.length - 1]!.level >= row.level) stack.pop();
    const parent = stack[stack.length - 1];
    if (parent) (parent.node.children ??= []).push(node);
    else roots.push(node);
    stack.push({ level: row.level, node });
  }
  return roots;
}

/** The canvas ribbon's node tree back as the deck's outline rows, each row keeping the id of the row at its place. */
export function outlineFromNodes(nodes: unknown, before: readonly OutlineRow[], newId: () => string): OutlineRow[] {
  const rows: OutlineRow[] = [];
  const walk = (list: unknown, level: number) => {
    if (!Array.isArray(list)) return;
    for (const raw of list) {
      const node = raw as { text?: unknown; children?: unknown };
      rows.push({ id: before[rows.length]?.id ?? newId(), text: typeof node?.text === "string" ? node.text : "", level });
      walk(node?.children, level + 1);
    }
  };
  walk(nodes, 0);
  return rows;
}

function blockText(block: Record<string, unknown>): string {
  if (Array.isArray(block.paragraphs) && block.paragraphs.length) {
    return (block.paragraphs as { text?: unknown }[]).map((paragraph) => (typeof paragraph?.text === "string" ? paragraph.text : "")).join("\n");
  }
  return typeof block.text === "string" ? block.text : "";
}

/** Whether a board element is a SmartArt graphic's label (the words of one of its shapes). */
export function isSmartArtLabel(element: BoardElement | undefined): boolean {
  const block = element?.kind === "block" ? (element.data.block as Record<string, unknown> | undefined) : undefined;
  return Boolean(element?.group_id) && block?.type === "text" && block.smartArtRole === "label";
}

/** What a graphic's one text size is worked out from: its labels' boxes, words and sizes (a key that changes with them). */
export function smartArtFitKey(members: readonly BoardElement[]): string {
  return JSON.stringify(
    members.filter(isSmartArtLabel).map((member) => {
      const block = member.data.block as { text?: unknown; paragraphs?: unknown; style?: { fontSize?: unknown }; smartArtAuthorTextSize?: unknown; autofit?: unknown; smartArtHidden?: unknown };
      return [member.id, member.xywh[2], member.xywh[3], block.text, block.paragraphs, block.style?.fontSize, block.smartArtAuthorTextSize, block.autofit, block.smartArtHidden];
    }),
  );
}

/**
 * A graphic's members as the deck's blocks on its slide, each in its box (EMU), a label being written with the words
 * it has so far (`drafts`, by id) -- what the deck sizes a graphic's words from: one size for all of its labels, the
 * largest at which every label's words fit its shape (`smartArtLabelFitScale`; PowerPoint's SmartArt autofit).
 */
export function smartArtSlideBlocks(members: readonly BoardElement[], drafts?: ReadonlyMap<string, string>, prompt?: string): PresentationBlock[] {
  return members.flatMap((member) => {
    const block = member.data.block as Record<string, unknown> | undefined;
    if (!block || typeof block !== "object") return [];
    const [x, y, w, h] = member.xywh;
    // an empty shape shows its prompt ("[Text]") at the graphic's one size, so its prompt is fitted with the rest
    // (PowerPoint draws an empty shape's [Text] at the size the graphic's words share)
    const written = drafts?.get(member.id) ?? blockText(block);
    const draft = prompt && isSmartArtLabel(member) && !written.trim() ? prompt : drafts?.get(member.id);
    const { paragraphs: _paragraphs, ...plain } = block;
    void _paragraphs;
    const words = draft === undefined ? block : { ...plain, text: draft, runs: draft ? [{ text: draft }] : [] };
    return [
      {
        ...words,
        id: member.id,
        left: Math.round(x * EMU_PER_PX),
        top: Math.round(y * EMU_PER_PX),
        width: Math.round(Math.max(1, w) * EMU_PER_PX),
        height: Math.round(Math.max(1, h) * EMU_PER_PX),
      } as unknown as PresentationBlock,
    ];
  });
}

/** PowerPoint's smallest SmartArt text size the fit goes down to (the engine's SMARTART_MIN_FITTED_FONT_PT), in px. */
const SMALLEST_FITTED_PX = (6 * 4) / 3;






export function smartArtFitFloor(blocks: readonly PresentationBlock[]): number {
  let largest = 0;
  for (const block of blocks) {
    const record = block as unknown as { type?: unknown; smartArtRole?: unknown; style?: { fontSize?: unknown }; textFontSizeUnit?: unknown };
    if (record.type !== "text" || record.smartArtRole !== "label" || typeof record.style?.fontSize !== "number") continue;
    largest = Math.max(largest, record.textFontSizeUnit === "point" ? (record.style.fontSize * 4) / 3 : record.style.fontSize);
  }
  return largest > SMALLEST_FITTED_PX ? Math.max(0.01, SMALLEST_FITTED_PX / largest) : 1;
}

/**
 * Whether a block is the member a deck graphic states its frame with: an unpainted rectangle with no words that
 * belongs to no item (the engine's first member; `office-smartart/design-model`'s `isSmartArtFrameMember`, read the
 * same way here without loading the model). It draws nothing; it holds the graphic's frame.
 */
function isFrameBlock(block: unknown): boolean {
  if (!block || typeof block !== "object") return false;
  const record = block as Record<string, unknown>;
  return (
    record.type === "shape" &&
    record.shape === "rectangle" &&
    record.fill === "none" &&
    record.stroke === "none" &&
    (record.smartArtRole === undefined || record.smartArtRole === "connector") &&
    record.smartArtItemId === undefined &&
    record.smartArtCustom === undefined &&
    (typeof record.text !== "string" || record.text === "")
  );
}

/** A deck graphic's frame member (its first member, when it is one), or null. */
export function smartArtFrameMember(board: { get(id: string): BoardElement | undefined; order(): readonly string[] }, groupId: string): BoardElement | null {
  const first = smartArtMembers(board, groupId)[0];
  return first && isFrameBlock(first.data.block) ? first : null;
}







export function isSmartArtFrameElement(board: { get(id: string): BoardElement | undefined; order(): readonly string[] }, element: BoardElement | undefined): boolean {
  if (!element || element.kind !== "block" || !element.group_id) return false;
  const group = board.get(element.group_id);
  if (!group || group.kind !== "group" || !group.data.smartart) return false;
  return smartArtFrameMember(board, group.id)?.id === element.id;
}






export function smartArtFrameRepairOps(board: { get(id: string): BoardElement | undefined; order(): readonly string[] }, groupId: string): BoardOp[] {
  const group = board.get(groupId);
  const frame = group ? smartArtFrameMember(board, groupId) : null;
  if (!group || !frame) return [];
  const shapes = smartArtMembers(board, groupId).filter((member) => {
    const role = (member.data.block as { smartArtRole?: unknown } | undefined)?.smartArtRole;
    return member.id !== frame.id && (role === "node" || role === "label");
  });
  if (!shapes.length) return [];
  const [fx, fy, fw, fh] = frame.xywh;
  const held = shapes.every(({ xywh: [x, y, w, h] }) => {
    const cx = x + w / 2;
    const cy = y + h / 2;
    return cx >= fx - 1 && cx <= fx + fw + 1 && cy >= fy - 1 && cy <= fy + fh + 1;
  });
  if (held) return [];
  const left = Math.min(...shapes.map((member) => member.xywh[0]));
  const top = Math.min(...shapes.map((member) => member.xywh[1]));
  const right = Math.max(...shapes.map((member) => member.xywh[0] + member.xywh[2]));
  const bottom = Math.max(...shapes.map((member) => member.xywh[1] + member.xywh[3]));
  const box: XYWH = [left, top, Math.max(1, right - left), Math.max(1, bottom - top)];
  return [
    { op: "patch", id: frame.id, set: { xywh: box } },
    ...(box.some((value, index) => value !== group.xywh[index]) ? [{ op: "patch" as const, id: groupId, set: { xywh: box } }] : []),
  ];
}
