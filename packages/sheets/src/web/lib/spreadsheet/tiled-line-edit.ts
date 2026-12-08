/*!
 * MR Office - https://mroffice.ai
 * Copyright (C) 2026 MRNote. SPDX-License-Identifier: AGPL-3.0-only
 * Licensed under the GNU AGPL v3 with the additional terms in NOTICE.md.
 */
/**
 * Whole rows or columns of a tiled sheet too large to hold in the browser. The
 * cells are moved where they are stored (`POST .../workbook-tiles/line-edit`:
 * tiles, the body, every formula and the file together), so the window saves
 * what it holds first and reads the workbook again afterwards.
 *
 * A reload clears the window's Undo history, so the step that takes the edit
 * back is kept for this tab beside it: Undo takes it once nothing newer is left
 * to undo. The server refuses it if the page has moved on since.
 */

import { apiGet, apiPost, isApiRequestError } from "@mrnote/core/web/lib/api.ts";
import { SPREADSHEET_CONTENT_TYPE } from "@mrnote/core/web/lib/native-page-content-types.ts";
import { adjustFormulaForCellShift } from "@mrnote/core/web/lib/spreadsheet/formula-engine.ts";
import { relocateSortedCell, type SortableCell } from "./sort";
import {
  mapCellKeyThroughLineEdit,
  remapCellEntryThroughLineEdit,
  remapOtherSheetCellThroughLineEdit,
  type SheetLineEdit,
  type StructuralCell,
} from "@mrnote/core/web/lib/spreadsheet/structural.ts";

export interface TiledLineEditRequest {
  sheet: string;
  axis: "row" | "col";
  /** The first line, 0-based: new lines go in before it, deleted ones start at it. */
  at: number;
  /** > 0 inserted; < 0 deleted. */
  delta: number;
  base_content_version: number;
}

export interface TiledLineEditUndoStep {
  revision: number;
  contentVersion: number;
}

const undoKey = (pageId: string) => `mrai.tiled-line-edit-undo.${pageId}`;

/** The version the page is stored at now; a tiled page's body is its small part. */
export async function storedPageVersion(pageId: string): Promise<number> {
  const page = await apiGet<{ content_version: number }>(`/api/v1/pages/${encodeURIComponent(pageId)}`);
  return page.content_version;
}

export async function sendTiledLineEdit(pageId: string, request: TiledLineEditRequest): Promise<TiledLineEditUndoStep> {
  const answer = await apiPost<{ revision: number; content_version: number }>(
    `/api/v1/pages/${encodeURIComponent(pageId)}/workbook-tiles/line-edit`,
    request,
  );
  return { revision: answer.revision, contentVersion: answer.content_version };
}

/**
 * Whether a line edit that failed may be sent again as it is, at the page's
 * version now: only when the server is known to have written nothing.
 * - The page moved on between the read of its version and the edit (a save
 *   of this tab's own landing, a collaborator): `moved_on`, or the body's save
 *   refused at `page_version_conflict`. Both are refused before any commit.
 * - The database was busy (a row lock waited out, `database_busy`): the
 *   transaction was rolled back, but where it stood is not said. The page's
 *   version tells: every line edit that lands moves it, so an unmoved version
 *   means nothing landed; a moved one may be this edit, and sending it again
 *   would move the lines twice.
 * Anything else (the editors' own refusal, a file that could not take the
 * edit, an unreachable server) is said to the user, not retried.
 */
export function tiledLineEditMayRunAgain(error: unknown, sentAt: number, versionNow: number | null): boolean {
  if (!isApiRequestError(error)) return false;
  if (error.code === "page_version_conflict") return true;
  if (error.code === "workbook_line_edit_refused") return error.details?.reason === "moved_on";
  if (error.code === "database_busy") return versionNow === sentAt;
  return false;
}

export async function undoTiledLineEdit(pageId: string, step: TiledLineEditUndoStep): Promise<void> {
  await apiPost(`/api/v1/pages/${encodeURIComponent(pageId)}/workbook-tiles/line-edit/undo`, {
    revision: step.revision,
    base_content_version: step.contentVersion,
  });
}

export function rememberTiledLineEditUndo(pageId: string, step: TiledLineEditUndoStep): void {
  try {
    sessionStorage.setItem(undoKey(pageId), JSON.stringify(step));
  } catch {
    // Without storage the edit stands; the version history still brings it back.
  }
}

export function tiledLineEditUndo(pageId: string): TiledLineEditUndoStep | null {
  try {
    const raw = sessionStorage.getItem(undoKey(pageId));
    const step = raw ? (JSON.parse(raw) as Partial<TiledLineEditUndoStep>) : null;
    return step && Number.isInteger(step.revision) && Number.isInteger(step.contentVersion)
      ? (step as TiledLineEditUndoStep)
      : null;
  } catch {
    return null;
  }
}

export function forgetTiledLineEditUndo(pageId: string): void {
  try {
    sessionStorage.removeItem(undoKey(pageId));
  } catch {
    // Nothing kept, nothing to forget.
  }
}

const frontKey = (pageId: string) => `mrai.tiled-line-edit-front.${pageId}`;

/** The reload that shows the edit restores the canvas: this page's window is
 * the one the person was working in, whichever one the canvas had saved on top. */
export function keepTiledLineEditWindowInFront(pageId: string): void {
  try {
    sessionStorage.setItem(frontKey(pageId), "1");
  } catch {
    // The window just opens where the canvas had it.
  }
}

export function takeTiledLineEditWindowInFront(pageId: string): boolean {
  try {
    const kept = sessionStorage.getItem(frontKey(pageId)) !== null;
    sessionStorage.removeItem(frontKey(pageId));
    return kept;
  } catch {
    return false;
  }
}





export interface TiledLineEditFailureKept {
  sheetId: string;
  axis: "row" | "col";
  at: number;
  delta: number;
  message: string;
}

const failureKey = (pageId: string) => `mrai.tiled-line-edit-failure.${pageId}`;

export function keepTiledLineEditFailure(pageId: string, failure: TiledLineEditFailureKept): void {
  try {
    sessionStorage.setItem(failureKey(pageId), JSON.stringify(failure));
  } catch {
    // Without storage the reload shows the page as the server holds it.
  }
}

export function takeTiledLineEditFailure(pageId: string): TiledLineEditFailureKept | null {
  try {
    const raw = sessionStorage.getItem(failureKey(pageId));
    sessionStorage.removeItem(failureKey(pageId));
    const kept = raw ? (JSON.parse(raw) as Partial<TiledLineEditFailureKept>) : null;
    return kept
      && typeof kept.sheetId === "string"
      && (kept.axis === "row" || kept.axis === "col")
      && Number.isInteger(kept.at)
      && Number.isInteger(kept.delta)
      && typeof kept.message === "string"
      ? (kept as TiledLineEditFailureKept)
      : null;
  } catch {
    return null;
  }
}

/**
 * Cells typed into a line edit the window showed before the server made it
 * (keyed as the lines stood with the edit shown), taken back to where those
 * lines stand without it: the server refused the edit, and the window shows
 * the lines as they were. A cell typed into a line the edit inserted has no
 * line to go back to: it goes to `unplaced` (keyed as typed), handed back to
 * the person, never dropped; a formula keeps naming the cells it named, as
 * the edit's undo rewrites every other cell (a reference into an inserted
 * line reads #REF!).
 */
export function heldCellsBeforeLineEdit<C extends StructuralCell>(
  typed: ReadonlyMap<string, C | undefined>,
  shown: SheetLineEdit,
  sheetName?: string,
  unplaced?: Map<string, C | undefined>,
): Map<string, C | undefined> {
  return heldCellsAfterLineEdit(typed, { axis: shown.axis, at: shown.at, count: shown.count, op: shown.op === "insert" ? "delete" : "insert" }, sheetName, unplaced);
}

/**
 * Cells typed while the server made line edits the window did not show
 * first (keyed as the lines stood before them; its own, or another
 * member's), where their lines are after them, in order: the page read after
 * the edits holds the lines moved. A cell of a deleted line has no line left:
 * it goes to `unplaced` (keyed as typed); a formula names the cells it named,
 * as the edits rewrite every stored one.
 */
export function heldCellsAfterLineEdit<C extends StructuralCell>(
  typed: ReadonlyMap<string, C | undefined>,
  edits: SheetLineEdit | SheetServerMove | readonly (SheetLineEdit | SheetServerMove)[],
  sheetName?: string,
  unplaced?: Map<string, C | undefined>,
  /** The sheet the cells are on, and every sheet's name: a move that names
   * another sheet (`sheetId`) moves none of these cells, but a formula
   * referring to that sheet follows its lines (Excel rewrites every
   * reference whose target is the edited sheet). Without it, every edit is
   * of the cells' own sheet. */
  sheets?: { sheetId: string; nameOf: (sheetId: string) => string | undefined },
): Map<string, C | undefined> {
  const lines: (SheetLineEdit | SheetServerMove | (SheetLineEdit & { sheetId: string }))[] =
    (Array.isArray(edits) ? edits : [edits as SheetLineEdit])
      .map((edit) => ("kind" in edit ? edit : {
        axis: edit.axis, op: edit.op, at: edit.at, count: edit.count,
        ...(typeof (edit as { sheetId?: unknown }).sheetId === "string" ? { sheetId: (edit as { sheetId: string }).sheetId } : {}),
      }));
  const out = new Map<string, C | undefined>();
  for (const [key, cell] of typed) {
    let at: string | null = key;
    let moved = cell;
    for (const line of lines) {
      if (at === null) break;
      const elsewhere = sheets && "sheetId" in line && line.sheetId !== "" && line.sheetId !== sheets.sheetId;
      if (elsewhere) {
        // Another sheet's lines: a formula naming that sheet follows them; a
        // sort there moves no reference (Excel's sort rewrites none).
        // A shift there (a table's column deleted): a formula naming that
        // sheet follows the cells it moved, as one on it does.
        const name = sheets.nameOf(line.sheetId);
        if (name && moved !== undefined) {
          if (!("kind" in line)) moved = remapOtherSheetCellThroughLineEdit(moved, line, name);
          else if (line.kind === "shift") moved = remapCellThroughCellShift(moved, line, name, true);
        }
        continue;
      }
      if ("kind" in line) {
        // A version restored: what was typed over the cells it replaced is
        // handed back. A sort: the cell goes with its record.
        // Cells shifted along some rows (a table's column deleted): the cell
        // goes with its column; one in the deleted column is handed back.
        if (line.kind === "shift") {
          at = keyThroughCellShift(line, at);
          if (at === null) break;
          if (moved !== undefined) moved = remapCellThroughCellShift(moved, line, sheetName, false);
          continue;
        }
        const sorted: { key: string; rows: number } | null = line.kind === "sort" ? rowOfSortedRecord(line, at) : null;
        if (sorted === null) {
          at = null;
          break;
        }
        if (sorted.rows && moved !== undefined) moved = relocateSortedCell(moved as unknown as SortableCell, sorted.rows, 0) as unknown as C;
        at = sorted.key;
        continue;
      }
      at = mapCellKeyThroughLineEdit(at, line);
      if (at === null) break;
      if (moved !== undefined) moved = remapCellEntryThroughLineEdit(moved, line, sheetName);
    }
    if (at === null) {
      if (cell !== undefined) unplaced?.set(key, cell);
      continue;
    }
    out.set(at, moved);
  }
  return out;
}

/** The server line edits a refused save or a changes poll names: this
 * window's cells typed at positions from before them move as they moved
 * the lines (`workbook_lines_moved`). */
export interface ServerLineMove {
  revision: number;
  sheet: string;
  axis: "row" | "col";
  at: number;
  delta: number;
}

/** Another member's sort of rows `r1..` of columns `c1..c2`, as the server
 * saved it (`row_sort`): row `r1 + i` took row `order[i]`'s cells. A cell
 * typed in the range from before it goes with its record; `order` null
 * (past what the server lists) hands such a cell back. */
export interface ServerRowSort {
  revision: number;
  kind: "sort";
  sheet: string;
  r1: number;
  c1: number;
  c2: number;
  /** The sorted rows' count. */
  rows: number;
  order: number[] | null;
}

/** A version restored over the workbook (every sheet): what was typed from
 * before it is handed back, not written over the restored cells. */
export interface ServerRestore {
  revision: number;
  kind: "restore";
  sheet: "";
}

/** Another member's shift of the cells of rows `r1..r2` along them, the
 * rest of the sheet staying (a table's column deleted through the databases
 * API, Excel's Delete Table Columns, or that put back): `delta` < 0, columns
 * `at..at-delta-1` deleted from those rows and the cells of `at-delta..c2`
 * moved left; > 0, `delta` columns inserted at `at` and the cells of
 * `at..c2-delta` moved right (`note_cell_shift`). */
export interface ServerCellShift {
  revision: number;
  kind: "shift";
  sheet: string;
  r1: number;
  r2: number;
  at: number;
  c2: number;
  delta: number;
}

export type ServerMove = ServerLineMove | ServerRowSort | ServerRestore | ServerCellShift;

export const isServerLineMove = (move: ServerMove): move is ServerLineMove => !("kind" in move);

function validOrder(order: unknown, r1: number): order is number[] {
  if (!Array.isArray(order) || order.length === 0) return false;
  const seen = new Uint8Array(order.length);
  for (const source of order) {
    const offset = (source as number) - r1;
    if (!Number.isSafeInteger(source) || offset < 0 || offset >= order.length || seen[offset]) return false;
    seen[offset] = 1;
  }
  return true;
}

export function serverLineMovesOf(value: unknown): ServerMove[] {
  if (!Array.isArray(value)) return [];
  const out: ServerMove[] = [];
  for (const entry of value) {
    if (!entry || typeof entry !== "object") continue;
    const move = entry as Record<string, unknown>;
    if (!Number.isSafeInteger(move.revision)) continue;
    const revision = move.revision as number;
    if (move.kind === "restore") {
      out.push({ revision, kind: "restore", sheet: "" });
    } else if (move.kind === "shift") {
      const [r1, r2, at, c2, delta] = [move.r1, move.r2, move.at, move.c2, move.delta];
      if (typeof move.sheet !== "string" || !move.sheet || ![r1, r2, at, c2].every((n) => Number.isSafeInteger(n) && (n as number) >= 0) ||
        !Number.isSafeInteger(delta) || delta === 0 || (r2 as number) < (r1 as number) || (c2 as number) < (at as number)) continue;
      out.push({ revision, kind: "shift", sheet: move.sheet, r1: r1 as number, r2: r2 as number, at: at as number, c2: c2 as number, delta: delta as number });
    } else if (move.kind === "sort") {
      if (typeof move.sheet !== "string" || !move.sheet || ![move.r1, move.c1, move.c2].every((n) => Number.isSafeInteger(n) && (n as number) >= 0)) continue;
      const r1 = move.r1 as number;
      const order = validOrder(move.order, r1) ? (move.order as number[]) : null;
      const rows = order?.length ?? (Number.isSafeInteger(move.rows) && (move.rows as number) > 0 ? (move.rows as number) : null);
      if (rows === null) continue;
      out.push({ revision, kind: "sort", sheet: move.sheet, r1, c1: move.c1 as number, c2: move.c2 as number, rows, order });
    } else if (move.kind === undefined && typeof move.sheet === "string" && move.sheet.length > 0 &&
      (move.axis === "row" || move.axis === "col") && Number.isSafeInteger(move.at) && (move.at as number) >= 0 &&
      Number.isSafeInteger(move.delta) && move.delta !== 0) {
      out.push({ revision, sheet: move.sheet, axis: move.axis, at: move.at as number, delta: move.delta as number });
    }
  }
  return out.sort((a, b) => a.revision - b.revision);
}

/** The line edits, sorts and restores the server took after `revision` (anyone's). */
export async function serverLineMovesSince(pageId: string, revision: number): Promise<ServerMove[]> {
  const answer = await apiGet<{ line_edits?: unknown }>(
    `/api/v1/pages/${encodeURIComponent(pageId)}/workbook-tiles/changes?since=${Math.max(0, Math.floor(revision))}`,
  );
  return serverLineMovesOf(answer.line_edits);
}

/** A server sort or restore as the window follows it (`SheetServerMove`). */
export type SheetServerMove =
  | { kind: "sort"; id: string; sheetId: string; r1: number; c1: number; c2: number; rows: number; order: readonly number[] | null }
  | { kind: "restore"; id: string; sheetId: "" }
  | { kind: "shift"; id: string; sheetId: string; r1: number; r2: number; at: number; c2: number; delta: number };

/** What the window follows of the server's moves: lines, sorts, restores. */
export type FollowedServerMove = (SheetLineEdit & { id: string; sheetId: string }) | SheetServerMove;

export const isFollowedLineEdit = (move: FollowedServerMove): move is SheetLineEdit & { id: string; sheetId: string } => !("kind" in move);

/** One server move as the window follows it. */
export function sheetLineEditOfServerMove(move: ServerLineMove): SheetLineEdit & { id: string; sheetId: string };
export function sheetLineEditOfServerMove(move: ServerMove): FollowedServerMove;
export function sheetLineEditOfServerMove(move: ServerMove): FollowedServerMove {
  const id = `server-${move.revision}`;
  if ("kind" in move) {
    if (move.kind === "shift") {
      return { kind: "shift", id, sheetId: move.sheet, r1: move.r1, r2: move.r2, at: move.at, c2: move.c2, delta: move.delta };
    }
    return move.kind === "sort"
      ? { kind: "sort", id, sheetId: move.sheet, r1: move.r1, c1: move.c1, c2: move.c2, rows: move.rows, order: move.order }
      : { kind: "restore", id, sheetId: "" };
  }
  return {
    id, sheetId: move.sheet, axis: move.axis,
    op: move.delta > 0 ? "insert" : "delete", at: move.at, count: Math.abs(move.delta),
  };
}

/** Where each source row of a sort went (`order`'s inverse), once per order. */
const sortDestinations = new WeakMap<readonly number[], Int32Array>();

/** Where the cell at `key` is after `sort`, and the rows it moved by; null
 * when the sort cannot say (its order not listed): the cell is handed back. */
function rowOfSortedRecord(
  sort: Extract<SheetServerMove, { kind: "sort" }>,
  key: string | null,
): { key: string; rows: number } | null {
  if (key === null) return null;
  const [row, col] = key.split(":").map(Number);
  if (!(col >= sort.c1 && col <= sort.c2 && row >= sort.r1 && row < sort.r1 + sort.rows)) return { key, rows: 0 };
  if (!sort.order || sort.order.length !== sort.rows) return null;
  let destinations = sortDestinations.get(sort.order);
  if (!destinations) {
    destinations = new Int32Array(sort.rows);
    sort.order.forEach((source, offset) => { destinations![source - sort.r1] = sort.r1 + offset; });
    sortDestinations.set(sort.order, destinations);
  }
  const to = destinations[row - sort.r1];
  return { key: `${to}:${col}`, rows: to - row };
}

/**
 * A formula typed before `shift` (a table's column deleted through the API:
 * the cells right of it in the table's rows moved left), rewritten as the
 * server rewrote every stored one (`cell_shift_formulas`, the same
 * `adjustFormulaForCellShift`): a reference to a moved cell follows it, one
 * to a deleted cell reads #REF!, a range only partly across them stays (Excel:
 * deleting column C makes =SUM(B2,C2,D2) read =SUM(B2,#REF!,C2); Microsoft
 * Support, "How to correct a #REF! error"). The shift put back (`delta` > 0,
 * a refused part) moves them right again, as Insert Cells does. `elsewhere`:
 * the formula lives on another sheet, so only references naming `sheetName`
 * move. One it cannot read stays as typed.
 */
function remapCellThroughCellShift<C extends StructuralCell>(
  cell: C,
  shift: Extract<SheetServerMove, { kind: "shift" }>,
  sheetName: string | undefined,
  elsewhere: boolean,
): C {
  if (typeof cell.formula !== "string" || !cell.formula) return cell;
  const lines = Math.abs(shift.delta);
  const result = adjustFormulaForCellShift(cell.formula, {
    range: { r1: shift.r1, c1: shift.at, r2: shift.r2, c2: shift.at + lines - 1 },
    direction: shift.delta < 0 ? "left" : "right",
    sheetName,
    qualifiedOnly: elsewhere,
  });
  // The entry text is the formula's (a formula cell's value is its text, as
  // rewriteFormula keeps it): left as typed, the save wrote the rewritten
  // formula while the window showed and computed the old one.
  return result.supported && result.formula !== cell.formula ? { ...cell, formula: result.formula, value: result.formula } : cell;
}

/** Where the cell at `key` is after `shift`; null when its column was
 * deleted from its row (handed back). Outside the shifted rows and columns
 * it stays. */
export function keyThroughCellShift(shift: Extract<SheetServerMove, { kind: "shift" }>, key: string): string | null {
  const [row, col] = key.split(":").map(Number);
  if (!(row >= shift.r1 && row <= shift.r2 && col >= shift.at && col <= shift.c2)) return key;
  if (shift.delta < 0) {
    const gone = -shift.delta;
    return col < shift.at + gone ? null : `${row}:${col - gone}`;
  }
  return col > shift.c2 - shift.delta ? null : `${row}:${col + shift.delta}`;
}

/** Where the cell at `row`/`col` stands after another member's `sort`: a
 * cell of the sorted range goes with its record (the active cell, the
 * selection's anchor and an open entry follow it, as a typed cell does);
 * one outside it stays. Unchanged when the sort's order is not listed. A
 * shift of cells along their rows: the cell goes with its column (one whose
 * column was deleted stays where it was). */
export function cellThroughServerSort(
  sort: Extract<SheetServerMove, { kind: "sort" | "shift" }>,
  cell: { row: number; col: number },
): { row: number; col: number } {
  if (sort.kind === "shift") {
    const shifted = keyThroughCellShift(sort, `${cell.row}:${cell.col}`);
    if (shifted === null) return cell;
    const [row, col] = shifted.split(":").map(Number);
    return { row, col };
  }
  const moved = rowOfSortedRecord(sort, `${cell.row}:${cell.col}`);
  if (!moved || moved.rows === 0) return cell;
  return { row: cell.row + moved.rows, col: cell.col };
}








export interface TiledLineEditTypingKept {
  sheetId: string;
  cells: Array<[string, Record<string, unknown> | null]>;
  /** The tiles' revision the keys name the lines at: a line edit the server
   * took after it (another member's, before the reload read the page) moves
   * them on the way back in. */
  revision?: number;
}

const typingKey = (pageId: string) => `mrai.tiled-line-edit-typing.${pageId}`;

/** False when the tab cannot keep it (the caller keeps it another way). */
export function keepTiledLineEditTyping(pageId: string, kept: readonly TiledLineEditTypingKept[]): boolean {
  try {
    const before = takeTiledLineEditTyping(pageId) ?? [];
    const all = [...before, ...kept].filter((entry) => entry.cells.length > 0);
    if (all.length === 0) return true;
    sessionStorage.setItem(typingKey(pageId), JSON.stringify(all));
    return sessionStorage.getItem(typingKey(pageId)) !== null;
  } catch {
    return false;
  }
}

/** Taken once: entered by the window, it is the page's as any typing is. */
export function takeTiledLineEditTyping(pageId: string): TiledLineEditTypingKept[] | null {
  try {
    const raw = sessionStorage.getItem(typingKey(pageId));
    sessionStorage.removeItem(typingKey(pageId));
    const kept = raw ? (JSON.parse(raw) as unknown) : null;
    if (!Array.isArray(kept)) return null;
    const valid = kept.filter((entry): entry is TiledLineEditTypingKept =>
      Boolean(entry) && typeof entry.sheetId === "string" && Array.isArray(entry.cells) &&
      (entry.revision === undefined || Number.isSafeInteger(entry.revision)) &&
      entry.cells.every((pair: unknown) => Array.isArray(pair) && typeof pair[0] === "string" && /^\d+:\d+$/.test(pair[0]) &&
        (pair[1] === null || (typeof pair[1] === "object" && !Array.isArray(pair[1])))));
    return valid.length ? valid : null;
  } catch {
    return null;
  }
}









export function typingAsideContent(
  sheetId: string,
  name: string,
  cells: ReadonlyMap<string, Record<string, unknown> | undefined>,
): { content: Record<string, unknown>; kept: number } {
  const kept: Record<string, Record<string, unknown>> = {};
  let rowCount = 1;
  let columnCount = 1;
  for (const [key, cell] of cells) {
    const [row, col] = key.split(":").map(Number);
    if (!Number.isInteger(row) || !Number.isInteger(col) || row < 0 || col < 0 || cell === undefined) continue;
    kept[key] = cell;
    rowCount = Math.max(rowCount, row + 1);
    columnCount = Math.max(columnCount, col + 1);
  }
  return {
    content: { type: SPREADSHEET_CONTENT_TYPE, sheets: [{ id: sheetId, name, rowCount, columnCount, cells: kept }] },
    kept: Object.keys(kept).length,
  };
}
