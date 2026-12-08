/*!
 * MR Office - https://mroffice.ai
 * Copyright (C) 2026 MRNote. SPDX-License-Identifier: AGPL-3.0-only
 * Licensed under the GNU AGPL v3 with the additional terms in NOTICE.md.
 */
/**
 * A large workbook's body saved somewhere else while a window stands open on
 * it (a table's column renamed or formatted through the API: the table's
 * definition, its header cells and the column's format are the body's).
 *
 * The window polls its tiles (`workbook-tiles/changes`), and that answer
 * carries the body's version. Past the version the window read, with nothing
 * of the window's own unsaved, the window reads the body again where it
 * stands -- as it does after a line edit the server made. With something
 * unsaved it does not: its save is refused over the newer body and the save
 * conflict is shown, as before.
 *
 * Seen twice before it is acted on: the window's own body save moves the
 * version on the server a moment before the window hears of it, and a poll
 * answered in between reads as "behind" once.
 */

export interface TiledBodyFollowState {
  /** The body's version by the last poll (null: not said). */
  serverVersion: number | null;
  /** The version of the body the window holds (null: not loaded). */
  windowVersion: number | null;
  /** Nothing of the window's is unsaved or on its way. */
  clean: boolean;
  /** The window is already reading the page again, or about to. */
  busy: boolean;
}

export type TiledBodyFollowDue = "none" | "again" | "follow";

/** How often the window compares the polled version with its own. */
export const TILED_BODY_FOLLOW_CHECK_MS = 2_500;
/** How long a newer body must have been seen before it is read. */
export const TILED_BODY_FOLLOW_SETTLE_MS = 1_200;
/** A read that did not bring the newer body is not asked for again sooner. */
export const TILED_BODY_FOLLOW_RETRY_MS = 30_000;

export function tiledBodyIsBehind(state: Pick<TiledBodyFollowState, "serverVersion" | "windowVersion">): boolean {
  return state.serverVersion !== null && state.windowVersion !== null &&
    Number.isSafeInteger(state.serverVersion) && Number.isSafeInteger(state.windowVersion) &&
    state.serverVersion > state.windowVersion;
}

export class TiledBodyFollow {
  /** The newer version first seen, and when. */
  private seen: { version: number; at: number } | null = null;
  /** The version last read for, and when: one read each, then at intervals. */
  private asked: { version: number; at: number } | null = null;

  /**
   * `follow`: read the body again now. `again`: a newer body was seen for
   * the first time; ask once more after `TILED_BODY_FOLLOW_SETTLE_MS`.
   */
  due(state: TiledBodyFollowState, now: number): TiledBodyFollowDue {
    if (!tiledBodyIsBehind(state)) {
      this.seen = null;
      return "none";
    }
    const version = state.serverVersion as number;
    if (state.busy || !state.clean) {
      // Not while the window holds something of its own: seen anew after.
      this.seen = null;
      return "none";
    }
    if (!this.seen || this.seen.version !== version) {
      this.seen = { version, at: now };
      return "again";
    }
    if (now - this.seen.at < TILED_BODY_FOLLOW_SETTLE_MS) return "none";
    if (this.asked && this.asked.version === version && now - this.asked.at < TILED_BODY_FOLLOW_RETRY_MS) return "none";
    this.asked = { version, at: now };
    return "follow";
  }
}

/** What of a sheet says where its cells are: its place in the workbook, its
 * size, and where each of its tables stands with how many columns. */
export interface TiledBodyReadSheetShape {
  id: string;
  rowCount: number;
  columnCount: number;
  dataTables?: ReadonlyArray<{
    id: string;
    range: { r1: number; c1: number; r2: number; c2: number };
    columns?: ReadonlyArray<unknown>;
  }>;
}

const tableShapes = (sheet: TiledBodyReadSheetShape) =>
  new Map((sheet.dataTables ?? []).map((table) => [
    table.id,
    `${table.range.r1}:${table.range.c1}:${table.range.r2}:${table.range.c2}:${table.columns?.length ?? -1}`,
  ] as const));

/**
 * The body read again moved no cell: the same sheets in the same order, each
 * the same size, every table where it stood with as many columns (a column
 * renamed, or its number format changed, through the API or a database view).
 *
 * The window's Undo steps name cells by where they are. Across such a read
 * they stay, and each is taken back over what the read brought as over a
 * co-author's edit (own-history: only the step's own change is reversed, a
 * step the read wrote over is refused with its notice) -- as Excel keeps a
 * person's Undo while co-authors edit. A read that added, removed or moved a
 * table's column, a row or a sheet does not keep them: a step would name the
 * cells as they were (as after a line edit, takeServerLineMove). The very
 * same list is a read that has not reached the window: not known, not kept.
 */
export function tiledBodyReadKeepsPlaces(
  before: ReadonlyArray<TiledBodyReadSheetShape>,
  after: ReadonlyArray<TiledBodyReadSheetShape>,
): boolean {
  if (before === after || before.length !== after.length) return false;
  return before.every((sheet, index) => {
    const read = after[index];
    if (!read || read.id !== sheet.id || read.rowCount !== sheet.rowCount || read.columnCount !== sheet.columnCount) return false;
    const was = tableShapes(sheet);
    const now = tableShapes(read);
    return was.size === now.size && [...was].every(([id, shape]) => now.get(id) === shape);
  });
}










export function tiledBodyMovedUnderTiles(
  shown: ReadonlyArray<TiledBodyReadSheetShape>,
  brought: ReadonlyArray<TiledBodyReadSheetShape>,
): boolean {
  if (shown === brought || shown.length === 0) return false;
  return !tiledBodyReadKeepsPlaces(shown, brought);
}

/**
 * The server is ahead of what the window holds and the window has not
 * followed it yet: a line edit a poll or a refused save named, a body saved
 * past the window's version, or a body that moved cells under the tiles
 * (`tiledBodyMovedUnderTiles`). A whole-workbook commit made now (the format
 * upgrade made at open) would write the window's old table definition and
 * header over the server's, and drop its row ids: it waits for the follow.
 */
export function tiledFollowOutstanding(state: {
  linesMoved: boolean;
  serverVersion: number | null;
  windowVersion: number | null;
  bodyMovedUnderTiles: boolean;
}): boolean {
  return state.linesMoved || state.bodyMovedUnderTiles ||
    tiledBodyIsBehind({ serverVersion: state.serverVersion, windowVersion: state.windowVersion });
}
