/*!
 * MR Office - https://mroffice.ai
 * Copyright (C) 2026 MRNote. SPDX-License-Identifier: AGPL-3.0-only
 * Licensed under the GNU AGPL v3 with the additional terms in NOTICE.md.
 */
import { editsStayInsideTextblocks } from "./textblockOnlyEdits";
import { mergedRanges, touchedRanges } from "./touchedTextblocks";
import { HOLDS_TABLE } from "../../../../lib/editor/sheet-facts";
import type { Node as ProseMirrorNode } from "@tiptap/pm/model";
import { Plugin, PluginKey, type Transaction } from "@tiptap/pm/state";
import { TableMap } from "@tiptap/pm/tables";
import { Decoration, DecorationSet } from "@tiptap/pm/view";

import {
  CELL_MARGIN_SIDES,
  normalizeCellMargins,
  tableDefaultCellMargins,
  tableInheritedCellMargins,
  type CellMargins,
} from "./tableCellStyle";

/**
 * A cell decoration spec key: the CSS properties the decoration sets on the
 * cell, which the cell's node view must not overwrite with the schema's
 * own value of the same property.
 */
export const TABLE_CELL_DECORATION_STYLE_PROPERTIES = "cellStyleProperties";

function stableCellMarginsJson(margins: CellMargins): string {
  const ordered: Partial<
    Record<(typeof CELL_MARGIN_SIDES)[number], number>
  > = {};
  for (const side of CELL_MARGIN_SIDES) {
    const value = margins[side];
    if (value !== undefined) ordered[side] = value;
  }
  return JSON.stringify(ordered);
}

export function readTableCellMarginsFromElement(element: {
  getAttribute(name: string): string | null;
}): CellMargins | null {
  const serialized = element.getAttribute("data-table-cell-margins");
  if (!serialized) return null;
  try {
    return normalizeCellMargins(JSON.parse(serialized));
  } catch {
    return null;
  }
}

export function tableCellMarginsAttributes(
  value: unknown,
): Record<string, string> {
  const margins = normalizeCellMargins(value);
  return margins
    ? { "data-table-cell-margins": stableCellMarginsJson(margins) }
    : {};
}

/**
 * Word's row rule for vertical cell margins: a row's cells all take the
 * largest top margin and the largest bottom margin any of its cells has
 * (direct `w:tcMar`, else the table's default). Keyed by the cell's offset
 * in the table; only rows whose cells disagree are listed.
 */
function wordRowVerticalMargins(
  table: ProseMirrorNode,
  tableMargins: CellMargins | null,
): Map<number, { top?: number; bottom?: number }> {
  const result = new Map<number, { top?: number; bottom?: number }>();
  let offset = 0;
  table.forEach((row) => {
    rowVerticalMarginsInto(row, offset + 1, tableMargins, result);
    offset += row.nodeSize;
  });
  return result;
}

/** `wordRowVerticalMargins` of one row, whose cells start at `rowStart` in
 * the table, into `result`. */
function rowVerticalMarginsInto(
  row: ProseMirrorNode,
  rowStart: number,
  tableMargins: CellMargins | null,
  result: Map<number, { top?: number; bottom?: number }>,
): void {
  const cells: Array<{ offset: number; top?: number; bottom?: number }> = [];
  row.forEach((cell, cellOffset) => {
    const direct = normalizeCellMargins(cell.attrs.cellMargin);
    cells.push({
      offset: rowStart + cellOffset,
      top: direct?.top ?? tableMargins?.top,
      bottom: direct?.bottom ?? tableMargins?.bottom,
    });
  });
  const maxOf = (side: "top" | "bottom"): number | undefined => {
    const values = cells.map((cell) => cell[side]).filter((value): value is number => value !== undefined);
    if (values.length === 0) return undefined;
    const max = Math.max(...values);
    return max > 0 && cells.some((cell) => cell[side] !== max) ? max : undefined;
  };
  const top = maxOf("top");
  const bottom = maxOf("bottom");
  if (top !== undefined || bottom !== undefined) {
    for (const cell of cells) {
      result.set(cell.offset, {
        ...(top !== undefined ? { top } : {}),
        ...(bottom !== undefined ? { bottom } : {}),
      });
    }
  }
}









export const WORD_NORMAL_TABLE_CELL_MARGINS: CellMargins = Object.freeze({
  top: 0,
  right: 7.2,
  bottom: 0,
  left: 7.2,
});

function isDocxSourceTable(node: ProseMirrorNode): boolean {
  const source: unknown = node.attrs.source;
  return Boolean(source) && typeof source === "object" && !Array.isArray(source)
    && typeof (source as Record<string, unknown>).adapter === "string";
}

/**
 * The margins a table's cells take where neither they nor the table state one.
 * An imported table: the file's (its `tableCellMargin` over the margins its
 * style chain or Word's default gives it, the importer's `inheritedCellMargin`),
 * unchanged, and so a table nested in an imported one. A table made in the
 * editor: Word's Normal Table margins under its own.
 */
export function documentTableCellMargins(
  node: ProseMirrorNode,
  insideImportedTable: boolean,
): CellMargins | null {
  const margins = tableDefaultCellMargins(node.attrs);
  if (insideImportedTable || isDocxSourceTable(node)) return margins;
  return { ...WORD_NORMAL_TABLE_CELL_MARGINS, ...(margins ?? {}) };
}

/**
 * The margins the table at `pos` gives cells where it states none, as Table
 * Options shows them: an imported table's (and one nested in it) as the file
 * gives them; Word's Normal Table margins for a table made in the editor.
 */
export function documentTableInheritedCellMargins(
  doc: ProseMirrorNode,
  pos: number,
): CellMargins | null {
  const table = doc.nodeAt(pos);
  if (!table || table.type.name !== "table") return null;
  const inherited = tableInheritedCellMargins(table.attrs);
  if (isDocxSourceTable(table)) return inherited;
  const $pos = doc.resolve(pos);
  for (let depth = $pos.depth; depth > 0; depth -= 1) {
    const ancestor = $pos.node(depth);
    if (ancestor.type.name === "table" && isDocxSourceTable(ancestor)) return inherited;
  }
  return WORD_NORMAL_TABLE_CELL_MARGINS;
}

/** One table's own decorations, as positions from the table's start with the
 * very attrs and spec objects they were made with. */
type CellMarginItem = readonly [
  from: number,
  to: number,
  attrs: Record<string, string>,
  spec: Record<string, unknown> | undefined,
];


















const cellMarginMemo = new WeakMap<
  ProseMirrorNode,
  { readonly insideImportedTable: boolean; readonly items: readonly CellMarginItem[] }
>();

function cellMarginMemoOff(): boolean {
  return (
    typeof window !== "undefined" &&
    (window as Window & { __docsCellMarginMemoOff?: boolean }).__docsCellMarginMemoOff === true
  );
}









function cellPaddingSharedOff(): boolean {
  return (
    typeof window !== "undefined" &&
    (window as Window & { __docsCellPaddingSharedOff?: boolean }).__docsCellPaddingSharedOff === true
  );
}

type CellPaddingParts = { readonly attrs: Record<string, string>; readonly spec: Record<string, unknown> };
const cellPaddingParts = new Map<string, CellPaddingParts>();

/** The attrs and spec of a cell decoration setting `style` (shared per style). */
function cellPaddingDecorationParts(style: string): CellPaddingParts {
  const make = (): CellPaddingParts => ({
    attrs: { style },
    // The padding this decoration sets over the cell's own: the cell view
    // leaves these to it when it syncs the cell's schema styles, or a row
    // selection wrote the cell's own top margin back over the row's and the
    // text jumped (WUA 257).
    spec: {
      [TABLE_CELL_DECORATION_STYLE_PROPERTIES]: style
        .split(";")
        .map((declaration) => declaration.split(":")[0]!.trim())
        .filter(Boolean),
    },
  });
  if (cellPaddingSharedOff()) return make();
  let parts = cellPaddingParts.get(style);
  if (!parts) {
    parts = make();
    // A document has a handful of paddings; a bound keeps a pathological one small.
    if (cellPaddingParts.size > 512) cellPaddingParts.clear();
    cellPaddingParts.set(style, parts);
  }
  return parts;
}

/** A walk's visitor that decorates every table it meets (see
 * `tableCellMarginDecorations`), pushing onto `decorations`. */
function cellMarginTableVisitor(decorations: Decoration[]): (node: ProseMirrorNode, pos: number) => boolean {
  const memoOn = !cellMarginMemoOff();
  // Where the imported table being walked ends: a table before that stands in
  // one of its cells and keeps the margins it came with.
  let importedTableEnd = -1;
  // Every table is decorated from its OWN margins, nested tables included:
  // a table inside a cell has its own `w:tblCellMar`, and stopping at the
  // outer table left it without any. Descending is how a nested table is
  // reached; the outer table's padding is applied to its own cells only.
  return (node, pos) => {
    if (node.type.name !== "table") return !node.isTextblock;
    const insideImportedTable = pos < importedTableEnd;
    if (isDocxSourceTable(node)) importedTableEnd = Math.max(importedTableEnd, pos + node.nodeSize);
    const kept = memoOn ? cellMarginMemo.get(node) : undefined;
    if (kept && kept.insideImportedTable === insideImportedTable) {
      for (const [from, to, attrs, spec] of kept.items) {
        decorations.push(Decoration.node(pos + from, pos + to, attrs, spec));
      }
      // On into the cells: a nested table is decorated as a table of its own.
      return true;
    }
    const items: CellMarginItem[] = [];
    const remember = () => {
      if (memoOn) cellMarginMemo.set(node, { insideImportedTable, items });
    };
    const add = (
      from: number,
      to: number,
      attrs: Record<string, string>,
      spec?: Record<string, unknown>,
    ) => {
      items.push([from - pos, to - pos, attrs, spec]);
      decorations.push(Decoration.node(from, to, attrs, spec));
    };
    const tableMargins = documentTableCellMargins(node, insideImportedTable);
    if (memoOn && cellMarginRowMemoOn() && node.childCount > LONG_TABLE_ROWS) {
      let map: TableMap | null = null;
      try {
        map = TableMap.get(node);
      } catch {
        map = null;
      }
      if (map && !map.problems?.length) {
        // The table's own margins are its attr; inherited ones are only padding.
        const own = normalizeCellMargins(node.attrs.tableCellMargin);
        if (own) add(pos, pos + node.nodeSize, tableCellMarginsAttributes(own));
        decorateLongTableRows(node, pos, tableMargins, null, add);
        remember();
        return true;
      }
    }
    const rowMargins = wordRowVerticalMargins(node, tableMargins);
    if (!tableMargins && rowMargins.size === 0) {
      remember();
      return true;
    }

    // The table's own margins are its attr; inherited ones are only padding.
    const ownMargins = normalizeCellMargins(node.attrs.tableCellMargin);
    if (ownMargins) {
      add(pos, pos + node.nodeSize, tableCellMarginsAttributes(ownMargins));
    }

    let map: TableMap;
    try {
      map = TableMap.get(node);
    } catch {
      remember();
      return true;
    }
    for (const offset of new Set(map.map)) {
      const cell = node.nodeAt(offset);
      if (
        !cell ||
        (cell.type.name !== "tableCell" && cell.type.name !== "tableHeader")
      ) {
        continue;
      }
      const inheritedStyle = cellInheritedPadding(cell, tableMargins, rowMargins.get(offset));
      if (!inheritedStyle) continue;
      const cellPos = pos + 1 + offset;
      const shared = cellPaddingDecorationParts(inheritedStyle);
      add(cellPos, cellPos + cell.nodeSize, shared.attrs, shared.spec);
    }
    remember();
    return true;
  };
}

/** The padding a cell takes from its table's margins and its row's (Word lays
 * every cell of a row out with the row's largest top and bottom margin), as a
 * style; "" when it states its own. */
function cellInheritedPadding(
  cell: ProseMirrorNode,
  tableMargins: CellMargins | null,
  row: { top?: number; bottom?: number } | undefined,
): string {
  const direct = normalizeCellMargins(cell.attrs.cellMargin);
  return CELL_MARGIN_SIDES.flatMap((side) => {
    // Word lays every cell of a row out with the row's largest top and
    // bottom margin (b-table probe: one cell's 0.2in top margin moves
    // the text of the whole row down).
    const rowValue = side === "top" ? row?.top : side === "bottom" ? row?.bottom : undefined;
    const own = direct?.[side] ?? tableMargins?.[side];
    if (rowValue !== undefined && (own === undefined || own < rowValue)) {
      return [`padding-${side}:${rowValue}px`];
    }
    if (direct?.[side] !== undefined) return [];
    const value = tableMargins?.[side];
    return value === undefined ? [] : [`padding-${side}:${value}px`];
  }).join(";");
}

/** More rows than a page holds: a table this long is decorated row by row,
 * each row's cells kept by the row node (cellMarginRowMemoOn). */
const LONG_TABLE_ROWS = 64;

/** A long table's rows' cell decorations, relative to the row's start, by the
 * row node, with the table margins they were drawn from. */
const cellMarginRowMemo = new WeakMap<ProseMirrorNode, { key: string; items: readonly CellMarginItem[] }>();







function cellMarginRowMemoOn(): boolean {
  return (
    typeof window === "undefined" ||
    (window as Window & { __docsCellMarginRowMemoOff?: boolean }).__docsCellMarginRowMemoOff !== true
  );
}

/** The cells of a long table's rows (all, or those of `rows`), each row's
 * decorations kept by its row node with the table margins they came from. */
function decorateLongTableRows(
  table: ProseMirrorNode,
  pos: number,
  tableMargins: CellMargins | null,
  rows: ReadonlySet<number> | null,
  add: (from: number, to: number, attrs: Record<string, string>, spec?: Record<string, unknown>) => void,
): void {
  const key = JSON.stringify(tableMargins);
  table.forEach((rowNode, rowOffset, index) => {
    if (rows && !rows.has(index)) return;
    const rowPos = pos + 1 + rowOffset;
    let keptRow = cellMarginRowMemo.get(rowNode);
    if (!keptRow || keptRow.key !== key) {
      const margins = new Map<number, { top?: number; bottom?: number }>();
      rowVerticalMarginsInto(rowNode, 1, tableMargins, margins);
      const rowItems: CellMarginItem[] = [];
      rowNode.forEach((cell, cellOffset) => {
        if (cell.type.name !== "tableCell" && cell.type.name !== "tableHeader") return;
        const style = cellInheritedPadding(cell, tableMargins, margins.get(1 + cellOffset));
        if (!style) return;
        const shared = cellPaddingDecorationParts(style);
        rowItems.push([1 + cellOffset, 1 + cellOffset + cell.nodeSize, shared.attrs, shared.spec]);
      });
      keptRow = { key, items: rowItems };
      cellMarginRowMemo.set(rowNode, keptRow);
    }
    for (const [from, to, attrs, spec] of keptRow.items) add(rowPos + from, rowPos + to, attrs, spec as Record<string, unknown> | undefined);
  });
}

/** The long top-level table `[from, to)` lies in, and the rows it reaches (one
 * more on each side, the first and last when it reaches the table's edges);
 * null when it is not in such a table, or a reached row holds a table. */
function longTableRowsReached(
  doc: ProseMirrorNode,
  from: number,
  to: number,
): { pos: number; table: ProseMirrorNode; rows: Set<number> } | null {
  const $from = doc.resolve(from);
  let depth = 0;
  for (let at = 1; at <= $from.depth; at += 1) {
    if ($from.node(at).type.name === "table") {
      depth = at;
      break;
    }
  }
  if (depth === 0) return null;
  const table = $from.node(depth);
  const pos = $from.before(depth);
  if (table.childCount <= LONG_TABLE_ROWS || to > pos + table.nodeSize) return null;
  const rows = new Set<number>();
  let rowPos = pos + 1;
  table.forEach((row, _offset, index) => {
    const end = rowPos + row.nodeSize;
    if (from < end && to > rowPos) {
      for (let at = Math.max(0, index - 1); at <= Math.min(table.childCount - 1, index + 1); at += 1) rows.add(at);
    }
    rowPos = end;
  });
  if (from <= pos + 1) rows.add(0);
  if (to >= pos + table.nodeSize - 1) rows.add(table.childCount - 1);
  let nested = false;
  for (const index of rows) {
    table.child(index).descendants((node) => {
      if (node.type.name === "table") nested = true;
      return !nested && !node.isTextblock;
    });
  }
  return nested ? null : { pos, table, rows };
}







function cellMarginRowScopeOn(): boolean {
  return (
    typeof window === "undefined" ||
    (window as Window & { __docsCellMarginRowScopeOff?: boolean }).__docsCellMarginRowScopeOff !== true
  );
}

function tableCellMarginDecorations(doc: ProseMirrorNode): DecorationSet {
  const decorations: Decoration[] = [];
  HOLDS_TABLE.descendants(doc, cellMarginTableVisitor(decorations));
  return decorations.length > 0
    ? DecorationSet.create(doc, decorations)
    : DecorationSet.empty;
}







function cellMarginRangeOn(): boolean {
  return (
    typeof window === "undefined" ||
    (window as Window & { __docsCellMarginRangeOff?: boolean }).__docsCellMarginRangeOff !== true
  );
}

/** `[from, to)` widened to the outermost tables its ends stand in. */
function outermostTableSpan(doc: ProseMirrorNode, from: number, to: number): [number, number] {
  const widen = (at: number, side: -1 | 1): number => {
    const $at = doc.resolve(at);
    for (let depth = 1; depth <= $at.depth; depth += 1) {
      if ($at.node(depth).type.name === "table") return side < 0 ? $at.before(depth) : $at.after(depth);
    }
    return at;
  };
  return [widen(from, -1), widen(to, 1)];
}

/** `current` mapped through `transaction`, the tables its steps reached
 * decorated again; null when the steps reached most of the document (then
 * it is built whole). */
function rescopedCellMarginDecorations(current: DecorationSet, transaction: Transaction): DecorationSet | null {
  const doc = transaction.doc;
  const size = doc.content.size;
  const spans: Array<[number, number]> = [];
  // Long tables reached in some of their rows only, by the table's position.
  const longRows = new Map<number, { table: ProseMirrorNode; rows: Set<number> }>();
  for (const [a, b] of touchedRanges(transaction)) {
    const from = Math.max(0, Math.min(a, size));
    const to = Math.max(0, Math.min(b, size));
    const long = cellMarginRowScopeOn() && cellMarginRowMemoOn() && !cellMarginMemoOff() ? longTableRowsReached(doc, from, to) : null;
    if (!long) {
      spans.push(outermostTableSpan(doc, from, to));
      continue;
    }
    const entry = longRows.get(long.pos);
    if (entry) for (const row of long.rows) entry.rows.add(row);
    else longRows.set(long.pos, { table: long.table, rows: long.rows });
  }
  for (const [pos, { table, rows }] of [...longRows]) {
    // Half its rows or more, or a table not read as a grid: the table whole.
    let grid = true;
    try {
      grid = !TableMap.get(table).problems?.length;
    } catch {
      grid = false;
    }
    if (!grid || rows.size * 2 > table.childCount) {
      spans.push([pos, pos + table.nodeSize]);
      longRows.delete(pos);
    }
  }
  const ranges = mergedRanges(spans);
  for (const pos of [...longRows.keys()]) {
    if (ranges.some(([from, to]) => from <= pos && to > pos)) longRows.delete(pos);
  }
  const rowSpan = (table: ProseMirrorNode, pos: number, rows: ReadonlySet<number>): Array<[number, number]> => {
    const out: Array<[number, number]> = [];
    let rowPos = pos + 1;
    table.forEach((row, _offset, index) => {
      if (rows.has(index)) out.push([rowPos, rowPos + row.nodeSize]);
      rowPos += row.nodeSize;
    });
    return out;
  };
  let reached = ranges.reduce((sum, [from, to]) => sum + (to - from), 0);
  for (const [pos, { table, rows }] of longRows) for (const [from, to] of rowSpan(table, pos, rows)) reached += to - from;
  if (reached * 2 > size) return null;
  let set = current.map(transaction.mapping, doc);
  const stale: Decoration[] = [];
  const fresh: Decoration[] = [];
  for (const [from, to] of ranges) {
    for (const item of set.find(from, to)) if (item.from >= from && item.to <= to) stale.push(item);
    doc.nodesBetween(from, to, cellMarginTableVisitor(fresh));
  }
  for (const [pos, { table, rows }] of longRows) {
    const end = pos + table.nodeSize;
    const reachedRows = rowSpan(table, pos, rows);
    for (const item of set.find(pos, end)) {
      if ((item.from === pos && item.to === end) || reachedRows.some(([from, to]) => item.from >= from && item.to <= to)) stale.push(item);
    }
    const add = (from: number, to: number, attrs: Record<string, string>, spec?: Record<string, unknown>) =>
      fresh.push(Decoration.node(from, to, attrs, spec));
    const tableMargins = documentTableCellMargins(table, false);
    const own = normalizeCellMargins(table.attrs.tableCellMargin);
    if (own) add(pos, end, tableCellMarginsAttributes(own));
    decorateLongTableRows(table, pos, tableMargins, rows, add);
  }
  if (stale.length) set = set.remove(stale);
  return fresh.length ? set.add(doc, fresh) : set;
}

interface TableCellMarginsPluginState {
  readonly decorations: DecorationSet;
}

export const tableCellMarginsPluginKey = new PluginKey<TableCellMarginsPluginState>(
  "documentTableCellMargins",
);

export function createDocumentTableCellMarginsPlugin(): Plugin<TableCellMarginsPluginState> {
  return new Plugin<TableCellMarginsPluginState>({
    key: tableCellMarginsPluginKey,
    state: {
      init: (_config, state) => ({
        decorations: tableCellMarginDecorations(state.doc),
      }),
      apply: (transaction, current) =>
        transaction.docChanged
          ? {
              // Words typed in a block move no cell's margin.
              decorations: editsStayInsideTextblocks([transaction])
                ? current.decorations.map(transaction.mapping, transaction.doc)
                : (cellMarginRangeOn() && transaction.before.attrs === transaction.doc.attrs
                    ? rescopedCellMarginDecorations(current.decorations, transaction)
                    : null) ?? tableCellMarginDecorations(transaction.doc),
            }
          : current,
    },
    props: {
      decorations: (state) =>
        tableCellMarginsPluginKey.getState(state)?.decorations ??
        DecorationSet.empty,
    },
  });
}
