/*!
 * MR Office - https://mroffice.ai
 * Copyright (C) 2026 MRNote. SPDX-License-Identifier: AGPL-3.0-only
 * Licensed under the GNU AGPL v3 with the additional terms in NOTICE.md.
 */
/**
 * The repairs an import made to open a damaged Office file (the server's
 * `office_package_repair`: page `content_json.importRepairs`, resource
 * `metadata_json.import_repairs`), in the shape of a spreadsheet repair log:
 * "Removed Part: /xl/styles.xml (XML error ...)".
 */
export type ImportRepairAction = "removed_part" | "replaced_part" | "removed_records" | "repaired_records";

export interface ImportRepair {
  part: string;
  action: ImportRepairAction;
  detail: string;
}

const ACTIONS = new Set<ImportRepairAction>(["removed_part", "replaced_part", "removed_records", "repaired_records"]);
const MAX_REPAIRS = 64;

export function readImportRepairs(value: unknown): ImportRepair[] {
  if (!Array.isArray(value)) return [];
  const repairs: ImportRepair[] = [];
  for (const entry of value.slice(0, MAX_REPAIRS)) {
    if (!entry || typeof entry !== "object") continue;
    const { part, action, detail } = entry as Record<string, unknown>;
    if (typeof action !== "string" || !ACTIONS.has(action as ImportRepairAction)) continue;
    repairs.push({
      part: typeof part === "string" ? part.slice(0, 300) : "",
      action: action as ImportRepairAction,
      detail: typeof detail === "string" ? detail.slice(0, 600) : "",
    });
  }
  return repairs;
}

/** One line of the log: "<Action>: <part> (<detail>)". */
export function importRepairLine(repair: ImportRepair, actionLabel: string): string {
  const where = repair.part ? ` ${repair.part}` : "";
  const why = repair.detail ? ` (${repair.detail})` : "";
  return `${actionLabel}:${where}${why}`;
}

/** Identifies one report (a later import with other repairs shows again). */
export function importRepairsFingerprint(repairs: readonly ImportRepair[]): string {
  const text = JSON.stringify(repairs);
  let hash = 2_166_136_261;
  for (let index = 0; index < text.length; index += 1) hash = Math.imul(hash ^ text.charCodeAt(index), 16_777_619);
  return `${repairs.length}:${(hash >>> 0).toString(16)}`;
}

/** How long, after a deck read in parts has its last slides, its report is waited for. */
export const IMPORT_REPAIRS_FOLLOW_MS = 60_000;
/** At most this many page reads for it (one at once; the last part's save notices come close together). */
export const IMPORT_REPAIRS_FOLLOW_READS = 3;

/**
 * The Open and Repair report of a deck read in parts, followed once its last
 * slides have come: the whole reading writes it into the body in a commit of
 * its own after the last part (server `deck_progressive_import.finish_body`,
 * then its page-saved notice), so the read the window made when it opened the
 * page early had none, and the import's own window said nothing until it was
 * opened again (e2e10 corrupt). Reads the page now (the notice may have come
 * before the window saw the last part) and again on each page-saved notice of
 * it, until the report is there, `maxReads` reads are spent or `windowMs` has
 * passed. Answers the function that stops following.
 *
 * The same reads serve `onPage` (each page read; true once it needs no more):
 * the window that missed the room's notice of the first part's rewrite
 * (reconnecting just then) learns of it from them. A read is also made when
 * the device comes back online, where such a notice is lost.
 */
export function followImportRepairs(options: {
  pageId: string;
  read: () => Promise<unknown>;
  onRepairs: (repairs: ImportRepair[], page: Record<string, unknown>) => void;
  savedEvent: string;
  windowMs?: number;
  maxReads?: number;
  /** The report is known already: the reads are for `onPage` alone. */
  repairsKnown?: boolean;
  onPage?: (page: Record<string, unknown>) => boolean;
}): () => void {
  const { pageId, read, onRepairs, savedEvent, onPage } = options;
  const maxReads = options.maxReads ?? IMPORT_REPAIRS_FOLLOW_READS;
  let stopped = false;
  let reads = 0;
  let reading = false;
  let again = false;
  let repairsDone = options.repairsKnown === true;
  let pageDone = !onPage;
  const stop = () => {
    if (stopped) return;
    stopped = true;
    window.clearTimeout(timer);
    window.removeEventListener(savedEvent, onSaved);
    window.removeEventListener("online", onOnline);
  };
  const readOnce = async () => {
    if (stopped) return;
    if (repairsDone && pageDone) {
      stop();
      return;
    }
    if (reading) {
      again = true;
      return;
    }
    if (reads >= maxReads) {
      stop();
      return;
    }
    reading = true;
    reads += 1;
    try {
      const page = await read();
      if (stopped || !page || typeof page !== "object") return;
      const record = page as Record<string, unknown>;
      if (record.id !== pageId) return;
      const content = record.content_json;
      if (!pageDone && onPage?.(record)) pageDone = true;
      const repairs = repairsDone
        ? []
        : readImportRepairs(content && typeof content === "object" ? (content as Record<string, unknown>).importRepairs : null);
      if (repairs.length) {
        repairsDone = true;
        onRepairs(repairs, record);
      }
      if (repairsDone && pageDone) stop();
    } catch {
      // the next notice reads again
    } finally {
      reading = false;
      if (again && !stopped) {
        again = false;
        void readOnce();
      } else if (reads >= maxReads) {
        stop();
      }
    }
  };
  const onSaved = (event: Event) => {
    const detail = (event as CustomEvent<{ pageId?: string; allPages?: boolean }>).detail;
    if (detail?.allPages === true || detail?.pageId === pageId) void readOnce();
  };
  const onOnline = () => {
    void readOnce();
  };
  const timer = window.setTimeout(stop, options.windowMs ?? IMPORT_REPAIRS_FOLLOW_MS);
  window.addEventListener(savedEvent, onSaved);
  window.addEventListener("online", onOnline);
  void readOnce();
  return stop;
}

/**
 * The deck's first part (the slides held in the page body) as `read` stores
 * it moved on from the page as the window holds it (`held`): a later version
 * whose body slides are not the window's. What the room's part-0 notice
 * (`deckPartReady` 0) says, for a window that missed it.
 */
export function deckFirstPartMovedOn(read: Record<string, unknown>, held: unknown): boolean {
  if (!held || typeof held !== "object") return false;
  const mine = held as Record<string, unknown>;
  if (mine.id !== read.id) return false;
  const readVersion = read.content_version;
  const heldVersion = mine.content_version;
  if (typeof readVersion !== "number" || typeof heldVersion !== "number" || readVersion <= heldVersion) return false;
  const slidesOf = (page: Record<string, unknown>): unknown => {
    const content = page.content_json;
    return content && typeof content === "object" ? (content as Record<string, unknown>).slides : undefined;
  };
  const theirs = slidesOf(read);
  const ours = slidesOf(mine);
  if (!Array.isArray(theirs) || !Array.isArray(ours)) return false;
  return !sameJson(theirs, ours);
}

/** Equal as JSON (an object's keys in any order). */
function sameJson(a: unknown, b: unknown): boolean {
  if (a === b) return true;
  if (Array.isArray(a) || Array.isArray(b)) {
    return Array.isArray(a) && Array.isArray(b) && a.length === b.length && a.every((item, at) => sameJson(item, b[at]));
  }
  if (!a || !b || typeof a !== "object" || typeof b !== "object") return false;
  const left = Object.entries(a as Record<string, unknown>).filter(([, value]) => value !== undefined);
  const right = b as Record<string, unknown>;
  if (left.length !== Object.values(right).filter((value) => value !== undefined).length) return false;
  return left.every(([key, value]) => Object.prototype.hasOwnProperty.call(right, key) && sameJson(value, right[key]));
}
