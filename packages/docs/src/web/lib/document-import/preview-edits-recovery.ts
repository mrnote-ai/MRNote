/*!
 * MR Office - https://mroffice.ai
 * Copyright (C) 2026 MRNote. SPDX-License-Identifier: AGPL-3.0-only
 * Licensed under the GNU AGPL v3 with the additional terms in NOTICE.md.
 */
import { useEffect } from "react";
import type { Editor, JSONContent } from "@tiptap/core";

import {
  forgetAutoRecoverPreviewEdits,
  listAutoRecoverPreviewEdits,
  type AutoRecoverPreviewEdits,
} from "@mrnote/core/web/lib/autorecover-store.ts";
import {
  applyPreviewEdits,
  previewEditsText,
  type PreviewEdit,
} from "./preview-edits";

function textOfJson(node: JSONContent): string {
  if (typeof node.text === "string") return node.text;
  return (node.content ?? []).map(textOfJson).join("");
}

/** The blocks of the first pages each edit names (`applyPreviewEdits` reads them whole). */
function namedBlocks(edits: readonly PreviewEdit[], blocks: number): Set<number> {
  const named = new Set<number>();
  for (const edit of edits) {
    if (edit.kind === "insert") {
      if (edit.after >= 0) named.add(edit.after);
      else if (blocks > 0) named.add(0);
    } else {
      named.add(edit.at);
    }
  }
  return named;
}

/**
 * The first pages as read, condensed for keeping: the blocks the edits name
 * whole (their attrs are the reference of a change), every other block by its
 * kind and words only -- all that pairing them with the page reads.
 */
export function condensedPreviewInitial(initial: readonly JSONContent[], edits: readonly PreviewEdit[]): JSONContent[] {
  const named = namedBlocks(edits, initial.length);
  return initial.map((node, index) => {
    if (named.has(index)) return node;
    const text = textOfJson(node);
    return { type: node.type, ...(text ? { content: [{ type: "text", text }] } : {}) };
  });
}

/**
 * What was typed, given back to copy when it cannot be made in the page (the
 * notice a part's refused edit has), in the window that shows the page or
 * over the whole app. `dismissed` runs when the author copies it or closes it.
 */
export function offerPreviewTyped(
  windowElement: HTMLElement | null,
  text: string,
  labels: { readonly lead: string; readonly copy: string } | null | undefined,
  dismissed?: () => void,
): void {
  if (!text.trim()) {
    dismissed?.();
    return;
  }
  const notice = document.createElement("div");
  notice.className = "note-editor-parts-notice";
  notice.setAttribute("role", "status");
  notice.setAttribute("data-testid", "import-preview-typed-offered");
  notice.style.cssText = windowElement
    ? "position:absolute;left:16px;right:16px;bottom:16px;z-index:4"
    : "position:fixed;left:50%;bottom:24px;transform:translateX(-50%);width:min(560px,90vw);z-index:2147483000";
  const lead = document.createElement("div");
  lead.textContent = labels?.lead ?? "";
  const area = document.createElement("textarea");
  area.className = "note-editor-parts-notice__text";
  area.readOnly = true;
  area.rows = 3;
  area.value = text;
  const copy = document.createElement("button");
  copy.type = "button";
  copy.className = "note-editor-parts-notice__action";
  copy.textContent = labels?.copy ?? "Copy";
  copy.addEventListener("click", () => {
    void navigator.clipboard?.writeText(text).then(() => dismissed?.(), () => undefined);
  });
  const close = document.createElement("button");
  close.type = "button";
  close.className = "note-editor-parts-notice__action";
  close.textContent = "×";
  close.addEventListener("click", () => {
    notice.remove();
    dismissed?.();
  });
  notice.append(lead, area, copy, close);
  (windowElement ?? document.body).appendChild(notice);
}

/** How often a kept record's edits are tried while the page reads the parts they need. */
const RETRY_MS = 500;
/** How long after the page's opening they wait for its blocks (as the hand-over does once the page is open). */
const WAIT_MS = 2 * 60_000;

/** Records being made in a page by a view of this tab now (two windows of one page make them once). */
const replaying = new Set<string>();

/** A short trace, read by probes (`window.__previewEditsTrace`, as the preview's). */
function trace(step: string): void {
  try {
    const holder = window as Window & { __previewEditsTrace?: string[] };
    (holder.__previewEditsTrace ??= []).push(`${Math.round(performance.now())}:recovery ${step}`);
    if (holder.__previewEditsTrace.length > 80) holder.__previewEditsTrace.shift();
  } catch {
    // tracing never matters
  }
}

function replay(editor: Editor, record: AutoRecoverPreviewEdits, stopped: () => boolean): void {
  const key = `${record.tab}|${record.entry}`;
  if (replaying.has(key)) return;
  replaying.add(key);
  const started = performance.now();
  const initial = record.initial as JSONContent[];
  const edits = record.edits as PreviewEdit[];
  trace(`found ${edits.length} edits of ${record.entry} (tab ${record.tab})`);
  const done = () => replaying.delete(key);
  const attempt = () => {
    // The view went (closed, or built anew): the record stays for the next one.
    if (stopped() || editor.isDestroyed || !editor.view) {
      done();
      return;
    }
    const waited = performance.now() - started > WAIT_MS;
    if (!editor.isEditable && !waited) {
      window.setTimeout(attempt, RETRY_MS);
      return;
    }
    const placed: { focusAt?: number; reason?: string } = {};
    const outcome = editor.isEditable ? applyPreviewEdits(editor, initial, edits, placed) : "wait";
    if (outcome === "wait" && !waited) {
      window.setTimeout(attempt, RETRY_MS);
      return;
    }
    if (outcome === "applied") {
      trace("applied");
      forgetAutoRecoverPreviewEdits(record.entry, record.tab);
      done();
      return;
    }
    trace(`refused: ${placed.reason ?? (outcome === "wait" ? "waited out" : "?")}`);
    const windowElement = (editor.view.dom as HTMLElement).closest<HTMLElement>(".wm-window");
    offerPreviewTyped(windowElement, previewEditsText(edits), record.labels, () => {
      forgetAutoRecoverPreviewEdits(record.entry, record.tab);
    });
    done();
  };
  attempt();
}

/**
 * Makes the edits a closed tab (or a view of this tab that went) typed in the
 * page's import preview in `editor`, the page's own, once it holds the blocks
 * they need; or gives them back to copy. Returns a stop (the view goes: what is
 * not made yet stays kept for the next opening).
 */
export function recoverPreviewEdits(editor: Editor, pageId: string): () => void {
  let stopped = false;
  void listAutoRecoverPreviewEdits(pageId).then((records) => {
    for (const record of records) {
      if (stopped) return;
      replay(editor, record, () => stopped);
    }
  }, () => undefined);
  return () => {
    stopped = true;
  };
}

/**
 * `recoverPreviewEdits` for the page's editor once it holds its content.
 * `active`: a page of its own (not a preview, not a guest's), hydrated.
 */
export function usePreviewEditsRecovery(editor: Editor | null, pageId: string, active: boolean): void {
  useEffect(() => {
    if (!active || !editor || !pageId) return undefined;
    return recoverPreviewEdits(editor, pageId);
  }, [editor, pageId, active]);
}
