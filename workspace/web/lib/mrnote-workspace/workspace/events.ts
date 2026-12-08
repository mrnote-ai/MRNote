/*!
 * MR Office - https://mroffice.ai
 * Copyright (C) 2026 MRNote. SPDX-License-Identifier: AGPL-3.0-only
 * Licensed under the GNU AGPL v3 with the additional terms in NOTICE.md.
 */
export const OFFICE_HOME_SHOW_EVENT = "mr-office-home-show";

export interface OfficeHomeShowDetail {
  readonly view?: string;
}



export const OFFICE_HOME_HIDE_EVENT = "mr-office-home-hide";

export function hideOfficeHome(): void {
  if (typeof window === "undefined") return;
  window.dispatchEvent(new CustomEvent(OFFICE_HOME_HIDE_EVENT));
}

/** `showOfficeHome(MY_TASKS_VIEW)`: the home in front with "My tasks" of every workspace open (the sidebar's 我的任务). */
export const MY_TASKS_VIEW = "my-tasks";

/** Asked before the home's sections are drawn (they load after the home's first screen): they take it on mount. */
let myTasksAsked = false;

export function showMyTasks(): void {
  myTasksAsked = true;
  showOfficeHome(MY_TASKS_VIEW);
}

export function takeMyTasksAsk(): boolean {
  const asked = myTasksAsked;
  myTasksAsked = false;
  return asked;
}

export function showOfficeHome(view?: string): void {
  if (typeof window === "undefined") return;
  window.dispatchEvent(new CustomEvent<OfficeHomeShowDetail>(OFFICE_HOME_SHOW_EVENT, { detail: { view } }));
}





let officeHomeIsShown = false;
const homeShownListeners = new Set<() => void>();

export function reportOfficeHomeShown(shown: boolean): void {
  if (officeHomeIsShown === shown) return;
  officeHomeIsShown = shown;
  homeShownListeners.forEach((tell) => tell());
}

export function officeHomeShown(): boolean {
  return officeHomeIsShown;
}

export function subscribeOfficeHomeShown(tell: () => void): () => void {
  homeShownListeners.add(tell);
  return () => homeShownListeners.delete(tell);
}

/** Open the sidebar's "Search or ask" (Quick Find); `detail.query` prefills it. */
export const QUICK_FIND_OPEN_EVENT = "mrai:mrnote-workspace:quick-find";

/** How long a request made before any host was there still opens Quick Find when one comes. */
export const HELD_QUICK_FIND_MS = 30_000;
let quickFindHosts = 0;
let heldQuickFind: { readonly query: string; readonly at: number } | null = null;

export function openQuickFind(query = ""): void {
  if (typeof window === "undefined") return;
  // The host comes with the full sidebar, after the open page's first screen: Cmd/Ctrl+K pressed
  // before that (the press is what brings the sidebar in) was announced to no one and lost.
  if (quickFindHosts === 0) heldQuickFind = { query, at: Date.now() };
  window.dispatchEvent(new CustomEvent<{ query: string }>(QUICK_FIND_OPEN_EVENT, { detail: { query } }));
}

/** What was asked before any host came (and not too long ago), if anything: a host opens with it. */
export function heldQuickFindRequest(): { readonly query: string } | null {
  return heldQuickFind && Date.now() - heldQuickFind.at <= HELD_QUICK_FIND_MS ? { query: heldQuickFind.query } : null;
}

/** A Quick Find host is listening: it has taken what was held (see heldQuickFindRequest). */
export function attachQuickFindHost(): void {
  quickFindHosts += 1;
  heldQuickFind = null;
}

export function detachQuickFindHost(): void {
  quickFindHosts = Math.max(0, quickFindHosts - 1);
}

/**
 * A question for the notebook's AI window, put in its prompt for the person to send (as the AI
 * tools' forms do). The window may open only after the question is asked, so it is kept until a
 * prompt takes it (`takeAskedQuestion`), and announced to a prompt already open.
 */
export const ASK_AI_EVENT = "mrai:mrnote-workspace:ask-ai";
/** The canvas AI's board is done: the canvas fits its view to the whole board, gliding there (CONTRACTS 18.4). */
export const CANVAS_AI_FIT_EVENT = "mrai:mrnote-workspace:canvas-ai-fit";

export function fitCanvasToBoard(notebookId: string): void {
  if (typeof window === "undefined") return;
  window.dispatchEvent(new CustomEvent(CANVAS_AI_FIT_EVENT, { detail: { notebookId } }));
}




export interface AskedExtras {
  files?: readonly File[];
  modelId?: string;
  think?: "auto" | "on" | "off";
}

export type AskedQuestion = { question: string; send: boolean; fresh: boolean } & AskedExtras;

let asked: ({ notebookId: string } & AskedQuestion) | null = null;

/** `send`: the prompt sends it as the person's own message (a card's "make it a window" press), not only fills it.
 *  `fresh`: in a new conversation, not the one the window shows (the home's ask box: a new request is a new chat). */
export function askAiQuestion(
  notebookId: string,
  question: string,
  options: { open?: boolean; send?: boolean; fresh?: boolean } & AskedExtras = {},
): void {
  if (typeof window === "undefined" || !question.trim()) return;
  asked = {
    notebookId,
    question: question.trim(),
    send: options.send === true,
    fresh: options.fresh === true,
    ...(options.files?.length ? { files: [...options.files] } : {}),
    ...(options.modelId ? { modelId: options.modelId } : {}),
    ...(options.think ? { think: options.think } : {}),
  };
  // `open`: the notebook's desk also opens its AI window (for a caller with no window manager, e.g. a "/" item)
  window.dispatchEvent(new CustomEvent(ASK_AI_EVENT, { detail: { notebookId, open: options.open === true } }));
}

/** The question waiting for this notebook's prompt, once. */
export function takeAskedQuestion(notebookId: string): string | null {
  return takeAsked(notebookId)?.question ?? null;
}

/** The question waiting for this notebook's prompt, whether it is to be sent, and what came with it, once. */
export function takeAsked(notebookId: string): AskedQuestion | null {
  if (!asked || asked.notebookId !== notebookId) return null;
  const { question, send, fresh, files, modelId, think } = asked;
  asked = null;
  return { question, send, fresh, ...(files ? { files } : {}), ...(modelId ? { modelId } : {}), ...(think ? { think } : {}) };
}

/**
 * The sidebar's 新对话: the notebook's AI window opens on a blank new conversation (a draft: made on
 * its first send, the panel's rule with the lab on). Kept until the panel takes it, as a question is.
 */
export const NEW_AI_CHAT_EVENT = "mrai:mrnote-workspace:new-ai-chat";

let newChatFor: string | null = null;

export function startNewAiChat(notebookId: string): void {
  if (typeof window === "undefined" || !notebookId) return;
  newChatFor = notebookId;
  window.dispatchEvent(new CustomEvent(NEW_AI_CHAT_EVENT, { detail: { notebookId } }));
}

/** Whether this notebook's panel was asked for a new conversation (once). */
export function takeNewAiChat(notebookId: string): boolean {
  if (newChatFor !== notebookId) return false;
  newChatFor = null;
  return true;
}






export const LINKED_WINDOW_OPEN_EVENT = "mr-linked-window-open";
let linkedWindowOpen = false;

// diag44 -- a restored window was left 23 px in view); taken by the canvas, not by the home's step back.
let linkedWindowPage: string | null = null;

export function markLinkedWindowOpen(pageId?: string): void {
  if (typeof window === "undefined") return;
  linkedWindowOpen = true;
  if (pageId) linkedWindowPage = pageId;
  window.dispatchEvent(new CustomEvent(LINKED_WINDOW_OPEN_EVENT));
}

/** The page a link opened that no canvas has brought into view yet (taking it clears it). */
export function takeLinkedWindowPage(): string | null {
  const page = linkedWindowPage;
  linkedWindowPage = null;
  return page;
}

/** Whether a page was opened by link and no canvas has taken it yet (taking it clears it). */
export function takeLinkedWindowOpen(): boolean {
  const was = linkedWindowOpen;
  linkedWindowOpen = false;
  return was;
}
