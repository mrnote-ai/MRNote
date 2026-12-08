/*!
 * MR Office - https://mroffice.ai
 * Copyright (C) 2026 MRNote. SPDX-License-Identifier: AGPL-3.0-only
 * Licensed under the GNU AGPL v3 with the additional terms in NOTICE.md.
 */
/** The link's target (`<scheme>://editor-host`). */
export const EDITOR_HOST_LINK_TARGET = "editor-host";

/**
 * The argument a quiet restart of such a launch carries (./prelaunch-agent.ts
 * backgroundRestartArgs keeps the app's own switches): restarted after a
 * service stopped, it still quits once unused, instead of staying for good.
 */
export const EDITOR_HOST_ARG = "--mrai-editor-host";

/** How long the app waits, unused, before it quits (the plugin reopening a file meanwhile finds it at once). */
export const EDITOR_HOST_IDLE_MS = 5 * 60_000;

/** How long one "views open" from the plugin counts (it says it again every half minute). */
export const EDITOR_HOST_LEASE_MS = 90_000;

/** Whether ``raw`` is the editor hosts' start link of the app's ``scheme`` (`mroffice`). */
export function isEditorHostLink(raw: string, scheme: string): boolean {
  try {
    const url = new URL(raw);
    if (url.protocol !== `${scheme}:`) return false;
    
    const target = (url.host || url.pathname.replace(/^\/+/, "")).replace(/\/+$/, "").toLowerCase();
    return target === EDITOR_HOST_LINK_TARGET;
  } catch {
    return false;
  }
}

/** The link the editor host ``client`` (`obsidian`) starts the app with. */
export function editorHostLink(scheme: string, client: string): string {
  return `${scheme}://${EDITOR_HOST_LINK_TARGET}?client=${encodeURIComponent(client)}`;
}

/**
 * Whether this launch is the editor hosts' alone: started by their link (in
 * its arguments on Windows and Linux, handed over before the app is ready on
 * macOS) or by a quiet restart of such a launch, with nothing else to open.
 */
export function launchedForEditorHost(state: {
  readonly argv: readonly string[];
  readonly links: readonly string[];
  readonly documents: readonly string[];
  readonly scheme: string;
}): boolean {
  if (state.documents.length) return false;
  if (state.links.some((link) => !isEditorHostLink(link, state.scheme))) return false;
  return state.argv.includes(EDITOR_HOST_ARG) || state.links.some((link) => isEditorHostLink(link, state.scheme));
}

/**
 * When an app started for editor hosts alone has gone unused long enough to
 * quit. ``serving``: started so and not opened by the person since.
 */
export class EditorHostKeepAlive {
  private servingNow = false;
  private lastUse: number;
  private leaseUntil = 0;
  private readonly idleMs: number;
  private readonly now: () => number;

  constructor(options: { idleMs?: number; now?: () => number } = {}) {
    this.idleMs = options.idleMs && options.idleMs > 0 ? options.idleMs : EDITOR_HOST_IDLE_MS;
    this.now = options.now ?? Date.now;
    this.lastUse = this.now();
  }

  get serving(): boolean {
    return this.servingNow;
  }

  /** The launch was the editor hosts' alone. */
  begin(): void {
    this.servingNow = true;
    this.lastUse = this.now();
  }

  /** The person opened a window of the app: it stays, as any launch does. */
  opened(): void {
    this.servingNow = false;
  }

  /** An editor-host request, an AI app's tool call, the start link again. */
  used(): void {
    this.lastUse = Math.max(this.lastUse, this.now());
  }

  /** The plugin's views editing through the app (0: the last one closed, its saves written). */
  presence(open: number): void {
    this.used();
    this.leaseUntil = open > 0 ? this.now() + EDITOR_HOST_LEASE_MS : this.now();
  }

  /** Whether to quit now (``busy``: something of the app is on screen, such as the pairing prompt). */
  shouldQuit(busy: boolean): boolean {
    if (!this.servingNow || busy) return false;
    const now = this.now();
    if (now < this.leaseUntil) return false;
    return now - Math.max(this.lastUse, this.leaseUntil) >= this.idleMs;
  }
}
