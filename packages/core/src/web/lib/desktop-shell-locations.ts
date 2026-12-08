/*!
 * MR Office - https://mroffice.ai
 * Copyright (C) 2026 MRNote. SPDX-License-Identifier: AGPL-3.0-only
 * Licensed under the GNU AGPL v3 with the additional terms in NOTICE.md.
 */
import { IS_DESKTOP_CLASSIC } from "./desktop-classic";

interface ShellLocationsBridge {
  readonly locations?: unknown;
  readonly places?: { readonly list?: unknown } | null;
}

/** Whether this window is the online app in a desktop shell with Locations. */
export function desktopShellLocations(): boolean {
  if (IS_DESKTOP_CLASSIC || typeof window === "undefined") return false;
  const desktop = (window as unknown as { mraiDesktop?: ShellLocationsBridge }).mraiDesktop;
  if (!desktop || typeof desktop !== "object") return false;
  return typeof desktop.locations === "number" && desktop.locations >= 1 && typeof desktop.places?.list === "function";
}

/** Whether this window works with files on this computer at all: MRNote
 * Classic, or the desktop shell with Locations. */
export function desktopLocalFilesActive(): boolean {
  return IS_DESKTOP_CLASSIC || desktopShellLocations();
}
