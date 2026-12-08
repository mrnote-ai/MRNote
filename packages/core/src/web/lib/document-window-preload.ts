/*!
 * MR Office - https://mroffice.ai
 * Copyright (C) 2026 MRNote. SPDX-License-Identifier: AGPL-3.0-only
 * Licensed under the GNU AGPL v3 with the additional terms in NOTICE.md.
 */
// lib/document-window-preload.ts is part of MR Note, not of the open-source editors. This
// stand-in exports what the editors import from it and does nothing; a host
// that has the feature provides it through the host adapter instead.
/* eslint-disable */
import { inertClass, inertComponent, inertFunction, inertHook, inertValue } from "@mrnote/core/host/inert.ts";

export const preloadEditorWindow: any = inertFunction("lib/document-window-preload.ts#preloadEditorWindow", "void");
export type preloadEditorWindow = any;
export const preloadPageWindowParts: any = inertFunction("lib/document-window-preload.ts#preloadPageWindowParts", "void");
export type preloadPageWindowParts = any;
export const readFontFacesWhenIdle: any = inertFunction("lib/document-window-preload.ts#readFontFacesWhenIdle", "void");
export type readFontFacesWhenIdle = any;
