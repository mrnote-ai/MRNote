/*!
 * MR Office - https://mroffice.ai
 * Copyright (C) 2026 MRNote. SPDX-License-Identifier: AGPL-3.0-only
 * Licensed under the GNU AGPL v3 with the additional terms in NOTICE.md.
 */
import { stripLocalePrefix } from "../i18n/locales";

export type ProductSurface = "note" | "office";

/** The hosts MR Office is served on (in the MRNote build, the former
 * site's: lib/desktop-connect-host and lib/site-move still name it). */
export const OFFICE_SURFACE_HOSTS: readonly string[] = ["mroffice.ai", "www.mroffice.ai"];










export const MRNOTE_ONE_SURFACE: boolean = false;

const LOOPBACK_HOSTS: readonly string[] = ["localhost", "127.0.0.1", "[::1]", "::1"];

/** What a developer's browser keeps the chosen surface under (loopback
 * hosts only): `?surface=office` sets it, `?surface=note` clears it. */
export const SURFACE_OVERRIDE_KEY = "mr-surface";







export const LOOPBACK_DEFAULT_SURFACE: ProductSurface = "note";

function bareHost(host: string | null | undefined): string {
  return (host ?? "").trim().toLowerCase().replace(/:\d+$/, "").replace(/\.$/, "");
}










export function isNoteOnlyPath(path: string): boolean {
  const bare = path.length > 1 ? path.replace(/\/+$/, "") : path;
  return (
    bare === "/" ||
    /^\/(?:app|workspace)(?:\/notebooks)?$/.test(bare) ||
    /^\/(?:app|workspace)\/(?:messages|monitor)(?:\/|$)/.test(bare) ||
    /^\/(?:app|workspace)\/notebooks\/[^/]+\/(?:chat|memory)(?:\/|$)/.test(bare)
  );
}

/** The legal documents both products share, at MR Note's addresses; MR
 * Office shows them at /office/legal/<slug>, without MR Note's frame. */
export const OFFICE_LEGAL_PATHS = {
  terms: "/terms",
  privacy: "/privacy",
  cookies: "/cookies",
  "acceptable-use": "/acceptable-use",
  security: "/security/policy",
} as const;

export type OfficeLegalSlug = keyof typeof OFFICE_LEGAL_PATHS;

/** MR Note's own marketing pages, about what MR Office does not have. */
const NOTE_MARKETING_PATH =
  /^\/(?:calendar|memory|workbench|changelog|security|accessibility)(?:\/|$)/;












export function officeRedirectOf(path: string, signedIn: boolean): string | null {
  const bare = path.length > 1 ? path.replace(/\/+$/, "") : path;
  if (isNoteOnlyPath(bare)) return signedIn ? "/app/recent" : "/app/notebooks/guest";
  if (bare === "/pricing") return signedIn ? "/app/settings#billing" : "/office/about";
  for (const [slug, legalPath] of Object.entries(OFFICE_LEGAL_PATHS)) {
    if (bare === legalPath) return `/office/legal/${slug}`;
  }
  if (bare === "/download" || bare === "/about") return `/office${bare}`;
  if (NOTE_MARKETING_PATH.test(bare)) return "/office/about";
  return null;
}

/** On MR Office's host the root (`/`, `/<locale>`) is the visitor's notebook,
 * served there without a redirect (proxy): its path, with the same locale
 * prefix, or null for any other address. */
export function officeRootNotebookPath(pathname: string): string | null {
  const bare = pathname.replace(/\/+$/, "") || "/";
  if (stripLocalePrefix(bare) !== "/") return null;
  return `${bare === "/" ? "" : bare}/app/notebooks/guest`;
}

/** The surface a host serves: MR Office on its own hosts, MR Note elsewhere;
 * in the MRNote build the office surface on every host but a loopback one
 * (whose surface the browser chooses: the bootstrap, lib/use-product-surface)
 * and an unknown one (no host header: a server render's fallback). */
export function productSurfaceOfHost(host: string | null | undefined): ProductSurface {
  const bare = bareHost(host);
  if (OFFICE_SURFACE_HOSTS.includes(bare)) return "office";
  if (MRNOTE_ONE_SURFACE && bare && !LOOPBACK_HOSTS.includes(bare)) return "office";
  return "note";
}













export function productSurfaceInitStatements(): string {
  const hosts = JSON.stringify(OFFICE_SURFACE_HOSTS);
  const key = JSON.stringify(SURFACE_OVERRIDE_KEY);
  const loopback = `h==="localhost"||h==="127.0.0.1"||h==="[::1]"`;
  const everyHost = MRNOTE_ONE_SURFACE ? `||(!!h&&!(${loopback}))` : "";
  const rename = MRNOTE_ONE_SURFACE
    ? ""
    : `var r=function(){var t=document.title,n=t.replace(/MR ?Note/g,"MR Office");if(n!==t)document.title=n;};r();new MutationObserver(r).observe(document.head,{childList:true,subtree:true,characterData:true});`;
  return `var h=location.hostname,o=${hosts}.indexOf(h)>=0${everyHost};if(!o&&(${loopback})){var q=/[?&]surface=(office|note)(&|$)/.exec(location.search);if(q)localStorage.setItem(${key},q[1]);var c=localStorage.getItem(${key});o=c==="office"||(c!=="note"&&${JSON.stringify(LOOPBACK_DEFAULT_SURFACE)}==="office");}if(o){document.documentElement.setAttribute("data-surface","office");${rename}}`;
}
