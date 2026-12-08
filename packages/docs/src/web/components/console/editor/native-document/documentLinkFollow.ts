/*!
 * MR Office - https://mroffice.ai
 * Copyright (C) 2026 MRNote. SPDX-License-Identifier: AGPL-3.0-only
 * Licensed under the GNU AGPL v3 with the additional terms in NOTICE.md.
 */
/**
 * Following a hyperlink, as Word does: Ctrl+Click (Cmd+Click on a Mac) while
 * the document is edited, a plain click when it is read-only; a plain click
 * while editing only places the caret. A web or mail address opens in a new
 * tab with no opener and no referrer; a place in this document (`#name`, a
 * bookmark) is scrolled to and selected. Text links, linked pictures and the
 * context menu's Open Hyperlink all follow through `followDocumentLink`, and
 * all show Word's hover hint ("Ctrl+Click to follow link", ⌘ on a Mac).
 *
 * Only http, https and mailto addresses are opened: a link the document
 * carries in any other scheme (tel:, file:, ftp:, a script) stays text.
 */

import { DOMSerializer, type Mark } from "@tiptap/pm/model";
import { Plugin } from "@tiptap/pm/state";
import type { EditorView, MarkView } from "@tiptap/pm/view";

import { openCitationHref } from "@mrnote/core/web/lib/answer-citation-links.ts";

import { normalizeDocumentUrl } from "@mrnote/core/web/components/console/editor/native-document/documentUrl.ts";
import { goToInternalLink } from "./tocNavigationExtension";

const FOLLOWED_SCHEMES = new Set(["http", "https", "mailto"]);
const MAX_FOLLOWED_HREF_CHARS = 2_000;

/** The address a link may be followed to, or null when it is not followed. */
export function followableLinkHref(value: unknown): string | null {
  if (typeof value !== "string") return null;
  const trimmed = value.trim();
  if (!trimmed || trimmed.length > MAX_FOLLOWED_HREF_CHARS) return null;
  if (trimmed.startsWith("#")) return /^#[^\s<>"']{1,255}$/.test(trimmed) ? trimmed : null;
  const scheme = /^([a-z][a-z0-9+\-.]*):/i.exec(trimmed)?.[1]?.toLowerCase();
  if (!scheme || !FOLLOWED_SCHEMES.has(scheme)) return null;
  const normalized = normalizeDocumentUrl(trimmed, "link");
  return normalized && normalized.toLowerCase().startsWith(`${scheme}:`) ? normalized : null;
}

/** Whether this click follows a link: Ctrl/Cmd held, or a read-only page. */
export function clickFollowsLink(event: Pick<MouseEvent, "metaKey" | "ctrlKey">, editable: boolean): boolean {
  return event.metaKey || event.ctrlKey || !editable;
}

/**
 * Follow `href` from `view`'s document. Whether it was followed (a place in
 * the document that is not there, or an address of another scheme, is not).
 */
export function followDocumentLink(view: EditorView, href: unknown): boolean {
  const followed = followableLinkHref(href);
  if (!followed) return false;
  if (followed.startsWith("#")) return goToInternalLink(view, followed);
  // An AI answer's citation opens its place in the app (lib/answer-citation-links).
  if (openCitationHref(followed)) return true;
  window.open(followed, "_blank", "noopener,noreferrer");
  return true;
}

/**
 * Ctrl/Cmd+Click on a text link follows it; on a read-only page a plain click
 * does. A place in this document (`#...`) is TocNavigation's to follow: it
 * comes back here through `goToInternalLink`.
 */
export function documentLinkFollowPlugin(): Plugin {
  return new Plugin({
    props: {
      handleDOMEvents: {
        click: (view, event) => {
          if (event.button !== 0 || event.defaultPrevented) return false;
          const anchor = event.target instanceof Element ? event.target.closest<HTMLAnchorElement>("a[href]") : null;
          if (!anchor || !view.dom.contains(anchor)) return false;
          const href = anchor.getAttribute("href") ?? "";
          if (href.startsWith("#")) return false;
          if (!clickFollowsLink(event, view.editable)) return false;
          // A read-only page's anchor would navigate by itself: only what
          // `followDocumentLink` accepts is opened, and only by it.
          event.preventDefault();
          followDocumentLink(view, href);
          return true;
        },
      },
    },
  });
}

/** Which part of a drawn link's title the editor added (`data-follow-hint`):
 * the hint after its ScreenTip, or the address and the hint (no ScreenTip). */
export const FOLLOW_HINT_ATTRIBUTE = "data-follow-hint";

/**
 * A link as the editor draws it: the mark's own element (its `toDOM`, as the
 * page and the clipboard have it) whose title is Word's hover text. The
 * clipboard and the saved HTML keep the plain ScreenTip.
 */
export function linkMarkView(mark: Mark, inline: boolean, hint: string): MarkView {
  const spec = mark.type.spec.toDOM?.(mark, inline);
  const rendered = spec
    ? DOMSerializer.renderSpec(document, spec)
    : { dom: document.createElement("a"), contentDOM: undefined };
  const dom = rendered.dom as HTMLElement;
  const href = typeof mark.attrs.href === "string" ? mark.attrs.href : null;
  if (hint && href && followableLinkHref(href)) {
    const screenTip = dom.getAttribute("title");
    dom.setAttribute("title", followLinkTitle(screenTip, href, hint));
    dom.setAttribute(FOLLOW_HINT_ATTRIBUTE, screenTip ? "tip" : "address");
  }
  return { dom, contentDOM: (rendered.contentDOM as HTMLElement | undefined) ?? dom };
}

/** A link's hover text: its ScreenTip (or its address), then the hint. */
export function followLinkTitle(screenTip: string | null | undefined, href: string, hint: string): string {
  const tip = screenTip?.trim() || href;
  return hint ? `${tip}\n${hint}` : tip;
}

/** The ScreenTip of a link element: what this editor added to a link it
 * drew (`linkMarkView`) taken off again. */
export function linkElementScreenTip(element: Element, hint: string): string | null {
  const title = element.getAttribute("title");
  const added = element.getAttribute(FOLLOW_HINT_ATTRIBUTE);
  if (title === null || !added || !hint || !title.endsWith(`\n${hint}`)) return title;
  return added === "address" ? null : title.slice(0, -(hint.length + 1));
}
