"use client";

/*!
 * MR Office - https://mroffice.ai
 * Copyright (C) 2026 MRNote. SPDX-License-Identifier: AGPL-3.0-only
 * Licensed under the GNU AGPL v3 with the additional terms in NOTICE.md.
 */
import {
  type ReactNode,
  useCallback,
  useEffect,
  useLayoutEffect,
  useRef,
  useState,
} from "react";
import { createPortal } from "react-dom";

/** Menus, dialogs and pickers a command inside the panel opens are portalled
 * elsewhere; a press in one of them is not a press outside the panel. */
const NESTED_SURFACE_SELECTOR =
  "[data-radix-popper-content-wrapper], [role='menu'], [role='dialog'], [role='alertdialog'], [role='listbox']";

/** Attributes a copied ancestor does not take: it is no landmark, no target
 * and no second element with the same test id. */
const NOT_COPIED = new Set(["id", "role", "tabindex", "data-testid", "style"]);

/** One ancestor of the group, as the panel copies it. */
interface AncestorCopy {
  readonly tag: string;
  readonly attributes: ReadonlyArray<readonly [string, string]>;
  /** The custom properties set on it inline (a band's height, an accent). */
  readonly variables: string;
}

function copyOfAncestor(element: HTMLElement): AncestorCopy {
  const attributes = Array.from(element.attributes)
    .filter(
      (attribute) =>
        !NOT_COPIED.has(attribute.name) &&
        !attribute.name.startsWith("aria-") &&
        !attribute.name.startsWith("on"),
    )
    .map((attribute) => [attribute.name, attribute.value] as const);
  const variables = Array.from(element.style)
    .filter((name) => name.startsWith("--"))
    .map((name) => `${name}: ${element.style.getPropertyValue(name)};`)
    .join(" ");
  return { tag: element.tagName.toLowerCase(), attributes, variables };
}

/** Where the panel is drawn: in the window the band is in (it may be moved
 * or scaled by the notebook canvas, and the panel moves and scales with
 * it), else the page. */
function panelContainerOf(trigger: HTMLElement): HTMLElement {
  return trigger.closest<HTMLElement>(".wm-window") ?? trigger.ownerDocument.body;
}

/**
 * The group's ancestors from the band's skin down to its track, copied: the
 * panel draws the group inside them, so every rule an editor writes for its
 * ribbon (`.docsRibbon .group button`, `[data-office-home-density] …`)
 * reaches the panel's commands, and they wear exactly the faces they wear on
 * the band. Each copy is `display: contents`: it draws no box, so nothing of
 * the band's own layout (its height, its clipping, its scroll) comes with it.
 * From the window down, not only from the skin: an editor's accent and
 * metrics are custom properties set on its own root, above the ribbon.
 */
function ancestorsOf(group: HTMLElement, container: HTMLElement): AncestorCopy[] {
  const chain: AncestorCopy[] = [];
  for (
    let node = group.parentElement;
    node && node !== container && node !== node.ownerDocument.body;
    node = node.parentElement
  ) {
    chain.unshift(copyOfAncestor(node));
  }
  return chain;
}

function AncestorCopies({
  chain,
  children,
}: {
  chain: readonly AncestorCopy[];
  children: ReactNode;
}) {
  return chain.reduceRight<ReactNode>((inner, copy, index) => {
    const Tag = copy.tag as "div";
    const props: Record<string, string> = {};
    for (const [name, value] of copy.attributes) {
      props[name === "class" ? "className" : name] = value;
    }
    return (
      <Tag
        key={index}
        {...props}
        data-office-ribbon-flyout-copy=""
        ref={(node: HTMLElement | null) => {
          // Set as written, custom properties included: React's style
          // object does not take a cssText string.
          node?.setAttribute(
            "style",
            `display: contents; ${copy.variables}`,
          );
        }}
      >
        {inner}
      </Tag>
    );
  }, children);
}

/**
 * A collapsed ribbon group (officeRibbonFit): its large button, and the
 * group, as the band draws it, in a panel under the button -- Office's
 * collapsed group. A command run from the panel closes it; one that opens a
 * menu or a dialog of its own leaves it open under that.
 *
 * The PDF window's own (PdfRibbonGroupFlyout) draws its panel in its ribbon
 * shell; this one copies the group's ancestors around it (ancestorsOf), so
 * it needs nothing of the editor it is in.
 */
export function OfficeRibbonGroupFlyout({
  label,
  testId,
  renderTrigger,
  children,
}: {
  label: string;
  testId?: string;
  renderTrigger: (props: {
    open: boolean;
    buttonRef: (node: HTMLButtonElement | null) => void;
    onClick: () => void;
    testId: string | undefined;
  }) => ReactNode;
  /** The group, open, as the band would draw it. */
  children: ReactNode;
}) {
  const [open, setOpen] = useState(false);
  const triggerRef = useRef<HTMLButtonElement | null>(null);
  const panelRef = useRef<HTMLDivElement | null>(null);
  const [host, setHost] = useState<{
    container: HTMLElement;
    chain: AncestorCopy[];
    /** The band's own fill: the panel stands outside the editor's root,
     * whose custom properties do not reach it. */
    surface: string;
  } | null>(null);

  const setTrigger = useCallback((node: HTMLButtonElement | null) => {
    triggerRef.current = node;
  }, []);

  const close = useCallback((refocus: boolean) => {
    setOpen(false);
    if (refocus) triggerRef.current?.focus({ preventScroll: true });
  }, []);

  const toggle = useCallback(() => {
    const trigger = triggerRef.current;
    if (open || !trigger) {
      setOpen(false);
      return;
    }
    const group = trigger.closest<HTMLElement>(".note-editor-office-toolbar__group");
    if (!group) return;
    const container = panelContainerOf(trigger);
    let surface = "";
    for (let node: HTMLElement | null = group; node && node !== container; node = node.parentElement) {
      const fill = getComputedStyle(node).backgroundColor;
      if (fill && fill !== "transparent" && !/rgba\([^)]*,\s*0\)$/.test(fill)) {
        surface = fill;
        break;
      }
    }
    setHost({ container, chain: ancestorsOf(group, container), surface });
    setOpen(true);
  }, [open]);

  // Placed under its button: measured where it lands, then moved by the
  // difference (the window may be moved or scaled by the notebook canvas;
  // this needs neither).
  useLayoutEffect(() => {
    const panel = panelRef.current;
    const trigger = triggerRef.current;
    if (!open || !panel || !trigger) return;
    panel.style.left = "0px";
    panel.style.top = "0px";
    const origin = panel.getBoundingClientRect();
    const scale = panel.offsetWidth > 0 ? origin.width / panel.offsetWidth : 1;
    const anchor = trigger.getBoundingClientRect();
    const view = document.documentElement.clientWidth;
    const viewHeight = document.documentElement.clientHeight;
    const left = Math.max(4, Math.min(anchor.left, view - origin.width - 4));
    const below = anchor.bottom + 2;
    const top =
      below + origin.height > viewHeight - 4 && anchor.top - 2 - origin.height >= 4
        ? anchor.top - 2 - origin.height
        : below;
    panel.style.left = `${(left - origin.left) / scale}px`;
    panel.style.top = `${(top - origin.top) / scale}px`;
    panel.style.visibility = "visible";
  }, [open, host]);

  useEffect(() => {
    if (!open) return;
    const onPointerDown = (event: PointerEvent) => {
      const target = event.target;
      if (!(target instanceof Node)) return;
      if (panelRef.current?.contains(target) || triggerRef.current?.contains(target)) return;
      if (target instanceof Element && target.closest(NESTED_SURFACE_SELECTOR)) return;
      close(false);
    };
    // Escape closes the panel and nothing else: taken first, on the window
    // as it goes down, and stopped there, or the page's own Escape (a
    // selected object's) would run with it.
    const onKeyDown = (event: KeyboardEvent) => {
      if (event.key !== "Escape" || event.defaultPrevented || event.isComposing) return;
      const nested = document.activeElement?.closest(NESTED_SURFACE_SELECTOR);
      if (nested && nested !== panelRef.current) return;
      event.preventDefault();
      event.stopPropagation();
      close(true);
    };
    document.addEventListener("pointerdown", onPointerDown, true);
    window.addEventListener("keydown", onKeyDown, true);
    return () => {
      document.removeEventListener("pointerdown", onPointerDown, true);
      window.removeEventListener("keydown", onKeyDown, true);
    };
  }, [close, open]);

  return (
    <>
      {renderTrigger({
        open,
        buttonRef: setTrigger,
        onClick: toggle,
        testId: testId ? `${testId}-collapsed` : undefined,
      })}
      {open && host
        ? createPortal(
            <div
              ref={panelRef}
              className="office-ribbon-group-flyout"
              data-office-ribbon-flyout-panel=""
              role="dialog"
              aria-label={label}
              data-testid={testId ? `${testId}-flyout` : undefined}
              style={{ visibility: "hidden", ...(host.surface ? { background: host.surface } : {}) }}
              onClick={(event) => {
                // A command run from the panel closes it; one that opens a
                // menu, a dialog or a picker of its own leaves it open.
                const button =
                  event.target instanceof Element ? event.target.closest("button") : null;
                if (!button || !panelRef.current?.contains(button)) return;
                if (button.getAttribute("aria-haspopup") || button.hasAttribute("aria-expanded")) {
                  return;
                }
                window.setTimeout(() => close(false), 0);
              }}
            >
              <AncestorCopies chain={host.chain}>{children}</AncestorCopies>
            </div>,
            host.container,
          )
        : null}
    </>
  );
}
