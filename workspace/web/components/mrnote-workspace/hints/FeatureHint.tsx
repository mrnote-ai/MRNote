"use client";







/*!
 * MR Office - https://mroffice.ai
 * Copyright (C) 2026 MRNote. SPDX-License-Identifier: AGPL-3.0-only
 * Licensed under the GNU AGPL v3 with the additional terms in NOTICE.md.
 */
import { useCallback, useEffect, useLayoutEffect, useRef, useState } from "react";
import { createPortal } from "react-dom";

import { canvasGestureActive } from "@/lib/canvas-gesture";
import { canvasPerfLegacy } from "@/components/notebook/canvas-scroll-store";
import { claimHintSlot, hintSeen, markHintSeen, onHintSeen, releaseHintSlot, seenHints } from "@/lib/mrnote-workspace/hints";

import styles from "./FeatureHint.module.css";

/** How long the control must have been on screen before the hint shows (the window's own content settles first). */
const SHOW_AFTER_MS = 1200;
const RING_PAD = 4;
const CARD_GAP = 12;
const CARD_WIDTH = 248;
/** A control drawn smaller than this (its window far away on a zoomed-out canvas) is not pointed at. */
const MIN_ANCHOR_PX = 14;





function anchorOnScreen(anchor: Element): boolean {
  const rect = anchor.getBoundingClientRect();
  if (rect.width < MIN_ANCHOR_PX || rect.height < MIN_ANCHOR_PX) return false;
  if (rect.bottom <= 0 || rect.right <= 0 || rect.top >= window.innerHeight || rect.left >= window.innerWidth) return false;
  const check = (anchor as Element & { checkVisibility?: (options?: object) => boolean }).checkVisibility;
  if (check && !check.call(anchor, { checkOpacity: true, checkVisibilityCSS: true, opacityProperty: true, visibilityProperty: true })) return false;
  const x = Math.min(window.innerWidth - 1, Math.max(0, rect.left + rect.width / 2));
  const y = Math.min(window.innerHeight - 1, Math.max(0, rect.top + rect.height / 2));
  // (a document without hit testing -- jsdom -- has no layers to be behind)
  const top = typeof document.elementFromPoint === "function" ? document.elementFromPoint(x, y) : anchor;
  return top !== null && (top === anchor || anchor.contains(top));
}

interface Box {
  readonly left: number;
  readonly top: number;
  readonly width: number;
  readonly height: number;
}

export function FeatureHint({
  id,
  title,
  body,
  okLabel,
  findAnchor,
}: {
  /** The hint's id (kept as seen): short, lower case. */
  id: string;
  title: string;
  body?: string;
  okLabel: string;
  /** The control, found from the probe rendered where the hint is mounted. */
  findAnchor: (probe: HTMLElement) => Element | null;
}) {
  const probeRef = useRef<HTMLSpanElement | null>(null);
  const anchorRef = useRef<Element | null>(null);
  const [open, setOpen] = useState(false);
  const [box, setBox] = useState<Box | null>(null);
  // a new look for the control after it went off screen while shown (its window sent behind another)
  const [round, setRound] = useState(0);
  // this copy's own token: the same hint in two windows is shown once
  const [owner] = useState(() => ({}));

  const dismiss = useCallback(() => {
    setOpen(false);
    markHintSeen(id);
    releaseHintSlot(owner);
  }, [id, owner]);
  // another copy put away (知道了 in another window): this one goes too
  useEffect(() => onHintSeen((seenId) => {
    if (seenId !== id) return;
    setOpen(false);
    releaseHintSlot(owner);
  }), [id, owner]);

  // decide: not seen yet, the control is laid out and in view for a moment, no other hint on screen
  useEffect(() => {
    let cancelled = false;
    let timer: number | undefined;
    void seenHints().then((already) => {
      if (cancelled || already.has(id)) return;
      timer = window.setTimeout(function tryShow() {
        if (cancelled || hintSeen(id)) return;
        const probe = probeRef.current;
        const anchor = probe ? findAnchor(probe) : null;
        if (!anchor || !anchorOnScreen(anchor) || !claimHintSlot(id, owner)) {
          timer = window.setTimeout(tryShow, 1500);
          return;
        }
        anchorRef.current = anchor;
        setOpen(true);
      }, SHOW_AFTER_MS);
    });
    return () => {
      cancelled = true;
      if (timer !== undefined) window.clearTimeout(timer);
      releaseHintSlot(owner);
    };
  }, [findAnchor, id, owner, round]);

  // follow the control while shown (a window dragged or resized); using it puts the hint away
  useLayoutEffect(() => {
    if (!open) return undefined;
    const anchor = anchorRef.current;
    if (!anchor) return undefined;
    let frame = 0;
    // While the canvas pans or zooms the hint steps aside and is placed again when the desk rests (canvas-zoom-perf
    
    // and a render of the hint every frame, while the button moved under the fingers). `hintfollow` in the
    // per-device legacy list follows it every frame again.
    const legacyFollow = canvasPerfLegacy("hintfollow");
    let asideForMotion = false;
    const follow = () => {
      if (!legacyFollow && canvasGestureActive()) {
        if (!asideForMotion) {
          asideForMotion = true;
          setBox(null);
        }
        frame = window.requestAnimationFrame(follow);
        return;
      }
      asideForMotion = false;
      if (!anchor.isConnected || !anchorOnScreen(anchor)) {
        // its window went behind another (or closed): the hint steps away, not seen, and looks again
        setOpen(false);
        setBox(null);
        releaseHintSlot(owner);
        setRound((n) => n + 1);
        return;
      }
      const rect = anchor.getBoundingClientRect();
      setBox((now) =>
        now && now.left === rect.left && now.top === rect.top && now.width === rect.width && now.height === rect.height
          ? now
          : { left: rect.left, top: rect.top, width: rect.width, height: rect.height },
      );
      frame = window.requestAnimationFrame(follow);
    };
    follow();
    const used = () => dismiss();
    const onKey = (event: KeyboardEvent) => {
      if (event.key === "Escape") dismiss();
    };
    anchor.addEventListener("click", used, true);
    window.addEventListener("keydown", onKey, true);
    return () => {
      window.cancelAnimationFrame(frame);
      anchor.removeEventListener("click", used, true);
      window.removeEventListener("keydown", onKey, true);
    };
  }, [dismiss, open, owner]);

  const probe = <span ref={probeRef} hidden aria-hidden="true" data-feature-hint-probe={id} />;
  if (!open || !box || typeof document === "undefined") return probe;
  // the card above the control, its right edge on the control's, kept inside the window
  const cardLeft = Math.max(8, Math.min(window.innerWidth - CARD_WIDTH - 8, box.left + box.width - CARD_WIDTH + RING_PAD));
  const cardBottom = window.innerHeight - box.top + RING_PAD + CARD_GAP;
  const arrowLeft = Math.max(16, Math.min(CARD_WIDTH - 16, box.left + box.width / 2 - cardLeft));
  return (
    <>
      {probe}
      {createPortal(
        <>
          <div
            className={styles.ring}
            aria-hidden="true"
            style={{ left: box.left - RING_PAD, top: box.top - RING_PAD, width: box.width + RING_PAD * 2, height: box.height + RING_PAD * 2 }}
          />
          <div className={styles.card} role="dialog" aria-label={title} data-testid={`feature-hint-${id}`} style={{ left: cardLeft, bottom: cardBottom, width: CARD_WIDTH }}>
            <p className={styles.title}>{title}</p>
            {body ? <p className={styles.body}>{body}</p> : null}
            <div className={styles.actions}>
              <button type="button" className={styles.ok} onClick={dismiss} data-testid={`feature-hint-${id}-ok`}>
                {okLabel}
              </button>
            </div>
            <span className={styles.arrow} style={{ left: arrowLeft }} aria-hidden="true" />
          </div>
        </>,
        document.body,
      )}
    </>
  );
}
