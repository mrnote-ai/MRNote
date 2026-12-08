/*!
 * MR Office - https://mroffice.ai
 * Copyright (C) 2026 MRNote. SPDX-License-Identifier: AGPL-3.0-only
 * Licensed under the GNU AGPL v3 with the additional terms in NOTICE.md.
 */
export const CANVAS_CHROME =
  "[data-testid='canvas-dock'], [data-testid='canvas-topbar'], .wm-canvas-zoom-chrome, [data-whiteboard-toolbar], [role='menu'], [role='dialog'], [data-radix-popper-content-wrapper]";







export const WINDOW_RESIZE_HANDLE_CLASS = "wm-window-resize";

/** react-rnd's `resizeHandleClasses`: every edge and corner of a window carries WINDOW_RESIZE_HANDLE_CLASS. */
export const WINDOW_RESIZE_HANDLE_CLASSES = {
  top: WINDOW_RESIZE_HANDLE_CLASS,
  right: WINDOW_RESIZE_HANDLE_CLASS,
  bottom: WINDOW_RESIZE_HANDLE_CLASS,
  left: WINDOW_RESIZE_HANDLE_CLASS,
  topRight: WINDOW_RESIZE_HANDLE_CLASS,
  bottomRight: WINDOW_RESIZE_HANDLE_CLASS,
  bottomLeft: WINDOW_RESIZE_HANDLE_CLASS,
  topLeft: WINDOW_RESIZE_HANDLE_CLASS,
} as const;

/** A window whole, its resize edges included: a press on any of it is the window's. */
export const CANVAS_WINDOW = `.wm-window, .${WINDOW_RESIZE_HANDLE_CLASS}`;






export const CANVAS_INK_HOLES = `${CANVAS_CHROME}, ${CANVAS_WINDOW}, .wm-minimized-tray, [data-workspace-sidebar]`;

/**
 * A clip path for a surface at `surface` that cuts holes where `holes` are (evenodd: the surface's rectangle, then
 * each hole's): the pointer goes through the holes to what is under them. Holes outside the surface are left out.
 */
export function clipPathWithHoles(surface: DOMRect, holes: readonly DOMRect[]): string {
  const round = (value: number) => Math.round(value * 10) / 10;
  let path = `M0 0H${round(surface.width)}V${round(surface.height)}H0Z`;
  // evenodd fills again where two holes overlap (a menu and the popper wrapper round it, a pen box over a window:
  
  const pieces: Box[] = [];
  for (const hole of holes) {
    const box: Box = {
      left: Math.max(0, hole.left - surface.left),
      top: Math.max(0, hole.top - surface.top),
      right: Math.min(surface.width, hole.right - surface.left),
      bottom: Math.min(surface.height, hole.bottom - surface.top),
    };
    if (box.right <= box.left || box.bottom <= box.top) continue;
    let rest: Box[] = [box];
    for (const placed of pieces) rest = rest.flatMap((part) => minus(part, placed));
    pieces.push(...rest);
  }
  for (const { left, top, right, bottom } of pieces) path += `M${round(left)} ${round(top)}H${round(right)}V${round(bottom)}H${round(left)}Z`;
  return `path(evenodd, "${path}")`;
}

interface Box {
  left: number;
  top: number;
  right: number;
  bottom: number;
}

/** What of `box` lies outside `cut`: up to four boxes (above, below, left, right of it). */
function minus(box: Box, cut: Box): Box[] {
  if (cut.right <= box.left || cut.left >= box.right || cut.bottom <= box.top || cut.top >= box.bottom) return [box];
  const out: Box[] = [];
  if (cut.top > box.top) out.push({ left: box.left, top: box.top, right: box.right, bottom: cut.top });
  if (cut.bottom < box.bottom) out.push({ left: box.left, top: cut.bottom, right: box.right, bottom: box.bottom });
  const top = Math.max(box.top, cut.top);
  const bottom = Math.min(box.bottom, cut.bottom);
  if (cut.left > box.left) out.push({ left: box.left, top, right: cut.left, bottom });
  if (cut.right < box.right) out.push({ left: cut.right, top, right: box.right, bottom });
  return out;
}
