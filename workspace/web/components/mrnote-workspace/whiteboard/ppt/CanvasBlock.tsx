"use client";








/*!
 * MR Office - https://mroffice.ai
 * Copyright (C) 2026 MRNote. SPDX-License-Identifier: AGPL-3.0-only
 * Licensed under the GNU AGPL v3 with the additional terms in NOTICE.md.
 */
import { useEffect, useLayoutEffect, useMemo, useRef, useState, type CSSProperties } from "react";
import { useTranslations } from "next-intl";

import { PresentationBlockView } from "@/components/notebook/contents/presentation/PresentationBlockView";
import { presentationTextVisualLayout } from "@/components/notebook/contents/presentation/PresentationTextVisual";
import { defaultPresentationTheme } from "@/lib/presentation-theme";
import type { BoardElement } from "@/lib/mrnote-workspace/whiteboard/model";
import { blockWords, elementBlock } from "@/lib/mrnote-workspace/whiteboard/ppt/block-element";
import { iconColor, isIconBlock, isPictureBlock } from "@/lib/mrnote-workspace/whiteboard/ppt/picture";
import { canvasImageUrl } from "@/lib/mrnote-workspace/whiteboard/client";
import { EMU_PER_PX } from "@/lib/mrnote-workspace/whiteboard/ppt/canvas-deck-host";
import { emptyPlaceholderPromptBlock, layoutPlaceholderPrompt } from "@/lib/presentation/text-editing-host";
import { smartArtLabelAtDrawnSize, textBlockDrawsInsets, textBlockInsetsCss } from "@/lib/presentation/text-layout-css";
import { blockWritingBoxChanged, publishBlockWritingBox } from "@/lib/mrnote-workspace/whiteboard/ppt/writing-box";
import type { PresentationBlock, PresentationTextBlock } from "@/components/console/editor/native-document/documentCommands";

const THEME = defaultPresentationTheme();

/** A SmartArt label or a Name and Title box: the shapes PowerPoint shows "[Text]" in while they are empty. */
function isSmartArtPromptSlot(block: PresentationBlock): boolean {
  const record = block as unknown as Record<string, unknown>;
  return record.smartArtRole === "label" || typeof record.smartArtTitleIndex === "number";
}

/**
 * Where a picture or icon block's drawing comes from (CANVAS-PPT-PORT P3): the block keeps no `src` -- a picture's is
 * its attachment's address, an icon's the library's SVG in its Graphics Fill (the deck's own Insert > Icons drawing,
 * `officeIconSvg`). Undefined for any other block; null while it is being found.
 */
function useBlockSource(element: BoardElement): string | null | undefined {
  const picture = isPictureBlock(element);
  const icon = isIconBlock(element);
  const attachment = picture ? String(element.data.attachment ?? "") : "";
  const iconId = icon ? String(element.data.icon ?? "") : "";
  const color = icon ? iconColor(element) : "";
  const [source, setSource] = useState<{ key: string; src: string } | null>(null);
  const key = picture ? `a:${attachment}` : icon ? `i:${iconId}:${color}` : "";
  useEffect(() => {
    if (!key) return undefined;
    let live = true;
    const found = picture
      ? canvasImageUrl(attachment)
      : Promise.all([import("@/lib/office-icons/catalog"), import("@/lib/office-icons/icon-svg")]).then(([catalog, svg]) => {
          const entry = catalog.officeIconCatalog().find((each) => each.id === iconId);
          const markup = entry ? svg.officeIconSvg(entry, color) : null;
          if (!markup) throw new Error("icon");
          return `data:image/svg+xml;charset=utf-8,${encodeURIComponent(markup)}`;
        });
    void found.then((src) => {
      if (live) setSource({ key, src });
    }).catch(() => undefined);
    return () => {
      live = false;
    };
  }, [attachment, color, iconId, key, picture]);
  if (!key) return undefined;
  return source?.key === key ? source.src : null;
}

/** An empty SmartArt shape's "[Text]" prompt as the deck fits it in its shape (null: not an empty prompt slot). */
function promptBlock(element: BoardElement, t: (key: string) => string): PresentationBlock | null {
  const own = elementBlock(element);
  if (!own || !isSmartArtPromptSlot(own) || blockWords(element) !== "") return null;
  const [, , w, h] = element.xywh;
  const sized = { ...own, width: Math.round(w * EMU_PER_PX), height: Math.round(h * EMU_PER_PX) } as PresentationBlock;
  const prompt = layoutPlaceholderPrompt(sized, t);
  return prompt ? (emptyPlaceholderPromptBlock(sized as PresentationTextBlock, prompt) as PresentationBlock) : null;
}

const promptSize = (block: PresentationBlock | null): number | null => {
  const size = ((block as unknown as { style?: { fontSize?: unknown } } | null)?.style ?? {}).fontSize;
  return typeof size === "number" && size > 0 ? size : null;
};

/** A prompt block drawn at `size` (its paragraphs' own sizes too). */
function promptAt(block: PresentationBlock, size: number): PresentationBlock {
  const record = block as unknown as Record<string, unknown>;
  const style = (record.style ?? {}) as Record<string, unknown>;
  const paragraphs = (record.paragraphs as Record<string, unknown>[] | undefined)?.map((paragraph) => {
    const own = paragraph.style as Record<string, unknown> | undefined;
    return own && typeof own.fontSize === "number" ? { ...paragraph, style: { ...own, fontSize: size } } : paragraph;
  });
  return { ...record, style: { ...style, fontSize: size }, ...(paragraphs ? { paragraphs } : {}) } as unknown as PresentationBlock;
}

/** How long a picture's box holds still before its block is told the new frame (a resize sends a size a frame). */
const FRAME_SETTLE_MS = 140;

export default function CanvasBlock({ element, promptSiblings, promptHidden, fitScale }: {
  element: BoardElement;
  

  promptSiblings?: () => readonly BoardElement[];
  /** The graphic is not being worked on (nothing of it selected): its empty shapes are drawn empty, as a show or a
   *  file has them -- PowerPoint shows "[Text]" while the graphic is being edited only. */
  promptHidden?: boolean;
  


  fitScale?: number | null;
}) {
  const source = useBlockSource(element);
  const [, , w, h] = element.xywh;
  const t = useTranslations("console-notebooks");
  const prompt = useMemo(() => {
    const own = promptHidden ? null : promptBlock(element, t);
    if (!own) return null;
    // the graphic's one size, its prompts fitted with its words (PowerPoint's): the label's own size at that scale
    const labelSize = ((elementBlock(element) as unknown as { style?: { fontSize?: unknown } } | null)?.style ?? {}).fontSize;
    if (typeof fitScale === "number" && typeof labelSize === "number" && labelSize > 0) return promptAt(own, Math.max(1, Math.round(labelSize * fitScale * 100) / 100));
    // one size for the graphic: the smallest any of its empty shapes fits the prompt at
    let size = promptSize(own);
    for (const sibling of promptSiblings?.() ?? []) {
      if (sibling.id === element.id) continue;
      const each = promptSize(promptBlock(sibling, t));
      if (each !== null && (size === null || each < size)) size = each;
    }
    return size !== null ? promptAt(own, size) : own;
  }, [element, fitScale, promptHidden, promptSiblings, t]);
  const block = useMemo(() => {
    if (prompt) return prompt;
    const own = elementBlock(element);
    return own && typeof fitScale === "number" && fitScale < 1 ? smartArtLabelAtDrawnSize(own, fitScale) : own;
  }, [element, fitScale, prompt]);
  const bounds = useMemo(() => ({ width: Math.max(1, w), height: Math.max(1, h) }), [w, h]);
  const icon = isIconBlock(element);
  // A picture's frame, as its block is told it, follows the box once the box has stopped changing. The picture is
  // drawn by percentages of its box, so it stretches with every frame of a resize whatever the block says; telling
  // the block each in-between size had the deck's renderer draw the picture again on every move, and on a busy page
  // those drawings fell behind the hand and went on after it let go -- the resize played once more along its own
  
  // stretched to the box's proportions).
  const [settled, setSettled] = useState<readonly [number, number]>([w, h]);
  useEffect(() => {
    if (settled[0] === w && settled[1] === h) return undefined;
    const timer = window.setTimeout(() => setSettled([w, h]), FRAME_SETTLE_MS);
    return () => window.clearTimeout(timer);
  }, [h, settled, w]);
  // the frame the block is told: the box itself, or a picture's settled one (so a picture's block does not change,
  // and is not drawn again, while its box is being resized)
  const [frameW, frameH] = typeof source === "string" && !icon ? settled : [w, h];
  const drawn = useMemo(() => {
    if (!block) return block;
    // a picture or an icon drawn in its frame, stretched with it as the deck draws one (CroppedImageContent fills a
    // block that has a frame; PowerPoint's side handle stretches a picture): without a frame of its own the block's
    
    
    // its top part -- "图片大小只与宽有关，与长无关")
    if (typeof source === "string") {
      return { ...block, src: source, left: 0, top: 0, width: Math.round(Math.max(1, frameW) * EMU_PER_PX), height: Math.round(Math.max(1, frameH) * EMU_PER_PX) } as PresentationBlock;
    }
    // a shape's own size: its preset is worked out at it (a block without one is a 100 px square, stretched to the box:
    
    return block.type === "shape" ? ({ ...block, width: Math.round(Math.max(1, frameW) * EMU_PER_PX), height: Math.round(Math.max(1, frameH) * EMU_PER_PX) } as PresentationBlock) : block;
  }, [block, frameH, frameW, source]);
  // how its words are laid out, for the editor that writes them in place (ppt/writing-box): read from the deck's own
  // text layout when the writing begins, never worked out twice for a block nobody writes in
  const laid = useRef<{ drawn: PresentationBlock | null; bounds: { width: number; height: number } }>({ drawn: null, bounds });
  // a shape's words stand in the area its renderer gives them (its preset's text rectangle and the body's margins:
  // PresentationCanvasShapeBlock), not in the whole box: that area as it was last drawn with words, in box units
  const host = useRef<HTMLDivElement | null>(null);
  const shapeTextArea = useRef<{ top: number; right: number; bottom: number; left: number } | null>(null);
  // kept after each drawing; a drawing that changed (a resize, a format) has whoever writes in it read again
  useLayoutEffect(() => {
    const before = laid.current;
    laid.current = { drawn: drawn ?? null, bounds };
    const node = host.current;
    const area = node?.querySelector<HTMLElement>(".presentation-shape-text");
    if (node && area && drawn?.type === "shape" && (area.textContent ?? "").trim()) {
      // on screen when the shape is not turned (exact, the board's zoom divided out); in layout space (offsets,
      // whole pixels) when it is: its item's rotation turns every box on screen, and offsets no transform touches
      const turned = typeof element.data.rotation === "number" && element.data.rotation % 360 !== 0;
      const outer = node.getBoundingClientRect();
      const inner = area.getBoundingClientRect();
      const scale = node.offsetWidth ? outer.width / node.offsetWidth : 0;
      let left = 0;
      let top = 0;
      let at: HTMLElement | null = area;
      while (at && at !== node) {
        left += at.offsetLeft;
        top += at.offsetTop;
        const parent: Element | null = at.offsetParent;
        at = parent instanceof HTMLElement && node.contains(parent) ? parent : null;
      }
      // (a box not laid out yet -- a hidden window -- measures nothing: the last area stays)
      if (node.offsetWidth > 0 && node.offsetHeight > 0 && (!turned ? scale > 0 : at === node || area.offsetParent === node)) {
        const next = !turned
          ? { top: (inner.top - outer.top) / scale, right: (outer.right - inner.right) / scale, bottom: (outer.bottom - inner.bottom) / scale, left: (inner.left - outer.left) / scale }
          : { top, right: node.offsetWidth - left - area.offsetWidth, bottom: node.offsetHeight - top - area.offsetHeight, left };
        const was = shapeTextArea.current;
        shapeTextArea.current = next;
        if (!was || Object.keys(next).some((key) => Math.abs(next[key as keyof typeof next] - was[key as keyof typeof was]) > 0.5)) blockWritingBoxChanged(element.id);
      }
    }
    if (before.drawn !== (drawn ?? null) || before.bounds !== bounds) blockWritingBoxChanged(element.id);
  });
  useLayoutEffect(
    () =>
      publishBlockWritingBox(element.id, () => {
        const { drawn: now, bounds: box } = laid.current;
        if (!now || (now.type !== "text" && now.type !== "shape")) return null;
        const text = presentationTextVisualLayout(now, box, undefined, undefined, THEME).textStyle as CSSProperties;
        const out: CSSProperties = {};
        for (const key of ["fontFamily", "lineHeight", "letterSpacing", "fontKerning", "fontFeatureSettings", "fontVariantEastAsian", "wordSpacing"] as const) {
          if (text[key] !== undefined && text[key] !== null) (out as Record<string, unknown>)[key] = text[key];
        }
        const area = now.type === "shape" ? shapeTextArea.current : null;
        if (area) {
          
          // 12 px to the left and on one line fewer than they are drawn, in the board's 8 px margin)
          return { ...out, padding: `${area.top}px ${area.right}px ${area.bottom}px ${area.left}px`, boxSizing: "border-box" };
        }
        return textBlockDrawsInsets(now) ? { ...out, ...textBlockInsetsCss(now), boxSizing: "border-box" } : out;
      }),
    [element.id],
  );
  if (!block || !drawn) return null;
  // a picture or icon whose drawing is still being found: the board's pending picture
  if (source === null) return <span data-board-block={block.type} data-pending="" style={{ position: "absolute", inset: 0, background: "rgb(0 0 0 / 0.04)", borderRadius: 4 }} aria-hidden="true" />;
  return (
    <div ref={host} data-board-block={block.type} data-smartart-prompt={prompt ? "" : undefined} style={{ position: "absolute", inset: 0 }}>
      <PresentationBlockView block={drawn} bounds={bounds} theme={THEME} fillParent staticMedia showAnimations={false} />
    </div>
  );
}
