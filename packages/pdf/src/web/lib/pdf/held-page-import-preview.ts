/*!
 * MR Office - https://mroffice.ai
 * Copyright (C) 2026 MRNote. SPDX-License-Identifier: AGPL-3.0-only
 * Licensed under the GNU AGPL v3 with the additional terms in NOTICE.md.
 */
import { loadCompatiblePdfJs, PDF_JS_DOCUMENT_ASSETS } from "@mrnote/core/web/lib/pdf/pdfjs-runtime.ts";
import type { PdfOcrRun } from "./ocr-text-layer";
import { readPdfTextContent } from "./text-box-extract";

/** One page of a file imported (or set in place of a page) and held for
 * Save (AutoSave off): what the reader shows of it until the saved file
 * carries it. Its size is in points, as the page's own. */
export interface PdfHeldImportedPagePreview {
  readonly width: number;
  readonly height: number;
  /** The page drawn, as an image the reader shows in its place. */
  readonly image: string;
  /** The page's own text, each run where the page draws it (the shape a
   * scanned page's recognised text has, lib/pdf/ocr-text-layer): the picture
   * has no words to select or copy until Save writes the page, so nothing
   * that works from a page's text found any on a page just brought in.
   * Absent when the page's text could not be read; empty for a page without
   * text (a scan). */
  readonly text?: readonly PdfOcrRun[];
}

type TextItemLike = { str?: unknown; transform?: unknown; width?: unknown; height?: unknown };

/** The runs of pdf.js text items on a page whose viewport at scale 1 has
 * `viewportTransform`, `pageWidth` and `pageHeight`: each run's box in page
 * fractions from the top left, as the reader's text layers place text. A
 * turned run is given the upright box around it. */
export function pdfHeldImportedPageTextRuns(
  items: readonly unknown[],
  viewportTransform: readonly number[],
  pageWidth: number,
  pageHeight: number,
): PdfOcrRun[] {
  if (!(pageWidth > 0) || !(pageHeight > 0) || viewportTransform.length < 6) return [];
  const [a, b, c, d, e, f] = viewportTransform as [number, number, number, number, number, number];
  const runs: PdfOcrRun[] = [];
  for (const raw of items) {
    const item = raw as TextItemLike | null;
    const text = typeof item?.str === "string" ? item.str : "";
    const m = Array.isArray(item?.transform) ? (item.transform as unknown[]) : null;
    if (!text.trim() || !m || m.length < 6 || !m.slice(0, 6).every((n) => typeof n === "number" && Number.isFinite(n))) {
      continue;
    }
    const [m0, m1, m2, m3, m4, m5] = m as [number, number, number, number, number, number];
    // The item's text matrix in the viewport's (screen) space.
    const t0 = a * m0 + c * m1;
    const t1 = b * m0 + d * m1;
    const t2 = a * m2 + c * m3;
    const t3 = b * m2 + d * m3;
    const x = a * m4 + c * m5 + e;
    const y = b * m4 + d * m5 + f;
    const itemWidth = typeof item?.width === "number" && Number.isFinite(item.width) ? Math.abs(item.width) : 0;
    const itemHeight = typeof item?.height === "number" && Number.isFinite(item.height) ? Math.abs(item.height) : 0;
    const width = itemWidth * Math.hypot(a, b);
    const height = Math.hypot(t2, t3) || itemHeight * Math.hypot(c, d);
    if (!(width > 0) || !(height > 0)) continue;
    // (x, y) is where the run's baseline starts; the run goes along `along`
    // and its letters rise along `up`, four fifths above the baseline and one
    // fifth below (what the reader's own layer assumes of a face it has no
    // metrics for).
    const angle = Math.atan2(t1, t0);
    const along = [Math.cos(angle), Math.sin(angle)] as const;
    const up = [Math.sin(angle), -Math.cos(angle)] as const;
    const corners = [[0, 0.8], [0, -0.2], [1, 0.8], [1, -0.2]].map(([run, rise]) => [
      x + along[0] * width * run! + up[0] * height * rise!,
      y + along[1] * width * run! + up[1] * height * rise!,
    ] as const);
    const clamp = (value: number) => Math.min(1, Math.max(0, value));
    const x0 = clamp(Math.min(...corners.map((corner) => corner[0])) / pageWidth);
    const x1 = clamp(Math.max(...corners.map((corner) => corner[0])) / pageWidth);
    const y0 = clamp(Math.min(...corners.map((corner) => corner[1])) / pageHeight);
    const y1 = clamp(Math.max(...corners.map((corner) => corner[1])) / pageHeight);
    if (x1 <= x0 || y1 <= y0) continue;
    runs.push({ text, bbox: [x0, y0, x1, y1] });
  }
  return runs;
}

/** What `renderPdfHeldPagePreview` reads of a pdf.js page. */
type PreviewPage = Parameters<typeof readPdfTextContent>[0] & {
  getViewport(options: { scale: number }): { width: number; height: number; transform: number[] };
  render(options: { canvas: HTMLCanvasElement; canvasContext: CanvasRenderingContext2D; viewport: unknown;
    annotationMode?: number }): { promise: Promise<unknown> };
};

/** One pdf.js page drawn for the reader, with its words: a page of a file
 * being imported, or a page of the open file a held copy shows again. */
export async function renderPdfHeldPagePreview(
  page: unknown,
  scale = 1.5,
  options?: Readonly<{
    /** Only the page's own content, no annotation's appearance (pdf.js
     * AnnotationMode.DISABLE): for a page whose annotations the reader
     * draws itself. */
    withoutAnnotations?: boolean;
  }>,
): Promise<PdfHeldImportedPagePreview> {
  const source = page as PreviewPage;
  const base = source.getViewport({ scale: 1 });
  const viewport = source.getViewport({ scale });
  const canvas = document.createElement("canvas");
  canvas.width = Math.max(1, Math.round(viewport.width));
  canvas.height = Math.max(1, Math.round(viewport.height));
  const context = canvas.getContext("2d");
  if (!context) throw new Error("The page could not be drawn.");
  context.fillStyle = "#fff";
  context.fillRect(0, 0, canvas.width, canvas.height);
  await source.render({ canvas, canvasContext: context, viewport,
    ...(options?.withoutAnnotations ? { annotationMode: 0 } : {}) }).promise;
  let text: PdfOcrRun[] | undefined;
  try {
    const content = await readPdfTextContent(source);
    text = pdfHeldImportedPageTextRuns(
      Array.isArray(content?.items) ? (content.items as unknown[]) : [],
      base.transform, base.width, base.height,
    );
  } catch {
    // The page is still shown and written; only its words are not offered until Save.
    text = undefined;
  }
  const preview = Object.freeze({
    width: base.width, height: base.height, image: canvas.toDataURL("image/png"),
    ...(text ? { text: Object.freeze(text) } : {}),
  });
  canvas.width = 0;
  canvas.height = 0;
  return preview;
}

/** The pages `pageIndices` (0-based) of `bytes`, drawn for the reader. */
export async function renderPdfHeldImportPreviews(
  bytes: Uint8Array,
  pageIndices: readonly number[],
  scale = 1.5,
): Promise<PdfHeldImportedPagePreview[]> {
  const pdfjs = await loadCompatiblePdfJs();
  const task = pdfjs.getDocument({ data: Uint8Array.from(bytes), ...PDF_JS_DOCUMENT_ASSETS });
  const document_ = await task.promise;
  try {
    const previews: PdfHeldImportedPagePreview[] = [];
    for (const index of pageIndices) {
      previews.push(await renderPdfHeldPagePreview(await document_.getPage(index + 1), scale));
    }
    return previews;
  } finally {
    await document_.destroy().catch(() => undefined);
  }
}
