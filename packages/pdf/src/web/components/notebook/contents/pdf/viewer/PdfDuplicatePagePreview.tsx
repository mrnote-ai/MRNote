"use client";

/*!
 * MR Office - https://mroffice.ai
 * Copyright (C) 2026 MRNote. SPDX-License-Identifier: AGPL-3.0-only
 * Licensed under the GNU AGPL v3 with the additional terms in NOTICE.md.
 */
import { memo, useEffect, useState } from "react";
import type { PDFDocumentProxy } from "pdfjs-dist";

import { renderPdfHeldPagePreview, type PdfHeldImportedPagePreview } from "../../../../../lib/pdf/held-page-import-preview";

import { PdfHeldPageTextLayer } from "./PdfHeldPageTextLayer";

type PageReader = (document: PDFDocumentProxy) => Promise<unknown> | null;

/** One reader per page, so a page drawn again is asked only when its
 * document (or size) changes. */
const duplicatePageReaders = new Map<number, PageReader>();

/**
 * A copy of a page (Duplicate), before the file has it: the page it copies,
 * drawn again with its words.
 *
 * The copy is a row of the page's record until a save writes it into the
 * file, so the reader has no pdf.js page of it and showed an empty sheet with
 * one line, "Copy of page N". The page it copies is in the open file: it is
 * drawn here the way a page held for Save is (a picture and its text runs,
 * lib/pdf/held-page-import-preview), so the copy reads as the page it is and
 * its words can be selected and copied. Like a held page's, they are no text
 * layer of the file's pages and take no mark.
 */
export const PdfDuplicatePagePreview = memo(function PdfDuplicatePagePreview({
  pdfDoc,
  pageNumber,
  sizeKey,
}: {
  pdfDoc: PDFDocumentProxy | null;
  /** The page of the open file the copy shows. */
  pageNumber: number;
  sizeKey: number | string;
}) {
  let readPage = duplicatePageReaders.get(pageNumber);
  if (!readPage) duplicatePageReaders.set(pageNumber, (readPage = (document) => document.getPage(pageNumber)));
  return (
    <PdfFilePagePicture
      pdfDoc={pdfDoc}
      pageKey={`page:${pageNumber}`}
      readPage={readPage}
      sizeKey={sizeKey}
      testId="pdf-duplicate-page-preview"
    />
  );
});

/** A page of the open file drawn as a picture with its words (a held page's
 * way). While another document's drawing of the same page is made, the one
 * before stays up: the page does not go blank between two revisions. */
function PdfFilePagePicture({
  pdfDoc,
  pageKey,
  readPage,
  sizeKey,
  testId,
}: {
  pdfDoc: PDFDocumentProxy | null;
  pageKey: string;
  readPage: PageReader;
  sizeKey: number | string;
  testId: string;
}) {
  const [preview, setPreview] = useState<Readonly<{
    of: string; document: PDFDocumentProxy; page: PdfHeldImportedPagePreview }> | null>(null);
  useEffect(() => {
    if (!pdfDoc) return;
    let cancelled = false;
    void (async () => {
      try {
        const source = readPage(pdfDoc);
        if (!source) throw new Error("The open file does not hold the page.");
        const page = await renderPdfHeldPagePreview(await source);
        if (!cancelled) setPreview({ of: `${pdfDoc.fingerprints?.[0] ?? ""}:${pageKey}`, document: pdfDoc, page });
      } catch {
        // The sheet (a copy's "Copy of page N" line with it) stands, as before.
        if (!cancelled) setPreview(null);
      }
    })();
    return () => {
      cancelled = true;
    };
  }, [pageKey, pdfDoc, readPage]);
  const shown = preview && pdfDoc && preview.of === `${pdfDoc.fingerprints?.[0] ?? ""}:${pageKey}` ? preview : null;
  if (!shown) return null;
  return (
    <>
      {/* eslint-disable-next-line @next/next/no-img-element -- a page drawn in this tab */}
      <img
        src={shown.page.image}
        alt=""
        draggable={false}
        data-testid={testId}
        style={{ position: "absolute", inset: 0, width: "100%", height: "100%", objectFit: "contain", pointerEvents: "none" }}
      />
      {shown.page.text?.length ? (
        <PdfHeldPageTextLayer
          runs={shown.page.text}
          pageWidth={shown.page.width}
          pageHeight={shown.page.height}
          sizeKey={sizeKey}
        />
      ) : null}
    </>
  );
}
