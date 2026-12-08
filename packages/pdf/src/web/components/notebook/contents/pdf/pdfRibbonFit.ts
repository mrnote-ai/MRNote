"use client";

/*!
 * MR Office - https://mroffice.ai
 * Copyright (C) 2026 MRNote. SPDX-License-Identifier: AGPL-3.0-only
 * Licensed under the GNU AGPL v3 with the additional terms in NOTICE.md.
 */
import { createContext, useContext } from "react";

import {
  nextOfficeRibbonFitStep,
  useOfficeRibbonFit,
  useOfficeRibbonFitOfElement,
  type OfficeRibbonFitAttributes,
  type OfficeRibbonFitStep,
} from "@mrnote/core/web/components/office-ribbon/officeRibbonFit.ts";


















/** The groups collapsed on the band now, by their collapse id. */
export const PdfRibbonFitContext = createContext<ReadonlySet<string>>(new Set());

export function usePdfRibbonGroupCollapsed(id: string | undefined): boolean {
  const collapsed = useContext(PdfRibbonFitContext);
  return id !== undefined && collapsed.has(id);
}

export const PDF_RIBBON_COLLAPSIBLE_ATTRIBUTE = "data-pdf-ribbon-collapsible";

/**
 * Office's middle scale: a group that names a compact form (`compact` on
 * PdfFoldingRibbonGroup) is drawn in it before it folds -- its frequent
 * commands on the band, the rest in its pane (Format Shape). Marked with
 * this attribute; the set of groups drawn compact goes through
 * PdfRibbonCompactContext.
 */
export const PDF_RIBBON_COMPACTABLE_ATTRIBUTE = "data-pdf-ribbon-compactable";

/** The groups drawn compact on the band now, by their collapse id. */
export const PdfRibbonCompactContext = createContext<ReadonlySet<string>>(new Set());

export function usePdfRibbonGroupCompact(id: string | undefined): boolean {
  const compact = useContext(PdfRibbonCompactContext);
  return id !== undefined && compact.has(id);
}

/** The PDF band's own attributes (the fit itself is the shared one,
 * officeRibbonFit). */
export const PDF_RIBBON_FIT_ATTRIBUTES: OfficeRibbonFitAttributes = Object.freeze({
  collapsible: PDF_RIBBON_COLLAPSIBLE_ATTRIBUTE,
  compactable: PDF_RIBBON_COMPACTABLE_ATTRIBUTE,
  collapsed: "data-pdf-ribbon-collapsed",
  compact: "data-pdf-ribbon-compact",
});

/**
 * The collapsed set of the band `element` is in, for a provider around a
 * portal into that band (PdfRibbonFitContext.Provider value): the native
 * text editor's Text Editing tab (useOfficeRibbonFitOfElement).
 */
export const usePdfRibbonFitOfElement = useOfficeRibbonFitOfElement;

export type PdfRibbonFitStep = OfficeRibbonFitStep;

/** The next step of the band's fit (nextOfficeRibbonFitStep). */
export const nextPdfRibbonFitStep = nextOfficeRibbonFitStep;

/**
 * The band's fit controller: the marker it attaches goes inside the band's
 * track; the set goes to PdfRibbonFitContext. Every tab starts open and is
 * fitted again from there.
 */
export function usePdfRibbonFit(activeTab: string): ReturnType<typeof useOfficeRibbonFit> {
  return useOfficeRibbonFit(activeTab, PDF_RIBBON_FIT_ATTRIBUTES);
}
