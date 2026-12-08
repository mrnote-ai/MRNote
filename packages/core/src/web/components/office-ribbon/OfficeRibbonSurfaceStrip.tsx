/*!
 * MR Office - https://mroffice.ai
 * Copyright (C) 2026 MRNote. SPDX-License-Identifier: AGPL-3.0-only
 * Licensed under the GNU AGPL v3 with the additional terms in NOTICE.md.
 */
/**
 * One ribbon strip whose band anatomy (Home or Insert) follows the tab.
 *
 * Editors used to render `OfficeHomeRibbonStrip` for some tabs and
 * `OfficeInsertRibbonStrip` for others. Those are two component types at
 * the same place, so crossing from a Home-anatomy tab to an Insert-anatomy
 * one unmounted the whole strip (its scroller, observers and every panel
 * inside it) and mounted it again: on an iPad each such tab change paid
 * for inserting the full panel DOM. Here the wrapper and the strip stay
 * mounted; only the wrapper's skin (class, data attributes, band height)
 * changes with the surface. The DOM and test ids are those of the two
 * strips it replaces.
 */

import { type CSSProperties, useCallback, useMemo, useRef, useState } from "react";

import {
  OfficeRibbonStrip,
  type OfficeRibbonStripProps,
} from "./OfficeRibbonChassis";
import type { OfficeHomeRibbonDensity } from "./OfficeHomeRibbon";
import { useEmptyRibbonGroupMarks } from "./OfficeInsertRibbon";
import {
  officeRibbonGroupIconMarkup,
  renderOfficeRibbonFoldedGroup,
} from "./OfficeRibbonGroupFold";
import { useOfficeRibbonFit } from "./officeRibbonFit";
import {
  OfficeRibbonFoldContext,
  type OfficeRibbonFold,
} from "./officeRibbonFoldContext";

import homeStyles from "./OfficeHomeRibbon.module.css";
import insertStyles from "./OfficeInsertRibbon.module.css";

export type OfficeRibbonSurface = "home" | "insert";

/** A group no wider open than about a large button and a half never folds:
 * folding it frees nothing (officeRibbonFit `minimumOpenWidth`). */
const MINIMUM_FOLDING_GROUP_WIDTH = 96;

function classes(...values: Array<string | false | null | undefined>): string {
  return values.filter(Boolean).join(" ");
}

export function OfficeRibbonSurfaceStrip({
  surface,
  density = "office",
  bandHeight = 100,
  className,
  foldGroups = false,
  children,
  ...props
}: OfficeRibbonStripProps & {
  /** Fold the tab's groups, the furthest along first, into one button each
   * when they do not fit the band (officeRibbonFit), as Office scales its
   * ribbon, instead of running them past its edge. */
  foldGroups?: boolean;
  surface: OfficeRibbonSurface;
  /** Home anatomy only (OfficeHomeRibbonStrip `density`). */
  density?: OfficeHomeRibbonDensity;
  /** Insert anatomy only (OfficeInsertRibbonStrip `bandHeight`). */
  bandHeight?: number;
  className?: string;
}) {
  const home = surface === "home";
  // The Insert anatomy hides its groups that hold no control; the marks
  // cost nothing on a Home band, which has no rule for them.
  const surfaceRef = useRef<HTMLDivElement | null>(null);
  useEmptyRibbonGroupMarks(surfaceRef);
  const singleLine = false;
  const folds = foldGroups && !singleLine;
  // Each group's icon, read as it folds: the band reads nothing of its
  // groups at a render, only at a fit.
  const [icons] = useState(() => new Map<string, string>());
  const onCollapse = useCallback(
    (group: HTMLElement, id: string) => {
      const markup = officeRibbonGroupIconMarkup(group);
      if (markup) icons.set(id, markup);
    },
    [icons],
  );
  const fitOptions = useMemo(
    () => ({ minimumOpenWidth: MINIMUM_FOLDING_GROUP_WIDTH, onCollapse }),
    [onCollapse],
  );
  const { attachMarker, collapsed, compacted } = useOfficeRibbonFit(
    props.activeTab,
    undefined,
    fitOptions,
  );
  const fold = useMemo<OfficeRibbonFold | null>(
    () =>
      folds ? { collapsed, compacted, icons, render: renderOfficeRibbonFoldedGroup } : null,
    [collapsed, compacted, folds, icons],
  );
  return (
    <div
      ref={surfaceRef}
      className={classes(home ? homeStyles.surface : insertStyles.surface, className)}
      data-office-home-density={home ? density : undefined}
      data-office-insert-surface={home ? undefined : "true"}
      data-testid={
        props.testIdPrefix
          ? `${props.testIdPrefix}-${home ? "home" : "insert"}-surface`
          : undefined
      }
      style={
        home
          ? undefined
          : ({ "--office-insert-band-height": `${bandHeight}px` } as CSSProperties)
      }
    >
      <OfficeRibbonStrip {...props}>
        {folds ? (
          <span
            ref={attachMarker}
            hidden
            aria-hidden="true"
            data-office-ribbon-fit-marker=""
          />
        ) : null}
        <OfficeRibbonFoldContext.Provider value={fold}>
          {children}
        </OfficeRibbonFoldContext.Provider>
      </OfficeRibbonStrip>
    </div>
  );
}
