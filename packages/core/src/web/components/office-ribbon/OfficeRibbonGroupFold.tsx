"use client";

/*!
 * MR Office - https://mroffice.ai
 * Copyright (C) 2026 MRNote. SPDX-License-Identifier: AGPL-3.0-only
 * Licensed under the GNU AGPL v3 with the additional terms in NOTICE.md.
 */
import { LayoutGrid } from "lucide-react";

import { OfficeHomeMenuTrigger } from "./OfficeHomeRibbon";
import type { OfficeRibbonFold } from "./officeRibbonFoldContext";
import { OfficeRibbonGroupFlyout } from "./OfficeRibbonGroupFlyout";

/** The icon a folded group's button shows: the group's own first command
 * icon, as markup (a chevron, a launcher and a gallery's tiny swatch are no
 * icon). Read once, as the group folds (officeRibbonFit `onCollapse`). */
export function officeRibbonGroupIconMarkup(group: HTMLElement): string | null {
  for (const svg of Array.from(group.querySelectorAll<SVGSVGElement>("button svg"))) {
    if (svg.closest(".office-ribbon-group-launcher")) continue;
    const box = svg.getBoundingClientRect();
    if (box.width >= 14 && box.height >= 14) return svg.outerHTML;
  }
  return null;
}

/**
 * A folded group as the band draws it (officeRibbonFit): a large menu
 * button with the group's own icon and name -- the large command every
 * editor already draws, so it wears that editor's face -- and the group in a
 * panel under it.
 */
export const renderOfficeRibbonFoldedGroup: OfficeRibbonFold["render"] = ({
  label,
  icon,
  testId,
  renderOpen,
}) => (
  <OfficeRibbonGroupFlyout
    label={label}
    testId={testId}
    renderTrigger={({ open, buttonRef, onClick, testId: triggerTestId }) => (
      <OfficeHomeMenuTrigger
        ref={buttonRef}
        variant="large"
        hasMenuIndicator
        active={open}
        aria-expanded={open}
        aria-haspopup="dialog"
        data-office-ribbon-fold-trigger=""
        icon={
          icon ? (
            <span
              className="office-ribbon-group-fold-icon"
              // The group's own icon, as the band drew it (OfficeRibbonGroup
              // reads it from the DOM it rendered): markup of this page.
              dangerouslySetInnerHTML={{ __html: icon }}
            />
          ) : (
            <LayoutGrid size={24} />
          )
        }
        label={label}
        displayLabel={label}
        onClick={onClick}
        testId={triggerTestId}
      />
    )}
  >
    {renderOpen()}
  </OfficeRibbonGroupFlyout>
);
