"use client";

/*!
 * MR Office - https://mroffice.ai
 * Copyright (C) 2026 MRNote. SPDX-License-Identifier: AGPL-3.0-only
 * Licensed under the GNU AGPL v3 with the additional terms in NOTICE.md.
 */
import { createContext, type ReactNode } from "react";

/** What a band that folds its groups (OfficeRibbonSurfaceStrip
 * `foldGroups`, officeRibbonFit) gives the groups on it. */
export interface OfficeRibbonFold {
  /** The groups folded now, by their fold id. */
  readonly collapsed: ReadonlySet<string>;
  /** The groups drawn in their compact form now, by their fold id (a group
   * that has one: OfficeRibbonGroup `compactable`). */
  readonly compacted?: ReadonlySet<string>;
  /** Each folded group's own first icon (markup), read from the group as it
   * was drawn open the moment before it folded. */
  readonly icons: ReadonlyMap<string, string>;
  /** A folded group's button and its panel; `renderOpen` draws the group as
   * the band would, for the panel. */
  readonly render: (group: {
    readonly id: string;
    readonly label: string;
    /** The group's own first icon, as it was last drawn open (markup), or
     * null when it had none. */
    readonly icon: string | null;
    readonly testId?: string;
    readonly renderOpen: () => ReactNode;
  }) => ReactNode;
}

/** Null where groups do not fold: a band that does not, and the panel of a
 * folded group (the group drawn open there is not folded again). */
export const OfficeRibbonFoldContext = createContext<OfficeRibbonFold | null>(null);
