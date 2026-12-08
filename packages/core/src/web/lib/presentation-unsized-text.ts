/*!
 * MR Office - https://mroffice.ai
 * Copyright (C) 2026 MRNote. SPDX-License-Identifier: AGPL-3.0-only
 * Licensed under the GNU AGPL v3 with the additional terms in NOTICE.md.
 */
/**
 * The size the editor draws a slide text block at when neither the block, its
 * runs nor its theme (or master) state one, in design px. One fact for the
 * editor and the deck written from the page: the server reads a byte copy of
 * this file (`presentation_unsized_text.json`) and states the size on each run
 * it writes, so PowerPoint draws such a box as the editor does, not at its own
 * 18 pt default (consistency recon K10).
 */
import source from "./presentation-unsized-text.json";

/** A body's (and any object's that is not a title placeholder) unstated size. */
export const UNSIZED_BODY_TEXT_PX: number = source.bodyPx;
/** A title placeholder's unstated size. */
export const UNSIZED_TITLE_TEXT_PX: number = source.titlePx;
