/*!
 * MR Office - https://mroffice.ai
 * Copyright (C) 2026 MRNote. SPDX-License-Identifier: AGPL-3.0-only
 * Licensed under the GNU AGPL v3 with the additional terms in NOTICE.md.
 */
/**
 * Whether a resize grip keeps a frame's proportions -- PowerPoint's rule, one for every editor's grips.
 *
 * A frame that locks its proportions (an icon, PowerPoint's SVG picture inserted from Insert > Icons, its Size
 * "Lock aspect ratio" on): a corner grip keeps them and Shift frees them; a side grip changes its one side, which
 * stretches it (Microsoft Support, "Change the size of a picture, shape, text box, or WordArt": the side handles
 * change one dimension; a corner keeps the proportions with the ratio locked). A frame that does not lock them keeps
 * them only while Shift is held.
 */
export function resizeKeepsAspect(grip: string, locked: boolean, shift: boolean): boolean {
  const corner = grip.length === 2;
  return locked ? corner && !shift : shift;
}
