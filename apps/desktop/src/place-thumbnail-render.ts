/*!
 * MR Office - https://mroffice.ai
 * Copyright (C) 2026 MRNote. SPDX-License-Identifier: AGPL-3.0-only
 * Licensed under the GNU AGPL v3 with the additional terms in NOTICE.md.
 */
/**
 * A document's picture for the sidebar's places tree: the system's thumbnail
 * of its first page, else the picture an Office file carries. Shared by MR
 * Note Classic's places (./classic/places-ipc.ts) and the online app's
 * Locations (./locations-ipc.ts); the path it is given was checked by the
 * caller (./classic/place-thumbnails.ts).
 */

import { nativeImage, type NativeImage } from "electron";

import { documentThumbnail } from "./classic/document-thumbnail";

/** Whether a picture is one flat colour: the blank thumbnail python-docx's and
 * python-pptx's templates carry into every file made from them. */
function blankPicture(image: NativeImage): boolean {
  const small = image.resize({ width: 16, height: 16 });
  const pixels = small.toBitmap();
  if (pixels.length < 4) return true;
  for (let at = 4; at < pixels.length; at += 1) {
    if (Math.abs(pixels[at]! - pixels[at % 4]!) > 6) return false;
  }
  return true;
}

/** A document's first page as a PNG data URL at most ``px`` on its longer
 * side: the system's thumbnail (Quick Look on macOS, the shell's on Windows;
 * none on Linux), else the picture an Office file carries (docProps/thumbnail,
 * when it is not a template's blank one). */
export async function renderPlaceThumbnail(real: string, px: number): Promise<string | null> {
  let image: NativeImage | null = null;
  if (process.platform === "darwin" || process.platform === "win32") {
    try {
      const made = await nativeImage.createThumbnailFromPath(real, { width: px, height: px });
      // Its size says the square asked for; its pixels (a 2x picture on a
      // Mac) have the page's own shape: read back as one plain picture.
      const plain = made.isEmpty() ? null : nativeImage.createFromBuffer(made.toPNG());
      if (plain && !plain.isEmpty()) image = plain;
    } catch {
      // no system thumbnail for it: the one the file carries, if any
    }
  }
  if (!image) {
    const carried = documentThumbnail(real);
    const decoded = carried ? nativeImage.createFromBuffer(carried.bytes) : null;
    if (decoded && !decoded.isEmpty() && !blankPicture(decoded)) image = decoded;
  }
  if (!image) return null;
  const { width, height } = image.getSize();
  const scale = Math.min(1, px / Math.max(1, width, height));
  if (scale < 1) {
    image = image.resize({
      width: Math.max(1, Math.round(width * scale)),
      height: Math.max(1, Math.round(height * scale)),
      quality: "good",
    });
  }
  return image.toDataURL();
}
