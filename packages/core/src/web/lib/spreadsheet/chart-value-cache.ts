/*!
 * MR Office - https://mroffice.ai
 * Copyright (C) 2026 MRNote. SPDX-License-Identifier: AGPL-3.0-only
 * Licensed under the GNU AGPL v3 with the additional terms in NOTICE.md.
 */
/** Derived numeric formula result, bound to the exact canonical evaluator input. */
export interface ChartValueCache {
  kind: "number";
  source: string;
  value: number;
}

/**
 * A formula longer than this is named in its cache by a digest of its text
 * (`chartValueCacheSource`), not by the text itself: a page held every
 * formula three times (value, formula, cache source), and R568-X59's 11,578
 * formulas of ~900 characters went past the page's 16,000,000-character
 * budget on the third copy (opened read-only). Same rule and digest as the
 * server's `spreadsheet_chart_value_cache.py`.
 */
export const CHART_VALUE_CACHE_LONG_SOURCE = 256;
const DIGEST_PREFIX = "#fnv1a32:";
const digests = new Map<string, string>();

/** `#fnv1a32:<length>:<hex>`: FNV-1a (32-bit) over the text's UTF-16 code units. */
export function chartValueCacheSourceDigest(text: string): string {
  const known = digests.get(text);
  if (known !== undefined) return known;
  let hash = 0x811c9dc5;
  for (let index = 0; index < text.length; index += 1) {
    hash ^= text.charCodeAt(index);
    hash = Math.imul(hash, 0x01000193) >>> 0;
  }
  const digest = `${DIGEST_PREFIX}${text.length}:${hash.toString(16).padStart(8, "0")}`;
  if (digests.size >= 65536) digests.clear();
  digests.set(text, digest);
  return digest;
}

/** The `source` a cache of the formula `text` is stamped with: its text, or
 * past {@link CHART_VALUE_CACHE_LONG_SOURCE} characters its digest. Switch
 * `window.__sheetChartCacheDigestOff = true`: always its text, as before. */
export function chartValueCacheSource(text: string): string {
  if (text.length <= CHART_VALUE_CACHE_LONG_SOURCE) return text;
  if (typeof window !== "undefined" && (window as { __sheetChartCacheDigestOff?: unknown }).__sheetChartCacheDigestOff === true) return text;
  return chartValueCacheSourceDigest(text);
}

/** Whether a cache stamped with `cacheSource` is the result of `text`. */
export function chartValueCacheBound(cacheSource: unknown, text: unknown): boolean {
  if (typeof cacheSource !== "string" || typeof text !== "string") return false;
  if (cacheSource === text) return true;
  return cacheSource.startsWith(DIGEST_PREFIX) && cacheSource === chartValueCacheSourceDigest(text);
}

export function matchingChartValueCache(
  value: unknown,
  source: string,
): value is ChartValueCache {
  if (!value || typeof value !== "object" || Array.isArray(value)) return false;
  const cache = value as Partial<ChartValueCache>;
  return (
    Object.keys(value).length === 3 &&
    source.trimStart().startsWith("=") &&
    cache.kind === "number" &&
    chartValueCacheBound(cache.source, source) &&
    typeof cache.value === "number" &&
    Number.isFinite(cache.value)
  );
}
