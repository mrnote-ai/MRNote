/*!
 * MR Office - https://mroffice.ai
 * Copyright (C) 2026 MRNote. SPDX-License-Identifier: AGPL-3.0-only
 * Licensed under the GNU AGPL v3 with the additional terms in NOTICE.md.
 */
export class LatestPerDocument<T> {
  private weak = new WeakMap<object, T>();
  private strong: { readonly doc: object; readonly value: T } | null = null;

  get(doc: object): T | undefined {
    if (this.strong) return this.strong.doc === doc ? this.strong.value : undefined;
    return this.weak.get(doc);
  }

  set(doc: object, value: T): void {
    this.clear();
    if (latestPerDocumentWeakOff()) this.strong = { doc, value };
    else this.weak.set(doc, value);
  }

  clear(): void {
    this.strong = null;
    this.weak = new WeakMap();
  }

  /** Whether the entry holds its document (tests). */
  holdsDocument(): boolean {
    return this.strong !== null;
  }
}

function latestPerDocumentWeakOff(): boolean {
  return typeof window !== "undefined" &&
    (window as Window & { __docsLatestPerDocumentWeakOff?: boolean }).__docsLatestPerDocumentWeakOff === true;
}
