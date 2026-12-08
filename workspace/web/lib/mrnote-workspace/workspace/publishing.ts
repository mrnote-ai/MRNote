/*!
 * MR Office - https://mroffice.ai
 * Copyright (C) 2026 MRNote. SPDX-License-Identifier: AGPL-3.0-only
 * Licensed under the GNU AGPL v3 with the additional terms in NOTICE.md.
 */
import { useEffect, useState } from "react";

import { apiGet } from "@/lib/api";
import { afterFirstScreen } from "@/lib/mrnote-workspace/after-first-screen";

interface Publishing {
  /** A file's public link (`/p/<code>`). */
  readonly available: boolean;
  /** The static web page beside it (search engines; local until the user-content domain): its settings show only then. */
  readonly static: boolean;
}

const NOTHING: Publishing = { available: false, static: false };
let asked: Promise<Publishing> | null = null;

function publishing(): Promise<Publishing> {
  asked ??= new Promise<Publishing>((resolve) => {
    afterFirstScreen(() => {
      apiGet<{ available?: boolean; static?: boolean }>("/api/v1/mrnote-workspace/publishing").then(
        (answer) => resolve({ available: answer?.available === true, static: answer?.static === true }),
        () => resolve(NOTHING),
      );
    });
  });
  return asked;
}

/** Asked once, after the first screen (CONTRACTS 11.2.2): the open page's own reads go first, this one after them. */
export function publishingAvailable(): Promise<boolean> {
  return publishing().then((answer) => answer.available);
}

function usePublishing(enabled = true): Publishing {
  const [answer, setAnswer] = useState(NOTHING);
  useEffect(() => {
    if (!enabled) return undefined;
    let live = true;
    void publishing().then((next) => live && setAnswer(next));
    return () => {
      live = false;
    };
  }, [enabled]);
  return answer;
}

/** `enabled` false (a visitor's sidebar: no account): nothing asked, not available. */
export function usePublishingAvailable(enabled = true): boolean {
  return usePublishing(enabled).available;
}

/** Whether the static web page exists here too: the search-engine settings and the "this computer only" note. */
export function useStaticPublishing(): boolean {
  return usePublishing().static;
}
