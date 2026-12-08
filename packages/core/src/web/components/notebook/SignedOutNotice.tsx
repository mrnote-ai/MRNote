"use client";
















/*!
 * MR Office - https://mroffice.ai
 * Copyright (C) 2026 MRNote. SPDX-License-Identifier: AGPL-3.0-only
 * Licensed under the GNU AGPL v3 with the additional terms in NOTICE.md.
 */
import { useEffect, useRef, useState } from "react";
import { useTranslations } from "../../../host/next-intl";

import WindowNotice from "./WindowNotice";
import windowNoticeStyles from "./DocumentIssueNotice.module.css";
import { autoRecoverPrincipal, flushAutoRecoverWrites } from "../../lib/autorecover-store";
import { reloadPage } from "../../lib/reload-reason";
import { openReauthWindow, reauthLoginUrl, watchSessionRestore } from "../../lib/session-reauth";
import {
  AUTH_SESSION_HELD_EVENT,
  AUTH_SESSION_RESTORED_EVENT,
  isAuthSessionHeld,
} from "../../lib/unsaved-work-hold";

export interface SignedOutHold {
  /** The session ended while this window held unsaved work. */
  sessionHeld: boolean;
  /** The session came back as another account: nothing is written with it. */
  accountChanged: boolean;
  popupBlocked: boolean;
  signIn: () => void;
}

export function useSignedOutHold({
  enabled,
  holdsUnsaved,
  onRestored,
}: {
  enabled: boolean;
  /** Whether the window holds work the server does not have (read when the session is held). */
  holdsUnsaved: () => boolean;
  /** The same account is signed in again: save what is held. */
  onRestored: () => void;
}): SignedOutHold {
  const [sessionHeld, setSessionHeld] = useState(false);
  const [accountChanged, setAccountChanged] = useState(false);
  const [popupBlocked, setPopupBlocked] = useState(false);
  const heldPrincipalRef = useRef<string | null>(null);
  const holdsRef = useRef(holdsUnsaved);
  const restoredRef = useRef(onRestored);
  useEffect(() => {
    holdsRef.current = holdsUnsaved;
    restoredRef.current = onRestored;
  });

  useEffect(() => {
    if (!enabled) return undefined;
    const onHeld = () => {
      if (!holdsRef.current()) return;
      heldPrincipalRef.current = autoRecoverPrincipal();
      setSessionHeld(true);
      void flushAutoRecoverWrites();
    };
    const onBack = () => setSessionHeld(false);
    window.addEventListener(AUTH_SESSION_HELD_EVENT, onHeld);
    window.addEventListener(AUTH_SESSION_RESTORED_EVENT, onBack);
    if (isAuthSessionHeld()) onHeld();
    return () => {
      window.removeEventListener(AUTH_SESSION_HELD_EVENT, onHeld);
      window.removeEventListener(AUTH_SESSION_RESTORED_EVENT, onBack);
    };
  }, [enabled]);

  useEffect(() => {
    if (!sessionHeld) return undefined;
    return watchSessionRestore(() => {
      setSessionHeld(false);
      setPopupBlocked(false);
      const before = heldPrincipalRef.current;
      const now = autoRecoverPrincipal();
      if (before && now && before !== now) {
        setAccountChanged(true);
        return;
      }
      restoredRef.current();
    });
  }, [sessionHeld]);

  const signIn = () => setPopupBlocked(!openReauthWindow());
  return { sessionHeld, accountChanged, popupBlocked, signIn };
}

/** The window's notice for a held session (pages.signedOut.*), shown in the
 * window's corner without taking the keyboard (`passive`): typing goes on. */
export function SignedOutNotice({
  pageId,
  hold,
  testIdPrefix,
}: {
  pageId: string;
  hold: SignedOutHold;
  testIdPrefix: string;
}) {
  const t = useTranslations("console-notebooks");
  if (!hold.sessionHeld && !hold.accountChanged) return null;
  return (
    <WindowNotice
      title={t("pages.signedOut.title")}
      label={t("pages.signedOut.title")}
      description={hold.accountChanged ? t("pages.signedOut.accountChanged") : t("pages.signedOut.body")}
      scopeKey={`${pageId}:signed-out:${hold.accountChanged ? "account" : "held"}`}
      passive
      testId={`${testIdPrefix}-signed-out-notice`}
    >
      <div role="alert" data-testid={`${testIdPrefix}-signed-out`}>
        {hold.popupBlocked ? (
          <p>
            {t("pages.signedOut.popupBlocked")}{" "}
            <a href={reauthLoginUrl()} target="_blank" rel="noopener">{t("pages.signedOut.openSignIn")}</a>
          </p>
        ) : null}
        <div style={{ display: "flex", gap: 8, marginTop: 8 }}>
          {hold.accountChanged ? (
            <button type="button" className={windowNoticeStyles.action}
              onClick={() => reloadPage(`${testIdPrefix}_signed_out_notice`)}>
              {t("pages.signedOut.reload")}
            </button>
          ) : (
            <button type="button" className={windowNoticeStyles.action} onClick={hold.signIn}
              data-testid={`${testIdPrefix}-sign-in`}>
              {t("pages.signedOut.signIn")}
            </button>
          )}
        </div>
      </div>
    </WindowNotice>
  );
}
