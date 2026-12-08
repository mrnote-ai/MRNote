"use client";

















/*!
 * MR Office - https://mroffice.ai
 * Copyright (C) 2026 MRNote. SPDX-License-Identifier: AGPL-3.0-only
 * Licensed under the GNU AGPL v3 with the additional terms in NOTICE.md.
 */
import { useCallback, useEffect, useRef, useState } from "react";
import { useSearchParams } from "next/navigation";
import { useTranslations } from "next-intl";

import dynamic from "next/dynamic";

import { WindowCloseGuardProvider } from "@/components/notebook/WindowCloseGuard";
import { WindowManagerProvider } from "@/components/notebook/WindowManager";
import { ReadOnlyPageContent } from "@/components/notebook/windows/PagePreviewWindow";
import { ModalProvider } from "@/components/ui/modal-dialog";
import { Toaster } from "@/components/ui/toaster";
import { EditorLoadingState } from "@/components/ui/editor-loading-state";
import { isApiRequestError } from "@/lib/api";
import {
  copyPublicLink,
  notebookPageHref,
  openPublicLink,
  publicLinkFileUrl,
  publicLinkVersion,
  signInHref,
  type PublicLinkOpened,
} from "@/lib/public-links";

import { openFormLink, type FormLinkOpened } from "@/lib/databases/form-links";

import type { PublicVibeContext } from "./PublicVibeRunner";
import PublicFormView from "./PublicFormView";
import styles from "./PublicLinkView.module.css";

const ReadOnlyPdfView = dynamic(
  () => import("@/components/notebook/contents/ReadOnlyPdfView").then((module) => module.ReadOnlyPdfView),
  { ssr: false },
);

// a custom window's link: the window's own surface, loaded only for one (PUBLIC-LINK step 4)
const PublicVibeRunner = dynamic(() => import("./PublicVibeRunner"), { ssr: false });

/** How often an open view asks whether the file moved. */
const VERSION_POLL_MS = 60_000;

type State =
  | { readonly kind: "loading" }
  | { readonly kind: "gone" }
  | { readonly kind: "leaving" }
  | { readonly kind: "ready"; readonly opened: PublicLinkOpened }
  // a database form shared by link (CONTRACTS 6.33): the form, not a file
  | { readonly kind: "form"; readonly form: FormLinkOpened };

function missing(error: unknown): boolean {
  return isApiRequestError(error) && error.status === 404;
}

export default function PublicLinkView({ code }: { readonly code: string }) {
  const t = useTranslations("console-notebooks");
  const preview = useSearchParams().get("view") === "public";
  const [state, setState] = useState<State>({ kind: "loading" });
  const [copying, setCopying] = useState<"idle" | "busy" | "failed">("idle");
  const latest = useRef<PublicLinkOpened | null>(null);
  const [pdfUrl, setPdfUrl] = useState<string | null>(null);

  const open = useCallback(async (first: boolean) => {
    try {
      const opened = await openPublicLink(code);
      if (opened.access && !preview && first) {
        // a reader of the file where it is: there, in their own notebook
        setState({ kind: "leaving" });
        window.location.replace(notebookPageHref(opened.access.notebook_id, opened.access.page_id));
        return;
      }
      latest.current = opened;
      setState({ kind: "ready", opened });
    } catch (error) {
      if (missing(error) && first) {
        // no published file at this code: a form's link, perhaps (database_form_links; its own gate, its own limits)
        try {
          setState({ kind: "form", form: await openFormLink(code) });
          return;
        } catch (formError) {
          if (!missing(formError)) { setState({ kind: "gone" }); return; }
        }
      }
      // a code with nothing at it -- a link its publisher turned off (the row goes), or one that never was: the same
      
      if (missing(error) || first) setState({ kind: "gone" });
    }
  }, [code, preview]);

  useEffect(() => {
    void open(true);
  }, [open]);

  // the file moved, or the link was taken down
  useEffect(() => {
    if (state.kind !== "ready") return undefined;
    let live = true;
    const check = async () => {
      const current = latest.current;
      if (!live || !current || document.visibilityState !== "visible") return;
      try {
        const { version } = await publicLinkVersion(current.read_token);
        if (live && version !== current.version) void open(false);
      } catch (error) {
        // an expired read token is a 404 too: open the link again, which says whether it is still there
        if (live && missing(error)) void open(false);
      }
    };
    const timer = window.setInterval(() => void check(), VERSION_POLL_MS);
    const onVisible = () => {
      if (document.visibilityState === "visible") void check();
    };
    document.addEventListener("visibilitychange", onVisible);
    return () => {
      live = false;
      window.clearInterval(timer);
      document.removeEventListener("visibilitychange", onVisible);
    };
  }, [open, state.kind]);

  // a PDF's file, read with the read token, as a blob address the reader opens
  const pdfToken = state.kind === "ready" && state.opened.kind === "pdf" && state.opened.has_file ? state.opened.read_token : null;
  useEffect(() => {
    if (!pdfToken) return undefined;
    let live = true;
    let url: string | null = null;
    void publicLinkFileUrl(pdfToken).then((made) => {
      url = made;
      if (live) setPdfUrl(made);
      else URL.revokeObjectURL(made);
    }, () => undefined);
    return () => {
      live = false;
      if (url) URL.revokeObjectURL(url);
      setPdfUrl(null);
    };
  }, [pdfToken]);

  const copy = async () => {
    setCopying("busy");
    try {
      const made = await copyPublicLink(code);
      window.location.assign(notebookPageHref(made.notebook_id, made.page_id));
    } catch {
      setCopying("failed");
    }
  };

  if (state.kind === "form") return <PublicFormView code={code} opened={state.form} />;
  if (state.kind === "loading" || state.kind === "leaving") {
    return (
      <div className={styles.page}>
        <EditorLoadingState kind="document" compact label={t("common.loading")} />
      </div>
    );
  }
  if (state.kind === "gone") {
    return (
      <div className={styles.page}>
        <p className={styles.gone} role="alert" data-testid="public-link-gone">{t("mrnoteWorkspace.publicLink.gone")}</p>
      </div>
    );
  }

  const { opened } = state;
  // the editors live under the hosts they report to, as an embed's do (EmbedEditorSurface): a desk of their own
  // (ephemeral: nothing of it is read or written), the close guard and the modal host; notices go to the Toaster
  return (
    <ModalProvider>
      <WindowManagerProvider notebookId={`public-${code}`} ephemeral>
        <WindowCloseGuardProvider>
    <div className={styles.page} data-testid="public-link-view" data-kind={opened.kind}>
      <header className={styles.bar}>
        <div className={styles.name}>
          <span className={styles.title}>{opened.title || t("pages.untitled")}</span>
          <span className={styles.badge}>{preview && opened.access ? t("mrnoteWorkspace.publicLink.previewing") : t("mrnoteWorkspace.publicLink.readOnly")}</span>
        </div>
        <div className={styles.actions}>
          {!opened.signed_in ? (
            <>
              <span className={styles.hint}>{t("mrnoteWorkspace.publicLink.signInToCopy")}</span>
              <a className={styles.primary} href={signInHref(code)} data-testid="public-link-sign-in">
                {t("mrnoteWorkspace.publicLink.signIn")}
              </a>
            </>
          ) : opened.allow_copy && opened.kind !== "pdf" && opened.kind !== "window" ? (
            <>
              {copying === "failed" ? <span className={styles.hint} role="alert">{t("mrnoteWorkspace.publicLink.copyFailed")}</span> : null}
              <button type="button" className={styles.primary} disabled={copying === "busy"} onClick={() => void copy()}
                data-testid="public-link-copy">
                {copying === "busy" ? t("mrnoteWorkspace.publicLink.copying") : t("mrnoteWorkspace.publicLink.copyToMine")}
              </button>
            </>
          ) : null}
        </div>
      </header>
      <main className={styles.body}>
        {opened.kind === "window" && opened.vibe ? (
          <PublicVibeRunner key={opened.version} code={code} token={opened.read_token} title={opened.title}
            vibe={opened.vibe as PublicVibeContext} />
        ) : opened.kind === "pdf" ? (
          pdfUrl ? <ReadOnlyPdfView url={pdfUrl} filename={`${opened.title || "document"}.pdf`} />
            : opened.has_file ? <EditorLoadingState kind="pdf" compact label={t("common.loading")} />
            : <p className={styles.gone}>{t("mrnoteWorkspace.publicLink.pdfSoon")}</p>
        ) : (
          <ReadOnlyPageContent key={opened.version} pageType={opened.kind as string} content={opened.content_json}
            previewId={`public-${code}`} title={opened.title} deckAssetToken={opened.kind === "html_deck" ? opened.read_token : undefined} />
        )}
      </main>
    </div>
        </WindowCloseGuardProvider>
      </WindowManagerProvider>
      <Toaster />
    </ModalProvider>
  );
}
