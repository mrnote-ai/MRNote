"use client";







/*!
 * MR Office - https://mroffice.ai
 * Copyright (C) 2026 MRNote. SPDX-License-Identifier: AGPL-3.0-only
 * Licensed under the GNU AGPL v3 with the additional terms in NOTICE.md.
 */
import { useEffect, useState } from "react";
import { useTranslations } from "next-intl";

import { Dialog, DialogContent, DialogDescription, DialogHeader, DialogTitle } from "@/components/ui/dialog";
import { apiGet, apiPut } from "@/lib/api";
import { useStaticPublishing } from "@/lib/mrnote-workspace/workspace/publishing";
import { publicLinkPreviewUrl } from "@/lib/public-links";
import { publishedLink, publishState, publishWithToast, unpublishWithToast } from "@/lib/workspace-objects/publish";

import styles from "./PageAnalyticsDialog.module.css";
import formStyles from "./AutomationsDialog.module.css";
import { Switch } from "@/components/ui/FieldControls";

interface Settings {
  seo_title: string;
  seo_description: string;
  allow_indexing: boolean;
  include_subpages: boolean;
  allow_copy: boolean;
}

export default function PagePublishDialog({ pageId, onClose }: { readonly pageId: string; readonly onClose: () => void }) {
  const t = useTranslations("console-notebooks");
  const [notebookId, setNotebookId] = useState<string | null>(null);
  const [url, setUrl] = useState<string | null>(null);
  const [code, setCode] = useState<string | null>(null);
  const [published, setPublished] = useState(false);
  const [settings, setSettings] = useState<Settings | null>(null);
  const [saved, setSaved] = useState(false);
  // the search-engine title, description and indexing belong to the static web page: shown only where it exists
  const staticPage = useStaticPublishing();
  const base = `/api/v1/mrnote-workspace/pages/${encodeURIComponent(pageId)}/publish-settings`;
  useEffect(() => {
    void apiGet<{ notebook_id?: string }>(`/api/v1/pages/${encodeURIComponent(pageId)}`).then((page) => setNotebookId(page.notebook_id ?? null), () => undefined);
    void apiGet<Settings>(base).then(setSettings, () => undefined);
  }, [base, pageId]);
  useEffect(() => {
    if (!notebookId) return;
    void publishState({ notebookId, pageId }).then((answer) => {
      setPublished(Boolean(answer.published));
      setUrl(publishedLink(answer));
      setCode(answer.code ?? null);
    }, () => undefined);
  }, [notebookId, pageId]);
  const translate = (key: string) => t(key as never);
  const publish = async () => {
    if (!notebookId) return;
    if (await publishWithToast({ notebookId, pageId }, translate)) {
      const answer = await publishState({ notebookId, pageId });
      setPublished(Boolean(answer.published));
      setUrl(publishedLink(answer));
      setCode(answer.code ?? null);
    }
  };
  const unpublish = async () => {
    if (notebookId && (await unpublishWithToast({ notebookId, pageId }, translate))) {
      setPublished(false);
      setUrl(null);
      setCode(null);
    }
  };
  const save = (patch: Partial<Settings>) => {
    if (!settings) return;
    const next = { ...settings, ...patch };
    setSettings(next);
    setSaved(false);
    void apiPut<Settings>(base, patch).then((answer) => { setSettings(answer); setSaved(true); }, () => undefined);
  };
  return (
    <Dialog open onOpenChange={(open) => !open && onClose()}>
      <DialogContent className={styles.dialog} data-testid="page-publish">
        <DialogHeader>
          <DialogTitle>{t("mrnoteWorkspace.publish.title")}</DialogTitle>
          <DialogDescription>{published && url ? url : t("mrnoteWorkspace.workspace.site.notPublished")}</DialogDescription>
        </DialogHeader>
        <div className={styles.totals}>
          {published ? (
            <button type="button" className={styles.spanButton} data-testid="page-publish-stop" onClick={() => void unpublish()}>{t("mrnoteWorkspace.publish.unpublish")}</button>
          ) : (
            <button type="button" className={styles.spanButton} data-testid="page-publish-go" disabled={!notebookId} onClick={() => void publish()}>{t("mrnoteWorkspace.publish.title")}</button>
          )}
          {published && code ? (
            // what a visitor sees (`?view=public`: not taken into this notebook)
            <a className={styles.muted} href={publicLinkPreviewUrl(code)} target="_blank" rel="noopener noreferrer"
              data-testid="page-publish-preview">{t("mrnoteWorkspace.publicLink.previewAsVisitor")}</a>
          ) : published && url ? <a className={styles.muted} href={url} target="_blank" rel="noopener noreferrer">{t("mrnoteWorkspace.workspace.site.open")}</a> : null}
        </div>
        {settings ? (
          <div className={formStyles.form}>
            {staticPage ? <>
            <input className={formStyles.input} placeholder={t("mrnoteWorkspace.workspace.site.seoTitle")} aria-label={t("mrnoteWorkspace.workspace.site.seoTitle")}
              defaultValue={settings.seo_title} data-testid="page-publish-seo-title" onBlur={(event) => event.target.value !== settings.seo_title && save({ seo_title: event.target.value })} />
            <input className={formStyles.input} placeholder={t("mrnoteWorkspace.workspace.site.seoDescription")} aria-label={t("mrnoteWorkspace.workspace.site.seoDescription")}
              defaultValue={settings.seo_description} onBlur={(event) => event.target.value !== settings.seo_description && save({ seo_description: event.target.value })} />
            </> : null}
            <label className={styles.switchRow}>
              <span><strong>{t("mrnoteWorkspace.publicLink.allowCopy")}</strong><span className={styles.muted}>{t("mrnoteWorkspace.publicLink.allowCopyHint")}</span></span>
              <Switch checked={settings.allow_copy !== false} disabled={!published} data-testid="page-publish-allow-copy" onChange={(event) => save({ allow_copy: event.target.checked })} />
            </label>
            {staticPage ? (
            <label className={styles.switchRow}>
              <span><strong>{t("mrnoteWorkspace.workspace.site.indexing")}</strong><span className={styles.muted}>{t("mrnoteWorkspace.workspace.site.indexingHint")}</span></span>
              <Switch checked={settings.allow_indexing} data-testid="page-publish-indexing" onChange={(event) => save({ allow_indexing: event.target.checked })} />
            </label>
            ) : null}
            <label className={styles.switchRow}>
              <span><strong>{t("mrnoteWorkspace.workspace.site.subpages")}</strong><span className={styles.muted}>{t("mrnoteWorkspace.workspace.site.subpagesHint")}</span></span>
              <Switch checked={settings.include_subpages} data-testid="page-publish-subpages" onChange={(event) => save({ include_subpages: event.target.checked })} />
            </label>
            {saved ? <span className={styles.muted} role="status">{t("mrnoteWorkspace.workspace.site.saved")}</span> : null}
          </div>
        ) : null}
        {staticPage ? <p className={styles.note}>{t("mrnoteWorkspace.workspace.site.localOnly")}</p> : null}
      </DialogContent>
    </Dialog>
  );
}
