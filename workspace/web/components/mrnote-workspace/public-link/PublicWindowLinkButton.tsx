"use client";









/*!
 * MR Office - https://mroffice.ai
 * Copyright (C) 2026 MRNote. SPDX-License-Identifier: AGPL-3.0-only
 * Licensed under the GNU AGPL v3 with the additional terms in NOTICE.md.
 */
import { useState } from "react";
import { useTranslations } from "next-intl";

import { Dialog, DialogContent, DialogDescription, DialogHeader, DialogTitle } from "@/components/ui/dialog";
import { Switch } from "@/components/ui/FieldControls";
import { toast } from "@/hooks/use-toast";
import { apiPost, apiPut } from "@/lib/api";
import { publicLinkPreviewUrl, publicLinkUrl } from "@/lib/public-links";
import { unpublishPage } from "@/lib/workspace-objects/publish";

import styles from "./PublicLinkView.module.css";

interface WindowInstance {
  readonly descriptorId: string;
  readonly instanceId: string;
  readonly authorityEpoch: number;
}

const DEFAULT_CAP = 50;

export default function PublicWindowLinkButton({ pageId, notebookId, instance }: {
  readonly pageId: string;
  readonly notebookId: string | null;
  readonly instance: WindowInstance | null;
}) {
  const t = useTranslations("console-notebooks");
  const [open, setOpen] = useState(false);
  const label = t("mrnoteWorkspace.publish.title");
  return (
    <>
      <button type="button" className="wm-titlebar-btn" disabled={!instance} aria-label={label} title={label}
        onClick={() => setOpen(true)} data-testid="vibe-window-public-link">
        <svg width="14" height="14" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="1.8" aria-hidden="true">
          <circle cx="12" cy="12" r="9" /><path d="M3 12h18M12 3a14 14 0 0 1 0 18M12 3a14 14 0 0 0 0 18" />
        </svg>
      </button>
      {open ? <PublicWindowLinkDialog pageId={pageId} notebookId={notebookId} instance={instance} onClose={() => setOpen(false)} /> : null}
    </>
  );
}

/** The 「生成公开链接」 sheet itself, for a window that offers it from elsewhere than its own button (an AI deck's
 * 「更多」 menu). Mounted while open; `onClose` when the person closes it. */
export function PublicWindowLinkDialog({ pageId, notebookId, instance, onClose }: {
  readonly pageId: string;
  readonly notebookId: string | null;
  readonly instance: WindowInstance | null;
  readonly onClose: () => void;
}) {
  const t = useTranslations("console-notebooks");
  const [code, setCode] = useState<string | null>(null);
  const [visitorAi, setVisitorAi] = useState(false);
  const [cap, setCap] = useState(DEFAULT_CAP);
  const [busy, setBusy] = useState(false);
  const label = t("mrnoteWorkspace.publish.title");

  const settings = (patch: Record<string, unknown>) =>
    apiPut(`/api/v1/mrnote-workspace/pages/${encodeURIComponent(pageId)}/publish-settings`, patch).catch(() => undefined);

  const confirm = async () => {
    if (!instance) return;
    setBusy(true);
    try {
      const made = await apiPost<{ status: string; code?: string }>("/api/v1/public-links/window", {
        page_id: pageId,
        window: { descriptor_id: instance.descriptorId, instance_id: instance.instanceId, authority_epoch: instance.authorityEpoch },
      });
      if (made.status !== "ok" || !made.code) {
        toast({ title: t(made.status === "forbidden" ? "mrnoteWorkspace.publicLink.windowOwnerOnly" : "mrnoteWorkspace.publish.failed") });
        return;
      }
      await settings({ visitor_ai: visitorAi, ...(visitorAi ? { visitor_ai_daily_cap: cap } : {}) });
      setCode(made.code);
      const url = publicLinkUrl(made.code);
      const copied = await navigator.clipboard.writeText(url).then(() => true, () => false);
      toast({ title: t(copied ? "mrnoteWorkspace.publish.published" : "mrnoteWorkspace.publish.publishedNoCopy"), description: url });
    } catch {
      toast({ title: t("mrnoteWorkspace.publish.failed") });
    } finally {
      setBusy(false);
    }
  };

  const takeDown = async () => {
    if (!notebookId) return;
    const answer = await unpublishPage({ notebookId, pageId }).catch(() => null);
    toast({ title: t(answer?.status === "ok" ? "mrnoteWorkspace.publish.unpublished" : "mrnoteWorkspace.publish.failed") });
    if (answer?.status === "ok") setCode(null);
  };

  return (
        <Dialog open onOpenChange={(next) => !next && onClose()}>
          <DialogContent data-testid="vibe-window-public-link-sheet">
            <DialogHeader>
              <DialogTitle>{label}</DialogTitle>
              <DialogDescription>{code ? publicLinkUrl(code) : t("mrnoteWorkspace.publicLink.windowDisclosure")}</DialogDescription>
            </DialogHeader>
            <label style={{ alignItems: "center", display: "flex", gap: 12, justifyContent: "space-between" }}>
              <span>{t("mrnoteWorkspace.publicLink.visitorAi")}</span>
              <Switch checked={visitorAi} data-testid="vibe-window-public-link-ai"
                onChange={(event) => {
                  setVisitorAi(event.target.checked);
                  if (code) void settings({ visitor_ai: event.target.checked });
                }} />
            </label>
            {visitorAi ? (
              <label style={{ alignItems: "center", display: "flex", gap: 12, justifyContent: "space-between" }}>
                <span>{t("mrnoteWorkspace.publicLink.visitorAiCap")}</span>
                <input type="number" min={1} max={1000} value={cap} data-testid="vibe-window-public-link-cap"
                  onChange={(event) => setCap(Math.max(1, Math.min(1000, Number(event.target.value) || 1)))}
                  onBlur={() => code && void settings({ visitor_ai_daily_cap: cap })} style={{ width: 88 }} />
              </label>
            ) : null}
            <div style={{ display: "flex", gap: 10, justifyContent: "flex-end" }}>
              {code ? (
                <>
                  <a href={publicLinkPreviewUrl(code)} target="_blank" rel="noopener noreferrer">{t("mrnoteWorkspace.publicLink.previewAsVisitor")}</a>
                  <button type="button" className={styles.primary} onClick={() => void takeDown()} data-testid="vibe-window-public-link-stop">
                    {t("mrnoteWorkspace.publish.unpublish")}
                  </button>
                </>
              ) : (
                <button type="button" className={styles.primary} disabled={busy || !instance} onClick={() => void confirm()}
                  data-testid="vibe-window-public-link-confirm">{t("mrnoteWorkspace.publicLink.confirmCreate")}</button>
              )}
            </div>
          </DialogContent>
        </Dialog>
  );
}
