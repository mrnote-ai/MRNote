"use client";








/*!
 * MR Office - https://mroffice.ai
 * Copyright (C) 2026 MRNote. SPDX-License-Identifier: AGPL-3.0-only
 * Licensed under the GNU AGPL v3 with the additional terms in NOTICE.md.
 */
import dynamic from "next/dynamic";
import { useLayoutEffect, useRef, useState, type PointerEvent as ReactPointerEvent } from "react";
import { useTranslations } from "next-intl";

import { EyeOff, ImageIcon, Move, Trash2 } from "@/components/office-ribbon/icons/houseIcons";
import { toast } from "@/hooks/use-toast";
import { setCoverHidden, setPageCover, usePageAppearance, usePagePictureUrl } from "@/lib/mrnote-workspace/workspace/page-appearance";
import { galleryCover } from "@/lib/mrnote-workspace/workspace/page-covers";

import { PageIconSlot } from "./PageIconSlot";
import styles from "./PageAppearance.module.css";

const PageAppearancePicker = dynamic(() => import("./PageAppearancePicker"), { ssr: false });

const MIN_BAND = 72;
const MAX_BAND = 200;
const SHORT_WINDOW = 320;

export function coverBandHeight(windowBody: number): number {
  if (windowBody < SHORT_WINDOW) return 0;
  return Math.round(Math.min(MAX_BAND, Math.max(MIN_BAND, windowBody * 0.2)));
}

export function PageCoverBand({ pageId, canEdit }: { readonly pageId: string; readonly canEdit: boolean }) {
  const t = useTranslations("console-notebooks");
  const look = usePageAppearance(pageId);
  const cover = look.cover;
  const band = useRef<HTMLDivElement | null>(null);
  const [height, setHeight] = useState(0);
  const [picking, setPicking] = useState<{ mode: "icon" | "cover"; anchor: HTMLElement } | null>(null);
  // Reposition: the focus being dragged (null when not repositioning)
  const [moving, setMoving] = useState<number | null>(null);
  const drag = useRef<{ y: number; from: number } | null>(null);
  const url = usePagePictureUrl(cover);

  // a fifth of the window body (the band's host, PageReadOnlyShield's frame)
  useLayoutEffect(() => {
    const host = band.current?.parentElement;
    if (!host) return undefined;
    const measure = () => setHeight(coverBandHeight(host.getBoundingClientRect().height));
    measure();
    const observer = new ResizeObserver(measure);
    observer.observe(host);
    return () => observer.disconnect();
  }, []);

  if (!cover) return null;
  const gallery = cover.kind === "gallery" ? galleryCover(cover.id) : undefined;
  const position = moving ?? cover.position;
  const background = gallery ? gallery.background : url ? `url("${url.replace(/"/g, "%22")}")` : undefined;
  const failed = () => toast({ title: t("mrnoteWorkspace.workspace.appearance.failed") });

  const onPointerDown = (event: ReactPointerEvent<HTMLDivElement>) => {
    if (moving === null || event.button !== 0) return;
    event.preventDefault();
    event.currentTarget.setPointerCapture(event.pointerId);
    drag.current = { y: event.clientY, from: moving };
  };
  const onPointerMove = (event: ReactPointerEvent<HTMLDivElement>) => {
    const start = drag.current;
    if (!start || !height) return;
    
    setMoving(Math.min(100, Math.max(0, start.from - ((event.clientY - start.y) / height) * 50)));
  };
  const onPointerUp = () => {
    drag.current = null;
  };

  return (
    <div
      ref={band}
      className={styles.band}
      style={{ height }}
      hidden={height === 0}
      data-gallery={gallery ? "" : undefined}
      data-repositioning={moving !== null || undefined}
      data-testid="page-cover-band"
    >
      <div
        className={styles.picture}
        style={{ backgroundImage: background, backgroundPosition: `center ${position}%` }}
        data-testid="page-cover-picture"
        role="img"
        aria-label={t("mrnoteWorkspace.workspace.appearance.cover")}
        onPointerDown={onPointerDown}
        onPointerMove={onPointerMove}
        onPointerUp={onPointerUp}
        onPointerCancel={onPointerUp}
      />
      {look.icon ? (
        canEdit ? (
          <button
            type="button"
            className={styles.bandIcon}
            aria-label={t("mrnoteWorkspace.workspace.appearance.pageIcon")}
            title={t("mrnoteWorkspace.workspace.appearance.pageIcon")}
            data-testid="page-cover-icon"
            onClick={(event) => setPicking({ mode: "icon", anchor: event.currentTarget })}
          >
            <PageIconSlot pageId={pageId} className={styles.bandIconArt}>{null}</PageIconSlot>
          </button>
        ) : (
          <span className={styles.bandIcon}>
            <PageIconSlot pageId={pageId} className={styles.bandIconArt}>{null}</PageIconSlot>
          </span>
        )
      ) : null}
      {moving !== null ? (
        <div className={styles.bandTools} data-shown="">
          <span className={styles.bandHint}>{t("mrnoteWorkspace.workspace.appearance.dragHint")}</span>
          <button
            type="button"
            className={styles.bandTool}
            data-testid="page-cover-save-position"
            onClick={() => {
              const next = moving;
              setMoving(null);
              void setPageCover(pageId, { ...cover, position: Math.round(next * 10) / 10 }).catch(failed);
            }}
          >
            {t("mrnoteWorkspace.workspace.appearance.savePosition")}
          </button>
          <button type="button" className={styles.bandTool} data-testid="page-cover-cancel-position" onClick={() => setMoving(null)}>
            {t("mrnoteWorkspace.workspace.appearance.cancel")}
          </button>
        </div>
      ) : (
        <div className={styles.bandTools}>
          {canEdit ? (
            <>
              <button type="button" className={styles.bandTool} data-testid="page-cover-change" onClick={(event) => setPicking({ mode: "cover", anchor: event.currentTarget })}>
                <ImageIcon size={13} aria-hidden="true" />
                {t("db.form.changeCover")}
              </button>
              {cover.kind === "attachment" ? (
                <button type="button" className={styles.bandTool} data-testid="page-cover-reposition" onClick={() => setMoving(cover.position)}>
                  <Move size={13} aria-hidden="true" />
                  {t("db.cards.reposition")}
                </button>
              ) : null}
              <button type="button" className={styles.bandTool} data-testid="page-cover-remove-band" onClick={() => void setPageCover(pageId, null).catch(failed)}>
                <Trash2 size={13} aria-hidden="true" />
                {t("db.form.removeCover")}
              </button>
            </>
          ) : null}
          <button
            type="button"
            className={styles.bandTool}
            aria-label={t("mrnoteWorkspace.workspace.appearance.hideCover")}
            title={t("mrnoteWorkspace.workspace.appearance.hideCover")}
            data-testid="page-cover-hide"
            onClick={() => setCoverHidden(pageId, true)}
          >
            <EyeOff size={13} aria-hidden="true" />
          </button>
        </div>
      )}
      {picking ? <PageAppearancePicker pageId={pageId} mode={picking.mode} anchor={picking.anchor} onClose={() => setPicking(null)} /> : null}
    </div>
  );
}

export default PageCoverBand;
