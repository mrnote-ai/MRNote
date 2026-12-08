"use client";











/*!
 * MR Office - https://mroffice.ai
 * Copyright (C) 2026 MRNote. SPDX-License-Identifier: AGPL-3.0-only
 * Licensed under the GNU AGPL v3 with the additional terms in NOTICE.md.
 */
import { useEffect, useState, type ReactNode } from "react";
import { useTranslations } from "next-intl";

import { ButtonGlyph, SidebarGlyph } from "./SidebarGlyph";
import { SidebarRow, sidebarRowStyles as rowStyles } from "./SidebarRow";
import { NotebookSidebarAccount } from "@/components/console/SidebarAccount";
import { OfficeWorkspaceShareSheet, OfficeWorkspaceSwitcher } from "@/components/notebook/OfficeWorkspaceShare";
import { useWindowManagerActions } from "@/components/notebook/WindowManager";
import MinimizedTray from "@/components/notebook/MinimizedTray";
import { X } from "@/components/office-ribbon/icons/houseIcons";
import { apiGet, apiPost } from "@/lib/api";
import { resolveNotebookRouteAuthority } from "@/lib/notebook-route-authority";
import { mountWorkspaceFor } from "@/lib/workspace-mounts";
import { CONVERSATION_CREATED_EVENT, CONVERSATION_RENAMED_EVENT, type ConversationCreatedDetail } from "@/lib/conversation-run-mark";
import { localizedConversationTitle } from "@/components/console/conversation-title";

import styles from "./WorkspaceSidebarLate.module.css";

// ---- The notebook's AI conversations (MR Note's AI window) ---------------------------------

interface ConversationRow {
  readonly id: string;
  readonly title?: string | null;
  readonly updated_at?: string | null;
}

export function ChatList({ notebookId }: { readonly notebookId: string }) {
  const t = useTranslations("console-notebooks");
  const { openWindow } = useWindowManagerActions();
  const [items, setItems] = useState<ConversationRow[] | null>(null);
  useEffect(() => {
    let live = true;
    
    // earlier AI panel made go first, then the list (a refused tidy still lists)
    const notebook = encodeURIComponent(notebookId);
    // A notebook shared from someone else's workspace keeps its conversations there: the list is asked under the
    
    // "no conversations yet" for good -- the question went to the reader's own workspace, which holds none of it).
    const workspace = () =>
      mountWorkspaceFor(notebookId)
        ? Promise.resolve(mountWorkspaceFor(notebookId))
        : resolveNotebookRouteAuthority(notebookId).then((route) => route.workspaceId, () => null);
    const scoped = (workspaceId: string | null) => (workspaceId ? { headers: { "X-Workspace-ID": workspaceId } } : undefined);
    const list = () =>
      workspace().then((workspaceId) =>
        apiGet<ConversationRow[]>(`/api/v1/chat/conversations?notebook_id=${notebook}&limit=20`, scoped(workspaceId)),
      );
    // the tidy before the list is asked under the same workspace (it answered "not found" in a shared notebook)
    workspace()
      .then((workspaceId) => apiPost(`/api/v1/mrnote-workspace/conversations/tidy?notebook_id=${notebook}`, {}, scoped(workspaceId)))
      .catch(() => undefined)
      .then(list)
      .then((rows) => live && setItems(Array.isArray(rows) ? rows : []))
      .catch(() => live && setItems([]));
    
    // the list was read when the sidebar opened and still said "no conversations yet" beside a finished answer)
    let timer = 0;
    const again = () => {
      window.clearTimeout(timer);
      timer = window.setTimeout(() => {
        list()
          .then((rows) => live && Array.isArray(rows) && setItems(rows))
          .catch(() => undefined);
      }, 400);
    };
    const onCreated = (event: Event) => {
      if ((event as CustomEvent<ConversationCreatedDetail>).detail?.notebookId === notebookId) again();
    };
    window.addEventListener(CONVERSATION_CREATED_EVENT, onCreated);
    window.addEventListener(CONVERSATION_RENAMED_EVENT, again);
    return () => {
      live = false;
      window.clearTimeout(timer);
      window.removeEventListener(CONVERSATION_CREATED_EVENT, onCreated);
      window.removeEventListener(CONVERSATION_RENAMED_EVENT, again);
    };
  }, [notebookId]);
  if (items === null) return <div className={styles.loadingRow} aria-busy="true" />;
  return (
    <section className={rowStyles.group} aria-label={t("mrnoteWorkspace.workspace.chat.recent")}>
      <div className={rowStyles.heading}>{t("mrnoteWorkspace.workspace.chat.recent")}</div>
      {items.length === 0 ? (
        <p className={rowStyles.note}>{t("mrnoteWorkspace.workspace.chat.empty")}</p>
      ) : (
        items.map((item) => (
          <SidebarRow
            key={item.id}
            data-testid="workspace-sidebar-conversation"
            icon={<SidebarGlyph kind="conversation" />}
            label={localizedConversationTitle(item.title, t)}
            onClick={() =>
              openWindow({
                type: "ai_panel",
                title: localizedConversationTitle(item.title, t),
                meta: { notebookId, conversationId: item.id },
              })
            }
          />
        ))
      )}
    </section>
  );
}

// ---- Invite (the card, or the Shared section's "Start collaborating") -----------------------

export function InviteCard({
  notebookId,
  variant,
  onDismiss,
  onInvite,
}: {
  readonly notebookId: string;
  readonly variant: "card" | "row";
  readonly onDismiss?: () => void;
  /** In place of the share sheet (a visitor's sidebar: inviting asks for an account; no sheet, nothing read). */
  readonly onInvite?: () => void;
}) {
  const t = useTranslations("console-notebooks");
  const [sheetOpen, setOpen] = useState(false);
  const open = onInvite ? () => onInvite() : () => setOpen(true);
  const sheet = onInvite ? null : <OfficeWorkspaceShareSheet notebookId={notebookId} open={sheetOpen} onOpenChange={setOpen} />;
  if (variant === "row") {
    return (
      <>
        <SidebarRow
          data-testid="workspace-sidebar-start-collaborating"
          icon={<SidebarGlyph kind="invite" />}
          label={t("mrnoteWorkspace.workspace.shared.start")}
          onClick={open}
        />
        {sheet}
      </>
    );
  }
  return (
    <div className={styles.card} data-testid="workspace-sidebar-invite-card">
      <button
        type="button"
        className={styles.cardClose}
        aria-label={t("mrnoteWorkspace.workspace.invite.dismiss")}
        title={t("mrnoteWorkspace.workspace.invite.dismiss")}
        onClick={onDismiss}
        data-testid="workspace-sidebar-invite-dismiss"
      >
        <X size={12} aria-hidden="true" />
      </button>
      <button type="button" className={styles.cardBody} onClick={open} data-testid="workspace-sidebar-invite">
        <SidebarGlyph kind="invite" />
        <span>
          <strong>{t("mrnoteWorkspace.workspace.invite.title")}</strong>
          <span className={styles.cardText}>{t("mrnoteWorkspace.workspace.invite.body")}</span>
        </span>
      </button>
      {sheet}
    </div>
  );
}

// ---- The foot: workspace, help, apps -------------------------------------------------------

/** A visitor's foot (signed out): the workspace row is the try-it notebook's (its menu asks for an account), and the
 * person's row is the host's signed-out row (登录, 免费注册). */
export interface SidebarFootVisitor {
  readonly title: string;
  readonly onWorkspace: () => void;
  readonly account: ReactNode;
}

export function SidebarFootLate({ notebookId, visitor }: { readonly notebookId: string; readonly visitor?: SidebarFootVisitor }) {
  const t = useTranslations("console-notebooks");
  return (
    <>
      <div className={styles.tray}>
        <MinimizedTray />
      </div>
      <div className={styles.foot} data-testid="workspace-sidebar-foot">
        <OfficeWorkspaceSwitcher
          notebookId={notebookId}
          look={{ root: styles.switcher, button: styles.switcherButton, title: styles.switcherTitle, menu: `${styles.popover} ${styles.popoverUp} ${styles.switcherMenu}` }}
          visitor={visitor ? { title: visitor.title, onPress: visitor.onWorkspace } : undefined}
        />
        <button
          type="button"
          className={styles.footIcon}
          aria-label={t("mrnoteWorkspace.workspace.help")}
          title={t("mrnoteWorkspace.workspace.help")}
          // the workspace's keyboard help (components/console/ShortcutsHelp) answers "?"
          onClick={() => document.dispatchEvent(new KeyboardEvent("keydown", { key: "?", bubbles: true }))}
          data-testid="workspace-sidebar-help"
        >
          <ButtonGlyph kind="help" size={16} />
        </button>
        <a
          className={styles.footIcon}
          href="/office/download"
          target="_blank"
          rel="noreferrer"
          aria-label={t("mrnoteWorkspace.workspace.apps")}
          title={t("mrnoteWorkspace.workspace.apps")}
          data-testid="workspace-sidebar-apps"
        >
          <ButtonGlyph kind="apps" size={16} />
        </a>
      </div>
      <div className={styles.account}>{visitor ? visitor.account : <NotebookSidebarAccount />}</div>
    </>
  );
}

// ---- Inbox: the side panel (InboxSidePanel.tsx), in this late chunk ----------------------------

export { InboxSidePanel } from "./InboxSidePanel";

// ---- Quick Find: "Search or ask" -----------------------------------------------------------


export { QuickFind } from "./QuickFind";

// ---- a page's sharing (a page dropped on Shared or Private: who may see it is chosen here) ---

export function PageShareSheet({
  notebookId,
  page,
  onClose,
}: {
  readonly notebookId: string;
  readonly page: { readonly pageId: string; readonly title: string };
  readonly onClose: () => void;
}) {
  return <OfficeWorkspaceShareSheet notebookId={notebookId} open file={page} onOpenChange={(open) => !open && onClose()} />;
}
