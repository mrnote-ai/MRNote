"use client";

/*!
 * MR Office - https://mroffice.ai
 * Copyright (C) 2026 MRNote. SPDX-License-Identifier: AGPL-3.0-only
 * Licensed under the GNU AGPL v3 with the additional terms in NOTICE.md.
 */
/**
 * TipTap extension wiring for the collaborative editing foundation.
 *
 * Builds the `Collaboration` + `CollaborationCaret` extension pair bound to a
 * {@link CollabSession}'s Y.Doc + awareness. This is the ONLY place that imports
 * the TipTap collaboration packages, and it is called by NoteEditor ONLY when
 * the `USE_COLLAB_EDITING` flag is ON — so the OFF path never loads these
 * extensions and the editor's existing history/content path is unchanged.
 *
 * IMPORTANT: TipTap's `Collaboration` extension replaces the default ProseMirror
 * history (undo/redo is driven by the Yjs undo manager). The caller therefore
 * disables StarterKit's `history` ONLY when collab is on (see NoteEditor); this
 * module assumes the history has already been removed from the base extension
 * list when these are appended.
 */

import { MappablePosition, getUpdatedPosition, type AnyExtension, type Content, type Editor } from "@tiptap/core";
import Collaboration, { type CollaborationOptions, type CollaborationStorage } from "@tiptap/extension-collaboration";
import CollaborationCaret from "@tiptap/extension-collaboration-caret";
import { initProseMirrorDoc, relativePositionToAbsolutePosition, yCursorPlugin, yUndoPluginKey, yCursorPluginKey, ySyncPluginKey } from "@tiptap/y-tiptap";
import type { JSONContent } from "@tiptap/core";
import type { Awareness } from "y-protocols/awareness";
import { Plugin, type Transaction } from "@tiptap/pm/state";
import type { Node as PMNode } from "@tiptap/pm/model";
import { Mapping, type StepMap } from "@tiptap/pm/transform";
import { installPositionalTextWrites, mappingTextRunPlaces, withTextRunPlaces } from "./y-text-run-write";
import * as Y from "yjs";
import type { CollabSession } from "./collab-provider";
import { installBranchSafeHistory } from "./branch-safe-undo";
import { isLocalUsersOtherConnection, sanitizeCollabUser } from "./collab-state";
import { registerDocAwareness } from "./doc-awareness";
import { cachedSelfCollabIdentity } from "./self-identity";
import { PagedDocumentBridge, PAGED_CANONICAL_REMOTE_META, type PagedDocumentBridgeIssue } from "./paged-document-bridge";
import { MAX_DRAWN_CARETS, publishPeerCarets, type PeerCaret } from "./peer-caret-overlay";
import { COLLABORATIVE_DOCUMENT_ATTRS_REMOTE_META } from "../../components/console/editor/native-document/collaborationDocumentAttrs";
import { REBALANCE_META } from "../../components/console/editor/native-document/paged/pageRebalanceExtension";
import { SAVED_WITHOUT_HISTORY_META } from "../../components/console/editor/native-document/readOnlyTransactionAuthority";
import { MRNOTE_BLOCK_IDENTITY_META } from "../../components/console/editor/native-document/blockIds";

const initialDocuments = new WeakMap<
  Editor,
  ReturnType<typeof initProseMirrorDoc>
>();

function whiteboardCreationHistoryGuard() {
  return new Plugin({
    view(view) {
      const manager = yUndoPluginKey.getState(view.state)?.undoManager as Y.UndoManager | undefined;
      if (!manager) return {};
      // An undo must take back the whole of what its step inserted, also the
      
      const restoreHistory = installBranchSafeHistory(manager);
      const doc = manager.doc;
      const originalFilter = manager.deleteFilter;
      let insertions: ReturnType<typeof Y.createDeleteSet> | null = null;
      const before = (transaction: Y.Transaction) => {
        if (transaction.origin !== manager) return;
        const stack = manager.undoing ? manager.undoStack : manager.redoStack;
        insertions = stack.at(-1)?.insertions ?? null;
      };
      const after = (transaction: Y.Transaction) => {
        if (transaction.origin === manager) insertions = null;
      };
      type HistoryType = Pick<Y.AbstractType<never>, "_map" | "_item">;
      const hasPeerContent = (type: HistoryType): boolean => {
        for (const item of type._map.values()) {
          if (!item.deleted && item.id.client !== doc.clientID) return true;
        }
        if (type instanceof Y.XmlElement) {
          for (const child of type.toArray()) {
            if (child._item && !child._item.deleted && child._item.id.client !== doc.clientID) return true;
            if (hasPeerContent(child)) return true;
          }
        }
        return false;
      };
      const filter = (item: Y.Item): boolean => {
        if (insertions) {
          let type: HistoryType | null = item.content instanceof Y.ContentType
            ? item.content.type : item.parent instanceof Y.AbstractType ? item.parent : null;
          while (type) {
            const creation = type._item;
            if (type instanceof Y.XmlElement && creation &&
                (type.nodeName === "whiteboardObject" || type.nodeName === "whiteboard") &&
                Y.isDeleted(insertions, creation.id) && hasPeerContent(type)) return false;
            type = creation?.parent instanceof Y.AbstractType ? creation.parent : null;
          }
        }
        return originalFilter(item);
      };
      doc.on("beforeTransaction", before);
      doc.on("afterTransaction", after);
      manager.deleteFilter = filter;
      return { destroy() {
        doc.off("beforeTransaction", before);
        doc.off("afterTransaction", after);
        if (manager.deleteFilter === filter) manager.deleteFilter = originalFilter;
        restoreHistory();
      } };
    },
  });
}

const InitializedCollaboration = Collaboration.extend({
  onBeforeCreate(event) {
    this.parent?.(event);
    const fragment =
      this.options.fragment ??
      this.options.document?.getXmlFragment(this.options.field ?? "default");
    if (!fragment?.length) return;
    // Start from the room itself, not a saved JSON seed or an empty editor.
    // The upstream fallback rebuilds the whole document then clamps the old
    // numeric caret into it; in a paged document that can point at pageBlock
    // instead of inline content. Its supported initial mapping avoids that
    // replacement entirely and preserves legal image/node selections too.
    const initial = initProseMirrorDoc(fragment, this.editor.schema);
    if (!initial.doc.type.validContent(initial.doc.content)) return;
    // TipTap's createNodeFromContent accepts a PM Node at runtime. Keep the
    // exact nodes used by the mapping; a JSON copy would discard that identity.
    this.editor.options.content = initial.doc as unknown as Content;
    initialDocuments.set(this.editor, initial);
  },
  addProseMirrorPlugins() {
    const initial = initialDocuments.get(this.editor);
    initialDocuments.delete(this.editor);
    // Options are freshly resolved for each TipTap lifecycle hook. Supply the
    // map in this plugin-construction context, shared by the parent factory.
    // A later remount must not reuse the original bootstrap receipt.
    if (initial && this.editor.state.doc === initial.doc) {
      this.options.ySyncOptions = {
        ...this.options.ySyncOptions,
        mapping: initial.mapping,
      };
    }
    return [...(this.parent?.() ?? []), whiteboardCreationHistoryGuard(), positionalTextWrites()];
  },
});

/**
 * The legacy room binding writes each key where it was typed and with its
 * formatting (y-text-run-write, TRIAGE 47): the steps since the document the
 * room last agreed with are kept, and each binding write is given them.
 */
function positionalTextWrites() {
  // The view's document as the room holds it, and the steps since.
  const tracker: { base: PMNode | null; maps: StepMap[]; doc: PMNode | null } = { base: null, maps: [], doc: null };
  const agree = (doc: PMNode) => { tracker.base = doc; tracker.maps = []; tracker.doc = doc; };
  return new Plugin({
    state: {
      init: (_config, state) => { agree(state.doc); return null; },
      apply: (tr, value, oldState, newState) => {
        const sync = tr.getMeta(ySyncPluginKey) as { isChangeOrigin?: boolean } | undefined;
        // The room's own content rendered into the view (a collaborator's
        // change, Undo/Redo): the view is the room's again.
        if (sync?.isChangeOrigin) agree(newState.doc);
        else {
          if (tracker.doc !== oldState.doc) tracker.base = null;
          if (tr.docChanged) tracker.maps.push(...tr.mapping.maps);
          tracker.doc = newState.doc;
        }
        return value;
      },
    },
    view(view) {
      const binding = ySyncPluginKey.getState(view.state)?.binding as
        | { mapping: Map<unknown, unknown>; isOMark: Map<unknown, boolean>; _prosemirrorChanged: (doc: PMNode) => void }
        | undefined;
      if (!binding) return {};
      installPositionalTextWrites(binding);
      const write = binding._prosemirrorChanged;
      binding._prosemirrorChanged = function positionalWrite(doc: PMNode) {
        const places = tracker.base && tracker.doc === doc && tracker.maps.length > 0
          ? mappingTextRunPlaces(doc, new Mapping(tracker.maps)) : null;
        withTextRunPlaces(places, () => write.call(binding, doc));
        agree(doc);
      };
      return { destroy() { if (binding._prosemirrorChanged !== write) binding._prosemirrorChanged = write; } };
    },
  });
}

export interface CollabExtensionOptions {
  session: CollabSession;
  /** Local collaborator identity rendered on the caret label. */
  user: { name?: unknown; color?: unknown };
  /** Y.Doc fragment field name. Defaults to TipTap's `"default"`. */
  field?: string;
  /** Explicitly selected only after the native consumer negotiates canonical originals. */
  canonical?: boolean;
  mayWrite?: () => boolean;
  canonicalNetworkModel?: () => boolean;
  /** See PagedDocumentBridgeOptions.durableOriginals. */
  durableOriginals?: boolean;
  onPagedIssue?: (issue: PagedDocumentBridgeIssue | null) => void;
  /** With `canonical`: the legacy page room's logical binding (see
   * PagedDocumentBridgeOptions.upgradeLegacyRoom). */
  upgradeLegacyRoom?: boolean;
  /** See PagedDocumentBridgeOptions.initialLayoutReceipt. */
  initialLayoutReceipt?: (canonical?: JSONContent, root?: object) => unknown;
  /** See PagedDocumentBridgeOptions.initialLayoutSizes. */
  initialLayoutSizes?: () => number[] | null;
  /** See PagedDocumentBridgeOptions.initialLayoutReceiptPending. */
  initialLayoutReceiptPending?: () => boolean;
}

/** Route the existing native attribute publisher through the canonical
 * view's personal history. Hydration/repair callers pass historical:false. */
export function publishCanonicalDocumentAttrs(
  editor: Editor, publish: () => boolean, options: { historical: boolean },
): boolean {
  const bridge = (editor.storage.collaboration as (CollaborationStorage & {
    pagedBridge?: PagedDocumentBridge | null;
  }) | undefined)?.pagedBridge;
  return bridge ? bridge.publishDocumentAttrs(publish, options) : publish();
}

/** Explicit Save materializes only verified view maintenance, never author
 * content that failed to reach its original collaborative model. */
export function prepareCanonicalDocumentExplicitSave(editor: Editor): boolean {
  const bridge = (editor.storage.collaboration as (CollaborationStorage & {
    pagedBridge?: PagedDocumentBridge | null;
  }) | undefined)?.pagedBridge;
  return bridge?.prepareExplicitSave() ?? false;
}

/** Merge a draft this tab kept but could not save into the page's room and
 * view (PagedDocumentBridge.adoptRecoveredContent); false until the bridge
 * can take it. */
export function adoptRecoveredDocumentContent(editor: Editor, content: unknown, sameBase: boolean, baseContent?: unknown,
  options?: { baseOnlyIfHeld?: boolean; fallbackBaseContent?: unknown }): boolean {
  const bridge = (editor.storage.collaboration as (CollaborationStorage & {
    pagedBridge?: PagedDocumentBridge | null;
  }) | undefined)?.pagedBridge;
  return bridge?.adoptRecoveredContent(content, sameBase, baseContent, options) ?? false;
}

/** The pen was picked up: PagedDocumentBridge.warmForFirstEdit. */
export function warmDocumentRoomForFirstEdit(editor: Editor): void {
  (editor.storage?.collaboration as (CollaborationStorage & {
    pagedBridge?: PagedDocumentBridge | null;
  }) | undefined)?.pagedBridge?.warmForFirstEdit();
}

/** Whether the page's room has been read into the view (false without one). */
export function documentRoomEstablished(editor: Editor): boolean {
  const bridge = (editor.storage?.collaboration as (CollaborationStorage & {
    pagedBridge?: PagedDocumentBridge | null;
  }) | undefined)?.pagedBridge;
  return bridge?.isEstablished() ?? false;
}

/** Waits up to `timeoutMs` for the page's room to be read into the view
 * (PagedDocumentBridge.whenEstablished) before an explicit save prepares it.
 * True at once without a canonical bridge (nothing to wait for: the
 * preparation reports `no_bridge` as before); false when the bridge closed or
 * the time ran out, and the preparation then refuses as it always did. */
export function waitForDocumentRoomEstablished(editor: Editor, timeoutMs: number): Promise<boolean> {
  const bridge = (editor.storage?.collaboration as (CollaborationStorage & {
    pagedBridge?: PagedDocumentBridge | null;
  }) | undefined)?.pagedBridge;
  return bridge ? bridge.whenEstablished(timeoutMs) : Promise.resolve(true);
}

/** The blocks merges into the room kept twice since last asked (scheme C). */
export function takeDocumentRecoveryConflicts(editor: Editor): Array<{ kept: string | null; copy: string | null }> {
  const bridge = (editor.storage?.collaboration as (CollaborationStorage & {
    pagedBridge?: PagedDocumentBridge | null;
  }) | undefined)?.pagedBridge;
  return bridge?.takeRecoveryConflicts() ?? [];
}

/** Why the last prepareCanonicalDocumentExplicitSave refused, as a
 * content-free code for save diagnostics; `no_bridge` without a canonical bridge. */
export function canonicalDocumentExplicitSaveRefusal(editor: Editor): string | null {
  const bridge = (editor.storage.collaboration as (CollaborationStorage & {
    pagedBridge?: PagedDocumentBridge | null;
  }) | undefined)?.pagedBridge;
  return bridge ? bridge.lastExplicitSaveRefusal() : "no_bridge";
}

/** Attribute observers run synchronously inside Undo/Redo. The consumer can
 * persist this view's history operation while skipping peer-only updates. */
export function isCanonicalDocumentHistoryTransaction(editor: Editor): boolean {
  return Boolean((editor.storage.collaboration as (CollaborationStorage & {
    pagedBridge?: PagedDocumentBridge | null;
  }) | undefined)?.pagedBridge?.isApplyingHistory());
}

/** TipTap emits one update for the complete appendTransaction batch. A
 * selection-only root may have triggered non-history identity maintenance;
 * persisting that view would bypass the canonical bridge's authoring rules. */
export function hasCanonicalDocumentAuthoringTransaction(
  transaction: Transaction | undefined,
  appendedTransactions: readonly Transaction[] = [],
): boolean {
  return [transaction, ...appendedTransactions].some(tr => tr?.docChanged &&
    (tr.getMeta("addToHistory") !== false || tr.getMeta(SAVED_WITHOUT_HISTORY_META) === true) &&
    !tr.getMeta(REBALANCE_META) &&
    !tr.getMeta(PAGED_CANONICAL_REMOTE_META) &&
    !tr.getMeta(COLLABORATIVE_DOCUMENT_ATTRS_REMOTE_META));
}

/**
 * The legacy page room delivered this update: a collaborator's change (or the
 * shared document-attribute map) projected into this view, followed only by
 * the closed, non-undoable maintenance plugins append to any document change.
 * It is not this member's authoring. Local typing, commands and this view's
 * own Yjs Undo/Redo (`isUndoRedoOperation`) are.
 */
export function isLegacyRoomProjectionUpdate(
  transaction: Transaction | undefined,
  appendedTransactions: readonly Transaction[] = [],
): boolean {
  if (!transaction?.docChanged) return false;
  const sync = transaction.getMeta(ySyncPluginKey) as
    | { isChangeOrigin?: unknown; isUndoRedoOperation?: unknown }
    | undefined;
  const delivered =
    (sync?.isChangeOrigin === true && sync.isUndoRedoOperation !== true) ||
    transaction.getMeta(COLLABORATIVE_DOCUMENT_ATTRS_REMOTE_META) === true;
  return delivered && appendedTransactions.every((tr) => !tr.docChanged ||
    tr.getMeta("addToHistory") === false || Boolean(tr.getMeta(REBALANCE_META)) ||
    tr.getMeta(MRNOTE_BLOCK_IDENTITY_META) === true);
}

/**
 * Render a remote collaborator's caret + name label. The user fields are
 * re-sanitized here (defense in depth: the awareness payload is peer-supplied),
 * so the color only ever reaches the DOM as a validated `#rrggbb` value and the
 * name is set via `textContent` (never `innerHTML`), preventing markup injection.
 */
function renderCollabCaret(rawUser: Record<string, unknown>): HTMLElement {
  const user = sanitizeCollabUser(
    rawUser as { name?: unknown; color?: unknown },
  );

  const caret = document.createElement("span");
  caret.classList.add("collab-caret");
  caret.setAttribute("style", `border-color: ${user.color}`);

  const label = document.createElement("div");
  label.classList.add("collab-caret__label");
  label.setAttribute("style", `background-color: ${user.color}`);
  // textContent (not innerHTML) — the name is untrusted peer input.
  label.textContent = user.name;

  caret.appendChild(label);
  return caret;
}

export { MAX_DRAWN_CARETS };

/**
 * The others' carets in a y-prosemirror editor, where its caret plugin draws
 * them: each member's awareness `cursor` (relative positions) read against
 * the editor's binding. This person's other tabs and members the plugin's
 * filter leaves out are not listed.
 */
export function ySyncPeerCarets(
  view: { readonly state: Parameters<typeof ySyncPluginKey.getState>[0] },
  awareness: Awareness,
  filter?: (currentClientId: number, userClientId: number, state: unknown) => boolean,
): PeerCaret[] {
  const ystate = ySyncPluginKey.getState(view.state) as
    | { doc?: Y.Doc; type?: Y.XmlFragment; binding?: { mapping: unknown } | null }
    | undefined;
  if (!ystate?.doc || !ystate.type || !ystate.binding) return [];
  const states = awareness.getStates() as Map<number, Record<string, unknown>>;
  const max = Math.max(view.state.doc.content.size - 1, 0);
  const carets: PeerCaret[] = [];
  for (const [clientId, value] of states) {
    if (clientId === awareness.clientID || !value) continue;
    const cursor = value.cursor as { anchor?: unknown; head?: unknown } | null | undefined;
    if (!cursor?.anchor || !cursor.head) continue;
    if (filter && !filter(ystate.doc.clientID, clientId, value)) continue;
    if (isLocalUsersOtherConnection(states, awareness.clientID, value)) continue;
    try {
      const at = (relative: unknown) =>
        relativePositionToAbsolutePosition(
          ystate.doc!,
          ystate.type!,
          Y.createRelativePositionFromJSON(relative),
          ystate.binding!.mapping as Parameters<typeof relativePositionToAbsolutePosition>[3],
        );
      const anchor = at(cursor.anchor);
      const head = at(cursor.head);
      if (anchor === null || head === null) continue;
      const user = sanitizeCollabUser((value.user ?? {}) as { id?: unknown; name?: unknown; color?: unknown });
      carets.push({ clientId, userId: user.id, name: user.name, color: user.color, anchor: Math.min(anchor, max), head: Math.min(head, max) });
    } catch {
      /* a cursor this document cannot place: not listed */
    }
  }
  return carets;
}

/** The caret filter for one editor: never its own, nor its user's other
 * connections, and only the `MAX_DRAWN_CARETS` most recently moved once the
 * room holds more. */
export function recentCaretFilter(awareness: Awareness, limit = MAX_DRAWN_CARETS): {
  filter: (currentClientId: number, userClientId: number, state: unknown) => boolean;
  dispose: () => void;
} {
  const movedAt = new Map<number, number>();
  let tick = 0;
  let drawn: Set<number> | null = null;
  let drawnAt = -1;
  const onChange = ({ added, updated, removed }: { added: number[]; updated: number[]; removed: number[] }) => {
    for (const id of [...added, ...updated]) movedAt.set(id, ++tick);
    for (const id of removed) movedAt.delete(id);
  };
  awareness.on("change", onChange);
  return {
    filter(currentClientId, userClientId, state) {
      if (currentClientId === userClientId) return false;
      if (isLocalUsersOtherConnection(
        awareness.getStates() as Map<number, Record<string, unknown>>, currentClientId, state,
      )) return false;
      if (awareness.getStates().size - 1 <= limit) return true;
      if (drawn === null || drawnAt !== tick) {
        drawn = new Set([...movedAt.entries()]
          .filter(([id]) => id !== currentClientId)
          .sort((left, right) => right[1] - left[1])
          .slice(0, limit)
          .map(([id]) => id));
        drawnAt = tick;
      }
      return drawn.has(userClientId);
    },
    dispose() { awareness.off("change", onChange); },
  };
}

/**
 * Build the collaboration extension pair for a live session. Returns an empty
 * array if (defensively) no session/doc is available, so a caller that flips the
 * flag on before a session exists simply gets the non-collab editor.
 */







function extendedFor<T extends AnyExtension>(parent: AnyExtension, child: T): T {
  if ((parent as { child: unknown }).child === child) (parent as { child: unknown }).child = null;
  return child;
}

export function buildCollabExtensions(
  options: CollabExtensionOptions | null | undefined,
): AnyExtension[] {
  if (!options?.session?.ydoc) return [];
  const { session, user, field } = options;
  // Plugins that hold only the document reach the members' presence through it.
  registerDocAwareness(session.ydoc, session.awareness);
  // Configure the caret with the RESOLVED profile whenever it is already
  // known. This matters because CollaborationCaret re-stamps its CONFIGURED
  // user into awareness on every plugin-view init (every editor rebuild), so
  // a placeholder here becomes what peers see — the session's identity guard
  // repairs it, but starting correct avoids the visible flash entirely.
  // Falls back to awareness (already-published identity), then the caller's
  // placeholder.
  const cached = cachedSelfCollabIdentity();
  const live = session.awareness.getLocalState()?.user as
    { name?: unknown; color?: unknown } | undefined;
  const safeUser = sanitizeCollabUser(
    cached?.name
      ? { name: cached.name, color: cached.color }
      : typeof live?.name === "string" && live.name.trim()
        ? live
        : user,
  );

  const collaboration = options.canonical ? extendedFor(InitializedCollaboration, InitializedCollaboration.extend<CollaborationOptions, CollaborationStorage & { pagedBridge: PagedDocumentBridge | null }>({
    addStorage() { return { isDisabled: false, pagedBridge: null }; },
    onBeforeCreate(event) {
      if (!this.editor.schema.nodes.pageBlock) { this.parent?.(event); return; }
      this.editor.utils.createMappablePosition = position => this.storage.pagedBridge?.createMappablePosition(position) ?? new MappablePosition(position);
      this.editor.utils.getUpdatedPosition = (position, transaction) => this.storage.pagedBridge?.getUpdatedPosition(position, transaction) ?? getUpdatedPosition(position, transaction);
    },
    addProseMirrorPlugins() {
      if (!this.editor.schema.nodes.pageBlock) return this.parent?.() ?? [];
      const bridge = new PagedDocumentBridge({
        session, schema: this.editor.schema, editor: this.editor, field,
        mayWrite: options.mayWrite,
        canonicalNetworkModel: options.canonicalNetworkModel,
        durableOriginals: options.durableOriginals,
        onIssue: options.onPagedIssue,
        upgradeLegacyRoom: options.upgradeLegacyRoom,
        initialLayoutReceipt: options.initialLayoutReceipt,
        initialLayoutSizes: options.initialLayoutSizes,
        initialLayoutReceiptPending: options.initialLayoutReceiptPending,
      });
      this.storage.pagedBridge = bridge;
      return [...bridge.plugins, whiteboardCreationHistoryGuard()];
    },
    addCommands() {
      const inherited = this.parent?.();
      return {
        ...inherited,
        undo: () => props => {
          const bridge = this.storage.pagedBridge;
          if (!bridge) return inherited?.undo?.()(props) ?? false;
          props.tr.setMeta("preventDispatch", true);
          return bridge.history("undo", Boolean(props.dispatch));
        },
        redo: () => props => {
          const bridge = this.storage.pagedBridge;
          if (!bridge) return inherited?.redo?.()(props) ?? false;
          props.tr.setMeta("preventDispatch", true);
          return bridge.history("redo", Boolean(props.dispatch));
        },
      };
    },
    onDestroy() { this.storage.pagedBridge?.destroy(); this.storage.pagedBridge = null; },
  })) : InitializedCollaboration;
  const caretBase = options.canonical ? extendedFor(CollaborationCaret, CollaborationCaret.extend({
    addProseMirrorPlugins() {
      const plugins = this.parent?.() ?? [];
      return this.editor.schema.nodes.pageBlock
        ? plugins.filter(plugin => plugin.spec.key !== yCursorPluginKey)
        : plugins;
    },
  })) : CollaborationCaret;
  const caret = extendedFor(caretBase, caretBase.extend({
    addProseMirrorPlugins() {
      const plugins = this.parent?.() ?? [];
      const index = plugins.findIndex(plugin => plugin.spec.key === yCursorPluginKey);
      if (index < 0) return plugins;
      // The same caret plugin, drawing only the most recently moved carets.
      const recent = recentCaretFilter(session.awareness);
      const cursor = yCursorPlugin(session.awareness, {
        cursorBuilder: renderCollabCaret,
        selectionBuilder: this.options.selectionRender,
        awarenessStateFilter: recent.filter,
      });
      const release = new Plugin({ view: () => ({ destroy: recent.dispose }) });
      // The same carets for what else shows where people are (the status
      
      // them in the text itself, the paged bridge on its own layer.
      const feed = new Plugin({
        view(view) {
          let frame = 0;
          const publish = () => {
            frame = 0;
            if (!view.isDestroyed) publishPeerCarets(view, ySyncPeerCarets(view, session.awareness, recent.filter));
          };
          const schedule = () => {
            if (frame === 0 && typeof requestAnimationFrame === "function") frame = requestAnimationFrame(publish);
          };
          session.awareness.on("change", schedule);
          schedule();
          return {
            update: schedule,
            destroy: () => {
              session.awareness.off("change", schedule);
              if (frame !== 0 && typeof cancelAnimationFrame === "function") cancelAnimationFrame(frame);
              publishPeerCarets(view, []);
            },
          };
        },
      });
      return [...plugins.slice(0, index), cursor, release, feed, ...plugins.slice(index + 1)];
    },
  }));
  return [
    collaboration.configure({
      document: session.ydoc,
      ...(field ? { field } : {}),
    }),
    caret.configure({
      provider: { awareness: session.awareness },
      user: { name: safeUser.name, color: safeUser.color },
      render: renderCollabCaret,
    }),
  ];
}
