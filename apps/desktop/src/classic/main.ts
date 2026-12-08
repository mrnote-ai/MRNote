/*!
 * MR Office - https://mroffice.ai
 * Copyright (C) 2026 MRNote. SPDX-License-Identifier: AGPL-3.0-only
 * Licensed under the GNU AGPL v3 with the additional terms in NOTICE.md.
 */
/**
 * MR Note Classic for macOS and Windows (docs/desktop-classic.md), and MR
 * Office, the same app entered as an office suite only (./product.ts,
 * ../../products.cjs: its own name, data folder, link scheme and update
 * feed; its windows pinned to the web app's office surface, ./surface.ts).
 *
 * Unlike the online app (../main.ts), which is a window onto the site, this
 * app runs MR Note's notebooks and editors on the person's own computer: it
 * starts the local API and web server (services.ts), shows their pages in
 * its windows, and keeps every notebook and file on this computer. Only AI
 * reaches the internet, through the person's MR Note sign-in (ai-account.ts).
 *
 * Security:
 * - the two services listen on 127.0.0.1 only, on ports chosen at launch;
 *   the web server serves only requests carrying this launch's secret, which
 *   only the app's own session holds (a cookie set here), and the API signs
 *   the windows in with a launch token only the two services know;
 * - every page runs sandboxed with context isolation and no Node; it reaches
 *   the app only through the preload bridge (preload.ts), answered for the
 *   main frame of the app's own origin only;
 * - other links open in the default browser; nothing else loads.
 */

import type { ChildProcess } from "node:child_process";
import { randomUUID } from "node:crypto";
import fs from "node:fs";
import net from "node:net";
import path from "node:path";
import {
  app,
  BrowserWindow,
  dialog,
  ipcMain,
  Menu,
  net as electronNet,
  Notification,
  powerMonitor,
  session,
  shell,
  type BrowserWindowConstructorOptions,
  type Session,
  type WebContents,
  webContents,
} from "electron";

import { showContextMenu } from "../context-menu";
import { answerSystemAudioRequest, installSystemAudioBridge } from "../system-audio";
import { configureDefaultApp, defaultAppExtensions, defaultAppState, makeDefaultApp } from "../default-app";
import { LaunchOffer, readDefaultAppChoice, shouldOfferDefaultApp, writeDefaultAppChoice } from "../default-app-offer";
import { isOpenablePath, MAX_OPEN_FILE_PART_BYTES, openablePathsFromArgv, readOpenedFiles, readOpenFilePart } from "../files";
import { loadBundledPage } from "../bundled-page";
import { FocusOrder } from "../document-target";
import { aiScreenEnabled, autoSaveToOriginalEnabled, readLanding, readSettings, writeLanding, writeSettings } from "./desktop-settings";
import { chosenByCookieChange, isLocale, LOCALE_CHOSEN_COOKIE, launchLocale, localizedRoute, shownLocale, stripLocale, type Locale } from "./locale";
import { registerAiScreen } from "./ai-screen";
import {
  countOpened,
  countUsage,
  countWrite,
  setUsageReportsEnabled,
  startUsageReports,
  usageReportsEnabled,
} from "./usage-report";
import {
  linkOf,
  linkOriginal,
  nameLocalFilesAtStart,
  originalLinksStore,
  originalOf,
  pageOfUnchangedFile,
  pathOfToken,
  registerLocalFile,
  savedStateOf,
  unchangedSinceLinked,
  writeFileAtomically,
} from "./local-files";
import { buildMenu } from "../menu";
import { allowPermission } from "../permissions";
import {
  checkForUpdatesAfterSignIn,
  checkForUpdatesNow,
  checkInline,
  downloadUpdateNow,
  installUpdateNow,
  isLocalFeedBuild,
  onUpdateStatus,
  quittingToInstall,
  setBetaUpdates,
  setReopenInBackground,
  setSettleBeforeInstall,
  startUpdateChecks,
  updateStatus,
} from "../updates";
import { setUpdateLocale } from "../update-text";
import { appLocale, appSpeaksChinese, onAppLocaleChange, setAppLocale, systemLanguageTags } from "../app-locale";
import {
  type AiAccount,
  challengeFor,
  CLASSIC_PROTOCOL,
  codeFromLink,
  connectUrl,
  fetchProfile,
  forgetAccount,
  linksFromArgv,
  newVerifier,
  readAccount,
  redeem,
  refreshAccount,
  revoke,
  saveAccount,
} from "./ai-account";
import { CONNECT_TTL_MS, PendingConnect } from "./connect-pending";
import {
  installLibreOffice,
  type LibreOfficeContext,
  libreOfficeSpace,
  libreOfficeStatus,
  removeLibreOffice,
  prefetchLibreOffice,
} from "./libreoffice";
import {
  cancelLocalModelDownload,
  type LocalModelContext,
  localModelDir,
  localModelStatus,
  pauseLocalModelDownload,
  removeLocalModelFiles,
  startLocalModelDownload,
} from "./local-model";
import { OndemandAssets } from "./ondemand-assets";
import { chooseWebPort, lastWebServerHolds, parseLastWebServer, usablePort } from "./web-port";
import {
  apiEnv,
  dataDir,
  cloudOrigin,
  layout,
  markApiUp,
  apiUp,
  type Launch,
  type Layout,
  prepareLaunch,
  profileFile,
  type Service,
  API_LATE_ENV,
  splitLateEnv,
  startService,
  stopService,
  stopServiceGracefully,
  WEB_LATE_ENV,
  webEnv,
} from "./services";
import { stopWasAsked } from "./service-stops";
import { endLeftovers, endProcessTree, reapLater, recordProcess } from "./service-leftovers";
import { setProcessGuardLog } from "./process-guards";
import { maximizeAsShown, maximizeAtCreation } from "./remembered-maximize";
import { serviceExitAction, type ServiceExitAction } from "./service-exit-policy";
import { handoverKeyHold, handsOverWordDocument, type HandoverKeyHold } from "./handover-keys";
import { printerEnabled, startPrinter } from "./printer";
import { PRODUCT, productDisplayName, productWords } from "./product";
import { integrateLinuxDesktop, linuxDesktopId } from "./linux-desktop";
import { officeSurfaceRedirect, withOfficeSurface } from "./surface";
import { registerAgentComputer } from "./agent-computer";
import { registerPlaces } from "./places-ipc";
import { startAgentControl } from "./agent-control";
import { vibeCheckerEnabled } from "./vibe-checker";
import { startVibeCheckerProcess } from "./vibe-checker-process";
import {
  applyPrelaunchDefault,
  BACKGROUND_ARG,
  choosePrelaunch,
  launchedInBackground,
  prelaunchAvailable,
  prelaunchEnabled,
} from "./prelaunch";
import { backgroundRestartAllowed, backgroundRestartArgs, noteReopenInBackground, takeReopenInBackground } from "./prelaunch-agent";
import { EDITOR_HOST_ARG, EditorHostKeepAlive, isEditorHostLink, launchedForEditorHost } from "./editor-host-launch";
import { destroyTray, keepInTrayOnClose, relabelTray, setKeepInTrayOnClose, showTray, trayAvailable } from "./tray";
import { markQuitCancelled, markQuitUnderWay, quitUnderWay } from "../quit-state";
import { LeavePrompts } from "../leave-prompt";
import {
  lastPageWindowAction,
  livePageWindows,
  OpenAtReady,
  relaunchArgsOf,
  reopenAction,
  startFailureNotice,
} from "./window-lifecycle";
import { launchCacheKey, usableLaunchCache } from "./launch-cache";
import {
  coverWindow,
  documentThumbnail,
  instantDocument,
  hasHomeSnapshot,
  type InstantCover,
  type InstantKind,
  registerInstantScheme,
  saveHomeSnapshot,
} from "./instant-view";
import { applyWindowFrameSwitches, guardWindowFrames } from "../vibe-frame-guard";

export const APP_NAME = PRODUCT.displayName.en;
/**
 * The name the app runs under, never changed: its data folder (notebooks,
 * sign-in), its logs and its Keychain item ("<name> Safe Storage") are all
 * named after it. The brand's spelling (APP_NAME) is only for what people
 * read; renaming the app itself moved 0.1.2's users onto an empty folder and
 * a Keychain item that could not read their sign-in.
 */
const APP_RUNTIME_NAME = PRODUCT.runtimeName;
const APP_ID = PRODUCT.appId;
const SHELL_COOKIE = "mrai_desktop_shell";
/** MR Office's routes carry the office surface (./surface.ts), from the first load on. */
const onSurface = (route: string) => (PRODUCT.surface === "office" ? withOfficeSurface(route) : route);
const HOME_ROUTE = onSurface(PRODUCT.homeRoute);
const OPEN_ROUTE = onSurface(PRODUCT.openRoute);
const NOTEBOOK_WARM_ROUTE = onSurface("/app/notebooks/00000000-0000-4000-8000-000000000000");
/** How often a running app asks the site for its switches again. */
const PROFILE_REFRESH_MS = 30 * 60_000;

const zh = appSpeaksChinese;
/** Automated checks: windows render but never come on screen. */
const HIDDEN = process.env.MRAI_CLASSIC_HIDDEN === "1";
const say = (zhText: string, enText: string) => (zh() ? zhText : enText);
/** The product's name as people read it, in the app's language. */
const appName = () => productDisplayName(zh());

let where: Layout;
/** Ends the window checker's process (./vibe-checker-process.ts). */
let stopVibeChecker: (() => void) | null = null;
let launch: Launch | null = null;
let api: Service | null = null;
let web: Service | null = null;
let quitting = false;
let ready = false;
let account: AiAccount | null = null;

/** Documents and links that arrived before the windows could show them. */
let pendingAtLaunch: string[] = openablePathsFromArgv(process.argv.slice(1));
let linksAtLaunch: string[] = linksFromArgv(process.argv.slice(1));
/** Documents waiting for the window that will show them, by webContents id. */
const pendingByContents = new Map<number, string[]>();
/** The files each window opened, by webContents id (save back, below). */
const originalsByContents = new Map<number, string[]>();
/** The app's page windows, last focused last: a document opened from the
 * system while the app runs goes to the one in use (openDocuments). */
const pageWindows = new FocusOrder<BrowserWindow>();
/** Pages that take a document opened from the system where they are (a
 * notebook's page: mrai:documents-in-place), by webContents id: the document
 * is handed to them without loading the window again. Forgotten as the
 * window leaves the page. */
const takesDocumentsInPlace = new Set<number>();
/** Of those, the notebook each shows, when it shows a document opened again
 * where it is (mrai:documents-in-place's second argument): a document opened
 * before and unchanged since, a page of that notebook, is handed to it as
 * that page instead of the window going to the open route. */
const reopensInPlace = new Map<number, string>();
/** The documents handed to a page as the pages they became, by webContents
 * id and page id: handed over again as new documents should the page find
 * one gone (mrai:reopened-pages-missing). */
const reopenedByContents = new Map<number, Map<string, string>>();

// --- windows -----------------------------------------------------------------

/**
 * The language the app's pages are shown in (./locale.ts): every route the
 * shell loads carries it. The person's choice is the site's language cookie
 * in the app's session, which the language picker writes; a copy is kept in
 * desktop-settings.json, read at the app's ready before the session is
 * (resolveAppLocale), then the cookie itself (adoptLocaleCookie), then
 * followed as the picker changes it (followLocaleCookie).
 */
/** The route in the app's language (../app-locale.ts: its words follow the same one). */
const localized = (route: string) => localizedRoute(route, appLocale());
const appUrl = (route: string) => `${launch!.webOrigin}${localized(route)}`;

/** The app's language at its ready: the choice kept, else the computer's (./locale.ts). */
function resolveAppLocale(): void {
  const chosen = readSettings().locale;
  // The system's list first (the language and region as set: en-AU, sr-Latn-RS),
  // then the app's own locale (--lang, or what Chromium made of the list).
  setAppLocale(launchLocale({ chosen, system: systemLanguageTags() }));
  console.log(`[classic] pages in ${appLocale()} (${isLocale(chosen) ? "chosen" : "this computer's languages"})`);
}

/** The choice the person made, kept beside the settings (a copy of the cookie). */
function keepLocaleChoice(locale: Locale): void {
  if (readSettings().locale === locale) return;
  try {
    writeSettings({ locale });
  } catch (error) {
    console.warn(`[classic] language not kept: ${error instanceof Error ? error.message : error}`);
  }
}

/** The site's language cookie in the app's session, read before the first page is loaded: it is the choice. */
async function adoptLocaleCookie(ses: Session): Promise<void> {
  if (!launch) return;
  try {
    const [cookie] = await ses.cookies.get({ url: launch.webOrigin, name: LOCALE_CHOSEN_COOKIE });
    const chosen = cookie ? chosenByCookieChange(cookie, false, new URL(launch.webOrigin).hostname) : null;
    if (!chosen) return;
    if (chosen !== appLocale()) console.log(`[classic] pages in ${chosen} (chosen)`);
    setAppLocale(chosen);
    keepLocaleChoice(chosen);
  } catch {
    // Not read: the kept choice, or the computer's languages, stand.
  }
}

/** The picker changed the language (its cookie): the app's pages are in it from now on, at every launch. */
function followLocaleCookie(ses: Session): void {
  ses.cookies.on("changed", (_event, cookie, _cause, removed) => {
    if (!launch) return;
    const chosen = chosenByCookieChange(cookie, removed, new URL(launch.webOrigin).hostname);
    if (!chosen) return;
    if (chosen !== appLocale()) console.log(`[classic] pages in ${chosen} from now on`);
    setAppLocale(chosen);
    keepLocaleChoice(chosen);
  });
}

/** The app's tray icon (Windows, ./tray.ts): opens a window, or quits. */
function showAppTray(): Promise<void> {
  return showTray(appTrayActions());
}

function appTrayActions(): Parameters<typeof showTray>[0] {
  return {
    name: APP_NAME,
    openLabel: say(`打开 ${appName()}`, `Open ${APP_NAME}`),
    quitLabel: say("退出", "Quit"),
    // Before the app is ready (a start in the background at login): the
    // window opens as it is; while it quits: nothing (./window-lifecycle.ts).
    open: () => reopenApp(),
    quit: () => app.quit(),
  };
}

/** Started at login to be ready in the background (./prelaunch.ts), or by
 * an editor host's link (./editor-host-launch.ts), with nothing to open: the
 * services only, no window until the app is opened. */
function startedInBackground(): boolean {
  return (
    ((launchedInBackground() || reopenedInBackground) && !pendingAtLaunch.length && !linksAtLaunch.length) ||
    startedForEditorHost()
  );
}

/** Started by an editor host's link alone (MR Office's Obsidian plugin): in
 * the background, and it quits a while after the plugin stops using it,
 * unless the person opens a window meanwhile (./editor-host-launch.ts). */
function startedForEditorHost(): boolean {
  return launchedForEditorHost({ argv: process.argv, links: linksAtLaunch, documents: pendingAtLaunch, scheme: CLASSIC_PROTOCOL });
}

/** What the editor hosts last said of their views (logged as it changes). */
let editorHostViewsOpen = -1;
const editorHostKeepAlive = new EditorHostKeepAlive({
  // Unpackaged runs (the plugin's end-to-end checks) may wait less.
  idleMs: !app.isPackaged ? Number(process.env.MRAI_CLASSIC_EDITOR_HOST_IDLE_MS) || undefined : undefined,
});
/** How often an app started for editor hosts looks whether it is still used. */
const EDITOR_HOST_IDLE_CHECK_MS = !app.isPackaged && Number(process.env.MRAI_CLASSIC_EDITOR_HOST_IDLE_MS) ? 5_000 : 30_000;

function watchEditorHostIdle(): void {
  const timer = setInterval(() => {
    if (!editorHostKeepAlive.serving) {
      clearInterval(timer);
      return;
    }
    // Something of the app on screen (the pairing prompt) or a quit under way: not now.
    const busy = leavingNow() || BrowserWindow.getAllWindows().some((window) => !window.isDestroyed() && window.isVisible());
    if (!editorHostKeepAlive.shouldQuit(busy)) return;
    clearInterval(timer);
    console.log("[classic] started for an editor host and no longer used: quitting");
    app.quit();
  }, EDITOR_HOST_IDLE_CHECK_MS);
  timer.unref();
}

/** Windows: opened by an update's installer after an update installed while
 * the app was in its tray: back in the tray, no window (../updates.ts). */
let reopenedInBackground = false;

function isAppUrl(url: string): boolean {
  if (!launch) return false;
  try {
    return new URL(url).origin === launch.webOrigin;
  } catch {
    return false;
  }
}

function securePreferences(): BrowserWindowConstructorOptions["webPreferences"] {
  return {
    preload: path.join(__dirname, "preload.js"),
    contextIsolation: true,
    sandbox: true,
    nodeIntegration: false,
    nodeIntegrationInSubFrames: false,
    webviewTag: false,
    spellcheck: true,
    // MR Office: the preload pins the page to the office surface (preload.ts).
    ...(PRODUCT.surface ? { additionalArguments: [`--mrai-surface=${PRODUCT.surface}`] } : {}),
  };
}

interface WindowState {
  x?: number;
  y?: number;
  width: number;
  height: number;
  maximized?: boolean;
}

const stateFile = () => path.join(app.getPath("userData"), "window-state.json");

function readWindowState(): WindowState {
  try {
    const value = JSON.parse(fs.readFileSync(stateFile(), "utf8")) as WindowState;
    if (value.width > 400 && value.height > 300) return value;
  } catch {
    // First run.
  }
  return { width: 1440, height: 920 };
}

function rememberWindowState(window: BrowserWindow): void {
  try {
    fs.writeFileSync(stateFile(), JSON.stringify({ ...window.getNormalBounds(), maximized: window.isMaximized() }));
  } catch {
    // Not worth failing a close over.
  }
}

/** The instant views covering windows until their live page shows the same (./instant-view.ts), by webContents id. */
const instantCovers = new Map<number, InstantCover>();

/**
 * The launch's window made before the web server serves, under an instant
 * view: the deck double-clicked (its first slide, when the file carries a
 * picture of it) or the home (its snapshot). Null when there is nothing to
 * cover it with.
 */
function earlyWindow(): { window: BrowserWindow; route: string; documents: string[] } | null {
  const documents = pendingAtLaunch.slice();
  // One document the app opens: its first page (the picture it carries, or
  // Quick Look's on macOS) until the editor shows it (./instant-view.ts).
  const deck =
    documents.length === 1 && instantDocument(documents[0]) && (documentThumbnail(documents[0]) || process.platform === "darwin")
      ? documents[0]
      : undefined;
  const kind: InstantKind | null = deck ? "deck" : hasHomeSnapshot(where.webDir, appLocale()) ? "home" : null;
  if (!kind) return null;
  const route = documents.length ? OPEN_ROUTE : HOME_ROUTE;
  const window = createWindow(route, documents, { load: false });
  const cover = coverWindow(window, where.webDir, kind, {
    deck,
    onShown: () => {
      console.log("[classic] instant view shown");
      if (!HIDDEN && !window.isDestroyed()) window.show();
    },
  });
  if (!cover) {
    window.destroy();
    return null;
  }
  const contents = window.webContents;
  instantCovers.set(contents.id, cover);
  // The live page went somewhere the cover does not show (a settings page,
  // an error): the cover goes, so it never hides what the page shows instead.
  const followed = (_event: unknown, url: string) => {
    if (coveredPath(url) || !instantCovers.has(contents.id)) return;
    instantCovers.delete(contents.id);
    console.log(`[classic] instant view: the page went elsewhere`);
    cover.remove();
  };
  contents.on("did-navigate", followed);
  contents.on("did-navigate-in-page", followed);
  return { window, route, documents };
}

/** The pages an instant view stands in for: the open page, the home, a notebook (a deck opens in it). */
function coveredPath(url: string): boolean {
  try {
    return /^\/(?:open|app\/recent|app\/notebooks)(?:\/|$)/.test(stripLocale(new URL(url).pathname));
  } catch {
    return false;
  }
}

// The live page shows what its instant view showed (the home with its files,
// the deck on its canvas): the cover goes.
ipcMain.handle("mrai:instant-done", (event, kind: unknown) => {
  if (!fromApp(event)) return;
  const cover = instantCovers.get(event.sender.id);
  if (!cover || (kind !== cover.kind && kind !== "any")) return;
  instantCovers.delete(event.sender.id);
  cover.remove();
});

// The double-clicked document a window's cover shows the first page of: the
// page takes the cover off when that document is drawn, not another one.
ipcMain.handle("mrai:instant-document", (event) => {
  if (!fromApp(event)) return null;
  const cover = instantCovers.get(event.sender.id);
  return cover?.kind === "deck" && cover.document ? path.basename(cover.document) : null;
});

// The page watches for the document a cover shows (mrai:instant-watch): the
// cover stays as long as at a launch, the page taking it off.
ipcMain.handle("mrai:instant-watching", (event) => {
  if (!fromApp(event)) return false;
  const cover = instantCovers.get(event.sender.id);
  if (!cover || cover.kind !== "deck") return false;
  cover.keepFor(45_000);
  return true;
});

// The home as the page shows it, kept for the next launch's instant view.
ipcMain.handle("mrai:instant-save", (event, html: unknown) =>
  fromApp(event) && typeof html === "string" ? saveHomeSnapshot(html) : false,
);

// --- the spare home window -----------------------------------------------------------------

/**
 * A home window made and loaded, hidden, once the last window has closed and
 * the app stays (macOS; Windows in its tray): opened again (the Dock, the
 * tray, the app started again, a document opened from the system), it is
 * shown at once instead of being made and loaded then (0.5-1 s). Its page is
 * loaded again every half hour it waits, so what it shows is never old; any
 * other window made meanwhile takes its place (it goes).
 */
let spare: BrowserWindow | null = null;
let spareTimer: NodeJS.Timeout | null = null;
/** The system is ending the session (shutdown, sign-out): for good. */
let sessionEnding = false;
/** The app is on its way out: a quit under way (not called off: ../quit-state.ts), or the session ending. */
const leavingNow = () => quitUnderWay() || sessionEnding;
const SPARE_AFTER_MS = 1_500;
const SPARE_REFRESH_MS = 30 * 60_000;

function prepareSpare(): void {
  // Started for an editor host alone: no home window waiting hidden (its
  // memory), the app is not opened by the person and quits once unused.
  if (spare || spareTimer || leavingNow() || !ready || editorHostKeepAlive.serving) return;
  spareTimer = setTimeout(() => {
    spareTimer = null;
    // A page window opened meanwhile. Only those: a helper window of the
    // shell's (the AI's browser, hidden; a download's progress) is no reason
    // to go without the spare (./window-lifecycle.ts).
    if (spare || leavingNow() || openPageWindows().length) return;
    const window = createWindow(HOME_ROUTE, [], { spare: true });
    spare = window;
    const refresh = setInterval(() => {
      if (spare === window && !window.isDestroyed()) window.webContents.reload();
    }, SPARE_REFRESH_MS);
    const taken = () => {
      clearInterval(refresh);
      if (spare === window) spare = null;
    };
    window.once("show", taken);
    window.once("closed", taken);
  }, SPARE_AFTER_MS);
}

/** How long a start in the background waits, at most, for the API's start
 * to settle before it makes the spare (``untilApiStartSettled``). */
const START_SETTLE_MAX_MS = 120_000;








async function untilApiStartSettled(): Promise<void> {
  if (!launch) return;
  const started = Date.now();
  while (Date.now() - started < START_SETTLE_MAX_MS && !leavingNow()) {
    try {
      const response = await fetch(`${launch.apiOrigin}/api/v1/desktop/start-up`, {
        headers: { origin: launch.webOrigin, "x-mrai-desktop-launch": launch.launchToken },
        signal: AbortSignal.timeout(10_000),
      });
      if (!response.ok) return;
      const state = (await response.json()) as { settled?: unknown };
      if (state.settled !== false) return;
    } catch {
      // A moment's refusal on a busy computer: asked again.
    }
    await new Promise((resolve) => setTimeout(resolve, 1_000));
  }
}

/** The Dock icon a start in the background at login hid (./prelaunch.ts). */
function showDockIcon(): void {
  if (process.platform === "darwin" && app.dock && !app.dock.isVisible()) void app.dock.show();
}

/** The spare, shown (null when there is none). */
function takeSpare(): BrowserWindow | null {
  const window = spare && !spare.isDestroyed() ? spare : null;
  if (window && launch && shownLocale(window.webContents.getURL(), launch.webOrigin) !== appLocale()) {
    // Made before the pages' language was switched: a new window instead.
    spare = null;
    window.destroy();
    return null;
  }
  if (window) bringForward(window);
  return window;
}

/** A home window: the spare shown, or a new one. */
function openHomeWindow(route = HOME_ROUTE): void {
  if (route === HOME_ROUTE && takeSpare()) return;
  createWindow(route);
}

/** The app's page windows open (the spare included), not its helper windows (./window-lifecycle.ts). */
function openPageWindows(): BrowserWindow[] {
  const pages = new Set(pageWindows.live());
  return livePageWindows(BrowserWindow.getAllWindows(), (window) => pages.has(window));
}

/** A window asked for before the app was ready (a start in the background): made at the ready. */
const openAtReady = new OpenAtReady();
/**
 * A launch made while the app quits (``argv``: its arguments; ``open``: the
 * documents it was given): the app opens again once the quit is certain
 * (will-quit: app.relaunch then), or, should the quit be called off (a page's
 * Stay), opens them now. Asked of Electron at once, a quit called off later
 * would still have reopened the app at the next quit, by itself.
 */
let pendingRelaunch: { argv: readonly string[]; open: string[] } | null = null;
let relaunched = false;

/**
 * The person opens the app with nothing to open: its tray icon's Open, a
 * second launch (``relaunch``: its arguments, should the app be quitting),
 * the Dock (``visible``: a page window is on screen, which macOS brings
 * forward itself). ./window-lifecycle.ts reopenAction.
 */
function reopenApp(options: { relaunch?: string[]; visible?: boolean } = {}): void {
  const target = pageWindows.target();
  const live = spare && !spare.isDestroyed() ? spare : null;
  const action = reopenAction({
    quitting: leavingNow(),
    installingUpdate: quittingToInstall() || sessionEnding,
    relaunchable: options.relaunch !== undefined,
    ready,
    spare: Boolean(live),
    pageWindow: Boolean(target && target !== live),
    visible: options.visible,
  });
  if (action === "at-ready") openAtReady.ask();
  else if (action === "take-spare" || action === "new-window") openHomeWindow();
  else if (action === "bring-forward" && target) bringForward(target);
  else if (action === "relaunch-after-quit") relaunchAfterQuit(options.relaunch ?? process.argv, []);
}

/** A launch made while the app quits: noted (``pendingRelaunch``). */
function relaunchAfterQuit(argv: readonly string[], open: readonly string[]): void {
  if (relaunched) return;
  if (!pendingRelaunch) {
    pendingRelaunch = { argv, open: [] };
    console.log("[classic] opened while quitting: the app opens again once it has quit");
  }
  for (const item of open) if (!pendingRelaunch.open.includes(item)) pendingRelaunch.open.push(item);
}

/** The quit is certain (will-quit): a launch made meanwhile opens the app again after it. */
function relaunchIfAsked(): void {
  // An update's installer opens the app itself (or leaves it closed, as asked).
  if (!pendingRelaunch || relaunched || quittingToInstall()) return;
  relaunched = true;
  app.relaunch({ args: relaunchArgsOf(pendingRelaunch.argv, pendingRelaunch.open, BACKGROUND_ARG, Boolean(process.defaultApp)) });
}

/** The quit was called off: what was opened meanwhile opens now. */
function openWhatWaitedForQuit(): void {
  const waiting = pendingRelaunch;
  pendingRelaunch = null;
  if (!waiting || relaunched) return;
  setImmediate(() => {
    if (waiting.open.length) openDocuments(waiting.open);
    else reopenApp();
  });
}

/**
 * A window has closed or hidden: when no page window is left (the spare
 * counts) and no other window of the app's is on screen, the app stays in
 * the Dock or the tray, or quits (./window-lifecycle.ts). Electron's
 * window-all-closed alone never came while a hidden helper window lived.
 */
function checkLastWindow(): void {
  // After the window's own "closed" handlers (pageWindows forgets it there).
  setImmediate(() => {
    // Started for an editor host alone (the pairing prompt closed): it stays
    // as it is, and quits once unused (watchEditorHostIdle).
    if (editorHostKeepAlive.serving) return;
    const pages = new Set(pageWindows.live());
    const othersShown = BrowserWindow.getAllWindows().some(
      (window) => !window.isDestroyed() && window !== splash && window.isVisible() && !pages.has(window),
    );
    if (othersShown) return;
    const action = lastPageWindowAction({
      platform: process.platform,
      keepInTray: keepInTrayOnClose(),
      ready,
      quitting: leavingNow(),
      pagesOpen: openPageWindows().length,
    });
    if (action === "keep-in-dock") prepareSpare();
    else if (action === "keep-in-tray") {
      void showAppTray();
      prepareSpare();
    } else if (action === "quit") app.quit();
  });
}

function createWindow(route: string, documents: string[] = [], options: { load?: boolean; spare?: boolean } = {}): BrowserWindow {
  // Another window: the spare is not needed (and must not take its documents).
  if (!options.spare && spare && !spare.isDestroyed()) {
    const old = spare;
    spare = null;
    old.destroy();
  }
  // Started in the background at login (./prelaunch.ts): the Dock icon comes
  // with the first window shown (the spare, hidden, brings it when taken).
  if (!options.spare) showDockIcon();
  // Started for an editor host: the person opened the app, it stays from now on.
  if (!options.spare) editorHostKeepAlive.opened();
  const state = readWindowState();
  // The app's page windows only: a hidden helper window (the AI's browser)
  // made the first page window a further one (./window-lifecycle.ts).
  const others = openPageWindows().length;
  const window = new BrowserWindow({
    width: state.width,
    height: state.height,
    ...(state.x !== undefined && state.y !== undefined ? { x: state.x + others * 24, y: state.y + others * 24 } : {}),
    minWidth: 720,
    minHeight: 480,
    show: false,
    title: APP_NAME,
    backgroundColor: "#f3f7f6",
    autoHideMenuBar: process.platform !== "darwin",
    webPreferences: { ...securePreferences(), backgroundThrottling: !HIDDEN },
    paintWhenInitiallyHidden: true,
  });
  // A hidden one (the spare, an automated run's) is maximized when it is
  // shown, never as it is made: maximize() shows it (./remembered-maximize.ts).
  maximizeAtCreation(window, { maximized: Boolean(state.maximized), first: others === 0, hidden: Boolean(options.spare) || HIDDEN });
  const contents = window.webContents;
  if (documents.length) {
    pendingByContents.set(contents.id, documents);
    originalsByContents.set(contents.id, documents);
  }
  window.once("ready-to-show", () => {
    if (!HIDDEN && !options.spare) window.show();
    if (splash && !splash.isDestroyed()) splash.close();
  });
  window.on("close", (event) => {
    rememberWindowState(window);
    // What its page's "Leave" replays when it asks to stay (leavePrompts):
    // the quit under way, or this close. Both already settled the edits.
    leavePrompts.expect(contents.id, quitSettled ? replayQuit : () => replayClose(window));
    // Its page's edits settled before it goes (a quit has settled them all).
    if (quitSettled || closeSettled.has(contents.id) || !settlesEdits.has(contents.id)) return;
    event.preventDefault();
    if (closeSettling.has(contents.id)) return;
    closeSettling.add(contents.id);
    void settleEdits([contents]).finally(() => {
      closeSettling.delete(contents.id);
      closeSettled.add(contents.id);
      if (!window.isDestroyed()) window.close();
    });
  });
  pageWindows.add(window);
  window.on("focus", () => pageWindows.focused(window));
  window.on("closed", () => {
    pageWindows.remove(window);
    pendingByContents.delete(contents.id);
    originalsByContents.delete(contents.id);
    takesDocumentsInPlace.delete(contents.id);
    reopensInPlace.delete(contents.id);
    reopenedByContents.delete(contents.id);
    settlesEdits.delete(contents.id);
    closeSettled.delete(contents.id);
    leavePrompts.forget(contents.id);
  });
  contents.on("did-navigate", () => leavePrompts.committed(contents.id));
  // A new document in the window: its page says again whether it takes
  // documents in place once it is there.
  contents.on("did-start-navigation", (details) => {
    if (details.isMainFrame && !details.isSameDocument) {
      takesDocumentsInPlace.delete(contents.id);
      reopensInPlace.delete(contents.id);
      reopenedByContents.delete(contents.id);
      settlesEdits.delete(contents.id);
    }
  });
  let lastCrashReload = 0;
  contents.on("render-process-gone", (_event, details) => {
    if (details.reason !== "clean-exit") countUsage("renderer_crashes");
    if (details.reason === "clean-exit" || Date.now() - lastCrashReload < 30_000) return;
    lastCrashReload = Date.now();
    contents.reload();
  });
  contents.once("destroyed", () => instantCovers.delete(contents.id));
  // Made before the web server serves (an instant view covers it): loaded then.
  if (options.load !== false) void window.loadURL(appUrl(route));
  return window;
}

let splash: BrowserWindow | null = null;

function showSplash(): void {
  splash = new BrowserWindow({
    width: 420,
    height: 300,
    frame: false,
    resizable: false,
    show: false,
    backgroundColor: "#f3f7f6",
    webPreferences: { sandbox: true, contextIsolation: true, nodeIntegration: false },
  });
  splash.once("ready-to-show", () => {
    if (!HIDDEN) splash?.show();
  });
  splash.on("closed", () => {
    splash = null;
  });
  void loadBundledPage(
    splash,
    path.join(__dirname, "..", "..", PRODUCT.splash),
    `${zh() ? "lang=zh" : "lang=en"}${PRODUCT.id === "classic" ? "" : `&product=${PRODUCT.id}`}`,
  );
}

// --- every page --------------------------------------------------------------

function guardContents(contents: WebContents): void {
  // The app's own pages only (its session). The shell's helpers that browse
  // or print in sessions of their own -- the AI's web window
  // (./agent-browser.ts), the print pages (./printer.ts) -- keep their own
  // rules: these sent every link the AI followed in its web window, and every
  // redirect of a page it opened (http to https, a sign-in), to the person's
  // own browser, which came up by itself; and a page there with unsaved-form
  // warnings put up "Changes may not be saved" from a window not on screen,
  // its Stay calling off the app's quit.
  if (contents.session !== session.defaultSession) {
    contents.on("will-attach-webview", (event) => event.preventDefault());
    // Nobody to ask in a helper's window: it leaves.
    contents.on("will-prevent-unload", (event) => event.preventDefault());
    contents.on("context-menu", (_event, params) => showContextMenu(contents, params));
    return;
  }
  const route = (url: string, event: { preventDefault(): void }) => {
    if (isAppUrl(url) && PRODUCT.surface === "office" && launch) {
      // MR Office: a page that leads off the office surface, or to a page
      // the office host has nothing for, goes where mroffice.ai would
      // (./surface.ts); the request rule alone misses pages the service
      // worker answers.
      const instead = officeSurfaceRedirect(url, launch.webOrigin);
      if (instead) {
        event.preventDefault();
        void contents.loadURL(instead).catch(() => undefined);
      }
      return;
    }
    if (isAppUrl(url) || url.startsWith("file:")) return;
    event.preventDefault();
    if (/^(https?|mailto):/i.test(url)) void shell.openExternal(url);
  };
  contents.on("will-navigate", (event) => route(event.url, event));
  contents.on("will-redirect", (event) => {
    if (event.isMainFrame) route(event.url, event);
  });
  // an AI window may not leave its own document: nothing it holds goes out (../vibe-frame-guard.ts)
  guardWindowFrames(contents, () => launch?.webOrigin ?? "");
  contents.on("will-attach-webview", (event) => event.preventDefault());
  contents.setWindowOpenHandler(({ url }) => {
    // A page's own scratch window: a blank one it writes into (Docs Print,
    // PowerPoint's presenter view) or a file it made (a PDF to print). The
    // page needs the window it opened (a refused one comes back null and
    // Print fails as "pop-up blocked"); nothing in it can navigate away
    // (guardContents covers it like every page).
    if (url === "" || url === "about:blank" || (url.startsWith("blob:") && isAppUrl(url))) {
      return {
        action: "allow",
        overrideBrowserWindowOptions: {
          show: !HIDDEN,
          backgroundColor: "#ffffff",
          autoHideMenuBar: process.platform !== "darwin",
          webPreferences: { ...securePreferences(), backgroundThrottling: !HIDDEN },
        },
      };
    }
    if (isAppUrl(url)) {
      const parsed = new URL(PRODUCT.surface === "office" && launch ? (officeSurfaceRedirect(url, launch.webOrigin) ?? url) : url);
      createWindow(`${parsed.pathname}${parsed.search}${parsed.hash}`);
    } else if (/^(https?|mailto):/i.test(url)) {
      void shell.openExternal(url);
    }
    return { action: "deny" };
  });
  // A page asking to stay (its edits not saved): the close, the quit or the
  // document opened into it stays for now, and the person is asked on the
  // window (a sheet, ../leave-prompt.ts): the rest of the app goes on
  // meanwhile; Leave replays it. Only an unload with nothing recorded to
  // replay (the page navigating on its own) is asked at once, as before.
  contents.on("will-prevent-unload", (event) => {
    const verdict = leavePrompts.preventUnload(contents.id);
    if (verdict === "leave") {
      event.preventDefault();
      return;
    }
    if (verdict === "asking") return;
    const owner = BrowserWindow.fromWebContents(contents);
    const options = leaveOptions();
    const choice = owner ? dialog.showMessageBoxSync(owner, options) : dialog.showMessageBoxSync(options);
    if (choice === 0) event.preventDefault();
    else stayedOnPage(contents.id);
  });
  contents.on("context-menu", (_event, params) => showContextMenu(contents, params));
}

function fromApp(event: Electron.IpcMainInvokeEvent): boolean {
  const frame = event.senderFrame;
  return Boolean(frame && frame === event.sender.mainFrame && isAppUrl(frame.url));
}

// An AI meeting note's computer sound (../system-audio.ts): the only display media this app gives.
installSystemAudioBridge(fromApp);

// --- documents from the system -------------------------------------------------

/** ``into``: the window that asked (a document chosen in its sidebar's
 * places, ./places-ipc.ts), opened there as the window in use opens one
 * from Finder. */
function openDocuments(paths: string[], into?: BrowserWindow | null): void {
  const documents = paths.filter((item) => fs.existsSync(item));
  if (!documents.length) return;
  // Opened while the app quits: not into a window the quit closes; the app
  // opens them once it has quit (./window-lifecycle.ts).
  if (leavingNow()) {
    if (!quittingToInstall() && !sessionEnding) relaunchAfterQuit(process.argv, documents);
    return;
  }
  for (const document of documents) countOpened(document);
  if (!ready) {
    pendingAtLaunch.push(...documents);
    return;
  }
  // The API learns each file's place now, while a window gets ready to ask
  // for its token (mrai:take-open-files reads the one kept here): a deck or
  // a large workbook starts its conversion server meanwhile (the API's
  // /desktop/local-files), seconds before the window asks for the import.
  for (const document of documents) void registerLocalFile(launch, document);
  const target = into && !into.isDestroyed() ? into : pageWindows.target();
  if (!target) {
    createWindow(OPEN_ROUTE, documents);
    return;
  }
  
  // a second window): its open page takes these documents as a new window's
  // would, the page there first asked to leave when it has unsaved changes
  // (will-prevent-unload, guardContents).
  const contents = target.webContents;
  originalsByContents.set(contents.id, [...(originalsByContents.get(contents.id) ?? []), ...documents]);
  // The window comes up for these documents (the spare home of a start in
  // the background, a window not on the screen): nothing of the person's is
  // under a cover of the document's first page.
  const comesUpForThem = target === spare || !target.isVisible();
  bringForward(target);
  // A file opened before and unchanged since opens as the page it became
  // (the open route finds it); one that cannot be read now counts as such.
  const pages = documents.map((document) => {
    try {
      return pageOfUnchangedFile(document, fs.statSync(document));
    } catch {
      return undefined;
    }
  });
  const reopenNotebook = reopensInPlace.get(contents.id);
  const reopened = pages.filter((page): page is { pageId: string; notebookId: string } => Boolean(page));
  if (
    reopenNotebook !== undefined &&
    takesDocumentsInPlace.has(contents.id) &&
    reopened.length === documents.length &&
    reopened.every((page) => page.notebookId === reopenNotebook)
  ) {
    // Pages of the notebook the window shows: shown there, where it is (a
    // window of one restored with the desk comes to the front), not the
    // window loaded twice -- the open route, then this notebook again --
    
    // prelaunch: a document opened again 1.6-2.9 s to editable).
    const handed = reopenedByContents.get(contents.id) ?? new Map<string, string>();
    reopened.forEach((page, index) => handed.set(page.pageId, documents[index]));
    reopenedByContents.set(contents.id, handed);
    contents.send("mrai:documents-opened", {
      reopened: reopened.map((page) => ({ pageId: page.pageId, notebookId: page.notebookId })),
    });
    return;
  }
  handDocumentsTo(target, documents, pages.some((page) => page !== null), comesUpForThem);
}

/** ``documents`` to the page ``target`` shows: imported there, where it is,
 * when it takes them in place and none of them is ``known`` (opened before
 * and unchanged since: the open route opens the page it became); else the
 * window goes to the open route, which takes them. */
function handDocumentsTo(target: BrowserWindow, documents: string[], known: boolean, covered = false): void {
  const contents = target.webContents;
  pendingByContents.set(contents.id, [...(pendingByContents.get(contents.id) ?? []), ...documents]);
  if (!known && takesDocumentsInPlace.has(contents.id)) {
    // A notebook's page imports them where it is, as a drop: the window is
    // not loaded again twice (the open route, then the notebook), which was
    // 1.5 s of every document opened before its import began (MR Office
    
    if (covered) coverForDocument(target, documents);
    // What is typed for a Word document from now on is held here until the
    // page's own hold takes it (./handover-keys: a busy page handled the
    // first keys before the hand-over, and they were lost).
    if (handsOverWordDocument(documents)) handoverKeysOf(contents).start();
    contents.send("mrai:documents-opened");
    return;
  }
  loadAskingToLeave(target, appUrl(OPEN_ROUTE));
}

/** ``url`` into ``target``; its page asking to stay first (unsaved changes)
 * and the person choosing Leave loads it then (./leave-prompt.ts). */
function loadAskingToLeave(target: BrowserWindow, url: string): void {
  if (target.isDestroyed()) return;
  const contents = target.webContents;
  const id = contents.id;
  const load = () => {
    if (target.isDestroyed()) return;
    leavePrompts.expect(id, load);
    target.loadURL(url).catch(() => {
      // Stayed on the page (unsaved changes) or the load was replaced.
    }).finally(() => leavePrompts.settled(id, load));
  };
  load();
}











function coverForDocument(target: BrowserWindow, documents: readonly string[]): void {
  const contents = target.webContents;
  if (documents.length !== 1 || !instantDocument(documents[0]) || instantCovers.has(contents.id)) return;
  if (!documentThumbnail(documents[0]) && process.platform !== "darwin") return;
  const cover = coverWindow(target, where.webDir, "deck", {
    deck: documents[0],
    giveUpMs: 12_000,
    plain: true,
    onShown: () => console.log("[classic] instant view shown"),
  });
  if (!cover) return;
  instantCovers.set(contents.id, cover);
  void cover.gone.then(() => {
    if (instantCovers.get(contents.id) === cover) instantCovers.delete(contents.id);
  });
  contents.send("mrai:instant-watch");
}

/** The documents of these that are imported when opened: not one opened
 * before and unchanged since, which opens the page it became. */
function documentsToImport(documents: readonly string[]): string[] {
  return documents.filter((document) => {
    try {
      return !pageOfUnchangedFile(document, fs.statSync(document));
    } catch {
      return false;
    }
  });
}

/** The window comes to the front, out of the Dock or the taskbar, over the
 * app the document was opened from. */
function bringForward(window: BrowserWindow): void {
  if (HIDDEN) {
    // Automated runs: never on the screen; the spare is taken all the same.
    if (window === spare) {
      spare = null;
      console.log("[classic] spare window taken");
    }
    return;
  }
  if (window.isMinimized()) window.restore();
  showDockIcon();
  maximizeAsShown(window);
  window.show();
  window.focus();
  if (process.platform === "darwin") app.focus({ steal: true });
}

const openFileTokens = new Map<string, { path: string; size: number; contentsId: number }>();

/** Each page's hold of the keys typed for a Word document handed to it (./handover-keys). */
const handoverKeyHolds = new Map<number, HandoverKeyHold>();
function handoverKeysOf(contents: Electron.WebContents): HandoverKeyHold {
  let hold = handoverKeyHolds.get(contents.id);
  if (!hold) {
    hold = handoverKeyHold(contents);
    handoverKeyHolds.set(contents.id, hold);
    const id = contents.id;
    contents.once("destroyed", () => handoverKeyHolds.delete(id));
  }
  return hold;
}

/** The page's hold for the handed-over document has started: it takes what
 * the app held since the hand-over (once; none if nothing was handed over). */
ipcMain.handle("mrai:take-handover-keys", (event) => {
  if (!fromApp(event)) return [];
  return handoverKeyHolds.get(event.sender.id)?.take() ?? [];
});

ipcMain.handle("mrai:take-open-files", async (event, keep: unknown) => {
  if (!fromApp(event)) return [];
  const paths = pendingByContents.get(event.sender.id) ?? [];
  // Kept: the open page only looks (a file opened before opens its page);
  // the notebook it leads to takes them to import (openFiles=desktop).
  if (keep !== true) pendingByContents.delete(event.sender.id);
  const contentsId = event.sender.id;
  return readOpenedFiles(
    paths,
    (filePath, size) => {
      const token = randomUUID();
      openFileTokens.set(token, { path: filePath, size, contentsId });
      event.sender.once("destroyed", () => openFileTokens.delete(token));
      return token;
    },
    async (filePath, stat) => {
      // The open page only looks (keep): it is told the files at once, not
      // after the API has started and registered them (most of a launch
      // started by a double-click); the registration goes on for the
      // notebook's page, which takes them for its import.
      if (keep === true) {
        void registerLocalFile(launch, filePath);
        return { existingPage: pageOfUnchangedFile(filePath, stat) ?? undefined };
      }
      return {
        localToken: (await registerLocalFile(launch, filePath)) ?? undefined,
        existingPage: pageOfUnchangedFile(filePath, stat) ?? undefined,
      };
    },
  );
});

ipcMain.handle("mrai:remember-landing", (event, notebookId: unknown) => {
  if (!fromApp(event)) return false;
  return writeLanding(typeof notebookId === "string" ? notebookId : null);
});

/** The kinds a launch's documents are loaded straight into a notebook with. */
const DIRECT_LANDING_KINDS = new Set([".docx", ".xlsx", ".pptx", ".pdf"]);












function openRouteFor(documents: readonly string[]): string {
  const notebookId = readLanding();
  if (!notebookId || documents.length === 0) return OPEN_ROUTE;
  for (const document of documents) {
    if (!DIRECT_LANDING_KINDS.has(path.extname(document).toLowerCase())) return OPEN_ROUTE;
    try {
      if (pageOfUnchangedFile(document, fs.statSync(document))) return OPEN_ROUTE;
    } catch {
      return OPEN_ROUTE;
    }
  }
  return onSurface(`/app/notebooks/${notebookId}?openFiles=desktop&landing=desktop`);
}

// A notebook's page takes documents opened from the system where it is
// (true), or no longer (false): openDocuments hands them to it.
// --- quitting and closing: the pages' edits settled first ------------------------
// A speaker-notes draft, a save waiting out its pause, a room's last update:
// quitting stopped the services first and closed the windows after, and what

// Now each page that says it can (preload onSettleEdits) settles its edits

// written); then the windows close -- a page with nothing left unsaved goes
// without asking, one that could not settle in time (a sheet's cell still in
// edit mode, a save refused) still asks, as it always did -- and the services
// stop once every window has closed (will-quit), never under a page saving.
const SETTLE_EDITS_MS = 5000;
/** The most a page may ask to be waited on for (once per settle) to write a
 * pending autosave back to the file it came from (preload onSettleEdits'
 * ``extend``): an export of a long document takes a few seconds. */
const SETTLE_ORIGINAL_WRITE_MAX_MS = 20_000;
const settlesEdits = new Set<number>();
const settleReplies = new Map<string, () => void>();
const settleExtensions = new Map<string, (ms: number) => void>();
const closeSettling = new Set<number>();
const closeSettled = new Set<number>();
let quitSettling = false;
let quitSettled = false;

ipcMain.handle("mrai:settles-edits", (event, settles: unknown) => {
  if (!fromApp(event)) return;
  if (settles === true) settlesEdits.add(event.sender.id);
  else settlesEdits.delete(event.sender.id);
});
ipcMain.handle("mrai:edits-settled", (event, nonce: unknown, result: unknown) => {
  if (!fromApp(event)) return;
  const done = settleReplies.get(String(nonce));
  if (!done) return;
  const settled = (result as { settled?: unknown } | null)?.settled === true;
  if (!settled) console.warn(`[classic] a page's edits were not all saved in ${SETTLE_EDITS_MS} ms: it asks before closing`);
  done();
});
ipcMain.handle("mrai:edits-settle-extend", (event, nonce: unknown, ms: unknown) => {
  if (!fromApp(event)) return false;
  const extend = settleExtensions.get(String(nonce));
  const wait = Number(ms);
  if (!extend || !Number.isFinite(wait) || wait <= 0) return false;
  extend(Math.min(wait, SETTLE_ORIGINAL_WRITE_MAX_MS));
  return true;
});

function settleEdits(pages: WebContents[]): Promise<void> {
  const asked = pages.filter((contents) => !contents.isDestroyed() && settlesEdits.has(contents.id));
  return Promise.all(
    asked.map(
      (contents) =>
        new Promise<void>((resolve) => {
          const nonce = randomUUID();
          const finish = () => {
            clearTimeout(timer);
            settleReplies.delete(nonce);
            settleExtensions.delete(nonce);
            resolve();
          };
          // The page's own wait, and a little for its answer.
          let timer = setTimeout(finish, SETTLE_EDITS_MS + 700);
          settleReplies.set(nonce, finish);
          // Once: a page writing its pending autosave back to its file.
          settleExtensions.set(nonce, (ms) => {
            settleExtensions.delete(nonce);
            clearTimeout(timer);
            timer = setTimeout(finish, ms + 700);
          });
          contents.send("mrai:settle-edits", nonce, SETTLE_EDITS_MS);
        }),
    ),
  ).then(() => undefined);
}

function quitWhenSettled(event: Electron.Event): void {
  if (quitSettled) return;
  event.preventDefault();
  if (quitSettling) return;
  quitSettling = true;
  const pages = BrowserWindow.getAllWindows()
    .filter((window) => !window.isDestroyed())
    .map((window) => window.webContents);
  void settleEdits(pages).finally(() => {
    quitSettled = true;
    app.quit();
  });
}

function leaveOptions(): Electron.MessageBoxOptions {
  return {
    type: "question",
    buttons: [say("离开", "Leave"), say("留下", "Stay")],
    defaultId: 1,
    cancelId: 1,
    message: say("更改可能尚未保存", "Changes may not be saved"),
    detail: say("现在离开，尚未保存的更改可能会丢失。", "If you leave now, changes that haven't been saved may be lost."),
  };
}

/** Stay: the close or the quit is off; the next one settles again. */
function stayedOnPage(contentsId: number): void {
  closeSettled.delete(contentsId);
  quitCancelled();
}

/** Each page's "Leave / Stay", asked on its window without holding the app
 * (../leave-prompt.ts). */
const leavePrompts = new LeavePrompts({
  ask: async (contentsId) => {
    const owner = BrowserWindow.getAllWindows().find((window) => !window.isDestroyed() && window.webContents.id === contentsId);
    const options = leaveOptions();
    const { response } = owner ? await dialog.showMessageBox(owner, options) : await dialog.showMessageBox(options);
    return response === 0;
  },
  stayed: stayedOnPage,
});

/** Leave, for a window whose close its page held: it closes (its edits were settled already). */
function replayClose(window: BrowserWindow): void {
  if (window.isDestroyed()) return;
  closeSettled.add(window.webContents.id);
  window.close();
}

/** Leave, for a quit a page held: the quit goes on (every page was settled already). */
function replayQuit(): void {
  quitSettling = false;
  quitSettled = true;
  markQuitUnderWay();
  app.quit();
}

/** A page that asked to stay (its edits not saved): the quit is off, and the
 * next one settles again. */
function quitCancelled(): void {
  quitSettling = false;
  quitSettled = false;
  markQuitCancelled();
  openWhatWaitedForQuit();
}

ipcMain.handle("mrai:documents-in-place", (event, takes: unknown, reopensFor: unknown) => {
  if (!fromApp(event)) return false;
  if (takes === true) takesDocumentsInPlace.add(event.sender.id);
  else takesDocumentsInPlace.delete(event.sender.id);
  // And the notebook it shows, when it shows a document opened again there.
  if (takes === true && typeof reopensFor === "string" && reopensFor) reopensInPlace.set(event.sender.id, reopensFor);
  else reopensInPlace.delete(event.sender.id);
  return true;
});

// Pages handed over as documents opened again that the page found gone: their
// documents, handed over again as new ones (imported, as any other).
ipcMain.handle("mrai:reopened-pages-missing", (event, pageIds: unknown) => {
  if (!fromApp(event) || !Array.isArray(pageIds)) return false;
  const handed = reopenedByContents.get(event.sender.id);
  const documents: string[] = [];
  for (const pageId of pageIds) {
    const document = handed?.get(String(pageId));
    handed?.delete(String(pageId));
    if (document && fs.existsSync(document)) documents.push(document);
  }
  const target = BrowserWindow.fromWebContents(event.sender);
  if (!documents.length || !target || target.isDestroyed()) return false;
  handDocumentsTo(target, documents, false);
  return true;
});

// A file the page holds (dropped or picked): the preload names its path.
ipcMain.handle("mrai:local-file-token", async (event, filePath: unknown) => {
  if (!fromApp(event) || typeof filePath !== "string" || !filePath) return null;
  countOpened(filePath);
  return registerLocalFile(launch, filePath);
});

ipcMain.handle(
  "mrai:link-original",
  async (event, pageId: unknown, localToken: unknown, notebookId: unknown) => {
    if (!fromApp(event) || typeof pageId !== "string" || typeof localToken !== "string") return false;
    const filePath = pathOfToken(localToken);
    if (!filePath) return false;
    linkOriginal(pageId, filePath, typeof notebookId === "string" ? notebookId : undefined);
    return true;
  },
);

ipcMain.handle("mrai:original-of", async (event, pageId: unknown) => {
  if (!fromApp(event) || typeof pageId !== "string") return null;
  const filePath = originalOf(pageId);
  return filePath ? { name: path.basename(filePath), savedState: savedStateOf(pageId) } : null;
});

/** What the window's autosave asks before it exports a page: whether the page
 * is linked to a file, whether that file is still there and as the app last
 * saw it (opened or written), and whether autosave is on. */
ipcMain.handle("mrai:original-status", async (event, pageId: unknown) => {
  if (!fromApp(event) || typeof pageId !== "string") return null;
  const link = linkOf(pageId);
  const autosave = autoSaveToOriginalEnabled();
  if (!link) return { linked: false, autosave };
  const missing = !fs.existsSync(link.path);
  return {
    linked: true,
    autosave,
    name: path.basename(link.path),
    missing,
    changedElsewhere: !missing && !unchangedSinceLinked(pageId),
    savedState: missing ? null : savedStateOf(pageId),
  };
});

ipcMain.handle("mrai:original-autosave", async (event, on: unknown) => {
  if (!fromApp(event)) return null;
  if (typeof on === "boolean") {
    try {
      writeSettings({ autoSaveToOriginal: on });
    } catch (error) {
      console.error(`[classic] autosave setting not saved: ${error instanceof Error ? error.message : error}`);
    }
  }
  return autoSaveToOriginalEnabled();
});

/** Save: the page written back to the file it came from; a page that came
 * from none asks where once, and is linked to that file from then on. The
 * file as the person had it is copied first (original-links writeOriginal).
 * ``auto`` (the window's autosave once edits settle): only the page's own
 * linked file, only while it is there and unchanged since the app last saw
 * it, and only while autosave is on -- never a dialog. */
ipcMain.handle("mrai:save-to-original", async (event, request: unknown) => {
  if (!fromApp(event) || !request || typeof request !== "object") return null;
  const { pageId, bytes, filename, state, auto } = request as {
    pageId?: string;
    bytes?: ArrayBuffer;
    filename?: string;
    state?: string;
    auto?: boolean;
  };
  if (typeof pageId !== "string" || !(bytes instanceof ArrayBuffer) || typeof filename !== "string" || !filename) {
    return null;
  }
  const savedState = typeof state === "string" ? state : undefined;
  if (auto === true) {
    if (!autoSaveToOriginalEnabled()) return { error: "autosave_off", code: "autosave_off" };
    const written = await originalLinksStore.writeOriginal(pageId, null, new Uint8Array(bytes), { auto: true, savedState });
    if (!written.ok) return { error: written.message ?? written.error, code: written.error };
    countWrite("autosave", false);
    return { path: written.path, name: path.basename(written.path) };
  }
  let target = originalOf(pageId);
  const linked = Boolean(target);
  if (!target) {
    const owner = BrowserWindow.fromWebContents(event.sender);
    const options = { defaultPath: path.join(app.getPath("documents"), path.basename(filename)) };
    const result = owner ? await dialog.showSaveDialog(owner, options) : await dialog.showSaveDialog(options);
    if (result.canceled || !result.filePath) return null;
    target = result.filePath;
  }
  const created = !fs.existsSync(target);
  const written = await originalLinksStore.writeOriginal(pageId, target, new Uint8Array(bytes), { savedState });
  if (!written.ok) return { error: written.message ?? written.error, code: written.error };
  countWrite(linked ? "writeback" : "save_as", created);
  return { path: written.path, name: path.basename(written.path) };
});

ipcMain.handle("mrai:read-open-file", async (event, token: unknown, start: unknown, end: unknown) => {
  if (!fromApp(event) || typeof token !== "string") return null;
  const entry = openFileTokens.get(token);
  if (!entry || entry.contentsId !== event.sender.id) return null;
  const from = Number(start);
  const to = Number(end);
  if (!Number.isSafeInteger(from) || !Number.isSafeInteger(to) || from < 0 || to <= from) return null;
  if (to - from > MAX_OPEN_FILE_PART_BYTES || from >= entry.size) return null;
  return readOpenFilePart(entry.path, from, Math.min(to, entry.size));
});

// The installer registers this build's types under these ProgIDs
// (electron-builder.classic.config.cjs fileAssociations).
configureDefaultApp({
  windowsProgIdPrefix: PRODUCT.progIdPrefix,
  ...(PRODUCT.registeredApp ? { windowsRegisteredApp: PRODUCT.registeredApp } : {}),
  linuxDesktopId: linuxDesktopId(),
});
const defaultAppChoiceFile = () => path.join(app.getPath("userData"), "default-app-choice.json");
/** The launch question: once per run, held by the page that shows it until
 * the person answers (../default-app-offer.ts LaunchOffer). */
const launchOffer = new LaunchOffer();

ipcMain.handle("mrai:default-app-state", async (event) => (fromApp(event) ? defaultAppState() : null));
ipcMain.handle("mrai:make-default-app", async (event, extensions: unknown) => {
  if (!fromApp(event)) return null;
  launchOffer.answer();
  // Making it the default (at launch or from Settings) takes back an earlier
  // "No thanks": a type another app takes later is asked about again.
  if (readDefaultAppChoice(defaultAppChoiceFile()).declined) {
    writeDefaultAppChoice(defaultAppChoiceFile(), { declined: false });
  }
  return makeDefaultApp(defaultAppExtensions(extensions));
});
/** At launch: whether to ask to open the documents by default (docs in
 * ../default-app-offer.ts). A page that reloads or goes elsewhere while the
 * system is being asked, or before the person answers, does not keep it:
 * the next page to ask shows it. */
ipcMain.handle("mrai:default-app-offer", async (event) => {
  if (!fromApp(event) || !launchOffer.open()) return null;
  const choice = readDefaultAppChoice(defaultAppChoiceFile());
  if (choice.declined) return null;
  const sender = event.sender;
  let moved = false;
  const onMove = () => {
    moved = true;
  };
  sender.once("did-navigate", onMove);
  sender.once("destroyed", onMove);
  // A double-clicked document's first page covers the window until its
  // editor shows it (./instant-view.ts): the question waits for that. Asked
  // at once it was the page's first dialog, and a dialog takes the cover off
  // (lib/desktop-instant.ts): the picture went 3-8 s before the document
  // came, the launch showing the home and a question instead (MR Office
  
  const cover = instantCovers.get(sender.id);
  if (cover?.kind === "deck") await cover.gone;
  const state = await defaultAppState().finally(() => {
    if (!sender.isDestroyed()) {
      sender.removeListener("did-navigate", onMove);
      sender.removeListener("destroyed", onMove);
    }
  });
  // The page that asked is gone (a reload of the window at launch): its answer would reach nobody.
  if (moved || sender.isDestroyed() || !shouldOfferDefaultApp(state, choice) || !launchOffer.take(sender.id)) return null;
  const release = () => launchOffer.release(sender.id);
  sender.once("did-navigate", release);
  sender.once("destroyed", release);
  return { supported: state.supported, missing: state.extensions.filter((ext) => !state.defaultFor.includes(ext)) };
});
ipcMain.handle("mrai:default-app-decline", async (event) => {
  if (!fromApp(event)) return false;
  launchOffer.answer();
  writeDefaultAppChoice(defaultAppChoiceFile(), { declined: true });
  return true;
});

/** A file opened from the system that a download of the same name and type
 * would replace (save back to the original, after the person confirms). */
function originalFor(contentsId: number, filename: string): string | null {
  const stem = (name: string) => path.parse(name).name.toLowerCase();
  const ext = path.extname(filename).toLowerCase();
  for (const original of originalsByContents.get(contentsId) ?? []) {
    if (path.extname(original).toLowerCase() === ext && stem(original) === stem(filename)) return original;
  }
  return null;
}

ipcMain.handle("mrai:save-file", async (event, request: unknown) => {
  if (!fromApp(event) || !request || typeof request !== "object") return null;
  const { bytes, filename, originalPath, saveAs } = request as {
    bytes?: ArrayBuffer;
    filename?: string;
    originalPath?: string | null;
    saveAs?: boolean;
  };
  if (!(bytes instanceof ArrayBuffer) || typeof filename !== "string" || !filename) return null;
  const owner = BrowserWindow.fromWebContents(event.sender);
  let target = !saveAs && originalPath && fs.existsSync(originalPath) ? originalPath : null;
  if (!target) {
    const options = {
      defaultPath: path.join(app.getPath("documents"), path.basename(filename)),
    };
    const result = owner ? await dialog.showSaveDialog(owner, options) : await dialog.showSaveDialog(options);
    if (result.canceled || !result.filePath) return null;
    target = result.filePath;
  }
  const created = !fs.existsSync(target);
  await writeFileAtomically(target, new Uint8Array(bytes));
  // Back to the file it came from, or to one chosen in the dialog.
  countWrite(target === originalPath ? "writeback" : "save_as", created);
  return target;
});

/** Settings › General › "Send usage statistics" (./usage-report.ts). */
ipcMain.handle("mrai:usage-reports", async (event, on: unknown) => {
  if (!fromApp(event)) return null;
  if (typeof on === "boolean") {
    try {
      return setUsageReportsEnabled(on);
    } catch (error) {
      console.error(`[classic] usage statistics setting not saved: ${error instanceof Error ? error.message : error}`);
    }
  }
  return usageReportsEnabled();
});

// --- AI sign-in -----------------------------------------------------------------

/** The sign-in for AI waiting on its link from the browser (connect-pending.ts). */
const pendingConnect = new PendingConnect(newVerifier, challengeFor);
let connectSweep: NodeJS.Timeout | null = null;

/** Open (again) the connect page of the waiting sign-in, starting one if none waits. */
function openConnectPage(): Promise<boolean> {
  const { challenge, done } = pendingConnect.begin();
  // The waiting sign-in lapses after CONNECT_TTL_MS: whoever waits is answered then.
  if (connectSweep) clearTimeout(connectSweep);
  connectSweep = setTimeout(() => pendingConnect.sweep(), CONNECT_TTL_MS + 1_000);
  connectSweep.unref?.();
  const url = connectUrl(cloudOrigin(), challenge, appLocale());
  // Automated checks open the page themselves (the challenge only; the
  // verifier never leaves this process).
  if (HIDDEN) console.log(`[classic] connect: ${url}`);
  else void shell.openExternal(url);
  return done;
}

/**
 * The person's sign-in to the API (or that there is none). At start-up it is
 * sent beside the first window, not before it: the API holds that window's
 * requests until it has been answered (apps/api app/desktop/account_gate.py),
 * so the page never sees the API without it; `notify` is false then, as the
 * page asks after it anyway.
 */
async function pushAccountToApi(notify = true): Promise<void> {
  if (!launch) return;
  await apiUp();
  const headers = {
    "content-type": "application/json",
    origin: launch.webOrigin,
    "x-mrai-desktop-launch": launch.launchToken,
  };
  try {
    if (account) {
      await fetch(`${launch.apiOrigin}/api/v1/desktop/ai-account`, {
        method: "PUT",
        headers,
        body: JSON.stringify({ token: account.token, email: account.email, display_name: account.displayName, plan: account.plan }),
      });
    } else {
      await fetch(`${launch.apiOrigin}/api/v1/desktop/ai-account`, { method: "DELETE", headers });
    }
  } catch {
    // The API restarts with the account read again at launch.
  }
  if (notify) notifyAccountChanged();
  // At every start and sign-in: the profile card follows the account's
  // (apps/api/app/desktop/profile_card.py). Not awaited: offline, it must
  // not hold the windows up.
  if (account) void pullProfileCard();
}

function notifyAccountChanged(): void {
  for (const window of BrowserWindow.getAllWindows()) {
    if (!window.isDestroyed() && window !== splash) window.webContents.send("mrai:ai-account-changed");
  }
}

/** Send pending local profile edits to the account, then take its card. */
async function pullProfileCard(): Promise<void> {
  if (!launch) return;
  try {
    const response = await fetch(`${launch.apiOrigin}/api/v1/desktop/profile-card/pull`, {
      method: "POST",
      headers: { origin: launch.webOrigin, "x-mrai-desktop-launch": launch.launchToken },
      signal: AbortSignal.timeout(120_000),
    });
    if (!response.ok) return;
    const result = (await response.json()) as { changed?: boolean };
    // Open pages read the card again (the profile page, the avatar in the sidebar).
    if (result.changed) notifyAccountChanged();
  } catch {
    // Offline: the next start or sign-in tries again; the profile page asks too.
  }
}

registerAgentComputer(() => launch, fromApp);
registerPlaces(fromApp, (paths, window) => openDocuments(paths, window));
// AI apps on this computer (terminal assistants, AI editors) use the app as their
// screen through its local MCP endpoint (./ai-screen): started once the
// windows can be made, stopped as the app quits.
const aiScreen = registerAiScreen({
  appName: () => appName(),
  product: PRODUCT.id,
  zh,
  hidden: HIDDEN,
  fromApp,
  openDocuments: (paths) => openDocuments(paths),
  targetWindow: () => pageWindows.target() ?? null,
  ready: () => ready,
  pagesOfFile: (filePath) => originalLinksStore.pagesOfFile(filePath),
  linkPath: (pageId) => linkOf(pageId)?.path ?? null,
  isOpenable: isOpenablePath,
  writeFileAtomically,
  enabled: aiScreenEnabled,
  setEnabled: (on) => writeSettings({ aiScreen: on }),
  // MR Office's plugins in other desktop apps open the person's files through this launch's services:
  // once the API answers too (the windows come with the web server alone; a plugin that found the
  // app at that moment, started for it in the background, was refused "could not open the file now").
  editorHostLaunch: () => (launch && api ? { apiOrigin: launch.apiOrigin, webOrigin: launch.webOrigin, launchToken: launch.launchToken } : null),
  // An app started for editor hosts alone quits a while after they stop using it (./editor-host-launch.ts).
  used: () => editorHostKeepAlive.used(),
  editorHostPresence: (open) => {
    if (open !== editorHostViewsOpen) console.log(`[classic] editor host: ${open} view(s) open`);
    editorHostViewsOpen = open;
    editorHostKeepAlive.presence(open);
  },
});

ipcMain.handle("mrai:ai-account", async (event) => {
  if (!fromApp(event)) return null;
  return account
    ? { signedIn: true, email: account.email, displayName: account.displayName, plan: account.plan }
    : { signedIn: false };
});

ipcMain.handle("mrai:ai-sign-in", async (event, reason: unknown) => {
  if (!fromApp(event)) return false;
  if (account) return true;
  const owner = BrowserWindow.fromWebContents(event.sender);
  // An explicit sign-in button (Settings, Messages) needs no AI explanation
  // first, nor does a press while a sign-in already waits.
  if (reason !== "settings" && reason !== "messages" && !HIDDEN && !pendingConnect.waiting()) {
    const options = {
      type: "info" as const,
      buttons: [say("登录", "Sign In"), say("取消", "Cancel")],
      defaultId: 0,
      cancelId: 1,
      message: productWords(say("登录 MR Note 以使用 AI", "Sign in to MR Note to use AI")),
      detail: productWords(
        say(
          "AI 窗口、Copilot 和选区操作会使用你 MR Note 账号的 AI 额度。登录会在你的默认浏览器中完成；你的笔记本和文件始终保存在这台电脑上。",
          "The AI window, Copilot and selection actions use your MR Note account's AI allowance. You sign in in your default browser; your notebooks and files stay on this computer.",
        ),
      ),
    };
    const { response } = owner ? await dialog.showMessageBox(owner, options) : await dialog.showMessageBox(options);
    if (response !== 0) return false;
  }
  // A press while a sign-in already waits joins it: the same page opens
  // again (it may be behind other windows), and the page the person allows,
  // this one or an earlier one, still signs the app in.
  return openConnectPage();
});

ipcMain.handle("mrai:ai-sign-out", async (event) => {
  if (!fromApp(event)) return;
  const previous = account;
  account = null;
  forgetAccount();
  await pushAccountToApi();
  if (previous) await revoke(cloudOrigin(), previous);
});

// --- LibreOffice, downloaded when first needed (libreoffice.ts) -------------------------

const libreOfficeContext: LibreOfficeContext = {
  displayName: APP_NAME,
  hidden: HIDDEN,
  notify: () => {
    for (const window of BrowserWindow.getAllWindows()) {
      if (!window.isDestroyed() && window !== splash) window.webContents.send("mrai:libreoffice-changed");
    }
  },
};

ipcMain.handle("mrai:libreoffice-status", async (event) => {
  if (!fromApp(event)) return null;
  return { ...libreOfficeStatus(), space: libreOfficeSpace() };
});

ipcMain.handle("mrai:libreoffice-install", async (event) => {
  if (!fromApp(event)) return { ok: false };
  return installLibreOffice(libreOfficeContext, BrowserWindow.fromWebContents(event.sender));
});

ipcMain.handle("mrai:libreoffice-remove", async (event) => {
  if (!fromApp(event)) return { ok: false };
  return removeLibreOffice(libreOfficeContext, BrowserWindow.fromWebContents(event.sender));
});

// --- the parts fetched after installing: Python, the ink readers (ondemand-assets.ts) ---

let ondemand: OndemandAssets | null = null;
let ondemandTimer: NodeJS.Timeout | null = null;

function ondemandNotify(): void {
  if (!ondemand) return;
  const statuses = ondemand.groups().map((group) => ondemand!.status(group));
  const shown = statuses.filter((status) => status.downloading === "foreground");
  const have = shown.reduce((sum, status) => sum + status.have, 0);
  const bytes = shown.reduce((sum, status) => sum + status.bytes, 0);
  for (const window of BrowserWindow.getAllWindows()) {
    if (window.isDestroyed() || window === splash) continue;
    window.webContents.send("mrai:ondemand-changed");
    // Someone waits for it: the Dock / taskbar shows how far it is.
    window.setProgressBar(shown.length && bytes ? have / bytes : -1);
  }
}

/** After a launch: what is missing, in the background, once the app has run a while, the computer is online and idle. */
function scheduleOndemandPrefetch(delayMs: number): void {
  if (!ondemand || ondemandTimer) return;
  ondemandTimer = setTimeout(() => {
    ondemandTimer = null;
    if (!ondemand || ondemand.groups().every((group) => ondemand!.ready(group))) return;
    const idleSeconds = powerMonitor.getSystemIdleTime();
    // Running for an editor host alone (it quits once unused, mid-download): at a launch of the person's.
    if (editorHostKeepAlive.serving) {
      scheduleOndemandPrefetch(10 * 60_000);
      return;
    }
    if (!electronNet.isOnline() || (idleSeconds < 20 && delayMs < 10 * 60_000)) {
      // Not now: try again in a while (the wait grows to ten minutes, then any time).
      scheduleOndemandPrefetch(Math.min(delayMs * 2, 10 * 60_000));
      return;
    }
    void ondemand.prefetch().then((ok) => {
      // A failure (offline after all, the host unreachable) is tried again in half an hour, and on the next launch.
      if (!ok) scheduleOndemandPrefetch(30 * 60_000);
    });
  }, delayMs);
  ondemandTimer.unref?.();
}

function startOndemand(): void {
  if (!where.ondemand || ondemand) return;
  ondemand = new OndemandAssets({
    manifestFile: where.ondemand.manifestFile,
    root: where.ondemand.root,
    log: (line) => console.log(`[classic] ${line}`),
    onChange: ondemandNotify,
  });
  if (!ondemand.manifest) {
    console.error("[classic] on-demand list unreadable: Python and the ink readers cannot be fetched");
    return;
  }
  scheduleOndemandPrefetch(Number(process.env.MRAI_CLASSIC_ONDEMAND_DELAY_MS) || 90_000);
}

ipcMain.handle("mrai:ondemand-status", async (event) => {
  if (!fromApp(event) || !ondemand) return null;
  return ondemand.groups().map((group) => ondemand!.status(group));
});

ipcMain.handle("mrai:ondemand-ensure", async (event, group: unknown) => {
  if (!fromApp(event) || !ondemand || typeof group !== "string" || !ondemand.has(group)) return { ok: true };
  try {
    await ondemand.ensure(group, true);
    return { ok: true };
  } catch (error) {
    return { ok: false, error: error instanceof Error ? error.message : String(error) };
  }
});

// --- the model on this computer, downloaded when the person asks (local-model.ts) -------

const localModelContext: LocalModelContext = {
  hidden: HIDDEN,
  notify: () => {
    for (const window of BrowserWindow.getAllWindows()) {
      if (!window.isDestroyed() && window !== splash) window.webContents.send("mrai:local-model-changed");
    }
  },
  // Its files are held open by the server the API runs (Windows cannot
  // delete them then): the API stops it first.
  stopServer: async () => {
    if (!launch) return;
    await fetch(`${launch.apiOrigin}/api/v1/desktop/local-model/stop`, {
      method: "POST",
      headers: { origin: launch.webOrigin, "x-mrai-desktop-launch": launch.launchToken },
      signal: AbortSignal.timeout(20_000),
    });
  },
};

ipcMain.handle("mrai:local-model-status", async (event) => (fromApp(event) ? localModelStatus() : null));

ipcMain.handle("mrai:local-model-download", async (event, request: unknown) => {
  if (!fromApp(event)) return { ok: false };
  const asked = request && typeof request === "object" ? (request as { key?: unknown; mirror?: unknown }) : {};
  return startLocalModelDownload(localModelContext, { key: asked.key, mirror: asked.mirror });
});

ipcMain.handle("mrai:local-model-pause", async (event) => (fromApp(event) ? pauseLocalModelDownload() : { ok: false }));

ipcMain.handle("mrai:local-model-cancel", async (event) => (fromApp(event) ? cancelLocalModelDownload(localModelContext) : { ok: false }));

ipcMain.handle("mrai:local-model-remove", async (event) => {
  if (!fromApp(event)) return { ok: false };
  return removeLocalModelFiles(localModelContext, BrowserWindow.fromWebContents(event.sender));
});

// --- new versions of the app (../updates.ts): Settings › Software Update ----------------

onUpdateStatus(() => {
  for (const window of BrowserWindow.getAllWindows()) {
    if (!window.isDestroyed() && window !== splash) window.webContents.send("mrai:update-changed");
  }
});

ipcMain.handle("mrai:update-status", async (event, locale: unknown) => {
  if (!fromApp(event)) return null;
  // The page's language: the update dialogs speak it too.
  if (typeof locale === "string") setUpdateLocale(locale);
  return updateStatus();
});

ipcMain.handle("mrai:update-check", async (event) => (fromApp(event) ? checkInline() : null));

ipcMain.handle("mrai:update-download", async (event) => {
  if (fromApp(event)) await downloadUpdateNow();
});

ipcMain.handle("mrai:update-install", async (event) => {
  if (fromApp(event)) installUpdateNow();
});

ipcMain.handle("mrai:update-set-beta", async (event, on: unknown) => {
  if (fromApp(event)) setBetaUpdates(on === true);
});

 
function handleLink(url: string): void {
  // An editor host's start link (./editor-host-launch.ts) to a running app,
  // or one starting for the person: a use, never a window brought forward.
  if (isEditorHostLink(url, CLASSIC_PROTOCOL)) {
    editorHostKeepAlive.used();
    return;
  }
  if (!ready) {
    linksAtLaunch.push(url);
    return;
  }
  // A sign-in coming back while the app quits: nothing waits for it any more.
  if (leavingNow()) return;
  const window = pageWindows.target();
  if (window) bringForward(window);
  const code = codeFromLink(url);
  if (!code) return;
  const taken = pendingConnect.take();
  if (taken.kind === "busy") return; // the same link opened twice: one redeem runs
  if (taken.kind === "none") {
    // Signed in already (a page allowed twice), or a link this run of the
    // app never asked for, or one that came back after the sign-in lapsed:
    
    if (account) return;
    void offerSignInAgain(window, say("这个登录链接已失效", "This sign-in link has expired"));
    return;
  }
  void redeem(cloudOrigin(), code, taken.verifier).then(
    async (signedIn) => {
      account = signedIn;
      saveAccount(signedIn);
      try {
        await pushAccountToApi();
        await refreshProfile();
      } catch (error) {
        console.warn(`[classic] signed in; the API takes it at its next start: ${error instanceof Error ? error.message : error}`);
      }
      pendingConnect.finish(true);
      checkForUpdatesAfterSignIn();
    },
    async (error: unknown) => {
      console.warn(`[classic] sign-in not redeemed: ${error instanceof Error ? error.message : error}`);
      // The sign-in still waits: its page can be allowed again.
      pendingConnect.finish(false);
      await offerSignInAgain(window, say("登录没有完成", "Sign-in did not finish"));
    },
  );
}

/** Tell the person a sign-in did not go through, and open its page again if they want. */
async function offerSignInAgain(window: BrowserWindow | null | undefined, message: string): Promise<void> {
  const options = {
    type: "warning" as const,
    buttons: [say("重新登录", "Sign In Again"), say("取消", "Cancel")],
    defaultId: 0,
    cancelId: 1,
    message,
    detail: say(
      "会在浏览器里再打开一次登录页，在那里点“允许”即可。",
      "The sign-in page opens in your browser again; choose Allow there.",
    ),
  };
  if (HIDDEN) {
    console.warn(`[classic] ${message}`);
    return;
  }
  const owner = window && !window.isDestroyed() ? window : null;
  const { response } = owner ? await dialog.showMessageBox(owner, options) : await dialog.showMessageBox(options);
  if (response === 0 && !account) void openConnectPage();
}

// --- the hosted profile ------------------------------------------------------------

/** Fetch and save the hosted profile; whether a new one was saved. */
async function fetchFreshProfile(): Promise<boolean> {
  const profile = await fetchProfile(cloudOrigin(), account);
  if (!profile) return false;
  try {
    // Whole or not at all: the API may be reading it while it starts.
    const partial = `${profileFile()}.partial`;
    fs.writeFileSync(partial, JSON.stringify(profile));
    fs.renameSync(partial, profileFile());
    return true;
  } catch {
    // The last one (or the build's) stays.
    return false;
  }
}

async function refreshProfile(): Promise<void> {
  if (await fetchFreshProfile()) await reloadProfile();
}

/** The running API takes the saved profile now, not at its next start. */
async function reloadProfile(): Promise<void> {
  // A running API applied the profile it started with; the model routing
  // only comes once signed in, so it takes this one now, not at the next start.
  if (!launch) return;
  await apiUp();
  try {
    await fetch(`${launch.apiOrigin}/api/v1/desktop/profile/reload`, {
      method: "POST",
      headers: { origin: launch.webOrigin, "x-mrai-desktop-launch": launch.launchToken },
    });
  } catch {
    // The API reads it again at its next start.
  }
}

function ensureProfile(): void {
  if (fs.existsSync(profileFile()) || !where.bundledProfile || !fs.existsSync(where.bundledProfile)) return;
  fs.copyFileSync(where.bundledProfile, profileFile());
}

// --- services ------------------------------------------------------------------------

/** Whether `port` on 127.0.0.1 can be listened on now. */
function portFree(port: number): Promise<boolean> {
  return new Promise((resolve) => {
    const server = net.createServer();
    server.unref();
    server.once("error", () => resolve(false));
    server.listen(port, "127.0.0.1", () => server.close(() => resolve(true)));
  });
}

/**
 * The web server's port, the same at every launch (./web-port.ts): a page's
 * storage, AutoRecover's drafts included, belongs to its origin, port
 * included. The remembered port is only ever written at the first launch.
 */
function rememberedWebPort(): number {
  try {
    return Number(fs.readFileSync(path.join(app.getPath("userData"), "web-port"), "utf8").trim());
  } catch {
    return 0; // First launch.
  }
}

/** The last launch's web server (process and port), recorded as it started. */
const lastWebServerFile = () => path.join(app.getPath("userData"), "web-server.json");

function lastWebServer() {
  try {
    return parseLastWebServer(fs.readFileSync(lastWebServerFile(), "utf8"));
  } catch {
    return null;
  }
}

function recordWebServer(pid: number | undefined, port: number): void {
  if (!pid) return;
  try {
    fs.writeFileSync(lastWebServerFile(), JSON.stringify({ pid, port }));
  } catch {
    // Not recorded: the next launch waits for a held port as before.
  }
}

function processRunning(pid: number): boolean {
  try {
    process.kill(pid, 0);
    return true;
  } catch (error) {
    // Running as someone else: still running.
    return (error as NodeJS.ErrnoException).code === "EPERM";
  }
}

async function withStableWebPort(fresh: Launch, remembered: number): Promise<Launch> {
  const choice = await chooseWebPort({
    remembered,
    fresh: fresh.webPort,
    isFree: portFree,
    // A held port is waited for only while the last launch's server, on it, is still on its way out.
    heldByLastLaunch: lastWebServerHolds(lastWebServer(), remembered, processRunning),
  });
  if (choice.remember !== remembered) {
    try {
      fs.writeFileSync(path.join(app.getPath("userData"), "web-port"), String(choice.remember));
    } catch {
      // Not remembered: the next launch picks again.
    }
  }
  if (!choice.remembered && usablePort(remembered)) {
    console.warn(`[classic] web port ${remembered} is held by another program: this launch serves on ${choice.port}, and its drafts are kept there`);
  }
  return choice.port === fresh.webPort ? fresh : { ...fresh, webPort: choice.port, webOrigin: `http://127.0.0.1:${choice.port}` };
}

/**
 * The API's start, begun with the web server's by startServices and going on
 * after it: the first window is made once the web server serves, while the
 * API still imports (most of a launch). The window's requests to the API wait
 * for it in the web server (desktop-server.mjs), the shell's own in apiUp.
 * Rejects when the API does not start.
 */
let apiStarted: Promise<void> = Promise.resolve();
let apiStarting: Promise<Service> | null = null;

/**
 * Both services started. ``known`` resolves at the app's ready, once what
 * the launch learns then is set (the documents macOS hands it, a start in the
 * background, the sign-in; the single-instance lock held), or rejects when
 * this launch quits instead. ``early``: they are spawned now, with what is
 * known before the app is ready, and given the rest at its ready
 * (``startService``'s ``lateEnv``); else spawned at the ready with all of it.
 * ``spawned`` resolves once both are spawned and the app is ready;
 * ``webReady`` once the web server serves.
 */
function startServices(known: Promise<void>, early: boolean): { spawned: Promise<void>; webReady: Promise<void> } {
  let spawnedResolve: () => void = () => undefined;
  let spawnedReject: (error: unknown) => void = () => undefined;
  const spawned = new Promise<void>((resolve, reject) => {
    spawnedResolve = resolve;
    spawnedReject = reject;
  });
  spawned.catch(() => undefined);
  // The last launch's services still running, their app gone (a crash, an
  // End task): ended now, the web server's port freed for this launch
  // (./service-leftovers.ts). Not waited on: the port's wait below sees it go.
  void endLeftovers(launchRecordFile(), (line) => console.warn(`[classic] ${line}`));
  /** Each process this launch starts, recorded once it holds the app's lock (another copy's record is never touched). */
  const record = (name: string, child: ChildProcess) => {
    const startedAt = Date.now();
    const pid = child.pid;
    if (!pid) return;
    void known.then(() => recordProcess(launchRecordFile(), { name, pid, startedAt, group: process.platform !== "win32" }), () => undefined);
  };
  const webReady = (async () => {
    const remembered = rememberedWebPort();
    launch = await withStableWebPort(await prepareLaunch(remembered), remembered);
    const at = launch;
    const facts = known.then(() => {
      // The first screen's data kept at the last quit, when the database is
      // as the API left it then (./launch-cache.ts): checked before the API
      // opens it (an API spawned early reads this first: serve.py).
      const cacheKey = launchCacheKey(app.getVersion(), where.webDir, PRODUCT.id, account?.email ?? null);
      const launchCache = usableLaunchCache(dataDir(), cacheKey);
      // Signed out: the API is told so as it starts, and nothing is handed
      // over once it answers (apiEnv). A sign-in made later is pushed as always.
      const signedIn = account !== null;
      const firstRoute = pendingAtLaunch.length ? openRouteFor(pendingAtLaunch) : HOME_ROUTE;
      return {
        signedIn,
        api: {
          ...apiEnv(where, at, startedInBackground(), pendingAtLaunch.length > 0, documentsToImport(pendingAtLaunch), {
            signedIn,
            localFiles: nameLocalFilesAtStart(pendingAtLaunch.filter((document) => fs.existsSync(document))),
          }),
          MRAI_DESKTOP_LAUNCH_CACHE_KEY: cacheKey,
        },
        web: {
          // A document double-clicked to start the app opens the open route.
          // Then a notebook's page, which both lead to (the remembered
          // notebook, ../../web/lib/desktop-landing.ts): its server code
          // loaded before the window asks for it. Any id: the page is drawn
          // in the window.
          ...webEnv(where, at, localized(firstRoute), firstRoute === OPEN_ROUTE || firstRoute === HOME_ROUTE ? [localized(NOTEBOOK_WARM_ROUTE)] : []),
          ...(launchCache ? { MRAI_DESKTOP_LAUNCH_CACHE: launchCache } : {}),
        },
      };
    });
    facts.catch(() => undefined);
    // Spawned at the ready: everything is known by then.
    const ready = early ? null : await facts;
    const children: Service[] = [];
    // Both at once: the web server needs nothing of the API to start, and
    // the API's import is most of a launch (seconds the web server used to wait).
    apiStarting = startService(
      "api",
      where.python,
      // app/desktop/serve.py: the Windows stand-ins first, then uvicorn; it
      // ends itself when this process does, even after a crash.
      ["-m", "app.desktop.serve", "--host", "127.0.0.1", "--port", String(at.apiPort), "--parent-pid", String(process.pid)],
      {
        cwd: where.apiDir,
        env: ready ? ready.api : splitLateEnv(apiEnv(where, at), API_LATE_ENV).now,
        ...(ready ? {} : { lateEnv: facts.then((known) => splitLateEnv(known.api, API_LATE_ENV).late) }),
        ready: { url: `${at.apiOrigin}/health` },
        timeoutMs: 300_000,
        onSpawn: (child) => {
          children.push({ name: "api", child, log: "" });
          record("api", child);
        },
      },
    );
    const webEntry = path.join(where.webDir, "desktop-server.mjs");
    const webStarting = startService("web", where.node, [webEntry], {
      cwd: where.webDir,
      env: ready ? ready.web : splitLateEnv(webEnv(where, at, undefined, [NOTEBOOK_WARM_ROUTE]), WEB_LATE_ENV).now,
      ...(ready ? {} : { lateEnv: facts.then((known) => splitLateEnv(known.web, WEB_LATE_ENV).late) }),
      ready: /mrai-desktop-web ready/,
      timeoutMs: where.development ? 600_000 : 180_000,
      onSpawn: (child) => {
        children.push({ name: "web", child, log: "" });
        recordWebServer(child.pid, at.webPort);
        record("web", child);
      },
    });
    apiStarting.catch(() => undefined);
    let signedInAtStart: boolean;
    try {
      ({ signedIn: signedInAtStart } = ready ?? (await facts));
    } catch (error) {
      // This launch quits instead (another copy of the app runs): what it
      // spawned early goes at once.
      for (const service of children) stopService(service);
      spawnedReject(error);
      throw error;
    }
    // Both processes are on their way and the app is ready: what the shell
    // does next (the window) no longer holds them up.
    spawnedResolve();
    apiStarted = apiStarting.then((service) => {
      api = service;
      watchService(service);
      markApiUp();
      // Not awaited: the API holds the windows' requests until it is answered
      // (pushAccountToApi). Signed out at its start, it was told so then.
      if (signedInAtStart) void pushAccountToApi(false);
    });
    // Handled where the launch goes on (whenReady), once the window is made.
    apiStarted.catch(() => undefined);
    try {
      web = await webStarting;
    } catch (error) {
      // The API is stopped with the launch.
      void apiStarting.then(stopService, () => undefined);
      throw error;
    }
    watchService(web);
  })();
  webReady.catch((error) => spawnedReject(error));
  return { spawned, webReady };
}

function watchService(service: Service): void {
  service.child.once("exit", (code, signal) => {
    // A stop this app asked for (./service-stops.ts), or any end while the
    // app is leaving (before-quit, will-quit, the session ending), is not a
    // crash; nor is a clean end (./service-exit-policy.ts).
    const action = serviceExitAction({
      leaving: quitting || leavingNow(),
      askedToStop: stopWasAsked(service),
      code,
      signal,
      somethingShown: somethingShown(),
    });
    if (action === "ignore") {
      if (!quitting && !leavingNow() && !stopWasAsked(service)) console.error(`[classic] ${service.name} ended (${signal ?? code})`);
      return;
    }
    countUsage("service_crashes");
    serviceStopped(service.name, signal ?? code, action);
  });
}

function serviceStopped(name: string, code: number | string | null, action: Exclude<ServiceExitAction, "ignore">): void {
  console.error(`[classic] ${name} stopped (${code})`);
  if (HIDDEN) {
    app.quit();
    return;
  }
  // Nothing of the app on screen (started in the background at login, or
  // every window closed): started again quietly, in the background, so the
  // next file opened finds the services ready instead of a notice nobody
  
  if (action === "restart-quietly" && restartQuietly()) return;
  showServiceStoppedNotice(name, code);
}

/** A notice the person can dismiss (never a modal dialog): clicking it restarts the app. */
function showServiceStoppedNotice(name: string, code: number | string | null): void {
  if (!Notification.isSupported()) return;
  const notice = new Notification({
    title: say(`${appName()} 的后台服务停止了`, `A background part of ${appName()} stopped`),
    body: say(
      `「${name}」已退出（${code ?? "?"}）。点这里重新启动，已保存的内容不会丢失。`,
      `"${name}" exited (${code ?? "?"}). Click to restart; saved work is kept.`,
    ),
  });
  notice.on("click", () => {
    app.relaunch();
    app.quit();
  });
  notice.show();
}

/** Whether any window of the app is on screen (not the spare, which waits
 * hidden, nor a splash). */
function somethingShown(): boolean {
  return BrowserWindow.getAllWindows().some(
    (window) => !window.isDestroyed() && window !== spare && window !== splash && window.isVisible(),
  );
}

/** The app relaunched in the background (the login's start) unless it was
 * restarted so three times in the last half hour; whether it was. */
function restartQuietly(): boolean {
  const file = path.join(app.getPath("userData"), "background-restarts.json");
  let history: number[] = [];
  try {
    const value: unknown = JSON.parse(fs.readFileSync(file, "utf8"));
    if (Array.isArray(value)) history = value.filter((item): item is number => typeof item === "number");
  } catch {
    // None yet.
  }
  const answer = backgroundRestartAllowed(history, Date.now());
  if (!answer.allowed) return false;
  try {
    fs.writeFileSync(file, JSON.stringify(answer.history));
  } catch (error) {
    // Unrecorded, it could restart for ever: the dialog asks instead.
    console.error(`[classic] restart not recorded: ${error instanceof Error ? error.message : error}`);
    return false;
  }
  console.error("[classic] restarting in the background");
  const args = backgroundRestartArgs(process.argv, Boolean(process.defaultApp));
  // Started for an editor host alone: restarted so too, to quit once unused.
  if (editorHostKeepAlive.serving && !args.includes(EDITOR_HOST_ARG)) args.push(EDITOR_HOST_ARG);
  app.relaunch({ args });
  app.quit();
  return true;
}

/** Windows: the API was asked to stop at this quit (will-quit). */
let apiAskedToStop = false;
/** How long a quit waits for the API to stop on its own (Windows). */
const API_STOP_MS = 7_000;

/** Where this launch records the processes it starts (./service-leftovers.ts). */
const launchRecordFile = () => path.join(app.getPath("userData"), "launch-processes.json");

/** How long after the quit's SIGTERM what still runs of the services is killed (macOS, Linux). */
const REAP_AFTER_MS = 8_000;

function stopServices(): void {
  quitting = true;
  stopVibeChecker?.();
  stopVibeChecker = null;
  for (const service of [web, api]) if (service) stopService(service);
  // Quit while the API was still starting: it goes as soon as it has.
  if (!api && apiStarting) void apiStarting.then(stopService, () => undefined);
  // macOS, Linux: the SIGTERM's last step, the whole group's SIGKILL, by a
  // reaper that outlives the app (its own timer died with it). Windows ended
  // the trees outright (taskkill /T /F).
  reapLater(
    [web, api].filter((service): service is Service => Boolean(service?.child.pid)).map((service) => ({ pid: service.child.pid as number, group: true })),
    REAP_AFTER_MS,
  );
}

/** The app menu, in the app's language (built again when it changes). */
function installAppMenu(): void {
  Menu.setApplicationMenu(
    buildMenu({
      origin: launch!.webOrigin,
      pageUrl: (route) => appUrl(onSurface(route)),
      appName: APP_NAME,
      openInBrowser: false,
      newWindow: (route) => openHomeWindow(route === "/app" ? HOME_ROUTE : route),
      checkForUpdates: checkForUpdatesNow,
      appItems: [
        ...(prelaunchAvailable()
          ? [
              {
                type: "checkbox" as const,
                label: say("登录时在后台准备好（打开更快）", "Ready in the Background at Login"),
                checked: prelaunchEnabled(APP_ID),
                click: (item: Electron.MenuItem) => {
                  try {
                    choosePrelaunch(APP_ID, item.checked);
                  } catch (error) {
                    console.error(`[classic] login item not changed: ${error instanceof Error ? error.message : error}`);
                    item.checked = !item.checked;
                  }
                },
              },
            ]
          : []),
        ...(trayAvailable()
          ? [
              {
                type: "checkbox" as const,
                label: say("关闭窗口后在托盘中继续运行（打开更快）", "Keep Running in the Tray When Closed"),
                checked: keepInTrayOnClose(),
                click: (item: Electron.MenuItem) => {
                  try {
                    setKeepInTrayOnClose(item.checked);
                  } catch (error) {
                    console.error(`[classic] tray setting not saved: ${error instanceof Error ? error.message : error}`);
                    item.checked = !item.checked;
                  }
                },
              },
            ]
          : []),
      ],
      helpItems: [
        {
          label: say("许可证", "License"),
          click: () => void shell.openExternal("https://www.gnu.org/licenses/agpl-3.0.html"),
        },
      ],
    }),
  );
}

// --- session ---------------------------------------------------------------------------

async function configureSession(ses: Session): Promise<void> {
  if (!launch) return;
  await ses.cookies.set({
    url: launch.webOrigin,
    name: SHELL_COOKIE,
    value: launch.shellSecret,
    httpOnly: true,
    sameSite: "strict",
  });
  ses.setPermissionRequestHandler((contents, permission, callback, details) =>
    callback(
      allowPermission(
        {
          permission,
          kind: "request",
          requesting: details.requestingUrl,
          topLevel: contents.getURL(),
          mediaTypes: "mediaTypes" in details ? details.mediaTypes : undefined,
          externalUrl: "externalURL" in details ? details.externalURL : undefined,
        },
        launch!.webOrigin,
      ),
    ),
  );
  ses.setPermissionCheckHandler((contents, permission, requestingOrigin, details) =>
    allowPermission(
      {
        permission,
        kind: "check",
        notificationsAllowed: false,
        requesting: requestingOrigin,
        topLevel: contents?.getURL() ?? details.embeddingOrigin,
        mediaTypes: details.mediaType && details.mediaType !== "unknown" ? [details.mediaType] : undefined,
      },
      launch!.webOrigin,
    ),
  );
  ses.setDevicePermissionHandler(() => false);
  // getDisplayMedia: only an AI meeting note's computer sound, asked for by the page first (no screen is shared)
  ses.setDisplayMediaRequestHandler((request, callback) => {
    const requester = request.frame ? webContents.fromFrame(request.frame) : undefined;
    if (isAppUrl(request.securityOrigin) && answerSystemAudioRequest(request, callback, requester?.id)) return;
    callback({});
  });
  // Exports: the save dialog starts at the file the window opened (saving
  // back over it, after the system asks to replace), else in Documents.
  ses.on("will-download", (_event, item, contents) => {
    const original = contents ? originalFor(contents.id, item.getFilename()) : null;
    item.setSaveDialogOptions({
      defaultPath: original ?? path.join(app.getPath("documents"), item.getFilename()),
    });
  });
  ses.setUserAgent(`${ses.getUserAgent()} ${PRODUCT.userAgent}/${app.getVersion()}`);
  if (PRODUCT.surface === "office") pinOfficeSurface(ses);
}

/**
 * MR Office: every page document of the app's origin loads on the office
 * surface, and the office host's landing pages lead to the most recent
 * notebook (./surface.ts). Nothing a page links to, types or bookmarks
 * turns the app into MR Note.
 */
function pinOfficeSurface(ses: Session): void {
  if (!launch) return;
  const origin = launch.webOrigin;
  // Every URL, page documents only; officeSurfaceRedirect leaves any other
  // origin alone (a match pattern's port is not one Chromium filters on).
  ses.webRequest.onBeforeRequest({ urls: ["<all_urls>"], types: ["mainFrame", "subFrame"] }, (details, callback) => {
    if (details.resourceType !== "mainFrame" && details.resourceType !== "subFrame") {
      callback({});
      return;
    }
    const redirectURL = officeSurfaceRedirect(details.url, origin, details.method);
    callback(redirectURL ? { redirectURL } : {});
  });
}

// --- lifecycle ---------------------------------------------------------------------------

{
  // Before the app is ready, as Electron requires (./instant-view.ts).
  registerInstantScheme();
  // no DNS prefetching, sandboxed frames in processes of their own (../vibe-frame-guard.ts)
  applyWindowFrameSwitches(app);
  app.setName(APP_RUNTIME_NAME);
  // Its own folder: never the online app's (cookies, window state, data).
  // An unpackaged run (automated checks, benchmarks), or a packed test build
  // whose update feed is this computer (scripts/classic-update-check.mjs),
  // may name another one, so a test's imports never land in the person's
  // own notebooks and its single-instance lock is its own.
  const dataArgument = process.argv.find((argument) => argument.startsWith("--user-data-dir="));
  const testData = dataArgument ? path.resolve(dataArgument.slice("--user-data-dir=".length)) : !app.isPackaged ? process.env.MRAI_CLASSIC_USER_DATA : undefined;
  app.setPath("userData", testData || path.join(app.getPath("appData"), APP_RUNTIME_NAME));
  // Its logs go with it: a test run must not append to (or turn over) the
  
  if (testData) app.setAppLogsPath(path.join(testData, "logs"));
  if (process.platform === "win32") app.setAppUserModelId(APP_ID);
  app.setAboutPanelOptions({
    applicationName: APP_NAME,
    applicationVersion: app.getVersion(),
    copyright: "Copyright © 2026 MRNote. The editors: GNU AGPL-3.0",
    ...(PRODUCT.id === "office" ? { website: "https://mroffice.ai" } : {}),
  });
  
  // packaged macOS app declares the scheme in its Info.plist, which is all
  // Launch Services needs. A development run must not register on macOS: the
  // arguments are dropped there, so the bare Electron.app would become the
  // handler and every sign-in would open Electron's default window.
  if (process.platform === "win32" && !app.isDefaultProtocolClient(CLASSIC_PROTOCOL)) {
    if (process.defaultApp && process.argv[1]) {
      app.setAsDefaultProtocolClient(CLASSIC_PROTOCOL, process.execPath, [path.resolve(process.argv[1])]);
    } else {
      app.setAsDefaultProtocolClient(CLASSIC_PROTOCOL);
    }
  }

  app.on("web-contents-created", (_event, contents) => guardContents(contents));

  app.on("open-file", (event, filePath) => {
    event.preventDefault();
    openDocuments([filePath]);
  });
  app.on("open-url", (event, url) => {
    event.preventDefault();
    // macOS hands the link that started the app over before the app's
    // ready: an editor host's start link then is this launch's reason (in
    // the background, ./editor-host-launch.ts), its Dock icon hidden at
    // once. Later, the app runs (or starts for the person): only a use.
    if (isEditorHostLink(url, CLASSIC_PROTOCOL) && !app.isReady()) {
      linksAtLaunch.push(url);
      if (startedForEditorHost()) {
        try {
          app.dock?.hide();
        } catch {
          // Hidden at the ready instead.
        }
      }
      return;
    }
    handleLink(url);
  });
  app.on("second-instance", (_event, argv, _workingDirectory, handed) => {
    const args = argv.slice(1);
    const handedOver = (key: "documents" | "links"): string[] => {
      const value = (handed as Record<string, unknown> | null | undefined)?.[key];
      return Array.isArray(value) ? value.filter((item): item is string => typeof item === "string") : [];
    };
    // Windows names a document both in the second launch's arguments and in
    // what it hands over (taken from the same arguments): once each, or the
    // file was imported twice. macOS hands it over only.
    const links = [...new Set(linksFromArgv([...args, ...handedOver("links")]))];
    const documents = [...new Set(openablePathsFromArgv([...args, ...handedOver("documents")]))];
    links.forEach(handleLink);
    if (documents.length) openDocuments(documents);
    if (links.length || documents.length) return;
    // The login's background start, the app already running: nothing to do.
    if (args.includes(BACKGROUND_ARG)) return;
    // Started again with nothing to open: this app comes forward -- once it
    // is ready, when it is still starting in the background; once it has
    // quit, when it is quitting (./window-lifecycle.ts).
    reopenApp({ relaunch: argv });
  });
  // A quit begins (../quit-state.ts): a page asking to stay calls it off (quitCancelled).
  app.on("before-quit", markQuitUnderWay);
  app.on("before-quit", quitWhenSettled);
  // Every window closed (each page settled or its person chose to leave):
  // only now do the services stop.
  app.on("will-quit", (event) => {
    // No AI app reaches a quitting app: its endpoint and discovery file go first.
    aiScreen.stop();
    // The tray icon goes now, not when the process ends (Windows left it in
    // the notification area until the pointer passed over it, and it could
    // still open a window while the services stopped).
    destroyTray();
    // Opened again while it quit: once it has.
    relaunchIfAsked();
    // Windows has no SIGTERM: the API is asked to stop and given a moment,
    // so its shutdown runs as on macOS (the launch cache is kept there:
    // ./launch-cache.ts) instead of a forced kill.
    // Not when an update's installer is about to replace the app: it ends
    // whatever still runs from the app's folder 1-2 s after the quit (and
    // the services' files must be free for it), so they are ended at once.
    if (process.platform === "win32" && api && launch && !apiAskedToStop && !quittingToInstall()) {
      apiAskedToStop = true;
      event.preventDefault();
      const service = api;
      const origin = launch.apiOrigin;
      const headers = { origin: launch.webOrigin, "x-mrai-desktop-launch": launch.launchToken };
      void stopServiceGracefully(
        service,
        () => fetch(`${origin}/api/v1/desktop/shutdown`, { method: "POST", headers, signal: AbortSignal.timeout(2_000) }),
        API_STOP_MS,
      ).finally(() => app.quit());
      return;
    }
    stopServices();
  });
  setReopenInBackground(() => noteReopenInBackground(app.getPath("userData")));
  setSettleBeforeInstall(async () => {
    await settleEdits(BrowserWindow.getAllWindows().filter((window) => !window.isDestroyed()).map((window) => window.webContents));
    quitSettled = true;
  });
  // Ended by a signal (a launcher, a terminal): the same orderly quit.
  for (const signal of ["SIGTERM", "SIGINT"] as const) process.on(signal, () => app.quit());
  // The system ending the session (shutdown, sign-out, an installer closing
  // the app) ends the services too, before any quit of the app's own: their
  // ends are not crashes (./service-exit-policy.ts).
  void app.whenReady().then(() => powerMonitor.on("shutdown", () => {
    sessionEnding = true;
  }));
  app.on("browser-window-created", (_event, window) => {
    window.on("session-end", () => {
      sessionEnding = true;
    });
    // The last page window gone, or the last other window on screen hidden
    // or closed: the app stays in the Dock or the tray, or quits.
    window.on("closed", checkLastWindow);
    window.on("hide", checkLastWindow);
  });
  // macOS keeps the app (and its services) until Quit, like a document app;
  // Windows keeps it in the tray, unless the person turned that off
  // (./tray.ts): opened again, it is there at once. Without a listener
  // Electron would quit here itself; checkLastWindow decides.
  app.on("window-all-closed", checkLastWindow);
  // The Dock: the spare, a page window not on screen, or a new one; before
  // the app is ready (a start in the background), its window at the ready.
  app.on("activate", () => {
    const live = spare && !spare.isDestroyed() ? spare : null;
    reopenApp({ visible: openPageWindows().some((window) => window !== live && window.isVisible() && !window.isMinimized()) });
  });

  // macOS: the services are spawned now, as this code loads, not at the
  
  // the API's import, most of a launch, waiting behind it. What only the
  // ready brings (the documents macOS hands over just before it, a start in
  // the background, the sign-in) reaches them then (startServices' late
  // environment), before either uses any of it. Windows (a second launch
  // for every document opened while the app runs, which must not start
  // services of its own): at the ready, as before.
  let knownResolve: () => void = () => undefined;
  let knownReject: (error: unknown) => void = () => undefined;
  const known = new Promise<void>((resolve, reject) => {
    knownResolve = resolve;
    knownReject = reject;
  });
  known.catch(() => undefined);
  let services: ReturnType<typeof startServices> | null = null;
  if (process.platform === "darwin") {
    // Its logs folder named now (the default one), before the ready, which
    // would have named it: the services' logs go there.
    if (!testData) app.setAppLogsPath();
    where = layout();
    services = startServices(known, true);
  }

  void app.whenReady().then(async () => {
    // Errors the process guards caught (./process-guards.ts, installed by
    // ./entry.ts) are written beside the services' logs, never shown.
    try {
      setProcessGuardLog(path.join(app.getPath("logs"), "main-errors.log"));
    } catch {
      // No logs folder: they stay in memory (bounded).
    }
    // One app per data folder: the lock lives in it, so another copy of the
    // app on the disk (an older one, the other processor's build, a mounted
    // disk image) that the system starts for a document finds this one too.
    // Asked only now, once macOS has handed this launch its documents and
    // links (open-file / open-url, before ready, never in argv): a second
    // launch passes them to the first and quits, instead of opening a second
    // app on the same notebooks.
    if (!app.requestSingleInstanceLock({ documents: pendingAtLaunch, links: linksAtLaunch })) {
      // Services spawned early end with this launch.
      knownReject(new Error("another copy of the app runs"));
      app.quit();
      return;
    }
    // The update's installer opened this launch, the app having been in its
    // tray when the update installed: in the tray again (Windows).
    reopenedInBackground = process.platform === "win32" && takeReopenInBackground(app.getPath("userData"), process.argv);
    if (!services) where = layout();
    // Linux: the AppImage's desktop entry and icons, the sign-in link scheme
    // (./linux-desktop.ts); off the launch's path.
    void integrateLinuxDesktop();
    startOndemand();
    console.log(`[classic] starting ${PRODUCT.id} (${where.development ? "development" : "packaged layout"}, data in ${app.getPath("userData")})`);
    // The pages' language, before any route is made (the services' first page included).
    resolveAppLocale();
    // The AI screen's endpoint at once (an AI app started with the app waits
    // for it, some only 10 s): its tools wait for the windows.
    void aiScreen.start().catch((error: unknown) =>
      console.error(`[classic] AI screen not started: ${error instanceof Error ? error.message : error}`),
    );
    account = readAccount();
    // The day's usage counts, sent while signed in and "Send usage
    // statistics" is on (./usage-report.ts).
    startUsageReports({ cloudOrigin: cloudOrigin(), localModelDir: localModelDir() });
    // An unpackaged build only (automated checks, or a developer trying the
    // AI against a local service): a token handed in, never saved.
    if (!app.isPackaged && process.env.MRAI_CLASSIC_TEST_AI_TOKEN) {
      account = {
        token: process.env.MRAI_CLASSIC_TEST_AI_TOKEN,
        email: "test@example.com",
        displayName: "Test",
        plan: process.env.MRAI_CLASSIC_TEST_AI_PLAN || "free",
      };
    }
    ensureProfile();
    
    // the person turned it off (./prelaunch.ts).
    applyPrelaunchDefault(APP_ID);
    // The services start at once with the saved profile (or the build's); a
    // fresh one fetched meanwhile is applied to the running API when it is up
    // (refreshProfile's reload). Waiting for the fetch first cost up to 5 s of
    
    const profileRefresh = fetchFreshProfile().catch(() => false);
    // The services are started before the splash is drawn: its window took
    
    // import is most of a launch.
    // Started at login to be ready in the background (./prelaunch.ts): the
    // services only, no window and no Dock icon until the app is opened.
    const background = startedInBackground();
    // Started by an editor host's link alone: quits once unused (./editor-host-launch.ts).
    if (startedForEditorHost()) {
      editorHostKeepAlive.begin();
      watchEditorHostIdle();
      console.log("[classic] started for an editor host: in the background, no window");
    }
    if (background && process.platform === "darwin") app.dock?.hide();
    // Windows: no window, so the tray says the app is there (and quits it).
    if (background && trayAvailable()) void showAppTray();
    // The window as soon as both services are spawned (making it first held
    // the API's start up by its 0.1-0.3 s), covered by its instant view
    // (./instant-view.ts: the home as it was last shown, or a double-clicked
    // deck's first slide) while the web server and the API start; its page
    // loads underneath once the web server serves. Nothing to show yet (a
    // first launch): the splash, and the window once the web server serves,
    // as before.
    let early: ReturnType<typeof earlyWindow> = null;
    knownResolve();
    services ??= startServices(known, false);
    const servicesStarting = services.webReady;
    void services.spawned.then(() => {
      if (background) return;
      try {
        early = earlyWindow();
      } catch (error) {
        console.error(`[classic] no instant view: ${error instanceof Error ? error.message : error}`);
      }
      if (!early) showSplash();
      // A packed app's Dock and window icons come from its bundle
      // (build/classic/icon.icns, .ico); an unpacked run shows Classic's too,
      // set once the services are on their way: 0.12-0.15 s of the main
      // thread, which an unpacked launch's timing spent ahead of them.
      if (!app.isPackaged && process.platform === "darwin" && fs.existsSync(path.join(__dirname, "..", "..", PRODUCT.iconDir, "icon.png"))) {
        app.dock?.setIcon(path.join(__dirname, "..", "..", PRODUCT.iconDir, "icon.png"));
      }
    }, () => undefined);
    let failed = false;
    const couldNotStart = async (error: unknown): Promise<void> => {
      if (failed) return;
      failed = true;
      const detail = error instanceof Error ? error.message : String(error);
      console.error(`[classic] could not start: ${detail}`);
      // A dialog only for a launch the person waits for: not for the
      // login's start in the background (a modal error at login for an app
      // nobody opened; the next opening tries again and says why), nor while
      // the app quits (a service still starting ends with the quit).
      const notice = startFailureNotice({
        hidden: HIDDEN,
        quitting: leavingNow(),
        background,
        openedSince: somethingShown() || openAtReady.pending(),
      });
      if (notice === "dialog") {
        await dialog.showMessageBox({
          type: "error",
          message: say(`${appName()} 无法启动`, `${appName()} could not start`),
          detail,
        });
      }
      stopServices();
      app.quit();
    };
    try {
      // The web server only: the window is made while the API still starts.
      await servicesStarting;
    } catch (error) {
      await couldNotStart(error);
      return;
    }
    void apiStarted.catch(couldNotStart);
    // A profile fetched while the services started: the API takes it now.
    void profileRefresh.then((saved) => (saved ? reloadProfile() : undefined));
    await configureSession(session.defaultSession);
    await adoptLocaleCookie(session.defaultSession);
    followLocaleCookie(session.defaultSession);
    // The API's PDF exports, drawn by the editor in this app's Chromium (./printer.ts).
    if (printerEnabled()) void startPrinter(launch!);
    // The AI's windows checked, and shared windows' actions run, in this app's Chromium (./vibe-checker.ts).
    // In a process of its own, with the site checker's network rules (./vibe-checker-process.ts).
    if (vibeCheckerEnabled()) {
      stopVibeChecker = startVibeCheckerProcess(launch!, where.vibeRuntimeDir, where.pyodideDir, {
        onStart: (child) => {
          if (child.pid) recordProcess(launchRecordFile(), { name: "window checker", pid: child.pid, startedAt: Date.now() });
        },
        endTree: (child) => {
          // Its own Chromium's processes with it; then, should it not go on SIGTERM, a SIGKILL later.
          if (!child.pid) return;
          if (process.platform === "win32") endProcessTree({ pid: child.pid });
          else {
            child.kill();
            reapLater([{ pid: child.pid }], REAP_AFTER_MS);
          }
        },
      });
    }
    void startAgentControl(launch!);
    ready = true;
    installAppMenu();
    // The menus in the language the person switches to (../app-locale.ts).
    onAppLocaleChange(() => {
      installAppMenu();
      relabelTray(appTrayActions());
    });
    const launchDocuments = pendingAtLaunch;
    const links = linksAtLaunch;
    pendingAtLaunch = [];
    linksAtLaunch = [];
    const made = early as ReturnType<typeof earlyWindow>;
    if (made) {
      // Documents that arrived since it was made go to it too.
      const later = launchDocuments.filter((document) => !made.documents.includes(document));
      if (later.length) {
        const id = made.window.webContents.id;
        pendingByContents.set(id, [...(pendingByContents.get(id) ?? []), ...later]);
        originalsByContents.set(id, [...(originalsByContents.get(id) ?? []), ...later]);
      }
      // The home's window now takes documents: it opens them (the open page).
      const route = launchDocuments.length ? openRouteFor(launchDocuments) : made.route;
      if (!made.window.isDestroyed()) void made.window.loadURL(appUrl(route));
    } else if (launchDocuments.length) createWindow(openRouteFor(launchDocuments), launchDocuments);
    // Started in the background and opened meanwhile (the tray's Open, the
    // app's icon again, the Dock): its window now.
    else if (openAtReady.take() || !background) createWindow(HOME_ROUTE);
    // Started in the background at login: the spare home window, made once
    // the API's start has settled, as after the last window has closed. The
    // first document opened after login then goes to a loaded notebook
    // page, imported where it is, instead of a window made then that loads
    // the open route and the notebook (2-2.7 s of a first open before its
    
    else if (!editorHostKeepAlive.serving) void apiStarted.then(untilApiStartSettled).then(prepareSpare, () => undefined);
    links.forEach(handleLink);
    // LibreOffice is fetched in the background once the app is up, so it is
    
    // Not while the app runs for an editor host alone: it quits once unused, mid-download.
    setTimeout(() => {
      if (!editorHostKeepAlive.serving) prefetchLibreOffice(libreOfficeContext);
    }, 15_000);
    
    // 网页版怎么开，本地版就怎么开): a switch turned on the site, or one a
    // release adds, reaches a running app within the half hour, applied live
    // (POST /desktop/profile/reload), not at its next start only. A start
    // before the release that added 35 switches ran the evening without them.
    setInterval(() => void refreshProfile().catch(() => undefined), PROFILE_REFRESH_MS).unref();
    if (account && !process.env.MRAI_CLASSIC_TEST_AI_TOKEN) {
      // The token may have been revoked from the site meanwhile.
      void refreshAccount(cloudOrigin(), account).then(async (latest) => {
        if (latest === "offline") return;
        account = latest;
        if (latest) saveAccount(latest);
        else forgetAccount();
        await pushAccountToApi();
      });
    }
    // On macOS the app installs its updates itself (../mac-self-update.ts).
    if (app.isPackaged) {
      startUpdateChecks({ displayName: APP_NAME, macSelfInstall: true, hidden: HIDDEN, betaChannel: PRODUCT.betaChannel });
    }
  });
}
