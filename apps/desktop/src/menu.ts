/*!
 * MR Office - https://mroffice.ai
 * Copyright (C) 2026 MRNote. SPDX-License-Identifier: AGPL-3.0-only
 * Licensed under the GNU AGPL v3 with the additional terms in NOTICE.md.
 */
/**
 * The app's menus.
 *
 * Keys reach the page first, as in Chrome: a shortcut the page handles (and
 * calls preventDefault on) never reaches the menu, and one it leaves alone
 * runs the menu item. So the editors keep their own Undo/Redo, clipboard and
 * zoom, and a plain text field still gets the system's.
 *
 * - Cut, Copy, Paste, Select All: the standard roles (on macOS nothing else
 *   copies; Chrome's own Edit menu does the same).
 * - Undo, Redo: pressed on the keyboard and left by the page, the native
 *   undo of the focused field (what Chrome's menu does); chosen with the
 *   mouse, the shortcut is sent to the page, so an editor's own history
 *   answers exactly as if the keys had been pressed.
 * - Actual Size, Zoom In, Zoom Out: the page's zoom, only when the page does
 *   not use the keys itself (the editors zoom their canvas).
 */

import { app, BrowserWindow, Menu, shell, type KeyboardEvent, type MenuItemConstructorOptions, type WebContents } from "electron";

import { APP_DISPLAY_NAME } from "./brand";
import { appSpeaksChinese } from "./app-locale";
import { ut } from "./update-text";
import { isAppUrl } from "./navigation";

/** The online app's tabs (./shell-window.ts); the classic app has none. */
export interface TabActions {
  newTab(window: BrowserWindow | null): void;
  closeTab(window: BrowserWindow): void;
  reopenClosedTab(window: BrowserWindow | null): void;
  /** Cmd+1..8: that tab, Cmd+9: the last. */
  selectTab(window: BrowserWindow, number: number): void;
  stepTab(window: BrowserWindow, delta: 1 | -1): void;
  back(window: BrowserWindow): void;
  forward(window: BrowserWindow): void;
}

export interface MenuActions {
   
  readonly tabs?: TabActions;
  /** The page a window's commands act on (its selected tab); absent: the window's own page. */
  pageOf?(window: BrowserWindow): WebContents;
  readonly origin: string;
  /** The URL a route of the app is loaded at (the classic app's: in the
   * pages' language and surface); absent: the origin and the route. */
  pageUrl?(route: string): string;
  newWindow(route: string): void;
  checkForUpdates(): void;
  /** The name in the app menu (MR Note Classic names itself). */
  readonly appName?: string;
  /** Help ▸ Open in Browser: the online app only (the classic app's pages
   * are its own, on this computer). */
  readonly openInBrowser?: boolean;
  /** Extra Help items (the classic app's license and source). */
  readonly helpItems?: MenuItemConstructorOptions[];
  /** Items under Settings (the app menu on macOS, File elsewhere): the
   * classic app's "ready in the background at login". */
  readonly appItems?: MenuItemConstructorOptions[];
}

type Modifier = "meta" | "control" | "shift";

function sendShortcut(contents: WebContents, keyCode: string, modifiers: Modifier[]): void {
  contents.sendInputEvent({ type: "keyDown", keyCode, modifiers });
  contents.sendInputEvent({ type: "keyUp", keyCode, modifiers });
}

/** Undo / Redo: native for a key the page left, the page's own for a click. */
function historyItem(
  label: string,
  accelerator: string,
  shortcut: { keyCode: string; modifiers: Modifier[] },
  native: (contents: WebContents) => void,
  pageOf: (window: BrowserWindow) => WebContents,
): MenuItemConstructorOptions {
  return {
    label,
    accelerator,
    click: (_item, base, event: KeyboardEvent | undefined) => {
      const window = base instanceof BrowserWindow ? base : BrowserWindow.getFocusedWindow();
      if (!window) return;
      const contents = pageOf(window);
      if (event?.triggeredByAccelerator) native(contents);
      else sendShortcut(contents, shortcut.keyCode, shortcut.modifiers);
    },
  };
}

/** A menu item acting on the window it was chosen in (or the focused one). */
function onWindow(run: (window: BrowserWindow) => void) {
  return (_item: unknown, base: unknown) => {
    const window = base instanceof BrowserWindow ? base : BrowserWindow.getFocusedWindow();
    if (window && !window.isDestroyed()) run(window);
  };
}

/** Chrome's zoom step (Electron's zoomIn / zoomOut roles), on the page rather than the focused contents. */
function zoomBy(contents: WebContents, delta: number): void {
  const level = Math.max(-8, Math.min(9, contents.getZoomLevel() + delta));
  contents.setZoomLevel(level);
}

export function buildMenu(actions: MenuActions): Menu {
  const zh = appSpeaksChinese();
  const label = (zhText: string, enText: string) => (zh ? zhText : enText);
  const mac = process.platform === "darwin";
  const mod: Modifier = mac ? "meta" : "control";
  const name = actions.appName ?? APP_DISPLAY_NAME;
  const pageOf = actions.pageOf ?? ((window: BrowserWindow) => window.webContents);
  const tabs = actions.tabs;
  const checkForUpdates: MenuItemConstructorOptions = {
    // The update dialogs name it in their own language (update-text.ts).
    label: ut("menuCheck"),
    click: () => actions.checkForUpdates(),
  };
  const settings: MenuItemConstructorOptions = {
    label: label("设置…", "Settings…"),
    accelerator: "CmdOrCtrl+,",
    click: (_item, base) => {
      const window = base instanceof BrowserWindow ? base : null;
      if (window) void pageOf(window).loadURL(actions.pageUrl ? actions.pageUrl("/app/settings") : `${actions.origin}/app/settings`).catch(() => undefined);
      else actions.newWindow("/app/settings");
    },
  };

  const template: MenuItemConstructorOptions[] = [];
  if (mac) {
    template.push({
      label: name,
      submenu: [
        { role: "about", label: label(`关于 ${name}`, `About ${name}`) },
        checkForUpdates,
        { type: "separator" },
        settings,
        ...(actions.appItems ?? []),
        { type: "separator" },
        { role: "services", label: label("服务", "Services") },
        { type: "separator" },
        { role: "hide", label: label(`隐藏 ${name}`, `Hide ${name}`) },
        { role: "hideOthers", label: label("隐藏其他", "Hide Others") },
        { role: "unhide", label: label("全部显示", "Show All") },
        { type: "separator" },
        { role: "quit", label: label(`退出 ${name}`, `Quit ${name}`) },
      ],
    });
  }
  template.push(
    {
      label: label("文件", "File"),
      submenu: [
        ...(tabs
          ? [
              {
                label: label("新建标签页", "New Tab"),
                accelerator: "CmdOrCtrl+T",
                click: (_item, base) => tabs.newTab(base instanceof BrowserWindow ? base : BrowserWindow.getFocusedWindow()),
              } as MenuItemConstructorOptions,
            ]
          : []),
        {
          label: label("新建窗口", "New Window"),
          accelerator: "CmdOrCtrl+Shift+N",
          click: () => actions.newWindow("/app"),
        },
        ...(tabs
          ? [
              { type: "separator" } as MenuItemConstructorOptions,
              {
                label: label("重新打开关闭的标签页", "Reopen Closed Tab"),
                accelerator: "CmdOrCtrl+Shift+T",
                click: (_item, base) => tabs.reopenClosedTab(base instanceof BrowserWindow ? base : BrowserWindow.getFocusedWindow()),
              } as MenuItemConstructorOptions,
            ]
          : []),
        { type: "separator" },
        ...(mac ? [] : [settings, ...(actions.appItems ?? []), { type: "separator" } as MenuItemConstructorOptions]),
        ...(tabs
          ? [
              { label: label("关闭标签页", "Close Tab"), accelerator: "CmdOrCtrl+W", click: onWindow((window) => tabs.closeTab(window)) },
              { role: "close", label: label("关闭窗口", "Close Window"), accelerator: "CmdOrCtrl+Shift+W" },
            ] as MenuItemConstructorOptions[]
          : mac
            ? [{ role: "close", label: label("关闭窗口", "Close Window") } as MenuItemConstructorOptions]
            : []),
        ...(mac ? [] : [{ role: "quit", label: label("退出", "Exit") } as MenuItemConstructorOptions]),
      ],
    },
    {
      label: label("编辑", "Edit"),
      submenu: [
        historyItem(label("撤销", "Undo"), "CmdOrCtrl+Z", { keyCode: "Z", modifiers: [mod] }, (contents) => contents.undo(), pageOf),
        historyItem(
          label("重做", "Redo"),
          mac ? "Shift+CmdOrCtrl+Z" : "Ctrl+Y",
          { keyCode: mac ? "Z" : "Y", modifiers: mac ? [mod, "shift"] : [mod] },
          (contents) => contents.redo(),
          pageOf,
        ),
        { type: "separator" },
        { role: "cut", label: label("剪切", "Cut") },
        { role: "copy", label: label("拷贝", "Copy") },
        { role: "paste", label: label("粘贴", "Paste") },
        { role: "selectAll", label: label("全选", "Select All") },
      ],
    },
    {
      label: label("显示", "View"),
      submenu: [
        ...(tabs
          ? ([
              { label: label("后退", "Back"), accelerator: "CmdOrCtrl+[", click: onWindow((window) => tabs.back(window)) },
              { label: label("前进", "Forward"), accelerator: "CmdOrCtrl+]", click: onWindow((window) => tabs.forward(window)) },
              { type: "separator" },
              { label: label("重新载入", "Reload"), accelerator: "CmdOrCtrl+R", click: onWindow((window) => pageOf(window).reload()) },
              ...(app.isPackaged
                ? []
                : [{ label: "Toggle Developer Tools", accelerator: mac ? "Alt+Cmd+I" : "Ctrl+Shift+I", click: onWindow((window) => pageOf(window).toggleDevTools()) }]),
              { type: "separator" },
              // The page's zoom (the site's origin shares one, as in a browser).
              { label: label("实际大小", "Actual Size"), accelerator: "CmdOrCtrl+0", click: onWindow((window) => pageOf(window).setZoomLevel(0)) },
              { label: label("放大", "Zoom In"), accelerator: "CmdOrCtrl+=", click: onWindow((window) => zoomBy(pageOf(window), 0.5)) },
              { label: label("缩小", "Zoom Out"), accelerator: "CmdOrCtrl+-", click: onWindow((window) => zoomBy(pageOf(window), -0.5)) },
            ] as MenuItemConstructorOptions[])
          : ([
              { role: "reload", label: label("重新载入", "Reload") },
              ...(app.isPackaged ? [] : [{ role: "toggleDevTools" } as MenuItemConstructorOptions]),
              { type: "separator" },
              { role: "resetZoom", label: label("实际大小", "Actual Size") },
              { role: "zoomIn", label: label("放大", "Zoom In"), accelerator: "CmdOrCtrl+=" },
              { role: "zoomOut", label: label("缩小", "Zoom Out") },
            ] as MenuItemConstructorOptions[])),
        { type: "separator" },
        { role: "togglefullscreen", label: label("进入全屏幕", "Toggle Full Screen") },
      ],
    },
    tabs
      ? {
          role: "windowMenu",
          label: label("窗口", "Window"),
          submenu: [
            { role: "minimize", label: label("最小化", "Minimize") },
            { role: "zoom", label: label("缩放", "Zoom") },
            { type: "separator" },
            { label: label("选择下一个标签页", "Select Next Tab"), accelerator: "Ctrl+Tab", click: onWindow((window) => tabs.stepTab(window, 1)) },
            { label: label("选择上一个标签页", "Select Previous Tab"), accelerator: "Ctrl+Shift+Tab", click: onWindow((window) => tabs.stepTab(window, -1)) },
            
            // listed only off macOS, where hidden items' keys do not work.
            ...(mac
              ? [
                  { label: label("选择下一个标签页", "Select Next Tab"), accelerator: "Cmd+Shift+]", visible: false, click: onWindow((window) => tabs.stepTab(window, 1)) },
                  { label: label("选择上一个标签页", "Select Previous Tab"), accelerator: "Cmd+Shift+[", visible: false, click: onWindow((window) => tabs.stepTab(window, -1)) },
                ]
              : []),
            ...[1, 2, 3, 4, 5, 6, 7, 8, 9].map(
              (number) =>
                ({
                  label: number === 9 ? label("最后一个标签页", "Last Tab") : label(`标签页 ${number}`, `Tab ${number}`),
                  accelerator: `CmdOrCtrl+${number}`,
                  visible: !mac,
                  click: onWindow((window) => tabs.selectTab(window, number)),
                }) as MenuItemConstructorOptions,
            ),
            { type: "separator" },
            ...(mac ? [{ role: "front", label: label("前置全部窗口", "Bring All to Front") } as MenuItemConstructorOptions] : []),
          ] as MenuItemConstructorOptions[],
        }
      : { role: "windowMenu", label: label("窗口", "Window") },
    {
      role: "help",
      label: label("帮助", "Help"),
      submenu: [
        ...(actions.openInBrowser === false
          ? []
          : [
              {
                label: label("在浏览器中打开", "Open in Browser"),
                click: (_item, base) => {
                  const url = base instanceof BrowserWindow ? pageOf(base).getURL() : actions.origin;
                  void shell.openExternal(isAppUrl(url, actions.origin) ? url : actions.origin);
                },
              } as MenuItemConstructorOptions,
            ]),
        ...(actions.helpItems ?? []),
        ...(mac ? [] : [{ type: "separator" } as MenuItemConstructorOptions, checkForUpdates]),
      ],
    },
  );
  return Menu.buildFromTemplate(template);
}
