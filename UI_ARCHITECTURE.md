# Rubberduck Editor UI: Toolbars, Module Tabs and Dock Panels

Branches: `feature/editor-productivity` (toolbars, first module tabs, dock panels) and `feature/vbetabdock-integration` (module tabs reworked after VbeTabDock v1.7.1). This document covers what the VBE allows, the design chosen, the comparison with VbeTabDock, and the limitations.

## 1. What the VBE can and cannot do

| Mechanism | Available? | Used for |
|---|---|---|
| **CommandBars**: toolbars, menus and buttons. Built-in controls are reachable by control id. | Yes. Toolbars dock and wrap, and they never overlap the editor. | Editing toolbar |
| **Tool windows** (`Windows.CreateToolWindow` hosting an ActiveX control) | Yes, with real VBE docking. The VBE docks, resizes and links them, and persists the layout in `HKCU\Software\Microsoft\VBA\7.1\Common\Dock`. Rubberduck hosts them through its COM-registered `DockableWindowHost`. | Module Tabs, Navigator, Open Modules and Activity panels |
| **Document tabs** for MDI code windows | **No.** There is no tab API, and nothing notifies about MDI child create, close, rename or activate. | Owner-drawn tab strip in a tool window, fed by polling |
| **Dock side or size of a tool window by API** | **No.** `MainWindow.LinkedWindows.Add` docks a window, but the VBE picks where (verified: at the bottom). Setting `Height` on a docked window fails with E_FAIL. Linking into the Project or Immediate frame produced an unusable layout and was rejected. | Users drag the window to the top edge once; the VBE remembers it (verified across sessions). |
| Win32 overlay windows / MDI client subclassing (VbeTabDock's approach) | Possible but fragile: z-order, DPI, focus, repaint, and the strip covers part of the editor | **Not used** |

## 2. VbeTabDock v1.7.1: feature-by-feature comparison

Its source (`src/*.cs`, `docs/ARCHITECTURE.md`, `KNOWN_LIMITATIONS.md`, `FEATURES_*.md`) was read in full. By its own documentation it was written without a compiler and never run in a real VBE, so it served as a design reference. Nothing was copied: no binaries, and no code verbatim.

| VbeTabDock feature | Rubberduck before | Decision | Result in Rubberduck |
|---|---|---|---|
| Owner-drawn tab strip (`TabStripControl`, `TabLayout`) | Toolbar of caption buttons | **Replaced** (clearly better) | `ModuleTabStrip` with a colour marker per component kind, an accented bold active tab, hover, an × on the active or hovered tab, middle-click close, tooltips (`Project.Module`), shrink-then-scroll overflow with ◀ ▶ arrows, mouse-wheel scrolling, a ▾ list of all windows, a ≡ menu, and DPI scaling. Geometry lives in `TabStripLayout` (pure and unit-tested). |
| Strip hosting: floating window or overlay on the MDI client | n/a (toolbar) | **Not adopted** | Native VBE tool window (`ModuleTabsPanel`, ClassId `7D3B1C5E-…`). It never covers code, docks like any VBE window and is persisted by the VBE. |
| Tab context menu (close, close others, close all, pin) | Partly, in the Open Modules panel | **Added to the tabs** | Right-click menu: Close, Close Other Tabs, Close All Tabs, Pin/Unpin |
| Pinned tabs | None | **Added** | Pinned tabs come first, are marked ●, cannot be closed by × or middle-click, and are skipped by Close Others / Close All |
| Recently closed list and reopen | None | **Added** | Up to 10 entries (≡ menu: Reopen Last Closed Window and the Reopen Closed Window list). A rename is not counted as a close. |
| Rename detection that keeps the tab position | Present (model) | **Reused** | `ModuleTabsModel` |
| Window tracking by polling | Present (`CodeWindowTracker`, 400 ms) | **Reused and hardened** | Skips panes that the VBE still lists after a close but that throw DISP_E_BADCALLEE (verified in Access). Before, one such pane froze every tab. |
| Accessibility | None | **New** (VbeTabDock has none) | The strip is an MSAA `PageTabList` named "Module tabs". Each tab is a `PageTab` with Name, Description, Selected, Offscreen, screen Bounds and DoDefaultAction (activate). |
| Navigator / outline, open-windows list | Navigator, Open Modules, Activity panels | **Reused** | Opened from the tab strip's ≡ menu and from Rubberduck > Windows; no duplicate panels |
| Indent / outdent / comment tools | Editing toolbar, Smart Indenter | **Reused** | Unchanged |
| Find symbol, peek definition, code outline, folders | Code Explorer (`@Folder`), Find Symbol, Peek Definition | **Reused** | Unchanged; nothing duplicated |
| Auto-hide edge bars (`AutoHideManager`) | None | **Omitted** | Fragile Win32 window management of the VBE's own tool windows; its docs list conflicts with Rubberduck and MZ-Tools |
| Standalone taskbar icon / AppUserModelID, theme registry edits | None | **Omitted** | Changes host-process identity or the user's settings; out of scope for an add-in |
| Git, AI, snippets/generators, documentation export, snapshots, plugins | None | **Omitted** | Out of scope for tabs and docking; large surfaces with no verified implementation |
| Session restore of open windows | n/a | **Omitted** | Access already restores code windows with the database |
| Navigation history (back/forward) | None | **Omitted (possible future work)** | Needs caret-position tracking, which would need a new hook |

## 3. Architecture

```
AppMenu (Rubberduck.Core)                      lifecycle: Initialize on startup, Dispose on shutdown
 ├─ RubberduckCommandBar      (existing)       parser status toolbar
 ├─ EditingCommandBar         "Rubberduck Editing"  VBE Indent/Outdent/Comment/Uncomment (by id) + Smart Indent buttons
 ├─ ICodeWindowTracker        polls VBE.CodePanes on the UI thread (WinForms timer, 400 ms) → ModuleTabsModel
 └─ ModuleTabsPanelPresenter.Show()   at startup
DockPanelPresenterBase : DockableToolwindowPresenter (native VBE tool windows)
 ├─ ModuleTabsPanel   (7D3B1C5E-…)  ModuleTabStrip; renders model.DisplayTabs on tracker.Changed
 ├─ NavigatorPanel    (5C2F1A6E-…)  members of the active module from the parser
 ├─ OpenModulesPanel  (8E4D2B19-…)  open code windows; activate / close / close others
 └─ ActivityPanel     (2A7E9C3D-…)  live, redacted Rubberduck log of this session
Rubberduck > Windows menu: Module Tabs / Navigator Panel / Open Modules Panel / Activity Panel
```

### Module Tabs
- **Model** (`ModuleTabsModel`, pure): tabs in first-seen order, renames updated in place, the active window, pinned keys (`DisplayTabs` = pinned first), and a bounded recently-closed list. Titles get the project name only when the same module name is open in several projects. The key is `module:{ProjectId}/{Component}`, because code windows report HWnd = 0 and their caption changes when maximized.
- **Tracker** (`CodeWindowTracker`): polling, `Activate` (`CodePane.Show`), `Close` (`Window.Close`), and `Reopen` (finds the component again by project id or name). A failing poll is retried on the next tick, and an unusable pane is skipped.
- **Strip input**: a left click activates. A tab closes when the button is *released* over its × (left) or over the tab (middle). Verified in Access: a window closed during the mouse-down stays open, and the dock pane may take the capture of a left press, so a short timer also watches for the release.
- **Compact drawing**: tabs use at most 30 px (DPI-scaled). When the dock area is taller, a one-line hint explains how to dock the strip at the top and make it thinner, because the VBE offers no API for that.
- **Docking**: on first show the base presenter docks every panel through `LinkedWindows.Add` (once per user; marker `%LOCALAPPDATA%\Rubberduck\DockPanels.initialized`). After that the VBE's own persisted layout applies.

### Lifecycle and isolation
- `AppMenu.Dispose` stops the tracker timer and unsubscribes events. The panel unsubscribes from the tracker, and the strip disposes its tooltip and release timer. Presenters and panels are released by the IoC container. Toolbars are `Temporary`, and any leftover bar is deleted before a bar is created.
- One add-in instance per host process: two Access sessions have independent trackers, tabs and panels (verified).
- MZ-Tools: no shared names, ids or registry keys. MZ-Tools stayed connected through all tests, including the Rubberduck reload.
- No new COM registration. The panels use Rubberduck's existing `DockableWindowHost`, so per-user (HKCU) installation is unchanged.

## 4. Limitations
- The VBE has no API to place or size a docked tool window. The first dock position is the VBE's choice (bottom); the user drags the strip to the top once, and the VBE remembers it.
- A tool window has a minimum height chosen by the VBE. The tab row is drawn compactly and the rest of the window shows the docking hint.
- Polling granularity: tab state follows mouse or keyboard changes within about 0.4 s.
- No drag-to-reorder of tabs, and no tab state persisted across sessions (pins and the recently-closed list last for the session).
- The managed UI Automation client shows the strip as a plain pane (it applies its own WinForms proxy). MSAA clients (screen readers using IAccessible) see the tabs, and that is what the UI test reads.

## 5. Verification
See `BUILD_REPORT.md` for build, unit and real-Access UI results, and `docs/screenshots/` for the integrated UI captured from Access 64-bit with MZ-Tools loaded.
