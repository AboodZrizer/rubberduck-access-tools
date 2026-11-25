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
| Strip hosting: floating window or overlay on the MDI client | n/a (toolbar) | **Improved** | A child window of the VBE in a strip **reserved directly above the code area** (the MDI client is narrowed by one tab row). No caption bar, no docking step, exact height, and it never covers code. A first version used a VBE tool window, but those always have a caption bar and the VBE gives them a minimum height; replaced after user feedback. |
| Tab context menu (close, close others, close all, pin) | Partly, in the Open Modules panel | **Added to the tabs** | Right-click menu: Close, Close Other Tabs, Close All Tabs, Pin/Unpin |
| Pinned tabs | None | **Added** | Pinned tabs come first, are marked ●, cannot be closed by × or middle-click, and are skipped by Close Others / Close All |
| Recently closed list and reopen | None | **Added** | Up to 10 entries (≡ menu: Reopen Last Closed Window and the Reopen Closed Window list). A rename is not counted as a close. |
| Rename detection that keeps the tab position | Present (model) | **Reused** | `ModuleTabsModel` |
| Window tracking by polling | Present (`CodeWindowTracker`, 400 ms) | **Reused and hardened** | Skips panes that the VBE still lists after a close but that throw DISP_E_BADCALLEE (verified in Access). Before, one such pane froze every tab. |
| Accessibility | None | **New** (VbeTabDock has none) | The strip is an MSAA `PageTabList` named "Module tabs". Each tab is a `PageTab` with Name, Description, Selected, Offscreen, screen Bounds and DoDefaultAction (activate). |
| Navigator / outline, open-windows list | Navigator, Open Modules, Activity panels | **Reused** | Opened from the tab strip's ≡ menu and from Rubberduck > Windows; no duplicate panels |
| Indent / outdent / comment tools | Editing toolbar, Smart Indenter | **Reused** | Unchanged |
| Find symbol, peek definition, code outline, folders | Code Explorer (`@Folder`), Find Symbol, Peek Definition | **Reused** | Unchanged; nothing duplicated |
| Auto-hide edge bars (`AutoHideManager`, `EdgeBarForm`) | None | **Added, improved** | Visual Studio-style edge bars with vertical tabs (`EdgeBar`), and a real **flyout**: the window floats against its bar over the code and collapses when the focus moves elsewhere in the VBE. VbeTabDock re-shows the window in its docked slot, which re-lays out the VBE and could squeeze the code area (tried and rejected here). Its bars are top-level forms overlaying the code; Rubberduck's are child windows of the VBE in space taken from the code area, so they never cover code. VBE windows (Project, Properties, Immediate, Locals, Watches) and Rubberduck panels (Code Explorer, Navigator, Open Modules, Activity) are supported. |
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
 ├─ ModuleTabsPanelPresenter.Show()   at startup: hands the tab panel to the layout manager (strip above the code)
 └─ IAutoHideManager.Start()          edge bars (EdgeBar, child windows of the VBE) + flyouts of auto-hidden windows
DockPanelPresenterBase : DockableToolwindowPresenter (native VBE tool windows)
 (ModuleTabsPanel: ModuleTabStrip, renders model.DisplayTabs on tracker.Changed; hosted by VbeChildHost above the code, not a tool window)
 ├─ NavigatorPanel    (5C2F1A6E-…)  members of the active module from the parser
 ├─ OpenModulesPanel  (8E4D2B19-…)  open code windows; activate / close / close others
 └─ ActivityPanel     (2A7E9C3D-…)  live, redacted Rubberduck log of this session
Rubberduck > Windows menu: Module Tabs (show/hide the strip) / Navigator Panel / Open Modules Panel / Activity Panel
```

### Module Tabs
- **Model** (`ModuleTabsModel`, pure): tabs in first-seen order, renames updated in place, the active window, pinned keys (`DisplayTabs` = pinned first), and a bounded recently-closed list. Titles get the project name only when the same module name is open in several projects. The key is `module:{ProjectId}/{Component}`, because code windows report HWnd = 0 and their caption changes when maximized.
- **Tracker** (`CodeWindowTracker`): polling, `Activate` (`CodePane.Show`), `Close` (`Window.Close`), and `Reopen` (finds the component again by project id or name). A failing poll is retried on the next tick, and an unusable pane is skipped.
- **Strip input**: a left click activates. A tab closes when the button is *released* over its × (left) or over the tab (middle). Verified in Access: a window closed during the mouse-down stays open, and the dock pane may take the capture of a left press, so a short timer also watches for the release.
- **Placement**: the strip is one tab row (30 px at 96 DPI) directly above the code area, in space taken from the MDI client by the code-area layout manager (`AutoHideManager`, which also places the edge bars). Usage help is behind the **?** button (tooltip on hover, balloon on click). Rubberduck > Windows > Module Tabs shows or hides it, and the choice is remembered (`TabsVisible` in `AutoHide.xml`).
- **Open Modules panel**: Close, Close others, the Delete key and a row context menu (Go to window / Close / Close others). Closing runs after the click has been processed (verified: a code window closed from inside a tool window's click handling stays open, which is why both buttons did nothing before), and the focus returns to the list so several windows can be closed in a row.
- **Docking**: on first show the base presenter docks every panel through `LinkedWindows.Add` (once per user; marker `%LOCALAPPDATA%\Rubberduck\DockPanels.initialized`). After that the VBE's own persisted layout applies.

### Auto-hide (edge bars and flyouts)
- `AutoHideManager` (timer, 150 ms, UI thread): finds each window (VBE windows by `Window.Type`, never by localized caption; Rubberduck panels through their presenters). It **engages** an enabled window by undocking it once (`LinkedWindows.Remove`, verified to give a `VBFloatingPalette` owned by the VBE) and hiding it.
- **Space**: `AutoHideLayout.Reserve` narrows the VBE's MDI client by one bar thickness per occupied side and places an `EdgeBar` (a child window of the VBE main window) in that strip. When the VBE lays out its windows again, the reservation is re-applied on the next tick.
- **Flyout**: clicking a tab (or showing the window any other way, e.g. Rubberduck > Windows) places it against its bar over the code: full height on the left and right, full width at the bottom, a third of the code area by default, the user's last size afterwards. The visible frame is measured and the placement corrected, because the VBE's Left/Top are not plain screen coordinates and Windows adds invisible borders.
- **Collapse**: when the keyboard focus moves to another part of the VBE (code, another tool window), on a second click on its tab, or from the tab's menu. Not while a menu, a drag or a modal dialog is active, and not when the focus goes to another application.
- **Settings**: Auto Hide submenu of the strip's ≡ menu (per window, checkable) and the right-click menu of an edge tab (Show/Hide, Dock = turn off, Move to Left/Right/Bottom Edge). Stored per user in `%APPDATA%\Rubberduck\AutoHide.xml` (atomic write; no registry). Defaults: Navigator and Open Modules on the right, Activity at the bottom; VBE windows and Code Explorer stay docked until chosen.
- **Restore**: turning auto-hide off, a long series of failures, and disconnect/shutdown all dock the windows back, restore their visibility and give the code area its space back.

### Lifecycle and isolation
- `AppMenu.Dispose` stops the tracker timer and unsubscribes events. The panel unsubscribes from the tracker, and the strip disposes its tooltip and release timer. Presenters and panels are released by the IoC container. Toolbars are `Temporary`, and any leftover bar is deleted before a bar is created.
- One add-in instance per host process: two Access sessions have independent trackers, tabs and panels (verified).
- MZ-Tools: no shared names, ids or registry keys. MZ-Tools stayed connected through all tests, including the Rubberduck reload.
- No new COM registration. The panels use Rubberduck's existing `DockableWindowHost`, so per-user (HKCU) installation is unchanged.

## 4. Limitations
- The VBE has no API to place or size a docked tool window, which is why the tab strip is not one: it is a child window in space reserved above the code. Rubberduck's other panels remain VBE tool windows (docked where the VBE chooses, or auto-hidden to an edge bar).
- Auto-hide: the flyout is a VBE floating tool window with the VBE's own caption bar (no slide animation). Turning auto-hide off docks the window again where the VBE chooses. While auto-hide is on, the code area is narrowed by one bar thickness (24 px at 96 DPI) on each side that has tabs.
- Polling granularity: tab state follows mouse or keyboard changes within about 0.4 s.
- No drag-to-reorder of tabs, and no tab state persisted across sessions (pins and the recently-closed list last for the session).
- The managed UI Automation client shows the strip as a plain pane (it applies its own WinForms proxy). MSAA clients (screen readers using IAccessible) see the tabs, and that is what the UI test reads.

### Toolbar placement
- Rubberduck's toolbars are created `Temporary` (nothing written into the user's VBE toolbar customizations), so the VBE forgets where they were. As in VbeTabDock (`VbeToolbar.ReadPosition/RestorePosition`), the edge, row and offset (or floating position) and visibility of each bar are saved per user in `%APPDATA%\Rubberduck\CommandBars.xml`. Improvement over VbeTabDock: all bars are snapshotted **before** any is removed (removing one moves the others), and they are restored once all exist, in saved row order.

### Long operations
- `IProgressRunner` runs a long operation on the VBE thread (VBE COM objects are single-threaded) while the VBE and host main windows are disabled, so Windows discards all mouse and keyboard input to them. A progress window (current item, bar, count, Cancel) appears after 0.3 s, so short runs do not flash it. Between items only the progress window can be used (Cancel stops at the next item), and input is re-enabled in a `finally` block. Used by Smart Indenter > Current Project (module by module). Every run is logged with its duration.

### Further modernization
- See [docs/EDITOR_MODERNIZATION_STUDY.md](docs/EDITOR_MODERNIZATION_STUDY.md): options from object-model features to code-window overlays, an external-editor/language-server middleware and an embedded editor, and why patching VBA's binaries is rejected.

## 5. Verification
See `BUILD_REPORT.md` for build, unit and real-Access UI results, and `docs/screenshots/` for the integrated UI captured from Access 64-bit with MZ-Tools loaded.

## Tools menu, search and navigation

Editing toolbar: Search symbols, Back, Forward. The Rubberduck menu is ordered by topic (`ToolTopics`, `ToolTopicMenu`); the "Rubberduck Code Tools" toolbar (`CodeToolsMenuContent`) has the topics Code, Quality, Access and AI. Windows of tools derive from `ToolForm`. They are built from every
`ICodeToolSet` (`Rubberduck.Core/CodeTools`): editing, analysis, Access, database, SQL, worker. Test reports and the test database module are in the Unit Tests menu. Templates: `TemplateWords` lists every word with its meaning for the template editor. Pure text logic is in
`VbaCode.cs` / `AccessText.cs` (tests: category `CodeTools`); Access objects are reached late-bound through `IHostApplicationObject`.
Navigation goes through the VBE, so it works before the first parse. Real-Access test of export, import, schema and control
rename: `development/Test-AccessTools.ps1`.

`Rubberduck.Worker.exe` runs external database reads (always rolled back) and duplicate detection. The add-in creates a
random-named pipe for the current user only and accepts only the process it started. Connection strings are neither stored nor logged.

## Code completion

`BlockCompletionHandler` and `CommentContinuationHandler` are ordinary auto-complete handlers. `CodeCompletionController` adds Tab
snippets and the list of Access names. It uses a WH_KEYBOARD hook on the VBE thread (Tab, Esc and the arrows have to be seen before
the VBE), changes code only after the hook returned, and shows `CompletionPopup`, which never takes the focus. `NameRequest` (pure,
tested) decides from the text what fits; `AccessNames` reads the names and keeps them 60 seconds. Open forms are read directly,
never exported (that could ask to save). Settings: `AutoCompleteSettings.Completion`, on by default.
Live test: `development/Test-Completion.ps1`. It must not tap Alt while the VBE is in front: that opens the menu bar.
