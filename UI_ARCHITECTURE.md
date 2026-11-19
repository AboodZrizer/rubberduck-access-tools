# Rubberduck Editor UI: Toolbars, Module Tabs and Dock Panels

Branch `feature/editor-productivity`. This document explains what the VBE allows, the design chosen, and its limitations.

## 1. What the VBE can and cannot do

The VBE predates tabbed documents and modern docking.

| Mechanism | Available? | Used for |
|---|---|---|
| **CommandBars** (`VBE.CommandBars`): toolbars, menus, buttons; built-in controls can be copied by control id | Yes, fully supported. Toolbars dock top/bottom/left/right or float, wrap when space runs out, and never overlap the code editor. | Editing toolbar, Module Tabs toolbar |
| **Tool windows** (`VBE.Windows.CreateToolWindow`) hosting an ActiveX control | Yes, real VBE docking. The VBE docks, resizes, links (tabbed tool windows) and remembers position per ClassId GUID. Rubberduck already uses this through its COM-registered `DockableWindowHost`. | Navigator, Open Modules, Activity panels |
| **Document tabs** for MDI code windows | **No.** No API, no tab control, no notification for MDI child activation. | Approximated with a toolbar of caption buttons |
| **Programmatic initial dock side** for a tool window | **No supported API.** The VBE decides the first placement and then remembers whatever the user chooses. | Documented limitation |
| Win32 overlays / subclassing the MDI client (VbeTabDock approach) | Possible but fragile: z-order, DPI, focus and repaint issues, and it covers part of the editor | **Not used** |

### VbeTabDock (previous tool) inspection
The source folder (`F:\ext\VbeTabDock`) and zips no longer exist. Only the compiled add-in remains (`%LOCALAPPDATA%\VbeTabDock\bin\VbeTabDock.dll`, COM-registered in HKCU, not enabled as a VBE add-in). Reflection over its metadata (types and member signatures only, no code copied) shows its design:
- **Tabs:** an owner-drawn WinForms `TabStripControl` in a floating tool window, overlaid on top of the MDI client (`TabStripPlacement.Floating/OverlayTop`), repositioned by a polling `Tick`.
- **Tracking:** `VbeWindowHost` finds the MDI client and the active code window (`WM_MDIGETACTIVE`) and closes windows with `WM_CLOSE`.
- **Panels and edge bars:** `PaneDock Left/Right/Floating` panels and `AutoHideManager`/`EdgeBarItem` (`EdgeSide Left/Right/Bottom`), which manage the VBE's own tool windows.

Rubberduck keeps VbeTabDock's workflow (tabs plus left/right/bottom panels, poll-based tracking) but uses only native VBE mechanisms, so nothing overlays the editor.

## 2. Architecture

```
AppMenu (Rubberduck.Core)                      lifecycle: Initialize on startup, Dispose on shutdown
 ├─ RubberduckCommandBar      (existing)       parser status toolbar
 ├─ EditingCommandBar         "Rubberduck Editing"
 │    ├─ VBE built-in controls (by id): Indent, Outdent, Comment Block, Uncomment Block
 │    └─ Rubberduck buttons: Smart Indent procedure, Smart Indent module, add '@NoIndent
 ├─ ModuleTabsCommandBar      "Rubberduck Module Tabs"   one caption button per open code window + close-active button
 └─ ICodeWindowTracker        polls VBE.CodePanes on the UI thread (WinForms timer, 400 ms) → ModuleTabsModel
DockableToolwindowPresenter (existing infrastructure, native VBE tool windows)
 ├─ NavigatorPanel    (ClassId 5C2F1A6E-…)  members of the active module from the parser; click = go to member
 ├─ OpenModulesPanel  (ClassId 8E4D2B19-…)  open code windows; activate / close / close others
 └─ ActivityPanel     (ClassId 2A7E9C3D-…)  live, redacted Rubberduck log of this session (RecentLogEntries)
Rubberduck > Windows menu: Navigator Panel / Open Modules Panel / Activity Panel
```

### Editing toolbar
- The built-in controls are copies of the VBE's own controls (`Controls.Add(Type, Id, Temporary:=True)` through the new `ICommandBarControls.AddBuiltIn`). The VBE keeps handling their icon, enabled state (no code pane or no selection means disabled), execution and **undo**. Rubberduck does not reimplement them.
- The Rubberduck buttons wrap the existing `IndentCurrentProcedureCommand`, `IndentCurrentModuleCommand` and `NoIndentAnnotationCommand` (no duplicate command code). Their enabled state is re-evaluated on parser state and selection changes through each command's own `CanExecute` (active code pane / selected module).
- Icons: original 16×16 drawings generated at runtime (`ToolbarIcons`); no external or MZ-Tools assets.

### Module Tabs
- `ModuleTabsModel` (pure logic, unit-tested) keeps tabs in first-seen order. New windows are appended, closed windows removed, renames update in place, and the active window is marked. Titles are qualified with the project name only when the same module name is open in several projects.
- `CodeWindowTracker` polls `VBE.CodePanes` plus `VBE.ActiveCodePane` every 400 ms on the UI thread (a few COM calls per open window). Polling instead of hooks: the VBE raises no event for MDI child create, close, rename or activate, and polling needs nothing to unhook. Clicking a tab calls `CodePane.Show()`.
- The toolbar is rebuilt only when tabs or titles change; activation changes just toggle button `State` (pressed = active).

### Dock panels
- Each panel is a WinForms `UserControl` in a native tool window via Rubberduck's existing `DockableWindowHost` (already COM-registered by the installer, so no new registration, HKCU or HKLM). The VBE persists dock position and size per ClassId.
- Panels are hidden on first start and opened from **Rubberduck > Windows**. Event subscriptions are released when the panels are disposed at shutdown.

### Lifecycle and isolation
- Every toolbar is created `Temporary` (not written to the user's VBE toolbar customizations). Before creating a bar, any leftover custom bar with the same name is deleted, so there are no duplicates after reconnecting the add-in.
- On shutdown `AppMenu.Dispose` stops the tracker timer, unsubscribes events and deletes the bars. Presenters and panels are disposed by the IoC container.
- One add-in instance per host process: two Access sessions have independent trackers, toolbars and panels.
- MZ-Tools: no shared names, ids or registry keys. MZ-Tools' toolbars and registration are not touched.

## 3. Limitations
- Tabs are toolbar buttons, not true document tabs: no drag-to-reorder, no per-tab close glyph (the `×` button closes the active window, and the Open Modules panel closes any window). With many windows the toolbar wraps (or shows the VBE overflow chevron when docked in one row).
- Polling granularity: tab state updates within about 0.4 s of a change made with the mouse or keyboard.
- Initial dock side of the panels is chosen by the VBE (typically floating on first show). Once the user docks them, the VBE remembers the position.
- The Navigator shows parser data: after edits it reflects the last parse (Rubberduck > Refresh).

## 4. Verification
See `BUILD_REPORT.md` (UI integration results) and the screenshots in `docs/screenshots/`.
