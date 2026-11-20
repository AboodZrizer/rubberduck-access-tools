# Modernizing the VBA Editor: Feasibility Study

Branch `feature/vbetabdock-integration`. This study looks at how far the VBA editor (VBE 7.1, as hosted by Access and Excel 64-bit) can be modernized, from supported add-in techniques up to replacing the editor or modifying VBA's files. Each option is judged against this project's constraints:

- Access/Excel **64-bit**.
- **Per-user** installation without administrator rights.
- **MZ-Tools coexistence**.
- Survival across **Office updates**.
- No damage to the user's VBA projects.

Facts marked *(verified)* were checked on this machine (Access 2024 x64, VBE 7.1); the rest is design analysis.

## 1. What the VBE is made of

| Part | Facts | Consequence |
|---|---|---|
| Engine | `VBE7.DLL`, `VBEUI.DLL` and `VBEUIRES.DLL` in the Office-managed `...\Microsoft Shared\VBA\VBA7.1` folder *(verified)*. They are signed Microsoft binaries, replaced by Office updates. | They cannot be changed (see §3.H). |
| Code window | An MDI child of class `VbaWindow` under `MDIClient`. **The code text is drawn directly in the `VbaWindow` client area.** Its only children are 4 `ScrollBar`s, the 2 procedure `ComboBox`es and the split bar (`ObtbarWndClass`) *(verified)*. `CodePane.Window.HWnd` returns 0 *(verified)*. | There is no edit control to restyle. Visual extras mean painting on top of the VBE's own painting (§3.D). |
| Object model | `CodeModule` (read and replace lines), `CodePane` (`TopLine`, `CountOfVisibleLines`, selection; *verified*), `Windows`, `LinkedWindows`, `CommandBars`, add-in events. There are no events for typing, scrolling, caret moves or window activation. | Everything dynamic is polling or Win32 hooks. |
| Options | `HKCU\Software\Microsoft\VBA\7.1\Common`: `CodeForeColors`/`CodeBackColors` are **indices into a fixed 16-colour palette** (`1 0 5 0 1 9 11 15 ...` *verified*), plus `FontFace`, `FontHeight` (this user: `Kawkab Mono Bold`, 10 pt *verified*), the `Dock` layout blob, and the `UI` toolbar blob. The VBE reads them at start-up and writes them back on exit. | Theming via the registry is limited to 16 colours per token class and must be done while the VBE is closed. |
| Shared state | Access and Excel use the **same** `VBA\7.1\Common` key: one layout and one set of options for every host (all hosts read and write this one per-user key). | Any registry-level change affects every Office host. |

## 2. What this branch already does (supported techniques)

- **Object-model add-in:** commands, the Editing toolbar, the Navigator, Open Modules and Activity panels, Smart Indenter, inspections and refactorings.
- **Win32 chrome around the code area:** the **module tab strip** sits directly above the code, and **edge bars with flyouts** sit at the sides. Both are child windows of the VBE in space taken from the MDI client, so they never cover code and are restored on unload.
- **Toolbar placement memory:** the position of Rubberduck's toolbars is remembered between sessions.
- **Progress for long operations:** long operations show progress and lock input, so the user cannot edit while Rubberduck rewrites code.

These leave the VBE's own behaviour untouched, which is why they are safe with MZ-Tools and Office updates.

## 3. Options, from least to most invasive

### A. More add-in features through the object model (low risk)
Examples: go-to-definition and back/forward history; quick open (Ctrl+P-style module and member search); code snippets; bookmarks across modules; "recent locations"; better Find/Replace across projects; on-demand formatting (the indenter, attribute cleanup).

- **Gains:** productivity; nothing visual inside the code text.
- **Risk:** low.
- **Verdict:** keep doing; history and quick open are the most requested.

### B. Theme presets through the VBE's registry options (low risk, limited)
Ship named presets (light, dark, high contrast) that write `CodeForeColors`, `CodeBackColors`, `FontFace` and `FontHeight`. The presets would be:
- applied by a small per-user tool **while no Office host is running**, because the VBE overwrites the values on exit;
- backed up first, with one-click restore.

- **Gains:** a consistent editor colour scheme in two clicks.
- **Limits:** only the VBE's 16 fixed colours; nothing for the VBE's menus, tool windows or scrollbars; affects Access and Excel alike.
- **Verdict:** worth doing as a separate opt-in tool, never automatically.

### C. Restyling the VBE chrome (menus, toolbars, tool windows, scrollbars)
Office command bars and the VBE's tool windows paint with system colours. A real dark chrome would need either:
- **(a)** hooking `GetSysColor`/`GetSysColorBrush` for the VBE's DLLs (import-table patching in-process), or
- **(b)** owner-drawing foreign windows.

Both are fragile, can be flagged by antivirus or by Office's own integrity checks, and change behaviour for *every* window of the host process (Access forms too).

- **Verdict:** experimental opt-in at most, behind a kill switch, and only after B. Not recommended as a default.

### D. Overlays inside the code window (medium risk, high visual value)
Subclass each `VbaWindow` (`SetWindowSubclass`, which chains cooperatively with other subclassers such as MZ-Tools) and paint after the VBE's `WM_PAINT`. Lines map to pixels from `CodePane.TopLine`, `CountOfVisibleLines`, the window height and the registry font metrics. Feasible extras:
- current-line highlight;
- indent guides and block (`If`/`For`/`With`) structure lines;
- inline inspection markers (underline or gutter icon) from Rubberduck's existing inspections;
- a scroll-bar "overview ruler" with inspection or search hits;
- a minimap in reserved space beside the code (same technique as the edge bars).

- **Hard parts:** horizontal scrolling and proportional fonts; split panes; repaint flicker (paint into the same DC after the VBE, no erase); DPI; the VBE scrolls by blitting, so overlays must be repainted on `WM_VSCROLL`/`WM_MOUSEWHEEL`/`WM_KEYDOWN`.
- **Not feasible:** real syntax colouring beyond the 16 colours (re-drawing tokens over the VBE's text would fight its own painting).
- **Verdict:** recommended next step. Prototype current-line highlight and indent guides behind a setting, with automatic unsubclassing on unload and on any paint exception.

### E. External editor "middleware" (medium risk, very high value for power users)
Keep the VBE as compiler and debugger, but let users edit in a modern editor (VS Code or any LSP-capable editor):

- Rubberduck exports each module to a per-project folder (it already has export/import).
- A **language server** built on Rubberduck's parser provides completion, go-to-definition, references, rename, inspections as diagnostics, and formatting by the Smart Indenter.
- A file watcher syncs saved files back into the VBE (`CodeModule` line replacement), and VBE-side edits are exported again; conflicts are detected by content hash.

- **Gains:** dark themes, multi-cursor, folding, Git, AI assistants, all without touching the VBE.
- **Limits:** debugging (breakpoints, stepping) stays in the VBE; designers (UserForms, Access forms and reports) stay in the host.
- **Note:** the upstream Rubberduck 3 effort moved in this direction (a language server plus a separate editor). This is not re-verified here, and this repository is v2.5.
- **Verdict:** best value-to-risk ratio for a "modern editor". It can be built beside the add-in, not inside the VBE.

### F. Embedded modern editor over the code area (high risk, highest integration)
Host an editor control (AvalonEdit/WPF is preferred: .NET Framework, no new runtime, already used by Rubberduck's WPF UI; alternatives are Scintilla, or WebView2 with Monaco, which needs the per-user Evergreen runtime) **in the MDI area**, in front of or instead of a module's code window. It would be fed from `CodeModule` and write back line diffs.

- **Gains:** true themes, folding, multi-caret, inline hints, Rubberduck-powered completion, all inside the VBE window.
- **Hard parts:**
  - the VBE's undo stack no longer sees individual edits;
  - auto syntax check and compile errors are reported per committed line;
  - **break mode and stepping need the native code pane** (the yellow execution line, breakpoints), so the overlay must give way whenever the project is running or in break mode;
  - designers stay native;
  - large modules need incremental sync;
  - a crash in the overlay must never lose code (write-back must be transactional).
- **Verdict:** a multi-month project. Only worth starting after E proves the language-server layer, which F would reuse.

### G. Modifying VBA's stored project files (offline only)
VBA source lives compressed in the document's VBA storage (documented by Microsoft as MS-OVBA). Tools can read and write it **offline** for version control, diff, bulk refactoring or recovery, but never while the database or workbook is open. Access additionally keeps compiled state.

- **Verdict:** useful for a separate command-line tool (export/import, CI). It is not a way to change the editor.

### H. Modifying or patching the VBE binaries (rejected)
Patching or replacing `VBE7.DLL`/`VBEUI.DLL`, editing their resources, or detouring their internals:
- breaks Microsoft's signatures;
- is undone by every Office update;
- needs administrator rights (the files are under Program Files);
- would affect every Office host and user on the machine;
- risks corrupting projects;
- conflicts with the Office licence terms on modification.

It fails every constraint of this project. **Not pursued.**

## 4. Recommendation (roadmap)

1. **Now (low risk):**
   - quick open and back/forward navigation history (A);
   - theme presets as a separate opt-in, restore-able tool run while Office is closed (B).
2. **Next (prototype behind a setting):**
   - code-window overlays: current-line highlight, indent guides, inspection markers in an overview ruler (D);
   - each overlay off by default, with automatic unsubclassing on errors and on unload, and tested with MZ-Tools loaded.
3. **Then (separate component):**
   - a Rubberduck language server and a two-way export/sync "middleware", so modules can be edited in VS Code with full tooling while the VBE stays the runtime and debugger (E).
4. **Only if E succeeds:**
   - an embedded editor that reuses the language server, giving way to the native pane in break mode (F).
5. **Never:**
   - patching VBA or Office binaries (H);
   - system-wide colour hooks as a default (C).

## 5. Checklist for any of the above

- Works in Access and Excel, 64-bit; nothing written to HKLM; no administrator rights.
- Coexists with MZ-Tools: cooperative subclassing only, no shared ids or names, MZ-Tools still connected after load and unload.
- Fully reversible on unload: windows, hooks, subclasses and code-area space all restored, and nothing left in the user's VBE options unless the user applied a preset.
- Never loses code: every write-back is a whole-line replace through `CodeModule`, verified by re-reading the module.
- Verified in the real VBE with the UI test harness (`development\Test-RubberduckUi.ps1`), not only by unit tests.
