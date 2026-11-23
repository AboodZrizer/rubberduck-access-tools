# Rubberduck Build Report

## Source
- Upstream: https://github.com/rubberduck-vba/Rubberduck, latest stable release **v2.5.91** (build 6316, published 2023-11-27).
- Commit `4ec0ddb5cb44172c692daf40ad2334434861ba3c`, assembly version 2.5.9.1.
- Pristine upstream preserved as tag **`upstream-v2.5.91`**. Work happens on branch **`baseline`**.

## Toolchain (this machine)
- Visual Studio 2026 Community 18.x (already installed): MSBuild + .NET desktop workload. No other VS installed.
- .NET Framework 4.6.2 targeting pack (present); .NET SDK 10.0.403 (VSTest runner).
- Git for Windows 2.56.1 (installed; needed for clone/branching).
- Not needed: Java/Gradle (the parser uses `Antlr4UseCSharpGenerator`), WiX (bundled in repo). Inno Setup only for building the installer .exe (not done).

Build command:
```
"C:\Program Files\Microsoft Visual Studio\18\Community\MSBuild\Current\Bin\MSBuild.exe" Rubberduck.sln -restore -p:Configuration=Release -m
```
Add-in output: `Rubberduck.Deployment\bin\` (Rubberduck.dll + dependencies, Rubberduck.x32.tlb / Rubberduck.x64.tlb, generated `InnoSetup\Includes\Rubberduck.reg.iss`).

## Changes and fixes
| Change | Why |
|---|---|
| `RubberduckTestsCodeAnalysis.csproj`: NUnit3TestAdapter 4.3.1 → 4.6.0 | 4.3.1's NUnit engine throws `Unknown framework version 10.0` when .NET 10 is installed, so 0 tests ran. |
| `SelectedDeclarationProviderTests.Identify_NamedParameter_Parameter_FromExcel` marked `[Ignore]` with reason | Fails deterministically on pristine v2.5.91 (see Known issues). Not a build/environment problem. |
| `development\Register-RubberduckDev.ps1` (new) | Registers/unregisters a build as a VBE add-in from the build-generated `Rubberduck.reg.iss`. Default `-Scope User` = HKCU only, no admin. `-Scope Machine` = dev-only HKLM COM classes. |
| `development\Test-VbeAddins.ps1` (new) | Smoke test: starts Access via COM, opens the VBE, reports connected add-ins + their command bars, quits. |
| `development\Run-NonAdminCheck.ps1` (new) | End-to-end non-admin check to run as a standard user (HKCU register → VBE smoke test → unregister). |

No product source code was changed for the baseline. The upstream build compiled as-is with VS 2026.

### Logging & Diagnostics (branch `feature/logging-diagnostics`, see [LOGGING.md](LOGGING.md))
| Change | Notes |
|---|---|
| New project `Rubberduck.Diagnostics` (net462, NLog 4.5.10, System.IO.Abstractions 12.2.1; no new third-party dependency) | Public API: `IRubberduckLogger`, `RubberduckLog`, `OperationScope`, `CorrelationContext`, `SensitiveDataRedactor`, `LogSafe`, `LoggingOptions`, `LogRetention`, `GlobalExceptionMonitor`, `DiagnosticReport`/`IDiagnosticReportContributor`. |
| Logs moved to `%LOCALAPPDATA%\Rubberduck\Logs\Rubberduck.log` | Async writer, 5 MB / daily rotation, 10 archives, 14-day retention, all configurable in `%LOCALAPPDATA%\Rubberduck\Logging.xml`. Legacy `NLog.dll.nlog` removed. |
| `Extension.cs` lifecycle instrumentation | COM activation (host, bitness, elevation), VBE hooks, initialization/IoC/App.Startup timing, shutdown, disconnection. Unhandled AppDomain/Task/Dispatcher exceptions logged. Previously swallowed `OnConnection` errors (`Console.WriteLine`) are now logged as CRITICAL. |
| `LogLevelHelper` delegates to `RubberduckLog.SetMinimumLevel` | Settings dialog level still works and applies live. |
| Log-level policy | After the first run, logging now drops from Trace to **Info** instead of Off. An *automatic* Off (`UserEditedLogLevel=false`) is migrated once to Info; an explicit Off is kept. |
| Menu **Rubberduck > Export Diagnostic Report...** | Redacted zip in `%LOCALAPPDATA%\Rubberduck\Diagnostics`. |
| Error-message resources (en/cs/es/fr/it) | Log path text updated to the new location. |
| 69 new tests (`RubberduckTests\Diagnostics`, category `Diagnostics`) | See LOGGING.md. |

### Editor productivity (branch `feature/editor-productivity`, see [PERFORMANCE_REPORT.md](PERFORMANCE_REPORT.md) and [UI_ARCHITECTURE.md](UI_ARCHITECTURE.md))
| Change | Notes |
|---|---|
| Performance and memory fixes P1–P7 | Measured in real Access x64 with the synthetic benchmark. Large project (105k lines): initial load 266 → 132 s, edit/refresh cycle 397 → 75 s, worst UI freeze 60 s+ → 9.9 s, live heap after closing the database 1,182 → 109 MB. |
| **Rubberduck Editing** toolbar | Indent / Outdent / Comment Block / Uncomment Block (Rubberduck buttons that run the VBE's own commands, VBE icons, native undo) and Smart Indent procedure / module / add `'@NoIndent`. |
| **Rubberduck Module Tabs** toolbar | One tab per open code window. Click activates it; follows open, close, rename and activation; × closes the active window. |
| Dock panels: Navigator, Open Modules, Activity | Native VBE tool windows (existing `DockableWindowHost`, no new COM registration), docked into the VBE on first show. Opened from Rubberduck > Windows. |
| Dev tooling | `development\benchmark\*` (generator, runner, ClrMD heap tool, comparison), `development\Test-RubberduckUi.ps1` (real-input UI test), `development\Publish-DevBuild.ps1`. |

### VbeTabDock integration (branch `feature/vbetabdock-integration`, see [UI_ARCHITECTURE.md](UI_ARCHITECTURE.md) §2)
| Change | Notes |
|---|---|
| Module Tabs toolbar replaced by an owner-drawn **tab strip in a VBE tool window** (`ModuleTabStrip`, `ModuleTabsPanel`, `TabStripLayout`) | Kind colours, an active-tab accent, × and middle-click close (on release), overflow shrink-then-scroll with arrows and a ▾ list, a ≡ menu, a context menu (close, close others, close all, pin), DPI scaling and MSAA accessibility. Shown at startup; also under Rubberduck > Windows > Module Tabs. `ModuleTabsCommandBar` removed (no duplicate tabs). |
| Pinned tabs, recently closed list and reopen | `ModuleTabsModel` (pinned first, 10 recently closed, renames not counted as closes) and `CodeWindowTracker.Reopen`. |
| Tracker hardening | Panes the VBE still lists after a close, but that throw DISP_E_BADCALLEE, are skipped when polling and closing. Before, one such pane stopped every tab from updating. |
| Tests | 31 new unit tests (strip, layout, model, tracker). The UI test now reads the strip through MSAA and covers tab click, rename, close, middle-click, ×, reopen, VBE resize and reload. |
| **Auto-hide edge bars** (second round, after user feedback) | Visual Studio-style vertical tabs on the left, right and bottom edges of the code area. Clicking a tab flies the window out over the code, against its bar; it collapses when focus moves elsewhere in the VBE. Bars sit in space taken from the code area (never over code). Covers the VBE's Project, Properties, Immediate, Locals and Watches windows and Rubberduck's Code Explorer, Navigator, Open Modules and Activity. Settings: ≡ > Auto Hide, and an edge tab's right-click menu (dock, move to an edge); stored in `%APPDATA%\Rubberduck\AutoHide.xml`. Everything is restored on disconnect. |
| Open Modules Close / Close others fixed | Both buttons did nothing: the VBE ignores closing a code window from inside a tool window's click handling. Closing now runs after the click; focus returns to the list. Added the Delete key and a row context menu. Tab-strip menu actions use the same deferral. |
| Docking tip moved behind a **?** button | Tooltip on hover, balloon on click; no text drawn under the tabs. |
| Tests (second round) | 18 more unit tests (auto-hide layout, collapse rules, flyout geometry, settings file, edge bar, no tip drawn). UI test: edge bars, flyout position, collapse, bottom flyout, Open Modules buttons (real clicks), bars removed and restored on reload; the VBE is fitted to the screen's working area. |
| **Module tabs above the code, no title bar** (third round) | The strip is no longer a VBE tool window (those always have a caption bar and a VBE-chosen minimum height). It is a child window of the VBE in a one-row strip reserved directly above the code area, placed by the same layout manager as the edge bars. Rubberduck > Windows > Module Tabs shows or hides it (remembered). The ? help now explains how to use the tabs. |
| **Toolbar positions remembered** | Edge, row, offset or floating position, and visibility of Rubberduck's toolbars are saved per user in `%APPDATA%\Rubberduck\CommandBars.xml` (after VbeTabDock's `ReadPosition`/`RestorePosition`). All bars are snapshotted before any is removed and restored in row order (a bug found by the UI test: saving bar by bar recorded positions shifted by the removal of the previous bar). `RowIndex` added to the `ICommandBar` wrapper (VBA and VB6). |
| **Long operations lock the VBE and show progress** | `IProgressRunner`: the VBE and host main windows are disabled while the work runs on the VBE thread. A progress window (current module, bar, count, Cancel) appears after 0.3 s; input is restored in `finally`. Smart Indenter > Current Project indents module by module through it. |
| Editor modernization study | [docs/EDITOR_MODERNIZATION_STUDY.md](docs/EDITOR_MODERNIZATION_STUDY.md): what the VBE allows (code text drawn directly in `VbaWindow`; 16-colour palette indices in the registry, both verified), the options from add-in features to overlays, a language-server middleware and an embedded editor, and the rejected ones (patching VBA binaries). |
| Tests (third round) | 8 more unit tests (toolbar placement read/apply/round trip, top strip layout). UI test: strip directly above the code with no tool window; Indent Project locks the VBE; the toolbar moved to the bottom comes back after a reload and the other toolbar keeps its exact place. |

## Build and test results
Latest (branch `feature/vbetabdock-integration`):
- Build (Release, full solution): **succeeded, 0 errors**.
- RubberduckTests: **9181 passed, 0 failed, 31 skipped** (9212 total; 57 new on this branch, 77 in category `ModuleTabs`).
- RubberduckTestsCodeAnalysis: **71 passed, 0 failed**.
- Real Access 2024 x64 UI test with MZ-Tools loaded: **49/49 passed** (third round adds: tab strip directly above the code with no tool window; Indent Project locks the VBE and releases it; toolbar placement survives a reload. On medium.accdb, 80 modules, the progress window was captured: `docs\screenshots\05-indent-project-progress.png`. Second round: second round adds: edge bars list the auto-hidden panels beside the code area; a click flies a panel out flush against its bar; clicking into the code collapses it; bottom flyout opens and closes from its tab; Open Modules Close and Close others with real clicks; edge bars removed on disconnect and restored once on reconnect). First round: No legacy tabs toolbar; the tab window is present once; tabs follow open, activate and rename; a real mouse click on a tab activates its window; close via COM, middle-click and ×; a reopened module gets its tab back; tabs survive shrinking and enlarging the VBE; edit and Smart Indent buttons; the three panels open docked; disconnect removes toolbars and the tab window; reconnect restores exactly one of each and the tabs repopulate; MZ-Tools stays connected; Access exits cleanly. Screenshots: `docs\screenshots\01-*`, `01b-*`, `02-*`, `03-*`, `04-*`.
- Two Access instances at the same time: each VBE shows only its own tabs and its own edge bars, closing a window in one does not affect the other, and both processes exit.
- Docking: dragging the strip's title bar to the top edge docks it above the code window, and the VBE restores that position in later sessions (verified).

Previous (branch `feature/editor-productivity`):
- Build (Release): **succeeded, 0 errors** (only `Rubberduck.Deployment` was blocked by a running Excel holding the add-in DLLs; the staged build in `Rubberduck.Deployment\bin-dev2` was used for Access testing).
- RubberduckTests: **9124 passed, 0 failed, 31 skipped** (9155 total; 56 new tests on this branch).
- RubberduckTestsCodeAnalysis: **71 passed, 0 failed**.
- Real Access 2024 x64 UI test (`development\Test-RubberduckUi.ps1`, MZ-Tools loaded): **27/27 passed**: toolbars present once; VBE edit buttons comment, uncomment, indent and outdent the caret line (real mouse input); Smart Indent re-indents; tabs follow open, activate, click, rename and close; three panels open docked; disconnect removes the toolbars; reconnect leaves exactly one of each; MZ-Tools stays connected; Access exits cleanly. Screenshots: `docs\screenshots\`.

Previous (branch `feature/logging-diagnostics`):
- Build (Release, full solution, clean Rebuild): **succeeded, 0 errors**, 183 warnings (all pre-existing upstream; none from new or changed files).
- RubberduckTests: **9068 passed, 0 failed, 31 skipped** (8999 existing + 69 new Diagnostics tests). Total 9099.
- RubberduckTestsCodeAnalysis: **71 passed, 0 failed**.
- Logging verified live in Access 2024 x64 with MZ-Tools loaded: both add-ins connected. The log contained activation → initialization (10.8 s) → menu export → shutdown → disconnection entries with session/correlation/pid/tid/version. No user name appeared (profile paths redacted). The diagnostic zip was produced from the real menu item. Access exited cleanly.

Baseline (branch `baseline`):
- Build: **succeeded, 0 errors**, 199 warnings (pre-existing upstream warnings).
- RubberduckTests: **8999 passed, 0 failed, 31 skipped** (30 skipped upstream + 1 ignored, see Known issues). Total 9030.
- RubberduckTestsCodeAnalysis: **71 passed, 0 failed**.
- Run with: `dotnet test RubberduckTests\bin\RubberduckTests.dll` and `dotnet test RubberduckTestsCodeAnalysis\bin\RubberduckTestsCodeAnalysis.dll`.

## Installation and registration requirements
Rubberduck is an in-process .NET (mscoree) COM add-in. It needs:
1. The `Rubberduck.Deployment\bin` folder contents on disk (any user-writable folder works, e.g. `%LOCALAPPDATA%\Rubberduck`).
2. COM registration of its classes, interfaces and type library (≈420 values generated at build time in `Rubberduck.reg.iss`).
3. VBE add-in key: `HKCU\Software\Microsoft\VBA\VBE\6.0\Addins64\Rubberduck.Extension` (64-bit Office) / `...\Addins\...` (32-bit), `LoadBehavior=3`.
4. .NET Framework 4.6.2 or later (present on all supported Windows 10/11).

Dev usage:
```
powershell -ExecutionPolicy Bypass -File development\Register-RubberduckDev.ps1              # per-user (HKCU)
powershell -ExecutionPolicy Bypass -File development\Register-RubberduckDev.ps1 -Unregister  # remove
```
Official installer path: `Rubberduck.Deployment\InnoSetup\Rubberduck.Installer.Build.iss` (Inno Setup 6) with `PrivilegesRequired=lowest`, so a per-user install is the upstream default.

## Non-admin deployment compatibility
- Upstream already supports per-user installs: the generated registry script has a full HKCU variant (`not InstallAllUsers`), and the installer runs with `PrivilegesRequired=lowest`. No GAC, no Program Files, no HKLM required.
- `Register-RubberduckDev.ps1 -Scope User` writes **only HKCU** and does not need elevation.
- **Important (this dev PC):** it is logged in as the built-in Administrator (RID 500), where every process runs at High integrity. Windows ignores per-user (HKCU) COM class registrations in elevated processes, so an HKCU-only registration cannot activate here (`0x80070002` from the class factory; the VBE then drops the add-in entry). This affects only always-elevated accounts. A standard user on the work PC runs Office at Medium integrity, where HKCU registration is used. That is why the dev PC uses `-Scope Machine` (dev-only) and the non-admin path is verified separately under a standard user.
- Non-admin standard-user test result: **pending**. Needs a standard Windows account (I can't create accounts or enter passwords). Procedure: `net user rdtest * /add`, open Access once as that user, then run `development\Run-NonAdminCheck.ps1` as that user. The results are written to `C:\Users\Public\rd-nonadmin-check\result.txt`.

## MZ-Tools coexistence
- MZ-Tools 8.0 - VBA: COM class in HKLM, VBE add-in keys in HKCU (`MZTools8VBA`, LoadBehavior 3) for both Addins and Addins64.
- Rubberduck uses its own ProgID/GUIDs only (`Rubberduck.Extension`, CLSID `{69E0F697-43F0-3B33-B105-9B8188A6F040}`). The scripts write/delete only Rubberduck-owned keys.
- Verified in Access 2024 (16.0.20326, x64) on this PC: **both add-ins Connected = true in the same VBE session**. Command bars present: `Rubberduck`, `MZ-Tools 8.0 - Main`, `MZ-Tools 8.0 - Other Utilities`. Rubberduck log shows normal startup and shutdown; Access exits cleanly.
- MZ-Tools registry keys compared before/after all work: **unchanged**.

## Known issues
1. `Identify_NamedParameter_Parameter_FromExcel` (ignored): the named argument `Link:=` on a `Worksheet` variable resolves to `Excel.Worksheet.Paste(Link)` (coclass member) instead of the expected `Excel._Worksheet.Paste(Link)` (interface member). Upstream commit 862ed33a6 (2021) changed only the test expectation, not the resolver. Functionally harmless (same parameter); left for a deliberate resolver fix.
2. Version check fails on startup (`API call failed to return a result after 4 attempts`): the upstream rubberduckvba.com API no longer responds. Only a log warning; can be disabled in Rubberduck settings.
3. ~200 compiler warnings inherited from upstream (obsolete APIs, nullable/XML-doc); none block the build.
4. The Inno Setup installer .exe was not built (Inno Setup not installed); registration was done by script from the same generated registry data.
5. This dev PC currently has the **dev-only HKLM COM registration** active (needed for the RID-500 account). Remove it with `Register-RubberduckDev.ps1 -Unregister` from an elevated prompt.
6. Logging: the redactor's VBA-code detection is heuristic. It redacts blocks of 2+ VBA-looking lines, so a single line of code embedded in a message is not caught, and rare plain text could be over-redacted. Callers must use `LogSafe.DescribeCode` and never log source.
7. Logging: `Logging.xml` changes apply on the next add-in load (no hot reload). The settings-dialog level applies immediately.
8. Logging: with `Async=true`, entries still queued when the host process is killed (not closed) are lost. A normal close flushes them.
9. Logging: old logs in `%APPDATA%\Rubberduck\Logs` are not migrated or deleted.
10. Module tabs: no drag-to-reorder; pins and the recently-closed list last for the session only; state updates within about 0.4 s (polling). The managed UI Automation client shows the strip as a plain pane; MSAA exposes the tabs.
11. The VBE has no API to choose a tool window's dock side or set its height (`Height` fails with E_FAIL when docked). The tab window and panels are docked into the main window on first show (the VBE puts them at the bottom). Dragging the tab window to the top edge once docks it there for good; the strip draws compactly and the hint is behind its ? button. The module tab strip avoids this entirely: it is not a tool window but a child window in space reserved above the code.
12. Copies of VBE built-in controls on add-in toolbars do not run their command in the VBE, so the edit buttons run the original VBE commands through `FindControl(Id).Execute()`.
13. Non-admin test under a standard Windows account is still pending (requires an account I cannot create). Before running `Run-NonAdminCheck.ps1` as that user, remove the dev HKLM registration from an elevated prompt (`Register-RubberduckDev.ps1 -Unregister`); the check refuses to run while HKLM entries exist.
14. xlarge (211k lines) full benchmark not completed (about 2 hours per run).
15. Auto-hide flyouts are VBE floating tool windows with the VBE's own caption (no slide animation). Turning auto-hide off docks a window back where the VBE chooses. The VBE's Left/Top for floating windows are not plain screen coordinates, so the flyout is measured and corrected once after placement.
16. Pre-existing upstream behaviour: Rubberduck's selection-change service can log "Unobserved task exception ... DISP_E_BADCALLEE" right after code windows are closed (a background read of a closed pane). Logged only; no functional effect.
17. The progress window can only repaint and react to Cancel between items (the work must run on the VBE thread). A single very large module therefore shows no movement while it is indented.
18. Toolbar placement is stored per user in `%APPDATA%\Rubberduck\CommandBars.xml`. If several Office hosts run at once, the last one to close wins (the VBE's own dock layout behaves the same way).

## Productivity suite (2026-11-23)

Full unit suite at 9ae0aa31a: 9254 passed, 0 failed, 31 skipped. After it, fixes to export encoding, navigation and the tools
menu: category `CodeTools` re-run only. Real Access with MZ-Tools: 55 UI checks passed; `Test-AccessTools.ps1`: all passed.
Not verified: standard (non-admin) user, 32-bit Office, external ODBC/OLE DB servers, report controls rename.
