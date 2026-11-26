# Changes in Rubberduck Access Tools

Rubberduck Access Tools is an unofficial fork of [Rubberduck](https://github.com/rubberduck-vba/Rubberduck)
(branch `next`, commit `4ec0ddb5c`, November 2023), changed by AboodZrizer from November 2026.
As the GNU General Public License v3 asks, this file says what was changed and when. The commits have the details.

## 2026-11-19 to 2026-11-21: base, diagnostics, editor
- Builds with Visual Studio 2026; the test runner works on .NET 10; registration scripts for one user.
- `Rubberduck.Diagnostics`: logging, a diagnostic report, and removal of personal data from logs.
- Performance fixes; fixed leaks of the code metrics and the inspection listener; benchmarks and reports.
- Editing toolbar; module tabs above the code window; panels docked at the edges that fly out (Navigator, Open Modules, Activity).
- Cancel Parsing; toolbar positions are remembered; progress for long operations.

## 2026-11-23: inspections and code tools
- Inspections for Access/DAO, SQL, complexity and naming; procedures used by forms, reports and macros; inspections that only check what changed.
- Code tools: error handlers, line numbers, headers, snippets, templates; call hierarchy, module dependencies, documentation.
- Access tools: export and import for Git, database explorer, SQL to VBA converter, check of SQL names, generators.
- Code completion with blocks, snippets and the names of the Access database.
- A worker process for slow work (duplicate code, external databases).

## 2026-11-24 to 2026-11-25: Access productivity
- Class, CRUD and search generator for a table (Null and default values, typed search by chosen fields); modules named `mod_Table` and `mod_TableSearch`.
- Own icon for the VBA editor; AI assistant (Claude, OpenAI or a local model), with the key encrypted for the Windows user and a question before anything is sent.
- Where used and rename across the whole application (tables, queries, fields, forms, reports, controls) with preview, backup and undo.
- Compare and merge with a Git folder, unused objects and fields, checks of saved queries and links, a read-only SQL runner.
- Versions of modules, clipboard history, quick fixes with Alt+Enter, converters for 64-bit declarations and late binding, check of error handling, profiler and call log, build (ACCDE, relink, version), command-line runner.
- Incremental Git export, export options, connection strings in a local `.env` file, import of changed objects only, project guide for AI tools (AGENTS.md), all DAO and ODBC messages in error handlers.
- The Rubberduck menu ordered by topic; one look for all tool windows; every tool tested in Access.

## 2026-11-26: menus, ribbons, design and themes
- Right-click menu designer for forms, reports and controls; ribbon designer with preview, checks and generated callbacks; help for both.
- Design checks of forms and reports (overlap, cut-off captions, contrast, sizes); modern styling with theme colours; undo.
- Rubberduck now uses the Access it runs in, not the first one registered in Windows.
- Theme designer: presets, a theme from one colour, contrast checks after WCAG, preview, `.thmx` for Office; themes described to an AI and checked by Rubberduck.
