# Rubberduck Access Tools — User Guide

Rubberduck Access Tools is an unofficial fork of [Rubberduck](https://github.com/rubberduck-vba/Rubberduck) for people who build applications in **Microsoft Access**.
It keeps everything Rubberduck does (code inspections, unit tests, refactorings, code explorer) and adds tools for the everyday work in Access.
Built on top of Rubberduck — thanks to its team for the foundation. This guide explains what is added and how to use it. The list of changes with dates is in [CHANGES.md](../CHANGES.md).

**Contents**
1. [Installing](#1-installing)
2. [Where to find everything](#2-where-to-find-everything)
3. [Editor](#3-editor)
4. [Code tools](#4-code-tools)
5. [Quality](#5-quality)
6. [Access application tools](#6-access-application-tools)
7. [Generators for tables](#7-generators-for-tables)
8. [SQL](#8-sql)
9. [Git and version control](#9-git-and-version-control)
10. [Right-click menus and ribbons](#10-right-click-menus-and-ribbons)
11. [Design of forms and themes](#11-design-of-forms-and-themes)
12. [AI assistant](#12-ai-assistant)
13. [Running Rubberduck without clicks (build servers)](#13-running-rubberduck-without-clicks)
14. [Safety, backups and privacy](#14-safety-backups-and-privacy)

---

## 1. Installing

1. **Uninstall the official Rubberduck** first (Windows Settings > Apps). Both use the same COM registration and cannot be installed together.
2. Close Access, Excel and Word.
3. Run `RubberduckAccessTools.Setup.exe` from the [releases](https://github.com/AboodZrizer/rubberduck-access-tools/releases) page.
4. Open Access, then the VBA editor (Alt+F11). The **Rubberduck** menu and toolbars appear.

Windows may warn that the installer is not signed; choose *More info > Run anyway* if you trust the source. Uninstall from Windows Settings > Apps.

## 2. Where to find everything

The **Rubberduck** menu is ordered by topic:

| Menu | What is in it |
|---|---|
| **Parse** | Parse all open projects, the active project or the current module; cancel parsing |
| **Code** | Indenting, editing, snippets, error handlers, procedure headers, line numbers, history |
| **Refactor** | Rubberduck's refactorings (rename, extract method, …) |
| **Navigate** | Code explorer, find symbol, references, implementations, regex search |
| **Unit Tests** | Test explorer, add tests, reports |
| **Quality** | Inspections, to-do list, code metrics, checks, analysis, profiler |
| **Access and Data** | Application, Design, Menus and Ribbon, Git, Database, SQL |
| **AI** | AI assistant and its settings |
| **Project / Windows / Settings** | References, export, dock panels, VBE icon, settings |

The **Rubberduck Code Tools** toolbar has the same tools in four drop-downs: Code, Quality, Access, AI. Tools for Access are only shown in Access.

![Rubberduck menu](screenshots/22-code-tools-submenu.png)

## 3. Editor
### Module tabs
A row of tabs directly above the code, as in modern editors, instead of the VBE's window list.
- Click a tab to go to its module; × or a middle click closes it. A coloured marker shows the kind (module, class, form, report, document).
- Right-click a tab: **Close**, **Close Other Tabs**, **Close All Tabs**, **Pin/Unpin**. Pinned tabs stay first and are not closed by Close Others or Close All.
- Tabs follow renames and keep their place; the ≡ button at the right end opens the panels and the settings.
- Rubberduck > Windows > Module Tabs shows or hides the strip.

![Module tabs](screenshots/01-tabs-and-toolbars.png)
![Tabs in a small window](screenshots/01b-tabs-small-window.png)

### Panels and auto-hide (docking)
- **Navigator**: the procedures, properties and variables of the active module; double-click goes there.
- **Open Modules**: every open code window; go to it, close it, close the others (also with the Delete key).
- **Activity**: what Rubberduck is doing, live (parsing, inspections, errors), without personal data.
- Panels dock in the VBE like its own windows (Immediate, Locals) and keep their place.
- **Auto-hide** as in Visual Studio: a panel shrinks to a tab on the left, right or bottom edge and **flies out** over the code when you click the tab or need it, then hides again when you go back to the code. Right-click an edge tab to move it to another edge or dock it again.

| Panels docked | Flyout on the right | Flyout at the bottom |
|---|---|---|
| ![Docked](screenshots/02-panels-docked.png) | ![Right](screenshots/02-edge-flyout-right.png) | ![Bottom](screenshots/02b-edge-flyout-bottom.png) |

### Toolbars and navigation
- **Editing** toolbar: indent, outdent, comment, uncomment, Smart Indent of the procedure or module, Search Symbols, Back and Forward.
- **Rubberduck Code Tools** toolbar with the Code, Quality, Access and AI drop-downs.
- Toolbar positions are remembered between sessions.
- **Search Symbols**: type part of a name to jump to any procedure, variable or module; `Module.name` searches in one module.
- **Back / Forward** between the places you visited.

![Search symbols](screenshots/20-symbol-search.png)

### Completion and quick fixes
- **Code completion** with blocks (`If`, `For`, `Select Case`), snippets on Tab, and the names of the tables, queries, fields, forms and controls of the database.
- **Alt+Enter** shows the inspection results of the current line with their quick fixes.

![Completion](screenshots/26-completion.png)

### Parsing and speed
- **Rubberduck > Parse**: all open projects, the active project only, or the current module only; **Cancel Parsing** stops a parse that takes too long.
- Long operations (indenting a project, exports) show their progress and can be cancelled.
- Faster inspections: after a small edit only the changed modules and the modules related to them are checked again.
- Memory leaks of the code metrics and the inspection listener are fixed.

![Progress](screenshots/05-indent-project-progress.png)

### Logs and diagnostic report
- Rubberduck writes a log to `%LOCALAPPDATA%\Rubberduck\Logs`; passwords, keys, tokens, your user name and profile path, and VBA code are removed from it.
- **Rubberduck > Export Diagnostic Report…** collects the logs, settings and system information into one zip file to attach to a bug report.

## 4. Code tools

Under **Code**:

| Tool | What it does |
|---|---|
| **Error Handler** | Inserts or removes an error handler in the procedure or every procedure of the module, from a template you can edit. *Add Module with All DAO and ODBC Messages* adds `ErrorText(Err.Number, Err.Description)` that lists every message of DAO and ODBC instead of only "ODBC call failed". |
| **Headers** | Inserts a comment header with name, parameters, author and date (editable template). |
| **Line Numbers** | Adds or removes line numbers so `Erl` tells where an error happened. |
| **Snippets** | Built-in snippets (recordset loop, `For Each`, `Select Case`, DLookup, …) and your own; a team folder can be shared. |
| **Editing** | *Inline Variable*; *Edit Selected Lines* (add text before or after each line, find and replace in the selection). |
| **History** | *Versions of Module*: every saved state of a module, compared with now and restorable. *Paste from Clipboard History*. |

The template editor shows the words you can use and a preview:

![Template editor](screenshots/24-template-editor.png)

## 5. Quality

Under **Quality**:

- **Inspections** added for Access: DAO and SQL mistakes, complexity, naming rules; procedures used by forms, reports and macros are not reported as unused (*Scan Forms, Reports and Macros*).
- **Checks**: *Quick Fixes at Caret (Alt+Enter)*, *Error Handling of Module*, *Make API Declarations 64-bit* (PtrSafe, LongPtr), *Convert to Late Binding* (no references needed), *Inspection Options*.
- **Analysis**: call hierarchy, module dependencies and cycles, project documentation in Markdown, duplicate code.
- **Profiler**: adds a probe line to each procedure, then shows time, number of calls and which procedures never ran; an optional call log. *Remove All Probes* takes everything out again.

![Quick fixes](screenshots/28-quick-fixes.png)

## 6. Access application tools

Under **Access and Data > Application**:

- **Where Used…** — every place a table, query, field, form, report or control is used: queries, record sources, row sources, control sources, conditional expressions, macros and VBA. Double-click opens it.
- **Rename in Application…** — renames a table, query, field, form, report or control **everywhere** in one step. A preview lists every change; sure ones are ticked, possible ones you decide. The database is backed up first and the rename is undone if something fails.
- **Find Unused Objects and Fields** — tables, queries, forms, reports and fields that occur nowhere.
- **Build…** — makes a numbered copy of the application, optionally linked to another back end, compacted, and an ACCDE.

## 7. Generators for tables

Under **Access and Data > Database**:

- **Generate Class and CRUD for Table…** — a class with a property per field (keeps Null and default values, writes only changed fields) and a module `mod_Table` with *List*, *Insert*, *Find*, *Update* and *Delete*.
- **Generate Search for Table…** — you tick the fields to search by and how (contains, starts with, equals, from–to); the right comparison is offered for each field type. Creates `mod_TableSearch` with a parameter query, safe from SQL injection.
- **Generate Enum from Lookup Table…**, **Database Explorer** (double-click inserts a name), **External Database…** (read-only queries on ODBC and OLE DB sources).

![Choosing a table](screenshots/25-table-choice.png)

## 8. SQL

Under **Access and Data > SQL**:

- **SQL to VBA Converter** — paste SQL, get the VBA string (or DAO/ADO code with parameters); and back from VBA to SQL.
- **Run SQL…** — runs a SELECT and shows the records; nothing is changed (F5 runs).
- **Check Saved Queries and Links** — queries that do not run, linked tables whose back end is missing.
- **Check SQL Names in Module** — table and field names in SQL strings that do not exist.

![SQL converter](screenshots/23-sql-converter.png)

## 9. Git and version control

Under **Access and Data > Git**:

- **Export Application for Git…** — forms, reports, macros, modules, queries (as `.sql`), table definitions and ribbons as UTF-8 text, without the parts that change on every save. Only objects that changed since the last export are written again.
- **Export Options of Git Folder…** — skip objects, export the data of small lookup tables.
- **Connection strings** go into a local `.env` file (added to `.gitignore`), never into the repository; passwords are never written.
- **Import Application from Git Folder…** — imports only the objects that differ, after a backup.
- **Compare and Merge with Git Folder…** — side-by-side differences, tick what to take over.
- **Project Guide for AI Tools (AGENTS.md)** — describes the application for AI coding tools and new developers.

## 10. Right-click menus and ribbons

Under **Access and Data > Menus and Ribbon**.

### Right-click menus
1. **Right-Click Menus…** → *New*, then add buttons, submenus or Access commands (Copy, Sort, Filter, …).
2. For each button choose a **procedure**: a public `Sub` without parameters, or type a new name — it is created in `mod_MenuActions`.
3. **Save**: the menu is created in the database and as code in `mod_ContextMenus` (users of the database need no Rubberduck).
4. **Attach Right-Click Menu…** to a form, a report or one control.

![Right-click menus](screenshots/29-right-click-menus.png)

### Ribbon designer
1. **Ribbon Designer…** → *New*: tabs, groups, buttons, toggle buttons, check boxes, drop-downs, menus; a sketch shows the result. The **XML** tab shows and edits the text itself.
2. **Procedure**: choose any public `Sub`. A `Sub` without the parameters of a ribbon callback gets a small wrapper in `mod_Ribbon`; a new name is created with the right parameters.
3. Save is only possible without problems (duplicate ids, unknown icons, wrong parameters).
4. **Use Ribbon for Application, Form or Report…**, then close and open the database.

**F1** explains the field you are in, with examples to copy for every kind of callback.

![Ribbon designer](screenshots/30-ribbon-designer.png)
![Ribbon help](screenshots/31-ribbon-help.png)

If a ribbon hides too much: hold **Shift** while the database opens, or use Alt+F11 and *Use Ribbon* → *(the ribbon of Access)*.

## 11. Design of forms and themes

Under **Access and Data > Design**.

### Check Design of Forms and Reports
Lists overlapping controls, controls beyond the edge, captions that do not fit (with how many pixels are missing), text that is hard to read (contrast after WCAG), small buttons and fonts, too many fonts, and fixed colours that do not follow the theme. Double-click opens the design.

### Style Forms and Reports…
Choose a font (any installed font) and size, theme colours, modern buttons (flat, rounded, hover colour), a coloured header and alternating rows. The list shows what changes in each form before anything is done. Positions and sizes are not changed. **Undo Last Styling** puts the forms back.

| Before | After |
|---|---|
| ![Before](screenshots/33-form-before-styling.png) | ![After](screenshots/34-form-after-styling.png) |

### Theme Designer…
- Start from a preset (Modern Blue, Calm Teal, Graphite, Warm Sand, High Contrast, Dark) or **From a Colour…** (your brand colour; the rest is made to match and stay readable).
- Edit the 12 colours and the fonts, including fonts for Arabic. The preview shows a styled form; the contrast list shows every pair of colours that is read together.
- **Describe (AI)…** — describe the look in any language ("a calm theme for a medical clinic, logo #0E7C86, Arabic users"); the AI proposes colours and fonts with reasons, Rubberduck makes too-light colours readable and replaces fonts that are not installed.
- **Save Theme…** writes a `.thmx` file into Office's theme folder. In Access: open a form in design view → *Form Design > Themes* → choose it. All forms and reports take it.

![Theme designer](screenshots/35-theme-designer.png)
![Theme from AI](screenshots/36-theme-from-ai.png)

## 12. AI assistant

**AI > AI Assistant…** explains, finds bugs, fixes, adds error handling or comments, refactors, writes unit tests, code or SQL.

- Works with **Claude**, **OpenAI** or a **local model** (Ollama, LM Studio). Set it up in **AI > Settings…** with your own key.
- Nothing is sent until you press **Send**. You choose what is sent (selection, procedure, module or no code; optionally table and field names). The first time, you see the exact text and are asked.
- The key is stored encrypted for your Windows account.
- *Insert Code at Caret* and *Replace Sent Code…* show the code before it changes anything. Answers can be wrong: read and test.

![AI assistant](screenshots/27-ai-assistant.png)

## 13. Running Rubberduck without clicks

`development/Run-Rubberduck.ps1 -Database C:\app.accdb -Out C:\results` opens a copy of the database in its own Access, runs the inspections and the unit tests, and writes `inspections.csv` and `tests.xml` (JUnit) for a build server. Exit code 0: fine, 1: tests failed, 2: the run failed.

## 14. Safety, backups and privacy

- Tools that change forms, reports, queries or ribbons **save the previous version first**: in `%LOCALAPPDATA%\Rubberduck\History` or a backup folder named in the message.
- **Work on a copy** of an important database until you know a tool.
- Rubberduck acts on the Access it runs in, also when several Access windows are open.
- The AI assistant and *Describe (AI)* send only what you choose, only to the service you set up.
- This software comes **without warranty**, under the [GNU General Public License v3](../LICENSE).

Bugs and ideas: [issues](https://github.com/AboodZrizer/rubberduck-access-tools/issues) of this repository, not the official Rubberduck one.
