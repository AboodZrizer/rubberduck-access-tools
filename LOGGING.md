# Rubberduck Logging & Diagnostics

`Rubberduck.Diagnostics` (net462, no Rubberduck dependencies) is the logging and diagnostics layer for Rubberduck and for future extensions and plugins. It is built on NLog 4.5.10, which Rubberduck already uses. Existing `LogManager.GetCurrentClassLogger()` loggers write through the same pipeline, so they get the same file, layout, redaction and level automatically.

## Log locations (per user, no admin rights needed)

| What | Where |
|---|---|
| Active log | `%LOCALAPPDATA%\Rubberduck\Logs\Rubberduck.log` |
| Rotated logs | `%LOCALAPPDATA%\Rubberduck\Logs\archive\Rubberduck.yyyyMMdd.N.log` |
| Configuration | `%LOCALAPPDATA%\Rubberduck\Logging.xml` (created with defaults on first load) |
| Diagnostic reports | `%LOCALAPPDATA%\Rubberduck\Diagnostics\RubberduckDiagnostics_*.zip` |

Nothing is written to HKLM, Program Files or the GAC. Logs from earlier versions in `%APPDATA%\Rubberduck\Logs` are left untouched.

## Entry format

Text (default), one line per entry, with the exception on the following lines:

```
2026-11-19T18:41:54.422+03:00|INFO|v2.5.9.1|pid 9204|tid 1|sid 4ac9f1d21bb5|cid f131fd3eb1ab|Rubberduck.Lifecycle|Add-in activated by host. {connectMode=ext_cm_Startup, host=MSACCESS, processBitness=x64, elevated=True}
```

Fields: local timestamp with UTC offset | severity (`TRACE DEBUG INFO WARNING ERROR CRITICAL`) | Rubberduck version | process id | managed thread id | session id (one per add-in load) | correlation id (`-` outside a scope) | component | message `{structured properties}`.
Exceptions are written with type, message, stack trace, `Data`, and up to 10 inner exceptions.
With `<Format>Json</Format>` each entry is one JSON object per line (JSON Lines), with the same fields.

## Configuration (`Logging.xml`)

```xml
<RubberduckLogging>
  <MinimumLevel>Info</MinimumLevel>          <!-- Trace|Debug|Info|Warning|Error|Critical|Off -->
  <LogDirectory>%LOCALAPPDATA%\Rubberduck\Logs</LogDirectory>  <!-- env vars expanded; must be absolute -->
  <FileName>Rubberduck.log</FileName>
  <MaxFileSizeKB>5120</MaxFileSizeKB>        <!-- 64..102400; file is also rotated daily -->
  <MaxArchiveFiles>10</MaxArchiveFiles>      <!-- 1..100; oldest archives deleted first -->
  <RetentionDays>14</RetentionDays>          <!-- 0 = off; older *.log/*.txt/*.json/*.zip in Logs\ and Logs\archive\ deleted at startup -->
  <Async>true</Async>                        <!-- background writer; never blocks the VBE -->
  <AsyncQueueLimit>10000</AsyncQueueLimit>   <!-- excess entries are discarded, never block -->
  <Format>Text</Format>                      <!-- Text|Json -->
  <WriteToDebugger>false</WriteToDebugger>
</RubberduckLogging>
```

A missing, corrupt or out-of-range file falls back to defaults (values are clamped). Changes apply on the next add-in load.

**Level precedence:** `MinimumLevel` in `Logging.xml` applies from add-in activation until settings load. After that, the level in **Rubberduck Settings > General > Minimum log level** applies, and changing it takes effect immediately. Upstream used to switch logging to *Off* automatically after the first run. Now it drops to *Info* instead, and an automatic *Off* is migrated to *Info* once. An *Off* that the user chose explicitly is kept.

## API (for Rubberduck components, extensions and plugins)

```csharp
using Rubberduck.Diagnostics;

private static readonly IRubberduckLogger Log = RubberduckLog.For("MyPlugin.Exporter"); // or RubberduckLog.For<MyType>()

Log.Info("Export started.", LoggerExtensions.Props("modules", count));
Log.Warning("Falling back to default encoding.");
Log.Error(exception, "Export failed.");
Log.Critical(exception, "Unrecoverable state.");
if (Log.IsEnabled(LogSeverity.Debug)) { Log.Debug(BuildExpensiveMessage()); }

// Timed operation with its own correlation id: logs "started" (Debug), then "completed in N ms" or "failed after N ms".
using (var op = Log.BeginOperation("Export project"))
{
    op.Run(() => Export());          // marks failure and rethrows on exception
    // or: try { ... } catch (Exception e) { op.Fail(e, LogSeverity.Critical); }
}

// Correlate related work explicitly (flows across await / Task.Run).
using (CorrelationContext.BeginScope()) { ... }

// Never log code or secrets; describe them instead.
Log.Debug("Parsing " + LogSafe.DescribeCode(moduleCode));   // "VBA code (12 lines, 340 chars, sha256:1f2e3d4c)"
Log.Debug("Using credential " + LogSafe.Secret(password));  // "***REDACTED***"

// Add a section to diagnostic reports.
DiagnosticReport.RegisterContributor(new MyPluginStateContributor()); // implements IDiagnosticReportContributor
```

Host-level calls (Rubberduck itself makes these; plugins don't need to):
`RubberduckLog.Initialize(options, version)`, `RubberduckLog.SetMinimumLevel(level)`, `RubberduckLog.Flush()`, `GlobalExceptionMonitor.Install(dispatcher)` / `Uninstall()`, `DiagnosticReport.Export()`.

## Architecture

```
Rubberduck.Main (Extension.cs: COM entry point)
  ├─ OnConnection → RubberduckLog.Initialize(LoggingOptions.Load(), version) + GlobalExceptionMonitor
  ├─ lifecycle operations: COM activation, VBE hooks, initialization, IoC setup, App.Startup, shutdown, disconnection
  └─ menu: Rubberduck > Export Diagnostic Report... (ExportDiagnosticReportCommand in Rubberduck.Core)
Rubberduck.Core (LogLevelHelper → RubberduckLog.SetMinimumLevel; settings dialog "show log folder")
Rubberduck.Diagnostics
  ├─ IRubberduckLogger / LoggerExtensions / OperationScope / CorrelationContext   (public API)
  ├─ SensitiveDataRedactor / LogSafe                                              (redaction)
  ├─ LoggingOptions / LogRetention                                                (configuration, retention)
  ├─ GlobalExceptionMonitor                                                       (AppDomain, TaskScheduler, WPF Dispatcher)
  ├─ DiagnosticReport / IDiagnosticReportContributor                              (report export)
  └─ Internal: NLog configuration (File target + AsyncTargetWrapper), layout renderers rd-*, file system abstraction
```

**Safety guarantees**
- No logging call throws. NLog runs with `ThrowExceptions=false`, `ThrowConfigExceptions=false`, and its internal logger is off.
- Re-entrant logging on the same thread (for example a `ToString()` that logs) is dropped, so logging can't recurse.
- Property values are converted to strings on the calling thread. A failing `ToString()` is logged as `<ToString failed: …>`.
- The async queue is bounded and discards entries when full. The VBE is never blocked.
- Unhandled-exception monitoring only observes. It never marks exceptions handled or observed, so host behavior is unchanged. The AppDomain may be shared with other managed add-ins.
- Multiple Office processes can log to the same file (`ConcurrentWrites`, file not held open).

**Redaction** (applied at write time to messages, exceptions and properties, and again when exporting reports):
- `key=value` / `key: value` secrets (password, pwd, secret, token, api key, client secret, credential, sig, …).
- Authorization headers (Bearer/Basic/…), `user:password@` in URLs, JWTs, GitHub/Slack/AWS/Google key formats.
- E-mail addresses.
- The user profile path (→ `%USERPROFILE%`) and user name.
- Blocks of two or more VBA-looking lines → `[VBA source code redacted: N lines]`.
- Properties whose names look secret (`*password*`, `*token*`, `*key*`, `*secret*`, `*auth*`, `*session*`, …) are masked entirely.

Redaction is a safety net. Callers must still never pass secrets or VBA code: use `LogSafe`.

## Diagnostic report

**Rubberduck > Export Diagnostic Report...** (or `DiagnosticReport.Export()`) writes a zip with:
- `report.txt`: environment (OS, host, bitness, CLR/.NET release, culture, elevation, memory), logging configuration, VBE add-in registrations from HKCU/HKLM with their COM registration scope (shows MZ-Tools/Rubberduck coexistence), loaded assemblies, contributor sections, and the last 500 log lines.
- `logs/`: the active log and the 3 newest archives (up to 5 MB each, newest content).

All content passes through the redactor. The folder opens after export.

## Tests

`RubberduckTests\Diagnostics\` (category `Diagnostics`, 69 tests): redaction rules, structured fields, all severities, level filtering and runtime changes, legacy NLog loggers, exceptions with inner exceptions, file output, async flush, JSON format, rotation and archive limits, failure safety (throwing `ToString`, throwing target, recursion, uninitialized use), operation scopes, correlation (nesting, async flow, async writer), exception monitor, options load/save/clamp/fallback, retention, report sections, contributors, export zip.

```
dotnet test RubberduckTests\bin\RubberduckTests.dll --filter TestCategory=Diagnostics
```
