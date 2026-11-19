using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Globalization;
using System.IO.Abstractions;
using System.IO.Compression;
using Rubberduck.Diagnostics.Internal;
using FileAccess = System.IO.FileAccess;
using FileMode = System.IO.FileMode;
using FileShare = System.IO.FileShare;
using SeekOrigin = System.IO.SeekOrigin;
using StreamReader = System.IO.StreamReader;
using StreamWriter = System.IO.StreamWriter;
using StringWriter = System.IO.StringWriter;
using TextWriter = System.IO.TextWriter;
using Path = System.IO.Path;
using System.Linq;
using System.Security.Principal;
using System.Text;
using Microsoft.Win32;

namespace Rubberduck.Diagnostics
{
    /// <summary>
    /// Adds a section to diagnostic reports. Implement and register with <see cref="DiagnosticReport.RegisterContributor"/>
    /// to include extension/plugin state. Output is redacted; never write secrets or VBA source anyway.
    /// </summary>
    public interface IDiagnosticReportContributor
    {
        /// <summary>Section title.</summary>
        string SectionName { get; }

        /// <summary>Writes the section body. Exceptions are caught and reported in place of the section.</summary>
        void Contribute(TextWriter writer);
    }

    /// <summary>
    /// Builds diagnostic reports: environment, logging configuration, VBE add-in registrations (useful for MZ-Tools
    /// coexistence), loaded assemblies, contributor sections and the tail of the log, all passed through
    /// <see cref="SensitiveDataRedactor"/>. Exported as a .zip in %LOCALAPPDATA%\Rubberduck\Diagnostics.
    /// </summary>
    public static class DiagnosticReport
    {
        private static readonly object SyncRoot = new object();
        private static readonly List<IDiagnosticReportContributor> Contributors = new List<IDiagnosticReportContributor>();
        private static readonly IRubberduckLogger Logger = RubberduckLog.For("Rubberduck.Diagnostics.DiagnosticReport");

        /// <summary>Default maximum number of log lines included in the report text.</summary>
        public const int DefaultLogTailLines = 500;

        /// <summary>Maximum bytes copied from each log file into the archive (newest content wins).</summary>
        public const int MaxLogBytesPerFile = 5 * 1024 * 1024;

        public static string DefaultOutputDirectory => Path.Combine(LoggingOptions.RubberduckLocalDirectory, "Diagnostics");

        public static void RegisterContributor(IDiagnosticReportContributor contributor)
        {
            if (contributor == null)
            {
                return;
            }
            lock (SyncRoot)
            {
                if (!Contributors.Contains(contributor))
                {
                    Contributors.Add(contributor);
                }
            }
        }

        public static void UnregisterContributor(IDiagnosticReportContributor contributor)
        {
            lock (SyncRoot)
            {
                Contributors.Remove(contributor);
            }
        }

        /// <summary>Builds the redacted report text. Never throws.</summary>
        public static string BuildText(int logTailLines = DefaultLogTailLines)
        {
            var builder = new StringBuilder();
            using (var writer = new StringWriter(builder, CultureInfo.InvariantCulture))
            {
                writer.WriteLine("Rubberduck Diagnostic Report");
                writer.WriteLine($"Generated (UTC): {DateTime.UtcNow:yyyy-MM-ddTHH:mm:ssZ}");
                writer.WriteLine("Sensitive data (secrets, user name, profile paths, e-mail addresses, VBA source) is redacted.");

                Section(writer, "Environment", WriteEnvironment);
                Section(writer, "Logging", WriteLogging);
                Section(writer, "VBE add-in registrations", WriteAddins);
                Section(writer, "Loaded assemblies", WriteAssemblies);

                IDiagnosticReportContributor[] contributors;
                lock (SyncRoot)
                {
                    contributors = Contributors.ToArray();
                }
                foreach (var contributor in contributors)
                {
                    string name;
                    try
                    {
                        name = contributor.SectionName ?? contributor.GetType().Name;
                    }
                    catch
                    {
                        name = contributor.GetType().Name;
                    }
                    Section(writer, name, contributor.Contribute);
                }

                Section(writer, $"Log tail (last {logTailLines} lines)", w => WriteLogTail(w, logTailLines));
            }
            return SensitiveDataRedactor.Redact(builder.ToString());
        }

        /// <summary>
        /// Writes a .zip with report.txt and the redacted active/archived log files. Returns the archive path, or null on failure.
        /// </summary>
        public static string Export(string outputDirectory = null)
        {
            using (var operation = Logger.BeginOperation("Diagnostic report export"))
            {
                try
                {
                    RubberduckLog.Flush();
                    var fs = DiagnosticsFileSystem.Current;
                    outputDirectory = outputDirectory ?? DefaultOutputDirectory;
                    fs.Directory.CreateDirectory(outputDirectory);
                    var path = Path.Combine(outputDirectory,
                        $"RubberduckDiagnostics_{DateTime.Now:yyyyMMdd_HHmmss}_{CorrelationContext.NewId().Substring(0, 6)}.zip");

                    using (var stream = fs.File.Create(path))
                    using (var zip = new ZipArchive(stream, ZipArchiveMode.Create))
                    {
                        AddText(zip, "report.txt", BuildText());
                        foreach (var log in LogFilesForExport())
                        {
                            AddText(zip, "logs/" + log.Name, SensitiveDataRedactor.Redact(ReadTail(log.FullName, MaxLogBytesPerFile)));
                        }
                    }

                    Logger.Info("Diagnostic report exported.", LoggerExtensions.Props("file", path));
                    return path;
                }
                catch (Exception e)
                {
                    operation.Fail(e);
                    return null;
                }
            }
        }

        private static IEnumerable<IFileInfo> LogFilesForExport()
        {
            var fs = DiagnosticsFileSystem.Current;
            var directory = RubberduckLog.LogDirectory;
            var files = new List<IFileInfo>();
            try
            {
                var active = fs.FileInfo.FromFileName(RubberduckLog.LogFilePath);
                if (active.Exists)
                {
                    files.Add(active);
                }
                var archive = fs.DirectoryInfo.FromDirectoryName(Path.Combine(directory, "archive"));
                if (archive.Exists)
                {
                    files.AddRange(archive.EnumerateFiles().OrderByDescending(f => f.LastWriteTimeUtc).Take(3));
                }
            }
            catch
            {
                // best effort
            }
            return files;
        }

        private static void AddText(ZipArchive zip, string name, string content)
        {
            var entry = zip.CreateEntry(name, CompressionLevel.Optimal);
            using (var writer = new StreamWriter(entry.Open(), new UTF8Encoding(false)))
            {
                writer.Write(content ?? string.Empty);
            }
        }

        private static void Section(TextWriter writer, string title, Action<TextWriter> body)
        {
            writer.WriteLine();
            writer.WriteLine("== " + title + " ==");
            try
            {
                body(writer);
            }
            catch (Exception e)
            {
                writer.WriteLine($"[section failed: {e.GetType().Name}: {e.Message}]");
            }
        }

        private static void WriteEnvironment(TextWriter w)
        {
            var process = Process.GetCurrentProcess();
            w.WriteLine($"Rubberduck version: {RubberduckLog.ApplicationVersion}");
            w.WriteLine($"Session id: {RubberduckLog.SessionId}");
            w.WriteLine($"OS: {Environment.OSVersion.VersionString} ({(Environment.Is64BitOperatingSystem ? "64" : "32")}-bit)");
            w.WriteLine($"Windows product: {RegistryString(RegistryHive.LocalMachine, @"SOFTWARE\Microsoft\Windows NT\CurrentVersion", "ProductName")} {RegistryString(RegistryHive.LocalMachine, @"SOFTWARE\Microsoft\Windows NT\CurrentVersion", "DisplayVersion")}");
            w.WriteLine($"Process: {process.ProcessName} (pid {process.Id}, {(Environment.Is64BitProcess ? "64" : "32")}-bit)");
            try
            {
                var info = process.MainModule?.FileVersionInfo;
                w.WriteLine($"Host: {info?.ProductName} {info?.ProductVersion}");
            }
            catch
            {
                w.WriteLine("Host: unknown");
            }
            w.WriteLine($"CLR: {Environment.Version}; .NET Framework release: {RegistryString(RegistryHive.LocalMachine, @"SOFTWARE\Microsoft\NET Framework Setup\NDP\v4\Full", "Release")}");
            w.WriteLine($"Culture: {CultureInfo.CurrentCulture.Name}; UI culture: {CultureInfo.CurrentUICulture.Name}");
            w.WriteLine($"Elevated: {IsElevated()}");
            w.WriteLine($"Uptime of process: {DateTime.Now - process.StartTime:g}");
            w.WriteLine($"Working set: {process.WorkingSet64 / (1024 * 1024)} MB; GC heap: {GC.GetTotalMemory(false) / (1024 * 1024)} MB");
        }

        private static void WriteLogging(TextWriter w)
        {
            var options = RubberduckLog.Options;
            w.WriteLine($"Initialized: {RubberduckLog.IsInitialized}");
            w.WriteLine($"Minimum level: {RubberduckLog.MinimumLevel}");
            w.WriteLine($"Log file: {RubberduckLog.LogFilePath}");
            w.WriteLine($"Format: {options.Format}; Async: {options.Async} (queue {options.AsyncQueueLimit})");
            w.WriteLine($"Rotation: {options.MaxFileSizeKB} KB or daily, {options.MaxArchiveFiles} archives; retention {options.RetentionDays} days");
            w.WriteLine($"Config file: {LoggingOptions.DefaultConfigPath} (exists: {DiagnosticsFileSystem.Current.File.Exists(LoggingOptions.DefaultConfigPath)})");
        }

        private static void WriteAddins(TextWriter w)
        {
            var locations = new[]
            {
                (RegistryHive.CurrentUser, RegistryView.Registry64, @"Software\Microsoft\VBA\VBE\6.0\Addins64", "HKCU Addins64"),
                (RegistryHive.CurrentUser, RegistryView.Registry32, @"Software\Microsoft\VBA\VBE\6.0\Addins", "HKCU Addins"),
                (RegistryHive.LocalMachine, RegistryView.Registry64, @"Software\Microsoft\VBA\VBE\6.0\Addins64", "HKLM Addins64"),
                (RegistryHive.LocalMachine, RegistryView.Registry32, @"Software\Microsoft\VBA\VBE\6.0\Addins", "HKLM Addins"),
            };
            foreach (var (hive, view, path, label) in locations)
            {
                using (var root = RegistryKey.OpenBaseKey(hive, view))
                using (var key = root.OpenSubKey(path))
                {
                    if (key == null)
                    {
                        continue;
                    }
                    foreach (var progId in key.GetSubKeyNames())
                    {
                        using (var addin = key.OpenSubKey(progId))
                        {
                            w.WriteLine($"{label}: {progId} | LoadBehavior={addin?.GetValue("LoadBehavior")} | {addin?.GetValue("FriendlyName")} | COM class: {ComRegistrationScope(progId)}");
                        }
                    }
                }
            }
        }

        private static string ComRegistrationScope(string progId)
        {
            var scopes = new List<string>();
            using (var hkcu = RegistryKey.OpenBaseKey(RegistryHive.CurrentUser, RegistryView.Default))
            using (var key = hkcu.OpenSubKey(@"Software\Classes\" + progId))
            {
                if (key != null)
                {
                    scopes.Add("HKCU");
                }
            }
            using (var hklm = RegistryKey.OpenBaseKey(RegistryHive.LocalMachine, RegistryView.Default))
            using (var key = hklm.OpenSubKey(@"Software\Classes\" + progId))
            {
                if (key != null)
                {
                    scopes.Add("HKLM");
                }
            }
            return scopes.Count == 0 ? "not found" : string.Join("+", scopes);
        }

        private static void WriteAssemblies(TextWriter w)
        {
            foreach (var assembly in AppDomain.CurrentDomain.GetAssemblies()
                .Select(a => a.GetName())
                .OrderBy(n => n.Name, StringComparer.OrdinalIgnoreCase))
            {
                w.WriteLine($"{assembly.Name} {assembly.Version}");
            }
        }

        private static void WriteLogTail(TextWriter w, int lines)
        {
            var path = RubberduckLog.LogFilePath;
            if (!DiagnosticsFileSystem.Current.File.Exists(path))
            {
                w.WriteLine("(no log file)");
                return;
            }
            var content = ReadTail(path, 512 * 1024);
            foreach (var line in content.Replace("\r\n", "\n").Split('\n').Reverse().Take(lines).Reverse())
            {
                w.WriteLine(line);
            }
        }

        /// <summary>Reads up to <paramref name="maxBytes"/> from the end of a file that may be open for writing.</summary>
        internal static string ReadTail(string path, int maxBytes)
        {
            using (var stream = DiagnosticsFileSystem.Current.File.Open(path, FileMode.Open, FileAccess.Read, FileShare.ReadWrite | FileShare.Delete))
            {
                var start = Math.Max(0, stream.Length - maxBytes);
                stream.Seek(start, SeekOrigin.Begin);
                using (var reader = new StreamReader(stream, Encoding.UTF8))
                {
                    var text = reader.ReadToEnd();
                    if (start > 0)
                    {
                        var firstBreak = text.IndexOf('\n');
                        text = "[...truncated...]" + Environment.NewLine + (firstBreak >= 0 ? text.Substring(firstBreak + 1) : text);
                    }
                    return text;
                }
            }
        }

        private static string RegistryString(RegistryHive hive, string path, string name)
        {
            try
            {
                using (var root = RegistryKey.OpenBaseKey(hive, RegistryView.Default))
                using (var key = root.OpenSubKey(path))
                {
                    return key?.GetValue(name)?.ToString() ?? "unknown";
                }
            }
            catch
            {
                return "unknown";
            }
        }

        private static bool IsElevated()
        {
            try
            {
                using (var identity = WindowsIdentity.GetCurrent())
                {
                    return new WindowsPrincipal(identity).IsInRole(WindowsBuiltInRole.Administrator);
                }
            }
            catch
            {
                return false;
            }
        }
    }
}
