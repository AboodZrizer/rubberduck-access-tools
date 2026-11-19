using System;
using System.Xml;
using System.Xml.Serialization;
using Rubberduck.Diagnostics.Internal;
using Path = System.IO.Path;

namespace Rubberduck.Diagnostics
{
    /// <summary>Log file format.</summary>
    public enum LogFormat
    {
        /// <summary>One pipe-delimited line per entry (exceptions on following lines).</summary>
        Text,
        /// <summary>One JSON object per line (JSON Lines), for tooling.</summary>
        Json
    }

    /// <summary>
    /// Logging configuration. Loaded from <c>%LOCALAPPDATA%\Rubberduck\Logging.xml</c> (created with defaults when missing).
    /// Invalid or missing values fall back to defaults; numeric values are clamped to safe ranges.
    /// </summary>
    [XmlRoot("RubberduckLogging")]
    public sealed class LoggingOptions
    {
        public const string ConfigFileName = "Logging.xml";

        /// <summary>Minimum severity written before Rubberduck's own settings are applied (the settings dialog overrides it at startup).</summary>
        public LogSeverity MinimumLevel { get; set; } = LogSeverity.Info;

        /// <summary>Log folder. Environment variables are expanded. Default: %LOCALAPPDATA%\Rubberduck\Logs.</summary>
        public string LogDirectory { get; set; } = DefaultLogDirectory;

        /// <summary>Active log file name.</summary>
        public string FileName { get; set; } = "Rubberduck.log";

        /// <summary>Size at which the active file is archived (KB). Range 64 KB to 100 MB, default 5 MB.</summary>
        public int MaxFileSizeKB { get; set; } = 5120;

        /// <summary>Number of archived files kept (oldest are deleted first). Range 1 to 100, default 10.</summary>
        public int MaxArchiveFiles { get; set; } = 10;

        /// <summary>Log and archive files older than this many days are deleted at startup. 0 disables age-based cleanup. Default 14.</summary>
        public int RetentionDays { get; set; } = 14;

        /// <summary>Write entries on a background thread so logging never blocks the VBE. Default true.</summary>
        public bool Async { get; set; } = true;

        /// <summary>Maximum queued entries when <see cref="Async"/> is on; excess entries are discarded rather than blocking. Default 10000.</summary>
        public int AsyncQueueLimit { get; set; } = 10000;

        /// <summary>Text or JSON Lines output.</summary>
        public LogFormat Format { get; set; } = LogFormat.Text;

        /// <summary>Also write entries to an attached debugger (OutputDebugString). Default false.</summary>
        public bool WriteToDebugger { get; set; }

        [XmlIgnore]
        public static string RubberduckLocalDirectory =>
            Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), "Rubberduck");

        [XmlIgnore]
        public static string DefaultLogDirectory => Path.Combine(RubberduckLocalDirectory, "Logs");

        [XmlIgnore]
        public static string DefaultConfigPath => Path.Combine(RubberduckLocalDirectory, ConfigFileName);

        /// <summary>The log folder with environment variables expanded, or the default folder if the configured one is unusable.</summary>
        [XmlIgnore]
        public string ResolvedLogDirectory
        {
            get
            {
                try
                {
                    if (!string.IsNullOrWhiteSpace(LogDirectory))
                    {
                        var expanded = Environment.ExpandEnvironmentVariables(LogDirectory.Trim());
                        if (Path.IsPathRooted(expanded))
                        {
                            return Path.GetFullPath(expanded);
                        }
                    }
                }
                catch
                {
                    // fall through to default
                }
                return DefaultLogDirectory;
            }
        }

        [XmlIgnore]
        public string ResolvedFileName
        {
            get
            {
                var name = FileName;
                if (string.IsNullOrWhiteSpace(name) || name.IndexOfAny(Path.GetInvalidFileNameChars()) >= 0)
                {
                    return "Rubberduck.log";
                }
                return name.Trim();
            }
        }

        /// <summary>Clamps values to safe ranges. Returns this instance.</summary>
        public LoggingOptions Normalize()
        {
            if (!Enum.IsDefined(typeof(LogSeverity), MinimumLevel))
            {
                MinimumLevel = LogSeverity.Info;
            }
            if (!Enum.IsDefined(typeof(LogFormat), Format))
            {
                Format = LogFormat.Text;
            }
            MaxFileSizeKB = Clamp(MaxFileSizeKB, 64, 100 * 1024);
            MaxArchiveFiles = Clamp(MaxArchiveFiles, 1, 100);
            RetentionDays = Clamp(RetentionDays, 0, 3650);
            AsyncQueueLimit = Clamp(AsyncQueueLimit, 100, 1000000);
            return this;
        }

        public LoggingOptions Clone() => (LoggingOptions)MemberwiseClone();

        /// <summary>
        /// Loads options from <paramref name="path"/> (default: <see cref="DefaultConfigPath"/>). Never throws:
        /// a missing file is created with defaults (best effort) and an unreadable one yields defaults.
        /// </summary>
        public static LoggingOptions Load(string path = null)
        {
            path = path ?? DefaultConfigPath;
            var fs = DiagnosticsFileSystem.Current;
            try
            {
                if (fs.File.Exists(path))
                {
                    using (var stream = fs.File.OpenRead(path))
                    using (var reader = XmlReader.Create(stream, new XmlReaderSettings { DtdProcessing = DtdProcessing.Prohibit, XmlResolver = null }))
                    {
                        var loaded = (LoggingOptions)new XmlSerializer(typeof(LoggingOptions)).Deserialize(reader);
                        return (loaded ?? new LoggingOptions()).Normalize();
                    }
                }

                var defaults = new LoggingOptions();
                TrySave(defaults, path);
                return defaults;
            }
            catch
            {
                return new LoggingOptions();
            }
        }

        /// <summary>Saves options to <paramref name="path"/>. Returns false on failure (never throws).</summary>
        public static bool TrySave(LoggingOptions options, string path = null)
        {
            try
            {
                path = path ?? DefaultConfigPath;
                var fs = DiagnosticsFileSystem.Current;
                fs.Directory.CreateDirectory(Path.GetDirectoryName(path));
                var settings = new XmlWriterSettings { Indent = true };
                using (var stream = fs.File.Create(path))
                using (var writer = XmlWriter.Create(stream, settings))
                {
                    new XmlSerializer(typeof(LoggingOptions)).Serialize(writer, options);
                }
                return true;
            }
            catch
            {
                return false;
            }
        }

        private static int Clamp(int value, int min, int max) => value < min ? min : value > max ? max : value;
    }
}
