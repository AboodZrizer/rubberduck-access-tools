using System.Text;
using Path = System.IO.Path;
using NLog;
using NLog.Config;
using NLog.Layouts;
using NLog.Targets;
using NLog.Targets.Wrappers;

namespace Rubberduck.Diagnostics.Internal
{
    /// <summary>Builds the NLog configuration for <see cref="LoggingOptions"/>.</summary>
    internal static class LoggingConfigurator
    {
        internal const string FileTargetName = "rd-file";
        internal const string DebuggerTargetName = "rd-debugger";

        private const string Timestamp = @"${date:format=yyyy-MM-ddTHH\:mm\:ss.fffzzz}";
        private const string Message = "${rd-redact:inner=${message}}";
        private const string Exception = "${rd-redact:inner=${exception:format=ToString,Data:maxInnerExceptionLevel=10}}";

        internal const string TextLayout =
            Timestamp + "|${rd-severity}|v${rd-version}|pid ${processid}|tid ${threadid}|sid ${rd-session}|cid ${rd-correlation}|${logger}|"
            + Message + "${rd-properties}${onexception:inner=${newline}" + Exception + "}";

        private static volatile bool _renderersRegistered;
        private static readonly object RegistrationLock = new object();

        public static void RegisterLayoutRenderers()
        {
            if (_renderersRegistered)
            {
                return;
            }
            lock (RegistrationLock)
            {
                if (_renderersRegistered)
                {
                    return;
                }
                var renderers = ConfigurationItemFactory.Default.LayoutRenderers;
                renderers.RegisterDefinition("rd-correlation", typeof(CorrelationLayoutRenderer));
                renderers.RegisterDefinition("rd-session", typeof(SessionLayoutRenderer));
                renderers.RegisterDefinition("rd-version", typeof(VersionLayoutRenderer));
                renderers.RegisterDefinition("rd-severity", typeof(SeverityLayoutRenderer));
                renderers.RegisterDefinition("rd-properties", typeof(PropertiesLayoutRenderer));
                renderers.RegisterDefinition("rd-redact", typeof(RedactLayoutRendererWrapper));
                _renderersRegistered = true;
            }
        }

        public static LoggingConfiguration Build(LoggingOptions options, Target additionalTarget = null)
        {
            RegisterLayoutRenderers();

            var config = new LoggingConfiguration();
            var directory = options.ResolvedLogDirectory;
            var baseName = Path.GetFileNameWithoutExtension(options.ResolvedFileName);
            var extension = Path.GetExtension(options.ResolvedFileName);

            var file = new FileTarget(FileTargetName)
            {
                FileName = Path.Combine(directory, options.ResolvedFileName),
                ArchiveFileName = Path.Combine(directory, "archive", baseName + ".{#}" + (string.IsNullOrEmpty(extension) ? ".log" : extension)),
                ArchiveAboveSize = options.MaxFileSizeKB * 1024L,
                ArchiveNumbering = ArchiveNumberingMode.DateAndSequence,
                ArchiveDateFormat = "yyyyMMdd",
                ArchiveEvery = FileArchivePeriod.Day,
                MaxArchiveFiles = options.MaxArchiveFiles,
                // Several Office processes (e.g. Access and Excel) may log to the same file.
                ConcurrentWrites = true,
                KeepFileOpen = false,
                CreateDirs = true,
                Encoding = Encoding.UTF8,
                Layout = options.Format == LogFormat.Json ? BuildJsonLayout() : (Layout)TextLayout
            };

            Target fileTarget = file;
            if (options.Async)
            {
                fileTarget = new AsyncTargetWrapper(file)
                {
                    Name = FileTargetName + "-async",
                    QueueLimit = options.AsyncQueueLimit,
                    OverflowAction = AsyncTargetWrapperOverflowAction.Discard,
                    BatchSize = 200,
                    TimeToSleepBetweenBatches = 50
                };
            }
            config.AddTarget(fileTarget);

            var rule = new LoggingRule("*", fileTarget);
            config.LoggingRules.Add(rule);

            // In-memory copy of recent entries for the Activity panel (bounded, same level and redaction as the file).
            var recent = new RecentEntriesTarget();
            config.AddTarget(recent);
            rule.Targets.Add(recent);

            if (options.WriteToDebugger)
            {
                var debugger = new OutputDebugStringTarget(DebuggerTargetName) { Layout = TextLayout };
                config.AddTarget(debugger);
                rule.Targets.Add(debugger);
            }

            if (additionalTarget != null)
            {
                if (string.IsNullOrEmpty(additionalTarget.Name))
                {
                    // NLog rejects unnamed targets, which would discard the whole configuration.
                    additionalTarget.Name = "rd-extra";
                }
                config.AddTarget(additionalTarget);
                rule.Targets.Add(additionalTarget);
            }

            ApplyLevel(config, options.MinimumLevel);
            return config;
        }

        public static void ApplyLevel(LoggingConfiguration config, LogSeverity minimum)
        {
            foreach (var rule in config.LoggingRules)
            {
                foreach (var level in LogLevel.AllLoggingLevels)
                {
                    if (minimum != LogSeverity.Off && level.Ordinal >= (int)minimum)
                    {
                        rule.EnableLoggingForLevel(level);
                    }
                    else
                    {
                        rule.DisableLoggingForLevel(level);
                    }
                }
            }
        }

        private static JsonLayout BuildJsonLayout()
        {
            var json = new JsonLayout { SuppressSpaces = true };
            json.Attributes.Add(new JsonAttribute("time", Timestamp));
            json.Attributes.Add(new JsonAttribute("level", "${rd-severity}"));
            json.Attributes.Add(new JsonAttribute("version", "${rd-version}"));
            json.Attributes.Add(new JsonAttribute("pid", "${processid}") { Encode = false });
            json.Attributes.Add(new JsonAttribute("tid", "${threadid}") { Encode = false });
            json.Attributes.Add(new JsonAttribute("session", "${rd-session}"));
            json.Attributes.Add(new JsonAttribute("correlation", "${rd-correlation}"));
            json.Attributes.Add(new JsonAttribute("component", "${logger}"));
            json.Attributes.Add(new JsonAttribute("message", Message));
            json.Attributes.Add(new JsonAttribute("properties", "${rd-properties}"));
            json.Attributes.Add(new JsonAttribute("exception", Exception));
            return json;
        }
    }
}
