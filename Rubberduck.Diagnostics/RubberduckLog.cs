using System;
using System.Threading;
using System.Threading.Tasks;
using NLog;
using NLog.Common;
using NLog.Targets;
using Rubberduck.Diagnostics.Internal;

namespace Rubberduck.Diagnostics
{
    /// <summary>
    /// Entry point of the logging system. Rubberduck initializes it once per add-in load; components and plugins
    /// get loggers with <see cref="For(string)"/>.
    /// </summary>
    /// <remarks>
    /// The system configures the process-wide NLog <see cref="LogManager"/>, so existing <c>LogManager.GetCurrentClassLogger()</c>
    /// loggers in Rubberduck write to the same files with the same layout, redaction and level.
    /// No method of this class throws.
    /// </remarks>
    public static class RubberduckLog
    {
        private static readonly object SyncRoot = new object();
        private static LoggingOptions _options = new LoggingOptions();
        private static LogSeverity _minimumLevel = LogSeverity.Info;
        private static string _sessionId = CorrelationContext.NewId();
        private static string _version = "0.0.0.0";

        /// <summary>Id of the current add-in session, written with every entry.</summary>
        public static string SessionId => _sessionId;

        /// <summary>Version written with every entry.</summary>
        public static string ApplicationVersion => _version;

        /// <summary>Whether <see cref="Initialize"/> has completed.</summary>
        public static bool IsInitialized { get; private set; }

        /// <summary>A copy of the active options.</summary>
        public static LoggingOptions Options
        {
            get
            {
                lock (SyncRoot)
                {
                    return _options.Clone();
                }
            }
        }

        /// <summary>The effective minimum severity.</summary>
        public static LogSeverity MinimumLevel => _minimumLevel;

        /// <summary>Folder containing the active log file.</summary>
        public static string LogDirectory => Options.ResolvedLogDirectory;

        /// <summary>Full path of the active log file.</summary>
        public static string LogFilePath
        {
            get
            {
                var options = Options;
                return System.IO.Path.Combine(options.ResolvedLogDirectory, options.ResolvedFileName);
            }
        }

        /// <summary>Gets a logger for a component, extension or plugin.</summary>
        public static IRubberduckLogger For(string component) => new NLogRubberduckLogger(component);

        /// <summary>Gets a logger named after <typeparamref name="T"/>'s full name.</summary>
        public static IRubberduckLogger For<T>() => For(typeof(T));

        /// <summary>Gets a logger named after <paramref name="type"/>'s full name.</summary>
        public static IRubberduckLogger For(Type type) => For(type?.FullName ?? "Rubberduck");

        /// <summary>
        /// Configures logging. Safe to call more than once (the latest call wins); starts a new session id.
        /// </summary>
        /// <param name="options">Options; null loads them from <see cref="LoggingOptions.DefaultConfigPath"/>.</param>
        /// <param name="applicationVersion">Version written with each entry.</param>
        public static void Initialize(LoggingOptions options = null, string applicationVersion = null)
        {
            InitializeCore(options, applicationVersion, null);
        }

        internal static void InitializeCore(LoggingOptions options, string applicationVersion, Target additionalTarget)
        {
            try
            {
                options = (options ?? LoggingOptions.Load()).Clone().Normalize();
                lock (SyncRoot)
                {
                    _options = options;
                    _minimumLevel = options.MinimumLevel;
                    _sessionId = CorrelationContext.NewId();
                    if (!string.IsNullOrWhiteSpace(applicationVersion))
                    {
                        _version = applicationVersion;
                    }

                    // Logging must never throw into Rubberduck or the host, and NLog's own diagnostics stay off
                    // so that a logging failure can never produce more logging.
                    LogManager.ThrowExceptions = false;
                    LogManager.ThrowConfigExceptions = false;
                    InternalLogger.LogLevel = LogLevel.Off;

                    GlobalDiagnosticsContext.Set("RubberduckVersion", _version);
                    LogManager.Configuration = LoggingConfigurator.Build(options, additionalTarget);
                    LogManager.GlobalThreshold = options.MinimumLevel == LogSeverity.Off ? LogLevel.Off : LogLevel.Trace;
                    IsInitialized = true;
                }

                var directory = options.ResolvedLogDirectory;
                var retentionDays = options.RetentionDays;
                Task.Run(() => LogRetention.Apply(directory, retentionDays));
            }
            catch
            {
                // Without logging Rubberduck still works.
            }
        }

        /// <summary>Changes the minimum severity at runtime (e.g. from the settings dialog).</summary>
        public static void SetMinimumLevel(LogSeverity minimum)
        {
            try
            {
                lock (SyncRoot)
                {
                    _minimumLevel = minimum;
                    _options.MinimumLevel = minimum;
                    var config = LogManager.Configuration;
                    if (config != null)
                    {
                        LoggingConfigurator.ApplyLevel(config, minimum);
                    }
                    LogManager.GlobalThreshold = minimum == LogSeverity.Off ? LogLevel.Off : LogLevel.Trace;
                    LogManager.ReconfigExistingLoggers();
                }
            }
            catch
            {
                // ignore
            }
        }

        /// <summary>Writes all queued entries. Call before the host may unload the add-in. Never throws.</summary>
        public static void Flush(TimeSpan? timeout = null)
        {
            try
            {
                LogManager.Flush(timeout ?? TimeSpan.FromSeconds(5));
            }
            catch
            {
                // ignore
            }
        }

        /// <summary>Flushes and detaches all targets. Used on final shutdown and by tests.</summary>
        public static void Shutdown()
        {
            try
            {
                Flush();
                lock (SyncRoot)
                {
                    LogManager.Configuration = null;
                    IsInitialized = false;
                }
            }
            catch
            {
                // ignore
            }
        }
    }
}
