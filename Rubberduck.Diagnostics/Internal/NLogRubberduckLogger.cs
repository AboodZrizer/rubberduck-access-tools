using System;
using System.Collections.Generic;
using NLog;

namespace Rubberduck.Diagnostics.Internal
{
    /// <summary>
    /// <see cref="IRubberduckLogger"/> backed by NLog. Never throws and drops entries written while another
    /// entry is being written on the same thread (prevents recursive logging, e.g. from a ToString() that logs).
    /// </summary>
    internal sealed class NLogRubberduckLogger : IRubberduckLogger
    {
        internal const string CorrelationProperty = "rd.correlation";

        [ThreadStatic] private static int _depth;

        private readonly Logger _logger;

        public NLogRubberduckLogger(string component)
        {
            Component = string.IsNullOrWhiteSpace(component) ? "Rubberduck" : component;
            _logger = LogManager.GetLogger(Component);
        }

        public string Component { get; }

        internal static bool IsLoggingOnCurrentThread => _depth > 0;

        internal static bool IsInternalProperty(string key) => key != null && key.StartsWith("rd.", StringComparison.Ordinal);

        public bool IsEnabled(LogSeverity severity)
        {
            try
            {
                return severity != LogSeverity.Off && _logger.IsEnabled(SeverityMapping.ToNLog(severity));
            }
            catch
            {
                return false;
            }
        }

        public void Log(LogSeverity severity, string message, Exception exception = null, IReadOnlyDictionary<string, object> properties = null)
        {
            if (severity == LogSeverity.Off || _depth > 0)
            {
                return;
            }

            _depth++;
            try
            {
                var level = SeverityMapping.ToNLog(severity);
                if (!_logger.IsEnabled(level))
                {
                    return;
                }

                var entry = new LogEventInfo(level, Component, message ?? string.Empty) { Exception = exception };
                // Capture the correlation id on the calling thread: with async logging the entry is rendered elsewhere.
                entry.Properties[CorrelationProperty] = CorrelationContext.Current ?? "-";
                if (properties != null)
                {
                    foreach (var pair in properties)
                    {
                        if (pair.Key != null && !IsInternalProperty(pair.Key))
                        {
                            // Snapshot as string now: the object may change or be disposed before an async write.
                            entry.Properties[pair.Key] = SafeToString(pair.Value);
                        }
                    }
                }

                _logger.Log(entry);
            }
            catch
            {
                // A logging failure must never affect Rubberduck or the host.
            }
            finally
            {
                _depth--;
            }
        }

        private static string SafeToString(object value)
        {
            try
            {
                return Convert.ToString(value, System.Globalization.CultureInfo.InvariantCulture);
            }
            catch (Exception e)
            {
                return $"<ToString failed: {e.GetType().Name}>";
            }
        }
    }
}
