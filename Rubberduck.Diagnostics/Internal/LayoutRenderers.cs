using System;
using System.Linq;
using System.Text;
using NLog;
using NLog.LayoutRenderers;
using NLog.LayoutRenderers.Wrappers;

namespace Rubberduck.Diagnostics.Internal
{
    /// <summary>${rd-correlation}: the ambient correlation id, or "-".</summary>
    [LayoutRenderer("rd-correlation")]
    internal sealed class CorrelationLayoutRenderer : LayoutRenderer
    {
        protected override void Append(StringBuilder builder, LogEventInfo logEvent)
        {
            if (logEvent.Properties.TryGetValue(NLogRubberduckLogger.CorrelationProperty, out var value) && value is string id)
            {
                builder.Append(id);
                return;
            }
            builder.Append(CorrelationContext.Current ?? "-");
        }
    }

    /// <summary>${rd-session}: id of this Rubberduck session (one per add-in load).</summary>
    [LayoutRenderer("rd-session")]
    internal sealed class SessionLayoutRenderer : LayoutRenderer
    {
        protected override void Append(StringBuilder builder, LogEventInfo logEvent)
        {
            builder.Append(RubberduckLog.SessionId);
        }
    }

    /// <summary>${rd-version}: Rubberduck version passed to <see cref="RubberduckLog.Initialize"/>.</summary>
    [LayoutRenderer("rd-version")]
    internal sealed class VersionLayoutRenderer : LayoutRenderer
    {
        protected override void Append(StringBuilder builder, LogEventInfo logEvent)
        {
            builder.Append(RubberduckLog.ApplicationVersion);
        }
    }

    /// <summary>${rd-severity}: TRACE, DEBUG, INFO, WARNING, ERROR, CRITICAL.</summary>
    [LayoutRenderer("rd-severity")]
    internal sealed class SeverityLayoutRenderer : LayoutRenderer
    {
        protected override void Append(StringBuilder builder, LogEventInfo logEvent)
        {
            builder.Append(SeverityMapping.ToName(logEvent.Level));
        }
    }

    /// <summary>${rd-properties}: structured properties as " {key=value, ...}" (redacted), or nothing.</summary>
    [LayoutRenderer("rd-properties")]
    internal sealed class PropertiesLayoutRenderer : LayoutRenderer
    {
        protected override void Append(StringBuilder builder, LogEventInfo logEvent)
        {
            if (!logEvent.HasProperties)
            {
                return;
            }

            var pairs = logEvent.Properties
                .Where(p => !NLogRubberduckLogger.IsInternalProperty(p.Key as string))
                .Select(p => $"{p.Key}={SensitiveDataRedactor.RedactProperty(p.Key as string, p.Value)}")
                .ToList();
            if (pairs.Count > 0)
            {
                builder.Append(" {").Append(string.Join(", ", pairs)).Append('}');
            }
        }
    }

    /// <summary>${rd-redact:inner=...}: applies <see cref="SensitiveDataRedactor"/> to the inner layout.</summary>
    [LayoutRenderer("rd-redact")]
    internal sealed class RedactLayoutRendererWrapper : WrapperLayoutRendererBase
    {
        protected override string Transform(string text) => SensitiveDataRedactor.Redact(text);
    }

    internal static class SeverityMapping
    {
        public static LogLevel ToNLog(LogSeverity severity)
        {
            switch (severity)
            {
                case LogSeverity.Trace: return LogLevel.Trace;
                case LogSeverity.Debug: return LogLevel.Debug;
                case LogSeverity.Info: return LogLevel.Info;
                case LogSeverity.Warning: return LogLevel.Warn;
                case LogSeverity.Error: return LogLevel.Error;
                case LogSeverity.Critical: return LogLevel.Fatal;
                default: return LogLevel.Off;
            }
        }

        public static LogSeverity FromNLog(LogLevel level)
        {
            return level == null || level == LogLevel.Off ? LogSeverity.Off : (LogSeverity)level.Ordinal;
        }

        public static string ToName(LogLevel level)
        {
            switch (FromNLog(level))
            {
                case LogSeverity.Trace: return "TRACE";
                case LogSeverity.Debug: return "DEBUG";
                case LogSeverity.Info: return "INFO";
                case LogSeverity.Warning: return "WARNING";
                case LogSeverity.Error: return "ERROR";
                case LogSeverity.Critical: return "CRITICAL";
                default: return "OFF";
            }
        }
    }
}
