using System;
using System.Collections.Generic;
using NLog;
using NLog.Targets;
using Rubberduck.Diagnostics.Internal;

namespace Rubberduck.Diagnostics
{
    /// <summary>A redacted log entry kept in memory for in-application display.</summary>
    public sealed class RecentLogEntry
    {
        public RecentLogEntry(long sequence, DateTime timestamp, LogSeverity severity, string component, string message)
        {
            Sequence = sequence;
            Timestamp = timestamp;
            Severity = severity;
            Component = component;
            Message = message;
        }

        /// <summary>Increasing number, so consumers can ask only for entries they have not seen yet.</summary>
        public long Sequence { get; }
        public DateTime Timestamp { get; }
        public LogSeverity Severity { get; }
        public string Component { get; }
        public string Message { get; }
    }

    /// <summary>
    /// Bounded in-memory buffer of the most recent log entries of this session (all components), already redacted.
    /// Fed by an NLog target that the logging configuration always includes; the buffer never grows beyond its capacity.
    /// </summary>
    public static class RecentLogEntries
    {
        public const int Capacity = 1000;

        private static readonly object SyncRoot = new object();
        private static readonly RecentLogEntry[] Buffer = new RecentLogEntry[Capacity];
        private static long _next;

        /// <summary>Entries with a sequence number greater than <paramref name="afterSequence"/>, oldest first.</summary>
        public static IReadOnlyList<RecentLogEntry> Since(long afterSequence = -1)
        {
            lock (SyncRoot)
            {
                var first = Math.Max(afterSequence + 1, Math.Max(0, _next - Capacity));
                var result = new List<RecentLogEntry>((int)Math.Max(0, _next - first));
                for (var sequence = first; sequence < _next; sequence++)
                {
                    result.Add(Buffer[sequence % Capacity]);
                }
                return result;
            }
        }

        internal static void Add(DateTime timestamp, LogSeverity severity, string component, string message)
        {
            lock (SyncRoot)
            {
                Buffer[_next % Capacity] = new RecentLogEntry(_next, timestamp, severity, component, message);
                _next++;
            }
        }

        internal static void Clear()
        {
            lock (SyncRoot)
            {
                Array.Clear(Buffer, 0, Buffer.Length);
                _next = 0;
            }
        }
    }

    /// <summary>NLog target writing into <see cref="RecentLogEntries"/>.</summary>
    [Target("rd-recent")]
    internal sealed class RecentEntriesTarget : TargetWithLayout
    {
        public RecentEntriesTarget()
        {
            Name = "rd-recent";
            Layout = "${rd-redact:inner=${message}}${rd-properties}${onexception:inner= | ${rd-redact:inner=${exception:format=Type,Message}}}";
        }

        protected override void Write(LogEventInfo logEvent)
        {
            RecentLogEntries.Add(logEvent.TimeStamp, SeverityMapping.FromNLog(logEvent.Level), logEvent.LoggerName, RenderLogEvent(Layout, logEvent));
        }
    }
}
