using System.Linq;
using NLog;
using Rubberduck.Diagnostics;
using System;
using System.Collections.Generic;

namespace Rubberduck.Common
{
    public static class LogLevelHelper
    {
        private static readonly Lazy<IEnumerable<LogLevel>> _logLevels = new Lazy<IEnumerable<LogLevel>>(GetLogLevels);

        private static readonly Logger Logger = LogManager.GetCurrentClassLogger();
        private static string LogHeader;
        private static bool IsLogHeaderWritten;

        public static IEnumerable<LogLevel> LogLevels => _logLevels.Value;

        private static IEnumerable<LogLevel> GetLogLevels()
        {
            var logLevels = new List<LogLevel>
            {
                LogLevel.Off
            };

            for (var logLevelOrdinal = 0; logLevelOrdinal <= 5; logLevelOrdinal++)
            {
                logLevels.Add(LogLevel.FromOrdinal(logLevelOrdinal));
            }
            return logLevels;
        }

        public static int MinLogLevel()
        {
            return GetLogLevels().Min(lvl => lvl.Ordinal);
        }

        public static int MaxLogLevel()
        {
            return GetLogLevels().Max(lvl => lvl.Ordinal);
        }

        public static void SetDebugInfo(string value)
        {
            LogHeader = value;
            IsLogHeaderWritten = false;
        }

        public static void SetMinimumLogLevel(LogLevel minimumLogLevel)
        {
            if (LogManager.GlobalThreshold == minimumLogLevel && IsLogHeaderWritten == true)
            {
                return;
            }
            if (IsLogHeaderWritten == true)
            {
                Logger.Log(LogLevel.Info, "Minimum log level changing from " +
                    LogManager.GlobalThreshold.Name +
                    " to " + minimumLogLevel.Name);
            }

            // The diagnostics system owns the logging configuration (targets, rules, thresholds).
            RubberduckLog.SetMinimumLevel(minimumLogLevel == LogLevel.Off
                ? LogSeverity.Off
                : (LogSeverity)minimumLogLevel.Ordinal);
            if (minimumLogLevel == LogLevel.Off)
            {
                return;
            }

            if (!IsLogHeaderWritten)
            {
                Logger.Log(minimumLogLevel, LogHeader);
                IsLogHeaderWritten = true;
            }
        }

    }
}
