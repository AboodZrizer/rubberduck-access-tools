using System;
using System.Collections.Generic;

namespace Rubberduck.Diagnostics
{
    /// <summary>
    /// Convenience methods for <see cref="IRubberduckLogger"/>.
    /// </summary>
    public static class LoggerExtensions
    {
        public static void Trace(this IRubberduckLogger logger, string message, IReadOnlyDictionary<string, object> properties = null)
            => logger?.Log(LogSeverity.Trace, message, null, properties);

        public static void Debug(this IRubberduckLogger logger, string message, IReadOnlyDictionary<string, object> properties = null)
            => logger?.Log(LogSeverity.Debug, message, null, properties);

        public static void Info(this IRubberduckLogger logger, string message, IReadOnlyDictionary<string, object> properties = null)
            => logger?.Log(LogSeverity.Info, message, null, properties);

        public static void Warning(this IRubberduckLogger logger, string message, IReadOnlyDictionary<string, object> properties = null)
            => logger?.Log(LogSeverity.Warning, message, null, properties);

        public static void Warning(this IRubberduckLogger logger, Exception exception, string message, IReadOnlyDictionary<string, object> properties = null)
            => logger?.Log(LogSeverity.Warning, message, exception, properties);

        public static void Error(this IRubberduckLogger logger, string message, IReadOnlyDictionary<string, object> properties = null)
            => logger?.Log(LogSeverity.Error, message, null, properties);

        public static void Error(this IRubberduckLogger logger, Exception exception, string message, IReadOnlyDictionary<string, object> properties = null)
            => logger?.Log(LogSeverity.Error, message, exception, properties);

        public static void Critical(this IRubberduckLogger logger, string message, IReadOnlyDictionary<string, object> properties = null)
            => logger?.Log(LogSeverity.Critical, message, null, properties);

        public static void Critical(this IRubberduckLogger logger, Exception exception, string message, IReadOnlyDictionary<string, object> properties = null)
            => logger?.Log(LogSeverity.Critical, message, exception, properties);

        /// <summary>
        /// Logs the start of an operation and, when the returned scope is disposed, its completion and duration
        /// (or its failure, if <see cref="OperationScope.Fail"/> was called). The operation runs in its own correlation scope.
        /// </summary>
        /// <example>
        /// using (var op = logger.BeginOperation("Load settings"))
        /// {
        ///     try { Load(); } catch (Exception e) { op.Fail(e); throw; }
        /// }
        /// </example>
        public static OperationScope BeginOperation(this IRubberduckLogger logger, string operationName,
            LogSeverity completionSeverity = LogSeverity.Info)
            => new OperationScope(logger, operationName, completionSeverity);

        /// <summary>Creates a property dictionary from alternating name/value arguments: Props("file", path, "count", 3).</summary>
        public static IReadOnlyDictionary<string, object> Props(params object[] nameValuePairs)
        {
            var result = new Dictionary<string, object>();
            if (nameValuePairs == null)
            {
                return result;
            }

            for (var i = 0; i + 1 < nameValuePairs.Length; i += 2)
            {
                result[nameValuePairs[i]?.ToString() ?? "null"] = nameValuePairs[i + 1];
            }
            return result;
        }
    }
}
