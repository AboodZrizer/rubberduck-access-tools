using System;
using System.Collections.Generic;

namespace Rubberduck.Diagnostics
{
    /// <summary>
    /// Logging API for Rubberduck components, extensions and plugins. Obtain instances from <see cref="RubberduckLog.For(string)"/>.
    /// </summary>
    /// <remarks>
    /// Implementations never throw: a failure while logging is swallowed and never reaches the caller.
    /// Messages, exceptions and properties are redacted before they are written (see <see cref="SensitiveDataRedactor"/>),
    /// but callers must still never pass passwords, tokens or VBA source code. Use <see cref="LogSafe"/> to describe such data.
    /// </remarks>
    public interface IRubberduckLogger
    {
        /// <summary>The component name written with every entry (e.g. "Rubberduck.Parsing" or "MyPlugin.Exporter").</summary>
        string Component { get; }

        /// <summary>Whether entries of the given severity would currently be written. Use it to skip expensive message building.</summary>
        bool IsEnabled(LogSeverity severity);

        /// <summary>Writes an entry. Never throws.</summary>
        /// <param name="severity">Entry severity. <see cref="LogSeverity.Off"/> is ignored.</param>
        /// <param name="message">Human-readable message.</param>
        /// <param name="exception">Optional exception; its type, message, stack trace, data and inner exceptions are logged.</param>
        /// <param name="properties">Optional structured properties (written as key=value pairs).</param>
        void Log(LogSeverity severity, string message, Exception exception = null, IReadOnlyDictionary<string, object> properties = null);
    }
}
