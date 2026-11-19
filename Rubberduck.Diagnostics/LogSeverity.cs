namespace Rubberduck.Diagnostics
{
    /// <summary>
    /// Severity of a log entry. Ordinals match NLog's level ordinals (and Rubberduck's MinimumLogLevel setting).
    /// </summary>
    public enum LogSeverity
    {
        Trace = 0,
        Debug = 1,
        Info = 2,
        Warning = 3,
        Error = 4,
        Critical = 5,
        /// <summary>Disables logging when used as a minimum level. Never used for an entry.</summary>
        Off = 6
    }
}
