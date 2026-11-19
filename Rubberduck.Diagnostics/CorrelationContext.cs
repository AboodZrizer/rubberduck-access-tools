using System;
using System.Runtime.Remoting.Messaging;

namespace Rubberduck.Diagnostics
{
    /// <summary>
    /// Ambient correlation id that flows with the logical call context (across await/Task.Run),
    /// written with every log entry so related entries can be grouped.
    /// </summary>
    public static class CorrelationContext
    {
        private const string SlotName = "Rubberduck.Diagnostics.CorrelationId";

        /// <summary>The current correlation id, or null outside any scope.</summary>
        public static string Current
        {
            get
            {
                try
                {
                    return CallContext.LogicalGetData(SlotName) as string;
                }
                catch
                {
                    return null;
                }
            }
        }

        /// <summary>Creates a new short, random correlation id.</summary>
        public static string NewId() => Guid.NewGuid().ToString("N").Substring(0, 12);

        /// <summary>
        /// Starts a correlation scope. Disposing it restores the previous id.
        /// </summary>
        /// <param name="correlationId">Id to use; a new one is generated when null or empty.</param>
        public static IDisposable BeginScope(string correlationId = null)
        {
            var previous = Current;
            Set(string.IsNullOrEmpty(correlationId) ? NewId() : correlationId);
            return new Scope(previous);
        }

        private static void Set(string value)
        {
            try
            {
                // Strings are immutable, so sharing them across the logical call context is safe.
                CallContext.LogicalSetData(SlotName, value);
            }
            catch
            {
                // Correlation is best-effort; never let it break the caller.
            }
        }

        private sealed class Scope : IDisposable
        {
            private readonly string _previous;
            private bool _disposed;

            public Scope(string previous)
            {
                _previous = previous;
            }

            public void Dispose()
            {
                if (_disposed)
                {
                    return;
                }
                _disposed = true;
                Set(_previous);
            }
        }
    }
}
