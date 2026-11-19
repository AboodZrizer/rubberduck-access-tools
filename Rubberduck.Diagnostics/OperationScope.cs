using System;
using System.Diagnostics;

namespace Rubberduck.Diagnostics
{
    /// <summary>
    /// Times an operation and logs its start, completion or failure. Created by <see cref="LoggerExtensions.BeginOperation"/>.
    /// Also opens a correlation scope so all entries written during the operation share one correlation id.
    /// </summary>
    public sealed class OperationScope : IDisposable
    {
        private readonly IRubberduckLogger _logger;
        private readonly LogSeverity _completionSeverity;
        private readonly Stopwatch _stopwatch;
        private readonly IDisposable _correlation;
        private Exception _failure;
        private LogSeverity _failureSeverity = LogSeverity.Error;
        private bool _disposed;

        internal OperationScope(IRubberduckLogger logger, string operationName, LogSeverity completionSeverity)
        {
            _logger = logger;
            _completionSeverity = completionSeverity;
            OperationName = string.IsNullOrWhiteSpace(operationName) ? "operation" : operationName;
            _correlation = CorrelationContext.BeginScope();
            CorrelationId = CorrelationContext.Current;
            _logger?.Log(LogSeverity.Debug, $"{OperationName} started.");
            _stopwatch = Stopwatch.StartNew();
        }

        public string OperationName { get; }
        public string CorrelationId { get; }
        public TimeSpan Elapsed => _stopwatch.Elapsed;

        /// <summary>Whether <see cref="Fail"/> has been called.</summary>
        public bool HasFailed => _failure != null;

        /// <summary>Marks the operation as failed. The failure is logged (default: as an error) when the scope is disposed.</summary>
        public void Fail(Exception exception, LogSeverity severity = LogSeverity.Error)
        {
            _failure = exception ?? new Exception("Operation failed.");
            _failureSeverity = severity == LogSeverity.Off ? LogSeverity.Error : severity;
        }

        /// <summary>Runs <paramref name="action"/>; if it throws, marks the operation failed and rethrows.</summary>
        public void Run(Action action)
        {
            try
            {
                action();
            }
            catch (Exception e)
            {
                Fail(e);
                throw;
            }
        }

        public void Dispose()
        {
            if (_disposed)
            {
                return;
            }
            _disposed = true;
            _stopwatch.Stop();

            var properties = LoggerExtensions.Props("operation", OperationName, "durationMs", _stopwatch.ElapsedMilliseconds);
            if (_failure != null)
            {
                _logger?.Log(_failureSeverity, $"{OperationName} failed after {_stopwatch.ElapsedMilliseconds} ms.", _failure, properties);
            }
            else
            {
                _logger?.Log(_completionSeverity, $"{OperationName} completed in {_stopwatch.ElapsedMilliseconds} ms.", null, properties);
            }

            _correlation.Dispose();
        }
    }
}
