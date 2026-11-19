using System;
using System.Threading.Tasks;
using System.Windows.Threading;

namespace Rubberduck.Diagnostics
{
    /// <summary>
    /// Logs unhandled exceptions (AppDomain, unobserved tasks, WPF dispatcher) without changing how they are handled:
    /// nothing is marked handled or observed, so host behavior is unchanged. Install/Uninstall are idempotent.
    /// </summary>
    /// <remarks>
    /// The AppDomain may be shared with other managed add-ins, so an entry can originate outside Rubberduck.
    /// </remarks>
    public static class GlobalExceptionMonitor
    {
        private static readonly object SyncRoot = new object();
        private static readonly IRubberduckLogger Logger = RubberduckLog.For("Rubberduck.UnhandledExceptions");
        private static bool _installed;
        private static Dispatcher _dispatcher;

        public static bool IsInstalled => _installed;

        /// <summary>Subscribes to AppDomain and TaskScheduler unhandled-exception events, and optionally a WPF dispatcher.</summary>
        public static void Install(Dispatcher dispatcher = null)
        {
            try
            {
                lock (SyncRoot)
                {
                    if (!_installed)
                    {
                        AppDomain.CurrentDomain.UnhandledException += OnUnhandledException;
                        TaskScheduler.UnobservedTaskException += OnUnobservedTaskException;
                        _installed = true;
                    }

                    if (dispatcher != null && _dispatcher == null)
                    {
                        _dispatcher = dispatcher;
                        _dispatcher.UnhandledException += OnDispatcherUnhandledException;
                    }
                }
            }
            catch
            {
                // monitoring is optional
            }
        }

        /// <summary>Unsubscribes from all events.</summary>
        public static void Uninstall()
        {
            try
            {
                lock (SyncRoot)
                {
                    if (_installed)
                    {
                        AppDomain.CurrentDomain.UnhandledException -= OnUnhandledException;
                        TaskScheduler.UnobservedTaskException -= OnUnobservedTaskException;
                        _installed = false;
                    }

                    if (_dispatcher != null)
                    {
                        _dispatcher.UnhandledException -= OnDispatcherUnhandledException;
                        _dispatcher = null;
                    }
                }
            }
            catch
            {
                // ignore
            }
        }

        internal static void OnUnhandledException(object sender, UnhandledExceptionEventArgs e)
        {
            var message = e.IsTerminating
                ? "Unhandled exception in the host AppDomain. The runtime is terminating."
                : "Unhandled exception in the host AppDomain. The runtime continues running.";
            Logger.Log(LogSeverity.Critical, message, e.ExceptionObject as Exception,
                LoggerExtensions.Props("source", "AppDomain", "isTerminating", e.IsTerminating,
                    "exceptionType", e.ExceptionObject?.GetType().FullName));
            if (e.IsTerminating)
            {
                RubberduckLog.Flush(TimeSpan.FromSeconds(2));
            }
        }

        internal static void OnUnobservedTaskException(object sender, UnobservedTaskExceptionEventArgs e)
        {
            Logger.Log(LogSeverity.Error, "Unobserved task exception.", e.Exception, LoggerExtensions.Props("source", "TaskScheduler"));
        }

        private static void OnDispatcherUnhandledException(object sender, DispatcherUnhandledExceptionEventArgs e)
        {
            Logger.Log(LogSeverity.Critical, "Unhandled exception on the UI dispatcher.", e.Exception,
                LoggerExtensions.Props("source", "Dispatcher", "handledByOtherHandler", e.Handled));
        }
    }
}
