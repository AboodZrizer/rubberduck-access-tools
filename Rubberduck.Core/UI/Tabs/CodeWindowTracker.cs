using System;
using System.Collections.Generic;
using System.Runtime.InteropServices;
using NLog;
using Rubberduck.VBEditor.SafeComWrappers.Abstract;
using Timer = System.Windows.Forms.Timer;

namespace Rubberduck.UI.Tabs
{
    public interface ICodeWindowTracker : IDisposable
    {
        /// <summary>Raised on the VBE's UI thread when open code windows, their titles or the active window change.</summary>
        event EventHandler Changed;

        ModuleTabsModel Model { get; }

        /// <summary>Starts polling the VBE. Must be called on the VBE's UI thread.</summary>
        void Start();

        /// <summary>Polls immediately (e.g. after activating a window from a tab).</summary>
        void Refresh();

        /// <summary>Brings the code window with the given key to the front. Returns false if it is no longer open.</summary>
        bool Activate(string key);

        /// <summary>Closes the code window with the given key. Returns false if it is no longer open.</summary>
        bool Close(string key);

        /// <summary>Reopens (shows) the code window of a module that is no longer open. Returns false if the module no longer exists.</summary>
        bool Reopen(OpenCodeWindow window);

        /// <summary>Raises <see cref="Changed"/> after a change that polling cannot see (e.g. pinning a tab).</summary>
        void NotifyChanged();
    }

    /// <summary>
    /// Tracks open VBE code windows by polling <c>VBE.CodePanes</c> on the UI thread (WinForms timer).
    /// Polling instead of window hooks keeps it independent of how the VBE creates, renames and destroys MDI children,
    /// costs a few COM calls per open window per tick, and needs nothing to be unhooked except the timer.
    /// Each Rubberduck instance (one per host process) has its own tracker, so several Access sessions do not interfere.
    /// </summary>
    public sealed class CodeWindowTracker : ICodeWindowTracker
    {
        private const int PollIntervalMs = 400;
        private static readonly Logger Logger = LogManager.GetCurrentClassLogger();

        private readonly IVBE _vbe;
        private Timer _timer;
        private bool _polling;
        private bool _disposed;
        private int _consecutiveFailures;

        public CodeWindowTracker(IVBE vbe)
        {
            _vbe = vbe;
        }

        public event EventHandler Changed;

        public ModuleTabsModel Model { get; } = new ModuleTabsModel();

        public void Start()
        {
            if (_disposed || _timer != null)
            {
                return;
            }

            _timer = new Timer { Interval = PollIntervalMs };
            _timer.Tick += OnTick;
            _timer.Start();
            Refresh();
        }

        private void OnTick(object sender, EventArgs e) => Refresh();

        public void Refresh()
        {
            if (_disposed || _polling)
            {
                return;
            }

            _polling = true;
            try
            {
                var windows = Poll();
                _consecutiveFailures = 0;
                if (Model.Update(windows))
                {
                    Changed?.Invoke(this, EventArgs.Empty);
                }
            }
            catch (Exception exception)
            {
                // The VBE can refuse calls while modal dialogs are open or the host is busy: retry on the next tick,
                // but only log the first failure of a series to keep the log readable.
                if (_consecutiveFailures++ == 0)
                {
                    Logger.Debug(exception, "Polling the VBE code windows failed; retrying.");
                }
            }
            finally
            {
                _polling = false;
            }
        }

        private List<OpenCodeWindow> Poll()
        {
            var result = new List<OpenCodeWindow>();
            string activeKey = null;
            using (var activePane = _vbe.ActiveCodePane)
            {
                if (activePane != null && !activePane.IsWrappingNullReference)
                {
                    activeKey = TryKeyOf(activePane);
                }
            }

            using (var panes = _vbe.CodePanes)
            {
                foreach (var pane in panes)
                {
                    using (pane)
                    {
                        var window = TryDescribe(pane, activeKey);
                        if (window != null)
                        {
                            result.Add(window);
                        }
                    }
                }
            }
            return result;
        }

        /// <summary>
        /// Describes one open code window, or returns null if it is not visible or no longer usable.
        /// </summary>
        /// <remarks>
        /// Verified in Access x64: right after a code window is closed the VBE can still list its pane in
        /// <c>VBE.CodePanes</c>, and that pane's members fail with DISP_E_BADCALLEE. One such pane must not fail the
        /// whole poll, or no tab would be updated until it disappears.
        /// </remarks>
        private static OpenCodeWindow TryDescribe(ICodePane pane, string activeKey)
        {
            try
            {
                using (var window = pane.Window)
                {
                    if (window == null || window.IsWrappingNullReference || !window.IsVisible)
                    {
                        return null;
                    }
                }
                var key = KeyOf(pane);
                var module = pane.QualifiedModuleName;
                return new OpenCodeWindow(key, module.ProjectName, module.ComponentName, key == activeKey, module.ComponentType, module);
            }
            catch (COMException)
            {
                return null;
            }
        }

        private static string TryKeyOf(ICodePane pane)
        {
            try
            {
                return KeyOf(pane);
            }
            catch (COMException)
            {
                return null;
            }
        }

        /// <summary>
        /// Identity of a code window: its project id and module name (a module has at most one code window).
        /// </summary>
        /// <remarks>
        /// Verified in the VBE (Access 2024 x64): code windows report HWnd = 0, their caption changes when a window is
        /// maximized ("Module1 (Code)" vs "Project - Module1 (Code)"), and the VBE hands out a new CodeModule COM object
        /// after a pane is shown, so none of these is a stable key. Renames are recognised by <see cref="ModuleTabsModel"/>.
        /// </remarks>
        internal static string KeyOf(ICodePane pane)
        {
            var name = pane.QualifiedModuleName;
            return "module:" + name.ProjectId + "/" + name.ComponentName;
        }

        public bool Activate(string key) => WithPane(key, pane => pane.Show());

        public void NotifyChanged()
        {
            if (!_disposed)
            {
                Changed?.Invoke(this, EventArgs.Empty);
            }
        }

        public bool Reopen(OpenCodeWindow window)
        {
            if (window == null || _disposed)
            {
                return false;
            }

            try
            {
                using (var projects = _vbe.VBProjects)
                {
                    foreach (var project in projects)
                    {
                        using (project)
                        {
                            if (project.ProjectId != window.Module.ProjectId && project.Name != window.ProjectName)
                            {
                                continue;
                            }

                            using (var components = project.VBComponents)
                            using (var component = components[window.ModuleName])
                            using (var module = component.CodeModule)
                            using (var pane = module.CodePane)
                            {
                                pane.Show();
                            }
                            Refresh();
                            return true;
                        }
                    }
                }
            }
            catch (Exception exception) when (exception is COMException || exception is ArgumentException || exception is IndexOutOfRangeException)
            {
                Logger.Debug(exception, "Reopening a closed code window failed (the module may have been removed).");
            }
            return false;
        }

        public bool Close(string key) => WithPane(key, pane =>
        {
            using (var window = pane.Window)
            {
                window.Close();
            }
        });

        private bool WithPane(string key, Action<ICodePane> action)
        {
            try
            {
                using (var panes = _vbe.CodePanes)
                {
                    foreach (var pane in panes)
                    {
                        using (pane)
                        {
                            if (TryKeyOf(pane) != key) // a just-closed pane can still be listed and throw: skip it
                            {
                                continue;
                            }

                            action(pane);
                        }
                        Refresh();
                        return true;
                    }
                }
            }
            catch (COMException exception)
            {
                Logger.Warn(exception, "Could not act on a VBE code window.");
            }
            return false;
        }

        public void Dispose()
        {
            if (_disposed)
            {
                return;
            }
            _disposed = true;

            if (_timer != null)
            {
                _timer.Stop();
                _timer.Tick -= OnTick;
                _timer.Dispose();
                _timer = null;
            }
            Changed = null;
        }
    }
}
