using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Drawing;
using System.Runtime.InteropServices;
using System.Windows.Forms;
using NLog;
using Rubberduck.VBEditor.SafeComWrappers.Abstract;

namespace Rubberduck.UI.Progress
{
    /// <summary>Receives the progress of a long operation.</summary>
    public interface IProgressReporter
    {
        /// <summary>Reports that <paramref name="done"/> of the total items are finished and <paramref name="current"/> is next.</summary>
        void Report(int done, string current);

        /// <summary>True once the user pressed Cancel; the operation should stop at the next item.</summary>
        bool CancellationRequested { get; }
    }

    public interface IProgressRunner
    {
        /// <summary>
        /// Runs <paramref name="work"/> on the VBE's UI thread while the VBE and its host application ignore mouse and
        /// keyboard input, showing a progress window (after a short delay, so quick operations do not flash it).
        /// Returns false if the user cancelled.
        /// </summary>
        bool Run(string title, int total, Action<IProgressReporter> work);
    }

    /// <summary>
    /// Blocks user input during a long Rubberduck operation and shows its progress. The work must stay on the VBE's UI
    /// thread (VBE COM objects are single-threaded), so the window cannot use a background thread; instead the VBE main
    /// window and the host's main window are disabled (Windows discards input to disabled windows) and only the progress
    /// window, whose Cancel button is the one thing the user can use, processes messages between items.
    /// </summary>
    public sealed class ProgressRunner : IProgressRunner
    {
        private static readonly Logger Logger = LogManager.GetCurrentClassLogger();
        private const int ShowAfterMs = 300;
        private const int PumpEveryMs = 50;

        private readonly IVBE _vbe;
        private bool _running;

        public ProgressRunner(IVBE vbe)
        {
            _vbe = vbe;
        }

        public bool Run(string title, int total, Action<IProgressReporter> work)
        {
            if (_running)
            {
                // Nested long operation: just run it inside the outer one.
                work(new NullReporter());
                return true;
            }

            _running = true;
            var clock = Stopwatch.StartNew();
            Logger.Info("Long operation started: {0} ({1} items).", title, total);
            var disabled = DisableInput();
            var previousCursor = Cursor.Current;
            Cursor.Current = Cursors.WaitCursor;
            using (var reporter = new Reporter(title, total, disabled.Count > 0 ? disabled[0] : IntPtr.Zero))
            {
                try
                {
                    work(reporter);
                    return !reporter.CancellationRequested;
                }
                finally
                {
                    Logger.Info("Long operation finished: {0} in {1} ms (progress window shown: {2}, cancelled: {3}).", title, clock.ElapsedMilliseconds, reporter.WindowShown, reporter.CancellationRequested);
                    reporter.Close();
                    foreach (var hwnd in disabled)
                    {
                        EnableWindow(hwnd, true);
                    }
                    if (disabled.Count > 0)
                    {
                        SetForegroundWindow(disabled[0]);
                    }
                    Cursor.Current = previousCursor;
                    _running = false;
                }
            }
        }

        private List<IntPtr> DisableInput()
        {
            var windows = new List<IntPtr>();
            try
            {
                using (var main = _vbe.MainWindow)
                {
                    windows.Add(new IntPtr(main.HWnd));
                }
            }
            catch (COMException exception)
            {
                Logger.Debug(exception, "The VBE main window is not available.");
            }
            var host = Process.GetCurrentProcess().MainWindowHandle;
            if (host != IntPtr.Zero && !windows.Contains(host))
            {
                windows.Add(host);
            }
            var disabled = new List<IntPtr>();
            foreach (var hwnd in windows)
            {
                if (hwnd != IntPtr.Zero && IsWindowEnabled(hwnd))
                {
                    EnableWindow(hwnd, false);
                    disabled.Add(hwnd);
                }
            }
            return disabled;
        }

        [DllImport("user32.dll")] private static extern bool EnableWindow(IntPtr hwnd, bool enable);
        [DllImport("user32.dll")] private static extern bool IsWindowEnabled(IntPtr hwnd);
        [DllImport("user32.dll")] private static extern bool SetForegroundWindow(IntPtr hwnd);

        private sealed class NullReporter : IProgressReporter
        {
            public void Report(int done, string current) { }
            public bool CancellationRequested => false;
        }

        private sealed class Reporter : IProgressReporter, IDisposable
        {
            private readonly string _title;
            private readonly int _total;
            private readonly IntPtr _owner;
            private readonly Stopwatch _clock = Stopwatch.StartNew();
            private long _lastPump;
            private ProgressForm _form;

            public Reporter(string title, int total, IntPtr owner)
            {
                _title = title;
                _total = Math.Max(1, total);
                _owner = owner;
            }

            public bool CancellationRequested { get; private set; }

            public bool WindowShown { get; private set; }

            public void Report(int done, string current)
            {
                if (_form == null && _clock.ElapsedMilliseconds >= ShowAfterMs)
                {
                    _form = new ProgressForm(_title);
                    _form.CancelRequested += (s, e) => CancellationRequested = true;
                    _form.CenterOver(_owner);
                    _form.Show(new OwnerWindow(_owner));
                    WindowShown = true;
                }
                if (_form == null)
                {
                    return;
                }
                _form.SetProgress(done, _total, current);
                if (_clock.ElapsedMilliseconds - _lastPump >= PumpEveryMs)
                {
                    _lastPump = _clock.ElapsedMilliseconds;
                    // Lets the progress window paint and its Cancel button work; the VBE and host windows are disabled, so
                    // no user input reaches them.
                    Application.DoEvents();
                }
            }

            public void Close()
            {
                if (_form != null)
                {
                    _form.Close();
                    _form.Dispose();
                    _form = null;
                }
            }

            public void Dispose() => Close();
        }

        private sealed class OwnerWindow : IWin32Window
        {
            public OwnerWindow(IntPtr handle) { Handle = handle; }
            public IntPtr Handle { get; }
        }
    }

    /// <summary>Small progress window: title, current item, bar, count and Cancel.</summary>
    internal sealed class ProgressForm : Form
    {
        private readonly Label _item = new Label { AutoSize = false, Dock = DockStyle.Top, Height = 22, AutoEllipsis = true };
        private readonly ProgressBar _bar = new ProgressBar { Dock = DockStyle.Top, Height = 20, Minimum = 0 };
        private readonly Label _count = new Label { AutoSize = false, Dock = DockStyle.Top, Height = 22 };
        private readonly Button _cancel = new Button { Text = "Cancel", AutoSize = true, Anchor = AnchorStyles.Right | AnchorStyles.Bottom };

        public event EventHandler CancelRequested;

        public ProgressForm(string title)
        {
            Text = title;
            FormBorderStyle = FormBorderStyle.FixedDialog;
            ControlBox = false;
            MinimizeBox = false;
            MaximizeBox = false;
            ShowInTaskbar = false;
            StartPosition = FormStartPosition.Manual;
            Font = SystemFonts.MessageBoxFont;
            ClientSize = new Size(420, 120);
            Padding = new Padding(12);
            AccessibleName = title;

            var buttons = new Panel { Dock = DockStyle.Bottom, Height = 32 };
            _cancel.Location = new Point(buttons.Width - 90, 4);
            _cancel.Click += (s, e) =>
            {
                _cancel.Enabled = false;
                _cancel.Text = "Cancelling...";
                CancelRequested?.Invoke(this, EventArgs.Empty);
            };
            buttons.Controls.Add(_cancel);
            buttons.Resize += (s, e) => _cancel.Left = buttons.ClientSize.Width - _cancel.Width;

            Controls.Add(buttons);
            Controls.Add(_count);
            Controls.Add(_bar);
            Controls.Add(_item);
        }

        /// <summary>Centers the window over the (foreign) owner window, or on the screen.</summary>
        public void CenterOver(IntPtr owner)
        {
            var area = owner != IntPtr.Zero && GetWindowRect(owner, out var r) ? Rectangle.FromLTRB(r.Left, r.Top, r.Right, r.Bottom) : Screen.PrimaryScreen.WorkingArea;
            Location = new Point(area.Left + (area.Width - Width) / 2, area.Top + (area.Height - Height) / 2);
        }

        [StructLayout(LayoutKind.Sequential)] private struct RECT { public int Left, Top, Right, Bottom; }
        [DllImport("user32.dll")] private static extern bool GetWindowRect(IntPtr hwnd, out RECT rect);

        public void SetProgress(int done, int total, string current)
        {
            _bar.Maximum = Math.Max(1, total);
            _bar.Value = Math.Max(0, Math.Min(done, _bar.Maximum));
            _item.Text = current ?? string.Empty;
            _count.Text = $"{Math.Min(done, total)} of {total}";
            Update();
        }
    }
}
