using System;
using System.Drawing;
using System.Linq;
using System.Windows.Forms;
using Rubberduck.Diagnostics;
using Timer = System.Windows.Forms.Timer;

namespace Rubberduck.UI.DockPanels
{
    /// <summary>
    /// "Rubberduck Activity" panel: live view of this session's Rubberduck log (parser runs, inspections, lifecycle,
    /// warnings and errors), read from the in-memory <see cref="RecentLogEntries"/> buffer. Entries are already redacted.
    /// Polls once per second while its window exists.
    /// </summary>
    public sealed class ActivityPanel : DockPanelBase
    {
        public const string PanelClassId = "2A7E9C3D-1B6F-4D8A-B5E4-9F0C2D1E6B73";
        private const int MaxRows = 1000;

        private readonly ListView _list;
        private readonly ComboBox _level;
        private readonly Timer _timer;
        private long _lastSequence = -1;

        public ActivityPanel()
        {
            var top = new FlowLayoutPanel { Dock = DockStyle.Top, Height = 28, FlowDirection = FlowDirection.LeftToRight, Padding = new Padding(2) };
            _level = new ComboBox { DropDownStyle = ComboBoxStyle.DropDownList, Width = 110 };
            _level.Items.AddRange(new object[] { LogSeverity.Trace, LogSeverity.Debug, LogSeverity.Info, LogSeverity.Warning, LogSeverity.Error, LogSeverity.Critical });
            _level.SelectedItem = LogSeverity.Info;
            _level.SelectedIndexChanged += (s, e) => Reset();
            var clear = new Button { Text = "Clear", AutoSize = true };
            clear.Click += (s, e) => _list.Items.Clear();
            var openFolder = new Button { Text = "Log folder", AutoSize = true };
            openFolder.Click += (s, e) => OpenLogFolder();
            top.Controls.Add(new Label { Text = "Show:", AutoSize = true, Padding = new Padding(0, 6, 0, 0) });
            top.Controls.Add(_level);
            top.Controls.Add(clear);
            top.Controls.Add(openFolder);

            _list = NewListView(("Time", 85), ("Level", 70), ("Component", 200), ("Message", 600));
            Controls.Add(_list);
            Controls.Add(top);

            // The VBE's tool-window host does not raise VisibleChanged for hosted controls, so polling starts with the
            // control's handle. A poll only copies new entries from a bounded in-memory buffer, so it is cheap.
            _timer = new Timer { Interval = 1000 };
            _timer.Tick += (s, e) => Poll();
            HandleCreated += (s, e) => { _timer.Start(); Poll(); };
            HandleDestroyed += (s, e) => _timer.Stop();
        }

        public override string ClassId => PanelClassId;
        public override string Caption => "Rubberduck Activity";

        public int RowCount => _list.Items.Count;

        private LogSeverity MinimumShown => _level.SelectedItem is LogSeverity severity ? severity : LogSeverity.Info;

        private void Reset()
        {
            _list.Items.Clear();
            _lastSequence = -1;
            Poll();
        }

        /// <summary>Appends new entries (public for diagnostics/tests).</summary>
        public void Poll()
        {
            var entries = RecentLogEntries.Since(_lastSequence);
            if (entries.Count == 0)
            {
                return;
            }
            _lastSequence = entries[entries.Count - 1].Sequence;

            var minimum = MinimumShown;
            var rows = entries.Where(entry => entry.Severity >= minimum).Select(ToRow).ToArray();
            if (rows.Length == 0)
            {
                return;
            }

            _list.BeginUpdate();
            try
            {
                _list.Items.AddRange(rows);
                while (_list.Items.Count > MaxRows)
                {
                    _list.Items.RemoveAt(0);
                }
                _list.EnsureVisible(_list.Items.Count - 1);
            }
            finally
            {
                _list.EndUpdate();
            }
        }

        private static ListViewItem ToRow(RecentLogEntry entry)
        {
            var row = new ListViewItem(entry.Timestamp.ToString("HH:mm:ss.fff"));
            row.SubItems.Add(entry.Severity.ToString());
            row.SubItems.Add(entry.Component);
            row.SubItems.Add(entry.Message.Replace("\r", " ").Replace("\n", " "));
            if (entry.Severity >= LogSeverity.Error)
            {
                row.ForeColor = Color.Firebrick;
            }
            else if (entry.Severity == LogSeverity.Warning)
            {
                row.ForeColor = Color.DarkOrange;
            }
            return row;
        }

        private static void OpenLogFolder()
        {
            try
            {
                System.Diagnostics.Process.Start("explorer.exe", "\"" + RubberduckLog.LogDirectory + "\"");
            }
            catch (Exception exception)
            {
                Logger.Warn(exception, "Could not open the log folder.");
            }
        }

        protected override void Dispose(bool disposing)
        {
            if (disposing)
            {
                _timer.Stop();
                _timer.Dispose();
            }
            base.Dispose(disposing);
        }
    }
}
