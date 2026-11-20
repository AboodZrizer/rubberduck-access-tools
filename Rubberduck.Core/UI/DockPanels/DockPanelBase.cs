using System;
using System.Drawing;
using System.Windows.Forms;
using NLog;

namespace Rubberduck.UI.DockPanels
{
    /// <summary>
    /// Base for Rubberduck's dock panels. Each panel is hosted in a native VBE tool window (VBE.Windows.CreateToolWindow
    /// through Rubberduck's DockableWindowHost), so the VBE itself docks it, resizes it and remembers its position per
    /// <see cref="IDockableUserControl.ClassId"/>.
    /// </summary>
    public abstract class DockPanelBase : UserControl, IDockableUserControl
    {
        protected static readonly Logger Logger = LogManager.GetCurrentClassLogger();

        protected DockPanelBase()
        {
            Dock = DockStyle.Fill;
            Font = SystemFonts.MessageBoxFont;
            BackColor = SystemColors.Window;
        }

        public abstract string ClassId { get; }
        public abstract string Caption { get; }

        /// <summary>Runs <paramref name="action"/> on this control's UI thread; ignored once the control is disposed.</summary>
        protected void OnUiThread(Action action)
        {
            if (IsDisposed || Disposing)
            {
                return;
            }

            try
            {
                if (InvokeRequired)
                {
                    BeginInvoke(new Action(() => SafeRun(action)));
                }
                else
                {
                    SafeRun(action);
                }
            }
            catch (InvalidOperationException)
            {
                // handle not created yet / already destroyed
            }
        }

        /// <summary>
        /// Runs <paramref name="action"/> after the input message that requested it has been processed. Verified in
        /// Access x64: the VBE ignores closing a code window from inside the mouse handling of a tool window.
        /// </summary>
        protected void AfterInput(Action action)
        {
            if (IsDisposed || Disposing)
            {
                return;
            }
            if (!IsHandleCreated)
            {
                SafeRun(action);
                return;
            }
            BeginInvoke(new Action(() => SafeRun(action)));
        }

        private void SafeRun(Action action)
        {
            if (IsDisposed)
            {
                return;
            }
            try
            {
                action();
            }
            catch (Exception exception)
            {
                Logger.Error(exception, $"{GetType().Name} failed to update.");
            }
        }

        protected static ListView NewListView(params (string Header, int Width)[] columns)
        {
            var list = new ListView
            {
                Dock = DockStyle.Fill,
                View = View.Details,
                FullRowSelect = true,
                HideSelection = false,
                MultiSelect = false,
                BorderStyle = BorderStyle.None,
                HeaderStyle = ColumnHeaderStyle.Nonclickable
            };
            foreach (var (header, width) in columns)
            {
                list.Columns.Add(header, width);
            }
            return list;
        }
    }
}
