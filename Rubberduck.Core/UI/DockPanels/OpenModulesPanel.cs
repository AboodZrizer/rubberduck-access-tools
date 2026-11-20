using System;
using System.Collections.Generic;
using System.Linq;
using System.Windows.Forms;
using Rubberduck.UI.Tabs;

namespace Rubberduck.UI.DockPanels
{
    /// <summary>
    /// "Rubberduck Open Modules" panel: all open code windows (same source as the module tabs), with the active one
    /// selected. Double-click or Enter activates a window; the buttons close the selected window or all others.
    /// </summary>
    public sealed class OpenModulesPanel : DockPanelBase
    {
        public const string PanelClassId = "8E4D2B19-3C5A-4F7E-A1D2-6B9C0E3F4A52";

        private readonly ICodeWindowTracker _tracker;
        private readonly ListView _list;
        private bool _updating;

        public OpenModulesPanel(ICodeWindowTracker tracker)
        {
            _tracker = tracker;

            var buttons = new FlowLayoutPanel { Dock = DockStyle.Bottom, Height = 30, FlowDirection = FlowDirection.LeftToRight, Padding = new Padding(2) };
            var close = new Button { Text = "Close", AutoSize = true };
            var closeOthers = new Button { Text = "Close others", AutoSize = true };
            // Deferred: the VBE ignores closing a code window from inside a tool window's mouse handling.
            close.Click += (s, e) => CloseSelected();
            closeOthers.Click += (s, e) => CloseOthers();
            buttons.Controls.Add(close);
            buttons.Controls.Add(closeOthers);

            _list = NewListView(("Module", 200), ("Project", 140));
            _list.ItemActivate += (s, e) => { if (SelectedKey() is string key) _tracker.Activate(key); };
            _list.KeyDown += (s, e) => { if (e.KeyCode == Keys.Delete) { CloseSelected(); e.Handled = true; } };
            var menu = new ContextMenuStrip();
            menu.Items.Add("Go to window", null, (s, e) => { if (SelectedKey() is string key) _tracker.Activate(key); });
            menu.Items.Add("Close", null, (s, e) => CloseSelected());
            menu.Items.Add("Close others", null, (s, e) => CloseOthers());
            menu.Opening += (s, e) => e.Cancel = SelectedKey() == null;
            _list.ContextMenuStrip = menu;
            Controls.Add(_list);
            Controls.Add(buttons);

            _tracker.Changed += OnTrackerChanged;
            HandleCreated += (s, e) => Render();
        }

        public override string ClassId => PanelClassId;
        public override string Caption => "Rubberduck Open Modules";

        /// <summary>Rows currently listed (diagnostics/tests).</summary>
        public IReadOnlyList<string> ListedModules => _list.Items.Cast<ListViewItem>().Select(item => item.Text).ToList();

        private void OnTrackerChanged(object sender, EventArgs e) => OnUiThread(Render);

        private void Render()
        {
            _updating = true;
            _list.BeginUpdate();
            try
            {
                _list.Items.Clear();
                foreach (var window in _tracker.Model.Tabs)
                {
                    var item = new ListViewItem(window.ModuleName) { Tag = window.Key };
                    item.SubItems.Add(window.ProjectName);
                    _list.Items.Add(item);
                    if (window.IsActive)
                    {
                        // Set after adding: a selection set on a detached item is not reliably applied.
                        item.Selected = true;
                        item.Focused = true;
                    }
                }
            }
            finally
            {
                _list.EndUpdate();
                _updating = false;
            }
        }

        private string SelectedKey() => !_updating && _list.SelectedItems.Count == 1 ? _list.SelectedItems[0].Tag as string : null;

        private void CloseSelected()
        {
            if (SelectedKey() is string key)
            {
                AfterInput(() =>
                {
                    _tracker.Close(key);
                    KeepFocus();
                });
            }
        }

        private void CloseOthers()
        {
            var keep = SelectedKey() ?? _tracker.Model.Active?.Key;
            if (keep == null)
            {
                return; // nothing selected and no active window: "others" is undefined, close nothing
            }
            AfterInput(() =>
            {
                foreach (var key in _tracker.Model.Tabs.Select(tab => tab.Key).Where(key => key != keep).ToList())
                {
                    _tracker.Close(key);
                }
                KeepFocus();
            });
        }

        /// <summary>
        /// Closing a code window makes the VBE activate another one; taking the focus back keeps this panel usable for the
        /// next action (and keeps it open when it is an auto-hidden flyout).
        /// </summary>
        private void KeepFocus()
        {
            if (IsHandleCreated && Visible)
            {
                _list.Focus();
            }
        }

        protected override void Dispose(bool disposing)
        {
            if (disposing)
            {
                _tracker.Changed -= OnTrackerChanged;
            }
            base.Dispose(disposing);
        }
    }
}
