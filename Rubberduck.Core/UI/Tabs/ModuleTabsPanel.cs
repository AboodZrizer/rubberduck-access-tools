using System;
using System.Drawing;
using System.Linq;
using System.Windows.Forms;
using Rubberduck.UI.DockPanels;

namespace Rubberduck.UI.Tabs
{
    /// <summary>
    /// "Rubberduck Module Tabs": the module tab strip in a native VBE tool window (docked by the VBE, resizable, layout
    /// remembered by the VBE). Replaces the earlier toolbar of caption buttons.
    /// Left click: activate. ×, middle click: close the window (never the module). Right click: Close / Close others /
    /// Close all / Pin / Unpin. ≡ menu: reopen closed windows, close all, open the other Rubberduck panels.
    /// </summary>
    public sealed class ModuleTabsPanel : DockPanelBase
    {
        public const string PanelClassId = "7D3B1C5E-6A2F-4E8B-9C4D-1F0A2B3C4D5E";

        private readonly ICodeWindowTracker _tracker;
        private readonly ModuleTabStrip _strip;
        private ContextMenuStrip _menu;

        public ModuleTabsPanel(ICodeWindowTracker tracker)
        {
            _tracker = tracker;
            _strip = new ModuleTabStrip { Dock = DockStyle.Fill };
            _strip.TabActivated += (s, e) => _tracker.Activate(e.Tab.Key);
            _strip.TabCloseRequested += (s, e) => AfterInput(() => _tracker.Close(e.Tab.Key));
            _strip.TabContextRequested += (s, e) => ShowMenu(TabMenu(e.Tab), e.ScreenLocation);
            _strip.MenuRequested += (s, e) => ShowMenu(MainMenu(), e.ScreenLocation);
            _strip.ListRequested += (s, e) => ShowMenu(ListMenu(), e.ScreenLocation);
            Controls.Add(_strip);
            MinimumSize = new Size(100, 24);

            _tracker.Changed += OnTrackerChanged;
            HandleCreated += (s, e) => Render();
        }

        public override string ClassId => PanelClassId;
        public override string Caption => "Rubberduck Module Tabs";

        public ModuleTabStrip Strip => _strip;

        /// <summary>Other panels that the ≡ menu can open (set by the presenter wiring; optional).</summary>
        public Action ShowNavigator { get; set; }
        public Action ShowOpenModules { get; set; }
        public Action ShowActivity { get; set; }

        /// <summary>Auto-hide edge bars, listed in the ≡ menu (set by the presenter wiring; optional).</summary>
        public Rubberduck.UI.AutoHide.IAutoHideManager AutoHide { get; set; }

        private void OnTrackerChanged(object sender, EventArgs e) => OnUiThread(Render);

        private void Render()
        {
            var model = _tracker.Model;
            _strip.SetTabs(model.DisplayTabs, model.TitleFor, model.IsPinned);
        }

        private void ShowMenu(ContextMenuStrip menu, Point screen)
        {
            _menu?.Dispose();
            _menu = menu;
            _menu.Show(screen);
        }

        private ContextMenuStrip TabMenu(OpenCodeWindow tab)
        {
            var model = _tracker.Model;
            var menu = new ContextMenuStrip();
            var pinned = model.IsPinned(tab.Key);
            Add(menu, "Close", !pinned, () => _tracker.Close(tab.Key));
            Add(menu, "Close Other Tabs", model.Tabs.Count > 1, () => CloseAll(except: tab.Key));
            Add(menu, "Close All Tabs", model.Tabs.Count > 0, () => CloseAll(except: null));
            menu.Items.Add(new ToolStripSeparator());
            Add(menu, pinned ? "Unpin Tab" : "Pin Tab", true, () =>
            {
                model.TogglePin(tab.Key);
                _tracker.NotifyChanged();
            });
            return menu;
        }

        private ContextMenuStrip MainMenu()
        {
            var model = _tracker.Model;
            var menu = new ContextMenuStrip();
            var reopen = new ToolStripMenuItem("Reopen Closed Window");
            foreach (var closed in model.RecentlyClosed.ToList())
            {
                var entry = closed;
                reopen.DropDownItems.Add($"{entry.ProjectName}.{entry.ModuleName}", null, (s, e) => _tracker.Reopen(entry));
            }
            reopen.Enabled = reopen.DropDownItems.Count > 0;
            menu.Items.Add(reopen);
            Add(menu, "Reopen Last Closed Window", model.RecentlyClosed.Count > 0, () =>
            {
                var last = model.TakeRecentlyClosed();
                if (last != null)
                {
                    _tracker.Reopen(last);
                }
            });
            Add(menu, "Close All Tabs (except pinned)", model.Tabs.Count > 0, () => CloseAll(except: null));
            menu.Items.Add(new ToolStripSeparator());
            Add(menu, "Navigator Panel", ShowNavigator != null, () => ShowNavigator?.Invoke());
            Add(menu, "Open Modules Panel", ShowOpenModules != null, () => ShowOpenModules?.Invoke());
            Add(menu, "Activity Panel", ShowActivity != null, () => ShowActivity?.Invoke());
            if (AutoHide != null)
            {
                var autoHide = new ToolStripMenuItem("Auto Hide");
                foreach (var window in AutoHide.Windows)
                {
                    var info = window;
                    autoHide.DropDownItems.Add(new ToolStripMenuItem($"{info.Title} ({info.Side} edge)", null,
                        (s, e) => AfterInput(() => AutoHide.SetEnabled(info.Id, !info.Enabled))) { Checked = info.Enabled });
                }
                menu.Items.Add(new ToolStripSeparator());
                menu.Items.Add(autoHide);
            }
            return menu;
        }

        private ContextMenuStrip ListMenu()
        {
            var model = _tracker.Model;
            var menu = new ContextMenuStrip();
            foreach (var tab in model.DisplayTabs)
            {
                var entry = tab;
                var item = new ToolStripMenuItem(model.TitleFor(entry), null, (s, e) => _tracker.Activate(entry.Key)) { Checked = entry.IsActive };
                menu.Items.Add(item);
            }
            if (menu.Items.Count == 0)
            {
                menu.Items.Add(new ToolStripMenuItem("(no open code windows)") { Enabled = false });
            }
            return menu;
        }

        /// <summary>Closes every unpinned window except <paramref name="except"/>.</summary>
        private void CloseAll(string except)
        {
            var model = _tracker.Model;
            foreach (var key in model.Tabs.Select(tab => tab.Key).Where(key => key != except && !model.IsPinned(key)).ToList())
            {
                _tracker.Close(key);
            }
        }

        private void Add(ContextMenuStrip menu, string text, bool enabled, Action action)
        {
            menu.Items.Add(new ToolStripMenuItem(text, null, (s, e) => AfterInput(action)) { Enabled = enabled });
        }

        protected override void Dispose(bool disposing)
        {
            if (disposing)
            {
                _tracker.Changed -= OnTrackerChanged;
                _menu?.Dispose();
            }
            base.Dispose(disposing);
        }
    }
}
