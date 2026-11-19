using System;
using System.Collections.Generic;
using System.Linq;
using System.Runtime.InteropServices;
using NLog;
using Rubberduck.Resources.Menus;
using Rubberduck.VBEditor.SafeComWrappers;
using Rubberduck.VBEditor.SafeComWrappers.Abstract;

namespace Rubberduck.UI.Tabs
{
    /// <summary>
    /// "Rubberduck Module Tabs": a native VBE toolbar with one caption button per open code window. The button of the
    /// active window is shown pressed; clicking a button activates its code window. The trailing "x" button closes the
    /// active code window.
    /// </summary>
    /// <remarks>
    /// This is a VBE CommandBar, not a tab control: the VBE has no API for document tabs. It docks like any toolbar
    /// (top/bottom/left/right or floating), wraps when there is not enough room, and never overlaps the code editor.
    /// It is temporary (not saved in the user's toolbar customizations) and removed on shutdown.
    /// </remarks>
    public sealed class ModuleTabsCommandBar : IDisposable
    {
        public const string ToolbarName = "Rubberduck Module Tabs";
        private const string TabTagPrefix = "Rubberduck.ModuleTab:";
        private const string CloseTag = "Rubberduck.ModuleTab.Close";

        private static readonly Logger Logger = LogManager.GetCurrentClassLogger();

        private readonly ICommandBars _commandBars;
        private readonly ICodeWindowTracker _tracker;
        private readonly List<(string Key, string Title, ICommandBarButton Button)> _tabs = new List<(string, string, ICommandBarButton)>();
        private ICommandBar _bar;
        private ICommandBarButton _closeButton;
        private bool _disposed;

        public ModuleTabsCommandBar(ICommandBars commandBars, ICodeWindowTracker tracker)
        {
            _commandBars = commandBars;
            _tracker = tracker;
        }

        /// <summary>Titles currently shown, in order (for diagnostics and tests).</summary>
        public IReadOnlyList<string> Titles => _tabs.Select(tab => tab.Title).ToList();

        public void Initialize()
        {
            if (_disposed || _bar != null || _commandBars == null || _commandBars.IsWrappingNullReference)
            {
                return;
            }

            RemoveStaleBars();
            _bar = _commandBars.Add(ToolbarName, CommandBarPosition.Top);
            _bar.IsVisible = true;

            using (var controls = _bar.Controls)
            {
                _closeButton = controls.AddButton();
            }
            _closeButton.Style = ButtonStyle.Caption;
            _closeButton.Caption = "×";
            _closeButton.Tag = CloseTag;
            _closeButton.TooltipText = RubberduckMenus.ResourceManager.GetString("ModuleTabs_CloseActive") ?? "Close the active code window";
            _closeButton.BeginsGroup = true;
            _closeButton.Click += OnCloseClick;

            _tracker.Changed += OnTrackerChanged;
            _tracker.Start();
            Render();
        }

        private void RemoveStaleBars()
        {
            try
            {
                var stale = new List<ICommandBar>();
                foreach (var bar in _commandBars)
                {
                    if (!bar.IsBuiltIn && bar.Name == ToolbarName)
                    {
                        stale.Add(bar);
                    }
                    else
                    {
                        bar.Dispose();
                    }
                }
                foreach (var bar in stale)
                {
                    bar.Delete();
                    bar.Dispose();
                }
            }
            catch (COMException exception)
            {
                Logger.Warn(exception, "Could not check for stale module tab toolbars.");
            }
        }

        private void OnTrackerChanged(object sender, EventArgs e) => Render();

        private void Render()
        {
            if (_disposed || _bar == null)
            {
                return;
            }

            try
            {
                var model = _tracker.Model;
                var wanted = model.Tabs.Select(tab => (tab.Key, Title: model.TitleFor(tab))).ToList();
                var sameTabs = wanted.Count == _tabs.Count
                               && wanted.Zip(_tabs, (w, t) => w.Key == t.Key && w.Title == t.Title).All(same => same);
                if (!sameTabs)
                {
                    RebuildButtons(wanted);
                }

                var activeKey = model.Active?.Key;
                foreach (var tab in _tabs)
                {
                    var state = tab.Key == activeKey ? ButtonState.Down : ButtonState.Up;
                    if (tab.Button.State != state)
                    {
                        tab.Button.State = state;
                    }
                }
                _closeButton.IsEnabled = activeKey != null;
            }
            catch (COMException exception)
            {
                Logger.Debug(exception, "Updating the module tabs failed; will retry on the next change.");
            }
        }

        private void RebuildButtons(IReadOnlyList<(string Key, string Title)> wanted)
        {
            RemoveTabButtons();
            var model = _tracker.Model;
            using (var controls = _bar.Controls)
            {
                var position = 1;
                foreach (var (key, title) in wanted)
                {
                    var button = controls.AddButton(position++);
                    button.Style = ButtonStyle.Caption;
                    button.Caption = title.Replace("&", "&&");
                    var window = model.Tabs.First(tab => tab.Key == key);
                    button.TooltipText = $"{window.ProjectName}.{window.ModuleName}";
                    button.Tag = TabTagPrefix + key;
                    button.Click += OnTabClick;
                    _tabs.Add((key, title, button));
                }
            }
        }

        private void RemoveTabButtons()
        {
            foreach (var (_, _, button) in _tabs)
            {
                try
                {
                    button.Click -= OnTabClick;
                    button.Delete();
                }
                catch (COMException exception)
                {
                    Logger.Debug(exception, "Removing a module tab button failed.");
                }
                finally
                {
                    button.Dispose();
                }
            }
            _tabs.Clear();
        }

        private void OnTabClick(object sender, CommandBarButtonClickEventArgs e)
        {
            if (e.Tag == null || !e.Tag.StartsWith(TabTagPrefix, StringComparison.Ordinal))
            {
                return;
            }
            _tracker.Activate(e.Tag.Substring(TabTagPrefix.Length));
        }

        private void OnCloseClick(object sender, CommandBarButtonClickEventArgs e)
        {
            var active = _tracker.Model.Active;
            if (active != null)
            {
                _tracker.Close(active.Key);
            }
        }

        public void Dispose()
        {
            if (_disposed)
            {
                return;
            }
            _disposed = true;

            _tracker.Changed -= OnTrackerChanged;
            try
            {
                RemoveTabButtons();
                if (_closeButton != null)
                {
                    _closeButton.Click -= OnCloseClick;
                    _closeButton.Dispose();
                    _closeButton = null;
                }
                if (_bar != null)
                {
                    _bar.Delete();
                    _bar.Dispose();
                    _bar = null;
                }
            }
            catch (COMException exception)
            {
                Logger.Warn(exception, "Removing the module tabs toolbar failed.");
            }
        }
    }
}
