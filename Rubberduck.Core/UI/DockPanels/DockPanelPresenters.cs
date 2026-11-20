using System;
using System.Collections.Generic;
using System.Linq;
using System.Runtime.InteropServices;
using Rubberduck.Diagnostics;
using Rubberduck.Settings;
using Rubberduck.SettingsProvider;
using Rubberduck.UI.Command;
using Rubberduck.UI.Command.MenuItems;
using Rubberduck.UI.Command.MenuItems.ParentMenus;
using Rubberduck.VBEditor.SafeComWrappers.Abstract;
using File = System.IO.File;
using Path = System.IO.Path;
using Directory = System.IO.Directory;

namespace Rubberduck.UI.DockPanels
{
    /// <summary>
    /// Presenter for Rubberduck's dock panels. The first time a panel is shown for a user it is docked into the VBE main
    /// window with the VBE's own API (<c>VBE.MainWindow.LinkedWindows.Add</c>) instead of appearing as a small floating
    /// window over the code. Afterwards the VBE keeps (and persists) whatever arrangement the user chooses.
    /// </summary>
    public abstract class DockPanelPresenterBase : DockableToolwindowPresenter
    {
        private static readonly string MarkerPath = Path.Combine(
            Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), "Rubberduck", "DockPanels.initialized");

        private readonly string _classId;

        protected DockPanelPresenterBase(IVBE vbe, IAddIn addin, DockPanelBase panel, IConfigurationService<WindowSettings> settings)
            : base(vbe, addin, panel, settings)
        {
            _classId = panel.ClassId;
        }

        public override void Show()
        {
            base.Show();
            if (WasDockedBefore(_classId))
            {
                return;
            }

            try
            {
                using (var mainWindow = Vbe.MainWindow)
                using (var linked = mainWindow.LinkedWindows)
                {
                    linked.Add(ToolWindow);
                }
                RememberDocked(_classId);
            }
            catch (COMException exception)
            {
                // Docking is a convenience; the panel stays usable as a floating tool window.
                RubberduckLog.For(GetType()).Warning(exception, "Initial docking of a Rubberduck panel failed.");
            }
        }

        private static bool WasDockedBefore(string classId)
        {
            try
            {
                return File.Exists(MarkerPath) && File.ReadAllLines(MarkerPath).Contains(classId, StringComparer.OrdinalIgnoreCase);
            }
            catch
            {
                return true; // never fight the user's layout because of an unreadable marker
            }
        }

        private static void RememberDocked(string classId)
        {
            try
            {
                Directory.CreateDirectory(Path.GetDirectoryName(MarkerPath));
                File.AppendAllLines(MarkerPath, new[] { classId });
            }
            catch
            {
                // best effort
            }
        }
    }

    public sealed class NavigatorPanelPresenter : DockPanelPresenterBase
    {
        public NavigatorPanelPresenter(IVBE vbe, IAddIn addin, NavigatorPanel panel, IConfigurationService<WindowSettings> settings)
            : base(vbe, addin, panel, settings) { }
    }

    public sealed class OpenModulesPanelPresenter : DockPanelPresenterBase
    {
        public OpenModulesPanelPresenter(IVBE vbe, IAddIn addin, OpenModulesPanel panel, IConfigurationService<WindowSettings> settings)
            : base(vbe, addin, panel, settings) { }
    }

    public sealed class ActivityPanelPresenter : DockPanelPresenterBase
    {
        public ActivityPanelPresenter(IVBE vbe, IAddIn addin, ActivityPanel panel, IConfigurationService<WindowSettings> settings)
            : base(vbe, addin, panel, settings) { }
    }

    [ComVisible(false)]
    public sealed class ShowNavigatorPanelCommand : CommandBase
    {
        private readonly NavigatorPanelPresenter _presenter;
        public ShowNavigatorPanelCommand(NavigatorPanelPresenter presenter) { _presenter = presenter; }
        protected override void OnExecute(object parameter) => _presenter.Show();
    }

    [ComVisible(false)]
    public sealed class ShowOpenModulesPanelCommand : CommandBase
    {
        private readonly OpenModulesPanelPresenter _presenter;
        public ShowOpenModulesPanelCommand(OpenModulesPanelPresenter presenter) { _presenter = presenter; }
        protected override void OnExecute(object parameter) => _presenter.Show();
    }

    [ComVisible(false)]
    public sealed class ShowActivityPanelCommand : CommandBase
    {
        private readonly ActivityPanelPresenter _presenter;
        public ShowActivityPanelCommand(ActivityPanelPresenter presenter) { _presenter = presenter; }
        protected override void OnExecute(object parameter) => _presenter.Show();
    }

    public sealed class NavigatorPanelCommandMenuItem : CommandMenuItemBase
    {
        public NavigatorPanelCommandMenuItem(ShowNavigatorPanelCommand command) : base(command) { }
        public override string Key => "WindowMenu_NavigatorPanel";
        public override int DisplayOrder => (int)WindowMenuItemDisplayOrder.NavigatorPanel;
        public override bool EvaluateCanExecute(Parsing.VBA.RubberduckParserState state) => true;
    }

    public sealed class OpenModulesPanelCommandMenuItem : CommandMenuItemBase
    {
        public OpenModulesPanelCommandMenuItem(ShowOpenModulesPanelCommand command) : base(command) { }
        public override string Key => "WindowMenu_OpenModulesPanel";
        public override int DisplayOrder => (int)WindowMenuItemDisplayOrder.OpenModulesPanel;
        public override bool EvaluateCanExecute(Parsing.VBA.RubberduckParserState state) => true;
    }

    public sealed class ActivityPanelCommandMenuItem : CommandMenuItemBase
    {
        public ActivityPanelCommandMenuItem(ShowActivityPanelCommand command) : base(command) { }
        public override string Key => "WindowMenu_ActivityPanel";
        public override int DisplayOrder => (int)WindowMenuItemDisplayOrder.ActivityPanel;
        public override bool EvaluateCanExecute(Parsing.VBA.RubberduckParserState state) => true;
    }
}

namespace Rubberduck.UI.DockPanels
{
    /// <summary>
    /// Presenter of the module tab strip. The strip is not a VBE tool window (those always get a caption bar and need
    /// docking): it is handed to the code-area layout manager, which shows it in a strip reserved directly above the code.
    /// Shown at startup by <see cref="Rubberduck.AppMenu"/>; Rubberduck > Windows > Module Tabs shows or hides it.
    /// </summary>
    public sealed class ModuleTabsPanelPresenter
    {
        private readonly Rubberduck.UI.Tabs.ModuleTabsPanel _panel;
        private readonly Rubberduck.UI.AutoHide.IAutoHideManager _layout;

        public ModuleTabsPanelPresenter(Rubberduck.UI.Tabs.ModuleTabsPanel panel,
            NavigatorPanelPresenter navigator, OpenModulesPanelPresenter openModules, ActivityPanelPresenter activity,
            Rubberduck.UI.AutoHide.IAutoHideManager layout)
        {
            _panel = panel;
            _layout = layout;
            panel.ShowNavigator = navigator.Show;
            panel.ShowOpenModules = openModules.Show;
            panel.ShowActivity = activity.Show;
            panel.AutoHide = layout;
        }

        /// <summary>Height of the strip: one row of tabs (30 px at 96 DPI).</summary>
        public static int StripHeight()
        {
            try
            {
                using (var graphics = System.Drawing.Graphics.FromHwnd(System.IntPtr.Zero))
                {
                    return (int)System.Math.Round(30 * graphics.DpiX / 96f);
                }
            }
            catch (System.Exception)
            {
                return 30;
            }
        }

        public void Show() => _layout.SetTopContent(_panel, StripHeight());

        public void ToggleVisible() => _layout.TopContentVisible = !_layout.TopContentVisible;
    }

    [ComVisible(false)]
    public sealed class ShowModuleTabsPanelCommand : CommandBase
    {
        private readonly ModuleTabsPanelPresenter _presenter;
        public ShowModuleTabsPanelCommand(ModuleTabsPanelPresenter presenter) { _presenter = presenter; }
        protected override void OnExecute(object parameter) => _presenter.ToggleVisible();
    }

    public sealed class ModuleTabsPanelCommandMenuItem : CommandMenuItemBase
    {
        public ModuleTabsPanelCommandMenuItem(ShowModuleTabsPanelCommand command) : base(command) { }
        public override string Key => "WindowMenu_ModuleTabsPanel";
        public override int DisplayOrder => (int)WindowMenuItemDisplayOrder.ModuleTabsPanel;
        public override bool BeginGroup => true;
        public override bool EvaluateCanExecute(Parsing.VBA.RubberduckParserState state) => true;
    }
}
