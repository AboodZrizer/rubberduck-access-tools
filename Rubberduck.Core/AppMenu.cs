using System;
using System.Collections.Generic;
using System.Linq;
using System.Runtime.InteropServices;
using System.Threading;
using System.Threading.Tasks;
using NLog;
using Rubberduck.Parsing;
using Rubberduck.Parsing.VBA;
using Rubberduck.UI;
using Rubberduck.UI.Command.MenuItems;
using Rubberduck.UI.Command.MenuItems.CommandBars;
using Rubberduck.UI.Command.MenuItems.ParentMenus;
using Rubberduck.UI.Tabs;
using Rubberduck.UI.DockPanels;

namespace Rubberduck
{
    public class AppMenu : IAppMenu, IDisposable
    {
        private readonly IReadOnlyList<IParentMenuItem> _menus;
        private readonly IParseCoordinator _parser;
        private readonly ISelectionChangeService _selectionService;
        private readonly RubberduckCommandBar _stateBar;
        private readonly EditingCommandBar _editingBar;
        private readonly CodeToolsCommandBar _codeToolsBar;

        private static readonly Logger _logger = LogManager.GetCurrentClassLogger();

        private readonly ModuleTabsPanelPresenter _tabsPanel;
        private readonly ICodeWindowTracker _codeWindowTracker;
        private readonly Rubberduck.UI.AutoHide.IAutoHideManager _autoHide;

        public AppMenu(IEnumerable<IParentMenuItem> menus, IParseCoordinator parser, ISelectionChangeService selectionService, RubberduckCommandBar stateBar,
            EditingCommandBar editingBar, CodeToolsCommandBar codeToolsBar, ModuleTabsPanelPresenter tabsPanel, ICodeWindowTracker codeWindowTracker,
            Rubberduck.UI.AutoHide.IAutoHideManager autoHide)
        {
            _menus = menus.ToList();
            _parser = parser;
            _selectionService = selectionService;
            _stateBar = stateBar;
            _editingBar = editingBar;
            _codeToolsBar = codeToolsBar;
            _tabsPanel = tabsPanel;
            _codeWindowTracker = codeWindowTracker;
            _autoHide = autoHide;

            _parser.State.StateChanged += OnParserStateChanged;
            _selectionService.SelectedDeclarationChanged += OnSelectedDeclarationChange;
        }

        public void Initialize()
        {
            InitializeRubberduckCommandBar();
            InitializeEditingCommandBar();
            RestoreToolbarPlacements();
            InitializeModuleTabs();
            InitializeRubberduckMenus();
        }

        /// <summary>Puts Rubberduck's toolbars back where the user left them, top rows first so bars sharing an edge keep their order.</summary>
        private void RestoreToolbarPlacements()
        {
            try
            {
                var bars = new AppCommandBarBase[] { _stateBar, _editingBar, _codeToolsBar }.Where(bar => bar != null)
                    .Select(bar => (Bar: bar, Saved: bar.SavedPlacement))
                    .Where(item => item.Saved != null)
                    .OrderBy(item => item.Saved.Position).ThenBy(item => item.Saved.Row).ThenBy(item => item.Saved.Top).ThenBy(item => item.Saved.Left)
                    .ToList();
                foreach (var item in bars)
                {
                    item.Bar.RestorePlacement();
                }
            }
            catch (Exception exception)
            {
                _logger.Warn(exception, "Restoring the toolbar positions failed.");
            }
        }

        private void InitializeModuleTabs()
        {
            try
            {
                _codeWindowTracker?.Start();
                _tabsPanel?.Show();
            }
            catch (Exception exception)
            {
                _logger.Error(exception, "Initializing the module tabs failed.");
            }

            try
            {
                _autoHide?.Start();
            }
            catch (Exception exception)
            {
                _logger.Error(exception, "Initializing auto-hide failed.");
            }
        }

        private void InitializeEditingCommandBar()
        {
            try
            {
                _editingBar?.Initialize();
            }
            catch (Exception exception)
            {
                // The editing toolbar is optional: never fail the add-in's initialization because of it.
                _logger.Error(exception, $"Initializing the {EditingCommandBar.ToolbarName} toolbar failed.");
            }
            try
            {
                _codeToolsBar?.Initialize();
            }
            catch (Exception exception)
            {
                _logger.Error(exception, $"Initializing the {CodeToolsCommandBar.ToolbarName} toolbar failed.");
            }
        }

        private void InitializeRubberduckCommandBar()
        {
            try
            {
                _stateBar.Initialize();
            }
            catch (COMException exception)
            {
                _logger.Error(exception);
                throw; // NOTE: this exception should bubble up to _Extension.Startup() and cleanly fail the add-in's initialization.
            }
            catch (Exception exception)
            {
                // we don't want to abort init just because some CanExecute method threw a NRE
                _logger.Error(exception);
            }
        }

        private void InitializeRubberduckMenus()
        { 
            foreach (var menu in _menus)
            {
                try
                {
                    menu.Initialize();
                }
                catch (COMException exception)
                {
                    _logger.Error(exception);
                    throw; // NOTE: this exception should bubble up to _Extension.Startup() and cleanly fail the add-in's initialization.
                }
                catch (Exception exception)
                {
                    // we don't want to abort init just because some CanExecute method threw a NRE
                    _logger.Error(exception);
                }
            }
            EvaluateCanExecuteAsync(_parser.State, CancellationToken.None).Wait();
        }

        public async void OnSelectedDeclarationChange(object sender, DeclarationChangedEventArgs e)
        {
            await EvaluateCanExecuteAsync(_parser.State, CancellationToken.None);
        }

        private async void OnParserStateChanged(object sender, EventArgs e)
        {            
            await EvaluateCanExecuteAsync(_parser.State, CancellationToken.None);
        }

        public async Task EvaluateCanExecuteAsync(RubberduckParserState state, CancellationToken token)
        {
            foreach (var menu in _menus)
            {
                try
                {
                    await menu.EvaluateCanExecuteAsync(state, token);
                }
                catch (Exception exception)
                {
                    // swallow exception to evaluate the other commands
                    _logger.Error(exception);
                }
            }
        }

        public void Localize()
        {
            LocalizeRubberduckCommandBar();
            LocalizeRubberduckMenus();
        }

        private void LocalizeRubberduckCommandBar()
        {
            try
            {
                _stateBar.Localize();
                _stateBar.SetStatusLabelCaption(_parser.State.Status);
                _editingBar?.Localize();
            }
            catch (Exception exception)
            {
                _logger.Error(exception);
            }
        }

        private void LocalizeRubberduckMenus()
        {
            foreach (var menu in _menus)
            {
                try
                {
                    menu.Localize();
                }
                catch (Exception exception)
                {
                    _logger.Error(exception);
                }
            }
        }

        public void Dispose()
        {
            Dispose(true);
            GC.SuppressFinalize(this);
        }

        private bool _isDisposed;
        protected virtual void Dispose(bool disposing)
        {
            if (_isDisposed || !disposing)
            {
                return;
            }
            _isDisposed = true;

            _parser.State.StateChanged -= OnParserStateChanged;
            _selectionService.SelectedDeclarationChanged -= OnSelectedDeclarationChange;

            // Snapshot every toolbar's placement before any bar is removed (removing one moves the others).
            foreach (var bar in new AppCommandBarBase[] { _stateBar, _editingBar, _codeToolsBar }.Where(bar => bar != null))
            {
                bar.RememberPlacement();
            }

            try
            {
                _codeToolsBar?.Dispose();
                _editingBar?.Dispose();
            }
            catch (Exception exception)
            {
                _logger.Error(exception, $"Removing the {EditingCommandBar.ToolbarName} toolbar failed.");
            }

            try
            {
                // Puts auto-hidden windows back and gives the code area its space back.
                _autoHide?.Dispose();
            }
            catch (Exception exception)
            {
                _logger.Error(exception, "Restoring auto-hidden windows failed.");
            }

            try
            {
                // Stop polling before the toolbar goes away and before the VBE wrappers are released.
                _codeWindowTracker?.Dispose();

            }
            catch (Exception exception)
            {
                _logger.Error(exception, "Stopping the module tab tracker failed.");
            }

            RemoveMenus();
        }

        private void RemoveMenus()
        {
            foreach (var menu in _menus.Where(menu => menu.Item != null))
            {
                try
                {
                    _logger.Debug($"Starting removal of top-level menu {menu.GetType()}.");
                    menu.RemoveMenu();
                    //We do this here and not in the menu items because we only want to dispose of/release the parents of the top level parent menus.
                    //The parents further down get disposed of/released as part of the remove chain.
                    _logger.Trace($"Removing parent menu of top-level menu {menu.GetType()}.");
                    menu.Parent.Dispose();
                    menu.Parent = null;
                }
                catch (Exception exception)
                {
                    _logger.Error(exception);
                }
            }
        }
    }
}
