using System;
using System.Collections.Generic;
using System.Linq;
using System.Runtime.InteropServices;
using System.Threading;
using System.Threading.Tasks;
using NLog;
using Rubberduck.Parsing.UIContext;
using Rubberduck.Parsing.VBA;
using Rubberduck.VBEditor.SafeComWrappers;
using Rubberduck.VBEditor.SafeComWrappers.Abstract;

namespace Rubberduck.UI.Command.MenuItems.CommandBars
{
    public abstract class AppCommandBarBase : IAppCommandBar
    {
        private readonly string _name;
        private readonly CommandBarPosition _position;
        private readonly IDictionary<ICommandMenuItem, ICommandBarControl> _items;
        protected readonly IUiDispatcher _uiDispatcher;
        protected static readonly Logger Logger = LogManager.GetCurrentClassLogger();

        protected AppCommandBarBase(string name, CommandBarPosition position, IEnumerable<ICommandMenuItem> items, IUiDispatcher uiDispatcher)
        {
            _name = name;
            _position = position;
            _items = items.ToDictionary(item => item, item => null as ICommandBarControl);
            _uiDispatcher = uiDispatcher;
        }

        protected ICommandMenuItem FindChildByTag(string tag)
        {
            try
            {
                var child = _items.FirstOrDefault(kvp => kvp.Value != null && kvp.Value?.Tag == tag);
                return Equals(child, default(KeyValuePair<ICommandMenuItem, ICommandBarControl>))
                    ? null
                    : child.Key;
            }
            catch (COMException exception)
            {
                Logger.Error(exception, $"COMException while finding child with tag '{tag}' in the command bar.");
            }
            catch (InvalidCastException exception)
            {
                //This exception will be encountered whenever the registration of the command bar control not correct in the system.
                //See issue #5349 at https://github.com/rubberduck-vba/Rubberduck/issues/5349
                Logger.Error(exception, $"Invalid cast exception while finding child with tag '{tag}' in the command bar.");
            }
            return null;
        }

        public void Localize()
        {
            if (Item == null)
            {
                return;
            }

            foreach (var kvp in _items.Where(kv => kv.Key != null && kv.Value != null && !kv.Value.IsWrappingNullReference))
            {
                try
                {
                    var item = kvp;
                    _uiDispatcher.Invoke(() => LocalizeInternal(item, kvp));

                }
                catch (Exception e)
                {
                    Logger.Error(e, $"Failed to dispatch assignment of {kvp.Value.GetType().Name}.Caption and .TooltipText for {kvp.Key.GetType().Name} to the UI thread.");
                }
            }
        }

        private static void LocalizeInternal(KeyValuePair<ICommandMenuItem, ICommandBarControl> item, KeyValuePair<ICommandMenuItem, ICommandBarControl> kvp)
        {
            try
            {
                item.Value.Caption = item.Key.Caption.Invoke();
                item.Value.TooltipText = item.Key.ToolTipText.Invoke();
            }
            catch (Exception e)
            {
                Logger.Error(e,
                    $"Assignment of {kvp.Value.GetType().Name}.Caption or .TooltipText for {kvp.Key.GetType().Name} threw an exception.");
            }
        }

        public virtual void Initialize()
        {
            if (Parent == null  || Parent.IsWrappingNullReference)
            {
                return;
            }

            RemoveStaleCommandBars();
            try
            {
                Item = Parent.Add(_name, _position);
                Item.IsVisible = true;
            }
            catch (COMException exception)
            {
                Logger.Error(exception, $"Failed to add the command bar {_name}.");
                return;
            }
            foreach (var item in _items.Keys.OrderBy(item => item.DisplayOrder))
            {
                try
                {
                    _items[item] = InitializeChildControl(item);

                }
                catch (Exception e)
                {
                    Logger.Error(e, $"Initialization of the menu item for {item.Command.GetType().Name} threw an exception.");
                }
            }
        }

        /// <summary>
        /// Deletes custom (non built-in) command bars with this bar's name that are left over from an earlier load in the
        /// same host session (e.g. after the add-in was disconnected without a clean shutdown), so reloading never shows
        /// duplicate toolbars.
        /// </summary>
        private void RemoveStaleCommandBars()
        {
            try
            {
                var stale = new List<ICommandBar>();
                foreach (var bar in Parent)
                {
                    if (!bar.IsWrappingNullReference && !bar.IsBuiltIn && bar.Name == _name)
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
                    Logger.Debug($"Removing stale command bar '{_name}'.");
                    bar.Delete();
                    bar.Dispose();
                }
            }
            catch (COMException exception)
            {
                Logger.Warn(exception, $"Could not check for stale command bars named '{_name}'.");
            }
        }

        private ICommandBarControl InitializeChildControl(ICommandMenuItem item)
        {
            if (item == null)
            {
                return null;
            }

            ICommandBarButton child;
            using (var controls = Item.Controls)
            {
                child = controls.AddButton();
            }
            child.Style = item.ButtonStyle;
            child.Picture = item.Image;
            child.Mask = item.Mask;
            child.ApplyIcon();
            if (item is IBuiltInFaceMenuItem builtInFace && builtInFace.BuiltInFaceId > 0)
            {
                // Show the host's own icon (e.g. the VBE's Comment Block face) for a button that runs a host command.
                child.FaceId = builtInFace.BuiltInFaceId;
            }

            child.IsVisible = item.IsVisible;
            child.BeginsGroup = item.BeginGroup;
            child.Tag = item.GetType().FullName;
            child.Caption = item.Caption.Invoke();
            child.TooltipText = item.ToolTipText.Invoke();

            if (item.Command != null)
            {
                child.Click += Child_Click;
            }
            return child;
        }

        public async Task EvaluateCanExecuteAsync(RubberduckParserState state, CancellationToken token)
        {
            var usableMenuItems = _items.Where(kv => kv.Key != null && kv.Value != null && !kv.Value.IsWrappingNullReference);
            foreach (var kvp in usableMenuItems)
            {
                token.ThrowIfCancellationRequested();
                var commandItem = kvp.Key;
                var canExecute = false;
                try
                {
                    canExecute = await Task.Run(() => commandItem.EvaluateCanExecute(state), token);
                }
                catch (OperationCanceledException) when (token.IsCancellationRequested)
                {
                    // A newer parser state or selection superseded this evaluation: expected, not an error.
                    throw;
                }
                catch (Exception e)
                {
                    Logger.Error(e,
                        $"{commandItem?.GetType().Name ?? nameof(ICommandMenuItem)}.EvaluateCanExecute(RubberduckParserState) threw an exception.");
                }

                token.ThrowIfCancellationRequested();
                try
                {
                    _uiDispatcher.InvokeAsync(() =>
                    {
                        kvp.Value.IsEnabled = canExecute;
                        if (commandItem?.HiddenWhenDisabled ?? false)
                        {
                            kvp.Value.IsVisible = canExecute;
                        }
                    });
                }
                catch (Exception exception)
                {
                    Logger.Error(exception,
                        $"Setting IsEnabled and IsVisible on {commandItem?.GetType().Name ?? nameof(ICommandMenuItem)} threw an exception.");
                }
            }
        }

        private ICommandBars _parent;
        public ICommandBars Parent
        {
            get => _parent;
            set
            {
                _parent?.Dispose();
                _parent = value;
            }
        }

        private ICommandBar _item;
        public ICommandBar Item
        {
            get => _item;
            private set
            {
                _item?.Dispose();
                _item = value;
            }
        }

        private static readonly System.IO.Abstractions.IFileSystem PlacementFileSystem = new System.IO.Abstractions.FileSystem();

        /// <summary>The placement saved in the last session, or null.</summary>
        public CommandBarPlacement SavedPlacement =>
            CommandBarPlacements.Load(PlacementFileSystem, CommandBarPlacements.DefaultPath(PlacementFileSystem)).Get(_name);

        /// <summary>
        /// Puts the bar where the user left it in the last session (the VBE forgets temporary bars). Called by the
        /// app menu once all Rubberduck bars exist, in saved row order, so that bars sharing an edge keep their order.
        /// </summary>
        public void RestorePlacement()
        {
            try
            {
                var placements = CommandBarPlacements.Load(PlacementFileSystem, CommandBarPlacements.DefaultPath(PlacementFileSystem));
                CommandBarPlacements.Apply(placements.Get(_name), Item);
            }
            catch (Exception exception)
            {
                Logger.Warn(exception, $"Could not restore the position of the {_name} toolbar.");
            }
        }

        private bool _placementRemembered;

        /// <summary>
        /// Remembers where the user left the bar. The app menu calls this for every bar before removing any: removing one
        /// bar moves the others, so a later snapshot would be wrong.
        /// </summary>
        public void RememberPlacement()
        {
            _placementRemembered = true;
            try
            {
                var placement = CommandBarPlacements.Read(_name, Item);
                if (placement == null)
                {
                    return;
                }
                var path = CommandBarPlacements.DefaultPath(PlacementFileSystem);
                var placements = CommandBarPlacements.Load(PlacementFileSystem, path);
                placements.Set(placement);
                placements.Save(PlacementFileSystem, path);
            }
            catch (Exception exception)
            {
                Logger.Warn(exception, $"Could not save the position of the {_name} toolbar.");
            }
        }

        public void RemoveCommandBar()
        {
            try
            {
                if (Item != null)
                {
                    Logger.Debug("Removing commandbar.");
                    if (!_placementRemembered)
                    {
                        RememberPlacement();
                    }
                    RemoveChildren();
                    Item.Delete();

                    // Setting them to null will automatically dispose those
                    Item = null;
                    Parent = null;
                }
            }
            catch (COMException exception)
            {
                Logger.Error(exception, "COM exception while trying to delete the commandbar");
            }
        }

        private void RemoveChildren()
        {
            if (Parent == null || Parent.IsWrappingNullReference)
            {
                return;
            }

            try
            {
                foreach (var button in _items.Values.Select(item => item as ICommandBarButton).Where(child => child != null))
                {
                    if (!button.IsWrappingNullReference)
                    {
                        button.Click -= Child_Click;
                    }
                    button.Delete();
                    button.Dispose();
                }
            }
            catch (COMException exception)
            {
                Logger.Error(exception, "Error removing child controls from commandbar.");
            }
            _items.Clear();
        }

        private void Child_Click(object sender, CommandBarButtonClickEventArgs e)
        {
            ICommandMenuItem item;
            try
            {
                item = _items.Select(kvp => kvp.Key).SingleOrDefault(menu => menu.GetType().FullName == e.Tag);
            }
            catch (COMException exception)
            {
                Logger.Error(exception, "COM exception finding command for a control.");
                item = null;
            }
            if (item == null)
            {
                return;
            }

            Logger.Debug("({0}) Executing click handler for commandbar item '{1}', hash code {2}", GetHashCode(), e.Caption, e.TargetHashCode);
            item.Command.Execute(null);
        }
    }
}