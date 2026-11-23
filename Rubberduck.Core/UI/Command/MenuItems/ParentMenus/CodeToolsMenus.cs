using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using System.Runtime.InteropServices;
using System.Threading;
using System.Threading.Tasks;
using NLog;
using Rubberduck.CodeTools;
using Rubberduck.Parsing.UIContext;
using Rubberduck.Parsing.VBA;
using Rubberduck.Resources.Menus;
using Rubberduck.UI.Command.MenuItems.CommandBars;
using Rubberduck.VBEditor.SafeComWrappers;
using Rubberduck.VBEditor.SafeComWrappers.Abstract;

namespace Rubberduck.UI.Command.MenuItems.ParentMenus
{
    /// <summary>One drop-down per group of code tools; rebuilt when the tools (e.g. the snippets) change.</summary>
    internal sealed class CodeToolsMenuContent
    {
        private static readonly Logger Logger = LogManager.GetCurrentClassLogger();
        private readonly IReadOnlyList<ICodeToolSet> _sets;
        private readonly string _key;
        private readonly Func<ICommandBarControls> _target;
        private readonly List<ICommandBarPopup> _groups = new List<ICommandBarPopup>();
        private readonly List<ICommandBarControls> _groupControls = new List<ICommandBarControls>();
        private readonly List<ICommandBarButton> _buttons = new List<ICommandBarButton>();
        private readonly Dictionary<string, CodeTool> _tools = new Dictionary<string, CodeTool>();
        private string _built;
        private int _version;

        /// <param name="key">Makes the buttons' tags unique: Office raises Click for every button with the same tag.</param>
        public CodeToolsMenuContent(IEnumerable<ICodeToolSet> sets, string key, Func<ICommandBarControls> target)
        {
            _sets = sets.ToList();
            _key = key;
            _target = target;
        }

        public void Build()
        {
            CodeToolRunner.ToolRan -= Refresh;
            CodeToolRunner.ToolRan += Refresh;
            Refresh();
        }

        private void Refresh()
        {
            var groups = _sets.SelectMany(set => set.Tools()).GroupBy(tool => tool.Group).ToList();
            var content = string.Join("\n", groups.SelectMany(group => group.Select(tool => group.Key + "\t" + tool.Title)));
            if (content == _built)
            {
                return;
            }
            RemoveControls();
            _built = content;
            _version++;
            using (var controls = _target())
            {
                foreach (var group in groups)
                {
                    var popup = controls.AddPopup();
                    popup.Caption = group.Key;
                    popup.Tag = _key + "::" + group.Key;
                    _groups.Add(popup);
                    var children = popup.Controls;
                    _groupControls.Add(children);
                    foreach (var tool in group)
                    {
                        var button = children.AddButton();
                        var tag = $"{_key}::{_version}.{_tools.Count}";
                        button.Caption = tool.Title.Replace("&", "&&");
                        button.Tag = tag;
                        button.Click += OnClick;
                        _tools.Add(tag, tool);
                        _buttons.Add(button);
                    }
                }
            }
        }

        private void OnClick(object sender, CommandBarButtonClickEventArgs e)
        {
            if (_tools.TryGetValue(e.Tag, out var tool))
            {
                CodeToolRunner.Run(tool);
            }
        }

        public void Remove()
        {
            CodeToolRunner.ToolRan -= Refresh;
            try
            {
                RemoveControls();
            }
            catch (COMException exception)
            {
                Logger.Warn(exception, "Removing the code tools failed.");
            }
        }

        private void RemoveControls()
        {
            foreach (var button in _buttons)
            {
                button.Click -= OnClick;
                button.Delete();
                button.Dispose();
            }
            _groupControls.ForEach(controls => controls.Dispose());
            foreach (var group in _groups)
            {
                group.Delete();
                group.Dispose();
            }
            _buttons.Clear();
            _groupControls.Clear();
            _groups.Clear();
            _tools.Clear();
            _built = null;
        }
    }

    /// <summary>Rubberduck > Code Tools.</summary>
    public sealed class CodeToolsParentMenu : IParentMenuItem
    {
        private const string MenuKey = "RubberduckMenu_CodeTools";
        private readonly CodeToolsMenuContent _content;

        public CodeToolsParentMenu(IEnumerable<ICodeToolSet> sets)
        {
            _content = new CodeToolsMenuContent(sets, MenuKey, () => Item.Controls);
        }

        public ICommandBarControls Parent { get; set; }
        public ICommandBarPopup Item { get; private set; }
        public string Key => MenuKey;
        public Func<string> Caption => () => RubberduckMenus.ResourceManager.GetString(MenuKey, CultureInfo.CurrentUICulture);
        public Func<string> ToolTipText => () => string.Empty;
        public bool BeginGroup => false;
        public int DisplayOrder => (int)RubberduckMenuItemDisplayOrder.CodeTools;

        public void Initialize()
        {
            Item = Parent.AddPopup();
            Item.Tag = MenuKey;
            Item.Caption = Caption();
            _content.Build();
        }

        public void Localize()
        {
            if (Item != null)
            {
                Item.Caption = Caption();
            }
        }

        public void RemoveMenu()
        {
            if (Item == null)
            {
                return;
            }
            _content.Remove();
            Item.Delete();
            Item.Dispose();
            Item = null;
        }

        public Task EvaluateCanExecuteAsync(RubberduckParserState state, CancellationToken token)
        {
            return Task.CompletedTask;
        }
    }

    /// <summary>"Rubberduck Code Tools" toolbar: the same drop-downs as Rubberduck > Code Tools.</summary>
    public sealed class CodeToolsCommandBar : AppCommandBarBase, IDisposable
    {
        public const string ToolbarName = "Rubberduck Code Tools";
        private readonly CodeToolsMenuContent _content;
        private bool _isDisposed;

        public CodeToolsCommandBar(IEnumerable<ICodeToolSet> sets, IUiDispatcher uiDispatcher)
            : base(ToolbarName, CommandBarPosition.Top, new ICommandMenuItem[0], uiDispatcher)
        {
            _content = new CodeToolsMenuContent(sets, "CodeToolsToolbar", () => Item.Controls);
        }

        public override void Initialize()
        {
            base.Initialize();
            if (Item != null)
            {
                _content.Build();
            }
        }

        public void Dispose()
        {
            if (_isDisposed)
            {
                return;
            }
            _isDisposed = true;
            _content.Remove();
            RemoveCommandBar();
        }
    }
}
