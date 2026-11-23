using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using System.Threading;
using System.Threading.Tasks;
using Rubberduck.CodeTools;
using Rubberduck.Parsing.VBA;
using Rubberduck.Resources.Menus;
using Rubberduck.VBEditor.SafeComWrappers;
using Rubberduck.VBEditor.SafeComWrappers.Abstract;

namespace Rubberduck.UI.Command.MenuItems.ParentMenus
{
    /// <summary>Submenu with one nested submenu per group of code tools; rebuilt when the tools (e.g. the snippets) change.</summary>
    public sealed class CodeToolsParentMenu : IParentMenuItem
    {
        private const string MenuKey = "RubberduckMenu_CodeTools";
        private readonly IReadOnlyList<ICodeToolSet> _sets;
        private readonly List<ICommandBarPopup> _groups = new List<ICommandBarPopup>();
        private readonly List<ICommandBarControls> _groupControls = new List<ICommandBarControls>();
        private readonly List<ICommandBarButton> _buttons = new List<ICommandBarButton>();
        private readonly Dictionary<string, CodeTool> _tools = new Dictionary<string, CodeTool>();
        private string _built;

        public CodeToolsParentMenu(IEnumerable<ICodeToolSet> sets)
        {
            _sets = sets.ToList();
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
            Build();
        }

        public void Localize()
        {
            if (Item != null)
            {
                Item.Caption = Caption();
            }
        }

        private void Build()
        {
            var groups = _sets.SelectMany(set => set.Tools()).GroupBy(tool => tool.Group).ToList();
            var content = string.Join("\n", groups.SelectMany(group => group.Select(tool => group.Key + "\t" + tool.Title)));
            if (content == _built)
            {
                return;
            }
            Clear();
            _built = content;
            using (var controls = Item.Controls)
            {
                foreach (var group in groups)
                {
                    var popup = controls.AddPopup();
                    popup.Caption = group.Key;
                    popup.Tag = MenuKey + "::" + group.Key;
                    _groups.Add(popup);
                    var children = popup.Controls;
                    _groupControls.Add(children);
                    foreach (var tool in group)
                    {
                        var button = children.AddButton();
                        button.Caption = tool.Title.Replace("&", "&&");
                        // Office raises Click for every button with the same tag: it has to be unique.
                        button.Tag = $"{MenuKey}::{_tools.Count}";
                        button.Click += OnClick;
                        _tools.Add(button.Tag, tool);
                        _buttons.Add(button);
                    }
                }
            }
        }

        private void OnClick(object sender, CommandBarButtonClickEventArgs e)
        {
            if (_tools.TryGetValue(e.Tag, out var tool))
            {
                CodeToolRunner.Run(tool, () =>
                {
                    if (Item != null)
                    {
                        Build();
                    }
                });
            }
        }

        private void Clear()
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

        public void RemoveMenu()
        {
            if (Item == null)
            {
                return;
            }
            Clear();
            Item.Delete();
            Item.Dispose();
            Item = null;
        }

        public Task EvaluateCanExecuteAsync(RubberduckParserState state, CancellationToken token)
        {
            return Task.CompletedTask;
        }
    }
}
