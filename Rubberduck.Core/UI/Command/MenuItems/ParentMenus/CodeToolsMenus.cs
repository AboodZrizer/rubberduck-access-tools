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
    /// <summary>The menus of the code tools by topic: each topic has one or more groups of tools.</summary>
    internal static class ToolTopics
    {
        public const string Code = "Code", Quality = "Quality", Access = "Access", Ai = "AI", Windows = "Windows";

        private static readonly (string Topic, string[] Groups)[] All =
        {
            (Code, new[] { "Editing", "Snippets", "Error Handler", "Headers", "Line Numbers", "History" }),
            (Quality, new[] { "Checks", "Analysis", "Profiler" }),
            (Access, new[] { "Application", "Design", "Menus and Ribbon", "Git", "Database", "SQL" }),
            (Ai, new[] { "AI" }),
            (Windows, new[] { "Appearance" })
        };

        /// <summary>Tools that come from several sets: the usual order of work, the dangerous and rare ones last.</summary>
        private static readonly string[] Titles =
        {
            "Where Used", "Rename in", "Find Unused", "Scan Forms", "Build",
            "Export Application", "Compare and", "Import Application", "Export Everything", "Export Options", "Project Guide",
            "Quick Fixes", "Error Handling of", "Make API", "Convert to Late", "Inspection Options",
            "Insert in", "Remove from", "Edit Template", "Add Module with",
            "Run SQL", "Check Saved", "Check SQL", "SQL to VBA", "Selected VBA",
            "Database Explorer", "Generate", "External"
        };

        /// <summary>The topics of the toolbar.</summary>
        public static readonly IReadOnlyList<string> Toolbar = new[] { Code, Quality, Access, Ai };

        public static string Of(string group) => All.FirstOrDefault(topic => topic.Groups.Contains(group)).Topic ?? Code;
        public static int Order(string group) => Array.IndexOf(All.SelectMany(topic => topic.Groups).ToArray(), group);
        public static int TitleOrder(string title) => Array.FindIndex(Titles, start => title.StartsWith(start, StringComparison.Ordinal));
        public static bool HasGroups(string topic) => All.First(item => item.Topic == topic).Groups.Length > 1;
    }

    /// <summary>The drop-downs of one or more topics; rebuilt when the tools (e.g. the snippets) change.</summary>
    internal sealed class CodeToolsMenuContent
    {
        private static readonly Logger Logger = LogManager.GetCurrentClassLogger();
        private readonly IReadOnlyList<ICodeToolSet> _sets;
        private readonly string _key;
        private readonly string _topic;
        private readonly Func<ICommandBarControls> _target;
        private readonly List<ICommandBarPopup> _groups = new List<ICommandBarPopup>();
        private readonly List<ICommandBarControls> _groupControls = new List<ICommandBarControls>();
        private readonly List<ICommandBarButton> _buttons = new List<ICommandBarButton>();
        private readonly Dictionary<string, CodeTool> _tools = new Dictionary<string, CodeTool>();
        private string _built;
        private int _version;

        /// <param name="key">Makes the buttons' tags unique: Office raises Click for every button with the same tag.</param>
        /// <param name="topic">Only this topic, without a drop-down of its own; null for the topics of the toolbar.</param>
        public CodeToolsMenuContent(IEnumerable<ICodeToolSet> sets, string key, string topic, Func<ICommandBarControls> target)
        {
            _topic = topic;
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
            var topics = _sets.SelectMany(set => set.Tools()).OrderBy(tool => ToolTopics.Order(tool.Group)).ThenBy(tool => ToolTopics.TitleOrder(tool.Title)).GroupBy(tool => ToolTopics.Of(tool.Group))
                .Where(topic => _topic == null ? ToolTopics.Toolbar.Contains(topic.Key) : topic.Key == _topic).ToList();
            var content = string.Join("\n", topics.SelectMany(topic => topic.Select(tool => tool.Group + "\t" + tool.Title)));
            if (content == _built)
            {
                return;
            }
            RemoveControls();
            _built = content;
            _version++;
            using (var controls = _target())
            {
                foreach (var topic in topics)
                {
                    var parent = _topic == null ? AddPopup(controls, topic.Key, false) : controls;
                    var first = _topic != null;
                    foreach (var group in topic.GroupBy(tool => tool.Group))
                    {
                        var target = ToolTopics.HasGroups(topic.Key) ? AddPopup(parent, group.Key, first) : parent;
                        foreach (var tool in group)
                        {
                            AddButton(target, tool, first && target == parent);
                            first = false;
                        }
                    }
                }
            }
        }

        private ICommandBarControls AddPopup(ICommandBarControls parent, string caption, bool beginsGroup)
        {
            var popup = parent.AddPopup();
            popup.Caption = caption;
            popup.Tag = _key + "::" + caption;
            popup.BeginsGroup = beginsGroup;
            _groups.Add(popup);
            var children = popup.Controls;
            _groupControls.Add(children);
            return children;
        }

        private void AddButton(ICommandBarControls parent, CodeTool tool, bool beginsGroup)
        {
            var button = parent.AddButton();
            var tag = $"{_key}::{_version}.{_tools.Count}";
            button.Caption = tool.Title.Replace("&", "&&");
            button.Tag = tag;
            button.BeginsGroup = beginsGroup;
            button.Click += OnClick;
            _tools.Add(tag, tool);
            _buttons.Add(button);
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
            foreach (var group in Enumerable.Reverse(_groups)) // the inner ones first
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

    /// <summary>A menu with commands, followed by the code tools of its topic.</summary>
    public abstract class ToolTopicMenu : ParentMenuItemBase
    {
        private readonly CodeToolsMenuContent _content;

        protected ToolTopicMenu(IUiDispatcher dispatcher, string key, IEnumerable<IMenuItem> items, IEnumerable<ICodeToolSet> sets, string topic)
            : base(dispatcher, key, items)
        {
            _content = new CodeToolsMenuContent(sets, key, topic, () => Item.Controls);
        }

        public override void Initialize()
        {
            base.Initialize();
            if (Item != null)
            {
                _content.Build();
            }
        }

        public override void RemoveMenu()
        {
            _content.Remove();
            base.RemoveMenu();
        }
    }

    public class ParseParentMenu : ParentMenuItemBase
    {
        public ParseParentMenu(IEnumerable<IMenuItem> items, IUiDispatcher dispatcher) : base(dispatcher, "RubberduckMenu_Parse", items) { }
        public override int DisplayOrder => (int)RubberduckMenuItemDisplayOrder.Parse;
    }

    public class CodeParentMenu : ToolTopicMenu
    {
        public CodeParentMenu(IEnumerable<IMenuItem> items, IEnumerable<ICodeToolSet> sets, IUiDispatcher dispatcher) : base(dispatcher, "RubberduckMenu_Code", items, sets, ToolTopics.Code) { }
        public override bool BeginGroup => true;
        public override int DisplayOrder => (int)RubberduckMenuItemDisplayOrder.Code;
    }

    public class QualityParentMenu : ToolTopicMenu
    {
        public QualityParentMenu(IEnumerable<IMenuItem> items, IEnumerable<ICodeToolSet> sets, IUiDispatcher dispatcher) : base(dispatcher, "RubberduckMenu_Quality", items, sets, ToolTopics.Quality) { }
        public override int DisplayOrder => (int)RubberduckMenuItemDisplayOrder.Quality;
    }

    public class AccessParentMenu : ToolTopicMenu
    {
        public AccessParentMenu(IEnumerable<IMenuItem> items, IEnumerable<ICodeToolSet> sets, IUiDispatcher dispatcher) : base(dispatcher, "RubberduckMenu_Access", items, sets, ToolTopics.Access) { }
        public override bool BeginGroup => true;
        public override int DisplayOrder => (int)RubberduckMenuItemDisplayOrder.Access;
    }

    public class AiParentMenu : ToolTopicMenu
    {
        public AiParentMenu(IEnumerable<IMenuItem> items, IEnumerable<ICodeToolSet> sets, IUiDispatcher dispatcher) : base(dispatcher, "RubberduckMenu_Ai", items, sets, ToolTopics.Ai) { }
        public override int DisplayOrder => (int)RubberduckMenuItemDisplayOrder.Ai;
    }

    /// <summary>"Rubberduck Code Tools" toolbar: the topics of the Rubberduck menu.</summary>
    public sealed class CodeToolsCommandBar : AppCommandBarBase, IDisposable
    {
        public const string ToolbarName = "Rubberduck Code Tools";
        private readonly CodeToolsMenuContent _content;
        private bool _isDisposed;

        public CodeToolsCommandBar(IEnumerable<ICodeToolSet> sets, IUiDispatcher uiDispatcher)
            : base(ToolbarName, CommandBarPosition.Top, new ICommandMenuItem[0], uiDispatcher)
        {
            _content = new CodeToolsMenuContent(sets, "CodeToolsToolbar", null, () => Item.Controls);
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
            ToolFormKeys.CloseAll();
            _content.Remove();
            RemoveCommandBar();
        }
    }
}
