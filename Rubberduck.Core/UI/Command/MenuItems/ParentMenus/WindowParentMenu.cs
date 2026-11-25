using System.Collections.Generic;
using Rubberduck.CodeTools;
using Rubberduck.Parsing.UIContext;

namespace Rubberduck.UI.Command.MenuItems.ParentMenus
{
    public class WindowParentMenu : ToolTopicMenu
    {
        public WindowParentMenu(IEnumerable<IMenuItem> items, IEnumerable<ICodeToolSet> sets, IUiDispatcher dispatcher)
            : base(dispatcher, "WindowMenu", items, sets, ToolTopics.Windows)
        {
        }

        public override bool BeginGroup => true;
        public override int DisplayOrder => (int)RubberduckMenuItemDisplayOrder.Windows;
    }

    public enum WindowMenuItemDisplayOrder
    {
         TestExplorer,
         CodeExplorer,
         CodeMetrics,
         ToDoExplorer,
         ModuleTabsPanel,
         NavigatorPanel,
         OpenModulesPanel,
         ActivityPanel
    }
}
