using System.Collections.Generic;
using Rubberduck.Parsing.UIContext;

namespace Rubberduck.UI.Command.MenuItems.ParentMenus
{
    public class RubberduckParentMenu : ParentMenuItemBase
    {
        public RubberduckParentMenu(IEnumerable<IMenuItem> items, int beforeIndex, IUiDispatcher dispatcher) 
            : base(dispatcher, "RubberduckMenu", items, beforeIndex)
        {
        }
    }

    public enum RubberduckMenuItemDisplayOrder
    {
        Parse,
        Code,
        Refactorings,
        Navigate,
        UnitTesting,
        Quality,
        Access,
        Ai,
        Project,
        Windows,
        Settings,
        Diagnostics,
        About,
    }

    public enum ParseMenuItemDisplayOrder
    {
        Refresh,
        ParseActiveProject,
        ParseCurrentModule,
        CancelParsing,
    }

    public enum QualityMenuItemDisplayOrder
    {
        CodeInspections,
        ToDoExplorer,
        CodeMetrics,
    }
}
