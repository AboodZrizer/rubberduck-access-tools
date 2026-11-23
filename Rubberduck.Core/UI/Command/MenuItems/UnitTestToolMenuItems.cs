using System;
using NLog;
using Rubberduck.CodeTools;
using Rubberduck.Parsing.VBA;
using Rubberduck.UI.Command.MenuItems.ParentMenus;

namespace Rubberduck.UI.Command.MenuItems
{
    /// <summary>Unit Tests menu entry that runs a code tool; always available.</summary>
    public abstract class UnitTestToolMenuItemBase : CommandMenuItemBase
    {
        protected UnitTestToolMenuItemBase(string title, Action run)
            : base(new DelegateCommand(LogManager.GetCurrentClassLogger(), parameter => CodeToolRunner.Run(new CodeTool("Unit Tests", title, run))))
        {
        }

        public override bool EvaluateCanExecute(RubberduckParserState state) => true;
    }

    public sealed class AddTestDatabaseModuleMenuItem : UnitTestToolMenuItemBase
    {
        public AddTestDatabaseModuleMenuItem(AccessToolSet tools) : base("Add Test Database Module", tools.AddTestDatabaseModule) { }
        public override string Key => "UnitTestingMenu_AddTestDatabaseModule";
        public override int DisplayOrder => (int)UnitTestingMenuItemDisplayOrder.AddTestDatabaseModule;
    }

    public sealed class SaveJUnitReportMenuItem : UnitTestToolMenuItemBase
    {
        public SaveJUnitReportMenuItem(TestRunMonitor monitor) : base("Save Report", monitor.SaveJUnit) { }
        public override string Key => "UnitTestingMenu_SaveJUnit";
        public override bool BeginGroup => true;
        public override int DisplayOrder => (int)UnitTestingMenuItemDisplayOrder.SaveJUnit;
    }

    public sealed class SaveHtmlReportMenuItem : UnitTestToolMenuItemBase
    {
        public SaveHtmlReportMenuItem(TestRunMonitor monitor) : base("Save Report", monitor.SaveHtml) { }
        public override string Key => "UnitTestingMenu_SaveHtml";
        public override int DisplayOrder => (int)UnitTestingMenuItemDisplayOrder.SaveHtml;
    }

    public sealed class ShowTestLogMenuItem : UnitTestToolMenuItemBase
    {
        public ShowTestLogMenuItem(TestRunMonitor monitor) : base("Test Execution Log", monitor.ShowLog) { }
        public override string Key => "UnitTestingMenu_ShowLog";
        public override int DisplayOrder => (int)UnitTestingMenuItemDisplayOrder.ShowLog;
    }
}
