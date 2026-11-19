using Rubberduck.Parsing.VBA;
using Rubberduck.UI.Command.MenuItems.ParentMenus;

namespace Rubberduck.UI.Command.MenuItems
{
    public class ExportDiagnosticReportCommandMenuItem : CommandMenuItemBase
    {
        public ExportDiagnosticReportCommandMenuItem(ExportDiagnosticReportCommand command) : base(command)
        {
        }

        public override string Key => "RubberduckMenu_ExportDiagnosticReport";
        public override int DisplayOrder => (int)RubberduckMenuItemDisplayOrder.Diagnostics;

        /// <summary>Available at all times, including while parsing or after a parser error.</summary>
        public override bool EvaluateCanExecute(RubberduckParserState state)
        {
            return true;
        }
    }
}
