using System.Runtime.InteropServices;
using Rubberduck.Common;
using Rubberduck.Diagnostics;
using Rubberduck.Interaction;
using Rubberduck.Resources.Menus;
using Path = System.IO.Path;

namespace Rubberduck.UI.Command
{
    /// <summary>
    /// Exports a redacted diagnostic report (.zip with environment, add-in registrations and recent logs)
    /// to %LOCALAPPDATA%\Rubberduck\Diagnostics and opens the folder.
    /// </summary>
    [ComVisible(false)]
    public class ExportDiagnosticReportCommand : CommandBase
    {
        private readonly IMessageBox _messageBox;
        private readonly IOperatingSystem _operatingSystem;

        public ExportDiagnosticReportCommand(IMessageBox messageBox, IOperatingSystem operatingSystem)
        {
            _messageBox = messageBox;
            _operatingSystem = operatingSystem;
        }

        protected override void OnExecute(object parameter)
        {
            var path = DiagnosticReport.Export();
            if (path == null)
            {
                _messageBox.NotifyWarn(RubberduckMenus.ResourceManager.GetString("DiagnosticReport_ExportFailed") ?? "The diagnostic report could not be exported. See the Rubberduck log for details.", "Rubberduck");
                return;
            }

            var format = RubberduckMenus.ResourceManager.GetString("DiagnosticReport_Exported") ?? "Diagnostic report exported (sensitive data redacted):\n{0}";
            _messageBox.Message(string.Format(format, path));
            _operatingSystem.ShowFolder(Path.GetDirectoryName(path));
        }
    }
}
