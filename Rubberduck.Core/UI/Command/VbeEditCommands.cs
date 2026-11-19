using System.Runtime.InteropServices;
using NLog;
using Rubberduck.VBEditor.SafeComWrappers;
using Rubberduck.VBEditor.SafeComWrappers.Abstract;

namespace Rubberduck.UI.Command
{
    /// <summary>
    /// Runs one of the VBE's own editing commands (Indent, Outdent, Comment Block, Uncomment Block) by executing the VBE's
    /// original built-in control. The VBE does the work, so behaviour, selection handling and undo are exactly the native
    /// ones; Rubberduck does not reimplement them.
    /// </summary>
    /// <remarks>
    /// Copies of these built-in controls placed on an add-in toolbar (CommandBarControls.Add(Type, Id)) do not run their
    /// command in the VBE (verified in Access 2024 x64), so the toolbar uses Rubberduck buttons that execute the original.
    /// The original controls live on the VBE's built-in "Edit" toolbar and work even while that toolbar is hidden.
    /// </remarks>
    [ComVisible(false)]
    public abstract class VbeBuiltInEditCommand : CommandBase
    {
        private static readonly Logger ClassLogger = LogManager.GetCurrentClassLogger();
        private readonly IVBE _vbe;

        protected VbeBuiltInEditCommand(IVBE vbe, int controlId)
        {
            _vbe = vbe;
            ControlId = controlId;
            AddToCanExecuteEvaluation(_ => HasActiveCodePane());
            AddToOnExecuteEvaluation(_ => HasActiveCodePane());
        }

        /// <summary>Id of the VBE built-in control (also its face id).</summary>
        public int ControlId { get; }

        private bool HasActiveCodePane()
        {
            using (var pane = _vbe.ActiveCodePane)
            {
                return pane != null && !pane.IsWrappingNullReference;
            }
        }

        protected override void OnExecute(object parameter)
        {
            try
            {
                using (var commandBars = _vbe.CommandBars)
                using (var control = commandBars.FindControl(ControlType.Button, ControlId))
                {
                    if (control == null || control.IsWrappingNullReference)
                    {
                        ClassLogger.Warn($"VBE built-in control {ControlId} was not found.");
                        return;
                    }
                    control.Execute();
                }
            }
            catch (COMException exception)
            {
                ClassLogger.Warn(exception, $"Executing VBE built-in control {ControlId} failed.");
            }
        }
    }

    [ComVisible(false)]
    public sealed class VbeIndentCommand : VbeBuiltInEditCommand
    {
        public VbeIndentCommand(IVBE vbe) : base(vbe, MenuItems.CommandBars.VbeControlIds.Indent) { }
    }

    [ComVisible(false)]
    public sealed class VbeOutdentCommand : VbeBuiltInEditCommand
    {
        public VbeOutdentCommand(IVBE vbe) : base(vbe, MenuItems.CommandBars.VbeControlIds.Outdent) { }
    }

    [ComVisible(false)]
    public sealed class VbeCommentBlockCommand : VbeBuiltInEditCommand
    {
        public VbeCommentBlockCommand(IVBE vbe) : base(vbe, MenuItems.CommandBars.VbeControlIds.CommentBlock) { }
    }

    [ComVisible(false)]
    public sealed class VbeUncommentBlockCommand : VbeBuiltInEditCommand
    {
        public VbeUncommentBlockCommand(IVBE vbe) : base(vbe, MenuItems.CommandBars.VbeControlIds.UncommentBlock) { }
    }
}
