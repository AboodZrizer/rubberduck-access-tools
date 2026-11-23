using System.Drawing;
using Rubberduck.Parsing.VBA;
using Rubberduck.UI.Command;
using Rubberduck.UI.Command.ComCommands;
using Rubberduck.VBEditor.SafeComWrappers;

namespace Rubberduck.UI.Command.MenuItems.CommandBars
{
    /// <summary>Display order of the Rubberduck buttons on the Editing toolbar (after the VBE's built-in editing buttons).</summary>
    public enum EditingToolbarItemDisplayOrder
    {
        VbeIndent,
        VbeOutdent,
        VbeCommentBlock,
        VbeUncommentBlock,
        SmartIndentProcedure,
        SmartIndentModule,
        NoIndentAnnotation,
        SearchSymbols,
        Back,
        Forward,
        CodeTools
    }

    /// <summary>
    /// Base for icon-only Editing toolbar buttons. They wrap the existing Rubberduck commands (no duplicate implementation);
    /// enabled state comes from the command's own CanExecute (active code pane, selected module, ...).
    /// </summary>
    public abstract class EditingToolbarItemBase : CommandMenuItemBase
    {
        protected EditingToolbarItemBase(CommandBase command) : base(command)
        {
        }

        public override ButtonStyle ButtonStyle => ButtonStyle.Icon;
        public override string ToolTipKey { get => Key; set { } }

        public override bool EvaluateCanExecute(RubberduckParserState state)
        {
            return Command?.CanExecute(state) ?? false;
        }
    }

    /// <summary>A toolbar item that shows a built-in Office/VBE face (icon) instead of a Rubberduck picture.</summary>
    public interface IBuiltInFaceMenuItem
    {
        int BuiltInFaceId { get; }
    }

    /// <summary>Toolbar button running one of the VBE's own editing commands, shown with the VBE's own icon.</summary>
    public abstract class VbeEditToolbarItemBase : EditingToolbarItemBase, IBuiltInFaceMenuItem
    {
        protected VbeEditToolbarItemBase(VbeBuiltInEditCommand command) : base(command)
        {
            BuiltInFaceId = command.ControlId;
        }

        public int BuiltInFaceId { get; }
    }

    public sealed class VbeIndentToolbarItem : VbeEditToolbarItemBase
    {
        public VbeIndentToolbarItem(VbeIndentCommand command) : base(command) { }
        public override string Key => "EditingToolbar_Indent";
        public override int DisplayOrder => (int)EditingToolbarItemDisplayOrder.VbeIndent;
    }

    public sealed class VbeOutdentToolbarItem : VbeEditToolbarItemBase
    {
        public VbeOutdentToolbarItem(VbeOutdentCommand command) : base(command) { }
        public override string Key => "EditingToolbar_Outdent";
        public override int DisplayOrder => (int)EditingToolbarItemDisplayOrder.VbeOutdent;
    }

    public sealed class VbeCommentBlockToolbarItem : VbeEditToolbarItemBase
    {
        public VbeCommentBlockToolbarItem(VbeCommentBlockCommand command) : base(command) { }
        public override string Key => "EditingToolbar_CommentBlock";
        public override int DisplayOrder => (int)EditingToolbarItemDisplayOrder.VbeCommentBlock;
        public override bool BeginGroup => true;
    }

    public sealed class VbeUncommentBlockToolbarItem : VbeEditToolbarItemBase
    {
        public VbeUncommentBlockToolbarItem(VbeUncommentBlockCommand command) : base(command) { }
        public override string Key => "EditingToolbar_UncommentBlock";
        public override int DisplayOrder => (int)EditingToolbarItemDisplayOrder.VbeUncommentBlock;
    }

    public sealed class SmartIndentProcedureToolbarItem : EditingToolbarItemBase
    {
        public SmartIndentProcedureToolbarItem(IndentCurrentProcedureCommand command) : base(command) { }

        public override string Key => "EditingToolbar_SmartIndentProcedure";
        public override int DisplayOrder => (int)EditingToolbarItemDisplayOrder.SmartIndentProcedure;
        public override bool BeginGroup => true;
        public override Image Image => ToolbarIcons.SmartIndentProcedure.Picture;
        public override Image Mask => ToolbarIcons.SmartIndentProcedure.Mask;
    }

    public sealed class SmartIndentModuleToolbarItem : EditingToolbarItemBase
    {
        public SmartIndentModuleToolbarItem(IndentCurrentModuleCommand command) : base(command) { }

        public override string Key => "EditingToolbar_SmartIndentModule";
        public override int DisplayOrder => (int)EditingToolbarItemDisplayOrder.SmartIndentModule;
        public override Image Image => ToolbarIcons.SmartIndentModule.Picture;
        public override Image Mask => ToolbarIcons.SmartIndentModule.Mask;
    }

    public sealed class NoIndentAnnotationToolbarItem : EditingToolbarItemBase
    {
        public NoIndentAnnotationToolbarItem(NoIndentAnnotationCommand command) : base(command) { }

        public override string Key => "EditingToolbar_NoIndentAnnotation";
        public override int DisplayOrder => (int)EditingToolbarItemDisplayOrder.NoIndentAnnotation;
        public override Image Image => ToolbarIcons.NoIndent.Picture;
        public override Image Mask => ToolbarIcons.NoIndent.Mask;
    }
}
