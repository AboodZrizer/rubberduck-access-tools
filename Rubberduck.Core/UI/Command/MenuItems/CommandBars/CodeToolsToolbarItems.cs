using Rubberduck.CodeTools;
using Rubberduck.Parsing.VBA;
using Rubberduck.UI.Command.MenuItems.ParentMenus;

namespace Rubberduck.UI.Command.MenuItems.CommandBars
{
    /// <summary>Editing toolbar button with a built-in Office icon.</summary>
    public abstract class FaceToolbarItemBase : EditingToolbarItemBase, IBuiltInFaceMenuItem
    {
        protected FaceToolbarItemBase(CommandBase command) : base(command) { }
        public abstract int BuiltInFaceId { get; }
        public override bool EvaluateCanExecute(RubberduckParserState state) => true;
    }

    public sealed class SearchSymbolsToolbarItem : FaceToolbarItemBase
    {
        public SearchSymbolsToolbarItem(SearchSymbolsCommand command) : base(command) { }
        public override string Key => "EditingToolbar_SearchSymbols";
        public override int BuiltInFaceId => 141;
        public override bool BeginGroup => true;
        public override int DisplayOrder => (int)EditingToolbarItemDisplayOrder.SearchSymbols;
    }

    public sealed class NavigateBackToolbarItem : FaceToolbarItemBase
    {
        public NavigateBackToolbarItem(NavigateBackCommand command) : base(command) { }
        public override string Key => "EditingToolbar_Back";
        public override int BuiltInFaceId => 1017;
        public override int DisplayOrder => (int)EditingToolbarItemDisplayOrder.Back;
    }

    public sealed class NavigateForwardToolbarItem : FaceToolbarItemBase
    {
        public NavigateForwardToolbarItem(NavigateForwardCommand command) : base(command) { }
        public override string Key => "EditingToolbar_Forward";
        public override int BuiltInFaceId => 1018;
        public override int DisplayOrder => (int)EditingToolbarItemDisplayOrder.Forward;
    }

    public sealed class CodeToolsToolbarItem : FaceToolbarItemBase
    {
        public CodeToolsToolbarItem(CodeToolsCommand command) : base(command) { }
        public override string Key => "EditingToolbar_CodeTools";
        public override int BuiltInFaceId => 548;
        public override int DisplayOrder => (int)EditingToolbarItemDisplayOrder.CodeTools;
    }

    public sealed class CodeToolsCommandMenuItem : CommandMenuItemBase
    {
        public CodeToolsCommandMenuItem(CodeToolsCommand command) : base(command) { }
        public override string Key => "RubberduckMenu_CodeTools";
        public override int DisplayOrder => (int)RubberduckMenuItemDisplayOrder.CodeTools;
        public override bool EvaluateCanExecute(RubberduckParserState state) => true;
    }
}
