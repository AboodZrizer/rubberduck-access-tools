using System;
using System.Drawing;
using System.Runtime.InteropServices;
using Rubberduck.Parsing.VBA;
using Rubberduck.Resources;
using Rubberduck.UI.Command.MenuItems;
using Rubberduck.UI.Command.MenuItems.CommandBars;
using Rubberduck.UI.Command.MenuItems.ParentMenus;
using Rubberduck.VBEditor.SafeComWrappers;
using Rubberduck.VBEditor.SafeComWrappers.Abstract;

namespace Rubberduck.UI.Command
{
    /// <summary>Re-parses only the active module (and re-resolves the modules referencing it).</summary>
    [ComVisible(false)]
    public class ParseCurrentModuleCommand : CommandBase
    {
        private readonly RubberduckParserState _state;
        private readonly IVBE _vbe;

        public ParseCurrentModuleCommand(RubberduckParserState state, IVBE vbe)
        {
            _state = state;
            _vbe = vbe;
        }

        protected override void OnExecute(object parameter)
        {
            using (var pane = _vbe.ActiveCodePane)
            {
                if (pane == null || pane.IsWrappingNullReference)
                {
                    return;
                }
                var module = pane.QualifiedModuleName;
                _state.OnParseRequested(new ScopedParseRequest("module " + module.ComponentName, candidate => candidate.Equals(module)));
            }
        }
    }

    /// <summary>Re-parses only the modules of the active project.</summary>
    [ComVisible(false)]
    public class ParseActiveProjectCommand : CommandBase
    {
        private readonly RubberduckParserState _state;
        private readonly IVBE _vbe;

        public ParseActiveProjectCommand(RubberduckParserState state, IVBE vbe)
        {
            _state = state;
            _vbe = vbe;
        }

        protected override void OnExecute(object parameter)
        {
            using (var project = _vbe.ActiveVBProject)
            {
                if (project == null || project.IsWrappingNullReference)
                {
                    return;
                }
                var id = project.ProjectId;
                _state.OnParseRequested(new ScopedParseRequest("project " + project.Name, module => module.ProjectId == id));
            }
        }
    }

    public class ParseCurrentModuleCommandMenuItem : CommandMenuItemBase
    {
        public ParseCurrentModuleCommandMenuItem(ParseCurrentModuleCommand command) : base(command) { }
        public override string Key => "RubberduckMenu_ParseCurrentModule";
        public override int DisplayOrder => (int)RubberduckMenuItemDisplayOrder.ParseCurrentModule;
        public override bool EvaluateCanExecute(RubberduckParserState state) => state != null && (state.Status < ParserState.Started || state.Status >= ParserState.Ready);
    }

    public class ParseActiveProjectCommandMenuItem : CommandMenuItemBase
    {
        public ParseActiveProjectCommandMenuItem(ParseActiveProjectCommand command) : base(command) { }
        public override string Key => "RubberduckMenu_ParseActiveProject";
        public override int DisplayOrder => (int)RubberduckMenuItemDisplayOrder.ParseActiveProject;
        public override bool EvaluateCanExecute(RubberduckParserState state) => state != null && (state.Status < ParserState.Started || state.Status >= ParserState.Ready);
    }

    /// <summary>Cancel button next to the parser status on the Rubberduck toolbar; only visible while a parse is running.</summary>
    public class CancelParsingToolbarItem : CommandMenuItemBase
    {
        public CancelParsingToolbarItem(CancelParsingCommand command) : base(command) { }
        public override string Key => "RubberduckMenu_CancelParsing";
        public override Func<string> ToolTipText => () => Caption();
        public override bool IsVisible => false;
        public override bool HiddenWhenDisabled => true;
        public override ButtonStyle ButtonStyle => ButtonStyle.Icon;
        public override Image Image => CommandBarIcons.cross_circle;
        public override Image Mask => CommandBarIcons.circle_mask;
        public override int DisplayOrder => (int)RubberduckCommandBarItemDisplayOrder.CancelParsing;

        public override bool EvaluateCanExecute(RubberduckParserState state) =>
            state != null && state.Status >= ParserState.Started && state.Status < ParserState.Ready;
    }
}
