using System.Collections.Generic;
using System.Linq;
using System.Runtime.InteropServices;
using Rubberduck.Interaction;
using Rubberduck.Parsing.Annotations.Concrete;
using Rubberduck.Parsing.Symbols;
using Rubberduck.Parsing.VBA;
using Rubberduck.SmartIndenter;
using Rubberduck.VBEditor.Events;
using Rubberduck.VBEditor.SafeComWrappers;
using Rubberduck.VBEditor.SafeComWrappers.Abstract;

namespace Rubberduck.UI.Command.ComCommands
{
    [ComVisible(false)]
    public class IndentCurrentProjectCommand : ComCommandBase
    {
        private readonly IVBE _vbe;
        private readonly IIndenter _indenter;
        private readonly RubberduckParserState _state;
        private readonly IMessageBox _messageBox;
        private readonly Rubberduck.UI.Progress.IProgressRunner _progress;

        public IndentCurrentProjectCommand(
            IVBE vbe, 
            IIndenter indenter, 
            RubberduckParserState state, 
            IVbeEvents vbeEvents, 
            IMessageBox messageBox,
            Rubberduck.UI.Progress.IProgressRunner progress)
            : base(vbeEvents)
        {
            _vbe = vbe;
            _indenter = indenter;
            _state = state;
            _messageBox = messageBox;
            _progress = progress;

            AddToCanExecuteEvaluation(SpecialEvaluateCanExecute);
        }

        private bool SpecialEvaluateCanExecute(object parameter)
        {
            using (var vbProject = _vbe.ActiveVBProject)
            {
                return !vbProject.IsWrappingNullReference &&
                       vbProject.Protection != ProjectProtection.Locked;
            }
        }

        protected override void OnExecute(object parameter)
        {
            List<IVBComponent> components;
            var ownsComponents = false; // wrappers from the parser's projects provider are shared and must not be disposed
            if (_state.IsDirty())
            {
                if (!_messageBox.ConfirmYesNo(
                        Resources.RubberduckUI.Indenter_ContinueIndentWithoutAnnotations,
                        Resources.RubberduckUI.Indenter_ContinueIndentWithoutAnnotations_DialogCaption,
                        false))
                    return;

                // Same scope as IIndenter.IndentCurrentProject: every module of the active, unlocked project.
                components = new List<IVBComponent>();
                ownsComponents = true;
                using (var project = _vbe.ActiveVBProject)
                {
                    if (project.IsWrappingNullReference || project.Protection == ProjectProtection.Locked)
                    {
                        return;
                    }
                    using (var vbComponents = project.VBComponents)
                    {
                        components.AddRange(vbComponents);
                    }
                }
            }
            else
            {                
                var componentDeclarations = _state.AllUserDeclarations.Where(c =>
                    c.DeclarationType.HasFlag(DeclarationType.Module) &&
                    !c.Annotations.Any(pta => pta.Annotation is NoIndentAnnotation) &&
                    c.ProjectId == _vbe.ActiveVBProject.ProjectId);

                components = componentDeclarations
                    .Select(declaration => _state.ProjectsProvider.Component(declaration.QualifiedName.QualifiedModuleName))
                    .ToList();
            }

            // Indenting a whole project can take a while: the VBE is locked against input and the progress is shown.
            try
            {
                _progress.Run("Rubberduck - Indent Project", components.Count, progress =>
                {
                    for (var i = 0; i < components.Count && !progress.CancellationRequested; i++)
                    {
                        var component = components[i];
                        progress.Report(i, component.Name);
                        _indenter.Indent(component);
                        progress.Report(i + 1, component.Name);
                    }
                });
            }
            finally
            {
                if (ownsComponents)
                {
                    components.ForEach(component => component.Dispose());
                }
            }

            if (_state.Status >= ParserState.Ready || _state.Status == ParserState.Pending)
            {
                _state.OnParseRequested(this);
            }
        }
    }
}
