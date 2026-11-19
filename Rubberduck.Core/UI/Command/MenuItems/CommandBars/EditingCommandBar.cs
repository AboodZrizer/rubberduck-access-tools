using System;
using System.Collections.Generic;
using System.Threading;
using Rubberduck.Parsing.UIContext;
using Rubberduck.Parsing.VBA;
using Rubberduck.VBEditor.SafeComWrappers;

namespace Rubberduck.UI.Command.MenuItems.CommandBars
{
    /// <summary>
    /// "Rubberduck Editing" toolbar.
    /// Group 1: Indent / Outdent; group 2: Comment Block / Uncomment Block. These Rubberduck buttons run the VBE's own
    /// commands (see <see cref="VbeBuiltInEditCommand"/>) and show the VBE's own icons.
    /// Group 3: Rubberduck Smart Indenter (current procedure, current module, add '@NoIndent).
    /// Enabled state is re-evaluated on parser state and code pane selection changes.
    /// </summary>
    public sealed class EditingCommandBar : AppCommandBarBase, IDisposable
    {
        public const string ToolbarName = "Rubberduck Editing";

        private readonly RubberduckParserState _state;
        private readonly ISelectionChangeService _selectionService;
        private CancellationTokenSource _evaluation;
        private bool _isDisposed;

        public EditingCommandBar(RubberduckParserState state, IEnumerable<ICommandMenuItem> items, ISelectionChangeService selectionService, IUiDispatcher uiDispatcher)
            : base(ToolbarName, CommandBarPosition.Top, items, uiDispatcher)
        {
            _state = state;
            _selectionService = selectionService;
            _state.StateChanged += OnStateOrSelectionChanged;
            _selectionService.SelectionChanged += OnStateOrSelectionChanged;
        }

        public override void Initialize()
        {
            base.Initialize();
            EvaluateCanExecute();
        }

        private void OnStateOrSelectionChanged(object sender, EventArgs e)
        {
            EvaluateCanExecute();
        }

        private async void EvaluateCanExecute()
        {
            if (_isDisposed)
            {
                return;
            }

            var source = new CancellationTokenSource();
            var previous = Interlocked.Exchange(ref _evaluation, source);
            try
            {
                previous?.Cancel();
            }
            catch (ObjectDisposedException)
            {
                // already finished
            }

            try
            {
                await EvaluateCanExecuteAsync(_state, source.Token);
            }
            catch (OperationCanceledException)
            {
                // superseded by a newer evaluation
            }
            catch (Exception exception)
            {
                Logger.Error(exception, $"Evaluating the {ToolbarName} toolbar state failed.");
            }
        }

        public void Dispose()
        {
            if (_isDisposed)
            {
                return;
            }
            _isDisposed = true;

            _state.StateChanged -= OnStateOrSelectionChanged;
            _selectionService.SelectionChanged -= OnStateOrSelectionChanged;
            Interlocked.Exchange(ref _evaluation, null)?.Cancel();

            RemoveCommandBar();
        }
    }

    /// <summary>
    /// VBE built-in command bar control ids (= face ids) of the VBE's editing commands, as read from the VBE's own "Edit"
    /// toolbar (VBA 7.1, Office 2024 x64). Ids are language independent.
    /// </summary>
    public static class VbeControlIds
    {
        public const int Indent = 15;
        public const int Outdent = 14;
        public const int CommentBlock = 192;
        public const int UncommentBlock = 2552;

        public static readonly IReadOnlyList<int> EditingCommands = new[] { Indent, Outdent, CommentBlock, UncommentBlock };
    }
}
