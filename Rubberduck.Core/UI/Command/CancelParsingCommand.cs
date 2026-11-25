using System.Runtime.InteropServices;
using Rubberduck.Parsing.VBA;
using Rubberduck.UI.Command.MenuItems;
using Rubberduck.UI.Command.MenuItems.ParentMenus;

namespace Rubberduck.UI.Command
{
    /// <summary>
    /// Rubberduck > Cancel Parsing: stops the parse run in progress. The parse coordinator already supports cancellation
    /// (<see cref="RubberduckParserState.OnParseCancellationRequested"/> cancels the run's token between parsing stages);
    /// this command makes it available to the user, e.g. when a large project is being parsed at an inconvenient moment.
    /// </summary>
    [ComVisible(false)]
    public class CancelParsingCommand : CommandBase
    {
        private readonly RubberduckParserState _state;

        public CancelParsingCommand(RubberduckParserState state)
        {
            _state = state;
            AddToCanExecuteEvaluation(IsParsing);
        }

        /// <summary>A parse run is in progress (between Started and ResolvingReferences).</summary>
        private bool IsParsing(object parameter) =>
            _state != null && _state.Status >= ParserState.Started && _state.Status < ParserState.Ready;

        protected override void OnExecute(object parameter)
        {
            _state.OnParseCancellationRequested(this);
        }
    }

    public class CancelParsingCommandMenuItem : CommandMenuItemBase
    {
        public CancelParsingCommandMenuItem(CancelParsingCommand command) : base(command)
        {
        }

        public override string Key => "RubberduckMenu_CancelParsing";
        public override bool BeginGroup => true;
        public override int DisplayOrder => (int)ParseMenuItemDisplayOrder.CancelParsing;
        public override bool EvaluateCanExecute(RubberduckParserState state) =>
            state != null && state.Status >= ParserState.Started && state.Status < ParserState.Ready;
    }
}
