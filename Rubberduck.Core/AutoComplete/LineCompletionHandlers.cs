using System.Linq;
using Rubberduck.CodeTools;
using Rubberduck.Settings;
using Rubberduck.VBEditor;
using Rubberduck.VBEditor.Events;
using Rubberduck.VBEditor.SafeComWrappers.Abstract;
using Rubberduck.VBEditor.SourceCodeHandling;

namespace Rubberduck.AutoComplete
{
    /// <summary>Enter at the end of a line that opens a block adds the line that closes it.</summary>
    public class BlockCompletionHandler : AutoCompleteHandlerBase
    {
        public BlockCompletionHandler(ICodePaneHandler pane) : base(pane) { }

        public override bool Handle(AutoCompleteEventArgs e, AutoCompleteSettings settings, out CodeString result)
        {
            result = null;
            if (e.Character != '\r' || e.IsControlKeyDown || !settings.Completion.Blocks)
            {
                return false;
            }
            var caret = Caret(e.Module);
            var lines = ActiveModuleEditor.Read(e.Module);
            if (caret.StartLine > lines.Length)
            {
                return false;
            }
            var line = lines[caret.StartLine - 1];
            if (caret.StartColumn <= line.TrimEnd().Length)
            {
                return false; // splitting a line
            }
            var closer = BlockRules.Closer(lines, caret.StartLine - 1);
            if (closer == null)
            {
                return false;
            }
            // The block's indent is that of the first line of a continued statement.
            var first = caret.StartLine - 1;
            while (first > 0 && VbaCode.IsContinued(lines[first - 1]))
            {
                first--;
            }
            var indent = new string(' ', closer[0] == '#' ? 0 : lines[first].Length - lines[first].TrimStart().Length);
            e.Module.InsertLines(caret.StartLine + 1, indent + "    \r\n" + indent + closer);
            CodePaneHandler.SetSelection(e.Module, new Selection(caret.StartLine + 1, indent.Length + 5));
            return true;
        }

        internal static Selection Caret(ICodeModule module)
        {
            using (var pane = module.CodePane)
            {
                return pane.Selection;
            }
        }
    }

    /// <summary>Enter inside a comment continues it on the next line.</summary>
    public class CommentContinuationHandler : AutoCompleteHandlerBase
    {
        public CommentContinuationHandler(ICodePaneHandler pane) : base(pane) { }

        public override bool Handle(AutoCompleteEventArgs e, AutoCompleteSettings settings, out CodeString result)
        {
            result = null;
            if (e.Character != '\r' || e.IsControlKeyDown || !settings.Completion.Comments)
            {
                return false;
            }
            var caret = BlockCompletionHandler.Caret(e.Module);
            if (caret.StartColumn != caret.EndColumn || caret.StartLine > e.Module.CountOfLines)
            {
                return false;
            }
            var line = e.Module.GetLines(caret.StartLine, 1);
            var previous = caret.StartLine > 1 ? e.Module.GetLines(caret.StartLine - 1, 1) : null;
            if (!(CommentRules.Continue(previous, line, caret.StartColumn - 1) is var continued) || continued == null)
            {
                return false;
            }
            e.Module.ReplaceLine(caret.StartLine, continued.Value.Line);
            if (continued.Value.Next == null)
            {
                CodePaneHandler.SetSelection(e.Module, new Selection(caret.StartLine, continued.Value.Line.Length + 1));
                return true;
            }
            var next = continued.Value.Next;
            e.Module.InsertLines(caret.StartLine + 1, next);
            var text = next.Length - next.TrimStart().Length + 1;
            while (text < next.Length && next[text] == ' ')
            {
                text++;
            }
            CodePaneHandler.SetSelection(e.Module, new Selection(caret.StartLine + 1, text + 1));
            return true;
        }
    }
}
