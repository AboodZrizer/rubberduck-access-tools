using System.Collections.Generic;
using System.Linq;
using System.Text.RegularExpressions;
using Antlr4.Runtime;
using Rubberduck.CodeAnalysis.Inspections.Abstract;
using Rubberduck.CodeAnalysis.Inspections.Attributes;
using Rubberduck.CodeAnalysis.Settings;
using Rubberduck.Parsing;
using Rubberduck.Parsing.Grammar;
using Rubberduck.Parsing.VBA;

namespace Rubberduck.CodeAnalysis.Inspections.Concrete
{
    /// <summary>
    /// Execute without dbFailOnError.
    /// </summary>
    /// <why>
    /// Without dbFailOnError, a DAO action query silently skips rows that fail (key violations, locks, conversions): no error is raised and the code continues as if everything was written.
    /// </why>
    /// <reference name="DAO" />
    /// <example hasResult="true">
    /// <module name="MyModule" type="Standard Module">
    /// <![CDATA[
    /// Public Sub DoSomething()
    ///     CurrentDb.Execute "DELETE FROM Orders"
    /// End Sub
    /// ]]>
    /// </module>
    /// </example>
    /// <example hasResult="false">
    /// <module name="MyModule" type="Standard Module">
    /// <![CDATA[
    /// Public Sub DoSomething()
    ///     CurrentDb.Execute "DELETE FROM Orders", dbFailOnError
    /// End Sub
    /// ]]>
    /// </module>
    /// </example>
    [RequiredLibrary("DAO")]
    internal sealed class ExecuteWithoutFailOnErrorInspection : ProcedureTreeInspectionBase
    {
        public ExecuteWithoutFailOnErrorInspection(IDeclarationFinderProvider declarationFinderProvider)
            : base(declarationFinderProvider)
        {}

        private static readonly string[] DaoTypes = { "Database", "DAO.Database", "QueryDef", "DAO.QueryDef" };

        protected override IEnumerable<ParserRuleContext> FindIn(VBAParser.ModuleBodyElementContext procedure) =>
            MemberCalls(procedure)
                .Where(call => Same(call.Name, "Execute") && IsDao(procedure, call.Receiver) && !FailsOnError(call))
                .Select(call => call.Context);

        private static bool IsDao(VBAParser.ModuleBodyElementContext procedure, string receiver)
        {
            if (Regex.IsMatch(receiver, @"^(Application\.)?(CurrentDb|CodeDb)(\(\))?$|^DBEngine(\(0\)|\.Workspaces\(0\))(\(0\)|\.Databases\(0\))$", RegexOptions.IgnoreCase)
                || Regex.IsMatch(receiver, @"\.QueryDefs\(", RegexOptions.IgnoreCase))
            {
                return true;
            }
            var type = Regex.IsMatch(receiver, @"^\w+$") ? LocalTypeOf(procedure, receiver) : null;
            return type != null && DaoTypes.Any(dao => Same(dao, type));
        }

        private static bool FailsOnError(MemberCall call)
        {
            // Only literal and db... constant options can be judged; options held in a variable are not reported.
            return call.Arguments.Select(argument => Regex.Replace(argument.GetText(), @"^\s*Options\s*:=\s*", string.Empty, RegexOptions.IgnoreCase).Trim())
                .Any(text => Regex.IsMatch(text, "dbFailOnError", RegexOptions.IgnoreCase)
                             || int.TryParse(text, out var options) && (options & 128) != 0
                             || call.Arguments.Count > 1 && Regex.IsMatch(text, @"^(?!db)[A-Za-z_]\w*$") && text == call.Arguments.Last().GetText().Trim());
        }
    }

    /// <summary>
    /// Repeated calls to CurrentDb.
    /// </summary>
    /// <why>
    /// Every call of CurrentDb creates a new Database object and refreshes its collections. Calling it several times in a procedure, or in a loop, is slow, and RecordsAffected or an open transaction of one object is not visible through the next. Use a variable.
    /// </why>
    /// <hostApp name="MSACCESS.EXE" />
    /// <example hasResult="true">
    /// <module name="MyModule" type="Standard Module">
    /// <![CDATA[
    /// Public Sub DoSomething()
    ///     CurrentDb.Execute sql1, dbFailOnError
    ///     CurrentDb.Execute sql2, dbFailOnError
    /// End Sub
    /// ]]>
    /// </module>
    /// </example>
    /// <example hasResult="false">
    /// <module name="MyModule" type="Standard Module">
    /// <![CDATA[
    /// Public Sub DoSomething()
    ///     Dim db As DAO.Database
    ///     Set db = CurrentDb
    ///     db.Execute sql1, dbFailOnError
    ///     db.Execute sql2, dbFailOnError
    /// End Sub
    /// ]]>
    /// </module>
    /// </example>
    [RequiredHost("MSACCESS.EXE")]
    internal sealed class RepeatedCurrentDbInspection : ProcedureTreeInspectionBase
    {
        public RepeatedCurrentDbInspection(IDeclarationFinderProvider declarationFinderProvider)
            : base(declarationFinderProvider)
        {}

        protected override IEnumerable<ParserRuleContext> FindIn(VBAParser.ModuleBodyElementContext procedure)
        {
            var calls = procedure.GetDescendents<VBAParser.SimpleNameExprContext>()
                .Where(name => Same(name.GetText(), "CurrentDb"))
                .Cast<ParserRuleContext>()
                .Concat(MemberCalls(procedure).Where(call => Same(call.Name, "CurrentDb") && Same(call.Receiver, "Application")).Select(call => call.Context))
                .OrderBy(call => call.Start.TokenIndex)
                .ToList();
            return calls.Where((call, index) => index > 0 || IsRepeated(call));
        }
    }

    /// <summary>
    /// Domain function in a loop.
    /// </summary>
    /// <why>
    /// DLookup, DCount, DSum and the other domain functions run a query each time they are called. In a loop this means one query per iteration; a joined recordset or a single aggregate query does the same work once.
    /// </why>
    /// <hostApp name="MSACCESS.EXE" />
    /// <example hasResult="true">
    /// <module name="MyModule" type="Standard Module">
    /// <![CDATA[
    /// Public Sub DoSomething()
    ///     Do Until rs.EOF
    ///         Debug.Print DLookup("Name", "Customers", "ID=" & rs!ID)
    ///         rs.MoveNext
    ///     Loop
    /// End Sub
    /// ]]>
    /// </module>
    /// </example>
    /// <example hasResult="false">
    /// <module name="MyModule" type="Standard Module">
    /// <![CDATA[
    /// Public Sub DoSomething()
    ///     Debug.Print DLookup("Name", "Customers", "ID=1")
    /// End Sub
    /// ]]>
    /// </module>
    /// </example>
    [RequiredHost("MSACCESS.EXE")]
    internal sealed class DomainAggregateInLoopInspection : ProcedureTreeInspectionBase
    {
        public DomainAggregateInLoopInspection(IDeclarationFinderProvider declarationFinderProvider)
            : base(declarationFinderProvider)
        {}

        private static readonly Regex Domain = new Regex("^D(Lookup|Count|Sum|Avg|Min|Max|First|Last|StDevP?|VarP?)$", RegexOptions.IgnoreCase | RegexOptions.Compiled);

        protected override IEnumerable<ParserRuleContext> FindIn(VBAParser.ModuleBodyElementContext procedure) =>
            procedure.GetDescendents<VBAParser.SimpleNameExprContext>()
                .Where(name => Domain.IsMatch(name.GetText()) && IsRepeated(name));
    }

    /// <summary>
    /// Recordset loop without MoveNext.
    /// </summary>
    /// <why>
    /// A loop that runs until the end of a recordset but never moves to another record never ends.
    /// </why>
    /// <example hasResult="true">
    /// <module name="MyModule" type="Standard Module">
    /// <![CDATA[
    /// Public Sub DoSomething()
    ///     Do Until rs.EOF
    ///         Debug.Print rs!Name
    ///     Loop
    /// End Sub
    /// ]]>
    /// </module>
    /// </example>
    /// <example hasResult="false">
    /// <module name="MyModule" type="Standard Module">
    /// <![CDATA[
    /// Public Sub DoSomething()
    ///     Do Until rs.EOF
    ///         Debug.Print rs!Name
    ///         rs.MoveNext
    ///     Loop
    /// End Sub
    /// ]]>
    /// </module>
    /// </example>
    internal sealed class RecordsetLoopWithoutMoveNextInspection : ProcedureTreeInspectionBase
    {
        public RecordsetLoopWithoutMoveNextInspection(IDeclarationFinderProvider declarationFinderProvider)
            : base(declarationFinderProvider)
        {}

        private static readonly Regex Condition = new Regex(@"(\w*)\s*\.\s*(EOF|BOF)\b", RegexOptions.IgnoreCase | RegexOptions.Compiled);

        protected override IEnumerable<ParserRuleContext> FindIn(VBAParser.ModuleBodyElementContext procedure) =>
            procedure.GetDescendents<VBAParser.DoLoopStmtContext>().Where(loop => loop.expression() != null).Select(loop => (Loop: (ParserRuleContext)loop, Test: (ParserRuleContext)loop.expression(), Body: loop.block()))
                .Concat(procedure.GetDescendents<VBAParser.WhileWendStmtContext>().Select(loop => (Loop: (ParserRuleContext)loop, Test: (ParserRuleContext)loop.expression(), Body: loop.block())))
                .Where(loop => NeverMoves(loop.Test.GetText(), loop.Body?.GetText() ?? string.Empty))
                .Select(loop => loop.Test);

        private static bool NeverMoves(string test, string body)
        {
            var match = Condition.Match(test);
            if (!match.Success)
            {
                return false;
            }
            var name = match.Groups[1].Value;
            var recordset = name.Length == 0 ? string.Empty : @"\b" + Regex.Escape(name);
            if (Regex.IsMatch(body, recordset + @"\s*\.\s*(Move|Find|Seek|Close|Requery|NextRecordset|GetRows|AbsolutePosition|Bookmark|PercentPosition)", RegexOptions.IgnoreCase))
            {
                return false;
            }
            if (Regex.IsMatch(body, @"\bExit\s+(Do|Sub|Function|Property)\b|\bGoTo\b", RegexOptions.IgnoreCase))
            {
                return false; // leaves the loop in some other way
            }
            // Passed to another procedure, which may move it; or moved through an enclosing With block.
            return name.Length == 0 || !Regex.IsMatch(body, recordset + @"\b\s*(?![\s.!(\w])", RegexOptions.IgnoreCase) && !Regex.IsMatch(body, @"(^|\s)\.\s*Move", RegexOptions.IgnoreCase);
        }
    }

    /// <summary>
    /// Procedure is too complex.
    /// </summary>
    /// <why>
    /// A procedure with many decision points is hard to understand and to test. The limit is set in the inspection options.
    /// </why>
    /// <example hasResult="true">
    /// <module name="MyModule" type="Standard Module">
    /// <![CDATA[
    /// Public Sub DoSomething()
    ///     ' more decision points than the configured limit
    /// End Sub
    /// ]]>
    /// </module>
    /// </example>
    /// <example hasResult="false">
    /// <module name="MyModule" type="Standard Module">
    /// <![CDATA[
    /// Public Sub DoSomething()
    ///     ' few decision points
    /// End Sub
    /// ]]>
    /// </module>
    /// </example>
    internal sealed class ProcedureTooComplexInspection : ProcedureTreeInspectionBase
    {
        public ProcedureTooComplexInspection(IDeclarationFinderProvider declarationFinderProvider)
            : base(declarationFinderProvider)
        {}

        protected override IEnumerable<ParserRuleContext> FindIn(VBAParser.ModuleBodyElementContext procedure)
        {
            if (Complexity(procedure) > InspectionOptions.Current.MaxComplexity)
            {
                yield return NameOf(procedure);
            }
        }

        internal static int Complexity(ParserRuleContext procedure) =>
            1 + procedure.GetDescendents<ParserRuleContext>().Count(node => node is VBAParser.IfStmtContext || node is VBAParser.ElseIfBlockContext
                || node is VBAParser.SingleLineIfStmtContext || node is VBAParser.ForEachStmtContext || node is VBAParser.ForNextStmtContext
                || node is VBAParser.CaseClauseContext || node is VBAParser.DoLoopStmtContext || node is VBAParser.WhileWendStmtContext);

        protected override object ResultArgument(ParserRuleContext context) =>
            $"'{context.GetText()}' has a cyclomatic complexity of {Complexity(Procedure(context))} (limit {InspectionOptions.Current.MaxComplexity}).";
    }

    /// <summary>
    /// Procedure is too long.
    /// </summary>
    /// <why>
    /// A long procedure usually does several things and is hard to understand and to test. The limit is set in the inspection options.
    /// </why>
    /// <example hasResult="true">
    /// <module name="MyModule" type="Standard Module">
    /// <![CDATA[
    /// Public Sub DoSomething()
    ///     ' more lines than the configured limit
    /// End Sub
    /// ]]>
    /// </module>
    /// </example>
    /// <example hasResult="false">
    /// <module name="MyModule" type="Standard Module">
    /// <![CDATA[
    /// Public Sub DoSomething()
    ///     ' few lines
    /// End Sub
    /// ]]>
    /// </module>
    /// </example>
    internal sealed class ProcedureTooLongInspection : ProcedureTreeInspectionBase
    {
        public ProcedureTooLongInspection(IDeclarationFinderProvider declarationFinderProvider)
            : base(declarationFinderProvider)
        {}

        protected override IEnumerable<ParserRuleContext> FindIn(VBAParser.ModuleBodyElementContext procedure)
        {
            if (Lines(procedure) > InspectionOptions.Current.MaxProcedureLines)
            {
                yield return NameOf(procedure);
            }
        }

        internal static int Lines(ParserRuleContext procedure) => procedure.Stop.Line - procedure.Start.Line + 1;

        protected override object ResultArgument(ParserRuleContext context) =>
            $"'{context.GetText()}' has {Lines(Procedure(context))} lines (limit {InspectionOptions.Current.MaxProcedureLines}).";
    }

    /// <summary>
    /// Nesting is too deep.
    /// </summary>
    /// <why>
    /// Deeply nested blocks are hard to follow. Guard clauses and extracted procedures keep the code flat. The limit is set in the inspection options.
    /// </why>
    /// <example hasResult="true">
    /// <module name="MyModule" type="Standard Module">
    /// <![CDATA[
    /// Public Sub DoSomething()
    ///     ' blocks nested deeper than the configured limit
    /// End Sub
    /// ]]>
    /// </module>
    /// </example>
    /// <example hasResult="false">
    /// <module name="MyModule" type="Standard Module">
    /// <![CDATA[
    /// Public Sub DoSomething()
    ///     ' flat code
    /// End Sub
    /// ]]>
    /// </module>
    /// </example>
    internal sealed class NestingTooDeepInspection : ProcedureTreeInspectionBase
    {
        public NestingTooDeepInspection(IDeclarationFinderProvider declarationFinderProvider)
            : base(declarationFinderProvider)
        {}

        protected override IEnumerable<ParserRuleContext> FindIn(VBAParser.ModuleBodyElementContext procedure)
        {
            if (Nesting(procedure) > InspectionOptions.Current.MaxNesting)
            {
                yield return NameOf(procedure);
            }
        }

        internal static int Nesting(ParserRuleContext procedure)
        {
            int Depth(ParserRuleContext node) => node.children == null ? 0 : node.children.OfType<ParserRuleContext>().Select(Depth).DefaultIfEmpty(0).Max()
                + (node is VBAParser.IfStmtContext || node is VBAParser.ForEachStmtContext || node is VBAParser.ForNextStmtContext || node is VBAParser.SelectCaseStmtContext
                   || node is VBAParser.DoLoopStmtContext || node is VBAParser.WhileWendStmtContext || node is VBAParser.WithStmtContext ? 1 : 0);
            return Depth(procedure);
        }

        protected override object ResultArgument(ParserRuleContext context) =>
            $"'{context.GetText()}' nests blocks {Nesting(Procedure(context))} levels deep (limit {InspectionOptions.Current.MaxNesting}).";
    }

    /// <summary>
    /// SQL built from text and values.
    /// </summary>
    /// <why>
    /// A value concatenated into SQL text breaks the statement when it contains a quote, depends on regional formats, and lets a user inject SQL. Use query parameters. This is a heuristic: numeric variables, conversions and constants are considered safe.
    /// </why>
    /// <example hasResult="true">
    /// <module name="MyModule" type="Standard Module">
    /// <![CDATA[
    /// Public Sub DoSomething()
    ///     CurrentDb.Execute "DELETE FROM T WHERE Name='" & txtName & "'", dbFailOnError
    /// End Sub
    /// ]]>
    /// </module>
    /// </example>
    /// <example hasResult="false">
    /// <module name="MyModule" type="Standard Module">
    /// <![CDATA[
    /// Public Sub DoSomething()
    ///     qdf.Parameters("pName") = txtName
    ///     qdf.Execute dbFailOnError
    /// End Sub
    /// ]]>
    /// </module>
    /// </example>
    internal sealed class SqlConcatenationInspection : ProcedureTreeInspectionBase
    {
        public SqlConcatenationInspection(IDeclarationFinderProvider declarationFinderProvider)
            : base(declarationFinderProvider)
        {}

        private static readonly Regex Sink = new Regex("^(Execute|OpenRecordset|RunSQL|CreateQueryDef)$", RegexOptions.IgnoreCase | RegexOptions.Compiled);
        private static readonly Regex Sql = new Regex(@"""\s*(SELECT|INSERT|UPDATE|DELETE|EXEC|TRANSFORM|PARAMETERS)\b", RegexOptions.IgnoreCase | RegexOptions.Compiled);
        private static readonly Regex SafeCall = new Regex(@"^(CLng|CInt|CDbl|CSng|CCur|CDec|CByte|CBool|CLngLng|Val|Int|Fix|Abs|Len|Format\$?|Replace\$?|BuildCriteria|Chr\$?|DateSerial|Year|Month|Day|Now|Date)\s*\(", RegexOptions.IgnoreCase | RegexOptions.Compiled);
        private static readonly Regex SafeType = new Regex("^(Byte|Integer|Long|LongLong|LongPtr|Single|Double|Currency|Boolean|Date)$", RegexOptions.IgnoreCase | RegexOptions.Compiled);

        protected override IEnumerable<ParserRuleContext> FindIn(VBAParser.ModuleBodyElementContext procedure)
        {
            var expressions = MemberCalls(procedure).Where(call => Sink.IsMatch(call.Name) && call.Arguments.Count > 0)
                .Select(call => call.Arguments[Regex.IsMatch(call.Name, "CreateQueryDef", RegexOptions.IgnoreCase) && call.Arguments.Count > 1 ? 1 : 0])
                .Select(argument => (ParserRuleContext)argument)
                .Concat(procedure.GetDescendents<VBAParser.LetStmtContext>()
                    .Where(assignment => Regex.IsMatch(assignment.lExpression().GetText(), @"\.(SQL|CommandText)$", RegexOptions.IgnoreCase))
                    .Select(assignment => (ParserRuleContext)assignment.expression()))
                .ToList();
            var names = new HashSet<string>(expressions.Select(expression => expression.GetText().Trim()).Where(text => Regex.IsMatch(text, @"^\w+$")), System.StringComparer.OrdinalIgnoreCase);
            expressions.AddRange(procedure.GetDescendents<VBAParser.LetStmtContext>()
                .Where(assignment => names.Contains(assignment.lExpression().GetText().Trim()))
                .Select(assignment => (ParserRuleContext)assignment.expression()));

            return expressions.Where(expression => Sql.IsMatch(expression.GetText()) || names.Count > 0 && names.Any(name => expression.GetText().TrimStart().StartsWith(name, System.StringComparison.OrdinalIgnoreCase)))
                .SelectMany(Operands)
                .Where(operand => !IsSafe(procedure, names, operand.GetText().Trim()))
                .Distinct();
        }

        private static IEnumerable<ParserRuleContext> Operands(ParserRuleContext expression)
        {
            var root = expression as VBAParser.ConcatOpContext ?? expression.GetDescendents<VBAParser.ConcatOpContext>().FirstOrDefault();
            return root == null ? Enumerable.Empty<ParserRuleContext>() : Split(root);
        }

        private static IEnumerable<ParserRuleContext> Split(ParserRuleContext node) =>
            node is VBAParser.ConcatOpContext concat ? concat.expression().SelectMany(Split) : new[] { node };

        private static bool IsSafe(VBAParser.ModuleBodyElementContext procedure, HashSet<string> sqlVariables, string text)
        {
            if (text.StartsWith("\"") || text.StartsWith("vb") || SafeCall.IsMatch(text) || Regex.IsMatch(text, @"^[\d.#&-]") || sqlVariables.Contains(text))
            {
                return true;
            }
            if (!Regex.IsMatch(text, @"^\w+$"))
            {
                return false;
            }
            var type = LocalTypeOf(procedure, text);
            return type != null && SafeType.IsMatch(type) || Regex.IsMatch(procedure.GetText(), @"\bConst\s+" + Regex.Escape(text) + @"\b", RegexOptions.IgnoreCase);
        }
    }

    /// <summary>
    /// Recordset is not closed.
    /// </summary>
    /// <why>
    /// A recordset opened in a procedure should be closed there: it holds locks and resources, and code that relies on it being released when it goes out of scope is hard to follow. This is a heuristic: recordsets returned or passed to other procedures are not reported.
    /// </why>
    /// <example hasResult="true">
    /// <module name="MyModule" type="Standard Module">
    /// <![CDATA[
    /// Public Sub DoSomething()
    ///     Dim rs As DAO.Recordset
    ///     Set rs = CurrentDb.OpenRecordset("T")
    ///     Debug.Print rs!Name
    /// End Sub
    /// ]]>
    /// </module>
    /// </example>
    /// <example hasResult="false">
    /// <module name="MyModule" type="Standard Module">
    /// <![CDATA[
    /// Public Sub DoSomething()
    ///     Dim rs As DAO.Recordset
    ///     Set rs = CurrentDb.OpenRecordset("T")
    ///     Debug.Print rs!Name
    ///     rs.Close
    /// End Sub
    /// ]]>
    /// </module>
    /// </example>
    internal sealed class RecordsetNotClosedInspection : ProcedureTreeInspectionBase
    {
        public RecordsetNotClosedInspection(IDeclarationFinderProvider declarationFinderProvider)
            : base(declarationFinderProvider)
        {}

        protected override IEnumerable<ParserRuleContext> FindIn(VBAParser.ModuleBodyElementContext procedure)
        {
            var text = procedure.GetText();
            return procedure.GetDescendents<VBAParser.SetStmtContext>()
                .Where(assignment => Regex.IsMatch(assignment.expression().GetText(), @"\.OpenRecordset\b", RegexOptions.IgnoreCase))
                .Where(assignment => IsLeaked(procedure, text, assignment.lExpression().GetText().Trim()))
                .Select(assignment => (ParserRuleContext)assignment.lExpression());
        }

        private static bool IsLeaked(VBAParser.ModuleBodyElementContext procedure, string text, string name)
        {
            if (!Regex.IsMatch(name, @"^\w+$") || !Regex.IsMatch(text, @"\b(Dim|Static)\b[^\r\n]*\b" + name + @"\b", RegexOptions.IgnoreCase))
            {
                return false; // a field or the function result
            }
            if (Regex.IsMatch(text, @"\b" + name + @"\.Close\b", RegexOptions.IgnoreCase)
                || Regex.IsMatch(text, @"\bWith\s+" + name + @"\b[\s\S]*?\s\.Close\b", RegexOptions.IgnoreCase))
            {
                return false;
            }
            // Any other bare use: passed on, returned or stored somewhere else.
            return !procedure.GetDescendents<VBAParser.SimpleNameExprContext>()
                .Where(use => Same(use.GetText(), name))
                .Any(use => !(use.Parent is VBAParser.MemberAccessExprContext || use.Parent is VBAParser.DictionaryAccessExprContext || use.Parent is VBAParser.IndexExprContext
                              || use.Parent is VBAParser.SetStmtContext
                              || use.GetAncestor<VBAParser.RelationalOpContext>() is VBAParser.RelationalOpContext relation && Regex.IsMatch(relation.GetText(), @"\bNothing$", RegexOptions.IgnoreCase)));
        }
    }
}
