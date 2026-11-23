using System;
using System.Collections.Generic;
using System.Linq;
using System.Text.RegularExpressions;
using Antlr4.Runtime;
using Antlr4.Runtime.Misc;
using Rubberduck.Parsing;
using Rubberduck.Parsing.Grammar;
using Rubberduck.Parsing.VBA;

namespace Rubberduck.CodeAnalysis.Inspections.Abstract
{
    /// <summary>
    /// Base of the inspections that look at one procedure at a time, using only its parse tree.
    /// </summary>
    internal abstract class ProcedureTreeInspectionBase : ParseTreeInspectionBase<ParserRuleContext>
    {
        protected ProcedureTreeInspectionBase(IDeclarationFinderProvider declarationFinderProvider)
            : base(declarationFinderProvider)
        {
            ContextListener = new ProcedureListener(FindIn);
        }

        protected override IInspectionListener<ParserRuleContext> ContextListener { get; }

        /// <summary>The contexts to report in one procedure.</summary>
        protected abstract IEnumerable<ParserRuleContext> FindIn(VBAParser.ModuleBodyElementContext procedure);

        protected override string ResultDescription(QualifiedContext<ParserRuleContext> context) =>
            string.Format(Resources.Inspections.InspectionResults.ResourceManager.GetString(Name) ?? Name, ResultArgument(context.Context));

        protected virtual object ResultArgument(ParserRuleContext context) => context.GetText();

        protected static VBAParser.ModuleBodyElementContext Procedure(ParserRuleContext context) =>
            context as VBAParser.ModuleBodyElementContext ?? context.GetAncestor<VBAParser.ModuleBodyElementContext>();

        /// <summary>The name of the procedure, which is what a finding about the whole procedure selects.</summary>
        protected static ParserRuleContext NameOf(VBAParser.ModuleBodyElementContext procedure) =>
            (ParserRuleContext)procedure.subStmt()?.subroutineName() ?? procedure.functionStmt()?.functionName()
            ?? procedure.propertyGetStmt()?.functionName() ?? procedure.propertyLetStmt()?.subroutineName()
            ?? (ParserRuleContext)procedure.propertySetStmt()?.subroutineName() ?? procedure;

        protected static VBAParser.BlockContext BodyOf(VBAParser.ModuleBodyElementContext procedure) =>
            procedure.subStmt()?.block() ?? procedure.functionStmt()?.block() ?? procedure.propertyGetStmt()?.block()
            ?? procedure.propertyLetStmt()?.block() ?? procedure.propertySetStmt()?.block();

        /// <summary>Whether the context runs once per iteration of a loop of its procedure.</summary>
        protected static bool IsRepeated(ParserRuleContext context)
        {
            for (var child = context; child.Parent is ParserRuleContext parent && !(child is VBAParser.ModuleBodyElementContext); child = parent)
            {
                var loops = parent is VBAParser.DoLoopStmtContext || parent is VBAParser.WhileWendStmtContext;
                var counted = parent is VBAParser.ForNextStmtContext || parent is VBAParser.ForEachStmtContext;
                if (loops || counted && child is VBAParser.UnterminatedBlockContext)
                {
                    return true;
                }
            }
            return false;
        }

        /// <summary>Name, receiver and arguments of every member call in the context, e.g. <c>db.Execute sql, dbFailOnError</c>.</summary>
        protected static IEnumerable<MemberCall> MemberCalls(ParserRuleContext context)
        {
            foreach (var member in context.GetDescendents<VBAParser.MemberAccessExprContext>())
            {
                yield return new MemberCall(member, member.unrestrictedIdentifier().GetText(), member.lExpression().GetText().Trim(), ArgumentsOf(member));
            }
            foreach (var member in context.GetDescendents<VBAParser.WithMemberAccessExprContext>())
            {
                var receiver = member.GetAncestor<VBAParser.WithStmtContext>()?.expression().GetText().Trim() ?? string.Empty;
                yield return new MemberCall(member, member.unrestrictedIdentifier().GetText(), receiver, ArgumentsOf(member));
            }
        }

        private static IReadOnlyList<VBAParser.ArgumentContext> ArgumentsOf(ParserRuleContext member)
        {
            VBAParser.ArgumentListContext list = null;
            switch (member.Parent)
            {
                case VBAParser.IndexExprContext index: list = index.argumentList(); break;
                case VBAParser.WhitespaceIndexExprContext index: list = index.argumentList(); break;
                case VBAParser.CallStmtContext call: list = call.argumentList(); break;
            }
            return list?.argument() ?? new VBAParser.ArgumentContext[0];
        }

        /// <summary>Type of a variable or parameter declared in the procedure, or null.</summary>
        protected static string LocalTypeOf(VBAParser.ModuleBodyElementContext procedure, string name)
        {
            var match = Regex.Match(procedure.GetText(), @"\b" + Regex.Escape(name) + @"\b(?:\([^)]*\))?\s+As\s+(?:New\s+)?([\w.]+)", RegexOptions.IgnoreCase);
            return match.Success ? match.Groups[1].Value : null;
        }

        protected static bool Same(string a, string b) => string.Equals(a, b, StringComparison.OrdinalIgnoreCase);

        internal sealed class MemberCall
        {
            public MemberCall(ParserRuleContext context, string name, string receiver, IReadOnlyList<VBAParser.ArgumentContext> arguments)
            {
                Context = context;
                Name = name;
                Receiver = receiver;
                Arguments = arguments;
            }

            public ParserRuleContext Context { get; }
            public string Name { get; }
            public string Receiver { get; }
            public IReadOnlyList<VBAParser.ArgumentContext> Arguments { get; }
        }

        private sealed class ProcedureListener : InspectionListenerBase<ParserRuleContext>
        {
            private readonly Func<VBAParser.ModuleBodyElementContext, IEnumerable<ParserRuleContext>> _find;

            public ProcedureListener(Func<VBAParser.ModuleBodyElementContext, IEnumerable<ParserRuleContext>> find)
            {
                _find = find;
            }

            public override void ExitModuleBodyElement([NotNull] VBAParser.ModuleBodyElementContext context)
            {
                foreach (var found in _find(context).ToList())
                {
                    SaveContext(found);
                }
            }
        }
    }
}
