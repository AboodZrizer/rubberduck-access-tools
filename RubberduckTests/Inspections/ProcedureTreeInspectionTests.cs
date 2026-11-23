using System;
using System.Linq;
using NUnit.Framework;
using Rubberduck.CodeAnalysis.Inspections;
using Rubberduck.CodeAnalysis.Inspections.Concrete;
using Rubberduck.CodeAnalysis.Settings;
using Rubberduck.Parsing.VBA;

namespace RubberduckTests.Inspections
{
    [TestFixture]
    [NonParallelizable]
    [Category("Inspections")]
    [Category("AccessInspections")]
    public class ProcedureTreeInspectionTests : InspectionTestsBase
    {
        private Func<RubberduckParserState, IInspection> _create;
        protected override IInspection InspectionUnderTest(RubberduckParserState state) => _create(state);

        [TearDown]
        public void RestoreOptions() => InspectionOptions.Current = new InspectionOptions();

        private int Count(Func<RubberduckParserState, IInspection> create, string body, string before = "")
        {
            InspectionOptions.Current = InspectionOptions.Current ?? new InspectionOptions();
            _create = create;
            return InspectionResultsForStandardModule(before + "Public Sub Test(ByVal p As String)\r\n" + body + "\r\nEnd Sub\r\n").Count();
        }

        [TestCase("CurrentDb.Execute \"DELETE FROM T\"", 1)]
        [TestCase("CurrentDb().Execute \"DELETE FROM T\"", 1)]
        [TestCase("CurrentDb.Execute \"DELETE FROM T\", dbFailOnError", 0)]
        [TestCase("CurrentDb.Execute \"DELETE FROM T\", dbSeeChanges + dbFailOnError", 0)]
        [TestCase("CurrentDb.Execute \"DELETE FROM T\", dbSeeChanges", 1)]
        [TestCase("CurrentDb.Execute \"DELETE FROM T\", 128", 0)]
        [TestCase("CurrentDb.Execute Query:=\"DELETE FROM T\", Options:=dbFailOnError", 0)]
        [TestCase("CurrentDb.Execute \"DELETE FROM T\", opts", 0)]
        [TestCase("Dim db As DAO.Database\r\nSet db = CurrentDb\r\ndb.Execute p", 1)]
        [TestCase("Dim qdf As QueryDef\r\nqdf.Execute", 1)]
        [TestCase("Dim qdf As QueryDef\r\nqdf.Execute dbFailOnError", 0)]
        [TestCase("Dim cn As ADODB.Connection\r\ncn.Execute p", 0)]
        [TestCase("Dim db As DAO.Database\r\nWith db\r\n.Execute p\r\nEnd With", 1)]
        public void ExecuteWithoutFailOnError(string body, int expected) =>
            Assert.AreEqual(expected, Count(state => new ExecuteWithoutFailOnErrorInspection(state), body));

        [TestCase("CurrentDb.Execute p", 0)]
        [TestCase("CurrentDb.Execute p\r\nCurrentDb.Execute p\r\nDebug.Print CurrentDb.Name", 2)]
        [TestCase("Dim i As Long\r\nFor i = 1 To 3\r\nCurrentDb.Execute p\r\nNext", 1)]
        [TestCase("Dim db As DAO.Database\r\nSet db = CurrentDb\r\ndb.Execute p\r\ndb.Execute p", 0)]
        public void RepeatedCurrentDb(string body, int expected) =>
            Assert.AreEqual(expected, Count(state => new RepeatedCurrentDbInspection(state), body));

        [TestCase("Debug.Print DLookup(\"a\", \"b\")", 0)]
        [TestCase("Dim i As Long\r\nFor i = 1 To DCount(\"*\", \"T\")\r\nDebug.Print i\r\nNext", 0)]
        [TestCase("Dim i As Long\r\nFor i = 1 To 3\r\nDebug.Print DLookup(\"a\", \"b\")\r\nNext", 1)]
        [TestCase("Do While DCount(\"*\", \"T\") > 0\r\nDebug.Print 1\r\nLoop", 1)]
        public void DomainAggregateInLoop(string body, int expected) =>
            Assert.AreEqual(expected, Count(state => new DomainAggregateInLoopInspection(state), body));

        [TestCase("Do Until rs.EOF\r\nDebug.Print rs!Name\r\nLoop", 1)]
        [TestCase("Do Until rs.EOF\r\nDebug.Print rs!Name\r\nrs.MoveNext\r\nLoop", 0)]
        [TestCase("While Not rs.EOF\r\nDebug.Print rs!Name\r\nWend", 1)]
        [TestCase("Do Until rs.EOF\r\nUseAndMove rs\r\nLoop", 0)]
        [TestCase("Do Until rs.EOF\r\nIf rs!A = 1 Then Exit Do\r\nLoop", 0)]
        [TestCase("With rs\r\nDo Until .EOF\r\nDebug.Print !Name\r\n.MoveNext\r\nLoop\r\nEnd With", 0)]
        [TestCase("Do While p = \"\"\r\nDebug.Print 1\r\nLoop", 0)]
        public void RecordsetLoopWithoutMoveNext(string body, int expected) =>
            Assert.AreEqual(expected, Count(state => new RecordsetLoopWithoutMoveNextInspection(state), body));

        [TestCase(2, 1)]
        [TestCase(4, 0)]
        public void Complexity(int limit, int expected)
        {
            InspectionOptions.Current = new InspectionOptions { MaxComplexity = limit };
            Assert.AreEqual(expected, Count(state => new ProcedureTooComplexInspection(state), "If p = \"\" Then\r\nDebug.Print 1\r\nElseIf p = \"a\" Then\r\nDebug.Print 2\r\nEnd If\r\nDo While p = \"\"\r\nLoop"));
        }

        [TestCase(3, 1)]
        [TestCase(5, 0)]
        public void Length(int limit, int expected)
        {
            InspectionOptions.Current = new InspectionOptions { MaxProcedureLines = limit };
            Assert.AreEqual(expected, Count(state => new ProcedureTooLongInspection(state), "Debug.Print 1\r\nDebug.Print 2\r\nDebug.Print 3"));
        }

        [TestCase(1, 1)]
        [TestCase(2, 0)]
        public void Nesting(int limit, int expected)
        {
            InspectionOptions.Current = new InspectionOptions { MaxNesting = limit };
            Assert.AreEqual(expected, Count(state => new NestingTooDeepInspection(state), "If p = \"\" Then\r\nDo While p = \"a\"\r\nDebug.Print 1\r\nLoop\r\nEnd If"));
        }

        [TestCase("CurrentDb.Execute \"DELETE FROM T WHERE N='\" & p & \"'\"", 1)]
        [TestCase("CurrentDb.Execute \"DELETE FROM T WHERE N=\" & CLng(p)", 0)]
        [TestCase("Dim id As Long\r\nCurrentDb.Execute \"DELETE FROM T WHERE N=\" & id", 0)]
        [TestCase("Dim s As String\r\ns = \"SELECT * FROM T WHERE N='\" & p & \"'\"\r\nCurrentDb.OpenRecordset s", 1)]
        [TestCase("Dim s As String\r\ns = \"SELECT * FROM T\"\r\ns = s & \" ORDER BY A\"\r\nCurrentDb.OpenRecordset s", 0)]
        [TestCase("Debug.Print \"DELETE \" & p", 0)]
        public void SqlConcatenation(string body, int expected) =>
            Assert.AreEqual(expected, Count(state => new SqlConcatenationInspection(state), body));

        [TestCase("Dim rs As DAO.Recordset\r\nSet rs = CurrentDb.OpenRecordset(\"T\")\r\nDebug.Print rs!A", 1)]
        [TestCase("Dim rs As DAO.Recordset\r\nSet rs = CurrentDb.OpenRecordset(\"T\")\r\nrs.Close", 0)]
        [TestCase("Dim rs As DAO.Recordset\r\nSet rs = CurrentDb.OpenRecordset(\"T\")\r\nUseIt rs", 0)]
        [TestCase("Dim rs As DAO.Recordset\r\nSet rs = CurrentDb.OpenRecordset(\"T\")\r\nIf Not rs Is Nothing Then Debug.Print rs!A\r\nSet rs = Nothing", 1)]
        [TestCase("Set mRs = CurrentDb.OpenRecordset(\"T\")", 0)]
        public void RecordsetNotClosed(string body, int expected) =>
            Assert.AreEqual(expected, Count(state => new RecordsetNotClosedInspection(state), body));

        [Test]
        public void NamingRules()
        {
            InspectionOptions.Current = new InspectionOptions();
            InspectionOptions.Current.NamingRules.Add(new NamingRule { Kind = "Variable", TypeName = "String", Prefix = "str" });
            Assert.AreEqual(1, Count(state => new NamingConventionInspection(state), "Dim name As String\r\nDim strOk As String\r\nDim n As Long"));
        }

        [Test]
        public void ProceduresUsedByHostObjectsAreNotUnused()
        {
            _create = state => new ProcedureNotUsedInspection(state);
            const string code = "Public Function FromMacro()\r\nEnd Function\r\n";
            Assert.AreEqual(1, InspectionResultsForStandardModule(code).Count());
            _create = state =>
            {
                HostReferencedProcedures.Set(state.DeclarationFinder.AllUserDeclarations.First().ProjectId, HostReferencedProcedures.NamesIn("OnClick =\"=FromMacro()\""));
                return new ProcedureNotUsedInspection(state);
            };
            Assert.AreEqual(0, InspectionResultsForStandardModule(code).Count());
        }
    }
}
