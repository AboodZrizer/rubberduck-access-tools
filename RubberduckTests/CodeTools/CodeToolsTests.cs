using System;
using System.Collections.Generic;
using System.Linq;
using NUnit.Framework;
using Rubberduck.CodeTools;

namespace RubberduckTests.CodeTools
{
    [TestFixture]
    [Category("CodeTools")]
    public class CodeToolsTests
    {
        private static string[] L(string code) => VbaCode.Split(code);
        private const string Code = "Option Explicit\n\nPublic Function F(ByVal a As Long, _\n    Optional b As String = \"x,(y\") As Long\n    Dim i As Long\n    If a = 1 Then\n        F = 2 ' comment\n    Else\n        Call G(a, _\n            b)\n    End If\nEnd Function\nPrivate Property Let P(ByVal v As Long)\nEnd Property\n";

        [Test]
        public void FindsProceduresWithContinuedDeclarations()
        {
            var found = VbaCode.Procedures(L(Code));
            CollectionAssert.AreEqual(new[] { "F", "P" }, found.Select(p => p.Name));
            Assert.AreEqual("Function", found[0].Kind);
            Assert.AreEqual("Property", found[1].Kind);
            Assert.AreEqual(4, found[0].BodyStart);
            Assert.AreEqual(11, found[0].Last);
            Assert.AreEqual("Long", found[0].ReturnType);
            Assert.AreEqual(2, Headers.SplitParameters(found[0].Parameters).Count());
        }

        [Test]
        public void LineNumbersSkipDeclarationsElseAndContinuationsAndCanBeRemoved()
        {
            var lines = L(Code);
            var f = VbaCode.Procedures(lines)[0];
            var numbered = LineNumbering.Add(lines, f);
            Assert.AreEqual("    Dim i As Long", numbered[4]);
            Assert.AreEqual("10  If a = 1 Then", numbered[5]);
            Assert.AreEqual("20      F = 2 ' comment", numbered[6]);
            Assert.AreEqual("    Else", numbered[7]);
            Assert.AreEqual("30      Call G(a, _", numbered[8]);
            Assert.AreEqual("            b)", numbered[9]);
            Assert.AreEqual("End Function", numbered[11]);
            CollectionAssert.AreEqual(lines, LineNumbering.Remove(numbered, VbaCode.Procedures(numbered)[0]));
        }

        [Test]
        public void LineNumbersThatAreJumpTargetsAreKept()
        {
            var lines = L("Sub S()\n    GoTo 10\n10  Beep\n20  Beep\nEnd Sub");
            var removed = LineNumbering.Remove(lines, VbaCode.Procedures(lines)[0]);
            Assert.AreEqual("10  Beep", removed[2]);
            Assert.AreEqual("    Beep", removed[3]);
        }

        [Test]
        public void ErrorHandlerIsInsertedOnceAndRemovedExactly()
        {
            var lines = L(Code);
            var with = ErrorHandlers.Insert(lines, VbaCode.Procedures(lines)[0], "Mod1");
            Assert.AreEqual("    On Error GoTo ErrHandler", with[4]);
            Assert.That(with.Any(line => line.Trim() == "Exit Function"));
            Assert.That(with.Any(line => line.Contains("Mod1.F")));
            var again = VbaCode.Procedures(with)[0];
            Assert.AreSame(with, ErrorHandlers.Insert(with, again, "Mod1"));
            CollectionAssert.AreEqual(lines, ErrorHandlers.Remove(with, again, "Mod1"));
            CollectionAssert.AreEqual(lines, ErrorHandlers.Remove(lines, VbaCode.Procedures(lines)[0], "Mod1"));
        }

        [Test]
        public void HeaderListsParametersAndReturnType()
        {
            var header = Headers.For(VbaCode.Procedures(L(Code))[0], "Mod1", "me", new DateTime(2026, 1, 2));
            StringAssert.Contains("Procedure : F", header);
            StringAssert.Contains("Parameter : a", header);
            StringAssert.Contains("Parameter : b", header);
            StringAssert.Contains("Returns   : Long", header);
            StringAssert.Contains("2026-01-02", header);
        }

        [Test]
        public void SnippetsHaveParametersAndACursor()
        {
            const string snippet = "For ${i:n} = 1 To ${count}\n    $CURSOR$\nNext ${i}";
            CollectionAssert.AreEqual(new[] { ("i", "n"), ("count", "") }, Snippets.Parameters(snippet));
            var (lines, line, column) = Snippets.Expand(snippet, new Dictionary<string, string> { ["i"] = "k", ["count"] = "9" }, "  ");
            CollectionAssert.AreEqual(new[] { "  For k = 1 To 9", "      ", "  Next k" }, lines);
            Assert.AreEqual((1, 6), (line, column));
        }

        [Test]
        public void FuzzyMatchPrefersBetterMatches()
        {
            var names = new[] { "GetCustomerName", "CustomerGet", "Gcn", "Unrelated" };
            CollectionAssert.AreEqual(new[] { "Gcn", "GetCustomerName" }, names.Where(n => FuzzyMatch.Score("gcn", n) > 0).OrderByDescending(n => FuzzyMatch.Score("gcn", n)));
            Assert.That(FuzzyMatch.Score("Customer", "CustomerGet"), Is.GreaterThan(FuzzyMatch.Score("Customer", "GetCustomerName")));
            Assert.AreEqual(0, FuzzyMatch.Score("xyz", "abc"));
        }

        [Test]
        public void HistoryGoesBackAndForwardAndDropsTheAbandonedBranch()
        {
            var history = new NavigationHistory<int>((a, b) => Math.Abs(a - b) < 5);
            foreach (var place in new[] { 1, 3, 50, 100 }) history.Visit(place);
            Assert.AreEqual(50, history.Back());
            Assert.AreEqual(3, history.Back());
            Assert.IsFalse(history.CanGoBack);
            Assert.AreEqual(50, history.Forward());
            history.Visit(200);
            Assert.IsFalse(history.CanGoForward);
            Assert.AreEqual(50, history.Back());
        }

        [Test]
        public void CyclesAreFound()
        {
            var edges = new Dictionary<string, IReadOnlyCollection<string>> { ["a"] = new[] { "b" }, ["b"] = new[] { "c" }, ["c"] = new[] { "a" }, ["d"] = new[] { "a" } };
            var cycles = Cycles.Find(edges);
            Assert.AreEqual(1, cycles.Count);
            CollectionAssert.AreEquivalent(new[] { "a", "b", "c" }, cycles[0]);
        }

        private static DbSchema Schema() => new DbSchema
        {
            Tables = { new DbTable { Name = "Order Details", Fields = { new DbField { Name = "ID", Type = 4, PrimaryKey = true, AutoNumber = true }, new DbField { Name = "Unit Price", Type = 5 } } } },
            Queries = { ["qry"] = "SELECT 1" }
        };

        [TestCase("SELECT * FROM [Order Details]", 0)]
        [TestCase("SELECT * FROM Orders", 1)]
        [TestCase("SELECT d.ID, d.Nope FROM [Order Details] AS d INNER JOIN qry ON qry.x = d.ID", 1)]
        [TestCase("UPDATE [Order Details] SET [Order Details].[Unit Price] = 1", 0)]
        [TestCase("SELECT * FROM (SELECT * FROM X)", 0)]
        [TestCase("SELECT 'FROM Nowhere' FROM qry", 0)]
        public void SqlNamesAreChecked(string sql, int problems) => Assert.AreEqual(problems, SqlNames.Problems(sql, Schema()).Count);

        [Test]
        public void GeneratedCodeHasMembersAndParameters()
        {
            var table = Schema().Tables[0];
            StringAssert.Contains("Property Get Unit_Price() As Variant", SchemaCode.Class(table));
            StringAssert.DoesNotContain("rs.Fields(\"ID\").Value = mID", SchemaCode.Class(table));
            var crud = SchemaCode.Crud(table);
            StringAssert.Contains("PARAMETERS pKey Long; DELETE FROM [Order Details] WHERE [ID] = pKey", crud);
            StringAssert.Contains("dbFailOnError", crud);
            var all = new DbTable { Name = "T" };
            foreach (var type in new[] { 1, 2, 3, 4, 5, 6, 7, 8, 9, 10, 11, 12, 15, 16, 20, 101 })
            {
                all.Fields.Add(new DbField { Name = type == 8 ? "Date" : type == 10 ? "اسم" : "F" + type, Type = type, PrimaryKey = type == 4 });
            }
            all.Fields.Add(new DbField { Name = "Total", Type = 5, Calculated = true });
            var fields = all.Fields.SelectMany(f => SchemaCode.Matches(f).Take(1).Select(m => (f, m))).ToList();
            var search = SchemaCode.Search(all, fields);
            StringAssert.Contains("[Date] < p_toDate_", search);
            StringAssert.Contains("Property Let Date_(ByVal newValue As Variant)", SchemaCode.Class(all));
            StringAssert.DoesNotContain("Let Total", SchemaCode.Class(all));
            StringAssert.DoesNotContain("F101", SchemaCode.Class(all));
            Assert.IsFalse(fields.Any(f => new[] { 9, 11, 15, 101 }.Contains(f.f.Type)));
            foreach (var code in new[] { SchemaCode.Class(table), crud, SchemaCode.Class(all), SchemaCode.Crud(all), search, TestDatabaseModule.Code })
            {
                using (var state = RubberduckTests.Mocks.MockParser.CreateAndParse(RubberduckTests.Mocks.MockVbeBuilder.BuildFromSingleStandardModule(code, out _).Object))
                {
                    Assert.AreEqual(Rubberduck.Parsing.VBA.ParserState.Ready, state.Status, code);
                }
            }
            StringAssert.Contains("Status_New_2 = 3", SchemaCode.Enum("Status", new[] { (1, "New"), (3, "New 2") }));
        }

        [Test]
        public void ObjectTextIsNormalized()
        {
            var text = "Version =21\r\nChecksum =123\r\nBegin Form\r\n    PrtDevMode = Begin\r\n        0x00\r\n    End\r\n    Caption =\"x\"\r\nEnd";
            Assert.AreEqual("Version =21\r\nBegin Form\r\n    Caption =\"x\"\r\nEnd", AccessObjectText.Normalize(text));
            Assert.AreEqual("a/b:c", AccessObjectText.ObjectName(AccessObjectText.FileName("a/b:c")));
            Assert.AreEqual("ODBC;PWD=***;UID=x", AccessObjectText.RedactConnect("ODBC;PWD=secret;UID=x"));
        }

        [Test]
        public void ControlIsRenamedInCodeButNotInStringsOrWhereHidden()
        {
            var code = L("Private Sub cmdOk_Click()\n    Me.cmdOk.Enabled = False ' cmdOk\n    MsgBox \"cmdOk\"\n    cmdOk.Caption = Me!cmdOk.Tag\n    Me.Controls(\"cmdOk\").SetFocus\n    Other.cmdOk = 1\n    cmdOkay = 2\nEnd Sub\nSub T()\n    Dim cmdOk As String\n    cmdOk = \"\"\nEnd Sub");
            var renamed = ControlRename.InCode(code, "cmdOk", "btnSave");
            CollectionAssert.AreEqual(L("Private Sub btnSave_Click()\n    Me.btnSave.Enabled = False ' cmdOk\n    MsgBox \"cmdOk\"\n    btnSave.Caption = Me!btnSave.Tag\n    Me.Controls(\"btnSave\").SetFocus\n    Other.cmdOk = 1\n    cmdOkay = 2\nEnd Sub\nSub T()\n    Dim cmdOk As String\n    cmdOk = \"\"\nEnd Sub"), renamed);
            Assert.AreEqual("=[btnSave]*[cmdOkay]", ControlRename.InExpression("=[cmdOk]*[cmdOkay]", "cmdOk", "btnSave"));
        }

        [Test]
        public void ReportsAreWellFormed()
        {
            var report = new TestReport();
            report.Entries.Add(new TestReport.Entry { Module = "M", Test = "A", Outcome = "Succeeded", Milliseconds = 1500 });
            report.Entries.Add(new TestReport.Entry { Module = "M", Test = "B", Outcome = "Failed", Message = "<1> & \"2\"" });
            var xml = System.Xml.Linq.XDocument.Parse(report.JUnit());
            Assert.AreEqual("1", xml.Root.Element("testsuite").Attribute("failures").Value);
            Assert.AreEqual("<1> & \"2\"", xml.Descendants("failure").Single().Attribute("message").Value);
            StringAssert.Contains("&lt;1&gt;", report.Html());
            Assert.AreEqual(2, report.LogLines().Count());
        }

        [Test]
        public void SqlToVbaQuotesAndSplits()
        {
            Assert.AreEqual("Dim s As String\r\ns = \"SELECT \"\"a\"\"\" & vbCrLf & _\r\n    \"FROM T WHERE ID = \" & Me.txtId & \";\"",
                SqlVba.ToVba("SELECT \"a\"\r\nFROM T WHERE ID = {Me.txtId};", "s", SqlVbaStyle.String, ""));
        }

        [TestCase("SELECT 1")]
        [TestCase("SELECT [a b], \"x\"\r\nFROM T\r\nWHERE d > #2026-01-01# AND n = 'it''s' AND id = {Nz(Me.txtId, 0)}")]
        public void SqlSurvivesTheRoundTrip(string sql)
        {
            foreach (SqlVbaStyle style in Enum.GetValues(typeof(SqlVbaStyle)))
            {
                Assert.AreEqual(sql, SqlVba.FromVba(SqlVba.ToVba(sql, "strSql", style)));
            }
        }

        [Test]
        public void LongSqlStaysWithinVbaLimits()
        {
            var sql = string.Join("\r\n", System.Linq.Enumerable.Range(1, 60).Select(i => "SELECT " + string.Join(", ", System.Linq.Enumerable.Range(1, 40).Select(n => "Field" + n))));
            var code = SqlVba.ToVba(sql);
            Assert.AreEqual(sql, SqlVba.FromVba(code));
            var run = 0;
            foreach (var line in VbaCode.Split(code))
            {
                Assert.Less(line.Length, 1000);
                run = line.EndsWith(" _") ? run + 1 : 0;
                Assert.LessOrEqual(run, 24);
            }
        }

        [Test]
        public void QueryParametersAreFound()
        {
            var parameters = SqlVba.Parameters("PARAMETERS pId Long, [p Name] Text (50);\r\nSELECT * FROM T WHERE a = pId AND b = Forms!frmA!txtB AND c = '[Forms]![no]![no]'");
            CollectionAssert.AreEqual(new[] { "pId", "p Name", "Forms!frmA!txtB" }, parameters.Select(p => p.Name));
            StringAssert.Contains("qdf.Parameters(\"Forms!frmA!txtB\").Value = Forms!frmA!txtB", SqlVba.ToVba("DELETE FROM T WHERE b = Forms!frmA!txtB", "s", SqlVbaStyle.DaoParameters));
        }

        [Test]
        public void SqlFormatLeavesTextAlone()
        {
            Assert.AreEqual("SELECT 'x from y' \r\nFROM T\r\nWHERE a = 1\r\nORDER BY b", SqlVba.Format("SELECT 'x from y'  FROM T   WHERE a = 1 ORDER BY b").Replace("' \r\n", "'\r\n").Replace("'\r\n", "' \r\n"));
        }

        [Test]
        public void EveryListedTemplateWordIsReplaced()
        {
            var lines = L("Private Property Get X() As Long\r\nEnd Property");
            var procedure = VbaCode.Procedures(lines)[0];
            var header = Headers.For(procedure, "M", "me", new DateTime(2026, 1, 2), string.Join("|", TemplateWords.Header.Select(w => w.Text)) + "|${date:dd.MM.yy}", "P");
            StringAssert.DoesNotContain("${", header);
            StringAssert.EndsWith("02.01.26", header);
            StringAssert.Contains("Property Get|Private|M|P", header);
            var template = string.Join("\r\n", TemplateWords.ErrorHandler.Select(w => w.Text == "${body}" ? w.Text : "' " + w.Text));
            Assert.IsNull(TemplateWords.ErrorHandlerProblem(template));
            StringAssert.DoesNotContain("${", VbaCode.Join(ErrorHandlers.Insert(lines, procedure, "M", template, "P")));
            CollectionAssert.AreEqual(new[] { "${nope}" }, TemplateWords.Unknown("${user} ${nope}", TemplateWords.Header));
        }

        [Test]
        public void ControlNamesWithoutSections()
        {
            var text = "Begin Form\r\n    Begin\r\n        Begin TextBox\r\n            FontSize =9\r\n        End\r\n        Begin Section\r\n            Name =\"Detail\"\r\n            Begin\r\n                Begin TextBox\r\n                    Name =\"txtB\"\r\n                    Begin\r\n                        Begin Label\r\n                            Name =\"lblA\"\r\n                        End\r\n                    End\r\n                End\r\n            End\r\n        End\r\n    End\r\nEnd\r\nCodeBehindForm\r\n";
            CollectionAssert.AreEqual(new[] { "lblA", "txtB" }, AccessObjectText.ControlNames(text));
        }
    }
}
