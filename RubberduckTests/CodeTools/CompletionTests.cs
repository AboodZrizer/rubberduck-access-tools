using System.Collections.Generic;
using System.Linq;
using NUnit.Framework;
using Rubberduck.CodeTools;

namespace RubberduckTests.CodeTools
{
    [TestFixture, Category("CodeTools")]
    public class CompletionTests
    {
        [TestCase("If a Then", "End If")]
        [TestCase("  if a then ' why", "End If")]
        [TestCase("10 If a Then", "End If")]
        [TestCase("If a Then b", null)]
        [TestCase("ElseIf a Then", null)]
        [TestCase("For i = 1 To 3", "Next")]
        [TestCase("For Each x In y", "Next")]
        [TestCase("Do", "Loop")]
        [TestCase("Do While a", "Loop")]
        [TestCase("Do: Loop", null)]
        [TestCase("While a", "Wend")]
        [TestCase("With a", "End With")]
        [TestCase("Select Case a", "End Select")]
        [TestCase("x = \"If a Then\"", null)]
        [TestCase("' If a Then", null)]
        [TestCase("Domain = 1", null)]
        public void ClosesOpenBlocks(string line, string expected)
        {
            Assert.AreEqual(expected, BlockRules.Closer(new[] { "Sub A()", line, "End Sub" }, 1));
        }

        [Test]
        public void ClosedBlocksAreLeftAlone()
        {
            Assert.IsNull(BlockRules.Closer(new[] { "Sub A()", "If a Then", "x = 1", "End If", "End Sub", "Sub B()", "If b Then", "End Sub" }, 1));
            Assert.AreEqual("End If", BlockRules.Closer(new[] { "Sub A()", "If a Then", "If b Then", "End If", "End Sub" }, 1));
            Assert.AreEqual("End If", BlockRules.Closer(new[] { "Sub A()", "If a _", "  And b Then", "End Sub" }, 2));
            Assert.IsNull(BlockRules.Closer(new[] { "Sub A()", "For i = 1 To 2", "For j = 1 To 2", "Next j, i", "End Sub" }, 1));
            Assert.AreEqual("End Type", BlockRules.Closer(new[] { "Private Type T", "Sub A()", "End Sub" }, 0));
        }

        [Test]
        public void CommentsContinue()
        {
            Assert.AreEqual(("    ' one", "    ' two"), CommentRules.Continue(null, "    ' one two", 10));
            Assert.AreEqual(("' two", "' "), CommentRules.Continue("' one", "' two", 5));
            Assert.IsNull(CommentRules.Continue("x = 1", "' one", 5));
            Assert.AreEqual(("", (string)null), CommentRules.Continue("' one", "' ", 2));
            Assert.IsNull(CommentRules.Continue(null, "'@Folder(\"a b\")", 10));
            Assert.IsNull(CommentRules.Continue(null, "x = 1 ' a b", 9));
        }

        [Test]
        public void SnippetFieldsFollowTheText()
        {
            var expansion = SnippetExpansion.Create("$SHORTCUT:fi$\r\nFor ${i:i} = ${a:1} To ${b:10}\r\n    $CURSOR$\r\nNext ${i}", new Dictionary<string, string>(), "  ");
            Assert.AreEqual("  For i = 1 To 10|      |  Next i", string.Join("|", expansion.Lines));
            CollectionAssert.AreEqual(new[] { "i", "a", "b", "i", null }, expansion.Fields.Select(f => f.Name));
            CollectionAssert.AreEqual(new[] { 2 }, expansion.Commit(expansion.Fields[0], "  For row = 1 To 10"));
            Assert.AreEqual("  Next row", expansion.Lines[2]);
            Assert.AreEqual(12, expansion.Fields[1].Column);
            CollectionAssert.IsEmpty(expansion.Commit(expansion.Fields[1], "  For row = first To 10"));
            Assert.AreEqual(21, expansion.Fields[2].Column);
            Assert.IsNull(expansion.Commit(expansion.Fields[2], "  Something else"));
            Assert.AreEqual("fi", Snippets.Shortcut("$SHORTCUT:fi$\r\nx"));
        }

        [Test]
        public void StandardSnippetsExpand()
        {
            foreach (var snippet in Snippets.Standard.Values)
            {
                StringAssert.DoesNotContain("$", string.Concat(SnippetExpansion.Create(snippet, new Dictionary<string, string>(), "").Lines));
            }
        }

        private static string Find(string code)
        {
            var lines = VbaCode.Split(code);
            var line = System.Array.FindIndex(lines, l => l.Contains("|"));
            var column = lines[line].IndexOf('|');
            lines[line] = lines[line].Remove(column, 1);
            var request = NameRequest.Find(lines, line, column);
            return request == null ? null : $"{request.Kind}({string.Join(",", request.Sources)}) {request.Fragment}";
        }

        [TestCase("x = DLookup(\"Na|\")", null)]
        [TestCase("x = DLookup(\"Na|\", \"tblA\")", "Fields(tblA) Na")]
        [TestCase("x = DLookup(\"Name\", \"tb|\")", "Tables() tb")]
        [TestCase("x = Nz(DCount(\"*\", \"tblA\", \"a = 1 And b|\"), 0)", "Fields(tblA) b")]
        [TestCase("x = DCount(\"*\", \"tblA\", \"a = 'b|\")", null)]
        [TestCase("DoCmd.OpenForm \"fr|\"", "Forms() fr")]
        [TestCase("DoCmd.OpenReport \"|\"", "Reports() ")]
        [TestCase("DoCmd.Close acForm, \"f|\"", "Forms() f")]
        [TestCase("Set rs = CurrentDb.OpenRecordset(\"t|\")", "Tables() t")]
        [TestCase("Set rs = CurrentDb.OpenRecordset(\"SELECT * FROM t|\")", "Tables() t")]
        [TestCase("s = \"SELECT a| FROM tblA\"", "Fields(tblA) a")]
        [TestCase("s = \"SELECT x.| FROM tblA AS x INNER JOIN tblB b ON x.i = b.i\"", "Fields(tblA) ")]
        [TestCase("s = \"SELECT * FROM tblA WHERE b|\"", "Fields(tblA) b")]
        [TestCase("s = \"SELECT * \" & _\r\n  \"FROM tblA \" & _\r\n  \"WHERE [b|\"", "Fields(tblA) [b")]
        [TestCase("s = \"SELECT * FROM tblA, tblB WHERE b|\"", "Fields(tblA,tblB) b")]
        [TestCase("s = \"UPDATE tblA SET b|\"", "Fields(tblA) b")]
        [TestCase("s = \"Hello wor|\"", null)]
        [TestCase("x = Me!tx|", "FormControls(Me) tx")]
        [TestCase("x = Forms!f|", "Forms() f")]
        [TestCase("x = Forms!frmA!t|", "FormControls(frmA) t")]
        [TestCase("x = Me(\"t|\")", "FormControls(Me) t")]
        [TestCase("Set rs = Me.RecordsetClone\r\nx = rs!f|", "Fields(Me) f")]
        [TestCase("Set rs = db.OpenRecordset(\"tblA\")\r\nx = rs!f|", "Fields(tblA) f")]
        [TestCase("Set rs = db.OpenRecordset(\"tblA\")\r\nx = rs.Fields(\"f|\")", "Fields(tblA) f")]
        [TestCase("Set rs = db.OpenRecordset(\"tblA\")\r\nWith rs\r\nx = !f|", "Fields(tblA) f")]
        [TestCase("s = \"SELECT a \"\r\ns = s & \"FROM tblA\"\r\nSet rs = db.OpenRecordset(s)\r\nx = rs!f|", "Fields(SELECT a FROM tblA) f")]
        [TestCase("rs.Open \"tblA\", cn\r\nx = rs!f|", "Fields(tblA) f")]
        [TestCase("x = unknown!f|", null)]
        [TestCase("' rs!f|", null)]
        [TestCase("x = a|", null)]
        public void NamesThatFit(string code, string expected)
        {
            Assert.AreEqual(expected, Find(code));
        }

        [Test]
        public void BracketsWhereNeeded()
        {
            Assert.AreEqual("[my field]", new NameRequest { Fragment = "m", Brackets = true }.Text("my field"));
            Assert.AreEqual("[a]", new NameRequest { Fragment = "[", Brackets = true }.Text("a"));
            Assert.AreEqual("my form", new NameRequest { Fragment = "m" }.Text("my form"));
        }

        [Test]
        public void RecordSourceOverSeveralLines()
        {
            Assert.AreEqual("SELECT \"a\" FROM T", AccessObjectText.RecordSource("Begin Form\r\n    RecordSource =\"SELECT \"\"a\"\" \"\r\n        \"FROM T\"\r\n    Caption =\"x\"\r\n"));
            Assert.AreEqual("", AccessObjectText.RecordSource("Begin Form\r\n    Caption =\"x\"\r\n"));
        }
    }
}
