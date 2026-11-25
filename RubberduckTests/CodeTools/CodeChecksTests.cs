using System;
using System.Collections.Generic;
using System.Linq;
using NUnit.Framework;
using Rubberduck.CodeTools;

namespace RubberduckTests.CodeTools
{
    [TestFixture, Category("CodeTools")]
    public class CodeChecksTests
    {
        private static string[] L(string code) => code.Split('|');

        [TestCase("Private Declare Function FindWindow Lib \"user32\" Alias \"FindWindowA\" (ByVal c As String, ByVal n As String) As Long",
            "Private Declare PtrSafe Function FindWindow Lib \"user32\" Alias \"FindWindowA\" (ByVal c As String, ByVal n As String) As LongPtr")]
        [TestCase("Declare Sub Sleep Lib \"kernel32\" (ByVal dwMilliseconds As Long)", "Declare PtrSafe Sub Sleep Lib \"kernel32\" (ByVal dwMilliseconds As Long)")]
        [TestCase("Declare Function ShowWindow Lib \"user32\" ( _|    ByVal hWnd As Long, ByVal height As Long) As Long", "Declare PtrSafe Function ShowWindow Lib \"user32\" ( _|    ByVal hWnd As LongPtr, ByVal height As Long) As Long")]
        [TestCase("#If VBA7 Then|Declare Sub A Lib \"x\" ()|#Else|Declare Sub A Lib \"x\" ()|#End If|Declare Sub B Lib \"x\" ()", "#If VBA7 Then|Declare PtrSafe Sub A Lib \"x\" ()|#Else|Declare Sub A Lib \"x\" ()|#End If|Declare PtrSafe Sub B Lib \"x\" ()")]
        [TestCase("Declare PtrSafe Sub A Lib \"x\" (ByVal hWnd As Long)", "Declare PtrSafe Sub A Lib \"x\" (ByVal hWnd As Long)")]
        public void ApiDeclarationsAreFixed(string code, string expected) => Assert.AreEqual(expected, string.Join("|", ApiDeclarations.Fix(L(code), new List<string>())));

        [Test]
        public void LateBindingIsConverted()
        {
            var notes = new List<string>();
            var code = LateBinding.Convert(L("Dim x As Excel.Application, d As Dictionary, t As TableDef ' As Excel.Application|Set x = New Excel.Application|Set d = New Dictionary|s = \"New Excel.Application\"|y = xlUp|Dim n As New Excel.Application"), notes);
            Assert.AreEqual("Dim x As Object, d As Object, t As TableDef ' As Excel.Application|Set x = CreateObject(\"Excel.Application\")|Set d = CreateObject(\"Scripting.Dictionary\")|s = \"New Excel.Application\"|y = xlUp|Dim n As New Excel.Application", string.Join("|", code));
            Assert.AreEqual(2, notes.Count);
        }

        [TestCase("Sub A()|x = 1|y = 2|z = 3|End Sub", "no error handling")]
        [TestCase("Sub A()|On Error GoTo H|x = 1|Exit Sub|H:|MsgBox Err.Description|End Sub", null)]
        [TestCase("Sub A()|On Error GoTo H|x = 1|H:|MsgBox Err.Description|End Sub", "runs into")]
        [TestCase("Sub A()|On Error GoTo H|x = 1|Exit Sub|H:|Resume Next|End Sub", "hides")]
        [TestCase("Sub A()|On Error Resume Next|x = 1|y = 2|z = 3|End Sub", "ignored")]
        [TestCase("Sub A()|On Error Resume Next|x = 1|If Err.Number <> 0 Then y = 1|End Sub", null)]
        [TestCase("Sub A()|On Error GoTo H|x = 1|End Sub", "does not exist")]
        public void ErrorHandlingIsChecked(string code, string expected)
        {
            var found = ErrorChecks.Find(L(code));
            Assert.AreEqual(expected == null ? 0 : 1, found.Count, string.Join(";", found));
            if (expected != null) StringAssert.Contains(expected, found[0].Text);
        }

        [TestCase("Sub A()|    Dim x As Long|    x = a + 1|    y = x * 2 ' x|End Sub", "Sub A()|    y = (a + 1) * 2 ' x|End Sub")]
        [TestCase("Sub A()|    Dim x As Range|    Set x = Sheet.Range(\"A1\")|    x.Value = 1|End Sub", "Sub A()|    Sheet.Range(\"A1\").Value = 1|End Sub")]
        [TestCase("Sub A()|    Dim x|    x = 1|    z = 2|    y = x|End Sub", null)]
        [TestCase("Sub A()|    Dim x|    x = 1|    y = x + x|End Sub", null)]
        [TestCase("Sub A()|    Dim x|    x = 1|    Do While x > 0|    Loop|End Sub", null)]
        public void VariableIsInlined(string code, string expected)
        {
            if (expected == null) Assert.Throws<InvalidOperationException>(() => InlineVariable.Apply(L(code), 1, "x"));
            else Assert.AreEqual(expected, string.Join("|", InlineVariable.Apply(L(code), 1, "x")));
        }

        [Test]
        public void ProbesComeAndGo()
        {
            var code = L("Option Explicit|Public Function F(ByVal a As Long, _|    b As Object, Optional c As String) As Long|    F = 1|End Function|Static Sub S()|End Sub|Property Get P()|End Property");
            var with = Probes.Insert(code, "M", true);
            Assert.AreEqual("    Dim rdProbe As New RubberduckProbe: rdProbe.Enter \"M.F\", a, c", with[3]);
            Assert.AreEqual(new[] { "M.F", "M.P Get" }, Probes.Names(with).ToArray());
            Assert.AreEqual(code, Probes.Remove(with));
            Assert.AreEqual(with, Probes.Insert(with, "M", true));
            var report = Probes.Report("M.F\t2\t3000\r\n", new[] { "M.F", "M.P Get" });
            StringAssert.Contains("1 of 2 procedures", report);
            StringAssert.Contains("M.P Get", report.Substring(report.IndexOf("Never")));
        }

        [Test]
        public void Differences()
        {
            Assert.AreEqual(new[] { null, "  c", "- d", "+ x", "  e" }, TextDiff.Lines(L("a|b|c|d|e"), L("a|b|c|x|e"), 1).ToArray());
            Assert.IsTrue(TextDiff.Lines(L("a"), L("a")).All(line => line == null));
        }

        [TestCase("DELETE FROM T", "no WHERE")]
        [TestCase("SELECT * FROM T", "all fields")]
        [TestCase("SELECT T.ID FROM T WHERE N LIKE \"*x\"", "LIKE")]
        [TestCase("SELECT T.ID FROM T, U", "Several sources")]
        [TestCase("SELECT T.ID FROM T INNER JOIN U ON T.ID = U.TID", "U.TID")]
        [TestCase("SELECT T.ID FROM T WHERE Year(D) = 2020", "function on a field")]
        [TestCase("SELECT T.ID FROM T WHERE T.ID = 1", null)]
        public void QueriesAreChecked(string sql, string expected)
        {
            var schema = new DbSchema { Tables = { new DbTable { Name = "T", Fields = { new DbField { Name = "ID" } }, Indexed = { "ID" } }, new DbTable { Name = "U", Fields = { new DbField { Name = "TID" } } } } };
            var problems = QueryChecks.Problems(sql, schema);
            Assert.AreEqual(expected == null ? 0 : 1, problems.Count, string.Join(";", problems));
            if (expected != null) StringAssert.Contains(expected, problems[0]);
        }

        [Test]
        public void SmallThings()
        {
            Assert.AreEqual(@"C:\x.accdb", QueryChecks.BackEnd(@";DATABASE=C:\x.accdb"));
            Assert.IsNull(QueryChecks.BackEnd("ODBC;DRIVER=x;DATABASE=y"));
            Assert.IsTrue(UnusedNames.Occurs("a b", new[] { "SELECT [A B] FROM x" }));
            Assert.IsFalse(UnusedNames.Occurs("ab", new[] { "abc" }));
            Assert.AreEqual(new[] { "  <y>", "" }, LineEdit.Apply(new[] { "  x", "" }, "<", ">", "x", "y"));
            Assert.AreEqual(NameKind.Annotations, NameRequest.Find(new[] { "'@Test" }, 0, 6).Kind);
            Assert.IsNull(NameRequest.Find(new[] { "' mail a@b" }, 0, 10));
        }
    }
}
