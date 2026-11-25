using System.Linq;
using NUnit.Framework;
using Rubberduck.CodeTools;

namespace RubberduckTests.CodeTools
{
    [TestFixture, Category("CodeTools")]
    public class AppReferencesTests
    {
        private static DbSchema Schema() => new DbSchema
        {
            Tables =
            {
                new DbTable { Name = "Cities", Fields = { new DbField { Name = "ID", Type = 4 }, new DbField { Name = "Title", Type = 10 } } },
                new DbTable { Name = "Books", Fields = { new DbField { Name = "Title", Type = 10 }, new DbField { Name = "CityID", Type = 4 } } }
            },
            Queries = { ["qCities"] = "SELECT * FROM Cities", ["qOther"] = "SELECT ID AS Title FROM Cities" }
        };

        private static string Sure(AppTarget target, AppText text, string newName = "NEW")
        {
            var hits = AppReferences.Find(target, Schema(), new[] { text }).Where(hit => hit.Certain).ToList();
            return string.Join("\r\n", text.Apply(hits, newName));
        }

        private static readonly AppTarget Field = new AppTarget { Kind = AppKind.Field, Owner = "Cities", Name = "Title" };
        private static readonly AppTarget Table = new AppTarget { Kind = AppKind.Table, Name = "Cities" };

        [TestCase("SELECT Title FROM Cities", "SELECT NEW FROM Cities")]
        [TestCase("SELECT c.Title, b.Title FROM Cities AS c INNER JOIN Books b ON c.ID = b.CityID", "SELECT c.NEW, b.Title FROM Cities AS c INNER JOIN Books b ON c.ID = b.CityID")]
        [TestCase("SELECT Title FROM Cities, Books", "SELECT Title FROM Cities, Books")]
        [TestCase("SELECT [Title] FROM qCities WHERE [Title]='Title'", "SELECT [NEW] FROM qCities WHERE [NEW]='Title'")]
        [TestCase("SELECT Title FROM qOther", "SELECT Title FROM qOther")]
        [TestCase("SELECT Title FROM Books", "SELECT Title FROM Books")]
        [TestCase("INSERT INTO Cities (Title, ID) VALUES ('Title', 1)", "INSERT INTO Cities (NEW, ID) VALUES ('Title', 1)")]
        [TestCase("UPDATE Cities SET Title = 'x' WHERE Cities.Title Is Null", "UPDATE Cities SET NEW = 'x' WHERE Cities.NEW Is Null")]
        [TestCase("SELECT Forms!f!Title, Title FROM Cities ORDER BY Title", "SELECT Forms!f!Title, NEW FROM Cities ORDER BY NEW")]
        public void FieldInSql(string sql, string expected) => Assert.AreEqual(expected, Sure(Field, AppText.Query("q", sql)));

        [TestCase("SELECT Cities.Title FROM Cities", "SELECT [a b].Title FROM [a b]")]
        [TestCase("SELECT c.ID FROM Cities c, Books AS Cities", "SELECT c.ID FROM [a b] c, Books AS Cities")]
        [TestCase("SELECT Cities FROM Books", "SELECT Cities FROM Books")]
        [TestCase("SELECT DLookup(\"Title\",\"Cities\") FROM Books", "SELECT DLookup(\"Title\",\"a b\") FROM Books")]
        public void TableInSql(string sql, string expected) => Assert.AreEqual(expected, Sure(Table, AppText.Query("q", sql), "a b"));

        [Test]
        public void TableInCode()
        {
            var code = new[]
            {
                "Sub A()", "    Dim Cities ' Cities", "    Set rs = db.OpenRecordset(\"Cities\")", "    s = \"SELECT * \" & _", "        \"FROM Cities WHERE x=\" & Cities", "    MsgBox \"from Cities\"",
                "    x = DLookup(\"Title\", \"Cities\")", "    DoCmd.OpenTable \"Cities\"", "    db.TableDefs!Cities.Name = 1", "End Sub"
            };
            var changed = Sure(Table, AppText.Module("m", code)).Replace("\r\n", "|");
            Assert.AreEqual("Sub A()|    Dim Cities ' Cities|    Set rs = db.OpenRecordset(\"NEW\")|    s = \"SELECT * \" & _|        \"FROM NEW WHERE x=\" & Cities|    MsgBox \"from Cities\"|"
                + "    x = DLookup(\"Title\", \"NEW\")|    DoCmd.OpenTable \"NEW\"|    db.TableDefs!NEW.Name = 1|End Sub", changed);
        }

        [Test]
        public void FieldInCode()
        {
            var code = new[]
            {
                "Sub A()", "    Dim rs, Title", "    Set rs = db.OpenRecordset(\"SELECT ID, Title FROM Cities\")", "    x = rs!Title & rs(\"Title\") & rs.Fields(\"Title\") & Title", "    y = other!Title", "End Sub",
                "Sub B()", "    s = \"SELECT Title \"", "    s = s & \"FROM Cities \"", "    s = s & \"WHERE Title='\" & Title & \"'\"", "    MsgBox \"Title = \" & s", "End Sub"
            };
            var text = AppText.Module("m", code);
            var changed = Sure(Field, text).Replace("\r\n", "|");
            StringAssert.Contains("\"SELECT ID, NEW FROM Cities\"", changed);
            StringAssert.Contains("rs!NEW & rs(\"NEW\") & rs.Fields(\"NEW\") & Title|    y = other!Title", changed);
            StringAssert.Contains("\"SELECT NEW \"|    s = s & \"FROM Cities \"|    s = s & \"WHERE NEW='\" & Title & \"'\"|    MsgBox \"Title = \"", changed);
            Assert.IsTrue(AppReferences.Find(Field, Schema(), new[] { text }).Any(hit => !hit.Certain && hit.Before.Contains("other!Title")));
        }

        private const string Form = "Version =20\r\nBegin Form\r\n    RecordSource =\"SELECT Cities.ID, Cities.Title FROM Cities WHERE Title=\\\"x\\\\y\\\" AND\"\r\n        \" Cities.Title<>'' ;\\015\\012\"\r\n    Begin\r\n        Begin TextBox\r\n            Name =\"txt\"\r\n            ControlSource =\"Title\"\r\n            OnClick =\"mac.sub\"\r\n        End\r\n"
            + "        Begin TextBox\r\n            Name =\"calc\"\r\n            ControlSource =\"=[Title] & [txt] & Forms!F!txt\"\r\n        End\r\n        Begin ComboBox\r\n            Name =\"cbo\"\r\n            RowSource =\"Cities\"\r\n        End\r\n    End\r\nEnd\r\nCodeBehindForm\r\nAttribute VB_Name = \"Form_F\"\r\nSub txt_Click()\r\n    Me!Title = txt & Forms!F!txt\r\nEnd Sub";

        [Test]
        public void Designs()
        {
            var changed = Sure(Field, AppText.Design(AppTextKind.Form, "F", Form), "Town name");
            StringAssert.Contains("WHERE [Town name]=\\\"x\\\\y\\\"", changed.Replace("\"\r\n        \"", ""));
            StringAssert.Contains("ControlSource =\"Town name\"", changed);
            StringAssert.Contains("=[Town name] & [txt]", changed);
            StringAssert.Contains("Me![Town name] = txt", changed);
            StringAssert.Contains("\\015\\012\"", changed);

            changed = Sure(Table, AppText.Design(AppTextKind.Form, "F", Form));
            StringAssert.Contains("RowSource =\"NEW\"", changed);
            StringAssert.Contains("SELECT NEW.ID, NEW.Title FROM NEW", changed.Replace("\"\r\n        \"", ""));

            changed = Sure(new AppTarget { Kind = AppKind.Control, Owner = "F", Name = "txt" }, AppText.Design(AppTextKind.Form, "F", Form), "box");
            StringAssert.Contains("Name =\"box\"", changed);
            StringAssert.Contains("[Title] & [box] & Forms!F!box", changed);
            StringAssert.Contains("Sub box_Click()\r\n    Me!Title = box & Forms!F!box", changed);

            StringAssert.Contains("OnClick =\"NEW.sub\"", Sure(new AppTarget { Kind = AppKind.Macro, Name = "mac" }, AppText.Design(AppTextKind.Form, "F", Form)));
            changed = Sure(new AppTarget { Kind = AppKind.Form, Name = "F" }, AppText.Design(AppTextKind.Form, "F", Form));
            StringAssert.Contains("Forms!NEW!txt\"", changed);
            StringAssert.Contains("txt & Forms!NEW!txt", changed);
            // without hits nothing changes
            Assert.AreEqual(Form, Sure(new AppTarget { Kind = AppKind.Table, Name = "Nothing" }, AppText.Design(AppTextKind.Form, "F", Form)));
        }

        [Test]
        public void FormInCode()
        {
            var changed = Sure(new AppTarget { Kind = AppKind.Form, Name = "F" }, AppText.Module("m", new[] { "DoCmd.OpenForm \"F\"", "Form_F.Show: Forms(\"F\").x = Forms!F!y", "DoCmd.Close acForm, \"F\"", "MsgBox \"F\"" }), "G");
            Assert.AreEqual("DoCmd.OpenForm \"G\"\r\nForm_G.Show: Forms(\"G\").x = Forms!G!y\r\nDoCmd.Close acForm, \"G\"\r\nMsgBox \"F\"", changed);
        }

        [Test]
        public void MacroDefinitionsInSeveralComments()
        {
            var macro = "Version =196611\r\nBegin\r\n    Action =\"OpenForm\"\r\n    Argument =\"F\"\r\nEnd\r\nBegin\r\n    Comment =\"_AXL:<a><Argument Name=\\\"FormName\\\">\"\r\n        \"F</Arg\"\r\nEnd\r\nBegin\r\n    Comment =\"_AXL:ument></a>\"\r\nEnd";
            var changed = Sure(new AppTarget { Kind = AppKind.Form, Name = "F" }, AppText.Design(AppTextKind.Macro, "m", macro));
            StringAssert.Contains("Argument =\"NEW\"", changed);
            StringAssert.Contains("<Argument Name=\\\"FormName\\\">NEW</Arg", changed.Replace("\"\r\n        \"", ""));
        }
    }
}
