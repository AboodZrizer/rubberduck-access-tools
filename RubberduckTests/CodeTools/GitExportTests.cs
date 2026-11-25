using System;
using System.Collections.Generic;
using System.IO.Abstractions;
using System.Linq;
using NUnit.Framework;
using Rubberduck.CodeTools;

namespace RubberduckTests.CodeTools
{
    [TestFixture, Category("CodeTools")]
    public class GitExportTests
    {
        [Test]
        public void OptionsAreRead()
        {
            var options = ExportOptions.Parse("# note\r\nskip = tmp*\r\nSkip = forms/frmT?st\r\ndata = tblCountry\r\ndata = lk*\r\n");
            Assert.IsTrue(options.Skips("queries", "TMPx"));
            Assert.IsTrue(options.Skips("forms", "frmTest"));
            Assert.IsFalse(options.Skips("reports", "frmTest"));
            Assert.IsFalse(options.Skips("forms", "a_tmp"));
            Assert.IsTrue(options.ExportsData("lkCity") && options.ExportsData("TBLCOUNTRY") && !options.ExportsData("Customers"));
            CollectionAssert.AreEqual(new[] { "tblCountry" }, options.DataTables);
            Assert.IsFalse(ExportOptions.Parse(ExportOptions.Sample).Skips("forms", "tmpA"));
            Assert.Throws<InvalidOperationException>(() => ExportOptions.Parse("skipp = x"));
        }

        [Test]
        public void VariablesAreStableAndHaveNoPasswords()
        {
            var variables = new ConnectionVariables("OTHER=1\r\nCONNECT_OLD=;DATABASE=c:\\x\\old.accdb\r\n");
            var names = variables.Assign(new[] { ";DATABASE=d:\\b\\sales be.accdb", ";DATABASE=d:\\a\\sales be.accdb", ";DATABASE=c:\\x\\old.accdb", "ODBC;DSN=Shop;PWD=secret", "" });
            Assert.AreEqual(4, names.Count);
            Assert.AreEqual("CONNECT_SALES_BE", names[";DATABASE=d:\\a\\sales be.accdb"]);
            Assert.AreEqual("CONNECT_SALES_BE_2", names[";DATABASE=d:\\b\\sales be.accdb"]);
            Assert.AreEqual("CONNECT_OLD", names[";DATABASE=c:\\x\\old.accdb"]);
            Assert.AreEqual("CONNECT_SHOP", names["ODBC;DSN=Shop;PWD=***"]);
            StringAssert.DoesNotContain("secret", variables.Text);
            StringAssert.StartsWith("OTHER=1\r\n", variables.Text);
            var again = new ConnectionVariables(variables.Text);
            again.Assign(names.Keys);
            Assert.AreEqual(variables.Text, again.Text);
            Assert.AreEqual("ODBC;DSN=Shop;PWD=***", again.Resolve("${CONNECT_SHOP}"));
            Assert.IsNull(again.Resolve("${CONNECT_NONE}"));
        }

        [Test]
        public void ChangedConnectionKeepsItsName()
        {
            var variables = new ConnectionVariables("CONNECT_BE=;DATABASE=c:\\old\\be.accdb\r\n");
            variables.Assign(new[] { ";DATABASE=c:\\new\\be.accdb" });
            Assert.AreEqual("CONNECT_BE=;DATABASE=c:\\new\\be.accdb\r\n", variables.Text);
        }

        [Test]
        public void IndexSeesChangedObjectsAndFiles()
        {
            var files = new FileSystem();
            var root = files.Path.Combine(files.Path.GetTempPath(), "rd-index-" + Guid.NewGuid().ToString("N"));
            var form = files.Path.Combine(root, "out", "forms", "a.form.txt");
            files.Directory.CreateDirectory(files.Path.GetDirectoryName(form));
            files.File.WriteAllText(form, "text");
            string index = files.Path.Combine(root, "index"), folder = files.Path.Combine(root, "out");
            var first = new ExportIndex(files, index, @"C:\a.accdb", folder);
            Assert.IsFalse(first.IsCurrent(@"forms\a.form.txt", "1", form));
            first.Add(@"forms\a.form.txt", "1", "text");
            first.Save();
            ExportIndex Next(string database = @"C:\a.accdb") => new ExportIndex(files, index, database, folder + (char)92);
            Assert.IsTrue(Next().IsCurrent(@"forms\a.form.txt", "1", form));
            Assert.IsFalse(Next().IsCurrent(@"forms\a.form.txt", "2", form));
            Assert.IsFalse(Next().IsCurrent(@"forms\a.form.txt", null, form));
            Assert.IsFalse(Next(@"C:\b.accdb").IsCurrent(@"forms\a.form.txt", "1", form));
            files.File.WriteAllText(form, "pulled");
            Assert.IsFalse(Next().IsCurrent(@"forms\a.form.txt", "1", form));
            files.Directory.Delete(root, true);
        }

        [Test]
        public void DataStaysOnItsLine()
        {
            Assert.AreEqual(@"a\tb\r\nc\\N", DataText.Value("a\tb\r\nc\\N"));
            Assert.AreEqual(@"\N", DataText.Value(DBNull.Value));
            Assert.AreEqual("", DataText.Value(""));
            Assert.AreEqual("2026-01-02", DataText.Value(new DateTime(2026, 1, 2)));
            Assert.AreEqual("1.5", DataText.Value(1.5));
        }

        [Test]
        public void GuideListsObjectsWithoutConnections()
        {
            var schema = new DbSchema();
            schema.Queries["qryA"] = "SELECT 1";
            schema.Tables.Add(new DbTable { Name = "T", Linked = true, Connect = "ODBC;DSN=x", Fields = { new DbField { Name = "ID", Type = 4, PrimaryKey = true } } });
            var text = ProjectGuide.Text("App.accdb", new[] { ("forms", "frmA"), ("forms", "frmB"), ("forms", "frmC") }, schema);
            StringAssert.Contains("Usual prefix: `frm`", text);
            StringAssert.Contains("- `T` (linked): ID Long key", text);
            StringAssert.Contains("`qryA`", text);
            StringAssert.DoesNotContain("DSN", text);
        }
    }
}
