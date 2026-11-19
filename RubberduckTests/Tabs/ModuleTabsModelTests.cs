using System.Linq;
using NUnit.Framework;
using Rubberduck.UI.Tabs;

namespace RubberduckTests.Tabs
{
    [TestFixture]
    [Category("ModuleTabs")]
    public class ModuleTabsModelTests
    {
        private static OpenCodeWindow W(string key, string module, bool active = false, string project = "Db1") =>
            new OpenCodeWindow(key, project, module, active);

        [Test]
        public void FirstPollAddsWindowsInVbeOrder()
        {
            var model = new ModuleTabsModel();

            var changed = model.Update(new[] { W("1", "Module1"), W("2", "Class1", true) });

            Assert.IsTrue(changed);
            CollectionAssert.AreEqual(new[] { "1", "2" }, model.Tabs.Select(t => t.Key));
            Assert.AreEqual("2", model.Active.Key);
        }

        [Test]
        public void IdenticalPollReportsNoChange()
        {
            var model = new ModuleTabsModel();
            model.Update(new[] { W("1", "Module1", true) });

            Assert.IsFalse(model.Update(new[] { W("1", "Module1", true) }));
        }

        [Test]
        public void TabsKeepTheirPositionWhenVbeReordersWindows()
        {
            var model = new ModuleTabsModel();
            model.Update(new[] { W("1", "A"), W("2", "B"), W("3", "C", true) });

            // The VBE lists the most recently activated window first.
            model.Update(new[] { W("1", "A", true), W("3", "C"), W("2", "B") });

            CollectionAssert.AreEqual(new[] { "1", "2", "3" }, model.Tabs.Select(t => t.Key));
            Assert.AreEqual("1", model.Active.Key);
        }

        [Test]
        public void NewWindowsAreAppendedAndClosedWindowsRemoved()
        {
            var model = new ModuleTabsModel();
            model.Update(new[] { W("1", "A"), W("2", "B") });

            var changed = model.Update(new[] { W("4", "D"), W("2", "B"), W("5", "E", true) });

            Assert.IsTrue(changed);
            CollectionAssert.AreEqual(new[] { "2", "4", "5" }, model.Tabs.Select(t => t.Key));
        }

        [Test]
        public void ActivationChangeIsReported()
        {
            var model = new ModuleTabsModel();
            model.Update(new[] { W("1", "A", true), W("2", "B") });

            Assert.IsTrue(model.Update(new[] { W("1", "A"), W("2", "B", true) }));
            Assert.AreEqual("2", model.Active.Key);
        }

        [Test]
        public void RenameIsReportedAndKeepsPosition()
        {
            var model = new ModuleTabsModel();
            model.Update(new[] { W("1", "Module1"), W("2", "Module2") });

            Assert.IsTrue(model.Update(new[] { W("1", "Renamed"), W("2", "Module2") }));
            Assert.AreEqual("Renamed", model.Tabs[0].ModuleName);
        }

        [Test]
        public void RenameThatChangesTheKeyKeepsPosition()
        {
            var model = new ModuleTabsModel();
            model.Update(new[] { W("module:p/Module1", "Module1"), W("module:p/Module2", "Module2"), W("module:p/Module3", "Module3") });

            model.Update(new[] { W("module:p/Module1", "Module1"), W("module:p/Renamed", "Renamed"), W("module:p/Module3", "Module3") });

            CollectionAssert.AreEqual(new[] { "Module1", "Renamed", "Module3" }, model.Tabs.Select(t => t.ModuleName));
        }

        [Test]
        public void CloseAndOpenOfSeveralWindowsIsNotTreatedAsRename()
        {
            var model = new ModuleTabsModel();
            model.Update(new[] { W("a", "A"), W("b", "B") });

            model.Update(new[] { W("c", "C"), W("d", "D") });

            CollectionAssert.AreEqual(new[] { "C", "D" }, model.Tabs.Select(t => t.ModuleName));
        }

        [Test]
        public void NoActiveWindowWhenNoneIsActive()
        {
            var model = new ModuleTabsModel();
            model.Update(new[] { W("1", "A") });

            Assert.IsNull(model.Active);
        }

        [Test]
        public void DuplicateKeysInAPollAreIgnored()
        {
            var model = new ModuleTabsModel();

            model.Update(new[] { W("1", "A"), W("1", "A") });

            Assert.AreEqual(1, model.Tabs.Count);
        }

        [Test]
        public void EmptyOrNullPollClearsTabs()
        {
            var model = new ModuleTabsModel();
            model.Update(new[] { W("1", "A") });

            Assert.IsTrue(model.Update(null));
            Assert.AreEqual(0, model.Tabs.Count);
        }

        [Test]
        public void TitleIsModuleNameUnlessAmbiguousAcrossProjects()
        {
            var model = new ModuleTabsModel();
            model.Update(new[] { W("1", "Utils", project: "Front"), W("2", "Utils", project: "Back"), W("3", "Main", project: "Front") });

            Assert.AreEqual("Front.Utils", model.TitleFor(model.Tabs[0]));
            Assert.AreEqual("Back.Utils", model.TitleFor(model.Tabs[1]));
            Assert.AreEqual("Main", model.TitleFor(model.Tabs[2]));
        }
    }
}
