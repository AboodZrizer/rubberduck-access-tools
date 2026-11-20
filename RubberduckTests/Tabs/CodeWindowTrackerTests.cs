using System.Collections.Generic;
using System.Linq;
using Moq;
using NUnit.Framework;
using Rubberduck.UI.Tabs;
using Rubberduck.VBEditor;
using Rubberduck.VBEditor.SafeComWrappers.Abstract;

namespace RubberduckTests.Tabs
{
    [TestFixture]
    [Category("ModuleTabs")]
    public class CodeWindowTrackerTests
    {
        private sealed class FakeVbe
        {
            public readonly Mock<IVBE> Vbe = new Mock<IVBE>();
            public readonly List<Mock<ICodePane>> Panes = new List<Mock<ICodePane>>();
            public Mock<ICodePane> Active;
            public int ShowCalls;
            public int CloseCalls;

            public FakeVbe()
            {
                Vbe.Setup(v => v.CodePanes).Returns(() =>
                {
                    var panes = new Mock<ICodePanes>();
                    panes.Setup(p => p.GetEnumerator()).Returns(() => Panes.Select(m => m.Object).ToList().GetEnumerator());
                    return panes.Object;
                });
                Vbe.Setup(v => v.ActiveCodePane).Returns(() => Active?.Object);
            }

            public Mock<ICodePane> Open(int hwnd, string module, string project = "Db1")
            {
                var window = new Mock<IWindow>();
                window.Setup(w => w.HWnd).Returns(hwnd);
                window.Setup(w => w.IsVisible).Returns(true);
                Mock<ICodePane> self = null;
                window.Setup(w => w.Close()).Callback(() => { CloseCalls++; Panes.Remove(self); });
                var pane = new Mock<ICodePane>();
                pane.Setup(p => p.Window).Returns(window.Object);
                pane.Setup(p => p.QualifiedModuleName).Returns(() => new QualifiedModuleName(project, string.Empty, module));
                pane.Setup(p => p.Show()).Callback(() => { ShowCalls++; Active = pane; });
                self = pane;
                Panes.Add(pane);
                return pane;
            }
        }

        [Test]
        public void RefreshBuildsTabsFromOpenCodePanes()
        {
            var vbe = new FakeVbe();
            vbe.Open(100, "Module1");
            vbe.Active = vbe.Open(200, "Class1");
            var tracker = new CodeWindowTracker(vbe.Vbe.Object);
            var changes = 0;
            tracker.Changed += (s, e) => changes++;

            tracker.Refresh();

            Assert.AreEqual(1, changes);
            CollectionAssert.AreEqual(new[] { "Module1", "Class1" }, tracker.Model.Tabs.Select(t => t.ModuleName));
            Assert.AreEqual("Class1", tracker.Model.Active.ModuleName);
        }

        [Test]
        public void UnchangedVbeRaisesNoChange()
        {
            var vbe = new FakeVbe();
            vbe.Active = vbe.Open(100, "Module1");
            var tracker = new CodeWindowTracker(vbe.Vbe.Object);
            tracker.Refresh();
            var changes = 0;
            tracker.Changed += (s, e) => changes++;

            tracker.Refresh();

            Assert.AreEqual(0, changes);
        }

        [Test]
        public void ActivateShowsTheMatchingPane()
        {
            var vbe = new FakeVbe();
            vbe.Open(100, "Module1");
            vbe.Active = vbe.Open(200, "Module2");
            var tracker = new CodeWindowTracker(vbe.Vbe.Object);
            tracker.Refresh();

            Assert.IsTrue(tracker.Activate(tracker.Model.Tabs.Single(t => t.ModuleName == "Module1").Key));

            Assert.AreEqual(1, vbe.ShowCalls);
            Assert.AreEqual("Module1", tracker.Model.Active.ModuleName);
        }

        [Test]
        public void CloseClosesTheMatchingWindowAndRemovesTheTab()
        {
            var vbe = new FakeVbe();
            vbe.Open(100, "Module1");
            vbe.Open(200, "Module2");
            var tracker = new CodeWindowTracker(vbe.Vbe.Object);
            tracker.Refresh();

            Assert.IsTrue(tracker.Close(tracker.Model.Tabs.Single(t => t.ModuleName == "Module2").Key));

            Assert.AreEqual(1, vbe.CloseCalls);
            CollectionAssert.AreEqual(new[] { "Module1" }, tracker.Model.Tabs.Select(t => t.ModuleName));
        }

        [Test]
        public void UnknownKeyIsNotActivated()
        {
            var vbe = new FakeVbe();
            vbe.Open(100, "Module1");
            var tracker = new CodeWindowTracker(vbe.Vbe.Object);

            Assert.IsFalse(tracker.Activate("module:none/Missing"));
            Assert.AreEqual(0, vbe.ShowCalls);
        }

        [Test]
        public void KeyFallsBackToModuleIdentityWhenComIdentityIsUnavailable()
        {
            var vbe = new FakeVbe();
            vbe.Active = vbe.Open(100, "Module1");
            var tracker = new CodeWindowTracker(vbe.Vbe.Object);
            tracker.Refresh();

            StringAssert.StartsWith("module:", tracker.Model.Tabs.Single().Key);
        }

        [Test]
        public void PollingFailureIsSwallowedAndRetried()
        {
            var vbe = new FakeVbe();
            vbe.Vbe.Setup(v => v.ActiveCodePane).Throws(new System.Runtime.InteropServices.COMException("busy"));
            var tracker = new CodeWindowTracker(vbe.Vbe.Object);

            Assert.DoesNotThrow(() => tracker.Refresh());
            Assert.AreEqual(0, tracker.Model.Tabs.Count);
        }

        // Verified in Access x64: a just-closed pane can stay in VBE.CodePanes and throw DISP_E_BADCALLEE.
        private static void AddDeadPane(FakeVbe vbe)
        {
            var dead = new Mock<ICodePane>();
            var badCallee = new System.Runtime.InteropServices.COMException("Invalid callee.", unchecked((int)0x80020010));
            dead.Setup(p => p.Window).Throws(badCallee);
            dead.Setup(p => p.QualifiedModuleName).Throws(badCallee);
            vbe.Panes.Insert(0, dead);
        }

        [Test]
        public void AClosedPaneThatThrowsDoesNotBlockTheOtherTabs()
        {
            var vbe = new FakeVbe();
            vbe.Open(100, "Module1");
            vbe.Active = vbe.Open(200, "Module2");
            AddDeadPane(vbe);
            var tracker = new CodeWindowTracker(vbe.Vbe.Object);

            tracker.Refresh();

            CollectionAssert.AreEqual(new[] { "Module1", "Module2" }, tracker.Model.Tabs.Select(t => t.ModuleName));
        }

        [Test]
        public void AClosedPaneThatThrowsDoesNotBlockClosingAnother()
        {
            var vbe = new FakeVbe();
            vbe.Open(100, "Module1");
            vbe.Open(200, "Module2");
            var tracker = new CodeWindowTracker(vbe.Vbe.Object);
            tracker.Refresh();
            AddDeadPane(vbe);

            Assert.IsTrue(tracker.Close(tracker.Model.Tabs.Single(t => t.ModuleName == "Module2").Key));

            CollectionAssert.AreEqual(new[] { "Module1" }, tracker.Model.Tabs.Select(t => t.ModuleName));
        }

        [Test]
        public void DisposedTrackerNoLongerPolls()
        {
            var vbe = new FakeVbe();
            vbe.Open(100, "Module1");
            var tracker = new CodeWindowTracker(vbe.Vbe.Object);
            tracker.Dispose();

            tracker.Refresh();

            Assert.AreEqual(0, tracker.Model.Tabs.Count);
        }
    }
}
