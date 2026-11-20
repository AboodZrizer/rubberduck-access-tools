using System.Drawing;
using System.Linq;
using System.Threading;
using System.Windows.Forms;
using NUnit.Framework;
using Rubberduck.UI.AutoHide;

namespace RubberduckTests.Tabs
{
    [TestFixture]
    [Category("ModuleTabs")]
    public class AutoHideLayoutTests
    {
        private static readonly Rectangle CodeArea = new Rectangle(200, 100, 1000, 600);

        [Test]
        public void NoAutoHiddenWindowsKeepTheCodeAreaUnchanged()
        {
            var reservation = AutoHideLayout.Reserve(CodeArea, new EdgeSide[0], 24);

            Assert.AreEqual(CodeArea, reservation.CodeArea);
            Assert.IsEmpty(reservation.Bars);
        }

        [Test]
        public void BarsTakeTheirSpaceFromTheCodeAreaAndNeverOverlapIt()
        {
            var reservation = AutoHideLayout.Reserve(CodeArea, new[] { EdgeSide.Left, EdgeSide.Right, EdgeSide.Bottom }, 24);

            Assert.AreEqual(new Rectangle(224, 100, 952, 576), reservation.CodeArea);
            Assert.AreEqual(new Rectangle(200, 100, 24, 576), reservation.Bars[EdgeSide.Left]);
            Assert.AreEqual(new Rectangle(1176, 100, 24, 576), reservation.Bars[EdgeSide.Right]);
            Assert.AreEqual(new Rectangle(200, 676, 1000, 24), reservation.Bars[EdgeSide.Bottom]);
            foreach (var bar in reservation.Bars.Values)
            {
                Assert.IsFalse(bar.IntersectsWith(reservation.CodeArea), $"{bar} overlaps the code area");
                Assert.IsTrue(CodeArea.Contains(bar));
            }
        }

        [Test]
        public void ATinyCodeAreaGetsNoBars()
        {
            var reservation = AutoHideLayout.Reserve(new Rectangle(0, 0, 80, 60), new[] { EdgeSide.Right }, 24);

            Assert.IsEmpty(reservation.Bars);
            Assert.AreEqual(new Rectangle(0, 0, 80, 60), reservation.CodeArea);
        }

        [TestCase(true, true, false, true, false, ExpectedResult = true, TestName = "Focus moved to the code: collapse")]
        [TestCase(true, true, true, true, false, ExpectedResult = false, TestName = "Focus inside the flown-out window: stay")]
        [TestCase(true, true, false, false, false, ExpectedResult = false, TestName = "Focus has not moved: stay")]
        [TestCase(true, false, false, true, false, ExpectedResult = false, TestName = "Focus in another application: stay")]
        [TestCase(true, true, false, true, true, ExpectedResult = false, TestName = "Menu, drag or modal dialog: stay")]
        [TestCase(false, true, false, true, false, ExpectedResult = false, TestName = "Unknown window: stay")]
        public bool CollapseRules(bool known, bool inVbe, bool inWindow, bool moved, bool busy) =>
            AutoHideLayout.ShouldCollapse(known, inVbe, inWindow, moved, busy);

        [Test]
        public void RightFlyoutLiesAgainstItsBarOverTheCode()
        {
            var bar = new Rectangle(1176, 100, 24, 576);

            var rect = AutoHideLayout.FlyoutRect(EdgeSide.Right, CodeArea, bar, 0, 160);

            Assert.AreEqual(bar.Left, rect.Right);
            Assert.AreEqual(CodeArea.Top, rect.Top);
            Assert.AreEqual(CodeArea.Height, rect.Height);
            Assert.AreEqual(CodeArea.Width / 3, rect.Width);
        }

        [Test]
        public void BottomFlyoutUsesTheRememberedHeightWithinLimits()
        {
            var bar = new Rectangle(200, 676, 1000, 24);

            var remembered = AutoHideLayout.FlyoutRect(EdgeSide.Bottom, CodeArea, bar, 250, 160);
            var tooBig = AutoHideLayout.FlyoutRect(EdgeSide.Bottom, CodeArea, bar, 5000, 160);

            Assert.AreEqual(new Rectangle(200, 426, 1000, 250), remembered);
            Assert.AreEqual(CodeArea.Height * 4 / 5, tooBig.Height);
            Assert.AreEqual(bar.Top, tooBig.Bottom);
        }

        [Test]
        public void LeftFlyoutStartsAtTheBar()
        {
            var bar = new Rectangle(200, 100, 24, 576);

            var rect = AutoHideLayout.FlyoutRect(EdgeSide.Left, CodeArea, bar, 50, 160);

            Assert.AreEqual(bar.Right, rect.Left);
            Assert.AreEqual(160, rect.Width, "clamped to the minimum");
        }

        [Test]
        public void VerticalTabsStackDownTheBar()
        {
            var rects = AutoHideLayout.TabRects(new[] { 60, 90 }, vertical: true, thickness: 24, padding: 10, gap: 4);

            Assert.AreEqual(new Rectangle(0, 4, 24, 80), rects[0]);
            Assert.AreEqual(new Rectangle(0, 88, 24, 110), rects[1]);
        }
    }

    [TestFixture]
    [Category("ModuleTabs")]
    public class AutoHideSettingsTests
    {
        [Test]
        public void SettingsRoundTripThroughTheFile()
        {
            var fileSystem = new System.IO.Abstractions.FileSystem();
            var folder = fileSystem.Path.Combine(fileSystem.Path.GetTempPath(), "rd-autohide-test-" + System.Guid.NewGuid().ToString("N"));
            var path = fileSystem.Path.Combine(folder, "AutoHide.xml");
            try
            {
                var settings = new AutoHideSettings();
                settings.GetOrAdd("rd:nav", EdgeSide.Right).Enabled = true;
                settings.GetOrAdd("vbe:Immediate", EdgeSide.Bottom).FlyoutSize = 240;
                settings.Save(fileSystem, path);
                settings.Get("rd:nav").Side = EdgeSide.Left;
                settings.Save(fileSystem, path); // replace an existing file

                var loaded = AutoHideSettings.Load(fileSystem, path, () => null);

                Assert.AreEqual(2, loaded.Windows.Count);
                Assert.IsTrue(loaded.Get("rd:nav").Enabled);
                Assert.AreEqual(EdgeSide.Left, loaded.Get("rd:nav").Side);
                Assert.AreEqual(240, loaded.Get("vbe:Immediate").FlyoutSize);
            }
            finally
            {
                if (fileSystem.Directory.Exists(folder))
                {
                    fileSystem.Directory.Delete(folder, true);
                }
            }
        }

        [Test]
        public void MissingOrCorruptFileGivesTheDefaults()
        {
            var fileSystem = new System.IO.Abstractions.FileSystem();
            var path = fileSystem.Path.Combine(fileSystem.Path.GetTempPath(), "rd-autohide-corrupt-" + System.Guid.NewGuid().ToString("N") + ".xml");
            var defaults = new AutoHideSettings();
            try
            {
                Assert.AreSame(defaults, AutoHideSettings.Load(fileSystem, path, () => defaults));
                fileSystem.File.WriteAllText(path, "<not xml");
                Assert.AreSame(defaults, AutoHideSettings.Load(fileSystem, path, () => defaults));
            }
            finally
            {
                fileSystem.File.Delete(path);
            }
        }
    }

    [TestFixture]
    [Apartment(ApartmentState.STA)]
    [Category("ModuleTabs")]
    public class EdgeBarTests
    {
        [Test]
        public void EachAutoHiddenWindowIsAnAccessibleTabThatShowsIt()
        {
            using (var bar = new EdgeBar(EdgeSide.Right, System.IntPtr.Zero) { Width = 24, Height = 400 })
            {
                bar.CreateControl();
                bar.SetItems(new[] { new EdgeBarItem("rd:nav", "Navigator", open: false), new EdgeBarItem("rd:om", "Open Modules", open: true) });
                string clicked = null;
                bar.TabClicked += (s, e) => clicked = e.Id;

                var root = bar.AccessibilityObject;
                Assert.AreEqual(AccessibleRole.PageTabList, root.Role);
                Assert.AreEqual(2, root.GetChildCount());
                Assert.AreEqual("Open Modules", root.GetChild(1).Name);
                Assert.IsTrue(root.GetChild(1).State.HasFlag(AccessibleStates.Selected), "an open window is the selected tab");
                Assert.That(root.GetChild(1).Bounds.Top, Is.GreaterThan(root.GetChild(0).Bounds.Top), "tabs stack down a vertical bar");

                root.GetChild(0).DoDefaultAction();
                Assert.AreEqual("rd:nav", clicked);
            }
        }

        [Test]
        public void UnchangedItemsAreNotRelaidOut()
        {
            using (var bar = new EdgeBar(EdgeSide.Bottom, System.IntPtr.Zero) { Width = 400, Height = 24 })
            {
                bar.CreateControl();
                var items = new[] { new EdgeBarItem("a", "Immediate", false) };
                bar.SetItems(items);

                bar.SetItems(new[] { new EdgeBarItem("a", "Immediate", false) });

                Assert.AreSame(items, bar.Items);
            }
        }
    }
}
