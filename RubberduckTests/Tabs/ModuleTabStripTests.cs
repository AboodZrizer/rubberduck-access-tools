using System.Linq;
using System.Threading;
using System.Windows.Forms;
using NUnit.Framework;
using Rubberduck.UI.Tabs;
using Rubberduck.VBEditor.SafeComWrappers;

namespace RubberduckTests.Tabs
{
    [TestFixture]
    [Apartment(ApartmentState.STA)]
    [Category("ModuleTabs")]
    public class ModuleTabStripTests
    {
        private static OpenCodeWindow W(string key, string module, bool active = false, ComponentType kind = ComponentType.StandardModule) =>
            new OpenCodeWindow(key, "Db1", module, active, kind, default);

        private static ModuleTabStrip NewStrip(int width = 800, int height = 30)
        {
            var strip = new ModuleTabStrip { Width = width, Height = height };
            strip.CreateControl();
            return strip;
        }

        [Test]
        public void TitlesFollowTheModelAndMarkPinnedTabs()
        {
            using (var strip = NewStrip())
            {
                strip.SetTabs(new[] { W("a", "A", true), W("b", "B") }, w => w.ModuleName, key => key == "b");

                CollectionAssert.AreEqual(new[] { "A", "● B" }, strip.Titles);
                Assert.AreEqual("a", strip.ActiveKey);
            }
        }

        [Test]
        public void AccessibilityExposesOneSelectablePageTabPerTab()
        {
            using (var strip = NewStrip())
            {
                strip.SetTabs(new[] { W("a", "A"), W("b", "B", true) }, w => w.ModuleName, _ => false);
                var root = strip.AccessibilityObject;

                Assert.AreEqual(AccessibleRole.PageTabList, root.Role);
                Assert.AreEqual(2, root.GetChildCount());
                var second = root.GetChild(1);
                Assert.AreEqual("B", second.Name);
                Assert.AreEqual(AccessibleRole.PageTab, second.Role);
                Assert.IsTrue(second.State.HasFlag(AccessibleStates.Selected));
                Assert.IsFalse(root.GetChild(0).State.HasFlag(AccessibleStates.Selected));
            }
        }

        [Test]
        public void DefaultActionActivatesTheTab()
        {
            using (var strip = NewStrip())
            {
                strip.SetTabs(new[] { W("a", "A"), W("b", "B", true) }, w => w.ModuleName, _ => false);
                string activated = null;
                strip.TabActivated += (s, e) => activated = e.Tab.Key;

                strip.AccessibilityObject.GetChild(0).DoDefaultAction();

                Assert.AreEqual("a", activated);
            }
        }

        [Test]
        public void ManyTabsInANarrowStripOverflowAndCanScroll()
        {
            using (var strip = NewStrip(width: 300))
            {
                var tabs = Enumerable.Range(0, 12).Select(i => W("k" + i, "LongModuleName" + i, i == 11)).ToList();

                strip.SetTabs(tabs, w => w.ModuleName, _ => false);

                Assert.IsTrue(strip.IsOverflowing);
                Assert.IsFalse(strip.AccessibilityObject.GetChild(11).State.HasFlag(AccessibleStates.Offscreen), "the active tab is scrolled into view");
                Assert.IsTrue(strip.AccessibilityObject.GetChild(0).State.HasFlag(AccessibleStates.Offscreen));
            }
        }

        [Test]
        public void TabsKeepACompactHeightInATallDockArea()
        {
            using (var strip = NewStrip(height: 120))
            {
                strip.SetTabs(new[] { W("a", "A", true) }, w => w.ModuleName, _ => false);

                Assert.That(strip.StripHeight, Is.LessThanOrEqualTo(45));
                Assert.That(strip.AccessibilityObject.GetChild(0).Bounds.Height, Is.LessThanOrEqualTo(45));
            }
        }

        private static void Mouse(ModuleTabStrip strip, string handler, MouseButtons button, int x, int y) =>
            typeof(Control).GetMethod(handler, System.Reflection.BindingFlags.Instance | System.Reflection.BindingFlags.NonPublic)
                .Invoke(strip, new object[] { new MouseEventArgs(button, 1, x, y, 0) });

        private static System.Drawing.Point CloseBoxOf(ModuleTabStrip strip, int index)
        {
            var bounds = strip.RectangleToClient(strip.AccessibilityObject.GetChild(index).Bounds);
            return new System.Drawing.Point(bounds.Right - 10, bounds.Top + bounds.Height / 2);
        }

        [TestCase(MouseButtons.Middle)]
        [TestCase(MouseButtons.Left)]
        public void CloseIsRequestedOnReleaseNotOnPress(MouseButtons button)
        {
            using (var strip = NewStrip())
            {
                strip.SetTabs(new[] { W("a", "A", true), W("b", "B") }, w => w.ModuleName, _ => false);
                string closed = null;
                strip.TabCloseRequested += (s, e) => closed = e.Tab.Key;
                var at = button == MouseButtons.Left ? CloseBoxOf(strip, 1) : new System.Drawing.Point(CloseBoxOf(strip, 1).X - 40, CloseBoxOf(strip, 1).Y);

                Mouse(strip, "OnMouseDown", button, at.X, at.Y);
                Assert.IsNull(closed, "nothing closes while the button is down");
                Mouse(strip, "OnMouseUp", button, at.X, at.Y);

                Assert.AreEqual("b", closed);
            }
        }

        [Test]
        public void ReleasingOutsideTheCloseBoxCancelsTheClose()
        {
            using (var strip = NewStrip())
            {
                strip.SetTabs(new[] { W("a", "A", true), W("b", "B") }, w => w.ModuleName, _ => false);
                string closed = null;
                strip.TabCloseRequested += (s, e) => closed = e.Tab.Key;
                var at = CloseBoxOf(strip, 1);

                Mouse(strip, "OnMouseDown", MouseButtons.Left, at.X, at.Y);
                Mouse(strip, "OnMouseUp", MouseButtons.Left, at.X - 60, at.Y);

                Assert.IsNull(closed);
            }
        }

        [Test]
        public void PinnedTabsCannotBeClosedByMiddleClick()
        {
            using (var strip = NewStrip())
            {
                strip.SetTabs(new[] { W("a", "A", true) }, w => w.ModuleName, key => true);
                var closed = false;
                strip.TabCloseRequested += (s, e) => closed = true;
                var at = CloseBoxOf(strip, 0);

                Mouse(strip, "OnMouseDown", MouseButtons.Middle, at.X - 40, at.Y);
                Mouse(strip, "OnMouseUp", MouseButtons.Middle, at.X - 40, at.Y);

                Assert.IsFalse(closed);
            }
        }

        [Test]
        public void TheDockingTipIsNotDrawnInTheStrip()
        {
            // The tip lives behind the ? button (tooltip); a tall dock area just shows the tabs.
            using (var strip = NewStrip(height: 120))
            using (var bitmap = new System.Drawing.Bitmap(800, 120))
            {
                strip.SetTabs(new[] { W("a", "A", true) }, w => w.ModuleName, _ => false);
                strip.DrawToBitmap(bitmap, new System.Drawing.Rectangle(0, 0, 800, 120));
                var background = bitmap.GetPixel(400, 100);

                for (var x = 0; x < 800; x += 2)
                {
                    for (var y = strip.StripHeight + 2; y < 120; y += 2)
                    {
                        Assert.AreEqual(background, bitmap.GetPixel(x, y), $"something is drawn below the tabs at {x},{y}");
                    }
                }
            }
        }

        [TestCase(ComponentType.StandardModule)]
        [TestCase(ComponentType.ClassModule)]
        [TestCase(ComponentType.UserForm)]
        [TestCase(ComponentType.Document)]
        public void EachKindHasItsOwnColour(ComponentType kind)
        {
            var others = new[] { ComponentType.StandardModule, ComponentType.ClassModule, ComponentType.UserForm, ComponentType.Document }.Where(k => k != kind);

            Assert.That(others.All(other => ModuleTabStrip.KindColor(other) != ModuleTabStrip.KindColor(kind)));
        }
    }
}
