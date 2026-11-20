using System.Linq;
using NUnit.Framework;
using Rubberduck.UI.Tabs;

namespace RubberduckTests.Tabs
{
    [TestFixture]
    [Category("ModuleTabs")]
    public class TabStripLayoutTests
    {
        [TestCase(10, 46, 70, 260, 70)]
        [TestCase(100, 46, 70, 260, 146)]
        [TestCase(400, 46, 70, 260, 260)]
        public void NaturalWidthIsClamped(int text, int chrome, int min, int max, int expected)
        {
            Assert.AreEqual(expected, TabStripLayout.NaturalWidth(text, chrome, min, max));
        }

        [Test]
        public void TabsThatFitKeepTheirWidth()
        {
            var slots = TabStripLayout.Place(new[] { 100, 120 }, 500, 70, 0, out var total, out var offset);

            CollectionAssert.AreEqual(new[] { 0, 100 }, slots.Select(s => s.X));
            CollectionAssert.AreEqual(new[] { 100, 120 }, slots.Select(s => s.Width));
            Assert.AreEqual(220, total);
            Assert.AreEqual(0, offset);
        }

        [Test]
        public void TabsShrinkProportionallyBeforeScrolling()
        {
            var slots = TabStripLayout.Place(new[] { 200, 200 }, 300, 70, 0, out var total, out _);

            Assert.That(slots.All(s => s.Width == 150));
            Assert.AreEqual(300, total);
        }

        [Test]
        public void TabsNeverShrinkBelowMinimumAndThenScroll()
        {
            var slots = TabStripLayout.Place(Enumerable.Repeat(200, 10).ToList(), 300, 70, 1000, out var total, out var offset);

            Assert.That(slots.All(s => s.Width == 70));
            Assert.AreEqual(700, total);
            Assert.AreEqual(400, offset, "offset is clamped to the scrollable range");
            Assert.AreEqual(-400, slots[0].X);
        }

        [Test]
        public void HitTestFindsTheTabUnderThePoint()
        {
            var slots = TabStripLayout.Place(new[] { 100, 100, 100 }, 500, 70, 0, out _, out _);

            Assert.AreEqual(0, TabStripLayout.HitTest(slots, 5));
            Assert.AreEqual(1, TabStripLayout.HitTest(slots, 150));
            Assert.AreEqual(-1, TabStripLayout.HitTest(slots, 350));
        }

        [Test]
        public void OffsetToRevealScrollsAHiddenTabIntoView()
        {
            var slots = TabStripLayout.Place(Enumerable.Repeat(100, 6).ToList(), 250, 100, 0, out _, out _);

            Assert.AreEqual(350, TabStripLayout.OffsetToReveal(slots, 5, 250, 0));
            Assert.AreEqual(0, TabStripLayout.OffsetToReveal(slots, 0, 250, 0));
        }

        [Test]
        public void EmptyInputGivesNoSlots()
        {
            Assert.AreEqual(0, TabStripLayout.Place(new int[0], 100, 70, 0, out _, out _).Count);
        }
    }
}
