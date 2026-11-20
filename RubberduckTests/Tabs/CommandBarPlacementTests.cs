using System.Drawing;
using System.Linq;
using Moq;
using NUnit.Framework;
using Rubberduck.UI.AutoHide;
using Rubberduck.UI.Command.MenuItems.CommandBars;
using Rubberduck.VBEditor.SafeComWrappers;

namespace RubberduckTests.Tabs
{
    [TestFixture]
    [Category("ModuleTabs")]
    public class CommandBarPlacementTests
    {
        private static Mock<ICommandBar> Bar(CommandBarPosition position, int left, int top, int row, bool visible = true)
        {
            var bar = new Mock<ICommandBar>();
            bar.SetupProperty(b => b.Position, position);
            bar.SetupProperty(b => b.Left, left);
            bar.SetupProperty(b => b.Top, top);
            bar.SetupProperty(b => b.RowIndex, row);
            bar.SetupProperty(b => b.IsVisible, visible);
            return bar;
        }

        [Test]
        public void ADockedBarIsPutBackOnItsEdgeRowAndOffset()
        {
            var saved = CommandBarPlacements.Read("Rubberduck Editing", Bar(CommandBarPosition.Bottom, 230, 700, 2).Object);
            var fresh = Bar(CommandBarPosition.Top, 0, 25, 4);

            CommandBarPlacements.Apply(saved, fresh.Object);

            Assert.AreEqual(CommandBarPosition.Bottom, fresh.Object.Position);
            Assert.AreEqual(2, fresh.Object.RowIndex);
            Assert.AreEqual(230, fresh.Object.Left);
        }

        [Test]
        public void AFloatingBarGetsItsScreenPositionBack()
        {
            var saved = CommandBarPlacements.Read("Rubberduck", Bar(CommandBarPosition.Floating, 640, 300, 0).Object);
            var fresh = Bar(CommandBarPosition.Top, 0, 25, 4);

            CommandBarPlacements.Apply(saved, fresh.Object);

            Assert.AreEqual(CommandBarPosition.Floating, fresh.Object.Position);
            Assert.AreEqual(640, fresh.Object.Left);
            Assert.AreEqual(300, fresh.Object.Top);
        }

        [Test]
        public void AHiddenBarStaysHidden()
        {
            var saved = CommandBarPlacements.Read("Rubberduck Editing", Bar(CommandBarPosition.Top, 0, 25, 3, visible: false).Object);
            var fresh = Bar(CommandBarPosition.Top, 0, 25, 4);

            CommandBarPlacements.Apply(saved, fresh.Object);

            Assert.IsFalse(fresh.Object.IsVisible);
        }

        [TestCase(CommandBarPosition.Popup)]
        [TestCase(CommandBarPosition.MenuBar)]
        public void ImpossiblePositionsAreIgnored(CommandBarPosition position)
        {
            var fresh = Bar(CommandBarPosition.Top, 0, 25, 4);

            CommandBarPlacements.Apply(new CommandBarPlacement { Name = "x", Position = position, Visible = false }, fresh.Object);

            Assert.AreEqual(CommandBarPosition.Top, fresh.Object.Position);
            Assert.IsTrue(fresh.Object.IsVisible);
        }

        [Test]
        public void PlacementsRoundTripThroughTheFileOnePerBar()
        {
            var fileSystem = new System.IO.Abstractions.FileSystem();
            var path = fileSystem.Path.Combine(fileSystem.Path.GetTempPath(), "rd-bars-" + System.Guid.NewGuid().ToString("N") + ".xml");
            try
            {
                var placements = new CommandBarPlacements();
                placements.Set(new CommandBarPlacement { Name = "Rubberduck Editing", Position = CommandBarPosition.Left, Top = 120, Row = 1 });
                placements.Set(new CommandBarPlacement { Name = "Rubberduck Editing", Position = CommandBarPosition.Right, Top = 80, Row = 2 });
                placements.Save(fileSystem, path);

                var loaded = CommandBarPlacements.Load(fileSystem, path);

                Assert.AreEqual(1, loaded.Bars.Count(bar => bar.Name == "Rubberduck Editing"));
                Assert.AreEqual(CommandBarPosition.Right, loaded.Get("Rubberduck Editing").Position);
                Assert.AreEqual(80, loaded.Get("Rubberduck Editing").Top);
            }
            finally
            {
                if (fileSystem.File.Exists(path)) fileSystem.File.Delete(path);
            }
        }
    }

    [TestFixture]
    [Category("ModuleTabs")]
    public class TopStripLayoutTests
    {
        [Test]
        public void TheTabStripSitsDirectlyAboveTheCodeAndTheBarsBelowIt()
        {
            var natural = new Rectangle(200, 100, 1000, 600);

            var reservation = AutoHideLayout.Reserve(natural, new[] { EdgeSide.Right, EdgeSide.Bottom }, 24, topHeight: 30);

            Assert.AreEqual(new Rectangle(200, 100, 1000, 30), reservation.Top);
            Assert.AreEqual(reservation.Top.Bottom, reservation.CodeArea.Top);
            Assert.AreEqual(reservation.Top.Bottom, reservation.Bars[EdgeSide.Right].Top);
            Assert.IsFalse(reservation.Top.IntersectsWith(reservation.CodeArea));
        }

        [Test]
        public void NoTopStripWhenTheCodeAreaIsTooShort()
        {
            var reservation = AutoHideLayout.Reserve(new Rectangle(0, 0, 800, 150), new EdgeSide[0], 24, topHeight: 30);

            Assert.IsTrue(reservation.Top.IsEmpty);
            Assert.AreEqual(new Rectangle(0, 0, 800, 150), reservation.CodeArea);
        }
    }
}
