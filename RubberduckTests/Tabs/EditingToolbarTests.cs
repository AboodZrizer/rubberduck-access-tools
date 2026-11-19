using System.Drawing;
using System.Linq;
using NUnit.Framework;
using Rubberduck.Resources.Menus;
using Rubberduck.UI.Command;
using Rubberduck.UI.Command.MenuItems.CommandBars;
using Rubberduck.VBEditor.SafeComWrappers;

namespace RubberduckTests.Tabs
{
    [TestFixture]
    [Category("EditingToolbar")]
    public class EditingToolbarTests
    {
        [Test]
        public void IconsAre16x16WithMatchingMasks()
        {
            foreach (var (picture, mask) in new[] { ToolbarIcons.SmartIndentProcedure, ToolbarIcons.SmartIndentModule, ToolbarIcons.NoIndent })
            {
                Assert.AreEqual(new Size(16, 16), picture.Size);
                Assert.AreEqual(new Size(16, 16), mask.Size);

                var bitmap = (Bitmap)picture;
                var maskBitmap = (Bitmap)mask;
                var opaque = 0;
                for (var x = 0; x < 16; x++)
                {
                    for (var y = 0; y < 16; y++)
                    {
                        var drawn = bitmap.GetPixel(x, y).A > 0;
                        var maskPixel = maskBitmap.GetPixel(x, y);
                        Assert.AreEqual(drawn ? Color.Black.ToArgb() : Color.White.ToArgb(), maskPixel.ToArgb(), $"mask mismatch at {x},{y}");
                        if (drawn) opaque++;
                    }
                }
                Assert.That(opaque, Is.InRange(10, 200), "icon should be visible but not a solid block");
            }
        }

        [Test]
        public void IconsAreCached()
        {
            Assert.AreSame(ToolbarIcons.NoIndent.Picture, ToolbarIcons.NoIndent.Picture);
        }

        [Test]
        public void ToolbarTooltipsExistInResources()
        {
            foreach (var key in new[] { "EditingToolbar_Indent", "EditingToolbar_Outdent", "EditingToolbar_CommentBlock", "EditingToolbar_UncommentBlock", "EditingToolbar_SmartIndentProcedure", "EditingToolbar_SmartIndentModule", "EditingToolbar_NoIndentAnnotation", "ModuleTabs_CloseActive" })
            {
                Assert.IsFalse(string.IsNullOrWhiteSpace(RubberduckMenus.ResourceManager.GetString(key)), key);
            }
        }

        [Test]
        public void BuiltInControlIdsAreDistinct()
        {
            var ids = VbeControlIds.EditingCommands;
            Assert.AreEqual(4, ids.Count);
            Assert.AreEqual(ids.Count, ids.Distinct().Count());
        }

        [Test]
        public void ToolbarItemEnabledStateFollowsCommand()
        {
            var command = new SwitchCommand();
            var item = new TestItem(command);

            command.Enabled = false;
            Assert.IsFalse(item.EvaluateCanExecute(null));
            command.Enabled = true;
            Assert.IsTrue(item.EvaluateCanExecute(null));
            Assert.AreEqual(ButtonStyle.Icon, item.ButtonStyle);
            Assert.AreEqual(item.Key, item.ToolTipKey);
        }

        private sealed class SwitchCommand : CommandBase
        {
            public bool Enabled { get; set; }
            public SwitchCommand() => AddToCanExecuteEvaluation(_ => Enabled);
            protected override void OnExecute(object parameter) { }
        }

        private sealed class TestItem : EditingToolbarItemBase
        {
            public TestItem(CommandBase command) : base(command) { }
            public override string Key => "EditingToolbar_SmartIndentModule";
        }
    }
}
