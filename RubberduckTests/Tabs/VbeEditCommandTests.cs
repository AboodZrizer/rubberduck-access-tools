using Moq;
using NUnit.Framework;
using Rubberduck.UI.Command;
using Rubberduck.UI.Command.MenuItems.CommandBars;
using Rubberduck.VBEditor.SafeComWrappers;
using Rubberduck.VBEditor.SafeComWrappers.Abstract;

namespace RubberduckTests.Tabs
{
    [TestFixture]
    [Category("EditingToolbar")]
    public class VbeEditCommandTests
    {
        private static (Mock<IVBE> Vbe, Mock<ICommandBarControl> Control) Setup(bool hasActivePane, int controlId)
        {
            var vbe = new Mock<IVBE>();
            var pane = new Mock<ICodePane>();
            pane.SetupGet(p => p.IsWrappingNullReference).Returns(false);
            vbe.SetupGet(v => v.ActiveCodePane).Returns(hasActivePane ? pane.Object : null);
            var control = new Mock<ICommandBarControl>();
            var bars = new Mock<ICommandBars>();
            bars.Setup(b => b.FindControl(ControlType.Button, controlId)).Returns(control.Object);
            vbe.SetupGet(v => v.CommandBars).Returns(bars.Object);
            return (vbe, control);
        }

        [TestCase(typeof(VbeIndentCommand), VbeControlIds.Indent)]
        [TestCase(typeof(VbeOutdentCommand), VbeControlIds.Outdent)]
        [TestCase(typeof(VbeCommentBlockCommand), VbeControlIds.CommentBlock)]
        [TestCase(typeof(VbeUncommentBlockCommand), VbeControlIds.UncommentBlock)]
        public void ExecutesTheVbesOwnControl(System.Type commandType, int controlId)
        {
            var (vbe, control) = Setup(true, controlId);
            var command = (VbeBuiltInEditCommand)System.Activator.CreateInstance(commandType, vbe.Object);

            Assert.AreEqual(controlId, command.ControlId);
            Assert.IsTrue(command.CanExecute(null));
            command.Execute(null);

            control.Verify(c => c.Execute(), Times.Once);
        }

        [Test]
        public void DisabledWithoutActiveCodePane()
        {
            var (vbe, control) = Setup(false, VbeControlIds.CommentBlock);
            var command = new VbeCommentBlockCommand(vbe.Object);

            Assert.IsFalse(command.CanExecute(null));
            command.Execute(null);
            control.Verify(c => c.Execute(), Times.Never);
        }

        [Test]
        public void MissingControlDoesNotThrow()
        {
            var (vbe, _) = Setup(true, VbeControlIds.Indent);
            var bars = new Mock<ICommandBars>();
            bars.Setup(b => b.FindControl(It.IsAny<ControlType>(), It.IsAny<int>())).Returns((ICommandBarControl)null);
            vbe.SetupGet(v => v.CommandBars).Returns(bars.Object);

            Assert.DoesNotThrow(() => new VbeIndentCommand(vbe.Object).Execute(null));
        }

        [Test]
        public void ToolbarItemShowsTheVbeFace()
        {
            var (vbe, _) = Setup(true, VbeControlIds.CommentBlock);
            var item = new VbeCommentBlockToolbarItem(new VbeCommentBlockCommand(vbe.Object));

            Assert.AreEqual(VbeControlIds.CommentBlock, item.BuiltInFaceId);
            Assert.AreEqual(ButtonStyle.Icon, item.ButtonStyle);
        }
    }
}
