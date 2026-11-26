using System.Linq;
using NUnit.Framework;
using Rubberduck.CodeTools;

namespace RubberduckTests.CodeTools
{
    [TestFixture, Category("CodeTools")]
    public class FormDesignTests
    {
        private static DesignObject Form()
        {
            var form = new DesignObject { Type = 2, Name = "frm", Width = 6000, DefaultView = 1 };
            form.Sections.Add(new DesignSection { Index = 0, Height = 3000, BackColor = 0xFFFFFF, BackThemeColorIndex = 1 });
            form.Sections.Add(new DesignSection { Index = 1, Height = 600, BackColor = 0xFFFFFF });
            return form;
        }

        private static DesignControl Control(string name, int type, int left, int top, int width = 1500, int height = 315) =>
            new DesignControl { Name = name, Type = type, Left = left, Top = top, Width = width, Height = height, FontName = "Calibri", FontSize = 11, ForeColor = 0x404040, BackColor = 0xFFFFFF, ForeThemeColorIndex = 0, BackThemeColorIndex = 1 };

        [TestCase(0x000000, 0xFFFFFF, 21)]
        [TestCase(0x777777, 0xFFFFFF, 4.48)]
        [TestCase(0xFFFFFF, 0xFFFFFF, 1)]
        public void ContrastFollowsWcag(int a, int b, double expected) => Assert.AreEqual(expected, DesignChecks.Contrast(a, b), 0.01);

        [Test]
        public void GoodLayoutHasNoFindings()
        {
            var form = Form();
            form.Controls.Add(Control("lblName", DesignTypes.Label, 100, 100));
            form.Controls.Add(Control("txtName", DesignTypes.TextBox, 1700, 100));
            form.Controls.Add(new DesignControl { Name = "box", Type = DesignTypes.Rectangle, Left = 0, Top = 0, Width = 5000, Height = 2000 });
            Assert.AreEqual(0, DesignChecks.Find(form, (t, f, s, b) => 500).Count, string.Join("; ", DesignChecks.Find(form)));
        }

        [Test]
        public void ProblemsAreFound()
        {
            var form = Form();
            form.Controls.Add(Control("a", DesignTypes.TextBox, 100, 100));
            form.Controls.Add(Control("b", DesignTypes.TextBox, 900, 200));
            var wide = Control("wide", DesignTypes.Label, 5000, 1000);
            wide.Caption = "A long caption";
            form.Controls.Add(wide);
            var pale = Control("pale", DesignTypes.Label, 100, 2000);
            pale.ForeColor = 0xDDDDDD;
            pale.Transparent = true;
            form.Controls.Add(pale);
            form.Controls.Add(Control("tiny", DesignTypes.Button, 2000, 2000, 200, 200));
            var other = Control("onPage", DesignTypes.TextBox, 100, 100);
            other.Page = "pg1";
            form.Controls.Add(other);
            var findings = DesignChecks.Find(form, (text, font, size, bold) => text.Length * 120).Select(f => f.ToString()).ToList();
            CollectionAssert.Contains(findings, "a: overlaps b.");
            Assert.IsTrue(findings.Any(f => f.StartsWith("wide: reaches beyond the right edge")));
            Assert.IsTrue(findings.Any(f => f.StartsWith("wide: the caption 'A long caption' does not fit")));
            Assert.IsTrue(findings.Any(f => f.StartsWith("pale: is hard to read")));
            Assert.IsTrue(findings.Any(f => f.StartsWith("tiny: is small to click")));
            Assert.IsFalse(findings.Any(f => f.Contains("onPage")), "other page");
        }

        [Test]
        public void FixedColoursAndFontsAreAdvised()
        {
            var form = Form();
            foreach (var font in new[] { "Arial", "Tahoma", "Calibri" })
            {
                var control = Control(font, DesignTypes.TextBox, 100, 100 + form.Controls.Count * 400);
                control.FontName = font;
                control.ForeThemeColorIndex = control.BackThemeColorIndex = -1;
                form.Controls.Add(control);
            }
            var findings = DesignChecks.Find(form).Where(f => f.Severity == DesignSeverity.Advice).Select(f => f.Text).ToList();
            Assert.AreEqual(2, findings.Count, string.Join("; ", findings));
        }

        [Test]
        public void StylePlanChangesOnlyWhatDiffers()
        {
            var form = Form();
            var label = Control("lblTitle", DesignTypes.Label, 100, 100);
            label.Section = 1;
            form.Controls.Add(label);
            var button = Control("cmdSave", DesignTypes.Button, 100, 500);
            form.Controls.Add(button);
            form.Controls.Add(new DesignControl { Name = "img", Type = DesignTypes.Image });
            var plan = DesignStyle.Plan(form, new StyleOptions());
            Assert.IsTrue(plan.Any(c => c.Target == "Section 1" && c.Property == "BackThemeColorIndex" && (int)c.Value == 4), "header band");
            Assert.IsTrue(plan.Any(c => c.Target == "lblTitle" && c.Property == "ForeThemeColorIndex" && (int)c.Value == 1), "light text on the band");
            Assert.IsTrue(plan.Any(c => c.Target == "cmdSave" && c.Property == "UseTheme"));
            Assert.IsTrue(plan.Any(c => c.Target == "Section 0" && c.Property == "AlternateBackThemeColorIndex"));
            Assert.IsFalse(plan.Any(c => c.Target == "img"));
            Assert.IsFalse(plan.Any(c => c.Target == "Section 0" && c.Property == "BackThemeColorIndex"), "already the background");
            var fontsOnly = DesignStyle.Plan(form, new StyleOptions { ThemeColours = false, FontSize = 10 });
            var title = Control("lblBig", DesignTypes.Label, 100, 900);
            title.FontSize = 20;
            form.Controls.Add(title);
            Assert.IsFalse(DesignStyle.Plan(form, new StyleOptions { FontSize = 9 }).Any(c => c.Target == "lblBig" && c.Property == "FontSize"));
            Assert.IsTrue(DesignStyle.Plan(form, new StyleOptions { FontSize = 9, KeepHeadings = false }).Any(c => c.Target == "lblBig" && c.Property == "FontSize"));
            Assert.IsTrue(fontsOnly.All(c => c.Property == "FontName" || c.Property == "FontSize"));
            StringAssert.Contains("modern buttons", DesignStyle.Describe(plan));
        }
    }
}
