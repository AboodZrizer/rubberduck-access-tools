using System;
using System.IO.Abstractions;
using System.Linq;
using NUnit.Framework;
using Rubberduck.CodeTools;

namespace RubberduckTests.CodeTools
{
    [TestFixture, Category("CodeTools")]
    public class OfficeThemeTests
    {
        [Test]
        public void PresetsAreReadable()
        {
            foreach (var theme in OfficeTheme.Presets.Where(t => !t.Name.StartsWith("Dark")))
            {
                var bad = theme.Checks().Where(c => c.Ratio < c.Needed).Select(c => $"{c.Pair} {c.Ratio:0.0}").ToList();
                Assert.AreEqual(0, bad.Count, theme.Name + ": " + string.Join(", ", bad));
            }
        }

        [TestCase(0xFFCC00)]
        [TestCase(0x6A1B9A)]
        [TestCase(0x808080)]
        public void BrandThemesKeepButtonsReadable(int brand)
        {
            var theme = OfficeTheme.FromBrand(brand);
            Assert.GreaterOrEqual(DesignChecks.Contrast(theme.Colors[1], theme.Colors[4]), 4.5);
            Assert.AreEqual(OfficeTheme.Hsl(brand).H, OfficeTheme.Hsl(theme.Colors[4]).H, 0.02);
        }

        [TestCase(0x0F6CBD)]
        [TestCase(0x000000)]
        [TestCase(0xFFFFFF)]
        [TestCase(0x7F3A12)]
        public void HslGoesBothWays(int rgb)
        {
            var (h, s, l) = OfficeTheme.Hsl(rgb);
            var back = OfficeTheme.Rgb(h, s, l);
            for (var shift = 0; shift <= 16; shift += 8) Assert.AreEqual(rgb >> shift & 255, back >> shift & 255, 1);
        }

        [Test]
        public void ThemeFileComesBack()
        {
            var files = new FileSystem();
            var path = files.Path.Combine(files.Path.GetTempPath(), "rd-theme-" + Guid.NewGuid().ToString("N") + ".thmx");
            var theme = OfficeTheme.Presets[1].Copy();
            theme.Name = "Test & <Theme>";
            theme.BodyScriptFont = "Tahoma";
            try
            {
                theme.Save(files, path);
                var read = OfficeTheme.Load(files, path);
                Assert.AreEqual(theme.Name, read.Name);
                CollectionAssert.AreEqual(theme.Colors, read.Colors);
                Assert.AreEqual(("Segoe UI Semibold", "Segoe UI", "Tahoma"), (read.HeadingFont, read.BodyFont, read.BodyScriptFont));
            }
            finally
            {
                files.File.Delete(path);
            }
        }

        [Test]
        public void SystemColoursOfOfficeThemesAreRead()
        {
            var xml = System.Xml.Linq.XDocument.Parse("<a:theme xmlns:a=\"http://schemas.openxmlformats.org/drawingml/2006/main\" name=\"Office\"><a:themeElements><a:clrScheme name=\"Office\"><a:dk1><a:sysClr val=\"windowText\" lastClr=\"000000\"/></a:dk1><a:lt1><a:sysClr val=\"window\" lastClr=\"FFFFFF\"/></a:lt1><a:dk2><a:srgbClr val=\"0E2841\"/></a:dk2></a:clrScheme></a:themeElements></a:theme>");
            var theme = OfficeTheme.FromXml(xml);
            Assert.AreEqual(new[] { 0, 0xFFFFFF, 0x0E2841 }, theme.Colors.Take(3).ToArray());
        }
    }
}
