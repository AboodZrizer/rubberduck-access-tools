using System;
using System.Collections.Generic;
using System.IO.Abstractions;
using System.IO.Packaging;
using System.Linq;
using System.Text;
using System.Xml.Linq;

namespace Rubberduck.CodeTools
{
    /// <summary>An Office theme: twelve colours (RGB) and the fonts of headings and body. Access, Excel, Word and PowerPoint use the same file (.thmx).</summary>
    public sealed class OfficeTheme
    {
        /// <summary>The colours in the order of the file; Access's theme colour index is the position (0 text 1, 1 background 1, 4 accent 1).</summary>
        public static readonly IReadOnlyList<(string Element, string Title)> Slots = new[]
        {
            ("dk1", "Text 1"), ("lt1", "Background 1"), ("dk2", "Text 2"), ("lt2", "Background 2"), ("accent1", "Accent 1"), ("accent2", "Accent 2"),
            ("accent3", "Accent 3"), ("accent4", "Accent 4"), ("accent5", "Accent 5"), ("accent6", "Accent 6"), ("hlink", "Hyperlink"), ("folHlink", "Followed hyperlink")
        };

        public string Name { get; set; } = "My Theme";
        public int[] Colors { get; set; } = new int[12];
        public string HeadingFont { get; set; } = "Segoe UI Semibold";
        public string BodyFont { get; set; } = "Segoe UI";
        /// <summary>Fonts for Arabic and other complex scripts.</summary>
        public string HeadingScriptFont { get; set; } = "Segoe UI";
        public string BodyScriptFont { get; set; } = "Segoe UI";

        public OfficeTheme Copy() => new OfficeTheme { Name = Name, Colors = (int[])Colors.Clone(), HeadingFont = HeadingFont, BodyFont = BodyFont, HeadingScriptFont = HeadingScriptFont, BodyScriptFont = BodyScriptFont };

        private static OfficeTheme Make(string name, string heading, string body, params int[] colors) => new OfficeTheme { Name = name, HeadingFont = heading, BodyFont = body, Colors = colors };

        public static IReadOnlyList<OfficeTheme> Presets => new[]
        {
            Make("Modern Blue", "Segoe UI Semibold", "Segoe UI", 0x242424, 0xFFFFFF, 0x0F3B66, 0xF3F5F8, 0x0F6CBD, 0x107C10, 0xC239B3, 0xCA5010, 0x038387, 0x8764B8, 0x0F6CBD, 0x8764B8),
            Make("Calm Teal", "Segoe UI Semibold", "Segoe UI", 0x1F2933, 0xFFFFFF, 0x0B4F55, 0xF1F6F6, 0x0E7C86, 0x2F855A, 0xB7791F, 0xC05621, 0x2B6CB0, 0x6B46C1, 0x0E7C86, 0x6B46C1),
            Make("Graphite", "Segoe UI Semibold", "Segoe UI", 0x1B1B1F, 0xFFFFFF, 0x3A3A44, 0xF4F4F6, 0x3A3A44, 0x0F6CBD, 0x2E7D32, 0xB45309, 0xB91C1C, 0x6D28D9, 0x0F6CBD, 0x6D28D9),
            Make("Warm Sand", "Segoe UI Semibold", "Segoe UI", 0x2D2420, 0xFFFFFF, 0x5B3A29, 0xFAF6F1, 0xA4502C, 0x5E7D3B, 0x2F6D8C, 0xB7791F, 0x7B4B94, 0x8C6D2F, 0x2F6D8C, 0x7B4B94),
            Make("High Contrast", "Segoe UI Bold", "Segoe UI", 0x000000, 0xFFFFFF, 0x000000, 0xFFFFFF, 0x0000C0, 0x006400, 0x8B0000, 0x5A3E00, 0x4B0082, 0x004D4D, 0x0000EE, 0x551A8B),
            // Text 1 is light and Background 1 dark: forms styled with theme colours become dark.
            Make("Dark (forms only)", "Segoe UI Semibold", "Segoe UI", 0xECECEC, 0x1E1E1E, 0xD0D0D0, 0x2B2B2B, 0x4FA3E0, 0x5FB760, 0xD77FCB, 0xE8955A, 0x3DB8B8, 0xA48AD6, 0x4FA3E0, 0xA48AD6)
        };

        /// <summary>A theme around one colour: it becomes accent 1, the other accents keep its strength at other hues.</summary>
        public static OfficeTheme FromBrand(int rgb)
        {
            var (h, s, l) = Hsl(rgb);
            s = Math.Max(s, 0.35);
            // Darker until it can be read: white text on accent 1 (4.5 : 1), the other accents on white (3 : 1).
            int Readable(double hue, double needed) { var light = Math.Min(l, 0.5); while (light > 0.05 && DesignChecks.Contrast(Rgb(hue, s, light), 0xFFFFFF) < needed) light -= 0.01; return Rgb(hue, s, light); }
            int Accent(double turn) => Readable((h + turn) % 1, 3);
            var theme = Make("Brand", "Segoe UI Semibold", "Segoe UI", 0x242424, 0xFFFFFF, Rgb(h, Math.Min(s, 0.6), 0.2), Rgb(h, Math.Min(s, 0.4), 0.96),
                Readable(h, 4.5), Accent(1 / 6.0), Accent(2 / 6.0), Accent(3 / 6.0), Accent(4 / 6.0), Accent(5 / 6.0), Readable(h, 4.5), Accent(5 / 6.0));
            return theme;
        }

        public static (double H, double S, double L) Hsl(int rgb)
        {
            double r = (rgb >> 16 & 255) / 255.0, g = (rgb >> 8 & 255) / 255.0, b = (rgb & 255) / 255.0;
            double max = Math.Max(r, Math.Max(g, b)), min = Math.Min(r, Math.Min(g, b)), l = (max + min) / 2, d = max - min;
            if (d == 0) return (0, 0, l);
            var s = l > 0.5 ? d / (2 - max - min) : d / (max + min);
            var h = max == r ? (g - b) / d + (g < b ? 6 : 0) : max == g ? (b - r) / d + 2 : (r - g) / d + 4;
            return (h / 6, s, l);
        }

        public static int Rgb(double h, double s, double l)
        {
            double Part(double p, double q, double t)
            {
                t = (t + 1) % 1;
                return t < 1 / 6.0 ? p + (q - p) * 6 * t : t < 0.5 ? q : t < 2 / 3.0 ? p + (q - p) * (2 / 3.0 - t) * 6 : p;
            }
            var hi = l < 0.5 ? l * (1 + s) : l + s - l * s;
            var lo = 2 * l - hi;
            int Channel(double t) => (int)Math.Round(255 * (s == 0 ? l : Part(lo, hi, t)));
            return Channel(h + 1 / 3.0) << 16 | Channel(h) << 8 | Channel(h - 1 / 3.0);
        }

        /// <summary>A colour made lighter (tint above 0) or darker (below 0), as Access does with its tints and shades.</summary>
        public static int Adjust(int rgb, double amount)
        {
            int Channel(int shift)
            {
                var c = rgb >> shift & 255;
                return (int)Math.Round(amount >= 0 ? c + (255 - c) * amount : c * (1 + amount)) << shift;
            }
            return Channel(16) | Channel(8) | Channel(0);
        }

        /// <summary>The pairs that are read together, with the contrast needed (WCAG: 4.5 for text, 3 for parts of controls).</summary>
        public IReadOnlyList<(string Pair, double Ratio, double Needed)> Checks()
        {
            var list = new List<(string, double, double)>
            {
                ("Text 1 on Background 1", DesignChecks.Contrast(Colors[0], Colors[1]), 4.5),
                ("Text 2 on Background 2", DesignChecks.Contrast(Colors[2], Colors[3]), 4.5),
                ("Text 1 on alternate rows", DesignChecks.Contrast(Colors[0], Adjust(Colors[1], Colors[1] > 0x808080 ? -0.05 : 0.08)), 4.5),
                ("Background 1 on Accent 1 (buttons, header)", DesignChecks.Contrast(Colors[1], Colors[4]), 4.5),
                ("Hyperlink on Background 1", DesignChecks.Contrast(Colors[10], Colors[1]), 4.5)
            };
            for (var i = 4; i < 10; i++) list.Add(($"{Slots[i].Title} on Background 1", DesignChecks.Contrast(Colors[i], Colors[1]), 3));
            return list;
        }

        private static readonly XNamespace A = "http://schemas.openxmlformats.org/drawingml/2006/main";

        public XDocument ToXml()
        {
            XElement Font(string kind, string latin, string script) => new XElement(A + kind,
                new XElement(A + "latin", new XAttribute("typeface", latin)), new XElement(A + "ea", new XAttribute("typeface", "")), new XElement(A + "cs", new XAttribute("typeface", script)),
                new XElement(A + "font", new XAttribute("script", "Arab"), new XAttribute("typeface", script)), new XElement(A + "font", new XAttribute("script", "Hebr"), new XAttribute("typeface", script)));
            XElement Fill(string change = null, int value = 0) => new XElement(A + "solidFill", new XElement(A + "schemeClr", new XAttribute("val", "phClr"), change == null ? null : new XElement(A + change, new XAttribute("val", value))));
            XElement Fills(string name) => new XElement(A + name, Fill(), Fill("tint", 50000), Fill("shade", 80000));
            return new XDocument(new XDeclaration("1.0", "UTF-8", "yes"), new XElement(A + "theme", new XAttribute(XNamespace.Xmlns + "a", A), new XAttribute("name", Name),
                new XElement(A + "themeElements",
                    new XElement(A + "clrScheme", new XAttribute("name", Name), Slots.Select((slot, i) => new XElement(A + slot.Element, new XElement(A + "srgbClr", new XAttribute("val", Colors[i].ToString("X6")))))),
                    new XElement(A + "fontScheme", new XAttribute("name", Name), Font("majorFont", HeadingFont, HeadingScriptFont), Font("minorFont", BodyFont, BodyScriptFont)),
                    new XElement(A + "fmtScheme", new XAttribute("name", Name), Fills("fillStyleLst"),
                        new XElement(A + "lnStyleLst", new[] { 6350, 12700, 19050 }.Select(width => new XElement(A + "ln", new XAttribute("w", width), new XAttribute("cap", "flat"), new XAttribute("cmpd", "sng"), new XAttribute("algn", "ctr"), Fill(), new XElement(A + "prstDash", new XAttribute("val", "solid")), new XElement(A + "miter", new XAttribute("lim", 800000))))),
                        new XElement(A + "effectStyleLst", Enumerable.Range(0, 3).Select(_ => new XElement(A + "effectStyle", new XElement(A + "effectLst")))),
                        Fills("bgFillStyleLst"))),
                new XElement(A + "objectDefaults"), new XElement(A + "extraClrSchemeLst")));
        }

        public static OfficeTheme FromXml(XDocument document)
        {
            var root = document.Root ?? throw new InvalidOperationException("The theme is empty.");
            var elements = root.Element(A + "themeElements") ?? throw new InvalidOperationException("This is not an Office theme.");
            var scheme = elements.Element(A + "clrScheme") ?? throw new InvalidOperationException("The theme has no colours.");
            var theme = new OfficeTheme { Name = (string)root.Attribute("name") ?? "Theme" };
            for (var i = 0; i < Slots.Count; i++)
            {
                var colour = scheme.Element(A + Slots[i].Element)?.Elements().FirstOrDefault();
                var text = colour == null ? null : (string)colour.Attribute(colour.Name.LocalName == "sysClr" ? "lastClr" : "val");
                theme.Colors[i] = text != null && int.TryParse(text, System.Globalization.NumberStyles.HexNumber, null, out var rgb) ? rgb : i == 1 ? 0xFFFFFF : 0;
            }
            var fonts = elements.Element(A + "fontScheme");
            string Typeface(string kind, string part) => (string)fonts?.Element(A + kind)?.Element(A + part)?.Attribute("typeface");
            string Script(string kind) => (string)fonts?.Element(A + kind)?.Elements(A + "font").FirstOrDefault(f => (string)f.Attribute("script") == "Arab")?.Attribute("typeface");
            theme.HeadingFont = Typeface("majorFont", "latin") ?? theme.HeadingFont;
            theme.BodyFont = Typeface("minorFont", "latin") ?? theme.BodyFont;
            theme.HeadingScriptFont = Script("majorFont") ?? NonEmpty(Typeface("majorFont", "cs")) ?? theme.HeadingScriptFont;
            theme.BodyScriptFont = Script("minorFont") ?? NonEmpty(Typeface("minorFont", "cs")) ?? theme.BodyScriptFont;
            return theme;
        }

        private static string NonEmpty(string text) => string.IsNullOrEmpty(text) ? null : text;

        private const string ThemeManagerPath = "/theme/theme/themeManager.xml", ThemePath = "/theme/theme/theme1.xml";
        private const string OfficeDocument = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument";
        private const string ThemeRelation = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme";

        /// <summary>Writes the theme as a .thmx file, the package Office reads.</summary>
        public void Save(IFileSystem files, string path)
        {
            using (var stream = files.File.Create(path))
            using (var package = Package.Open(stream, System.IO.FileMode.Create))
            {
                var manager = package.CreatePart(new Uri(ThemeManagerPath, UriKind.Relative), "application/vnd.openxmlformats-officedocument.themeManager+xml");
                using (var writer = manager.GetStream()) Write(writer, new XDocument(new XElement(A + "themeManager", new XAttribute(XNamespace.Xmlns + "a", A))));
                package.CreateRelationship(manager.Uri, TargetMode.Internal, OfficeDocument, "rId1");
                var theme = package.CreatePart(new Uri(ThemePath, UriKind.Relative), "application/vnd.openxmlformats-officedocument.theme+xml");
                using (var writer = theme.GetStream()) Write(writer, ToXml());
                manager.CreateRelationship(new Uri("theme1.xml", UriKind.Relative), TargetMode.Internal, ThemeRelation, "rId1");
            }
        }

        private static void Write(System.IO.Stream stream, XDocument document)
        {
            var bytes = new UTF8Encoding(false).GetBytes(document.Declaration + "\r\n" + document.ToString(SaveOptions.DisableFormatting));
            stream.Write(bytes, 0, bytes.Length);
        }

        public static OfficeTheme Load(IFileSystem files, string path)
        {
            using (var stream = files.File.OpenRead(path))
            using (var package = Package.Open(stream, System.IO.FileMode.Open, System.IO.FileAccess.Read))
            {
                var part = package.GetParts().FirstOrDefault(p => p.ContentType == "application/vnd.openxmlformats-officedocument.theme+xml") ?? throw new InvalidOperationException("The file has no theme.");
                using (var reader = part.GetStream()) return FromXml(XDocument.Load(reader));
            }
        }
    }
}
