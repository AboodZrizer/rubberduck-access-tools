using System;
using System.Collections.Generic;
using System.Linq;

namespace Rubberduck.CodeTools
{
    /// <summary>A control of a form or report as Access reports it in design view; sizes in twips, colours as RGB (0xRRGGBB).</summary>
    public sealed class DesignControl
    {
        public string Name { get; set; }
        public int Type { get; set; }
        public int Section { get; set; }
        /// <summary>The page of a tab control it is on, or null.</summary>
        public string Page { get; set; }
        public int Left { get; set; }
        public int Top { get; set; }
        public int Width { get; set; }
        public int Height { get; set; }
        public bool Visible { get; set; } = true;
        public string Caption { get; set; }
        public string FontName { get; set; }
        public double FontSize { get; set; }
        public bool FontBold { get; set; }
        public int? ForeColor { get; set; }
        public int? BackColor { get; set; }
        public bool Transparent { get; set; }
        public int ForeThemeColorIndex { get; set; } = -1;
        public int BackThemeColorIndex { get; set; } = -1;
        /// <summary>Other properties that were read, by name.</summary>
        public Dictionary<string, object> More { get; } = new Dictionary<string, object>(StringComparer.OrdinalIgnoreCase);

        public bool HasText => Type == DesignTypes.Label || Type == DesignTypes.Button || Type == DesignTypes.Toggle || Type == DesignTypes.TextBox || Type == DesignTypes.ComboBox || Type == DesignTypes.ListBox;
        public override string ToString() => Name;
    }

    public sealed class DesignSection
    {
        public int Index { get; set; }
        public int Height { get; set; }
        public int? BackColor { get; set; }
        public Dictionary<string, object> More { get; } = new Dictionary<string, object>(StringComparer.OrdinalIgnoreCase);
        public int BackThemeColorIndex { get; set; } = -1;
    }

    public sealed class DesignObject
    {
        public int Type { get; set; }
        public string Name { get; set; }
        public int Width { get; set; }
        /// <summary>0 single form, 1 continuous forms, 2 datasheet.</summary>
        public int DefaultView { get; set; }
        public List<DesignSection> Sections { get; } = new List<DesignSection>();
        public List<DesignControl> Controls { get; } = new List<DesignControl>();
        public string Title => (Type == 2 ? "Form " : "Report ") + Name;
        public DesignSection Section(int index) => Sections.FirstOrDefault(section => section.Index == index);
    }

    public static class DesignTypes
    {
        public const int Label = 100, Rectangle = 101, Line = 102, Image = 103, Button = 104, OptionButton = 105, CheckBox = 106, OptionGroup = 107, TextBox = 109, ListBox = 110, ComboBox = 111, Subform = 112, Toggle = 122, Tab = 123, Page = 124;

        /// <summary>Controls that may lie under or around others.</summary>
        public static bool IsContainer(int type) => type == Rectangle || type == Line || type == Image || type == OptionGroup || type == Tab || type == Page;
        public static bool IsClickable(int type) => type == Button || type == Toggle || type == CheckBox || type == OptionButton;
    }

    public enum DesignSeverity { Problem, Advice }

    public sealed class DesignFinding
    {
        public DesignSeverity Severity { get; set; }
        public string Control { get; set; }
        public string Text { get; set; }
        public override string ToString() => (Control == null ? string.Empty : Control + ": ") + Text;
    }

    /// <summary>Checks of the layout that a user would notice: overlapping, cut off, unreadable, too small.</summary>
    public static class DesignChecks
    {
        private const int Pixel = 15;

        /// <summary>The contrast of two RGB colours after WCAG 2 (1 to 21).</summary>
        public static double Contrast(int a, int b)
        {
            double Light(int rgb)
            {
                double Channel(int value) { var c = value / 255.0; return c <= 0.03928 ? c / 12.92 : Math.Pow((c + 0.055) / 1.055, 2.4); }
                return 0.2126 * Channel(rgb >> 16 & 255) + 0.7152 * Channel(rgb >> 8 & 255) + 0.0722 * Channel(rgb & 255);
            }
            double x = Light(a), y = Light(b);
            return (Math.Max(x, y) + 0.05) / (Math.Min(x, y) + 0.05);
        }

        /// <param name="measure">The width of a text in twips for font name and size; null leaves out the check of cut-off captions.</param>
        public static IReadOnlyList<DesignFinding> Find(DesignObject item, Func<string, string, double, bool, int> measure = null)
        {
            var findings = new List<DesignFinding>();
            void Add(DesignSeverity severity, string control, string text) => findings.Add(new DesignFinding { Severity = severity, Control = control, Text = text });
            var visible = item.Controls.Where(c => c.Visible && c.Width > 0 && c.Height > 0).ToList();

            var solid = visible.Where(c => !DesignTypes.IsContainer(c.Type)).ToList();
            for (var i = 0; i < solid.Count; i++)
            {
                for (var j = i + 1; j < solid.Count; j++)
                {
                    DesignControl a = solid[i], b = solid[j];
                    if (a.Section != b.Section || a.Page != b.Page) continue;
                    var width = Math.Min(a.Left + a.Width, b.Left + b.Width) - Math.Max(a.Left, b.Left);
                    var height = Math.Min(a.Top + a.Height, b.Top + b.Height) - Math.Max(a.Top, b.Top);
                    if (width > 2 * Pixel && height > 2 * Pixel) Add(DesignSeverity.Problem, a.Name, $"overlaps {b.Name}.");
                }
            }

            foreach (var control in visible)
            {
                var section = item.Section(control.Section);
                if (item.Width > 0 && control.Left + control.Width > item.Width + Pixel) Add(DesignSeverity.Problem, control.Name, "reaches beyond the right edge of the " + (item.Type == 2 ? "form." : "report."));
                if (section != null && section.Height > 0 && control.Top + control.Height > section.Height + Pixel) Add(DesignSeverity.Problem, control.Name, "reaches beyond the bottom of its section.");
                if (DesignTypes.IsClickable(control.Type) && control.Type != DesignTypes.CheckBox && control.Type != DesignTypes.OptionButton && (control.Height < 20 * Pixel || control.Width < 20 * Pixel)) Add(DesignSeverity.Advice, control.Name, "is small to click (less than 20 pixels).");
                if (control.HasText && control.FontSize > 0 && control.FontSize < 8) Add(DesignSeverity.Advice, control.Name, $"has a small font ({control.FontSize} pt).");

                var back = control.Transparent ? section?.BackColor : control.BackColor;
                if (control.HasText && control.ForeColor is int fore && back is int under)
                {
                    var large = control.FontSize >= 18 || control.FontSize >= 14 && control.FontBold;
                    var ratio = Contrast(fore, under);
                    if (ratio < (large ? 3 : 4.5)) Add(DesignSeverity.Problem, control.Name, $"is hard to read: contrast {ratio:0.0} : 1, at least {(large ? 3 : 4.5)} : 1 is needed.");
                }

                var caption = (control.Caption ?? string.Empty).Replace("&&", "\u0001").Replace("&", "").Replace("\u0001", "&");
                if (measure != null && (control.Type == DesignTypes.Label || control.Type == DesignTypes.Button || control.Type == DesignTypes.Toggle) && caption.Length > 0 && control.FontName != null && control.FontSize > 0)
                {
                    var text = measure(caption, control.FontName, control.FontSize, control.FontBold);
                    var line = (int)(control.FontSize * 20 * 1.25);
                    var lines = Math.Max(1, control.Height / Math.Max(1, line));
                    var room = (control.Width - (control.Type == DesignTypes.Label ? 4 : 10) * Pixel) * lines;
                    if (text > room + 2 * Pixel) Add(DesignSeverity.Problem, control.Name, $"the caption '{caption}' does not fit; make it {(text / lines - control.Width) / Pixel + 12} pixels wider.");
                }
            }

            var fonts = visible.Where(c => c.HasText && c.FontName != null).Select(c => c.FontName).Distinct(StringComparer.OrdinalIgnoreCase).ToList();
            if (fonts.Count > 2) Add(DesignSeverity.Advice, null, $"uses {fonts.Count} fonts ({string.Join(", ", fonts)}); one or two look calmer.");
            var fixedColours = visible.Count(c => c.HasText && c.ForeThemeColorIndex < 0 && c.BackThemeColorIndex < 0);
            if (fixedColours > 0) Add(DesignSeverity.Advice, null, $"{fixedColours} controls have fixed colours and do not follow the theme ('Style Forms' changes that).");
            return findings;
        }
    }

    public sealed class StyleOptions
    {
        public string FontName { get; set; } = "Segoe UI";
        /// <summary>0 keeps the sizes.</summary>
        public double FontSize { get; set; }
        /// <summary>Texts of 14 pt and more (titles) keep their size.</summary>
        public bool KeepHeadings { get; set; } = true;
        public bool ThemeColours { get; set; } = true;
        public bool ModernButtons { get; set; } = true;
        public bool HeaderBand { get; set; } = true;
        public bool AlternateRows { get; set; } = true;
    }

    public sealed class StyleChange
    {
        /// <summary>The control, or null for the form or report itself, or "Section n".</summary>
        public string Target { get; set; }
        public string Property { get; set; }
        public object Value { get; set; }
        public override string ToString() => $"{Target ?? "(itself)"}.{Property} = {Value}";
    }

    /// <summary>What a modern style changes. Theme colours: 0 text, 1 background, 2 text 2, 3 background 2, 4 to 9 accent 1 to 6.</summary>
    public static class DesignStyle
    {
        public const string SectionPrefix = "Section ";
        private const int Text = 0, Background = 1, Accent = 4;

        public static IReadOnlyList<StyleChange> Plan(DesignObject item, StyleOptions options)
        {
            var changes = new List<StyleChange>();
            void Set(string target, string property, object value, object now = null)
            {
                if (now == null || !Equals(Convert.ToString(now), Convert.ToString(value))) changes.Add(new StyleChange { Target = target, Property = property, Value = value });
            }
            object Now(DesignControl control, string property) => control.More.TryGetValue(property, out var value) ? value : null;
            object SectionNow(DesignSection section, string property) => section.More.TryGetValue(property, out var value) ? value : null;
            void Control(DesignControl control, string property, object value) => Set(control.Name, property, value, Now(control, property));
            var header = item.Section(1);
            var band = options.HeaderBand && options.ThemeColours && header != null && header.Height > 0;

            foreach (var section in item.Sections)
            {
                if (!options.ThemeColours) continue;
                var colour = band && section.Index == 1 ? Accent : Background;
                Set(SectionPrefix + section.Index, "BackThemeColorIndex", colour, section.BackThemeColorIndex);
                Set(SectionPrefix + section.Index, "BackTint", 100, SectionNow(section, "BackTint"));
                Set(SectionPrefix + section.Index, "BackShade", colour == Background && section.Index != 0 ? 95 : 100, SectionNow(section, "BackShade"));
            }
            if (options.AlternateRows && options.ThemeColours && item.Type == 2 && item.DefaultView == 1)
            {
                var detail = item.Section(0);
                Set(SectionPrefix + "0", "AlternateBackThemeColorIndex", Background, detail == null ? null : SectionNow(detail, "AlternateBackThemeColorIndex"));
                Set(SectionPrefix + "0", "AlternateBackShade", 95, detail == null ? null : SectionNow(detail, "AlternateBackShade"));
            }

            foreach (var control in item.Controls)
            {
                var inBand = band && control.Section == 1;
                var button = control.Type == DesignTypes.Button || control.Type == DesignTypes.Toggle;
                if (control.HasText || control.Type == DesignTypes.Tab || control.Type == DesignTypes.OptionGroup)
                {
                    if (!string.IsNullOrEmpty(options.FontName)) Set(control.Name, "FontName", options.FontName, control.FontName);
                    if (options.FontSize > 0 && (!options.KeepHeadings || control.FontSize < 14)) Set(control.Name, "FontSize", options.FontSize, control.FontSize);
                }
                if (!options.ThemeColours) continue;
                if (button && options.ModernButtons)
                {
                    Set(control.Name, "UseTheme", true, Now(control, "UseTheme"));
                    Set(control.Name, "Shape", 1, Now(control, "Shape"));
                    foreach (var effect in new[] { "Bevel", "Glow", "Shadow", "SoftEdges" }) Set(control.Name, effect, 0, Now(control, effect));
                    Set(control.Name, "BorderStyle", 0, Now(control, "BorderStyle"));
                    Set(control.Name, "BackThemeColorIndex", inBand ? Background : Accent, control.BackThemeColorIndex);
                    Control(control, "BackTint", 100);
                    Control(control, "BackShade", 100);
                    Set(control.Name, "ForeThemeColorIndex", inBand ? Accent : Background, control.ForeThemeColorIndex);
                    Control(control, "ForeTint", 100);
                    Control(control, "HoverThemeColorIndex", inBand ? Background : Accent);
                    Control(control, "HoverTint", inBand ? 90 : 80);
                    Control(control, "PressedThemeColorIndex", inBand ? Background : Accent);
                    Control(control, "PressedShade", inBand ? 90 : 75);
                    Control(control, "HoverForeThemeColorIndex", inBand ? Accent : Background);
                    Control(control, "PressedForeThemeColorIndex", inBand ? Accent : Background);
                }
                else if (control.Type == DesignTypes.Label)
                {
                    Set(control.Name, "ForeThemeColorIndex", inBand ? Background : Text, control.ForeThemeColorIndex);
                    Control(control, "ForeTint", inBand ? 100 : 75);
                }
                else if (control.Type == DesignTypes.TextBox || control.Type == DesignTypes.ComboBox || control.Type == DesignTypes.ListBox)
                {
                    Set(control.Name, "ForeThemeColorIndex", inBand ? Background : Text, control.ForeThemeColorIndex);
                    Control(control, "ForeTint", inBand ? 100 : 85);
                    if (!control.Transparent) Set(control.Name, "BackThemeColorIndex", Background, control.BackThemeColorIndex);
                    Control(control, "BorderThemeColorIndex", Text);
                    Control(control, "BorderTint", 35);
                }
            }
            return changes;
        }

        /// <summary>A short summary for the preview.</summary>
        public static string Describe(IReadOnlyList<StyleChange> changes)
        {
            if (changes.Count == 0) return "nothing to change";
            var controls = changes.Where(c => c.Target != null && !c.Target.StartsWith(SectionPrefix)).Select(c => c.Target).Distinct().Count();
            var parts = new List<string> { $"{controls} controls" };
            if (changes.Any(c => c.Property == "FontName")) parts.Add("font");
            if (changes.Any(c => c.Property == "UseTheme")) parts.Add("modern buttons");
            if (changes.Any(c => c.Property.EndsWith("ThemeColorIndex"))) parts.Add("theme colours");
            if (changes.Any(c => c.Property == "AlternateBackThemeColorIndex")) parts.Add("alternating rows");
            return string.Join(", ", parts);
        }
    }
}
