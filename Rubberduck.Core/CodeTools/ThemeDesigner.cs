using System;
using System.Collections.Generic;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.IO.Abstractions;
using System.Linq;
using System.Windows.Forms;

namespace Rubberduck.CodeTools
{
    /// <summary>Makes an Office theme: colours, fonts, a preview of a form, and the contrast of the colours read together.</summary>
    internal sealed class ThemeDesignerForm : ToolForm
    {
        private readonly IFileSystem _files;
        private OfficeTheme _theme = OfficeTheme.Presets[0].Copy();
        private readonly ComboBox _preset = new ComboBox { DropDownStyle = ComboBoxStyle.DropDownList, Width = 200, AccessibleName = "Start from" };
        private readonly TextBox _name = new TextBox { Width = 200, AccessibleName = "Name of the theme" };
        private readonly Panel[] _swatches = new Panel[12];
        private readonly TextBox[] _codes = new TextBox[12];
        private readonly ComboBox[] _fonts = new ComboBox[4];
        private readonly Panel _preview = new Panel { Dock = DockStyle.Top, Height = 350, AccessibleName = "Preview" };
        private readonly ListView _checks = new ListView { View = View.Details, Dock = DockStyle.Fill, FullRowSelect = true, AccessibleName = "Contrast" };
        private bool _loading;

        private readonly Func<AiSettings> _aiSettings;
        private readonly Action<AiSettings> _saveAiSettings;
        private readonly Action _editAiSettings;
        private readonly TextBox _reasons = new TextBox { Multiline = true, ReadOnly = true, ScrollBars = ScrollBars.Vertical, Dock = DockStyle.Bottom, Height = 0, AccessibleName = "Why these colours" };
        private string _lastDescription;

        public ThemeDesignerForm(IFileSystem files, Func<AiSettings> aiSettings = null, Action<AiSettings> saveAiSettings = null, Action editAiSettings = null)
        {
            _files = files;
            _aiSettings = aiSettings;
            _saveAiSettings = saveAiSettings;
            _editAiSettings = editAiSettings;
            Text = "Rubberduck - Theme Designer";
            Size = new Size(1080, 760);
            ShowInTaskbar = false;
            MinimizeBox = false;
            var installed = FontFamily.Families.Select(f => f.Name).Cast<object>().ToArray();

            Button Command(string text, Action action)
            {
                var button = new Button { Text = text };
                button.Click += (s, e) => action();
                return button;
            }
            _preset.Items.AddRange(OfficeTheme.Presets.Select(t => (object)t.Name).ToArray());
            var top = new FlowLayoutPanel { Dock = DockStyle.Top, AutoSize = true, Padding = new Padding(0, 0, 0, 8) };
            top.Controls.AddRange(new Control[] { new Label { Text = "Start from", AutoSize = true, Margin = new Padding(3, 8, 3, 0) }, _preset, Command("From a Colour...", FromColour), Command("Describe (AI)...", Describe), Command("Open .thmx...", OpenFile),
                new Label { Text = "Name", AutoSize = true, Margin = new Padding(16, 8, 3, 0) }, _name });

            var table = new TableLayoutPanel { Dock = DockStyle.Left, Width = 390, ColumnCount = 3, AutoScroll = true, Padding = new Padding(0, 0, 12, 0) };
            table.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 44));
            table.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 160));
            table.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));
            for (var i = 0; i < 12; i++)
            {
                var slot = i;
                _swatches[i] = new Panel { Width = 34, Height = 24, BorderStyle = BorderStyle.FixedSingle, Cursor = Cursors.Hand, AccessibleName = OfficeTheme.Slots[i].Title + " colour (click to choose)", Margin = new Padding(3, 3, 3, 3) };
                _swatches[i].Click += (s, e) => Pick(slot);
                _codes[i] = new TextBox { Width = 90, AccessibleName = OfficeTheme.Slots[i].Title, MaxLength = 7 };
                _codes[i].TextChanged += (s, e) => Code(slot);
                table.Controls.Add(_swatches[i], 0, i);
                table.Controls.Add(new Label { Text = OfficeTheme.Slots[i].Title + (i < 2 ? " (main)" : string.Empty), AutoSize = true, Margin = new Padding(3, 7, 3, 0) }, 1, i);
                table.Controls.Add(_codes[i], 2, i);
            }
            var titles = new[] { "Headings", "Body text", "Arabic headings", "Arabic body text" };
            for (var i = 0; i < 4; i++)
            {
                _fonts[i] = new ComboBox { Width = 170, AccessibleName = titles[i] + " font", AutoCompleteMode = AutoCompleteMode.Suggest, AutoCompleteSource = AutoCompleteSource.ListItems, MaxDropDownItems = 25 };
                _fonts[i].Items.AddRange(installed);
                _fonts[i].TextChanged += (s, e) => Fonts();
                table.Controls.Add(new Label { Text = titles[i], AutoSize = true, Margin = new Padding(3, i == 0 ? 18 : 7, 3, 0) }, 0, 12 + i);
                table.SetColumnSpan(table.GetControlFromPosition(0, 12 + i), 2);
                table.Controls.Add(_fonts[i], 2, 12 + i);
            }

            _checks.Columns.Add("Read together", 330);
            _checks.Columns.Add("Contrast", 90);
            _checks.Columns.Add("Needed", 90);
            var right = new Panel { Dock = DockStyle.Fill };
            right.Controls.Add(_checks);
            right.Controls.Add(_reasons);
            right.Controls.Add(new Label { Text = "Contrast after WCAG: 4.5 : 1 for text, 3 : 1 for parts of controls.", Dock = DockStyle.Top, AutoSize = true, Padding = new Padding(0, 8, 0, 4) });
            right.Controls.Add(_preview);

            var close = new Button { Text = "Close", DialogResult = DialogResult.Cancel };
            var buttons = new FlowLayoutPanel { Dock = DockStyle.Bottom, AutoSize = true, FlowDirection = FlowDirection.RightToLeft };
            buttons.Controls.AddRange(new Control[] { close, Command("Save Theme...", SaveFile) });
            Controls.Add(right);
            Controls.Add(table);
            Controls.Add(top);
            Controls.Add(buttons);
            CancelButton = close;

            _preset.SelectedIndexChanged += (s, e) => { if (!_loading && _preset.SelectedIndex >= 0) Show(OfficeTheme.Presets[_preset.SelectedIndex].Copy()); };
            _name.TextChanged += (s, e) => { if (!_loading) _theme.Name = _name.Text.Trim(); };
            _preview.Paint += (s, e) => Paint(e.Graphics);
            _preview.Resize += (s, e) => _preview.Invalidate();
            typeof(Panel).GetProperty("DoubleBuffered", System.Reflection.BindingFlags.Instance | System.Reflection.BindingFlags.NonPublic)?.SetValue(_preview, true);
            _loading = true;
            _preset.SelectedIndex = 0;
            _loading = false;
            Show(_theme);
        }

        private void Show(OfficeTheme theme)
        {
            _theme = theme;
            _loading = true;
            _name.Text = theme.Name;
            for (var i = 0; i < 12; i++) _codes[i].Text = "#" + theme.Colors[i].ToString("X6");
            var fonts = new[] { theme.HeadingFont, theme.BodyFont, theme.HeadingScriptFont, theme.BodyScriptFont };
            for (var i = 0; i < 4; i++) _fonts[i].Text = fonts[i];
            _loading = false;
            Refresh();
        }

        private new void Refresh()
        {
            for (var i = 0; i < 12; i++) _swatches[i].BackColor = Color.FromArgb(_theme.Colors[i] | unchecked((int)0xFF000000));
            _checks.BeginUpdate();
            _checks.Items.Clear();
            foreach (var (pair, ratio, needed) in _theme.Checks())
            {
                _checks.Items.Add(new ListViewItem(new[] { pair, ratio.ToString("0.0") + " : 1", needed.ToString("0.0") + " : 1" }) { ForeColor = ratio < needed ? Color.Firebrick : SystemColors.WindowText, Text = (ratio < needed ? "✗  " : "✓  ") + pair });
            }
            _checks.EndUpdate();
            _preview.Invalidate();
        }

        private void Code(int slot)
        {
            if (_loading) return;
            var text = _codes[slot].Text.Trim().TrimStart('#');
            if (text.Length != 6 || !int.TryParse(text, System.Globalization.NumberStyles.HexNumber, null, out var rgb)) return;
            _theme.Colors[slot] = rgb;
            Refresh();
        }

        private void Pick(int slot)
        {
            using (var dialog = new ColorDialog { FullOpen = true, Color = Color.FromArgb(_theme.Colors[slot] | unchecked((int)0xFF000000)), CustomColors = _theme.Colors.Select(c => (c & 0xFF) << 16 | c & 0xFF00 | c >> 16 & 0xFF).ToArray() })
            {
                if (dialog.ShowDialog(this) != DialogResult.OK) return;
                _codes[slot].Text = "#" + (dialog.Color.ToArgb() & 0xFFFFFF).ToString("X6");
            }
        }

        private void Fonts()
        {
            if (_loading) return;
            string Font(int i, string old) => _fonts[i].Text.Trim().Length > 0 ? _fonts[i].Text.Trim() : old;
            _theme.HeadingFont = Font(0, _theme.HeadingFont);
            _theme.BodyFont = Font(1, _theme.BodyFont);
            _theme.HeadingScriptFont = Font(2, _theme.HeadingScriptFont);
            _theme.BodyScriptFont = Font(3, _theme.BodyScriptFont);
            _preview.Invalidate();
        }

        private void FromColour()
        {
            using (var dialog = new ColorDialog { FullOpen = true, Color = Color.FromArgb(_theme.Colors[4] | unchecked((int)0xFF000000)) })
            {
                if (dialog.ShowDialog(this) != DialogResult.OK) return;
                var theme = OfficeTheme.FromBrand(dialog.Color.ToArgb() & 0xFFFFFF);
                theme.HeadingFont = _theme.HeadingFont;
                theme.BodyFont = _theme.BodyFont;
                theme.HeadingScriptFont = _theme.HeadingScriptFont;
                theme.BodyScriptFont = _theme.BodyScriptFont;
                Show(theme);
            }
        }

        private void Describe()
        {
            if (_aiSettings == null) return;
            var settings = _aiSettings();
            if (settings.Problem != null)
            {
                if (MessageBox.Show(this, settings.Problem + "\r\n\r\nOpen the AI settings?", Text, MessageBoxButtons.YesNo, MessageBoxIcon.Information) != DialogResult.Yes) return;
                _editAiSettings?.Invoke();
                settings = _aiSettings();
                if (settings.Problem != null) return;
            }
            var installed = new HashSet<string>(FontFamily.Families.Select(f => f.Name), StringComparer.OrdinalIgnoreCase);
            using (var form = new DescribeThemeForm(settings, _saveAiSettings, _theme.Copy(), installed.Contains, _lastDescription))
            {
                var result = form.ShowDialog(this);
                _lastDescription = form.Description;
                if (result != DialogResult.OK) return;
                Show(form.Theme);
                _reasons.Height = 90;
                _reasons.Text = "AI: " + form.Reasons + (form.Notes.Count > 0 ? "\r\n\r\nChanged by Rubberduck: " + string.Join(" ", form.Notes) : string.Empty) + "\r\n\r\nAI can be wrong: look at the preview before saving.";
            }
        }

        private static string ThemeFolder()
        {
            // Office lists the themes of this folder under 'Custom' in Access, Excel, Word and PowerPoint.
            return System.IO.Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.ApplicationData), "Microsoft", "Templates", "Document Themes");
        }

        private void OpenFile()
        {
            using (var dialog = new OpenFileDialog { Filter = "Office theme (*.thmx)|*.thmx", InitialDirectory = ThemeFolder() })
            {
                if (dialog.ShowDialog(this) != DialogResult.OK) return;
                try { Show(OfficeTheme.Load(_files, dialog.FileName)); }
                catch (Exception e) when (e is InvalidOperationException || e is System.Xml.XmlException || e is System.IO.IOException || e is UnauthorizedAccessException)
                {
                    MessageBox.Show(this, "The theme cannot be read: " + e.Message, Text, MessageBoxButtons.OK, MessageBoxIcon.Warning);
                }
            }
        }

        private void SaveFile()
        {
            var bad = _theme.Checks().Count(c => c.Ratio < c.Needed);
            if (bad > 0 && MessageBox.Show(this, $"{bad} pairs of colours are hard to read together. Save anyway?", Text, MessageBoxButtons.YesNo, MessageBoxIcon.Warning, MessageBoxDefaultButton.Button2) != DialogResult.Yes) return;
            _files.Directory.CreateDirectory(ThemeFolder());
            using (var dialog = new SaveFileDialog { Filter = "Office theme (*.thmx)|*.thmx", InitialDirectory = ThemeFolder(), FileName = AccessObjectText.FileName(_theme.Name) + ".thmx" })
            {
                if (dialog.ShowDialog(this) != DialogResult.OK) return;
                _theme.Save(_files, dialog.FileName);
                var office = string.Equals(_files.Path.GetDirectoryName(dialog.FileName).TrimEnd('\\'), ThemeFolder(), StringComparison.OrdinalIgnoreCase);
                MessageBox.Show(this, (office ? "Saved. Office lists it under Custom.\r\n\r\n" : "Saved.\r\n\r\n") +
                    "To use it in Access: open a form in design view, then Form Design > Themes > " + (office ? $"'{_theme.Name}'" : "Browse for Themes") + ". Every form and report of the database takes it.\r\n\r\n" +
                    "Only colours from the theme follow it: 'Style Forms and Reports' with 'Theme colours' changes fixed colours to theme colours.", Text);
            }
        }

        // A form as the styling makes it, in the colours and fonts of the theme.
        private void Paint(Graphics g)
        {
            g.SmoothingMode = SmoothingMode.AntiAlias;
            Color C(int rgb) => Color.FromArgb(rgb | unchecked((int)0xFF000000));
            int[] c = _theme.Colors;
            var area = new Rectangle(0, 0, _preview.Width - 1, _preview.Height - 1);
            using (var back = new SolidBrush(C(c[1]))) g.FillRectangle(back, area);
            Font Make(string name, float size, FontStyle style = FontStyle.Regular)
            {
                try { return new Font(name, size, style); }
                catch (ArgumentException) { return new Font(SystemFonts.MessageBoxFont.FontFamily, size, style); }
            }
            using (var heading = Make(_theme.HeadingFont, 15))
            using (var body = Make(_theme.BodyFont, 10))
            using (var arabic = Make(_theme.BodyScriptFont, 10))
            using (var arabicHeading = Make(_theme.HeadingScriptFont, 13))
            {
                using (var band = new SolidBrush(C(c[4]))) g.FillRectangle(band, 0, 0, area.Width + 1, 54);
                TextRenderer.DrawText(g, "Customers", heading, new Point(16, 13), C(c[1]));
                TextRenderer.DrawText(g, "العملاء", arabicHeading, new Rectangle(area.Width - 230, 14, 210, 30), C(c[1]), TextFormatFlags.Right | TextFormatFlags.RightToLeft);
                var label = C(OfficeTheme.Adjust(c[0], c[1] > 0x808080 ? 0.25 : -0.15));
                var border = C(OfficeTheme.Adjust(c[0], c[1] > 0x808080 ? 0.65 : -0.6));
                var y = 70;
                foreach (var (caption, value) in new[] { ("Name", "Lina Haddad"), ("City", "Amman") })
                {
                    TextRenderer.DrawText(g, caption, body, new Point(16, y + 4), label);
                    var box = new Rectangle(110, y, 220, 26);
                    using (var fill = new SolidBrush(C(c[1]))) g.FillRectangle(fill, box);
                    using (var pen = new Pen(border)) g.DrawRectangle(pen, box);
                    TextRenderer.DrawText(g, value, body, new Point(116, y + 4), C(c[0]));
                    y += 36;
                }
                TextRenderer.DrawText(g, "الاسم: لينا حداد", arabic, new Rectangle(area.Width - 230, 74, 210, 24), C(c[0]), TextFormatFlags.Right | TextFormatFlags.RightToLeft);
                Button(g, new Rectangle(110, y + 4, 110, 32), C(c[4]), C(c[1]), "Save", body);
                Button(g, new Rectangle(230, y + 4, 100, 32), C(c[1]), C(c[4]), "Cancel", body, C(c[4]));
                TextRenderer.DrawText(g, "Open the report", body, new Point(350, y + 11), C(c[10]));
                y += 52;
                var alternate = C(OfficeTheme.Adjust(c[1], c[1] > 0x808080 ? -0.05 : 0.08));
                for (var row = 0; row < 3; row++)
                {
                    using (var fill = new SolidBrush(row % 2 == 1 ? alternate : C(c[1]))) g.FillRectangle(fill, 16, y, area.Width - 32, 26);
                    TextRenderer.DrawText(g, new[] { "Omar Saleh      Irbid", "Sara Nasser      Zarqa", "Ali Haddad       Aqaba" }[row], body, new Point(22, y + 5), C(c[0]));
                    y += 26;
                }
                y += 12;
                var width = (area.Width - 32) / 6;
                for (var i = 0; i < 6; i++)
                {
                    using (var fill = new SolidBrush(C(c[4 + i]))) g.FillRectangle(fill, 16 + i * width, y, width - 6, 22);
                }
                using (var text2 = new SolidBrush(C(c[3]))) g.FillRectangle(text2, 16, y + 30, area.Width - 32, 26);
                TextRenderer.DrawText(g, "Text 2 on Background 2", body, new Point(22, y + 35), C(c[2]));
            }
            using (var frame = new Pen(SystemColors.ControlDark)) g.DrawRectangle(frame, area);
        }

        private static void Button(Graphics g, Rectangle box, Color fill, Color text, string caption, Font font, Color? border = null)
        {
            using (var path = new GraphicsPath())
            {
                const int r = 8;
                path.AddArc(box.X, box.Y, r, r, 180, 90);
                path.AddArc(box.Right - r, box.Y, r, r, 270, 90);
                path.AddArc(box.Right - r, box.Bottom - r, r, r, 0, 90);
                path.AddArc(box.X, box.Bottom - r, r, r, 90, 90);
                path.CloseFigure();
                using (var brush = new SolidBrush(fill)) g.FillPath(brush, path);
                if (border is Color line) using (var pen = new Pen(line)) g.DrawPath(pen, path);
            }
            TextRenderer.DrawText(g, caption, font, box, text, TextFormatFlags.HorizontalCenter | TextFormatFlags.VerticalCenter);
        }
    }
}
