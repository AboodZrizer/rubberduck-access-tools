using System;
using System.Collections.Generic;
using System.Drawing;
using System.IO.Abstractions;
using System.Linq;
using System.Runtime.InteropServices;
using System.Windows.Forms;
using Rubberduck.UI.Progress;
using Rubberduck.VBEditor.SafeComWrappers.Abstract;

namespace Rubberduck.CodeTools
{
    internal sealed partial class AccessApplication
    {
        private static readonly string[] MoreProperties = { "UseTheme", "Shape", "Bevel", "Glow", "Shadow", "SoftEdges", "BorderStyle", "BackTint", "BackShade", "ForeTint", "HoverThemeColorIndex", "HoverTint", "PressedThemeColorIndex", "PressedShade", "HoverForeThemeColorIndex", "PressedForeThemeColorIndex", "BorderThemeColorIndex", "BorderTint" };
        private static readonly string[] SectionProperties = { "BackTint", "BackShade", "AlternateBackThemeColorIndex", "AlternateBackShade" };

        [DllImport("user32.dll")] private static extern int GetSysColor(int index);

        /// <summary>An Access colour (BGR, or a system colour) as RGB; null when there is none.</summary>
        internal static int? Rgb(object value)
        {
            if (value == null || value is DBNull) return null;
            var colour = Convert.ToInt64(value);
            if (colour < 0) colour = GetSysColor((int)(colour & 0xFF));
            return (int)((colour & 0xFF) << 16 | colour & 0xFF00 | (colour >> 16) & 0xFF);
        }

        /// <summary>Opens a closed form or report in hidden design view for the action, and closes it; changes are saved when the action returns true.</summary>
        private T InDesign<T>(int type, string name, Func<ComScope, object, T> action, Func<T, bool> save)
        {
            using (var com = new ComScope())
            {
                var item = com.Get(com.Get(com.Get(Application, "CurrentProject"), type == 2 ? "AllForms" : "AllReports"), "Item", name);
                if (Convert.ToBoolean(com.Get(item, "IsLoaded"))) throw new InvalidOperationException($"Close '{name}' first.");
                var command = com.Get(Application, "DoCmd");
                var missing = Type.Missing;
                if (type == 2) com.Call(command, "OpenForm", name, 1, missing, missing, missing, 1);
                else com.Call(command, "OpenReport", name, 1, missing, missing, 1);
                var result = default(T);
                try
                {
                    result = action(com, com.Get(com.Get(Application, type == 2 ? "Forms" : "Reports"), "Item", name));
                }
                finally
                {
                    com.Call(command, "Close", type, name, result != null && save(result) ? 1 : 2);
                }
                return result;
            }
        }

        private static object Value(ComScope com, object target, string property)
        {
            try { return com.Get(target, property); }
            catch (Exception e) when (e is COMException || e is MissingMemberException || e is ArgumentException) { return null; }
        }

        /// <summary>The layout of a closed form or report.</summary>
        public DesignObject Design(int type, string name) => InDesign(type, name, (com, target) =>
        {
            var item = new DesignObject { Type = type, Name = name, Width = Convert.ToInt32(com.Get(target, "Width")), DefaultView = type == 2 ? Convert.ToInt32(Value(com, target, "DefaultView") ?? 0) : 0 };
            for (var index = 0; index < 25; index++)
            {
                object section;
                try { section = com.Get(target, "Section", index); }
                catch (Exception e) when (e is COMException || e is ArgumentException) { if (index < 5) continue; break; }
                item.Sections.Add(new DesignSection { Index = index, Height = Convert.ToInt32(com.Get(section, "Height")), BackColor = Rgb(Value(com, section, "BackColor")), BackThemeColorIndex = Convert.ToInt32(Value(com, section, "BackThemeColorIndex") ?? -1) });
                foreach (var property in SectionProperties) if (Value(com, section, property) is object value) item.Sections.Last().More[property] = value;
            }
            foreach (var control in com.Items(com.Get(target, "Controls")))
            {
                var parent = Value(com, control, "Parent");
                var design = new DesignControl
                {
                    Name = com.Text(control, "Name"), Type = Convert.ToInt32(com.Get(control, "ControlType")), Section = Convert.ToInt32(Value(com, control, "Section") ?? 0),
                    Page = parent != null && Convert.ToInt32(Value(com, parent, "ControlType") ?? 0) == DesignTypes.Page ? com.Text(parent, "Name") : null,
                    Left = Convert.ToInt32(com.Get(control, "Left")), Top = Convert.ToInt32(com.Get(control, "Top")), Width = Convert.ToInt32(com.Get(control, "Width")), Height = Convert.ToInt32(com.Get(control, "Height")),
                    Visible = Convert.ToBoolean(Value(com, control, "Visible") ?? true), Caption = Convert.ToString(Value(com, control, "Caption")),
                    FontName = Convert.ToString(Value(com, control, "FontName")), FontSize = Convert.ToDouble(Value(com, control, "FontSize") ?? 0), FontBold = Convert.ToInt32(Value(com, control, "FontBold") ?? 0) != 0,
                    ForeColor = Rgb(Value(com, control, "ForeColor")), BackColor = Rgb(Value(com, control, "BackColor")), Transparent = Convert.ToInt32(Value(com, control, "BackStyle") ?? 1) == 0,
                    ForeThemeColorIndex = Convert.ToInt32(Value(com, control, "ForeThemeColorIndex") ?? -1), BackThemeColorIndex = Convert.ToInt32(Value(com, control, "BackThemeColorIndex") ?? -1)
                };
                if (design.FontName == string.Empty) design.FontName = null;
                foreach (var property in MoreProperties) if (Value(com, control, property) is object value) design.More[property] = value;
                item.Controls.Add(design);
            }
            return item;
        }, _ => false);

        /// <summary>Applies the changes to a closed form or report; returns those Access refused.</summary>
        public IReadOnlyList<string> ApplyDesign(int type, string name, IReadOnlyList<StyleChange> changes) => InDesign(type, name, (com, target) =>
        {
            var refused = new List<string>();
            var controls = com.Get(target, "Controls");
            foreach (var change in changes)
            {
                try
                {
                    var owner = change.Target == null ? target : change.Target.StartsWith(DesignStyle.SectionPrefix) ? com.Get(target, "Section", int.Parse(change.Target.Substring(DesignStyle.SectionPrefix.Length))) : com.Get(controls, "Item", change.Target);
                    com.Set(owner, change.Property, change.Value);
                }
                catch (Exception e) when (e is COMException || e is MissingMemberException || e is ArgumentException)
                {
                    refused.Add($"{change}: {e.Message}");
                }
            }
            return refused;
        }, refused => true);

        public void OpenInDesign(int type, string name)
        {
            using (var com = new ComScope())
            {
                var command = com.Get(Application, "DoCmd");
                if (type == 2) com.Call(command, "OpenForm", name, 1);
                else com.Call(command, "OpenReport", name, 1);
            }
        }
    }

    /// <summary>Checks and modern styling of forms and reports.</summary>
    public sealed class DesignToolSet : ICodeToolSet
    {
        private const string Group = "Design";
        private readonly IVBE _vbe;
        private readonly IProgressRunner _progress;
        private readonly IFileSystem _files;
        private readonly AccessApplication _access;

        private readonly AiToolSet _ai;

        public DesignToolSet(IVBE vbe, IProgressRunner progress, IFileSystem files, AiToolSet ai)
        {
            _ai = ai;
            _vbe = vbe;
            _progress = progress;
            _files = files;
            _access = new AccessApplication(vbe, files);
        }

        public IEnumerable<CodeTool> Tools()
        {
            if (!AccessApplication.IsHost) yield break;
            yield return new CodeTool(Group, "Check Design of Forms and Reports", Check);
            yield return new CodeTool(Group, "Style Forms and Reports...", Style);
            yield return new CodeTool(Group, "Undo Last Styling", Undo);
            yield return new CodeTool(Group, "Theme Designer...", () => { using (var form = new ThemeDesignerForm(_files, () => _ai.Settings, settings => _ai.Settings = settings, _ai.EditSettings)) form.ShowDialog(); });
        }

        /// <summary>The width of a text in twips.</summary>
        internal static int Measure(string text, string font, double size, bool bold)
        {
            using (var typeface = new Font(font, (float)size, bold ? FontStyle.Bold : FontStyle.Regular, GraphicsUnit.Point))
            using (var graphics = Graphics.FromHwnd(IntPtr.Zero))
            {
                var pixels = TextRenderer.MeasureText(graphics, text, typeface, new Size(int.MaxValue, int.MaxValue), TextFormatFlags.NoPadding | TextFormatFlags.SingleLine).Width;
                return (int)(pixels * 1440 / graphics.DpiX);
            }
        }

        private List<(int Type, string Name)> Closed(out List<string> open)
        {
            var objects = _access.Objects().Where(o => o.Type == 2 || o.Type == 3).Select(o => (o.Type, o.Name)).ToList();
            open = new AppRenamer(_access, _files).OpenObjects().ToList();
            var opened = open;
            return objects.Where(o => !opened.Contains(o.Name, StringComparer.OrdinalIgnoreCase)).ToList();
        }

        private List<DesignObject> Read(IReadOnlyList<(int Type, string Name)> objects, List<string> failed)
        {
            var designs = new List<DesignObject>();
            _progress.Run("Rubberduck - Reading Forms and Reports", objects.Count, progress =>
            {
                for (var i = 0; i < objects.Count && !progress.CancellationRequested; i++)
                {
                    progress.Report(i, objects[i].Name);
                    try { designs.Add(_access.Design(objects[i].Type, objects[i].Name)); }
                    catch (Exception e) when (e is COMException || e is InvalidOperationException) { failed.Add($"{objects[i].Name}: {e.Message}"); }
                }
            });
            return designs;
        }

        private void Check()
        {
            var objects = Closed(out var open);
            if (objects.Count == 0 && open.Count == 0) throw new InvalidOperationException("The database has no forms or reports.");
            var failed = new List<string>();
            var designs = Read(objects, failed);
            var results = designs.Select(design => (Design: design, Findings: DesignChecks.Find(design, Measure))).Where(r => r.Findings.Count > 0).ToList();
            var form = new TreeForm("Design of Forms and Reports");
            var problems = results.Sum(r => r.Findings.Count(f => f.Severity == DesignSeverity.Problem));
            form.AddRoot(results.Count == 0 ? "Nothing found" : $"{problems} problems, {results.Sum(r => r.Findings.Count) - problems} advices (double-click opens the design)", () => results.Select(r =>
                new TreeForm.Item($"{r.Design.Title} ({r.Findings.Count})", () => r.Findings.OrderBy(f => f.Severity).Select(f => new TreeForm.Item((f.Severity == DesignSeverity.Problem ? "Problem: " : "Advice: ") + f, null, () => _access.OpenInDesign(r.Design.Type, r.Design.Name))),
                    () => _access.OpenInDesign(r.Design.Type, r.Design.Name))));
            if (open.Count > 0 || failed.Count > 0) form.AddRoot("Not checked", () => open.Select(name => name + ": it is open").Concat(failed).Select(text => new TreeForm.Item(text, null, null)));
            form.Show();
        }

        private string Folder(string batch) => _files.Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), "Rubberduck", "History", "Styling", AccessObjectText.FileName(_files.Path.GetFileNameWithoutExtension(_access.DatabasePath)), batch);

        private void Style()
        {
            var objects = Closed(out var open);
            if (objects.Count == 0) throw new InvalidOperationException(open.Count > 0 ? "Close the forms and reports first: " + string.Join(", ", open) : "The database has no forms or reports.");
            var failed = new List<string>();
            var designs = Read(objects, failed);
            var options = new StyleOptions();
            var chosen = StyleForm.Ask(designs, options);
            if (chosen == null) return;
            var plans = chosen.Select(design => (Design: design, Changes: DesignStyle.Plan(design, options))).Where(plan => plan.Changes.Count > 0).ToList();
            if (plans.Count == 0) { MessageBox.Show("Everything already has this style.", "Rubberduck - Style"); return; }
            var folder = Folder(DateTime.Now.ToString("yyyyMMdd-HHmmss"));
            _files.Directory.CreateDirectory(folder);
            var refused = new List<string>();
            var done = 0;
            _progress.Run("Rubberduck - Styling", plans.Count, progress =>
            {
                foreach (var (design, changes) in plans)
                {
                    if (progress.CancellationRequested) break;
                    progress.Report(done, design.Name);
                    // The text before the change: Undo puts it back.
                    _files.File.WriteAllText(_files.Path.Combine(folder, $"{design.Type} {AccessObjectText.FileName(design.Name)}.txt"), _access.ObjectText(design.Type, design.Name));
                    refused.AddRange(_access.ApplyDesign(design.Type, design.Name, changes).Select(text => design.Name + "." + text));
                    done++;
                }
            });
            MessageBox.Show($"{done} forms and reports have the new style. 'Undo Last Styling' puts them back." + (refused.Count > 0 ? "\r\n\r\nAccess refused:\r\n" + string.Join("\r\n", refused.Take(15)) : "") + (open.Count > 0 ? "\r\n\r\nOpen, not changed: " + string.Join(", ", open) : ""), "Rubberduck - Style");
        }

        private void Undo()
        {
            var root = _files.Path.GetDirectoryName(Folder("x"));
            var last = _files.Directory.Exists(root) ? _files.Directory.GetDirectories(root).OrderBy(d => d, StringComparer.Ordinal).LastOrDefault() : null;
            if (last == null) throw new InvalidOperationException("Nothing was styled in this database.");
            var files = _files.Directory.GetFiles(last, "*.txt");
            var open = new AppRenamer(_access, _files).OpenObjects();
            if (open.Count > 0) throw new InvalidOperationException("Close the forms and reports first: " + string.Join(", ", open));
            if (MessageBox.Show($"Put back {files.Length} forms and reports as they were before the styling of {_files.Path.GetFileName(last)}? Changes made to them since then are lost.", "Rubberduck - Undo Styling", MessageBoxButtons.YesNo, MessageBoxIcon.Question, MessageBoxDefaultButton.Button2) != DialogResult.Yes) return;
            var failed = new List<string>();
            foreach (var file in files)
            {
                var name = _files.Path.GetFileNameWithoutExtension(file);
                var type = int.Parse(name.Substring(0, 1));
                try { _access.Import(type, AccessObjectText.ObjectName(name.Substring(2)), file); }
                catch (COMException e) { failed.Add($"{name.Substring(2)}: {e.Message}"); }
            }
            if (failed.Count == 0) _files.Directory.Move(last, last + " (undone)");
            MessageBox.Show(failed.Count == 0 ? $"{files.Length} forms and reports are back." : "Not put back:\r\n" + string.Join("\r\n", failed), "Rubberduck - Undo Styling");
        }
    }

    /// <summary>The options of the styling, the forms and reports to change, and what would change.</summary>
    internal static class StyleForm
    {
        public static IReadOnlyList<DesignObject> Ask(IReadOnlyList<DesignObject> designs, StyleOptions options)
        {
            using (var form = new ToolForm { Text = "Rubberduck - Style Forms and Reports", Size = new Size(880, 600), ShowInTaskbar = false, MinimizeBox = false })
            {
                var ok = new Button { Text = "Style Ticked", DialogResult = DialogResult.OK };
                // Any font of this computer and any size; the users of the database need the font, too.
                var font = new ComboBox { Width = 220, AccessibleName = "Font", AutoCompleteMode = AutoCompleteMode.Suggest, AutoCompleteSource = AutoCompleteSource.ListItems, MaxDropDownItems = 25 };
                var installed = FontFamily.Families.Select(family => family.Name).ToList();
                font.Items.Add("(keep)");
                font.Items.AddRange(installed.Cast<object>().ToArray());
                font.Text = options.FontName;
                var size = new ComboBox { Width = 80, AccessibleName = "Size" };
                size.Items.AddRange(new object[] { "(keep)", "8", "9", "10", "11", "12", "14", "16", "18", "20", "24", "28" });
                size.SelectedIndex = 0;
                var headings = new CheckBox { Text = "Keep titles (14 pt and more)", AutoSize = true, Checked = options.KeepHeadings, Margin = new Padding(12, 6, 3, 0) };
                var note = new Label { AutoSize = true, ForeColor = Color.Firebrick, Margin = new Padding(12, 7, 3, 0) };
                var colours = new CheckBox { Text = "Theme colours (follow the theme of the database)", AutoSize = true, Checked = options.ThemeColours };
                var buttons = new CheckBox { Text = "Modern buttons (flat, rounded, hover colour)", AutoSize = true, Checked = options.ModernButtons };
                var band = new CheckBox { Text = "Coloured header", AutoSize = true, Checked = options.HeaderBand };
                var rows = new CheckBox { Text = "Alternating rows in continuous forms", AutoSize = true, Checked = options.AlternateRows };
                var list = new ListView { View = View.Details, CheckBoxes = true, FullRowSelect = true, Dock = DockStyle.Fill, AccessibleName = "Forms and reports" };
                list.Columns.Add("Form or report", 280);
                list.Columns.Add("What changes", 400);
                foreach (var design in designs) list.Items.Add(new ListViewItem(new[] { design.Title, string.Empty }) { Tag = design, Checked = true });
                void Read()
                {
                    var name = font.Text.Trim();
                    var known = name.Length == 0 || name == "(keep)" || installed.Contains(name, StringComparer.OrdinalIgnoreCase);
                    var number = double.TryParse(size.Text, out var points) && points >= 6 && points <= 72 && points * 2 == Math.Floor(points * 2);
                    options.FontName = name.Length == 0 || name == "(keep)" || !known ? null : installed.First(n => string.Equals(n, name, StringComparison.OrdinalIgnoreCase));
                    options.FontSize = number ? points : 0;
                    options.KeepHeadings = headings.Checked;
                    headings.Enabled = number;
                    note.Text = !known ? "This font is not on this computer." : size.Text != "(keep)" && size.Text.Length > 0 && !number ? "Size: 6 to 72, in steps of 0.5." : string.Empty;
                    ok.Enabled = note.Text.Length == 0;
                    options.ThemeColours = colours.Checked;
                    options.ModernButtons = buttons.Checked;
                    options.HeaderBand = band.Checked;
                    options.AlternateRows = rows.Checked;
                    buttons.Enabled = band.Enabled = rows.Enabled = colours.Checked;
                    foreach (ListViewItem item in list.Items) item.SubItems[1].Text = DesignStyle.Describe(DesignStyle.Plan((DesignObject)item.Tag, options));
                }
                foreach (var box in new[] { colours, buttons, band, rows }) box.CheckedChanged += (s, e) => Read();
                font.TextChanged += (s, e) => Read();
                size.TextChanged += (s, e) => Read();
                headings.CheckedChanged += (s, e) => Read();
                var fontRow = new FlowLayoutPanel { AutoSize = true };
                fontRow.Controls.AddRange(new Control[] { new Label { Text = "Font", AutoSize = true, Margin = new Padding(3, 7, 3, 0) }, font, new Label { Text = "Size", AutoSize = true, Margin = new Padding(12, 7, 3, 0) }, size, headings, note });
                var top = new FlowLayoutPanel { Dock = DockStyle.Top, AutoSize = true, FlowDirection = FlowDirection.TopDown, WrapContents = false, Padding = new Padding(0, 0, 0, 8) };
                top.Controls.AddRange(new Control[] { fontRow, colours, buttons, band, rows, new Label { AutoSize = true, ForeColor = SystemColors.GrayText, Margin = new Padding(3, 8, 3, 0), Text = "Positions and sizes are not changed. Choose a font that the computers of your users have, too. Each form and report is saved first; 'Undo Last Styling' puts it back." } });
                var cancel = new Button { Text = "Cancel", DialogResult = DialogResult.Cancel };
                var bottom = new FlowLayoutPanel { Dock = DockStyle.Bottom, AutoSize = true, FlowDirection = FlowDirection.RightToLeft };
                bottom.Controls.AddRange(new Control[] { cancel, ok });
                form.Controls.Add(list);
                form.Controls.Add(top);
                form.Controls.Add(bottom);
                form.CancelButton = cancel;
                Read();
                return form.ShowDialog() == DialogResult.OK ? list.Items.Cast<ListViewItem>().Where(item => item.Checked).Select(item => (DesignObject)item.Tag).ToList() : null;
            }
        }
    }
}
