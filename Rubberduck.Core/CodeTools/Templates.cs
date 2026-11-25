using System;
using System.Collections.Generic;
using System.Drawing;
using System.Linq;
using System.Text.RegularExpressions;
using System.Windows.Forms;

namespace Rubberduck.CodeTools
{
    /// <summary>A word of a template that is replaced when the template is used.</summary>
    public sealed class TemplateWord
    {
        public TemplateWord(string text, string description)
        {
            Text = text;
            Description = description;
        }

        public string Text { get; }
        public string Description { get; }
    }

    /// <summary>The words each kind of template understands; the template editor lists them.</summary>
    public static class TemplateWords
    {
        private static TemplateWord Word(string name, string description) => new TemplateWord("${" + name + "}", description);

        private static readonly TemplateWord[] Procedure =
        {
            Word("procedure", "Name of the procedure"),
            Word("kind", "Sub, Function or Property (as used after Exit and End)"),
            Word("type", "Sub, Function, Property Get, Property Let or Property Set"),
            Word("scope", "Public, Private or Friend"),
            Word("module", "Name of the module"),
            Word("project", "Name of the VBA project"),
            Word("parameterlist", "Parameter names, separated by commas"),
            Word("returntype", "Return type; empty for a Sub"),
            Word("user", "Your Windows user name"),
            Word("computer", "Name of the computer")
        };

        private static readonly TemplateWord[] Time =
        {
            Word("date", "Today; add a format if you like: ${date:dd/MM/yyyy}"),
            Word("time", "Time of day; add a format if you like: ${time:HH:mm}"),
            Word("year", "Current year")
        };

        public static readonly IReadOnlyList<TemplateWord> ErrorHandler =
            new[] { Word("body", "REQUIRED, on its own line: the existing code of the procedure. Lines before it go to the top, lines after it to the end") }.Concat(Procedure).ToList();

        public static readonly IReadOnlyList<TemplateWord> Header = Procedure.Concat(Time).Concat(new[]
        {
            Word("parameters", "One comment line per parameter; nothing without parameters. Do not add a line break after it"),
            Word("returns", "Comment line with the return type; nothing for a Sub. Do not add a line break after it")
        }).ToList();

        public static readonly IReadOnlyList<TemplateWord> Snippet = new[]
        {
            new TemplateWord("${name:default}", "Your own value: asked for when the snippet is inserted. Change 'name' and 'default'"),
            new TemplateWord(Snippets.Cursor, "Where the caret goes after inserting"),
            new TemplateWord("$SHORTCUT:name$", "As the first line: typing 'name' and Tab in the code inserts the snippet"),
            Word("procedure", "Name of the current procedure"), Word("module", "Name of the module"), Word("project", "Name of the VBA project"), Word("user", "Your Windows user name")
        }.Concat(Time).ToList();

        /// <summary>Words of the template that would not be replaced.</summary>
        public static IReadOnlyList<string> Unknown(string template, IReadOnlyList<TemplateWord> words)
        {
            return Regex.Matches(template, @"\$\{(\w*)(?::[^}]*)?\}").Cast<Match>().Where(match => words.All(word => word.Text != "${" + match.Groups[1].Value + "}"))
                .Select(match => match.Value).Distinct().ToList();
        }

        /// <summary>The problem that makes an error handler template unusable, or null.</summary>
        public static string ErrorHandlerProblem(string template) =>
            VbaCode.Split(template).Count(line => line.Trim() == "${body}") == 1 ? null : "${body} has to be there once, on a line of its own.";

        public static Dictionary<string, string> Values(VbaProcedure procedure, string module, string project, string user, DateTime date)
        {
            var names = Headers.SplitParameters(procedure.Parameters)
                .Select(parameter => Regex.Match(parameter, @"^(?:(?:Optional|ByVal|ByRef|ParamArray)\s+)*(\w+)", RegexOptions.IgnoreCase).Groups[1].Value)
                .Where(name => name.Length > 0).ToList();
            var type = Regex.Match(procedure.Declaration, @"\b(Sub|Function|Property\s+(?:Get|Let|Set))\b", RegexOptions.IgnoreCase).Value;
            var scope = Regex.Match(procedure.Declaration, @"^\s*(Public|Private|Friend)\b", RegexOptions.IgnoreCase);
            var values = new Dictionary<string, string>
            {
                ["procedure"] = procedure.Name, ["kind"] = procedure.Kind, ["type"] = type.Length == 0 ? procedure.Kind : type,
                ["scope"] = scope.Success ? scope.Groups[1].Value : "Public", ["module"] = module, ["project"] = project ?? string.Empty,
                ["parameterlist"] = string.Join(", ", names), ["returntype"] = procedure.ReturnType, ["user"] = user, ["computer"] = Environment.MachineName,
                ["parameters"] = string.Concat(names.Select(name => "' Parameter : " + name + " - \r\n")),
                ["returns"] = procedure.ReturnType.Length == 0 ? string.Empty : "' Returns   : " + procedure.ReturnType + "\r\n"
            };
            AddTime(values, date);
            return values;
        }

        public static void AddTime(IDictionary<string, string> values, DateTime date)
        {
            values["date"] = date.ToString("yyyy-MM-dd");
            values["time"] = date.ToString("HH:mm");
            values["year"] = date.ToString("yyyy");
        }

        /// <summary>Replaces ${date:format} and ${time:format}; the plain words are left for <see cref="VbaCode.Fill"/>.</summary>
        public static string FillTime(string template, DateTime date) =>
            Regex.Replace(template, @"\$\{(?:date|time):([^}]+)\}", match =>
            {
                try { return date.ToString(match.Groups[1].Value, System.Globalization.CultureInfo.InvariantCulture); }
                catch (FormatException) { return match.Value; }
            });
    }

    /// <summary>Edits a template; the words it can contain are listed with their meaning, and the result is shown while typing.</summary>
    internal sealed class TemplateForm : ToolForm
    {
        private readonly TextBox _text = new TextBox { Multiline = true, AcceptsReturn = true, AcceptsTab = true, WordWrap = false, ScrollBars = ScrollBars.Both, Dock = DockStyle.Fill, Font = new Font("Consolas", 9.5f), HideSelection = false, AccessibleName = "Template" };
        private readonly TextBox _preview = new TextBox { Multiline = true, ReadOnly = true, WordWrap = false, ScrollBars = ScrollBars.Both, Dock = DockStyle.Fill, Font = new Font("Consolas", 9.5f), AccessibleName = "Preview" };
        private readonly ListView _words = new ListView { View = View.Details, FullRowSelect = true, Dock = DockStyle.Fill, MultiSelect = false, HideSelection = false, ShowItemToolTips = true, AccessibleName = "Words" };
        private readonly Label _problem = new Label { Dock = DockStyle.Fill, ForeColor = Color.Firebrick, AutoEllipsis = true, TextAlign = ContentAlignment.MiddleLeft };
        private readonly Button _ok = new Button { Text = "OK", DialogResult = DialogResult.OK, Dock = DockStyle.Right };

        private TemplateForm(string title, string template, string standard, IReadOnlyList<TemplateWord> words, Func<string, string> preview, Func<string, string> problem)
        {
            Text = "Rubberduck - " + title;
            Size = new Size(980, 640);
            StartPosition = FormStartPosition.CenterScreen;
            ShowInTaskbar = false;
            MinimizeBox = false;
            Font = SystemFonts.MessageBoxFont;

            _words.Columns.Add("Word", 130);
            _words.Columns.Add("Replaced by", 330);
            foreach (var word in words)
            {
                _words.Items.Add(new ListViewItem(new[] { word.Text, word.Description }) { ToolTipText = word.Description });
            }
            _words.DoubleClick += (s, e) => InsertWord();

            var layout = new TableLayoutPanel { Dock = DockStyle.Fill, ColumnCount = 2, RowCount = 5, Padding = new Padding(8) };
            layout.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 52));
            layout.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 48));
            layout.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            layout.RowStyles.Add(new RowStyle(SizeType.Percent, 55));
            layout.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            layout.RowStyles.Add(new RowStyle(SizeType.Percent, 45));
            layout.RowStyles.Add(new RowStyle(SizeType.Absolute, 36));
            layout.Controls.Add(new Label { Text = "Template", AutoSize = true }, 0, 0);
            layout.Controls.Add(new Label { Text = "Words you can use (double-click inserts)", AutoSize = true }, 1, 0);
            layout.Controls.Add(_text, 0, 1);
            layout.Controls.Add(_words, 1, 1);
            layout.Controls.Add(new Label { Text = "Preview", AutoSize = true, Margin = new Padding(3, 8, 3, 0) }, 0, 2);
            layout.Controls.Add(_preview, 0, 3);
            layout.SetColumnSpan(_preview, 2);

            var bottom = new Panel { Dock = DockStyle.Fill };
            var cancel = new Button { Text = "Cancel", DialogResult = DialogResult.Cancel, Dock = DockStyle.Right };
            bottom.Controls.Add(_problem);
            bottom.Controls.Add(_ok);
            bottom.Controls.Add(cancel);
            if (standard != null)
            {
                var reset = new Button { Text = "Use Default", Dock = DockStyle.Left, AutoSize = true };
                reset.Click += (s, e) => _text.Text = standard;
                bottom.Controls.Add(reset);
            }
            layout.Controls.Add(bottom, 0, 4);
            layout.SetColumnSpan(bottom, 2);
            Controls.Add(layout);
            CancelButton = cancel;
            ActiveControl = _text;

            _text.TextChanged += (s, e) =>
            {
                var error = problem?.Invoke(_text.Text);
                var unknown = words == TemplateWords.Snippet ? new string[0] : TemplateWords.Unknown(_text.Text, words);
                _problem.Text = error ?? (unknown.Count > 0 ? "Unknown, will not be replaced: " + string.Join(", ", unknown) : string.Empty);
                _ok.Enabled = error == null;
                _preview.Text = error == null ? preview(_text.Text) : string.Empty;
            };
            _text.Text = template;
            _text.Select(0, 0);
        }

        private void InsertWord()
        {
            if (_words.SelectedItems.Count == 1)
            {
                _text.SelectedText = _words.SelectedItems[0].Text;
                _text.Focus();
            }
        }

        /// <summary>The edited template, or null when cancelled.</summary>
        public static string Edit(string title, string template, string standard, IReadOnlyList<TemplateWord> words, Func<string, string> preview, Func<string, string> problem = null)
        {
            using (var form = new TemplateForm(title, template, standard, words, preview, problem))
            {
                return form.ShowDialog() == DialogResult.OK ? form._text.Text : null;
            }
        }
    }
}
