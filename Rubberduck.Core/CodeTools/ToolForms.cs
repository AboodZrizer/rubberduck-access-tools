using System;
using System.Collections.Generic;
using System.Drawing;
using System.Linq;
using System.Windows.Forms;
using Rubberduck.Parsing.Symbols;

namespace Rubberduck.CodeTools
{
    /// <summary>Type to find any declaration; Enter or double-click goes there.</summary>
    internal sealed class SymbolSearchForm : ToolForm
    {
        private readonly TextBox _text = new TextBox { Dock = DockStyle.Top };
        private readonly ListBox _list = new ListBox { Dock = DockStyle.Fill, IntegralHeight = false };
        private readonly IReadOnlyList<Declaration> _declarations;

        public SymbolSearchForm(IReadOnlyList<Declaration> declarations)
        {
            _declarations = declarations;
            Text = "Rubberduck - Search Symbols";
            Size = new Size(560, 420);
            StartPosition = FormStartPosition.CenterScreen;
            ShowInTaskbar = false;
            KeyPreview = true;
            Font = SystemFonts.MessageBoxFont;
            Controls.Add(_list);
            Controls.Add(_text);
            ActiveControl = _text;
            _text.TextChanged += (s, e) => Fill();
            _list.DoubleClick += (s, e) => Accept();
            KeyDown += (s, e) =>
            {
                if (e.KeyCode == Keys.Enter) { Accept(); e.SuppressKeyPress = true; }
                else if (e.KeyCode == Keys.Escape) { Close(); }
                else if ((e.KeyCode == Keys.Down || e.KeyCode == Keys.Up) && _text.Focused && _list.Items.Count > 0)
                {
                    _list.SelectedIndex = Math.Max(0, Math.Min(_list.Items.Count - 1, _list.SelectedIndex + (e.KeyCode == Keys.Down ? 1 : -1)));
                    e.Handled = true;
                }
            };
            Fill();
        }

        public Declaration Selected => (_list.SelectedItem as Entry)?.Declaration;

        private void Accept()
        {
            if (Selected != null)
            {
                DialogResult = DialogResult.OK;
            }
        }

        private void Fill()
        {
            // "module.name" restricts the search to modules matching the first part.
            var parts = _text.Text.Trim().Split('.');
            var name = parts.Last();
            var module = parts.Length > 1 ? parts[0] : string.Empty;
            var found = _declarations
                .Select(d => new Entry(d, FuzzyMatch.Score(name, d.IdentifierName) * (module.Length == 0 || FuzzyMatch.Score(module, d.ComponentName) > 0 ? 1 : 0)
                    + (d is ModuleBodyElementDeclaration || d is ModuleDeclaration ? 50 : 0)))
                .Where(entry => entry.Score > 50 || entry.Score > 0 && !(entry.Declaration is ModuleBodyElementDeclaration || entry.Declaration is ModuleDeclaration))
                .OrderByDescending(entry => entry.Score).ThenBy(entry => entry.Declaration.IdentifierName).Take(200).ToArray();
            _list.BeginUpdate();
            _list.Items.Clear();
            _list.Items.AddRange(found);
            if (found.Length > 0) _list.SelectedIndex = 0;
            _list.EndUpdate();
        }

        private sealed class Entry
        {
            public Entry(Declaration declaration, int score) { Declaration = declaration; Score = score; }
            public Declaration Declaration { get; }
            public int Score { get; }
            public override string ToString() => $"{Declaration.IdentifierName}   ({Declaration.DeclarationType}, {Declaration.ComponentName})";
        }
    }

    internal sealed class PromptField
    {
        public PromptField(string label, string value, IEnumerable<string> choices = null)
        {
            Label = label;
            Value = value;
            Choices = choices?.ToArray();
        }

        public string Label { get; }
        public string Value { get; }
        public string[] Choices { get; }

        /// <summary>A drop-down list; the value is selected, or else the first choice.</summary>
        public static PromptField Choice(string label, IEnumerable<string> choices, string value = null) => new PromptField(label, value, choices);
        public static implicit operator PromptField((string Label, string Value) text) => new PromptField(text.Label, text.Value);

        public Control CreateControl()
        {
            if (Choices == null)
            {
                return new TextBox { Text = Value, Width = 300, AccessibleName = Label };
            }
            var list = new ComboBox { DropDownStyle = ComboBoxStyle.DropDownList, Width = 300, MaxDropDownItems = 20, AccessibleName = Label };
            list.Items.AddRange(Choices.Cast<object>().ToArray());
            if (Choices.Length > 0)
            {
                list.SelectedIndex = Math.Max(0, Array.IndexOf(Choices, Value));
            }
            return list;
        }
    }

    /// <summary>Asks for one or more texts or choices.</summary>
    internal static class PromptForm
    {
        public static string[] Ask(string title, params PromptField[] fields)
        {
            using (var form = new ToolForm { Text = "Rubberduck - " + title, FormBorderStyle = FormBorderStyle.FixedDialog, MaximizeBox = false, MinimizeBox = false, ShowInTaskbar = false, StartPosition = FormStartPosition.CenterScreen, AutoSize = true, AutoSizeMode = AutoSizeMode.GrowAndShrink, Font = SystemFonts.MessageBoxFont, Padding = new Padding(14) })
            {
                var table = new TableLayoutPanel { AutoSize = true, AutoSizeMode = AutoSizeMode.GrowAndShrink, Dock = DockStyle.Fill, ColumnCount = 2 };
                var boxes = fields.Select(field => field.CreateControl()).ToArray();
                for (var i = 0; i < fields.Length; i++)
                {
                    table.Controls.Add(new Label { Text = fields[i].Label, AutoSize = true, Anchor = AnchorStyles.Left }, 0, i);
                    table.Controls.Add(boxes[i], 1, i);
                }
                var ok = new Button { Text = "OK", DialogResult = DialogResult.OK };
                var cancel = new Button { Text = "Cancel", DialogResult = DialogResult.Cancel };
                var buttons = new FlowLayoutPanel { AutoSize = true, AutoSizeMode = AutoSizeMode.GrowAndShrink, Anchor = AnchorStyles.Right, Margin = new Padding(0, 10, 0, 0) };
                buttons.Controls.Add(ok);
                buttons.Controls.Add(cancel);
                table.Controls.Add(buttons, 1, fields.Length);
                form.Controls.Add(table);
                form.AcceptButton = ok;
                form.CancelButton = cancel;
                return form.ShowDialog() == DialogResult.OK ? boxes.Select(box => box.Text).ToArray() : null;
            }
        }
    }

    /// <summary>Asks for the fields of a generated search and how each is compared; the choices fit the field's type.</summary>
    internal static class SearchFieldsForm
    {
        private static readonly Dictionary<SearchMatch, string> Names = new Dictionary<SearchMatch, string>
        {
            [SearchMatch.Contains] = "Contains", [SearchMatch.StartsWith] = "Starts with", [SearchMatch.Equal] = "Equals", [SearchMatch.Range] = "From - to"
        };

        /// <summary>The chosen fields, empty for no search, or null when cancelled.</summary>
        public static List<(DbField Field, SearchMatch Match)> Ask(DbTable table)
        {
            using (var form = new ToolForm { Text = "Rubberduck - Search Fields of " + table.Name, MaximizeBox = false, MinimizeBox = false, ShowInTaskbar = false, StartPosition = FormStartPosition.CenterScreen, Size = new Size(560, 460), Font = SystemFonts.MessageBoxFont, Padding = new Padding(10) })
            {
                var grid = new DataGridView { Dock = DockStyle.Fill, AllowUserToAddRows = false, AllowUserToDeleteRows = false, RowHeadersVisible = false, AllowUserToResizeRows = false, EditMode = DataGridViewEditMode.EditOnEnter, AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.Fill, BackgroundColor = SystemColors.Window, AccessibleName = "Search fields" };
                grid.Columns.Add(new DataGridViewCheckBoxColumn { HeaderText = "Search", FillWeight = 35 });
                grid.Columns.Add(new DataGridViewTextBoxColumn { HeaderText = "Field", ReadOnly = true });
                grid.Columns.Add(new DataGridViewTextBoxColumn { HeaderText = "Type", ReadOnly = true, FillWeight = 60 });
                grid.Columns.Add(new DataGridViewComboBoxColumn { HeaderText = "Compare", FillWeight = 70 });
                foreach (var field in table.Fields)
                {
                    var matches = SchemaCode.Matches(field);
                    if (matches.Count == 0) continue;
                    var row = grid.Rows[grid.Rows.Add(false, field.Name, field.VbaType == "Variant" ? "Number" : field.VbaType)];
                    row.Tag = field;
                    var cell = (DataGridViewComboBoxCell)row.Cells[3];
                    foreach (var match in matches) cell.Items.Add(Names[match]);
                    cell.Value = Names[matches[0]];
                }
                grid.CurrentCellDirtyStateChanged += (s, e) => { if (grid.IsCurrentCellDirty) grid.CommitEdit(DataGridViewDataErrorContexts.Commit); };
                var buttons = new FlowLayoutPanel { AutoSize = true, Dock = DockStyle.Bottom, FlowDirection = FlowDirection.RightToLeft };
                var cancel = new Button { Text = "Cancel", DialogResult = DialogResult.Cancel };
                var ok = new Button { Text = "OK", DialogResult = DialogResult.OK };
                buttons.Controls.Add(cancel);
                buttons.Controls.Add(ok);
                form.Controls.Add(grid);
                form.Controls.Add(buttons);
                form.Controls.Add(new Label { Text = "Tick the fields to search by. None: no search procedure.", Dock = DockStyle.Top, AutoSize = true, Padding = new Padding(0, 0, 0, 6) });
                form.AcceptButton = ok;
                form.CancelButton = cancel;
                if (form.ShowDialog() != DialogResult.OK) return null;
                return grid.Rows.Cast<DataGridViewRow>().Where(row => true.Equals(row.Cells[0].Value))
                    .Select(row => ((DbField)row.Tag, Names.First(name => name.Value.Equals(row.Cells[3].Value)).Key)).ToList();
            }
        }
    }

    /// <summary>A tree whose branches are filled when they are opened; double-click runs the item's action.</summary>
    internal sealed class TreeForm : ToolForm
    {
        public sealed class Item
        {
            public Item(string text, Func<IEnumerable<Item>> children, Action open)
            {
                Text = text;
                Children = children;
                Open = open;
            }

            public string Text { get; }
            public Func<IEnumerable<Item>> Children { get; }
            public Action Open { get; }
        }

        private readonly TreeView _tree = new TreeView { Dock = DockStyle.Fill, HideSelection = false };

        public TreeForm(string title)
        {
            Text = "Rubberduck - " + title;
            Size = new Size(520, 480);
            StartPosition = FormStartPosition.CenterScreen;
            Font = SystemFonts.MessageBoxFont;
            Controls.Add(_tree);
            _tree.BeforeExpand += (s, e) => Expand(e.Node);
            _tree.NodeMouseDoubleClick += (s, e) => (e.Node.Tag as Item)?.Open?.Invoke();
        }

        public TreeView Tree => _tree;

        public void AddRoot(string text, Func<IEnumerable<Item>> children)
        {
            var node = Add(_tree.Nodes, new Item(text, children, null));
            node.Expand();
        }

        private static TreeNode Add(TreeNodeCollection nodes, Item item)
        {
            var node = new TreeNode(item.Text) { Tag = item };
            if (item.Children != null)
            {
                node.Nodes.Add(new TreeNode());
            }
            nodes.Add(node);
            return node;
        }

        private static void Expand(TreeNode node)
        {
            if (node.Nodes.Count != 1 || node.Nodes[0].Tag != null || !(node.Tag is Item item))
            {
                return;
            }
            node.Nodes.Clear();
            foreach (var child in item.Children())
            {
                Add(node.Nodes, child);
            }
        }
    }

    /// <summary>Read-only text with Copy and Save.</summary>
    internal sealed class TextForm : ToolForm
    {
        public TextForm(string title, string text, string extension)
        {
            Text = "Rubberduck - " + title;
            Size = new Size(760, 560);
            StartPosition = FormStartPosition.CenterScreen;
            var box = new TextBox { Multiline = true, ReadOnly = true, ScrollBars = ScrollBars.Both, WordWrap = false, Dock = DockStyle.Fill, Font = new Font("Consolas", 9), Text = text };
            var buttons = new FlowLayoutPanel { Dock = DockStyle.Bottom, AutoSize = true };
            var copy = new Button { Text = "Copy" };
            copy.Click += (s, e) => { if (text.Length > 0) Clipboard.SetText(text); };
            var save = new Button { Text = "Save..." };
            save.Click += (s, e) =>
            {
                using (var dialog = new SaveFileDialog { Filter = $"*.{extension}|*.{extension}", FileName = title })
                {
                    if (dialog.ShowDialog() == DialogResult.OK)
                    {
                        new System.IO.Abstractions.FileSystem().File.WriteAllText(dialog.FileName, text);
                    }
                }
            };
            buttons.Controls.Add(copy);
            buttons.Controls.Add(save);
            Controls.Add(box);
            Controls.Add(buttons);
        }
    }
}
