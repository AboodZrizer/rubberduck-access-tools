using System;
using System.Collections.Generic;
using System.Drawing;
using System.IO.Abstractions;
using System.Linq;
using System.Runtime.InteropServices;
using System.Text.RegularExpressions;
using System.Windows.Forms;
using System.Xml.Linq;
using Rubberduck.Parsing.VBA;
using Rubberduck.VBEditor.SafeComWrappers;
using Rubberduck.VBEditor.SafeComWrappers.Abstract;

namespace Rubberduck.CodeTools
{
    internal sealed partial class AccessApplication
    {
        public const string RibbonTable = "USysRibbons";
        private const string StartupRibbon = "CustomRibbonID";

        private bool HasRibbonTable(ComScope com, object db) => com.Items(com.Get(db, "TableDefs")).Any(table => string.Equals(com.Text(table, "Name"), RibbonTable, StringComparison.OrdinalIgnoreCase));

        /// <summary>The ribbons of the database by name.</summary>
        public SortedDictionary<string, string> Ribbons()
        {
            var ribbons = new SortedDictionary<string, string>(StringComparer.OrdinalIgnoreCase);
            using (var com = new ComScope())
            {
                var db = com.Call(Application, "CurrentDb");
                if (!HasRibbonTable(com, db)) return ribbons;
                var records = com.Call(db, "OpenRecordset", $"SELECT RibbonName, RibbonXML FROM {RibbonTable}", 4);
                while (!Convert.ToBoolean(com.Get(records, "EOF")))
                {
                    var fields = com.Get(records, "Fields");
                    var name = Convert.ToString(com.Get(com.Get(fields, "Item", 0), "Value"));
                    if (name.Length > 0) ribbons[name] = Convert.ToString(com.Get(com.Get(fields, "Item", 1), "Value"));
                    com.Call(records, "MoveNext");
                }
                com.Call(records, "Close");
            }
            return ribbons;
        }

        /// <summary>Adds, replaces or (without XML) deletes a ribbon.</summary>
        public void SaveRibbon(string name, string xml)
        {
            using (var com = new ComScope())
            {
                var db = com.Call(Application, "CurrentDb");
                if (!HasRibbonTable(com, db))
                {
                    if (string.IsNullOrEmpty(xml)) return;
                    com.Call(db, "Execute", $"CREATE TABLE {RibbonTable} (ID COUNTER PRIMARY KEY, RibbonName TEXT(255), RibbonXML LONGTEXT)", 128);
                }
                var records = com.Call(db, "OpenRecordset", $"SELECT RibbonName, RibbonXML FROM {RibbonTable} WHERE RibbonName = '{name.Replace("'", "''")}'", 2);
                var exists = !Convert.ToBoolean(com.Get(records, "EOF"));
                if (string.IsNullOrEmpty(xml))
                {
                    if (exists) com.Call(records, "Delete");
                }
                else
                {
                    com.Call(records, exists ? "Edit" : "AddNew");
                    var fields = com.Get(records, "Fields");
                    com.Set(com.Get(fields, "Item", "RibbonName"), "Value", name);
                    com.Set(com.Get(fields, "Item", "RibbonXML"), "Value", xml);
                    com.Call(records, "Update");
                }
                com.Call(records, "Close");
            }
        }

        /// <summary>The ribbon the application starts with; empty for the one of Access.</summary>
        public string StartRibbon
        {
            get
            {
                using (var com = new ComScope())
                {
                    var properties = com.Get(com.Call(Application, "CurrentDb"), "Properties");
                    return Optional(() => com.Text(com.Get(properties, "Item", StartupRibbon), "Value"));
                }
            }
            set
            {
                using (var com = new ComScope())
                {
                    var db = com.Call(Application, "CurrentDb");
                    var properties = com.Get(db, "Properties");
                    var exists = com.Items(properties).Any(p => com.Text(p, "Name") == StartupRibbon);
                    if (string.IsNullOrEmpty(value))
                    {
                        if (exists) com.Call(properties, "Delete", StartupRibbon);
                    }
                    else if (exists) com.Set(com.Get(properties, "Item", StartupRibbon), "Value", value);
                    else com.Call(properties, "Append", com.Call(db, "CreateProperty", StartupRibbon, 10, value));
                }
            }
        }

        /// <summary>Sets a property of a form or report (or one of its controls) in its design; it must be closed.</summary>
        public void SetDesignProperty(int type, string name, string control, string property, string value)
        {
            using (var com = new ComScope())
            {
                var item = com.Get(com.Get(com.Get(Application, "CurrentProject"), type == 2 ? "AllForms" : "AllReports"), "Item", name);
                if (Convert.ToBoolean(com.Get(item, "IsLoaded"))) throw new InvalidOperationException($"Close '{name}' first.");
                var command = com.Get(Application, "DoCmd");
                var missing = Type.Missing;
                if (type == 2) com.Call(command, "OpenForm", name, 1, missing, missing, missing, 1);
                else com.Call(command, "OpenReport", name, 1, missing, missing, 1);
                var save = 2;
                try
                {
                    var target = com.Get(com.Get(Application, type == 2 ? "Forms" : "Reports"), "Item", name);
                    com.Set(string.IsNullOrEmpty(control) ? target : com.Get(com.Get(target, "Controls"), "Item", control), property, value);
                    if (string.IsNullOrEmpty(control) && property == "ShortcutMenuBar" && type == 2 && value.Length > 0) com.Set(target, "ShortcutMenu", true);
                    save = 1;
                }
                finally
                {
                    com.Call(command, "Close", type, name, save);
                }
            }
        }

        public IReadOnlyList<(string Name, bool BuiltIn)> CommandBars()
        {
            using (var com = new ComScope())
            {
                return OneBasedItems(com, com.Get(Application, "CommandBars")).Select(bar => (com.Text(bar, "Name"), Convert.ToBoolean(com.Get(bar, "BuiltIn")))).ToList();
            }
        }

        public void DeleteCommandBar(string name)
        {
            using (var com = new ComScope())
            {
                var bar = OneBasedItems(com, com.Get(Application, "CommandBars")).FirstOrDefault(b => com.Text(b, "Name") == name && !Convert.ToBoolean(com.Get(b, "BuiltIn")));
                if (bar != null) com.Call(bar, "Delete");
            }
        }

        public void RunProcedure(string name) { using (var com = new ComScope()) com.Call(Application, "Run", name); }
        public void SaveModule(string name) { using (var com = new ComScope()) com.Call(com.Get(Application, "DoCmd"), "Save", 5, name); }

        /// <summary>An icon of Office by its name; null when there is none.</summary>
        public Image OfficeImage(string idMso, int size)
        {
            try
            {
                using (var com = new ComScope())
                {
                    var picture = com.Call(com.Get(Application, "CommandBars"), "GetImageMso", idMso, size, size);
                    return new Bitmap(Pictures.ToImage(picture));
                }
            }
            catch (Exception e) when (e is COMException || e is ArgumentException || e is ExternalException)
            {
                return null;
            }
        }

        private sealed class Pictures : AxHost
        {
            private Pictures() : base("59EE46BA-677D-4d20-BF10-8D8067CB8B33") { }
            public static Image ToImage(object picture) => GetPictureFromIPicture(picture);
        }
    }

    /// <summary>Right-click menus and ribbons of an Access application.</summary>
    public sealed class MenuToolSet : ICodeToolSet
    {
        private const string Group = "Menus and Ribbon";
        internal const string ActionsModule = "mod_MenuActions";
        private readonly IVBE _vbe;
        private readonly RubberduckParserState _state;
        private readonly IFileSystem _files;
        private readonly AccessApplication _access;

        public MenuToolSet(IVBE vbe, RubberduckParserState state, IFileSystem files)
        {
            _vbe = vbe;
            _state = state;
            _files = files;
            _access = new AccessApplication(vbe, files);
        }

        public IEnumerable<CodeTool> Tools()
        {
            if (!AccessApplication.IsHost) yield break;
            yield return new CodeTool(Group, "Right-Click Menus...", EditMenus);
            yield return new CodeTool(Group, "Attach Right-Click Menu...", AttachMenu);
            yield return new CodeTool(Group, "Ribbon Designer...", EditRibbons);
            yield return new CodeTool(Group, "Use Ribbon for Application, Form or Report...", AttachRibbon);
        }

        private static void Report(string text) => MessageBox.Show(text, "Rubberduck - " + Group);

        private void RequireDatabase()
        {
            if (string.IsNullOrEmpty(_access.DatabasePath)) throw new InvalidOperationException("Open a database first.");
        }

        private Dictionary<string, string[]> StandardModules()
        {
            var modules = new Dictionary<string, string[]>(StringComparer.OrdinalIgnoreCase);
            using (var project = _vbe.ActiveVBProject)
            using (var components = project.VBComponents)
            {
                foreach (var component in components)
                {
                    using (component)
                    {
                        if (component.Type != ComponentType.StandardModule) continue;
                        using (var module = component.CodeModule) modules[component.Name] = ActiveModuleEditor.Read(module);
                    }
                }
            }
            return modules;
        }

        private static List<LinkTarget> Targets(Dictionary<string, string[]> modules, params string[] without) =>
            modules.Where(m => !without.Contains(m.Key, StringComparer.OrdinalIgnoreCase)).SelectMany(m => LinkTarget.In(m.Key, m.Value)).ToList();

        private void SetModule(string name, IReadOnlyList<string> lines)
        {
            using (var project = _vbe.ActiveVBProject)
            using (var components = project.VBComponents)
            {
                var found = false;
                foreach (var component in components)
                {
                    using (component)
                    {
                        if (!string.Equals(component.Name, name, StringComparison.OrdinalIgnoreCase)) continue;
                        found = true;
                        if (component.Type != ComponentType.StandardModule) throw new InvalidOperationException($"'{name}' must be a standard module.");
                        using (var module = component.CodeModule) ActiveModuleEditor.Replace(module, ActiveModuleEditor.Read(module), lines);
                    }
                }
                if (!found)
                {
                    using (var component = components.Add(ComponentType.StandardModule))
                    using (var module = component.CodeModule)
                    {
                        component.Name = name;
                        module.Clear();
                        module.InsertLines(1, VbaCode.Join(lines));
                    }
                }
            }
            _access.SaveModule(name);
        }

        private string HistoryFolder()
        {
            var folder = _files.Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), "Rubberduck", "History", "Menus and Ribbon");
            _files.Directory.CreateDirectory(folder);
            return folder;
        }

        /// <summary>The text before a change, so that it can be put back by hand.</summary>
        private void Keep(string name, string extension, string text)
        {
            if (string.IsNullOrEmpty(text)) return;
            var file = DateTime.Now.ToString("yyyyMMdd-HHmmss-fff") + " " + AccessObjectText.FileName(_files.Path.GetFileNameWithoutExtension(_access.DatabasePath) + " - " + name);
            _files.File.WriteAllText(_files.Path.Combine(HistoryFolder(), file + extension), text);
        }

        private void EditMenus()
        {
            RequireDatabase();
            var modules = StandardModules();
            modules.TryGetValue(ContextMenuCode.ModuleName, out var lines);
            if (lines != null && lines.Any(l => l.Trim().Length > 0) && !lines.Any(l => l.StartsWith("'RD ")) && !lines.Any(l => l.Contains(ContextMenuCode.Create)))
                throw new InvalidOperationException($"'{ContextMenuCode.ModuleName}' has code of your own. Rename that module first.");
            var menus = ContextMenuCode.Parse(lines ?? new string[0]);
            var before = menus.Select(menu => menu.Name).ToList();
            var targets = Targets(modules, ContextMenuCode.ModuleName);
            using (var form = new ContextMenuForm(menus, targets))
            {
                if (form.ShowDialog() != DialogResult.OK) return;
            }
            SaveMenus(menus, before, targets, modules);
        }

        private void SaveMenus(List<ContextMenuModel> menus, IReadOnlyList<string> before, List<LinkTarget> targets, Dictionary<string, string[]> modules)
        {
            var bars = _access.CommandBars();
            var taken = menus.FirstOrDefault(menu => bars.Any(bar => string.Equals(bar.Name, menu.Name, StringComparison.OrdinalIgnoreCase) && (bar.BuiltIn || !before.Contains(bar.Name, StringComparer.OrdinalIgnoreCase))));
            if (taken != null) throw new InvalidOperationException($"There already is a menu or toolbar '{taken.Name}' that was not made here. Nothing was saved; choose another name.");
            var missing = ContextMenuCode.Missing(menus, targets);
            if (missing.Count > 0)
            {
                var actions = (modules.TryGetValue(ActionsModule, out var existing) ? existing : new[] { "Option Compare Database", "Option Explicit" }).ToList();
                while (actions.Count > 0 && actions[actions.Count - 1].Trim().Length == 0) actions.RemoveAt(actions.Count - 1);
                foreach (var name in missing.Select(m => m.Split('.').Last()).Distinct(StringComparer.OrdinalIgnoreCase))
                {
                    if (!LinkTarget.In(ActionsModule, actions).Any(t => string.Equals(t.Name, name, StringComparison.OrdinalIgnoreCase)))
                        actions.AddRange(new[] { "", $"Public Sub {name}()", $"    MsgBox \"{name}\" 'your code", "End Sub" });
                }
                SetModule(ActionsModule, actions);
                foreach (var item in menus.SelectMany(menu => menu.All()).Where(item => missing.Contains(item.Procedure, StringComparer.OrdinalIgnoreCase))) item.Procedure = ActionsModule + "." + item.Procedure.Split('.').Last();
            }
            if (modules.TryGetValue(ContextMenuCode.ModuleName, out var old)) Keep(ContextMenuCode.ModuleName, ".bas.txt", VbaCode.Join(old));
            SetModule(ContextMenuCode.ModuleName, VbaCode.Split(ContextMenuCode.Generate(menus).TrimEnd('\r', '\n')));
            foreach (var name in before.Except(menus.Select(menu => menu.Name))) _access.DeleteCommandBar(name);
            _state.OnParseRequested(this);
            var made = $"{menus.Count} menus are saved in '{ContextMenuCode.ModuleName}'." + (missing.Count > 0 ? $"\r\nNew procedures for your code are in '{ActionsModule}': {string.Join(", ", missing)}" : "");
            try
            {
                _access.RunProcedure(ContextMenuCode.Create);
                Report(made + "\r\n\r\nUse 'Attach Right-Click Menu' to show a menu on a form, report or control.");
            }
            catch (COMException exception)
            {
                Report(made + $"\r\n\r\nThe menus themselves could not be made yet: {exception.Message}\r\nMake the code compile (Debug > Compile), then run {ContextMenuCode.Create}.");
            }
        }

        private (int Type, string Name)? AskObject(string title, IEnumerable<string> before, out string first, params PromptField[] more)
        {
            var objects = _access.Objects().Where(o => o.Type == 2 || o.Type == 3).OrderBy(o => o.Type).ThenBy(o => o.Name, StringComparer.OrdinalIgnoreCase).Select(o => (Title: (o.Type == 2 ? "Form " : "Report ") + o.Name, o.Type, o.Name)).ToList();
            var answer = PromptForm.Ask(title, new[] { PromptField.Choice("Use for", before.Concat(objects.Select(o => o.Title))) }.Concat(more).ToArray());
            first = answer == null ? null : more.Length == 0 ? null : answer[1];
            if (answer == null) return null;
            var chosen = objects.FirstOrDefault(o => o.Title == answer[0]);
            return chosen.Name == null ? (0, answer[0]) : (chosen.Type, chosen.Name);
        }

        private void AttachMenu()
        {
            RequireDatabase();
            var modules = StandardModules();
            var menus = ContextMenuCode.Parse(modules.TryGetValue(ContextMenuCode.ModuleName, out var lines) ? lines : new string[0]).Select(menu => menu.Name).ToList();
            if (menus.Count == 0) throw new InvalidOperationException("Make a menu first: Right-Click Menus.");
            const string none = "(the menu of Access)", whole = "(the whole form or report)";
            var target = AskObject("Attach Right-Click Menu", new string[0], out var chosen, PromptField.Choice("Menu", menus.Concat(new[] { none })));
            if (target == null || target.Value.Type == 0) return;
            var (type, name) = target.Value;
            string control = null;
            if (type == 2)
            {
                var answer = PromptForm.Ask("Attach to " + name, PromptField.Choice("Place", new[] { whole }.Concat(_access.ControlNames(type, name))));
                if (answer == null) return;
                if (answer[0] != whole) control = answer[0];
            }
            Keep(name, type == 2 ? ".form.txt" : ".report.txt", _access.ObjectText(type, name));
            _access.SetDesignProperty(type, name, control, "ShortcutMenuBar", chosen == none ? string.Empty : chosen);
            Report(chosen == none ? $"{name}{(control == null ? "" : "." + control)} has the menu of Access again." : $"'{chosen}' opens with a right click on {name}{(control == null ? "" : "." + control)}.");
        }

        private void EditRibbons()
        {
            RequireDatabase();
            var ribbons = _access.Ribbons();
            var modules = StandardModules();
            modules.TryGetValue(RibbonCode.ModuleName, out var lines);
            using (var form = new RibbonForm(_access, ribbons, lines ?? new string[0], Targets(modules)))
            {
                form.ShowDialog();
                if (form.Result == null) return;
                SaveRibbons(form.Result, ribbons, lines ?? new string[0], Targets(modules));
            }
        }

        private void SaveRibbons(IReadOnlyDictionary<string, string> edited, IDictionary<string, string> before, string[] lines, List<LinkTarget> targets)
        {
            // Everything is worked out before anything is written.
            var linked = new Dictionary<string, string>();
            var code = lines;
            foreach (var ribbon in edited)
            {
                var document = RibbonXml.Parse(ribbon.Value);
                code = RibbonCode.Link(document, targets, code);
                linked[ribbon.Key] = RibbonXml.Text(document);
            }
            if (!code.SequenceEqual(lines))
            {
                Keep(RibbonCode.ModuleName, ".bas.txt", VbaCode.Join(lines));
                SetModule(RibbonCode.ModuleName, code);
            }
            foreach (var ribbon in before) if (!linked.TryGetValue(ribbon.Key, out var now) || now != ribbon.Value) Keep(ribbon.Key, ".ribbon.xml", ribbon.Value);
            foreach (var ribbon in linked) if (!before.TryGetValue(ribbon.Key, out var old) || old != ribbon.Value) _access.SaveRibbon(ribbon.Key, ribbon.Value);
            foreach (var name in before.Keys.Except(linked.Keys, StringComparer.OrdinalIgnoreCase).ToList())
            {
                if (string.Equals(_access.StartRibbon, name, StringComparison.OrdinalIgnoreCase)) _access.StartRibbon = null;
                _access.SaveRibbon(name, null);
            }
            _state.OnParseRequested(this);
            Report($"{linked.Count} ribbons are saved. Access reads them when the database is opened the next time.\r\n\r\nUse 'Use Ribbon for Application, Form or Report' to show one. To open a database without its ribbon, hold Shift while it opens.\r\nEarlier versions are in {HistoryFolder()}");
        }

        private void AttachRibbon()
        {
            RequireDatabase();
            var ribbons = _access.Ribbons();
            const string none = "(the ribbon of Access)", application = "The whole application (when it starts)";
            if (ribbons.Count == 0) throw new InvalidOperationException("Make a ribbon first: Ribbon Designer.");
            var target = AskObject("Use Ribbon", new[] { application }, out var ribbon, PromptField.Choice("Ribbon", ribbons.Keys.Concat(new[] { none })));
            if (target == null) return;
            var value = ribbon == none ? string.Empty : ribbon;
            if (target.Value.Type == 0)
            {
                if (value.Length > 0)
                {
                    var root = RibbonXml.Parse(ribbons[value]);
                    if (Regex.IsMatch(root.ToString(), "startFromScratch\\s*=\\s*\"(?:true|1)\"") && MessageBox.Show("This ribbon hides all tabs of Access (startFromScratch). The VBA editor still opens with Alt+F11, and holding Shift while the database opens shows the normal ribbon. Use it?", "Rubberduck - Use Ribbon", MessageBoxButtons.YesNo, MessageBoxIcon.Warning, MessageBoxDefaultButton.Button2) != DialogResult.Yes) return;
                }
                _access.StartRibbon = value;
                Report("Close and open the database to see it.");
                return;
            }
            var (type, name) = target.Value;
            Keep(name, type == 2 ? ".form.txt" : ".report.txt", _access.ObjectText(type, name));
            _access.SetDesignProperty(type, name, null, "RibbonName", value);
            Report($"{name} uses {(value.Length == 0 ? none : "'" + value + "'")}. A ribbon made since the database was opened appears after opening it again.");
        }
    }

    /// <summary>Edits the right-click menus.</summary>
    internal sealed class ContextMenuForm : ToolForm
    {
        private readonly List<ContextMenuModel> _menus;
        private readonly IReadOnlyList<LinkTarget> _targets;
        private readonly ComboBox _menu = new ComboBox { DropDownStyle = ComboBoxStyle.DropDownList, Width = 240, AccessibleName = "Menu" };
        private readonly TreeView _tree = new TreeView { Dock = DockStyle.Fill, HideSelection = false, AccessibleName = "Items" };
        private readonly TextBox _caption = new TextBox { Dock = DockStyle.Fill, MaxLength = 60, AccessibleName = "Caption" };
        private readonly ComboBox _icon = new ComboBox { Dock = DockStyle.Fill, AccessibleName = "Icon" };
        private readonly ComboBox _procedure = new ComboBox { Dock = DockStyle.Fill, AccessibleName = "Procedure", AutoCompleteMode = AutoCompleteMode.Suggest, AutoCompleteSource = AutoCompleteSource.ListItems };
        private readonly CheckBox _group = new CheckBox { Text = "Line above it", AutoSize = true };
        private readonly TextBox _problems = new TextBox { Multiline = true, ReadOnly = true, ScrollBars = ScrollBars.Vertical, Dock = DockStyle.Bottom, Height = 76, ForeColor = Color.Firebrick, AccessibleName = "Problems" };
        private readonly Button _ok = new Button { Text = "Save", DialogResult = DialogResult.OK };
        private bool _loading, _changed;

        public ContextMenuForm(List<ContextMenuModel> menus, IReadOnlyList<LinkTarget> targets)
        {
            _menus = menus;
            _targets = targets;
            Text = "Rubberduck - Right-Click Menus";
            Size = new Size(1000, 620);
            ShowInTaskbar = false;
            MinimizeBox = false;
            _icon.Items.AddRange(ContextMenuCode.Icons.Select(icon => (object)icon.Caption).ToArray());
            _procedure.Items.AddRange(targets.Where(t => t.Required == 0).OrderBy(t => t.FullName).Select(t => (object)t.FullName).ToArray());

            Button Command(string text, Action action)
            {
                var button = new Button { Text = text };
                button.Click += (s, e) => action();
                return button;
            }
            var top = new FlowLayoutPanel { Dock = DockStyle.Top, AutoSize = true, Padding = new Padding(0, 0, 0, 6) };
            top.Controls.AddRange(new Control[] { new Label { Text = "Menu", AutoSize = true, Margin = new Padding(3, 8, 3, 0) }, _menu, Command("New...", NewMenu), Command("Rename...", RenameMenu), Command("Delete", DeleteMenu) });
            var edit = new FlowLayoutPanel { Dock = DockStyle.Bottom, AutoSize = true };
            edit.Controls.AddRange(new Control[] { Command("Add Button", () => AddItem(new ContextItem { Caption = "New item" })), Command("Add Submenu", () => AddItem(new ContextItem { Kind = ContextItemKind.Menu, Caption = "More" })),
                Command("Add Command...", AddCommand), Command("Up", () => Move(-1)), Command("Down", () => Move(1)), Command("Remove", RemoveItem) });
            var left = new Panel { Dock = DockStyle.Fill };
            left.Controls.Add(_tree);
            left.Controls.Add(edit);
            var fields = new TableLayoutPanel { Dock = DockStyle.Right, Width = 340, ColumnCount = 1, Padding = new Padding(12, 0, 0, 0) };
            foreach (var pair in new (string Text, Control Control)[] { ("Caption (&& marks the access key)", _caption), ("Icon (or its number)", _icon), ("Procedure (a new name is created)", _procedure), ("", _group) })
            {
                if (pair.Text.Length > 0) fields.Controls.Add(new Label { Text = pair.Text, AutoSize = true, Margin = new Padding(3, 8, 3, 2) });
                fields.Controls.Add(pair.Control);
            }
            var cancel = new Button { Text = "Cancel", DialogResult = DialogResult.Cancel };
            var buttons = new FlowLayoutPanel { Dock = DockStyle.Bottom, AutoSize = true, FlowDirection = FlowDirection.RightToLeft };
            buttons.Controls.AddRange(new Control[] { cancel, _ok, Command("Help (F1)", () => Help(null)) });
            Controls.Add(left);
            Controls.Add(fields);
            Controls.Add(top);
            Controls.Add(_problems);
            Controls.Add(buttons);
            CancelButton = cancel;

            _menu.SelectedIndexChanged += (s, e) => FillTree(null);
            _tree.AfterSelect += (s, e) => ShowItem();
            _caption.TextChanged += (s, e) => Change(item => { if (item.Kind != ContextItemKind.Standard) item.Caption = _caption.Text; });
            _icon.TextChanged += (s, e) => Change(item => { if (item.Kind == ContextItemKind.Button) item.Number = IconNumber(_icon.Text); });
            _procedure.TextChanged += (s, e) => Change(item => { if (item.Kind == ContextItemKind.Button) item.Procedure = _procedure.Text.Trim(); });
            _group.CheckedChanged += (s, e) => Change(item => item.BeginGroup = _group.Checked);
            FormClosing += (s, e) =>
            {
                if (DialogResult != DialogResult.OK && _changed) e.Cancel = MessageBox.Show(this, "Discard your changes?", Text, MessageBoxButtons.YesNo, MessageBoxIcon.Question, MessageBoxDefaultButton.Button2) != DialogResult.Yes;
            };
            FillMenus(0);
        }

        private void Help(string topic)
        {
            using (var form = new HelpForm("Right-Click Menus", MenuHelp.Menus, MenuHelp.Menus[0].Topics.FirstOrDefault(t => t.Key == topic))) form.ShowDialog(this);
        }

        protected override bool ProcessCmdKey(ref Message msg, Keys keyData)
        {
            if (keyData != Keys.F1) return base.ProcessCmdKey(ref msg, keyData);
            Help(_caption.ContainsFocus ? "caption" : _icon.ContainsFocus ? "icon" : _procedure.ContainsFocus ? "procedure" : _group.ContainsFocus ? "group" : null);
            return true;
        }

        private static int IconNumber(string text)
        {
            var icon = ContextMenuCode.Icons.FirstOrDefault(i => i.Caption == text);
            return icon.Caption != null ? icon.Id : int.TryParse(text, out var number) && number >= 0 ? number : 0;
        }

        private ContextMenuModel Menu => _menu.SelectedIndex < 0 ? null : _menus[_menu.SelectedIndex];
        private ContextItem Item => _tree.SelectedNode?.Tag as ContextItem;

        private void FillMenus(int select)
        {
            _menu.Items.Clear();
            _menu.Items.AddRange(_menus.Select(menu => (object)menu.Name).ToArray());
            if (_menus.Count > 0) _menu.SelectedIndex = Math.Min(select, _menus.Count - 1);
            else FillTree(null);
        }

        private void FillTree(ContextItem select)
        {
            _tree.BeginUpdate();
            _tree.Nodes.Clear();
            void Fill(TreeNodeCollection nodes, IEnumerable<ContextItem> items)
            {
                foreach (var item in items)
                {
                    var node = new TreeNode(item.ToString()) { Tag = item };
                    nodes.Add(node);
                    Fill(node.Nodes, item.Items);
                    node.Expand();
                    if (item == select) _tree.SelectedNode = node;
                }
            }
            if (Menu != null) Fill(_tree.Nodes, Menu.Items);
            if (_tree.SelectedNode == null && _tree.Nodes.Count > 0) _tree.SelectedNode = _tree.Nodes[0];
            _tree.EndUpdate();
            ShowItem();
            Check();
        }

        private void ShowItem()
        {
            _loading = true;
            var item = Item;
            _caption.Enabled = item != null && item.Kind != ContextItemKind.Standard;
            _icon.Enabled = _procedure.Enabled = item?.Kind == ContextItemKind.Button;
            _group.Enabled = item != null;
            _caption.Text = item?.Caption ?? string.Empty;
            _icon.Text = item?.Kind != ContextItemKind.Button ? string.Empty : ContextMenuCode.Icons.FirstOrDefault(i => i.Id == item.Number).Caption ?? item.Number.ToString();
            _procedure.Text = item?.Procedure ?? string.Empty;
            _group.Checked = item?.BeginGroup ?? false;
            _loading = false;
        }

        private void Change(Action<ContextItem> change)
        {
            if (_loading || Item == null) return;
            change(Item);
            _tree.SelectedNode.Text = Item.ToString();
            _changed = true;
            Check();
        }

        private void Check()
        {
            var problems = ContextMenuCode.Problems(_menus, _targets);
            var missing = ContextMenuCode.Missing(_menus, _targets);
            _problems.ForeColor = problems.Count > 0 ? Color.Firebrick : SystemColors.ControlText;
            _problems.Text = problems.Count > 0 ? string.Join("\r\n", problems) : missing.Count > 0 ? "Will be created: " + string.Join(", ", missing) : _menus.Count == 0 ? "Press New to make a menu." : "Everything is ready to save.";
            _ok.Enabled = problems.Count == 0;
        }

        private void NewMenu()
        {
            var name = PromptForm.Ask("New Menu", ("Name", "mnu"))?[0].Trim();
            if (string.IsNullOrEmpty(name)) return;
            _menus.Add(new ContextMenuModel { Name = name });
            _changed = true;
            FillMenus(_menus.Count - 1);
        }

        private void RenameMenu()
        {
            if (Menu == null) return;
            var name = PromptForm.Ask("Rename Menu", ("Name", Menu.Name))?[0].Trim();
            if (string.IsNullOrEmpty(name) || name == Menu.Name) return;
            if (MessageBox.Show(this, "Forms and reports that use the old name must be attached again. Rename?", Text, MessageBoxButtons.YesNo, MessageBoxIcon.Question) != DialogResult.Yes) return;
            Menu.Name = name;
            _changed = true;
            FillMenus(_menu.SelectedIndex);
        }

        private void DeleteMenu()
        {
            if (Menu == null || MessageBox.Show(this, $"Delete the menu '{Menu.Name}'? Forms and reports that use it keep its name.", Text, MessageBoxButtons.YesNo, MessageBoxIcon.Question, MessageBoxDefaultButton.Button2) != DialogResult.Yes) return;
            _menus.RemoveAt(_menu.SelectedIndex);
            _changed = true;
            FillMenus(0);
        }

        private List<ContextItem> Siblings() => _tree.SelectedNode?.Parent?.Tag is ContextItem parent ? parent.Items : Menu.Items;

        private void AddItem(ContextItem item)
        {
            if (Menu == null) NewMenu();
            if (Menu == null) return;
            if (Item?.Kind == ContextItemKind.Menu) Item.Items.Add(item);
            else if (Item == null) Menu.Items.Add(item);
            else Siblings().Insert(Siblings().IndexOf(Item) + 1, item);
            _changed = true;
            FillTree(item);
            _caption.Focus();
            _caption.SelectAll();
        }

        private void AddCommand()
        {
            var answer = PromptForm.Ask("Command of Access", PromptField.Choice("Command", ContextMenuCode.StandardCommands.Select(c => c.Caption)));
            if (answer == null) return;
            var command = ContextMenuCode.StandardCommands.First(c => c.Caption == answer[0]);
            AddItem(new ContextItem { Kind = ContextItemKind.Standard, Caption = command.Caption, Number = command.Id });
        }

        private void Move(int by)
        {
            if (Item == null) return;
            var items = Siblings();
            var item = Item;
            var to = items.IndexOf(item) + by;
            if (to < 0 || to >= items.Count) return;
            items.Remove(item);
            items.Insert(to, item);
            _changed = true;
            FillTree(item);
        }

        private void RemoveItem()
        {
            if (Item == null) return;
            Siblings().Remove(Item);
            _changed = true;
            FillTree(null);
        }
    }

    /// <summary>Edits the ribbons of the database, as a tree or as XML.</summary>
    internal sealed class RibbonForm : ToolForm
    {
        private static readonly string[] CommonImages =
        {
            "HappyFace", "FileSave", "FileNew", "FileOpen", "FilePrint", "FilePrintPreview", "FileClose", "Copy", "Cut", "Paste", "Delete", "Undo", "Redo", "FindDialog", "Refresh", "RecordsRefreshRecords", "Help", "Info", "AddInManager",
            "ContactCardCallOther", "DistributionListSelectMembers", "MeetingsWorkspace", "ControlsGallery", "ChartInsert", "ExportExcel", "ExportTextFile", "ImportExcel", "PublishToPdfOrEdoc", "SendCopySendNow", "DatabaseQueries", "CreateForm", "CreateReport",
            "ViewsFormView", "FilterBySelection", "FilterClearAllFilters", "SortUp", "SortDown", "GoToNewRecord", "RecordsDeleteRecord", "Calculator", "CalendarInsert", "Lock", "AdpPrimaryKey", "AcceptInvitation", "DeclineInvitation", "FlagToday", "Bullets", "VisualBasic", "MacroPlay", "TableInsert", "Magic8Ball", "PropertySheet"
        };

        private readonly AccessApplication _access;
        private readonly IReadOnlyList<LinkTarget> _targets;
        private readonly Dictionary<string, XDocument> _ribbons = new Dictionary<string, XDocument>(StringComparer.OrdinalIgnoreCase);
        private readonly Dictionary<string, Image> _images = new Dictionary<string, Image>();
        private readonly ComboBox _ribbon = new ComboBox { DropDownStyle = ComboBoxStyle.DropDownList, Width = 220, AccessibleName = "Ribbon" };
        private readonly CheckBox _scratch = new CheckBox { Text = "Hide the tabs of Access", AutoSize = true, Margin = new Padding(12, 7, 3, 0) };
        private readonly TreeView _tree = new TreeView { Dock = DockStyle.Fill, HideSelection = false, AccessibleName = "Ribbon elements" };
        private readonly TableLayoutPanel _fields = new TableLayoutPanel { Dock = DockStyle.Fill, ColumnCount = 2, AutoScroll = true, Padding = new Padding(12, 0, SystemInformation.VerticalScrollBarWidth + 4, 0) };
        private readonly TextBox _xml = new TextBox { Multiline = true, AcceptsTab = true, AcceptsReturn = true, WordWrap = false, ScrollBars = ScrollBars.Both, Dock = DockStyle.Fill, Font = new Font("Consolas", 9.5f), MaxLength = 0, AccessibleName = "XML" };
        private readonly TextBox _problems = new TextBox { Multiline = true, ReadOnly = true, ScrollBars = ScrollBars.Vertical, Dock = DockStyle.Bottom, Height = 76, AccessibleName = "Problems" };
        private readonly Panel _preview = new Panel { Dock = DockStyle.Top, Height = 112, BackColor = SystemColors.ControlLightLight, BorderStyle = BorderStyle.FixedSingle, AccessibleName = "Preview" };
        private readonly TextBox _hint = new TextBox { Multiline = true, ReadOnly = true, ScrollBars = ScrollBars.Vertical, Dock = DockStyle.Bottom, Height = 110, TabStop = false, AccessibleName = "Help for the field" };
        private readonly ToolTip _tips = new ToolTip { AutoPopDelay = 20000 };
        private readonly TabControl _tabs = new TabControl { Dock = DockStyle.Fill };
        private readonly Button _save = new Button { Text = "Save" };
        private bool _loading, _changed;

        /// <summary>The ribbons to save, or null when cancelled.</summary>
        public IReadOnlyDictionary<string, string> Result { get; private set; }

        public RibbonForm(AccessApplication access, IDictionary<string, string> ribbons, string[] module, IReadOnlyList<LinkTarget> targets)
        {
            _access = access;
            _targets = targets;
            foreach (var ribbon in ribbons)
            {
                var document = RibbonXml.Parse(ribbon.Value);
                RibbonCode.Unlink(document, module);
                _ribbons[ribbon.Key] = document;
            }
            Text = "Rubberduck - Ribbon Designer";
            Size = new Size(1040, 720);
            ShowInTaskbar = false;
            MinimizeBox = false;

            Button Command(string text, Action action)
            {
                var button = new Button { Text = text };
                button.Click += (s, e) => action();
                return button;
            }
            var top = new FlowLayoutPanel { Dock = DockStyle.Top, AutoSize = true, Padding = new Padding(0, 0, 0, 6) };
            top.Controls.AddRange(new Control[] { new Label { Text = "Ribbon", AutoSize = true, Margin = new Padding(3, 8, 3, 0) }, _ribbon, Command("New...", NewRibbon), Command("Delete", DeleteRibbon), _scratch });
            var add = new Button { Text = "Add..." };
            add.Click += (s, e) => ShowAdd(add);
            var edit = new FlowLayoutPanel { Dock = DockStyle.Bottom, AutoSize = true };
            edit.Controls.AddRange(new Control[] { add, Command("Up", () => Move(-1)), Command("Down", () => Move(1)), Command("Remove", RemoveElement) });
            var left = new Panel { Dock = DockStyle.Fill };
            left.Controls.Add(_tree);
            left.Controls.Add(edit);
            var design = new TabPage("Design") { Padding = new Padding(8), UseVisualStyleBackColor = true };
            design.Controls.Add(left);
            var right = new Panel { Dock = DockStyle.Right, Width = 380 };
            right.Controls.Add(_fields);
            right.Controls.Add(_hint);
            design.Controls.Add(right);
            design.Controls.Add(_preview);
            var source = new TabPage("XML") { Padding = new Padding(8), UseVisualStyleBackColor = true };
            source.Controls.Add(_xml);
            _tabs.TabPages.AddRange(new[] { design, source });
            _fields.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
            _fields.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));
            var cancel = new Button { Text = "Cancel", DialogResult = DialogResult.Cancel };
            var buttons = new FlowLayoutPanel { Dock = DockStyle.Bottom, AutoSize = true, FlowDirection = FlowDirection.RightToLeft };
            buttons.Controls.AddRange(new Control[] { cancel, _save, Command("Help (F1)", ShowHelp) });
            Controls.Add(_tabs);
            Controls.Add(top);
            Controls.Add(_problems);
            Controls.Add(buttons);
            CancelButton = cancel;

            _ribbon.SelectedIndexChanged += (s, e) => FillTree(null);
            _tree.AfterSelect += (s, e) => ShowElement();
            _preview.Paint += (s, e) => PaintPreview(e.Graphics);
            _scratch.CheckedChanged += (s, e) => { if (!_loading && Current != null) { RibbonXml.Tabs(Current).Parent.SetAttributeValue("startFromScratch", _scratch.Checked ? "true" : "false"); Changed(); } };
            _tabs.Selecting += (s, e) => { if (e.TabPageIndex == 1) _xml.Text = Current == null ? string.Empty : RibbonXml.Text(Current); else e.Cancel = !ReadXml(); if (!e.Cancel) top.Enabled = e.TabPageIndex == 0; };
            _xml.TextChanged += (s, e) => { if (_tabs.SelectedIndex == 1) _changed = true; };
            _save.Click += (s, e) => Save();
            FormClosing += (s, e) =>
            {
                if (Result == null && _changed) e.Cancel = MessageBox.Show(this, "Discard your changes?", Text, MessageBoxButtons.YesNo, MessageBoxIcon.Question, MessageBoxDefaultButton.Button2) != DialogResult.Yes;
            };
            Disposed += (s, e) => { _tips.Dispose(); foreach (var image in _images.Values) image?.Dispose(); };
            FillRibbons(null);
        }

        private XDocument Current => _ribbon.SelectedItem is string name && _ribbons.TryGetValue(name, out var document) ? document : null;
        private XElement Element => _tree.SelectedNode?.Tag as XElement;

        private Image Picture(string idMso, int size)
        {
            var key = idMso + "|" + size;
            if (!_images.TryGetValue(key, out var image)) _images[key] = image = _access.OfficeImage(idMso, size);
            return image;
        }

        private void FillRibbons(string select)
        {
            _ribbon.Items.Clear();
            _ribbon.Items.AddRange(_ribbons.Keys.OrderBy(name => name).ToArray<object>());
            if (_ribbon.Items.Count > 0) _ribbon.SelectedItem = select ?? _ribbon.Items[0];
            else FillTree(null);
        }

        private void FillTree(XElement select)
        {
            if (_tabs.SelectedIndex == 1) _xml.Text = Current == null ? string.Empty : RibbonXml.Text(Current);
            _tree.BeginUpdate();
            _tree.Nodes.Clear();
            void Fill(TreeNodeCollection nodes, XElement parent)
            {
                foreach (var element in parent.Elements())
                {
                    var node = new TreeNode(NodeText(element)) { Tag = element };
                    nodes.Add(node);
                    Fill(node.Nodes, element);
                    node.Expand();
                    if (element == select) _tree.SelectedNode = node;
                }
            }
            if (Current != null) Fill(_tree.Nodes, RibbonXml.Tabs(Current));
            if (_tree.SelectedNode == null && _tree.Nodes.Count > 0) _tree.SelectedNode = _tree.Nodes[0];
            _tree.EndUpdate();
            _loading = true;
            _scratch.Enabled = Current != null;
            _scratch.Checked = Current != null && Regex.IsMatch((string)RibbonXml.Tabs(Current).Parent.Attribute("startFromScratch") ?? "", "^(?:true|1)$");
            _loading = false;
            ShowElement();
            Check();
        }

        private static string NodeText(XElement element) =>
            $"{(string)element.Attribute("label") ?? (string)element.Attribute("idMso") ?? (string)element.Attribute("id") ?? ""}   ({RibbonXml.Title(element.Name.LocalName)})".TrimStart();

        private void ShowElement()
        {
            _loading = true;
            _fields.SuspendLayout();
            foreach (var control in _fields.Controls.Cast<Control>().ToList()) control.Dispose();
            _fields.Controls.Clear();
            _fields.RowStyles.Clear();
            _fields.RowCount = 0;
            var element = Element;
            if (element != null)
            {
                foreach (var attribute in RibbonXml.Attributes(element))
                {
                    var callback = RibbonXml.Parameters(element.Name.LocalName, attribute);
                    var choices = attribute == "imageMso" ? CommonImages : callback != null ? _targets.Where(t => t.Required == 0 && Regex.IsMatch(attribute, "^on") || t.Required == callback.Split(',').Length).Select(t => t.FullName).OrderBy(n => n).ToArray() : RibbonXml.Choices(attribute);
                    var fixedList = RibbonXml.Choices(attribute) != null;
                    Control editor = choices == null ? (Control)new TextBox() : new ComboBox { DropDownStyle = fixedList ? ComboBoxStyle.DropDownList : ComboBoxStyle.DropDown };
                    var value = (string)element.Attribute(attribute) ?? string.Empty;
                    if (editor is ComboBox combo)
                    {
                        combo.Items.AddRange(choices.ToArray<object>());
                        if (fixedList && !combo.Items.Contains(value)) combo.Items.Add(value);
                        if (!fixedList) { combo.AutoCompleteMode = AutoCompleteMode.Suggest; combo.AutoCompleteSource = AutoCompleteSource.ListItems; }
                    }
                    editor.Dock = DockStyle.Fill;
                    editor.AccessibleName = attribute;
                    editor.Tag = attribute;
                    editor.Enter += (s, e) => ShowHint(attribute);
                    editor.Text = value;
                    editor.TextChanged += (s, e) =>
                    {
                        if (_loading) return;
                        element.SetAttributeValue(attribute, editor.Text.Length == 0 ? null : editor.Text);
                        if (_tree.SelectedNode?.Tag == element) _tree.SelectedNode.Text = NodeText(element);
                        Changed();
                    };
                    var caption = new Label { Text = callback != null && attribute == "onAction" ? "Procedure" : attribute, AutoSize = true, Margin = new Padding(3, 7, 6, 3) };
                    if (MenuHelp.ForAttribute(attribute) is HelpTopic help) _tips.SetToolTip(caption, help.Text);
                    _fields.Controls.Add(caption, 0, _fields.RowCount);
                    _fields.Controls.Add(editor, 1, _fields.RowCount++);
                }
            }
            _fields.ResumeLayout();
            _hint.Text = element == null ? string.Empty : MenuHelp.ForElement(element.Name.LocalName)?.Text ?? string.Empty;
            _loading = false;
            _preview.Invalidate();
        }

        private void ShowHint(string attribute)
        {
            var topic = MenuHelp.ForAttribute(attribute);
            var parameters = Element == null ? null : RibbonXml.Parameters(Element.Name.LocalName, attribute);
            _hint.Text = topic == null ? string.Empty : (parameters == null ? string.Empty : $"Parameters: ({parameters})\r\n\r\n") + topic.Text + (parameters == null && topic.Example.Length > 0 ? "\r\n\r\nExample: " + topic.Example : parameters != null ? "\r\n\r\nF1 shows examples." : string.Empty);
        }

        private void ShowHelp()
        {
            var field = _fields.Controls.Cast<Control>().FirstOrDefault(control => control.ContainsFocus)?.Tag as string;
            var topic = field != null ? MenuHelp.ForAttribute(field) : _tree.Focused && Element != null ? MenuHelp.ForElement(Element.Name.LocalName) : null;
            using (var form = new HelpForm("Ribbon Designer", MenuHelp.Ribbon, topic)) form.ShowDialog(this);
        }

        protected override bool ProcessCmdKey(ref Message msg, Keys keyData)
        {
            if (keyData != Keys.F1) return base.ProcessCmdKey(ref msg, keyData);
            ShowHelp();
            return true;
        }

        private void Changed()
        {
            _changed = true;
            _preview.Invalidate();
            Check();
        }

        private void Check()
        {
            var problems = _ribbons.SelectMany(ribbon => RibbonXml.Problems(ribbon.Value, _targets, image => Picture(image, 16) != null).Select(p => (_ribbons.Count > 1 ? ribbon.Key + " - " : "") + p)).ToList();
            _problems.ForeColor = problems.Count > 0 ? Color.Firebrick : SystemColors.ControlText;
            _problems.Text = problems.Count > 0 ? string.Join("\r\n", problems) : _ribbons.Count == 0 ? "Press New to make a ribbon." : "Everything is ready to save.";
            _save.Enabled = problems.Count == 0;
        }

        private bool ReadXml()
        {
            if (Current == null) return true;
            try
            {
                var document = RibbonXml.Parse(_xml.Text);
                if (RibbonXml.Text(document) == RibbonXml.Text(Current)) return true;
                _ribbons[(string)_ribbon.SelectedItem] = document;
                _changed = true;
                _loading = true;
                FillTree(null);
                return true;
            }
            catch (InvalidOperationException exception)
            {
                MessageBox.Show(this, exception.Message, Text, MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return false;
            }
        }

        private void Save()
        {
            if (_tabs.SelectedIndex == 1 && !ReadXml()) return;
            Check();
            if (!_save.Enabled) return;
            Result = _ribbons.ToDictionary(ribbon => ribbon.Key, ribbon => RibbonXml.Text(ribbon.Value), StringComparer.OrdinalIgnoreCase);
            Close();
        }

        private void NewRibbon()
        {
            if (_tabs.SelectedIndex == 1 && !ReadXml()) return;
            var answer = PromptForm.Ask("New Ribbon", ("Name", "rbnMain"), ("Label of its first tab", "Home"));
            if (answer == null || answer[0].Trim().Length == 0) return;
            if (_ribbons.ContainsKey(answer[0].Trim())) { MessageBox.Show(this, "There already is a ribbon with this name.", Text); return; }
            _ribbons[answer[0].Trim()] = RibbonXml.Parse(RibbonXml.New(answer[1]));
            _changed = true;
            FillRibbons(answer[0].Trim());
        }

        private void DeleteRibbon()
        {
            if (!(_ribbon.SelectedItem is string name) || MessageBox.Show(this, $"Delete the ribbon '{name}'? Forms and reports that use it keep its name.", Text, MessageBoxButtons.YesNo, MessageBoxIcon.Question, MessageBoxDefaultButton.Button2) != DialogResult.Yes) return;
            _ribbons.Remove(name);
            _changed = true;
            FillRibbons(null);
        }

        private void ShowAdd(Control below)
        {
            if (Current == null) { NewRibbon(); return; }
            var menu = new ContextMenuStrip();
            foreach (var (name, title) in RibbonXml.Addable)
            {
                // Into the selected element, or else next to it, or into one of the elements around it.
                var parent = Element;
                while (parent != null && !RibbonXml.Allows(parent.Name.LocalName, name)) parent = parent.Parent;
                if (name == "tab") parent = RibbonXml.Tabs(Current);
                if (parent == null) continue;
                var into = parent;
                menu.Items.Add(title, null, (s, e) =>
                {
                    var added = RibbonXml.Add(into, name);
                    _changed = true;
                    FillTree(added);
                });
            }
            menu.Closed += (s, e) => CodeToolRunner.Later(menu.Dispose);
            menu.Show(below, new Point(0, below.Height));
        }

        private void Move(int by)
        {
            var element = Element;
            var other = by < 0 ? element?.ElementsBeforeSelf().LastOrDefault() : element?.ElementsAfterSelf().FirstOrDefault();
            if (other == null) return;
            element.Remove();
            if (by < 0) other.AddBeforeSelf(element);
            else other.AddAfterSelf(element);
            _changed = true;
            FillTree(element);
        }

        private void RemoveElement()
        {
            if (Element == null) return;
            Element.Remove();
            _changed = true;
            FillTree(null);
        }

        // A sketch of the selected tab.
        private void PaintPreview(Graphics g)
        {
            var tab = Element?.AncestorsAndSelf().FirstOrDefault(e => e.Name.LocalName == "tab");
            if (tab == null) return;
            var line = Font.Height + 5;
            var x = 8;
            foreach (var group in tab.Elements().Where(e => e.Name.LocalName == "group"))
            {
                var left = x;
                var row = 0;
                var width = 0;
                foreach (var control in group.Elements())
                {
                    var name = control.Name.LocalName;
                    if (name == "separator") { if (row > 0) { x += width + 6; row = width = 0; } g.DrawLine(SystemPens.ControlDark, x, 8, x, 80); x += 6; continue; }
                    var text = (string)control.Attribute("label") ?? (string)control.Attribute("idMso") ?? name;
                    var picture = control.Attribute("imageMso") is XAttribute image ? image.Value : name == "control" ? (string)control.Attribute("idMso") : null;
                    if ((string)control.Attribute("size") == "large")
                    {
                        if (row > 0) { x += width + 6; row = width = 0; }
                        var large = Math.Max(48, TextRenderer.MeasureText(text, Font).Width);
                        var icon = picture == null ? null : Picture(picture, 32);
                        if (icon != null) g.DrawImage(icon, x + (large - 32) / 2, 8, 32, 32);
                        TextRenderer.DrawText(g, text, Font, new Rectangle(x, 44, large, line), SystemColors.ControlText, TextFormatFlags.HorizontalCenter);
                        x += large + 6;
                    }
                    else
                    {
                        var icon = picture == null ? null : Picture(picture, 16);
                        if (icon != null) g.DrawImage(icon, x, 8 + row * line, 16, 16);
                        TextRenderer.DrawText(g, text, Font, new Point(x + 20, 6 + row * line), SystemColors.ControlText);
                        width = Math.Max(width, 24 + TextRenderer.MeasureText(text, Font).Width);
                        if (++row == 3) { x += width + 6; row = width = 0; }
                    }
                }
                x += row > 0 ? width + 6 : 0;
                var label = (string)group.Attribute("label") ?? (string)group.Attribute("idMso") ?? string.Empty;
                x = Math.Max(x, left + TextRenderer.MeasureText(label, Font).Width + 8);
                TextRenderer.DrawText(g, label, Font, new Rectangle(left, _preview.ClientSize.Height - line - 2, x - left, line), SystemColors.GrayText, TextFormatFlags.HorizontalCenter);
                g.DrawLine(SystemPens.ControlLight, x, 4, x, _preview.ClientSize.Height - 4);
                x += 8;
            }
        }
    }
}
