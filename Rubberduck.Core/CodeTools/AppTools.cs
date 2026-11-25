using System;
using System.Collections.Generic;
using System.Drawing;
using System.IO.Abstractions;
using System.Linq;
using System.Runtime.InteropServices;
using System.Text;
using System.Text.RegularExpressions;
using System.Windows.Forms;
using Rubberduck.Parsing.VBA;
using Rubberduck.UI.Progress;
using Rubberduck.VBEditor;
using Rubberduck.VBEditor.SafeComWrappers.Abstract;

namespace Rubberduck.CodeTools
{
    /// <summary>Reads all texts of the open Access application, and renames objects with everything that refers to them.</summary>
    internal sealed class AppRenamer
    {
        private readonly AccessApplication _access;
        private readonly IFileSystem _files;

        public AppRenamer(AccessApplication access, IFileSystem files)
        {
            _access = access;
            _files = files;
        }

        private static AppTextKind KindOf(int type) => type == 2 ? AppTextKind.Form : type == 3 ? AppTextKind.Report : type == 4 ? AppTextKind.Macro : AppTextKind.Module;

        /// <summary>Open forms and reports.</summary>
        public IReadOnlyList<string> OpenObjects()
        {
            using (var com = new ComScope())
            {
                var project = com.Get(_access.Application, "CurrentProject");
                return new[] { "AllForms", "AllReports" }.SelectMany(kind => com.Items(com.Get(project, kind))).Where(item => Convert.ToBoolean(com.Get(item, "IsLoaded"))).Select(item => com.Text(item, "Name")).ToList();
            }
        }

        private object Component(ComScope com, string name) =>
            com.Get(com.Get(com.Get(com.Get(_access.Application, "VBE"), "ActiveVBProject"), "VBComponents"), "Item", name);

        public IReadOnlyList<string> UnsavedModules()
        {
            using (var com = new ComScope())
            {
                var components = com.Get(com.Get(com.Get(_access.Application, "VBE"), "ActiveVBProject"), "VBComponents");
                return Enumerable.Range(1, Convert.ToInt32(com.Get(components, "Count"))).Select(i => com.Get(components, "Item", i))
                    .Where(component => !Convert.ToBoolean(com.Get(component, "Saved"))).Select(component => com.Text(component, "Name")).ToList();
            }
        }

        /// <summary>The texts; open forms and reports are left out (exporting them could ask to save) and named in <paramref name="skipped"/>.</summary>
        public IReadOnlyList<AppText> Texts(DbSchema schema, Action<int, string> report, List<string> skipped)
        {
            var open = new HashSet<string>(OpenObjects());
            var texts = schema.Queries.Select(query => AppText.Query(query.Key, query.Value)).ToList();
            var done = 0;
            foreach (var item in _access.Objects())
            {
                report?.Invoke(done++, item.Name);
                if (item.Type == 5)
                {
                    using (var com = new ComScope())
                    {
                        var module = com.Get(Component(com, item.Name), "CodeModule");
                        var count = Convert.ToInt32(com.Get(module, "CountOfLines"));
                        texts.Add(AppText.Module(item.Name, count == 0 ? new string[0] : VbaCode.Split(Convert.ToString(com.Get(module, "Lines", 1, count)))));
                    }
                }
                else if ((item.Type == 2 || item.Type == 3) && open.Contains(item.Name)) skipped.Add(item.Name);
                else texts.Add(AppText.Design(KindOf(item.Type), item.Name, _access.ObjectText(item.Type, item.Name)));
            }
            using (var com = new ComScope())
            {
                var tables = com.Get(com.Call(_access.Application, "CurrentDb"), "TableDefs");
                foreach (var table in schema.Tables.Where(table => table.Fields.Count > 0))
                {
                    var strings = new List<(string, string)>();
                    var definition = com.Get(tables, "Item", table.Name);
                    void Read(object owner, string property, string title)
                    {
                        var value = TryProperty(com, owner, property);
                        if (!string.IsNullOrEmpty(value)) strings.Add((title, value));
                    }
                    if (!table.Linked) Read(definition, "ValidationRule", "Rule");
                    foreach (var field in table.Fields)
                    {
                        var item = com.Get(com.Get(definition, "Fields"), "Item", field.Name);
                        Read(item, "RowSource", "RowSource of " + field.Name);
                        if (field.Calculated) Read(item, "Expression", "Expression of " + field.Name);
                        else if (!table.Linked) Read(item, "ValidationRule", "Rule of " + field.Name);
                    }
                    texts.Add(AppText.Table(table.Name, strings));
                }
            }
            return texts;
        }

        /// <summary>Texts that name start objects: the start form and the ribbon.</summary>
        public IReadOnlyList<string> StartObjects()
        {
            using (var com = new ComScope())
            {
                var db = com.Call(_access.Application, "CurrentDb");
                return new[] { "StartupForm", "CustomRibbonID" }.Select(name => TryProperty(com, db, name)).Where(value => value != null).ToList();
            }
        }

        private static string TryProperty(ComScope com, object owner, string property)
        {
            try { return com.Text(com.Get(com.Get(owner, "Properties"), "Item", property), "Value"); }
            catch (Exception) { return null; } // not every object has the property
        }

        /// <summary>Relations and indexes that use the field or table; Access changes them itself.</summary>
        public IReadOnlyList<string> Relations(AppTarget target)
        {
            var result = new List<string>();
            if (target.Kind != AppKind.Table && target.Kind != AppKind.Field) return result;
            bool Same(string a, string b) => string.Equals(a, b, StringComparison.OrdinalIgnoreCase);
            var table = target.Kind == AppKind.Table ? target.Name : target.Owner;
            using (var com = new ComScope())
            {
                foreach (var relation in com.Items(com.Get(com.Call(_access.Application, "CurrentDb"), "Relations")))
                {
                    var (primary, foreign) = (com.Text(relation, "Table"), com.Text(relation, "ForeignTable"));
                    var fields = com.Items(com.Get(relation, "Fields")).Select(field => (Name: com.Text(field, "Name"), Foreign: com.Text(field, "ForeignName"))).ToList();
                    if (Same(primary, table) && (target.Kind == AppKind.Table || fields.Any(f => Same(f.Name, target.Name))) || Same(foreign, table) && (target.Kind == AppKind.Table || fields.Any(f => Same(f.Foreign, target.Name))))
                    {
                        result.Add($"{primary}({string.Join(", ", fields.Select(f => f.Name))}) - {foreign}({string.Join(", ", fields.Select(f => f.Foreign))})");
                    }
                }
            }
            return result;
        }

        /// <summary>Why the rename cannot be done, or null.</summary>
        public string Problem(AppTarget target, string newName, DbSchema schema, IReadOnlyList<AppHit> hits)
        {
            bool Taken(IEnumerable<string> names) => !string.Equals(target.Name, newName, StringComparison.OrdinalIgnoreCase) && names.Contains(newName, StringComparer.OrdinalIgnoreCase);
            if (!Regex.IsMatch(newName, "^[^.!`\\[\\]\"\x00-\x1F]{1,64}$") || newName.Trim() != newName) return "The new name is not valid.";
            if (newName == target.Name) return "The new name is the old one.";
            var open = OpenObjects();
            if (open.Count > 0) return "Close these forms and reports first: " + string.Join(", ", open);
            var unsaved = UnsavedModules();
            if (unsaved.Count > 0) return "Save your code first (Ctrl+S). Not saved: " + string.Join(", ", unsaved);
            switch (target.Kind)
            {
                case AppKind.Table:
                case AppKind.Query:
                    if (Taken(schema.Tables.Select(table => table.Name).Concat(schema.Queries.Keys))) return $"There already is a table or query '{newName}'.";
                    break;
                case AppKind.Field:
                    var owner = schema.Table(target.Owner);
                    if (owner.Linked) return "Fields of linked tables are renamed in their own database.";
                    if (Taken(owner.Fields.Select(field => field.Name))) return $"There already is a field '{newName}'.";
                    var calculated = hits.FirstOrDefault(hit => hit.Part.Property.StartsWith("Expression of "));
                    if (calculated != null) return $"The {calculated.Part.Property.ToLowerInvariant()} (calculated field) uses it, and Access does not let that be changed.";
                    break;
                case AppKind.Control:
                    if (Taken(_access.ControlNames(target.OwnerIsReport ? 3 : 2, target.Owner))) return $"There already is a control '{newName}'.";
                    break;
                default:
                    var type = target.Kind == AppKind.Form ? 2 : target.Kind == AppKind.Report ? 3 : 4;
                    if (Taken(_access.Objects().Where(item => item.Type == type).Select(item => item.Name))) return $"There already is a {target.Kind.ToString().ToLowerInvariant()} '{newName}'.";
                    break;
            }
            return null;
        }

        /// <summary>Renames the object and changes the hits. If anything fails, everything done so far is undone.</summary>
        public void Rename(AppTarget target, string newName, IReadOnlyList<AppHit> hits)
        {
            var undo = new Stack<Action>();
            try
            {
                RenameObject(target, target.Name, newName);
                if (target.Kind != AppKind.Control) undo.Push(() => RenameObject(target, newName, target.Name));
                foreach (var group in hits.GroupBy(hit => hit.Part.Owner))
                {
                    var text = group.Key;
                    var renamed = text.Kind.ToString() == target.Kind.ToString() && string.Equals(text.Name, target.Name, StringComparison.OrdinalIgnoreCase) ? newName : text.Name;
                    if (text.Kind == AppTextKind.Table)
                    {
                        foreach (var part in group.GroupBy(hit => hit.Part))
                        {
                            // a look-up of the renamed field itself
                            var field = Regex.Replace(part.Key.Property, "^.* of ", "");
                            if (target.Kind == AppKind.Field && text.Name == target.Owner && string.Equals(field, target.Name, StringComparison.OrdinalIgnoreCase)) field = newName;
                            undo.Push(() => WriteTable(renamed, part.Key.Property, field, part.Key.Text));
                            WriteTable(renamed, part.Key.Property, field, AppText.Apply(part.Key, part, newName));
                        }
                        continue;
                    }
                    var changed = text.Apply(group, newName);
                    undo.Push(() => Write(text.Kind, renamed, text.Lines));
                    Write(text.Kind, renamed, changed);
                }
            }
            catch (Exception exception)
            {
                var failed = new List<string>();
                while (undo.Count > 0)
                {
                    try { undo.Pop()(); }
                    catch (Exception undoException) { failed.Add(undoException.Message); }
                }
                throw new InvalidOperationException("Nothing was renamed: " + exception.Message + (failed.Count == 0 ? "" : "\r\nNot everything could be put back, use the backup:\r\n" + string.Join("\r\n", failed)), exception);
            }
        }

        private void RenameObject(AppTarget target, string from, string to)
        {
            using (var com = new ComScope())
            {
                if (target.Kind == AppKind.Form || target.Kind == AppKind.Report || target.Kind == AppKind.Macro)
                {
                    com.Call(com.Get(_access.Application, "DoCmd"), "Rename", to, target.Kind == AppKind.Form ? 2 : target.Kind == AppKind.Report ? 3 : 4, from);
                    return;
                }
                var db = com.Call(_access.Application, "CurrentDb");
                switch (target.Kind)
                {
                    case AppKind.Table: com.Set(com.Get(com.Get(db, "TableDefs"), "Item", from), "Name", to); break;
                    case AppKind.Query: com.Set(com.Get(com.Get(db, "QueryDefs"), "Item", from), "Name", to); break;
                    case AppKind.Field: com.Set(com.Get(com.Get(com.Get(com.Get(db, "TableDefs"), "Item", target.Owner), "Fields"), "Item", from), "Name", to); break;
                }
                com.Call(_access.Application, "RefreshDatabaseWindow");
            }
        }

        private void WriteTable(string table, string property, string field, string value)
        {
            using (var com = new ComScope())
            {
                var definition = com.Get(com.Get(com.Call(_access.Application, "CurrentDb"), "TableDefs"), "Item", table);
                var owner = property == "Rule" ? definition : com.Get(com.Get(definition, "Fields"), "Item", field);
                com.Set(com.Get(com.Get(owner, "Properties"), "Item", property.StartsWith("Rule") ? "ValidationRule" : "RowSource"), "Value", value);
            }
        }

        public void Write(AppTextKind kind, string name, string[] lines)
        {
            using (var com = new ComScope())
            {
                if (kind == AppTextKind.Query)
                {
                    com.Set(com.Get(com.Get(com.Call(_access.Application, "CurrentDb"), "QueryDefs"), "Item", name), "SQL", lines[0]);
                    return;
                }
                var doCmd = com.Get(_access.Application, "DoCmd");
                if (kind == AppTextKind.Module)
                {
                    var module = com.Get(Component(com, name), "CodeModule");
                    for (var i = 0; i < lines.Length; i++)
                    {
                        if (Convert.ToString(com.Get(module, "Lines", i + 1, 1)) != lines[i]) com.Call(module, "ReplaceLine", i + 1, lines[i]);
                    }
                    com.Call(doCmd, "Save", 5, name);
                    return;
                }
                var path = _files.Path.GetTempFileName();
                try
                {
                    _files.File.WriteAllText(path, VbaCode.Join(lines), Encoding.Unicode);
                    com.Call(_access.Application, "LoadFromText", kind == AppTextKind.Form ? 2 : kind == AppTextKind.Report ? 3 : 4, name, path);
                }
                finally
                {
                    _files.File.Delete(path);
                }
            }
        }

        /// <summary>Copies the database and the exported objects; returns the folder.</summary>
        public string Backup(IProgressReporter progress)
        {
            var folder = _files.Path.Combine(_files.Path.GetTempPath(), "rubberduck-rename-backup-" + DateTime.Now.ToString("yyyyMMdd-HHmmss"));
            var failed = _access.Export(folder, progress).Failed;
            if (failed.Count > 0) throw new InvalidOperationException("The backup failed:\r\n" + string.Join("\r\n", failed));
            try
            {
                string database;
                using (var com = new ComScope()) database = com.Text(com.Get(_access.Application, "CurrentProject"), "FullName");
                using (var source = _files.FileStream.Create(database, System.IO.FileMode.Open, System.IO.FileAccess.Read, System.IO.FileShare.ReadWrite))
                using (var copy = _files.File.Create(_files.Path.Combine(folder, _files.Path.GetFileName(database))))
                {
                    source.CopyTo(copy);
                }
            }
            catch (System.IO.IOException)
            {
                // opened exclusively: the exported objects are the backup
            }
            return folder;
        }
    }

    public sealed class AppToolSet : ICodeToolSet
    {
        private readonly IVBE _vbe;
        private readonly RubberduckParserState _state;
        private readonly IProgressRunner _progress;
        private readonly AccessApplication _access;
        private readonly AppRenamer _renamer;

        public AppToolSet(IVBE vbe, RubberduckParserState state, IProgressRunner progress, IFileSystem files)
        {
            _vbe = vbe;
            _state = state;
            _progress = progress;
            _access = new AccessApplication(vbe, files);
            _renamer = new AppRenamer(_access, files);
        }

        public IEnumerable<CodeTool> Tools()
        {
            if (!AccessApplication.IsHost) yield break;
            yield return new CodeTool("Application", "Where Used...", WhereUsed);
            yield return new CodeTool("Application", "Rename in Application...", Rename);
        }

        private AppTarget AskTarget(string title, DbSchema schema)
        {
            var kind = PromptForm.Ask(title, PromptField.Choice("Kind", Enum.GetNames(typeof(AppKind))));
            if (kind == null)
            {
                return null;
            }
            var target = new AppTarget { Kind = (AppKind)Enum.Parse(typeof(AppKind), kind[0]) };
            string Choose(string label, IEnumerable<string> names)
            {
                var list = names.OrderBy(name => name).ToList();
                if (list.Count == 0) throw new InvalidOperationException("There is nothing to choose.");
                return PromptForm.Ask(title, PromptField.Choice(label, list))?[0];
            }
            IEnumerable<string> Objects(int type) => _access.Objects().Where(item => item.Type == type).Select(item => item.Name);
            switch (target.Kind)
            {
                case AppKind.Table: target.Name = Choose("Table", schema.Tables.Select(table => table.Name)); break;
                case AppKind.Query: target.Name = Choose("Query", schema.Queries.Keys); break;
                case AppKind.Form: target.Name = Choose("Form", Objects(2)); break;
                case AppKind.Report: target.Name = Choose("Report", Objects(3)); break;
                case AppKind.Macro: target.Name = Choose("Macro", Objects(4)); break;
                case AppKind.Field:
                    target.Owner = Choose("Table", schema.Tables.Select(table => table.Name));
                    if (target.Owner == null) return null;
                    target.Name = Choose("Field of " + target.Owner, schema.Table(target.Owner).Fields.Select(field => field.Name));
                    break;
                case AppKind.Control:
                    var owner = Choose("Form or report", Objects(2).Select(name => "Form " + name).Concat(Objects(3).Select(name => "Report " + name)));
                    if (owner == null) return null;
                    target.OwnerIsReport = owner.StartsWith("Report ");
                    target.Owner = owner.Substring(owner.IndexOf(' ') + 1);
                    target.Name = Choose("Control of " + target.Owner, _access.ControlNames(target.OwnerIsReport ? 3 : 2, target.Owner));
                    break;
            }
            return target.Name == null ? null : target;
        }

        private IReadOnlyList<AppHit> Find(AppTarget target, DbSchema schema, List<string> skipped)
        {
            IReadOnlyList<AppHit> hits = null;
            _progress.Run("Rubberduck - Search Application", _access.Objects().Count, progress =>
            {
                var texts = _renamer.Texts(schema, (done, name) =>
                {
                    if (progress.CancellationRequested) throw new OperationCanceledException();
                    progress.Report(done, name);
                }, skipped);
                hits = AppReferences.Find(target, schema, texts);
            });
            return hits;
        }

        private void WhereUsed()
        {
            var schema = _access.Schema();
            var target = AskTarget("Where Used", schema);
            if (target == null)
            {
                return;
            }
            var skipped = new List<string>();
            IReadOnlyList<AppHit> hits;
            try { hits = Find(target, schema, skipped); }
            catch (OperationCanceledException) { return; }
            if (hits == null) return;
            var relations = _renamer.Relations(target);
            var form = new TreeForm("Where Used: " + target.Title);
            void Root(string title, IReadOnlyList<AppHit> list) => form.AddRoot($"{title} ({list.Count})", () => list.GroupBy(hit => hit.Part.Owner).Select(group =>
                new TreeForm.Item($"{group.Key.Kind} {group.Key.Name} ({group.Count()})", () => group.Select(hit => new TreeForm.Item(hit.Place.Substring(hit.Place.IndexOf(", ", StringComparison.Ordinal) + 1).Trim() + ":  " + hit.Before, null, () => Open(hit.Part))), () => Open(group.First().Part))));
            Root("References", hits.Where(hit => hit.Certain).ToList());
            Root("Possible references", hits.Where(hit => !hit.Certain).ToList());
            if (relations.Count > 0) form.AddRoot($"Relationships ({relations.Count})", () => relations.Select(relation => new TreeForm.Item(relation, null, null)));
            if (skipped.Count > 0) form.AddRoot("Not searched because they are open", () => skipped.Select(name => new TreeForm.Item(name, null, null)));
            form.Show();
        }

        private void Open(AppPart part)
        {
            var text = part.Owner;
            if (part.IsCode)
            {
                var module = text.Kind == AppTextKind.Module ? text.Name : text.Kind + "_" + text.Name;
                using (var project = _vbe.ActiveVBProject)
                using (var components = project.VBComponents)
                using (var component = components[module])
                using (var code = component.CodeModule)
                using (var pane = code.CodePane)
                {
                    pane.Show();
                    pane.Selection = new Selection(part.CodeLine, 1, part.CodeLine, 1);
                }
                return;
            }
            using (var com = new ComScope())
            {
                com.Set(_access.Application, "Visible", true);
                var doCmd = com.Get(_access.Application, "DoCmd");
                switch (text.Kind)
                {
                    case AppTextKind.Query: com.Call(doCmd, "OpenQuery", text.Name, 1); break;
                    case AppTextKind.Table: com.Call(doCmd, "OpenTable", text.Name, 1); break;
                    case AppTextKind.Form: com.Call(doCmd, "OpenForm", text.Name, 1); break;
                    case AppTextKind.Report: com.Call(doCmd, "OpenReport", text.Name, 1); break;
                    default: com.Call(doCmd, "SelectObject", 4, text.Name, true); break;
                }
            }
        }

        private void Rename()
        {
            var schema = _access.Schema();
            var target = AskTarget("Rename in Application", schema);
            var answer = target == null ? null : PromptForm.Ask("Rename " + target.Title, ("New name", target.Name));
            if (answer == null)
            {
                return;
            }
            var newName = answer[0].Trim();
            var problem = _renamer.Problem(target, newName, schema, new AppHit[0]);
            if (problem != null) throw new InvalidOperationException(problem);
            IReadOnlyList<AppHit> hits;
            try { hits = Find(target, schema, new List<string>()); }
            catch (OperationCanceledException) { return; }
            if (hits == null) return;
            problem = _renamer.Problem(target, newName, schema, hits);
            if (problem != null) throw new InvalidOperationException(problem);
            var chosen = RenamePreviewForm.Ask(target, newName, hits, _renamer.Relations(target));
            if (chosen == null)
            {
                return;
            }
            string backup = null;
            if (!_progress.Run("Rubberduck - Back Up", _access.Objects().Count, progress => backup = _renamer.Backup(progress)) || backup == null)
            {
                return;
            }
            _renamer.Rename(target, newName, chosen);
            _state.OnParseRequested(this);
            MessageBox.Show($"{target.Title} is now '{newName}'; {chosen.Count} references were changed. Compile and test the application.\r\nConditional formatting and data macros are not searched.\r\n\r\nBackup: {backup}", "Rubberduck - Rename");
        }
    }

    /// <summary>The changes of a rename; certain ones are ticked.</summary>
    internal static class RenamePreviewForm
    {
        public static IReadOnlyList<AppHit> Ask(AppTarget target, string newName, IReadOnlyList<AppHit> hits, IReadOnlyList<string> relations)
        {
            using (var form = new ToolForm { Text = $"Rubberduck - Rename {target.Title} to {newName}", Size = new Size(1080, 620), StartPosition = FormStartPosition.CenterScreen, ShowInTaskbar = false, MinimizeBox = false, Font = SystemFonts.MessageBoxFont, Padding = new Padding(8) })
            {
                var list = new ListView { View = View.Details, CheckBoxes = true, FullRowSelect = true, Dock = DockStyle.Fill, ShowItemToolTips = true, AccessibleName = "Changes" };
                list.Columns.Add("Place", 250);
                list.Columns.Add("Now", 370);
                list.Columns.Add("After", 370);
                var sure = new ListViewGroup("References");
                var maybe = new ListViewGroup("Possible references: tick what is meant");
                list.Groups.AddRange(new[] { sure, maybe });
                foreach (var hit in hits)
                {
                    list.Items.Add(new ListViewItem(new[] { hit.Place, hit.Before, hit.After(newName) }) { Checked = hit.Certain, Tag = hit, Group = hit.Certain ? sure : maybe });
                }
                var ok = new Button { Text = "Rename", DialogResult = DialogResult.OK };
                var cancel = new Button { Text = "Cancel", DialogResult = DialogResult.Cancel };
                var buttons = new FlowLayoutPanel { AutoSize = true, Dock = DockStyle.Bottom, FlowDirection = FlowDirection.RightToLeft };
                buttons.Controls.AddRange(new Control[] { cancel, ok });
                form.Controls.Add(list);
                form.Controls.Add(buttons);
                form.Controls.Add(new Label { Dock = DockStyle.Top, AutoSize = true, Padding = new Padding(0, 0, 0, 6), Text = $"The database is backed up first. {(relations.Count > 0 ? relations.Count + " relationships follow by themselves." : "")}" });
                form.CancelButton = cancel;
                return form.ShowDialog() == DialogResult.OK ? list.Items.Cast<ListViewItem>().Where(item => item.Checked).Select(item => (AppHit)item.Tag).ToList() : null;
            }
        }
    }
}
