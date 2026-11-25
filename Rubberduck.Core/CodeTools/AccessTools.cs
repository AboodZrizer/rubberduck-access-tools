using System;
using System.Collections.Generic;
using System.IO.Abstractions;
using System.Linq;
using System.Reflection;
using System.Runtime.InteropServices;
using System.Text;
using System.Windows.Forms;
using Rubberduck.CodeAnalysis.Settings;
using Rubberduck.Parsing.VBA;
using Rubberduck.UI.Progress;
using Rubberduck.VBEditor;
using Rubberduck.VBEditor.SafeComWrappers;
using Rubberduck.VBEditor.SafeComWrappers.Abstract;

namespace Rubberduck.CodeTools
{
    /// <summary>Late-bound calls; every COM object obtained is released when the scope ends.</summary>
    internal sealed class ComScope : IDisposable
    {
        private readonly List<object> _objects = new List<object>();

        private object Invoke(object target, string name, BindingFlags flags, object[] arguments)
        {
            try
            {
                var result = target.GetType().InvokeMember(name, flags, null, target, arguments);
                if (result != null && Marshal.IsComObject(result))
                {
                    _objects.Add(result);
                }
                return result;
            }
            catch (TargetInvocationException exception) when (exception.InnerException != null)
            {
                throw exception.InnerException;
            }
        }

        public object Get(object target, string name, params object[] arguments) => Invoke(target, name, BindingFlags.GetProperty | BindingFlags.InvokeMethod, arguments);
        public object Call(object target, string name, params object[] arguments) => Invoke(target, name, BindingFlags.InvokeMethod, arguments);
        public void Set(object target, string name, object value) => Invoke(target, name, BindingFlags.SetProperty, new[] { value });

        public IEnumerable<object> Items(object collection)
        {
            var count = Convert.ToInt32(Get(collection, "Count"));
            for (var i = 0; i < count; i++)
            {
                yield return Get(collection, "Item", i);
            }
        }

        public string Text(object target, string name) => Convert.ToString(Get(target, name));

        public string TryText(object target, string name)
        {
            try { return Text(target, name); }
            catch (Exception) { return null; } // the object does not have the property
        }

        public void Dispose()
        {
            foreach (var item in _objects)
            {
                Marshal.ReleaseComObject(item);
            }
            _objects.Clear();
        }
    }

    /// <summary>The open Access application: object text, schema, export and import.</summary>
    internal sealed class AccessApplication
    {
        private readonly Func<object> _application;
        private readonly IFileSystem _files;

        public AccessApplication(IVBE vbe, IFileSystem files)
            : this(() => (vbe.HostApplication() as IHostApplicationObject)?.ApplicationObject, files) { }

        public AccessApplication(Func<object> application, IFileSystem files)
        {
            _application = application;
            _files = files;
        }

        /// <summary>AcObjectType, folder, extension and collection of the exported kinds.</summary>
        private static readonly (int Type, string Folder, string Extension, string Collection)[] Kinds =
        {
            (2, "forms", ".form.txt", "AllForms"), (3, "reports", ".report.txt", "AllReports"), (4, "macros", ".macro.txt", "AllMacros"), (5, "modules", ".bas.txt", "AllModules")
        };

        public object Application =>
            _application() ?? throw new InvalidOperationException("This tool needs Microsoft Access.");

        public IReadOnlyList<(int Type, string Folder, string Extension, string Name)> Objects()
        {
            using (var com = new ComScope())
            {
                var project = com.Get(Application, "CurrentProject");
                return Kinds.SelectMany(kind => com.Items(com.Get(project, kind.Collection)).Select(item => (kind.Type, kind.Folder, kind.Extension, com.Text(item, "Name"))))
                    .Where(item => !item.Item4.StartsWith("~")).ToList();
            }
        }

        public string ObjectText(int type, string name)
        {
            var path = _files.Path.GetTempFileName();
            try
            {
                using (var com = new ComScope())
                {
                    com.Call(Application, "SaveAsText", type, name, path);
                }
                // Forms, reports and macros are UTF-16 with a byte order mark; modules use the system code page.
                return _files.File.ReadAllText(path, Encoding.Default);
            }
            finally
            {
                _files.File.Delete(path);
            }
        }

        // Linked tables do not have every property.
        private static string Optional(Func<string> read)
        {
            try
            {
                return read() ?? string.Empty;
            }
            catch (Exception e) when (e is COMException || e is System.Reflection.TargetInvocationException || e is MissingMemberException)
            {
                return string.Empty;
            }
        }

        public DbSchema Schema()
        {
            var schema = new DbSchema();
            using (var com = new ComScope())
            {
                var db = com.Call(Application, "CurrentDb");
                foreach (var tableDef in com.Items(com.Get(db, "TableDefs")))
                {
                    var name = com.Text(tableDef, "Name");
                    if (name.StartsWith("MSys", StringComparison.OrdinalIgnoreCase) || name.StartsWith("~"))
                    {
                        continue;
                    }
                    var connect = com.Text(tableDef, "Connect");
                    var table = new DbTable { Name = name, Connect = AccessObjectText.RedactConnect(connect), Linked = connect.Length > 0 };
                    schema.Tables.Add(table);
                    try
                    {
                        foreach (var field in com.Items(com.Get(tableDef, "Fields")))
                        {
                            table.Fields.Add(new DbField
                            {
                                Name = com.Text(field, "Name"), Type = Convert.ToInt32(com.Get(field, "Type")), Size = Convert.ToInt32(com.Get(field, "Size")),
                                Required = Convert.ToBoolean(com.Get(field, "Required")), AutoNumber = (Convert.ToInt32(com.Get(field, "Attributes")) & 16) != 0,
                                Calculated = Optional(() => com.Text(field, "Expression")).Length > 0, AllowZeroLength = Optional(() => com.Text(field, "AllowZeroLength")) == bool.TrueString
                            });
                        }
                        foreach (var index in com.Items(com.Get(tableDef, "Indexes")).Where(index => Convert.ToBoolean(com.Get(index, "Primary"))))
                        {
                            var keys = com.Items(com.Get(index, "Fields")).Select(field => com.Text(field, "Name")).ToList();
                            table.Fields.Where(field => keys.Contains(field.Name)).ToList().ForEach(field => field.PrimaryKey = true);
                        }
                    }
                    catch (COMException)
                    {
                        // a linked table whose back end is not available
                    }
                }
                foreach (var query in com.Items(com.Get(db, "QueryDefs")))
                {
                    var name = com.Text(query, "Name");
                    if (!name.StartsWith("~"))
                    {
                        schema.Queries[name] = com.Text(query, "SQL");
                    }
                }
            }
            return schema;
        }

        /// <summary>Reads an open form or report directly: exporting it could ask to save the user's changes.</summary>
        private T Read<T>(int type, string name, Func<ComScope, object, T> open, Func<string, T> closed)
        {
            using (var com = new ComScope())
            {
                var item = com.Get(com.Get(com.Get(Application, "CurrentProject"), type == 2 ? "AllForms" : "AllReports"), "Item", name);
                if (Convert.ToBoolean(com.Get(item, "IsLoaded")))
                {
                    return open(com, com.Get(com.Get(Application, type == 2 ? "Forms" : "Reports"), "Item", name));
                }
            }
            return closed(ObjectText(type, name));
        }

        public IReadOnlyList<string> ControlNames(int type, string name) => Read(type, name,
            (com, form) => com.Items(com.Get(form, "Controls")).Select(control => com.Text(control, "Name")).OrderBy(n => n).ToList(), text => AccessObjectText.ControlNames(text).ToList());

        public string RecordSource(int type, string name) => Read(type, name, (com, form) => com.Text(form, "RecordSource"), AccessObjectText.RecordSource);

        private static bool IsUserObject(string name) => !name.StartsWith("MSys", StringComparison.OrdinalIgnoreCase) && !name.StartsWith("~");

        private IReadOnlyList<string> Names(string collection)
        {
            using (var com = new ComScope())
            {
                var data = com.Get(Application, "CurrentData");
                return com.Items(com.Get(data, collection)).Select(item => com.Text(item, "Name")).Where(IsUserObject).OrderBy(name => name).ToList();
            }
        }

        public IReadOnlyList<string> TableNames() => Names("AllTables");
        public IReadOnlyList<string> QueryNames() => Names("AllQueries");

        /// <summary>Fields of a table or query. Pass-through queries are left out: reading their fields would run them.</summary>
        public IReadOnlyList<string> FieldNames(string source)
        {
            using (var com = new ComScope())
            {
                var db = com.Call(Application, "CurrentDb");
                var isTable = TableNames().Contains(source, StringComparer.OrdinalIgnoreCase);
                var definition = com.Get(com.Get(db, isTable ? "TableDefs" : "QueryDefs"), "Item", source);
                if (!isTable && !string.IsNullOrEmpty(com.Text(definition, "Connect")))
                {
                    return new string[0];
                }
                return com.Items(com.Get(definition, "Fields")).Select(field => com.Text(field, "Name")).ToList();
            }
        }

        public IReadOnlyList<(int Value, string Text)> LookupRows(DbTable table)
        {
            var key = table.Fields.FirstOrDefault(f => f.Type == 2 || f.Type == 3 || f.Type == 4) ?? throw new InvalidOperationException("The table has no whole-number field.");
            var text = table.Fields.FirstOrDefault(f => f.Type == 10) ?? throw new InvalidOperationException("The table has no text field.");
            var rows = new List<(int, string)>();
            using (var com = new ComScope())
            {
                var rs = com.Call(com.Call(Application, "CurrentDb"), "OpenRecordset", $"SELECT TOP 500 [{key.Name}], [{text.Name}] FROM [{table.Name}] WHERE [{text.Name}] Is Not Null ORDER BY [{key.Name}]", 4);
                while (!Convert.ToBoolean(com.Get(rs, "EOF")))
                {
                    var fields = com.Get(rs, "Fields");
                    rows.Add((Convert.ToInt32(com.Get(com.Get(fields, "Item", 0), "Value")), Convert.ToString(com.Get(com.Get(fields, "Item", 1), "Value"))));
                    com.Call(rs, "MoveNext");
                }
                com.Call(rs, "Close");
            }
            return rows;
        }

        private void Write(string folder, string subFolder, string file, string text)
        {
            var directory = _files.Path.Combine(folder, subFolder);
            _files.Directory.CreateDirectory(directory);
            _files.File.WriteAllText(_files.Path.Combine(directory, file), text, new UTF8Encoding(false));
        }

        /// <summary>Writes every object as UTF-8 text for Git. Returns the number of files and the names that failed.</summary>
        public (int Count, List<string> Failed) Export(string folder, IProgressReporter progress)
        {
            var failed = new List<string>();
            var objects = Objects();
            var schema = Schema();
            var expected = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            var done = 0;
            foreach (var item in objects)
            {
                if (progress.CancellationRequested)
                {
                    return (done, failed);
                }
                progress.Report(done++, item.Name);
                expected.Add(_files.Path.Combine(item.Folder, AccessObjectText.FileName(item.Name) + item.Extension));
                try
                {
                    Write(folder, item.Folder, AccessObjectText.FileName(item.Name) + item.Extension, AccessObjectText.Normalize(ObjectText(item.Type, item.Name)));
                }
                catch (Exception exception) when (exception is COMException || exception is System.IO.IOException)
                {
                    failed.Add($"{item.Name}: {exception.Message}");
                }
            }
            foreach (var query in schema.Queries)
            {
                expected.Add(_files.Path.Combine("queries", AccessObjectText.FileName(query.Key) + ".sql"));
                Write(folder, "queries", AccessObjectText.FileName(query.Key) + ".sql", query.Value);
                done++;
            }
            foreach (var table in schema.Tables)
            {
                var text = new StringBuilder(table.Linked ? "Connect: " + table.Connect + "\r\n" : string.Empty);
                table.Fields.ForEach(f => text.Append($"{f.Name}\t{f.VbaType}({f.Type})\t{f.Size}\t{(f.PrimaryKey ? "PK " : "")}{(f.AutoNumber ? "Auto " : "")}{(f.Required ? "Required" : "")}".TrimEnd() + "\r\n"));
                expected.Add(_files.Path.Combine("tables", AccessObjectText.FileName(table.Name) + ".table.txt"));
                Write(folder, "tables", AccessObjectText.FileName(table.Name) + ".table.txt", text.ToString());
                done++;
            }
            // Files of objects that no longer exist disappear, so that Git sees deletions.
            foreach (var kind in Kinds.Select(k => (k.Folder, k.Extension)).Concat(new[] { (Folder: "queries", Extension: ".sql"), (Folder: "tables", Extension: ".table.txt") }))
            {
                var directory = _files.Path.Combine(folder, kind.Folder);
                foreach (var file in _files.Directory.Exists(directory) ? _files.Directory.GetFiles(directory, "*" + kind.Extension) : new string[0])
                {
                    if (!expected.Contains(_files.Path.Combine(kind.Folder, _files.Path.GetFileName(file))))
                    {
                        _files.File.Delete(file);
                    }
                }
            }
            return (done, failed);
        }

        public IReadOnlyList<(int Type, string Name, string Path)> ImportFiles(string folder)
        {
            var result = new List<(int, string, string)>();
            foreach (var kind in Kinds.Select(k => (k.Type, k.Folder, k.Extension)).Concat(new[] { (Type: 1, Folder: "queries", Extension: ".sql") }))
            {
                var directory = _files.Path.Combine(folder, kind.Folder);
                if (_files.Directory.Exists(directory))
                {
                    result.AddRange(_files.Directory.GetFiles(directory, "*" + kind.Extension)
                        .Select(path => (kind.Type, AccessObjectText.ObjectName(_files.Path.GetFileName(path).Substring(0, _files.Path.GetFileName(path).Length - kind.Extension.Length)), path)));
                }
            }
            return result;
        }

        /// <summary>Creates or replaces one object from its exported text.</summary>
        public void Import(int type, string name, string path)
        {
            var text = _files.File.ReadAllText(path);
            using (var com = new ComScope())
            {
                if (type == 1)
                {
                    var db = com.Call(Application, "CurrentDb");
                    var existing = com.Items(com.Get(db, "QueryDefs")).FirstOrDefault(query => string.Equals(com.Text(query, "Name"), name, StringComparison.OrdinalIgnoreCase));
                    if (existing != null)
                    {
                        if (com.Text(existing, "SQL") != text) com.Set(existing, "SQL", text);
                    }
                    else
                    {
                        com.Call(db, "CreateQueryDef", name, text);
                    }
                    return;
                }
                var temporary = _files.Path.GetTempFileName();
                try
                {
                    // Forms, reports and macros are UTF-16 in Access's own files, modules use the system code page.
                    _files.File.WriteAllText(temporary, text, type == 5 ? Encoding.Default : Encoding.Unicode);
                    com.Call(com.Get(Application, "DoCmd"), "Close", type, name, 2);
                    com.Call(Application, "LoadFromText", type, name, temporary);
                }
                finally
                {
                    _files.File.Delete(temporary);
                }
            }
        }

        /// <summary>Renames a control and, in its form or report, every expression that refers to it. Returns the number of changed expressions.</summary>
        public int RenameControl(int type, string owner, string oldName, string newName)
        {
            string[] properties = { "ControlSource", "RowSource", "DefaultValue", "ValidationRule", "LinkMasterFields", "OnClick", "AfterUpdate", "BeforeUpdate" };
            using (var com = new ComScope())
            {
                var doCmd = com.Get(Application, "DoCmd");
                if (type == 2) com.Call(doCmd, "OpenForm", owner, 1, Type.Missing, Type.Missing, Type.Missing, 1);
                else com.Call(doCmd, "OpenReport", owner, 1, Type.Missing, Type.Missing, 1);
                var saved = false;
                try
                {
                    var form = com.Get(com.Get(Application, type == 2 ? "Forms" : "Reports"), "Item", owner);
                    var controls = com.Items(com.Get(form, "Controls")).ToList();
                    if (controls.Any(c => string.Equals(com.Text(c, "Name"), newName, StringComparison.OrdinalIgnoreCase)))
                    {
                        throw new InvalidOperationException($"'{newName}' already exists.");
                    }
                    var control = controls.FirstOrDefault(c => string.Equals(com.Text(c, "Name"), oldName, StringComparison.OrdinalIgnoreCase))
                        ?? throw new InvalidOperationException($"There is no control '{oldName}' in '{owner}'.");
                    com.Set(control, "Name", newName);
                    var changed = 0;
                    foreach (var other in controls)
                    {
                        foreach (var property in properties)
                        {
                            var value = com.TryText(other, property);
                            if (string.IsNullOrEmpty(value) || property == "ControlSource" && !value.StartsWith("="))
                            {
                                continue; // a bound ControlSource is a field name, not a control
                            }
                            var renamed = ControlRename.InExpression(value, oldName, newName);
                            if (renamed != value)
                            {
                                com.Set(other, property, renamed);
                                changed++;
                            }
                        }
                    }
                    com.Call(doCmd, "Close", type, owner, 1);
                    saved = true;
                    return changed;
                }
                finally
                {
                    if (!saved) com.Call(doCmd, "Close", type, owner, 2);
                }
            }
        }
    }

    public sealed class AccessToolSet : ICodeToolSet
    {
        private readonly IVBE _vbe;
        private readonly RubberduckParserState _state;
        private readonly IProgressRunner _progress;
        private readonly IFileSystem _files;
        private readonly AccessApplication _access;
        private readonly CodeNavigation _navigation;

        public AccessToolSet(IVBE vbe, RubberduckParserState state, IProgressRunner progress, IFileSystem files, CodeNavigation navigation)
        {
            _vbe = vbe;
            _state = state;
            _progress = progress;
            _files = files;
            _navigation = navigation;
            _access = new AccessApplication(vbe, files);
        }

        public IEnumerable<CodeTool> Tools()
        {
            yield return new CodeTool("Access", "Export Application for Git...", Export);
            yield return new CodeTool("Access", "Import Application from Git Folder...", Import);
            yield return new CodeTool("Access", "Scan Forms, Reports and Macros for Used Procedures", ScanUsages);
            yield return new CodeTool("Access", "Rename Control...", RenameControl);
            yield return new CodeTool("Database", "Database Explorer", ShowExplorer);
            yield return new CodeTool("SQL", "SQL to VBA Converter...", () => ShowConverter(false));
            yield return new CodeTool("SQL", "Selected VBA to SQL...", () => ShowConverter(true));
            yield return new CodeTool("SQL", "Check SQL Names in Module", CheckSql);
            yield return new CodeTool("Database", "Generate Class and CRUD for Table...", GenerateTable);
            yield return new CodeTool("Database", "Generate Search for Table...", GenerateSearch);
            yield return new CodeTool("Database", "Generate Enum from Lookup Table...", GenerateEnum);
        }

        public void AddTestDatabaseModule() => AddModule(TestDatabaseModule.Name, ComponentType.StandardModule, TestDatabaseModule.Code);

        internal static string AskFolder(string description)
        {
            using (var dialog = new FolderBrowserDialog { Description = description })
            {
                return dialog.ShowDialog() == DialogResult.OK ? dialog.SelectedPath : null;
            }
        }

        private static void Report(string title, string text) => MessageBox.Show(text, "Rubberduck - " + title);

        private void Export()
        {
            var folder = AskFolder("Folder for the exported objects (e.g. a Git working copy). Exported files of earlier runs are replaced.");
            if (folder == null)
            {
                return;
            }
            (int Count, List<string> Failed) result = (0, new List<string>());
            _progress.Run("Rubberduck - Export Application", _access.Objects().Count, progress => result = _access.Export(folder, progress));
            Report("Export", $"{result.Count} objects exported to {folder}." + (result.Failed.Count == 0 ? string.Empty : "\r\n\r\nFailed:\r\n" + string.Join("\r\n", result.Failed)));
        }

        private void Import()
        {
            var folder = AskFolder("Folder with exported objects");
            if (folder == null)
            {
                return;
            }
            var files = _access.ImportFiles(folder);
            if (files.Count == 0 || MessageBox.Show($"{files.Count} objects will be created or REPLACED in the open database. The current objects are exported to a backup folder first. Continue?",
                    "Rubberduck - Import", MessageBoxButtons.YesNo, MessageBoxIcon.Warning, MessageBoxDefaultButton.Button2) != DialogResult.Yes)
            {
                return;
            }
            var backup = _files.Path.Combine(_files.Path.GetTempPath(), "rubberduck-import-backup-" + DateTime.Now.ToString("yyyyMMdd-HHmmss"));
            var failed = new List<string>();
            var done = 0;
            var backedUp = _progress.Run("Rubberduck - Back Up", _access.Objects().Count, progress => failed.AddRange(_access.Export(backup, progress).Failed));
            if (!backedUp)
            {
                return;
            }
            if (failed.Count > 0)
            {
                Report("Import", "Nothing was imported, because the backup failed:\r\n" + string.Join("\r\n", failed));
                return;
            }
            _progress.Run("Rubberduck - Import Application", files.Count, progress =>
            {
                foreach (var (type, name, path) in files)
                {
                    if (progress.CancellationRequested) break;
                    progress.Report(done, name);
                    try
                    {
                        _access.Import(type, name, path);
                        done++;
                    }
                    catch (COMException exception)
                    {
                        failed.Add($"{name}: {exception.Message}");
                    }
                }
            });
            _state.OnParseRequested(this);
            Report("Import", $"{done} of {files.Count} objects imported. Backup: {backup}" + (failed.Count == 0 ? string.Empty : "\r\n\r\nFailed:\r\n" + string.Join("\r\n", failed)));
        }

        private void ScanUsages()
        {
            var names = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            var objects = _access.Objects().Where(item => item.Type != 5).ToList();
            var complete = _progress.Run("Rubberduck - Scan Access Objects", objects.Count, progress =>
            {
                for (var i = 0; i < objects.Count && !progress.CancellationRequested; i++)
                {
                    progress.Report(i, objects[i].Name);
                    var text = _access.ObjectText(objects[i].Type, objects[i].Name);
                    var code = text.IndexOf("\nCodeBehindForm", StringComparison.Ordinal);
                    names.UnionWith(HostReferencedProcedures.NamesIn(code < 0 ? text : text.Substring(0, code))); // the code itself is parsed
                }
                foreach (var sql in _access.Schema().Queries.Values)
                {
                    names.UnionWith(HostReferencedProcedures.NamesIn(sql));
                }
            });
            if (!complete)
            {
                return;
            }
            using (var project = _vbe.ActiveVBProject)
            {
                HostReferencedProcedures.Set(project.ProjectId, names);
            }
            var used = _state.AllUserDeclarations.Count(d => d is Parsing.Symbols.ModuleBodyElementDeclaration && names.Contains(d.IdentifierName));
            Report("Scan", $"{objects.Count} objects scanned; {used} procedures are used by Access objects and are no longer reported as unused after the next refresh.");
        }

        private void RenameControl()
        {
            string module;
            using (var pane = _vbe.ActiveCodePane)
            {
                module = pane == null || pane.IsWrappingNullReference ? string.Empty : pane.QualifiedModuleName.ComponentName;
            }
            var owners = _access.Objects().Where(item => item.Type == 2 || item.Type == 3)
                .Select(item => (Title: (item.Type == 2 ? "Form_" : "Report_") + item.Name, item.Type, item.Name)).OrderBy(item => item.Title).ToList();
            if (owners.Count == 0)
            {
                throw new InvalidOperationException("There are no forms or reports.");
            }
            var chosen = PromptForm.Ask("Rename Control (1 of 2)", PromptField.Choice("Form or report", owners.Select(item => item.Title), module));
            if (chosen == null)
            {
                return;
            }
            var owner = owners.First(item => item.Title == chosen[0]);
            var controls = _access.ControlNames(owner.Type, owner.Name);
            if (controls.Count == 0)
            {
                throw new InvalidOperationException(owner.Title + " has no controls.");
            }
            var answers = PromptForm.Ask("Rename Control (2 of 2)", PromptField.Choice("Control", controls), ("New name", string.Empty));
            if (answers == null || string.IsNullOrWhiteSpace(answers[1]))
            {
                return;
            }
            var (oldName, newName) = (answers[0], answers[1].Trim());
            var changed = _access.RenameControl(owner.Type, owner.Name, oldName, newName);
            ForModule(owner.Title, code =>
            {
                var before = ActiveModuleEditor.Read(code);
                ActiveModuleEditor.Replace(code, before, ControlRename.InCode(before, oldName, newName));
            });
            _state.OnParseRequested(this);
            Report("Rename Control", $"'{oldName}' is now '{newName}': its event procedures and the references in {owner.Title} were renamed, and {changed} property expressions. "
                + "References from other forms, queries and macros are not changed.");
        }

        /// <summary>Nothing happens if there is no such module (a form without code).</summary>
        private void ForModule(string name, Action<ICodeModule> action)
        {
            using (var project = _vbe.ActiveVBProject)
            using (var components = project.VBComponents)
            {
                foreach (var component in components)
                {
                    using (component)
                    {
                        if (string.Equals(component.Name, name, StringComparison.OrdinalIgnoreCase))
                        {
                            using (var code = component.CodeModule)
                            {
                                action(code);
                            }
                        }
                    }
                }
            }
        }

        private void ShowConverter(bool selection)
        {
            IReadOnlyDictionary<string, string> queries = new Dictionary<string, string>();
            try
            {
                queries = _access.Schema().Queries;
            }
            catch (Exception exception) when (exception is InvalidOperationException || exception is COMException)
            {
                // not Access, or no database: the converter works without the list of saved queries
            }
            var code = string.Empty;
            if (selection)
            {
                using (var pane = _vbe.ActiveCodePane)
                {
                    if (pane != null && !pane.IsWrappingNullReference)
                    {
                        using (var module = pane.CodeModule)
                        {
                            var lines = pane.Selection;
                            code = module.GetLines(lines.StartLine, lines.EndLine - lines.StartLine + 1);
                        }
                    }
                }
                if (SqlVba.FromVba(code).Length == 0)
                {
                    throw new InvalidOperationException("Select the lines that build the SQL text first.");
                }
            }
            new SqlVbaForm(queries, code, InsertLines).Show();
        }

        private void InsertLines(string text)
        {
            using (var pane = _vbe.ActiveCodePane)
            {
                if (text.Length == 0 || pane == null || pane.IsWrappingNullReference)
                {
                    return;
                }
                using (var module = pane.CodeModule)
                {
                    module.InsertLines(pane.Selection.StartLine, text);
                }
            }
        }

        private void ShowExplorer()
        {
            var schema = _access.Schema();
            var form = new TreeForm("Database Explorer (double-click inserts the name)");
            form.AddRoot("Tables", () => schema.Tables.OrderBy(t => t.Name).Select(t => new TreeForm.Item(t.Name + (t.Linked ? " (linked)" : ""),
                () => t.Fields.Select(f => new TreeForm.Item($"{f.Name}   {f.VbaType}{(f.PrimaryKey ? "  PK" : "")}{(f.Required ? "  required" : "")}", null, () => Insert("[" + f.Name + "]"))), () => Insert("[" + t.Name + "]"))));
            form.AddRoot("Queries", () => schema.Queries.OrderBy(q => q.Key).Select(q => new TreeForm.Item(q.Key,
                () => new[] { new TreeForm.Item(q.Value.Replace("\r\n", " "), null, null) }.Concat(SqlNames.Problems(q.Value, schema).Select(p => new TreeForm.Item("! " + p, null, null))), () => Insert("[" + q.Key + "]"))));
            form.Show();
        }

        private void Insert(string text)
        {
            using (var pane = _vbe.ActiveCodePane)
            {
                if (pane == null || pane.IsWrappingNullReference)
                {
                    Clipboard.SetText(text);
                    return;
                }
                var caret = pane.Selection;
                using (var module = pane.CodeModule)
                {
                    var line = module.GetLines(caret.StartLine, 1);
                    var at = Math.Min(caret.StartColumn - 1, line.Length);
                    module.ReplaceLine(caret.StartLine, line.Insert(at, text));
                    pane.Selection = new Selection(caret.StartLine, at + text.Length + 1, caret.StartLine, at + text.Length + 1);
                }
            }
        }

        private void CheckSql()
        {
            var schema = _access.Schema();
            using (var pane = _vbe.ActiveCodePane)
            {
                if (pane == null || pane.IsWrappingNullReference)
                {
                    return;
                }
                string[] lines;
                using (var module = pane.CodeModule)
                {
                    lines = ActiveModuleEditor.Read(module);
                }
                var name = pane.QualifiedModuleName;
                var form = new TreeForm("SQL Names - " + name.ComponentName);
                var problems = lines.SelectMany((line, i) => SqlNames.Literals(line).Where(SqlNames.IsSql).SelectMany(sql => SqlNames.Problems(sql, schema)).Select(p => (Line: i + 1, Text: p))).ToList();
                form.AddRoot($"{problems.Count} unknown names", () => problems.Select(p => new TreeForm.Item($"Line {p.Line}: {p.Text}", null, () => _navigation.GoTo(name, new Selection(p.Line, 1)))));
                form.Show();
            }
        }

        private DbTable AskTable(string title)
        {
            var schema = _access.Schema();
            if (schema.Tables.Count == 0)
            {
                throw new InvalidOperationException("The database has no tables.");
            }
            var answer = PromptForm.Ask(title, PromptField.Choice("Table", schema.Tables.Select(t => t.Name).OrderBy(name => name)));
            return answer == null ? null : schema.Table(answer[0]);
        }

        private void GenerateTable()
        {
            var table = AskTable("Generate Class and CRUD");
            if (table == null)
            {
                return;
            }
            var fields = SearchFieldsForm.Ask(table);
            if (fields == null)
            {
                return;
            }
            var id = SchemaCode.Identifier(table.Name);
            var modules = new List<(string Name, ComponentType Type, string Code)>
            {
                ("cls" + id, ComponentType.ClassModule, SchemaCode.Class(table)),
                ("mod_" + id, ComponentType.StandardModule, SchemaCode.Crud(table))
            };
            if (fields.Count > 0) modules.Add(("mod_" + id + "Search", ComponentType.StandardModule, SchemaCode.Search(table, fields)));
            modules.ForEach(module => RequireFree(module.Name));
            modules.ForEach(module => AddModule(module.Name, module.Type, module.Code));
            if (table.Key == null)
            {
                Report("Generate", "Find, update and delete were left out: they need a primary key with one field.");
            }
        }

        private void GenerateSearch()
        {
            var table = AskTable("Generate Search");
            var fields = table == null ? null : SearchFieldsForm.Ask(table);
            if (fields == null || fields.Count == 0)
            {
                return;
            }
            var id = SchemaCode.Identifier(table.Name);
            AddModule("mod_" + id + "Search", ComponentType.StandardModule, SchemaCode.Search(table, fields));
            if (!Exists("cls" + id)) AddModule("cls" + id, ComponentType.ClassModule, SchemaCode.Class(table));
        }

        private void GenerateEnum()
        {
            var table = AskTable("Generate Enum");
            if (table != null)
            {
                new TextForm("Enum " + table.Name, SchemaCode.Enum(table.Name, _access.LookupRows(table)), "txt").Show();
            }
        }

        private bool Exists(string name)
        {
            using (var project = _vbe.ActiveVBProject)
            using (var components = project.VBComponents)
            {
                var found = false;
                foreach (var existing in components)
                {
                    using (existing)
                    {
                        found |= string.Equals(existing.Name, name, StringComparison.OrdinalIgnoreCase);
                    }
                }
                return found;
            }
        }

        private void RequireFree(string name)
        {
            if (Exists(name))
            {
                throw new InvalidOperationException($"There already is a module '{name}'. Delete or rename it first.");
            }
        }

        private void AddModule(string name, ComponentType type, string code)
        {
            RequireFree(name);
            using (var project = _vbe.ActiveVBProject)
            using (var components = project.VBComponents)
            {
                using (var component = components.Add(type))
                {
                    component.Name = name;
                    using (var module = component.CodeModule)
                    {
                        module.Clear();
                        module.InsertLines(1, code);
                        using (var pane = module.CodePane)
                        {
                            pane.Show();
                        }
                    }
                }
            }
        }
    }
}
