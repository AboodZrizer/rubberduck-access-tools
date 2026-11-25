using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO.Abstractions;
using System.Linq;
using System.Runtime.InteropServices;
using System.Security.Cryptography;
using System.Text;
using System.Text.RegularExpressions;
using Rubberduck.UI.Progress;

namespace Rubberduck.CodeTools
{
    /// <summary>The options file of an export folder.</summary>
    public sealed class ExportOptions
    {
        public const string FileName = "rubberduck-export.txt";

        public const string Sample =
            "# Options of Rubberduck's export to this folder. Remove the # to use a line; * and ? are wildcards.\r\n" +
            "# Objects that are not exported (their files are removed from the folder):\r\n" +
            "#skip = tmp*\r\n" +
            "#skip = forms/frmTest*\r\n" +
            "# Tables whose records are exported, too. Do not list tables with personal data.\r\n" +
            "#data = tblCountry\r\n";

        private readonly List<string> _skip = new List<string>();
        private readonly List<string> _data = new List<string>();

        public static ExportOptions Parse(string text)
        {
            var options = new ExportOptions();
            foreach (var line in VbaCode.Split(text).Select(l => l.Trim()).Where(l => l.Length > 0 && !l.StartsWith("#")))
            {
                var match = Regex.Match(line, @"^(skip|data)\s*=\s*(.+)$", RegexOptions.IgnoreCase);
                if (!match.Success) throw new InvalidOperationException($"{FileName}: this line is not understood: {line}");
                (match.Groups[1].Value.ToLowerInvariant() == "skip" ? options._skip : options._data).Add(match.Groups[2].Value);
            }
            return options;
        }

        private static bool Like(string text, string pattern) =>
            Regex.IsMatch(text, "^" + Regex.Escape(pattern).Replace(@"\*", ".*").Replace(@"\?", ".") + "$", RegexOptions.IgnoreCase);

        public bool Skips(string folder, string name) => _skip.Any(pattern => Like(name, pattern) || Like(folder + "/" + name, pattern.Replace('\\', '/')));
        public bool ExportsData(string table) => _data.Any(pattern => Like(table, pattern));
        /// <summary>Data entries without wildcards.</summary>
        public IEnumerable<string> DataTables => _data.Where(pattern => pattern.IndexOfAny(new[] { '*', '?' }) < 0);
    }

    /// <summary>Connection strings live in a local .env file, the exported files only have the names of the variables.</summary>
    public sealed class ConnectionVariables
    {
        private const string Header = "# Connection strings of the exported linked tables and queries. Local to this computer: do not commit. Passwords are not written.";
        private readonly List<string> _lines;
        private readonly HashSet<string> _used = new HashSet<string>(StringComparer.OrdinalIgnoreCase);

        public ConnectionVariables(string env)
        {
            _lines = string.IsNullOrEmpty(env) ? new List<string>() : VbaCode.Split(env.TrimEnd()).ToList();
        }

        public bool Any => _used.Count > 0;
        public string Text => VbaCode.Join(_lines) + "\r\n";

        private int Line(string name) => _lines.FindIndex(line => line.StartsWith(name + "=", StringComparison.OrdinalIgnoreCase));

        public string Value(string name)
        {
            var line = Line(name);
            return line < 0 ? null : _lines[line].Substring(name.Length + 1);
        }

        private static string BaseName(string connect)
        {
            string Part(string key) => Regex.Match(connect, @"(?:^|;)\s*" + key + @"\s*=\s*([^;]+)", RegexOptions.IgnoreCase).Groups[1].Value.Trim();
            var target = Part("DATABASE");
            if (target.Length == 0) target = Part("DSN");
            if (target.Length == 0) target = Part("SERVER");
            target = Regex.Replace(target.Split('\\', '/').Last(), @"\.\w+$", string.Empty);
            return "CONNECT_" + Regex.Replace(target.Length == 0 ? "DB" : target, @"\W+", "_").ToUpperInvariant();
        }

        /// <summary>Sets the variables. Add all connection strings at once, so that the names do not depend on the order.</summary>
        public IReadOnlyDictionary<string, string> Assign(IEnumerable<string> connects)
        {
            var result = new Dictionary<string, string>(StringComparer.Ordinal);
            var pending = new List<string>();
            foreach (var connect in connects.Where(c => !string.IsNullOrEmpty(c)).Select(AccessObjectText.RedactConnect).Distinct().OrderBy(c => c, StringComparer.Ordinal))
            {
                var line = _lines.FindIndex(l => Regex.IsMatch(l, "^CONNECT_") && l.Substring(l.IndexOf('=') + 1) == connect);
                if (line < 0) { pending.Add(connect); continue; }
                result[connect] = _lines[line].Substring(0, _lines[line].IndexOf('='));
                _used.Add(result[connect]);
            }
            foreach (var connect in pending)
            {
                string first = BaseName(connect), name = first;
                for (var i = 2; _used.Contains(name); i++) name = first + "_" + i;
                _used.Add(name);
                result[connect] = name;
                if (_lines.Count == 0) _lines.Add(Header);
                var line = Line(name);
                if (line < 0) _lines.Add(name + "=" + connect);
                else _lines[line] = name + "=" + connect;
            }
            return result;
        }

        public static string Placeholder(string name) => "${" + name + "}";

        /// <summary>The connection string of a placeholder; null when the .env file does not have it.</summary>
        public string Resolve(string text)
        {
            var match = Regex.Match(text ?? string.Empty, @"^\$\{(\w+)\}$");
            return match.Success ? Value(match.Groups[1].Value) : text;
        }
    }

    /// <summary>What was exported last time, per database and folder. It is kept outside of the folder.</summary>
    internal sealed class ExportIndex
    {
        private const string Version = "1";
        private readonly IFileSystem _files;
        private readonly string _path;
        private readonly Dictionary<string, (string Stamp, string Hash)> _last = new Dictionary<string, (string, string)>(StringComparer.OrdinalIgnoreCase);
        private readonly Dictionary<string, (string Stamp, string Hash)> _now = new Dictionary<string, (string, string)>(StringComparer.OrdinalIgnoreCase);

        public ExportIndex(IFileSystem files, string directory, string database, string folder)
        {
            _files = files;
            _path = files.Path.Combine(directory, Hash(database.ToUpperInvariant() + "|" + files.Path.GetFullPath(folder).TrimEnd('\\').ToUpperInvariant()) + ".txt");
            if (!files.File.Exists(_path)) return;
            var lines = files.File.ReadAllLines(_path);
            if (lines.FirstOrDefault() != Version) return;
            foreach (var parts in lines.Skip(1).Select(line => line.Split('\t')).Where(parts => parts.Length == 3)) _last[parts[0]] = (parts[1], parts[2]);
        }

        public static string Hash(string text)
        {
            using (var sha = SHA256.Create())
            {
                return BitConverter.ToString(sha.ComputeHash(Encoding.UTF8.GetBytes(text))).Replace("-", string.Empty);
            }
        }

        /// <summary>True when neither the object nor its file changed since the last export.</summary>
        public bool IsCurrent(string file, string stamp, string path) =>
            stamp != null && _last.TryGetValue(file, out var last) && last.Stamp == stamp && _files.File.Exists(path) && Hash(_files.File.ReadAllText(path)) == last.Hash;

        public void Keep(string file) => _now[file] = _last[file];
        public void Add(string file, string stamp, string text) { if (stamp != null) _now[file] = (stamp, Hash(text)); }

        public void Save()
        {
            _files.Directory.CreateDirectory(_files.Path.GetDirectoryName(_path));
            _files.File.WriteAllLines(_path, new[] { Version }.Concat(_now.Select(item => $"{item.Key}\t{item.Value.Stamp}\t{item.Value.Hash}")));
        }
    }

    internal sealed partial class AccessApplication
    {
        private const string QueryInfo = ".query.txt";
        /// <summary>Not a type of Access: ribbons are records of a table.</summary>
        public const int RibbonType = 100;
        private const string RibbonExtension = ".ribbon.xml";

        /// <summary>The number of forms and reports the last export did not have to write again.</summary>
        public int Unchanged { get; private set; }

        public string DatabasePath
        {
            get { using (var com = new ComScope()) return com.Text(com.Get(Application, "CurrentProject"), "FullName"); }
        }

        public ExportIndex LastExport(string folder) => Index(folder, _files.Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), "Rubberduck", "Export"));
        internal ExportIndex Index(string folder, string directory) => new ExportIndex(_files, directory, DatabasePath, folder);

        public ExportOptions Options(string folder)
        {
            var path = _files.Path.Combine(folder, ExportOptions.FileName);
            return ExportOptions.Parse(_files.File.Exists(path) ? _files.File.ReadAllText(path) : string.Empty);
        }

        private ConnectionVariables Variables(string folder)
        {
            var path = _files.Path.Combine(folder, ".env");
            return new ConnectionVariables(_files.File.Exists(path) ? _files.File.ReadAllText(path) : null);
        }

        private void Write(string folder, string subFolder, string file, string text)
        {
            var directory = _files.Path.Combine(folder, subFolder);
            _files.Directory.CreateDirectory(directory);
            var path = _files.Path.Combine(directory, file);
            if (!_files.File.Exists(path) || _files.File.ReadAllText(path) != text) _files.File.WriteAllText(path, text, new UTF8Encoding(false));
        }

        /// <summary>
        /// A text per form and report that changes with its design or code; null when it cannot be told.
        /// The date alone is not enough: saving code does not always change it.
        /// </summary>
        private Dictionary<(int Type, string Name), string> Stamps()
        {
            var stamps = new Dictionary<(int, string), string>();
            using (var com = new ComScope())
            {
                var current = com.Get(Application, "CurrentProject");
                var code = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
                try
                {
                    var database = com.Text(current, "FullName");
                    var project = OneBasedItems(com, com.Get(com.Get(Application, "VBE"), "VBProjects")).FirstOrDefault(p => string.Equals(Optional(() => com.Text(p, "FileName")), database, StringComparison.OrdinalIgnoreCase));
                    if (project == null) return stamps;
                    foreach (var component in OneBasedItems(com, com.Get(project, "VBComponents")).Where(c => Convert.ToInt32(com.Get(c, "Type")) == 100))
                    {
                        var module = com.Get(component, "CodeModule");
                        var count = Convert.ToInt32(com.Get(module, "CountOfLines"));
                        code[com.Text(component, "Name")] = !Convert.ToBoolean(com.Get(component, "Saved")) ? null : count == 0 ? string.Empty : ExportIndex.Hash(Convert.ToString(com.Get(module, "Lines", 1, count)));
                    }
                }
                catch (Exception e) when (e is COMException || e is MissingMemberException)
                {
                    return stamps; // e.g. the project is locked
                }
                foreach (var kind in Kinds.Where(k => k.Type == 2 || k.Type == 3))
                {
                    foreach (var item in com.Items(com.Get(current, kind.Collection)))
                    {
                        var name = com.Text(item, "Name");
                        var hash = string.Empty;
                        if (Convert.ToBoolean(com.Get(item, "IsLoaded")) || code.TryGetValue((kind.Type == 2 ? "Form_" : "Report_") + name, out hash) && hash == null) continue;
                        stamps[(kind.Type, name)] = Convert.ToDateTime(com.Get(item, "DateModified")).Ticks + "-" + hash;
                    }
                }
            }
            return stamps;
        }

        private static IEnumerable<object> OneBasedItems(ComScope com, object collection)
        {
            var count = Convert.ToInt32(com.Get(collection, "Count"));
            for (var i = 1; i <= count; i++) yield return com.Get(collection, "Item", i);
        }

        /// <summary>Writes every object as UTF-8 text for Git. Returns the number of files and the names that failed.</summary>
        public (int Count, List<string> Failed) Export(string folder, IProgressReporter progress) => ExportChanged(folder, progress, null);

        /// <summary>With an index, forms and reports that did not change since the last export are left as they are.</summary>
        public (int Count, List<string> Failed) ExportChanged(string folder, IProgressReporter progress, ExportIndex index)
        {
            var failed = new List<string>();
            var options = Options(folder);
            var objects = Objects().Where(item => !options.Skips(item.Folder, item.Name)).ToList();
            var schema = Schema();
            var stamps = index == null ? new Dictionary<(int, string), string>() : Stamps();
            var expected = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            var done = 0;
            Unchanged = 0;
            foreach (var item in objects)
            {
                if (progress.CancellationRequested)
                {
                    return (done, failed);
                }
                progress.Report(done++, item.Name);
                var name = AccessObjectText.FileName(item.Name) + item.Extension;
                var file = _files.Path.Combine(item.Folder, name);
                expected.Add(file);
                stamps.TryGetValue((item.Type, item.Name), out var stamp);
                if (index != null && index.IsCurrent(file, stamp, _files.Path.Combine(folder, file)))
                {
                    index.Keep(file);
                    Unchanged++;
                    continue;
                }
                try
                {
                    var text = AccessObjectText.Normalize(ObjectText(item.Type, item.Name));
                    Write(folder, item.Folder, name, text);
                    index?.Add(file, stamp, text);
                }
                catch (Exception exception) when (exception is COMException || exception is System.IO.IOException)
                {
                    failed.Add($"{item.Name}: {exception.Message}");
                }
            }
            foreach (var ribbon in Ribbons().Where(r => !options.Skips("ribbons", r.Key)))
            {
                var file = AccessObjectText.FileName(ribbon.Key) + RibbonExtension;
                expected.Add(_files.Path.Combine("ribbons", file));
                Write(folder, "ribbons", file, AccessObjectText.Normalize(ribbon.Value));
                done++;
            }
            var queries = schema.Queries.Where(query => !options.Skips("queries", query.Key)).ToList();
            var tables = schema.Tables.Where(table => !options.Skips("tables", table.Name)).ToList();
            var variables = Variables(folder);
            var names = variables.Assign(tables.Select(table => table.Connect).Concat(queries.Where(q => schema.PassThrough.ContainsKey(q.Key)).Select(q => schema.PassThrough[q.Key].Connect)));
            if (variables.Any) WriteEnvironment(folder, variables);
            foreach (var query in queries)
            {
                var name = AccessObjectText.FileName(query.Key);
                expected.Add(_files.Path.Combine("queries", name + ".sql"));
                Write(folder, "queries", name + ".sql", query.Value);
                if (schema.PassThrough.TryGetValue(query.Key, out var info))
                {
                    expected.Add(_files.Path.Combine("queries", name + QueryInfo));
                    Write(folder, "queries", name + QueryInfo, $"Connect={ConnectionVariables.Placeholder(names[info.Connect])}\r\nReturnsRecords={info.ReturnsRecords}\r\nODBCTimeout={info.Timeout}\r\n");
                }
                done++;
            }
            foreach (var table in tables)
            {
                var text = new StringBuilder(table.Linked ? "Connect: " + ConnectionVariables.Placeholder(names[table.Connect]) + "\r\n" : string.Empty);
                table.Fields.ForEach(f => text.Append($"{f.Name}\t{f.VbaType}({f.Type})\t{f.Size}\t{(f.PrimaryKey ? "PK " : "")}{(f.AutoNumber ? "Auto " : "")}{(f.Required ? "Required" : "")}".TrimEnd() + "\r\n"));
                expected.Add(_files.Path.Combine("tables", AccessObjectText.FileName(table.Name) + ".table.txt"));
                Write(folder, "tables", AccessObjectText.FileName(table.Name) + ".table.txt", text.ToString());
                done++;
                if (options.ExportsData(table.Name))
                {
                    var file = AccessObjectText.FileName(table.Name) + ".data.tsv";
                    expected.Add(_files.Path.Combine("data", file));
                    try { Write(folder, "data", file, TableData(table, progress)); }
                    catch (COMException exception) { failed.Add($"Records of {table.Name}: {exception.Message}"); }
                }
            }
            if (progress.CancellationRequested) return (done, failed);
            failed.AddRange(options.DataTables.Where(name => schema.Table(name) == null).Select(name => $"{ExportOptions.FileName}: there is no table '{name}'."));
            // Files of objects that no longer exist disappear, so that Git sees deletions.
            foreach (var kind in Kinds.Select(k => (k.Folder, k.Extension)).Concat(new[] { (Folder: "queries", Extension: ".sql"), (Folder: "queries", Extension: QueryInfo), (Folder: "tables", Extension: ".table.txt"), (Folder: "data", Extension: ".data.tsv"), (Folder: "ribbons", Extension: RibbonExtension) }))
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
            index?.Save();
            return (done, failed);
        }

        private void WriteEnvironment(string folder, ConnectionVariables variables)
        {
            // First the .gitignore, so that the .env file is never visible to Git.
            var path = _files.Path.Combine(folder, ".gitignore");
            var text = _files.File.Exists(path) ? _files.File.ReadAllText(path) : string.Empty;
            if (!Regex.IsMatch(text, @"(?m)^/?\.env\s*$"))
            {
                Write(folder, string.Empty, ".gitignore", text + (text.Length == 0 || text.EndsWith("\n") ? string.Empty : "\r\n") + ".env\r\n");
            }
            Write(folder, string.Empty, ".env", variables.Text);
        }

        /// <summary>The records as tab-separated text in a fixed order: by the primary key, or else by the text of the lines.</summary>
        private string TableData(DbTable table, IProgressReporter progress)
        {
            var fields = table.Fields.Where(f => f.Type != 11 && f.Type < 101).ToList(); // without OLE objects, attachments and multi-valued fields
            if (fields.Count == 0) return string.Empty;
            var keys = fields.Where(f => f.PrimaryKey).Select(f => $"[{f.Name}]").ToList();
            var lines = new List<string>();
            using (var com = new ComScope())
            {
                var recordset = com.Call(com.Call(Application, "CurrentDb"), "OpenRecordset",
                    $"SELECT {string.Join(", ", fields.Select(f => $"[{f.Name}]"))} FROM [{table.Name}]" + (keys.Count > 0 ? " ORDER BY " + string.Join(", ", keys) : string.Empty), 4);
                while (!Convert.ToBoolean(com.Get(recordset, "EOF")) && !progress.CancellationRequested)
                {
                    var rows = (object[,])com.Call(recordset, "GetRows", 1000);
                    for (var row = 0; row < rows.GetLength(1); row++)
                    {
                        var current = row;
                        lines.Add(string.Join("\t", fields.Select((f, i) => DataText.Value(rows[i, current]))));
                    }
                }
                com.Call(recordset, "Close");
            }
            if (keys.Count == 0) lines.Sort(StringComparer.Ordinal);
            return string.Join("\t", fields.Select(f => DataText.Value(f.Name))) + "\r\n" + string.Concat(lines.Select(line => line + "\r\n"));
        }

        /// <summary>The lines of an exported object for comparing; with the settings of a pass-through query when both files have them.</summary>
        public string[] ComparableText(string path, string other)
        {
            if (path == null) return new string[0];
            var text = AccessObjectText.Normalize(_files.File.ReadAllText(path)).TrimEnd();
            string info = InfoPath(path), otherInfo = other == null ? null : InfoPath(other);
            if (info != null && _files.File.Exists(info) && (otherInfo == null || _files.File.Exists(otherInfo))) text += "\r\n" + _files.File.ReadAllText(info).TrimEnd();
            return VbaCode.Split(text);
        }

        private static string InfoPath(string path) => path.EndsWith(".sql", StringComparison.OrdinalIgnoreCase) ? path.Substring(0, path.Length - 4) + QueryInfo : null;

        /// <summary>The objects of a folder that differ from those of another export.</summary>
        public IReadOnlyList<(int Type, string Name, string Path)> Changed(IReadOnlyList<(int Type, string Name, string Path)> files, string current)
        {
            var here = ImportFiles(current).ToDictionary(file => (file.Type, file.Name.ToUpperInvariant()), file => file.Path);
            return files.Where(file => !here.TryGetValue((file.Type, file.Name.ToUpperInvariant()), out var path) || !ComparableText(file.Path, path).SequenceEqual(ComparableText(path, file.Path))).ToList();
        }

        private void ImportQuery(ComScope com, string name, string sql, string path)
        {
            var db = com.Call(Application, "CurrentDb");
            var existing = com.Items(com.Get(db, "QueryDefs")).FirstOrDefault(query => string.Equals(com.Text(query, "Name"), name, StringComparison.OrdinalIgnoreCase));
            var info = InfoPath(path);
            if (info == null || !_files.File.Exists(info))
            {
                if (existing == null) com.Call(db, "CreateQueryDef", name, sql);
                else if (com.Text(existing, "SQL") != sql) com.Set(existing, "SQL", sql);
                return;
            }
            var values = VbaCode.Split(_files.File.ReadAllText(info)).Select(line => line.Split(new[] { '=' }, 2)).Where(p => p.Length == 2).ToDictionary(p => p[0].Trim(), p => p[1].Trim(), StringComparer.OrdinalIgnoreCase);
            values.TryGetValue("Connect", out var text);
            var folder = _files.Path.GetDirectoryName(_files.Path.GetDirectoryName(path));
            var connect = Variables(folder).Resolve(text);
            var old = existing == null ? string.Empty : com.Text(existing, "Connect");
            // The exported string has no password: the query keeps its own connection when it only differs in that.
            if (old.Length > 0 && (connect == null || AccessObjectText.RedactConnect(old) == connect)) connect = old;
            if (string.IsNullOrEmpty(connect)) throw new InvalidOperationException($"the .env file in {folder} has no {text}");
            connect = Regex.Replace(connect, @"(?i);?\s*\b(PWD|Password)\s*=\s*\*\*\*", string.Empty);
            var query2 = existing ?? com.Call(db, "CreateQueryDef", name);
            try
            {
                if (com.Text(query2, "Connect") != connect) com.Set(query2, "Connect", connect);
                if (com.Text(query2, "SQL") != sql) com.Set(query2, "SQL", sql);
                if (values.TryGetValue("ReturnsRecords", out var returns)) com.Set(query2, "ReturnsRecords", bool.Parse(returns));
                if (values.TryGetValue("ODBCTimeout", out var timeout)) com.Set(query2, "ODBCTimeout", short.Parse(timeout, CultureInfo.InvariantCulture));
            }
            catch (Exception) when (existing == null)
            {
                com.Call(com.Get(db, "QueryDefs"), "Delete", name);
                throw;
            }
        }
    }

    public static class DataText
    {
        /// <summary>A value that looks the same on every computer and stays on its line.</summary>
        public static string Value(object value)
        {
            switch (value)
            {
                case null: case DBNull _: return @"\N";
                case DateTime date: return date.ToString(date.TimeOfDay == TimeSpan.Zero ? "yyyy-MM-dd" : "yyyy-MM-dd HH:mm:ss", CultureInfo.InvariantCulture);
                case byte[] bytes: return Convert.ToBase64String(bytes);
                case double number: return number.ToString("R", CultureInfo.InvariantCulture);
                case float number: return number.ToString("R", CultureInfo.InvariantCulture);
                default: return Convert.ToString(value, CultureInfo.InvariantCulture).Replace("\\", "\\\\").Replace("\t", "\\t").Replace("\r", "\\r").Replace("\n", "\\n");
            }
        }
    }

    /// <summary>A description of the application for AI coding tools and new developers.</summary>
    public static class ProjectGuide
    {
        public static string Text(string database, IReadOnlyList<(string Folder, string Name)> objects, DbSchema schema)
        {
            var text = new StringBuilder();
            void Line(string line = "") => text.Append(line + "\r\n");
            Line($"# {database}");
            Line();
            Line("Microsoft Access application (VBA). The files of this folder are text exported by Rubberduck; the database file itself is not edited here.");
            Line();
            Line("## Working on the files");
            Line();
            Line("- `modules/*.bas.txt`: VBA modules and classes. `forms/`, `reports/`, `macros/`: Access's own text format, with the code after `CodeBehindForm`. `queries/*.sql`: saved queries. `ribbons/*.ribbon.xml`: custom ribbons; their procedures are in `mod_Ribbon` and other standard modules. `mod_ContextMenus` is written by a tool.");
            Line("- `tables/*.table.txt` and `data/*.data.tsv` are for reading only: changing them does not change the database.");
            Line("- Keep the lines before the code (`Version =`, `Attribute`, GUIDs) and the order of the blocks as they are. Files are UTF-8; `%XX` in a file name stands for a character.");
            Line("- Connection strings are in `.env`, which must not be committed. Never write passwords into files.");
            Line("- To load changes: *Rubberduck > Access and Data > Git > Compare and Merge with Git Folder* (object by object) or *Import Application from Git Folder* (all changed objects). Both make a backup first.");
            Line("- After loading: compile the project (Debug > Compile) and run the Rubberduck tests. To update the files: *Export Application for Git*.");
            Line();
            Line("## Code rules");
            Line();
            Line("- `Option Explicit` in every module. API declarations need `PtrSafe` and `LongPtr` for handles.");
            Line("- Never build SQL from user input; use parameters of a `QueryDef`. Use `dbFailOnError` with `Execute`.");
            Line("- Close recordsets, and set object variables to `Nothing`, on the error path as well.");
            Line();
            foreach (var group in objects.Select(o => (o.Folder, o.Name)).Concat(schema.Queries.Keys.Select(name => ("queries", name))).GroupBy(o => o.Item1).OrderBy(g => g.Key, StringComparer.Ordinal))
            {
                var names = group.Select(o => o.Item2).OrderBy(n => n, StringComparer.OrdinalIgnoreCase).ToList();
                Line($"## {char.ToUpperInvariant(group.Key[0])}{group.Key.Substring(1)} ({names.Count})");
                Line();
                var prefix = names.Select(n => Regex.Match(n, @"^[a-z]{2,4}_?(?=[A-Z])").Value).Where(p => p.Length > 0).GroupBy(p => p).OrderByDescending(g => g.Count()).FirstOrDefault();
                if (prefix != null && names.Count > 2 && prefix.Count() * 2 > names.Count) { Line($"Usual prefix: `{prefix.Key}`"); Line(); }
                Line(string.Join(", ", names.Select(n => $"`{n}`")));
                Line();
            }
            Line($"## Tables ({schema.Tables.Count})");
            Line();
            foreach (var table in schema.Tables.OrderBy(t => t.Name, StringComparer.OrdinalIgnoreCase))
            {
                Line($"- `{table.Name}`{(table.Linked ? " (linked)" : "")}: " + string.Join(", ", table.Fields.Select(f => $"{f.Name} {f.VbaType}{(f.PrimaryKey ? " key" : "")}{(f.Required ? " required" : "")}")));
            }
            return text.ToString();
        }
    }

    /// <summary>VBA that shows every error of DAO and ODBC instead of only "ODBC--call failed".</summary>
    public static class ErrorTextModule
    {
        public const string Name = "mod_ErrorText";

        public const string Code = @"Option Compare Database
Option Explicit

'@Description ""The text of an error, with all messages of DAO and ODBC that belong to it. In error handlers: ErrorText(Err.Number, Err.Description)""
Public Function ErrorText(ByVal errorNumber As Long, ByVal errorDescription As String) As String
    Dim list As Object, i As Long, text As String
    text = errorDescription
    On Error Resume Next
    Set list = DBEngine.Errors
    If list.Count > 1 Then
        ' The list keeps the messages of an earlier error; its last one is the error VBA reports.
        If list(list.Count - 1).Number = errorNumber Then
            For i = 0 To list.Count - 2
                If InStr(1, text, list(i).Description, vbTextCompare) = 0 Then text = text & vbCrLf & list(i).Number & "": "" & list(i).Description
            Next
        End If
    End If
    ErrorText = text
End Function
";
    }
}
