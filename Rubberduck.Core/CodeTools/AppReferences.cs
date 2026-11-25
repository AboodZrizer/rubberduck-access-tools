using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Text.RegularExpressions;

namespace Rubberduck.CodeTools
{
    public enum AppKind { Table, Query, Field, Form, Report, Macro, Control }

    /// <summary>The object, field or control that is looked for.</summary>
    public sealed class AppTarget
    {
        public AppKind Kind { get; set; }
        /// <summary>The table of a field; the form or report of a control.</summary>
        public string Owner { get; set; } = string.Empty;
        public bool OwnerIsReport { get; set; }
        public string Name { get; set; }
        public string Title => $"{Kind} {(Owner.Length > 0 ? Owner + "." : "")}{Name}";
    }

    public enum AppTextKind { Query, Form, Report, Macro, Module, Table }

    /// <summary>One string of a design, one statement of the code, or the SQL of a query.</summary>
    public sealed class AppPart
    {
        public AppText Owner { get; set; }
        /// <summary>The property; empty for code and SQL.</summary>
        public string Property { get; set; } = string.Empty;
        public bool IsCode { get; set; }
        public string Text { get; set; }
        public int FirstLine { get; set; }
        public int LineCount { get; set; }
        /// <summary>1-based line in the code window.</summary>
        public int CodeLine { get; set; }
        /// <summary>Properties of the same control, form or macro action.</summary>
        public Dictionary<string, string> Block { get; set; } = new Dictionary<string, string>();
        public string Procedure { get; set; } = string.Empty;
    }

    public sealed class AppHit
    {
        public AppPart Part { get; set; }
        public int Start { get; set; }
        public int Length { get; set; }
        /// <summary>Makes the new text from the new name.</summary>
        public Func<string, string> Replace { get; set; }
        /// <summary>False: the name is there, but it may be something else.</summary>
        public bool Certain { get; set; }

        public string Place => Part.Owner.Kind + " " + Part.Owner.Name + (Part.IsCode ? ", line " + Part.CodeLine : Part.Property.Length == 0 ? "" :
            ", " + (Part.Block.TryGetValue("Name", out var control) ? control + "." : "") + Part.Property);

        private string Around(string text, int length)
        {
            var from = Math.Max(0, Start - 60);
            var to = Math.Min(text.Length, Start + length + 60);
            return Regex.Replace((from > 0 ? "..." : "") + text.Substring(from, to - from) + (to < text.Length ? "..." : ""), @"\s+", " ").Trim();
        }

        public string Before => Around(Part.Text, Length);
        public string After(string newName)
        {
            var text = Replace(newName);
            return Around(Part.Text.Remove(Start, Length).Insert(Start, text), text.Length);
        }
    }

    /// <summary>The text of one object, as lines that can be changed and written back.</summary>
    public sealed class AppText
    {
        public AppTextKind Kind { get; set; }
        public string Name { get; set; }
        public string[] Lines { get; set; }
        public List<AppPart> Parts { get; } = new List<AppPart>();

        public static AppText Query(string name, string sql)
        {
            var text = new AppText { Kind = AppTextKind.Query, Name = name, Lines = new[] { sql } };
            text.Parts.Add(new AppPart { Owner = text, Text = sql, LineCount = 1 });
            return text;
        }

        /// <summary>A module, with the lines of its code window.</summary>
        public static AppText Module(string name, IEnumerable<string> lines)
        {
            var text = new AppText { Kind = AppTextKind.Module, Name = name, Lines = lines.ToArray() };
            text.AddCode(0, 0);
            return text;
        }

        /// <summary>Strings of a table's design (look-up row sources, rules); they are written one by one.</summary>
        public static AppText Table(string name, IEnumerable<(string Property, string Text)> strings)
        {
            var text = new AppText { Kind = AppTextKind.Table, Name = name, Lines = new string[0] };
            text.Parts.AddRange(strings.Select(item => new AppPart { Owner = text, Property = item.Property, Text = item.Text }));
            return text;
        }

        /// <summary>A form, report or macro in Access's text format.</summary>
        public static AppText Design(AppTextKind kind, string name, string content)
        {
            var text = new AppText { Kind = kind, Name = name, Lines = VbaCode.Split(content).ToArray() };
            var blocks = new Stack<Dictionary<string, string>>();
            blocks.Push(new Dictionary<string, string>());
            var lines = text.Lines;
            for (var i = 0; i < lines.Length; i++)
            {
                if (lines[i].StartsWith("CodeBehindForm"))
                {
                    var first = i + 1;
                    while (first < lines.Length && lines[first].StartsWith("Attribute ")) first++;
                    text.AddCode(first, first);
                    break;
                }
                if (Regex.IsMatch(lines[i], @"^\s*(?:\w+\s*=\s*)?Begin\b"))
                {
                    blocks.Push(new Dictionary<string, string>());
                    continue;
                }
                if (Regex.IsMatch(lines[i], @"^\s*End\s*$"))
                {
                    if (blocks.Count > 1) blocks.Pop();
                    continue;
                }
                var match = Regex.Match(lines[i], "^\\s*(\\w+)\\s*=\\s*\"(.*)\"\\s*$");
                if (!match.Success)
                {
                    continue;
                }
                var part = new AppPart { Owner = text, Property = match.Groups[1].Value, FirstLine = i, LineCount = 1, Block = blocks.Peek() };
                var encoded = match.Groups[2].Value;
                Match more;
                while (i + 1 < lines.Length && (more = Regex.Match(lines[i + 1], "^\\s*\"(.*)\"\\s*$")).Success)
                {
                    encoded += more.Groups[1].Value;
                    part.LineCount++;
                    i++;
                }
                part.Text = Decode(encoded);
                // Access keeps long macro definitions in several comments; a name may be split between them.
                var previous = text.Parts.LastOrDefault();
                if (IsAxl(part) && previous != null && IsAxl(previous) && previous.FirstLine + previous.LineCount == part.FirstLine)
                {
                    previous.Text += part.Text.Substring(AxlStart.Length);
                    previous.LineCount += part.LineCount;
                    continue;
                }
                if (!part.Block.ContainsKey(part.Property)) part.Block.Add(part.Property, part.Text);
                text.Parts.Add(part);
            }
            return text;
        }

        private const string AxlStart = "_AXL:";
        private static bool IsAxl(AppPart part) => part.Property == "Comment" && part.Text.StartsWith(AxlStart);

        private void AddCode(int first, int offset)
        {
            var code = Lines.Skip(first).ToList();
            var procedures = VbaCode.Procedures(code);
            for (var i = 0; i < code.Count; i++)
            {
                var start = i;
                while (i + 1 < code.Count && Regex.IsMatch(code[i], @"\s_\s*$")) i++;
                var procedure = procedures.FirstOrDefault(p => start >= p.First && start <= p.Last);
                Parts.Add(new AppPart
                {
                    Owner = this, IsCode = true, Text = string.Join("\r\n", code.Skip(start).Take(i - start + 1)), FirstLine = first + start, LineCount = i - start + 1,
                    CodeLine = first + start - offset + 1, Procedure = procedure == null ? string.Empty : procedure.First + procedure.Name
                });
            }
        }

        public static string Decode(string encoded) => Regex.Replace(encoded, @"\\([0-7]{3}|.)", match =>
            match.Groups[1].Length == 3 ? ((char)Convert.ToInt32(match.Groups[1].Value, 8)).ToString() : match.Groups[1].Value);

        private static string Encode(string text) => Regex.Replace(text, "[\\\\\"\x00-\x1F]", match =>
            match.Value[0] < 32 ? "\\" + Convert.ToString(match.Value[0], 8).PadLeft(3, '0') : "\\" + match.Value);

        /// <summary>The text with the hits replaced: part by part.</summary>
        public static string Apply(AppPart part, IEnumerable<AppHit> hits, string newName)
        {
            var text = part.Text;
            foreach (var hit in hits.OrderByDescending(hit => hit.Start))
            {
                text = text.Remove(hit.Start, hit.Length).Insert(hit.Start, hit.Replace(newName));
            }
            return text;
        }

        public string[] Apply(IEnumerable<AppHit> hits, string newName)
        {
            var lines = Lines.ToList();
            foreach (var group in hits.GroupBy(hit => hit.Part).OrderByDescending(group => group.Key.FirstLine))
            {
                var part = group.Key;
                var text = Apply(part, group, newName);
                lines.RemoveRange(part.FirstLine, part.LineCount);
                lines.InsertRange(part.FirstLine, part.IsCode ? Regex.Split(text, "\r\n") : Kind == AppTextKind.Query ? new[] { text } : IsAxl(part) ? AxlLines(part, text) : StringLines(part.Property, text, Lines[part.FirstLine]));
            }
            return lines.ToArray();
        }

        private static IEnumerable<string> Pieces(string encoded, int length)
        {
            for (var at = 0; at < encoded.Length || at == 0;)
            {
                var to = Math.Min(encoded.Length, at + length);
                // not inside an escape
                var escape = Regex.Match(encoded.Substring(at, to - at), @"(?<!\\)(?:\\\\)*(\\[0-7]{0,2})$");
                if (to < encoded.Length && escape.Success && escape.Groups[1].Length < to - at) to -= escape.Groups[1].Length;
                yield return encoded.Substring(at, to - at);
                at = to;
                if (encoded.Length == 0) yield break;
            }
        }

        private static IEnumerable<string> StringLines(string property, string text, string firstLine)
        {
            var indent = Regex.Match(firstLine, @"^\s*").Value;
            return Pieces(Encode(text), 80).Select((piece, i) => i == 0 ? $"{indent}{property} =\"{piece}\"" : $"{indent}    \"{piece}\"").ToList();
        }

        private IEnumerable<string> AxlLines(AppPart part, string text)
        {
            var content = text.Substring(AxlStart.Length);
            return Enumerable.Range(0, (content.Length + 239) / 240).SelectMany(i => StringLines("Comment", AxlStart + content.Substring(i * 240, Math.Min(240, content.Length - i * 240)), Lines[part.FirstLine])).ToList();
        }
    }

    /// <summary>The names in an SQL text: its sources with their aliases, and the other identifiers.</summary>
    public sealed class SqlScan
    {
        public sealed class Name
        {
            public string Text { get; set; }
            public int Start { get; set; }
            public int Length { get; set; }
            public bool IsSource { get; set; }
            public bool IsAlias { get; set; }
            /// <summary>The name before the point, if any.</summary>
            public Name Qualifier { get; set; }
            /// <summary>Is itself before a point.</summary>
            public bool Qualifies { get; set; }
            public bool IsFunction { get; set; }
            public int Depth { get; set; }
            public bool InSelectList { get; set; }
        }

        private static readonly HashSet<string> Keywords = new HashSet<string>((
            "SELECT DISTINCT DISTINCTROW ALL TOP PERCENT FROM INNER LEFT RIGHT OUTER JOIN ON WHERE GROUP ORDER BY HAVING UNION INSERT INTO UPDATE SET DELETE VALUES AS AND OR NOT IN IS NULL LIKE BETWEEN EXISTS ANY SOME " +
            "ASC DESC TRUE FALSE PARAMETERS TRANSFORM PIVOT WITH OWNERACCESS OPTION MOD XOR EQV IMP").Split(' '), StringComparer.OrdinalIgnoreCase);

        public List<Name> Names { get; } = new List<Name>();
        /// <summary>Alias (or name) and source.</summary>
        public Dictionary<string, string> Sources { get; } = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
        /// <summary>"*" or "x.*" in a select list: the qualifiers, empty for all sources.</summary>
        public List<string> Stars { get; } = new List<string>();

        public SqlScan(string sql)
        {
            var expect = false;      // a source may follow
            var inFrom = false;
            var select = false;
            var depth = 0;
            var selectDepth = -1;
            Name last = null;        // the previous token, when it was a name
            Name source = null;      // the last source: an alias may follow
            var afterAs = false;
            var dot = false;
            foreach (Match token in Regex.Matches(sql, @"'(?:[^']|'')*'|""(?:[^""]|"""")*""|#[^#\r\n]*#|\[[^\]]*\]|[\p{L}_][\w$]*|\d[\w.]*|[^\s]"))
            {
                var t = token.Value;
                var word = t.ToUpperInvariant();
                var isName = t[0] == '[' || (char.IsLetter(t[0]) || t[0] == '_') && (dot || !Keywords.Contains(t));
                if (isName)
                {
                    var name = new Name { Text = t.Trim('[', ']'), Start = token.Index, Length = t.Length, Depth = depth, InSelectList = select && depth >= selectDepth };
                    if (dot && last != null)
                    {
                        name.Qualifier = last;
                        last.Qualifies = true;
                    }
                    else if (afterAs || source != null && !expect && inFrom)
                    {
                        name.IsAlias = true;
                        if (source != null) Sources[name.Text] = source.Text;
                        source = null;
                    }
                    else if (expect)
                    {
                        name.IsSource = true;
                        Sources[name.Text] = name.Text;
                        source = name;
                        expect = false;
                    }
                    Names.Add(name);
                    last = name;
                    afterAs = dot = false;
                    continue;
                }
                if (t == "." || t == "!")
                {
                    dot = last != null;
                    continue;
                }
                if (t == "*" && select && depth == selectDepth && (dot || sql.Length > 0 && Regex.IsMatch(sql.Substring(0, token.Index), @"(?:\bSELECT(?:\s+DISTINCT(?:ROW)?)?(?:\s+TOP\s+\d+(?:\s+PERCENT)?)?|,)\s*$", RegexOptions.IgnoreCase)))
                {
                    Stars.Add(dot && last != null ? last.Text : string.Empty);
                    if (dot && last != null) last.Qualifies = true;
                }
                if (t == "(")
                {
                    depth++;
                    if (last != null && last.IsSource) inFrom = false; // INSERT INTO source (fields)
                    if (last != null && last.Start + last.Length <= token.Index && sql.Substring(last.Start + last.Length, token.Index - last.Start - last.Length).Trim().Length == 0 && !last.IsSource && sql[last.Start] != '[') last.IsFunction = true;
                }
                else if (t == ")") depth--;
                else if (t == ",")
                {
                    if (inFrom) expect = true;
                    source = null;
                }
                else if (word == "FROM" || word == "JOIN" || word == "INTO" || word == "UPDATE")
                {
                    expect = inFrom = true;
                    select = false;
                    source = null;
                }
                else if (word == "AS")
                {
                    afterAs = true;
                    if (!inFrom) source = null;
                }
                else if (Keywords.Contains(t))
                {
                    expect = false;
                    source = null;
                    if (word != "INNER" && word != "LEFT" && word != "RIGHT" && word != "OUTER" && word != "ON" && word != "AND" && word != "OR" && word != "NOT") inFrom = false;
                    if (word == "ON") inFrom = false;
                    if (word == "SELECT")
                    {
                        select = true;
                        selectDepth = depth;
                    }
                }
                if (word != "AS") afterAs = false;
                dot = false;
                last = null;
            }
        }
    }

    /// <summary>Finds where an object, field or control is used in the texts of an application.</summary>
    public sealed class AppReferences
    {
        private readonly AppTarget _target;
        private readonly DbSchema _schema;
        private readonly List<AppHit> _hits = new List<AppHit>();
        private readonly string _bracketed;
        private readonly string _bare;
        // Sources whose field has the name because it comes from the target field.
        private readonly HashSet<string> _exposers = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        private readonly HashSet<string> _exposingForms = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        private readonly Dictionary<string, SqlScan> _queries;

        private AppReferences(AppTarget target, DbSchema schema)
        {
            _target = target;
            _schema = schema;
            var escaped = Regex.Escape(target.Name);
            _bracketed = @"\[" + escaped + @"\]";
            _bare = Regex.IsMatch(target.Name, @"^\w+$") ? @"(?<![\w\[])" + escaped + @"(?![\w\]])" : "(?!)";
            _queries = schema.Queries.ToDictionary(query => query.Key, query => new SqlScan(query.Value), StringComparer.OrdinalIgnoreCase);
        }

        public static IReadOnlyList<AppHit> Find(AppTarget target, DbSchema schema, IReadOnlyList<AppText> texts)
        {
            var search = new AppReferences(target, schema);
            if (target.Kind == AppKind.Field) search.FindExposers(texts);
            foreach (var text in texts) search.Scan(text);
            return search._hits.GroupBy(hit => (hit.Part, hit.Start)).Select(group => group.OrderByDescending(hit => hit.Certain).First())
                .OrderBy(hit => hit.Part.Owner.Kind).ThenBy(hit => hit.Part.Owner.Name, StringComparer.OrdinalIgnoreCase).ThenBy(hit => hit.Part.FirstLine).ThenBy(hit => hit.Start).ToList();
        }

        private bool Same(string name) => string.Equals(name, _target.Name, StringComparison.OrdinalIgnoreCase);

        /// <summary>A name in SQL or an expression; brackets are added when the new name needs them.</summary>
        private static string Sql(string name, bool brackets) => brackets || !Regex.IsMatch(name, @"^[A-Za-z_]\w*$") ? "[" + name + "]" : name;

        private void Add(AppPart part, int start, int length, bool certain, Func<string, string> replace) =>
            _hits.Add(new AppHit { Part = part, Start = start, Length = length, Certain = certain, Replace = replace });

        private void AddName(AppPart part, int start, int length, bool certain)
        {
            var brackets = part.Text[start] == '[';
            Add(part, start, length, certain, name => Sql(name, brackets));
        }

        private void AddText(AppPart part, int start, bool certain) => Add(part, start, _target.Name.Length, certain, name => name);

        // Adds the group "n" of each match: a plain name, e.g. inside quotation marks.
        private void AddMatches(AppPart part, string pattern, bool certain)
        {
            foreach (Match match in Regex.Matches(part.Text, pattern, RegexOptions.IgnoreCase))
            {
                var name = match.Groups["n"];
                if (name.Value.StartsWith("[")) AddName(part, name.Index, name.Length, certain);
                else Add(part, name.Index, name.Length, certain, n => n);
            }
        }

        private string N => "(?<n>" + Regex.Escape(_target.Name) + ")";
        private string Reference => "(?<n>" + _bracketed + "|" + _bare + ")";

        private void Scan(AppText text)
        {
            switch (_target.Kind)
            {
                case AppKind.Table:
                case AppKind.Query:
                    foreach (var part in text.Parts) ScanSource(part);
                    break;
                case AppKind.Field:
                    ScanField(text);
                    break;
                case AppKind.Control:
                    ScanControl(text);
                    break;
                default:
                    foreach (var part in text.Parts) ScanObject(part);
                    break;
            }
        }

        private static bool IsMessage(AppPart part) => Regex.IsMatch(part.Text, @"^\s*(?:MsgBox\b|Debug\.Print\b|Err\.Raise\b|.*=\s*MsgBox\s*\()", RegexOptions.IgnoreCase);

        private const string SqlStart = @"^\s*(?:SELECT|INSERT|UPDATE|DELETE|FROM|WHERE|AND|OR|ORDER\s+BY|GROUP\s+BY|HAVING|SET|INNER|LEFT|RIGHT|JOIN|UNION|VALUES|INTO|TRANSFORM|PARAMETERS|ON)\b";

        /// <summary>The strings of a statement as one text, with the place of each character.</summary>
        private static (string Text, List<int> Map) Strings(AppPart part)
        {
            var text = new StringBuilder();
            var map = new List<int>();
            foreach (Match match in Regex.Matches(CodeOnly(part.Text), "\"((?:[^\"\r\n]|\"\")*)\""))
            {
                var value = match.Groups[1];
                for (var i = 0; i < value.Length; i++)
                {
                    text.Append(value.Value[i]);
                    map.Add(value.Index + i);
                }
                text.Append(' ');
                map.Add(-1);
            }
            return (text.ToString(), map);
        }

        // Without the comment; the length of the rest does not change.
        private static string CodeOnly(string statement) => string.Join("\r\n", Regex.Split(statement, "\r\n").Select(VbaCode.StripComment));

        private const string Domain = @"\bD(?:Lookup|Count|Sum|Max|Min|Avg|First|Last|StDevP?|VarP?)\s*\(\s*""(?<f>(?:[^""]|"""")*)""\s*,\s*""(?<t>(?:[^""]|"""")*)""(?:\s*,\s*""(?<c>(?:[^""]|"""")*)"")?";

        // ---- tables and queries

        private void ScanSource(AppPart part)
        {
            if (part.Property == "Name" || part.Property == "Caption")
            {
                return;
            }
            if (part.IsCode)
            {
                var code = CodeOnly(part.Text);
                var known = @"(?:OpenRecordset\s*\(\s*|(?:TableDefs|QueryDefs|AllTables|AllQueries)\s*\(\s*|Open(?:Table|Query)\s*\(?\s*|\b(?:RecordSource|RowSource)\s*=\s*)""";
                foreach (Match match in Regex.Matches(code, "\"" + N + "\"", RegexOptions.IgnoreCase))
                {
                    var before = code.Substring(0, match.Index + 1);
                    Add(part, match.Groups["n"].Index, match.Groups["n"].Length, Regex.IsMatch(before, known + "$", RegexOptions.IgnoreCase) || Regex.IsMatch(before, @"\bD(?:Lookup|Count|Sum|Max|Min|Avg|First|Last)\s*\(\s*""[^""]*""\s*,\s*""$", RegexOptions.IgnoreCase), name => name);
                }
                foreach (Match match in Regex.Matches(code, @"\b(?:TableDefs|QueryDefs)\s*!\s*" + Reference, RegexOptions.IgnoreCase)) AddName(part, match.Groups["n"].Index, match.Groups["n"].Length, true);
                var (text, map) = Strings(part);
                if (text.Length > 0) ScanSql(part, text, map, !IsMessage(part));
                return;
            }
            AddMatches(part, Domain.Replace("(?<t>(?:[^\"]|\"\")*)", @"\[?" + N + @"\]?"), true);
            if (part.Property == "SourceObject") AddMatches(part, @"^(?:Table|Query)\." + N + "$", true);
            else if (Same(part.Text.Trim('[', ']')) && !(part.Block.TryGetValue("RowSourceType", out var type) && type == "Value List"))
            {
                var isSource = part.Property == "RecordSource" || part.Property == "RowSource" || part.Property.StartsWith("RowSource of ")
                    || part.Property == "Argument" && part.Block.TryGetValue("Action", out var action) && Regex.IsMatch(action, "Table|Query|Transfer|Output|EMail|Delete|Rename|CopyObject|SelectObject");
                if (isSource || part.Property == "Argument") AddText(part, part.Text.StartsWith("[") ? 1 : 0, isSource);
            }
            else if (part.Text.StartsWith("_AXL:")) AddMatches(part, "<Argument Name=\"(?:TableName|QueryName|ObjectName|Source|Destination)\">" + N + "</", true);
            else ScanSql(part, part.Text, null, SqlNames.IsSql(part.Text) || Regex.IsMatch(part.Text, @"^\s*(?:PARAMETERS|TRANSFORM)\b", RegexOptions.IgnoreCase) || part.Owner.Kind == AppTextKind.Query || Regex.IsMatch(part.Property, "^(?:OrderBy|Filter|ServerFilter)$"));
        }

        private void ScanSql(AppPart part, string sql, List<int> map, bool isSql)
        {
            if (sql.IndexOf(_target.Name, StringComparison.OrdinalIgnoreCase) < 0)
            {
                return;
            }
            var scan = new SqlScan(sql);
            var looksLikeSql = isSql && (map == null || Regex.IsMatch(sql, SqlStart, RegexOptions.IgnoreCase));
            foreach (var name in scan.Names.Where(name => Same(name.Text)))
            {
                var isAliasOfOther = scan.Sources.TryGetValue(name.Text, out var real) && !Same(real);
                if (!(name.IsSource || name.Qualifies && name.Qualifier == null) || name.IsAlias || name.Qualifies && isAliasOfOther)
                {
                    continue;
                }
                var start = map == null ? name.Start : map[name.Start];
                AddName(part, start, name.Length, looksLikeSql || map == null && isSql);
            }
        }

        // ---- fields

        private bool HasField(string source) => _schema.Table(source) is DbTable table && table.Fields.Any(field => Same(field.Name));

        private void FindExposers(IReadOnlyList<AppText> texts)
        {
            _exposers.Add(_target.Owner);
            for (var count = 0; count != _exposers.Count;)
            {
                count = _exposers.Count;
                foreach (var query in _queries.Where(query => !_exposers.Contains(query.Key)))
                {
                    if (Exposes(query.Value)) _exposers.Add(query.Key);
                }
            }
            foreach (var text in texts.Where(text => text.Kind == AppTextKind.Form || text.Kind == AppTextKind.Report))
            {
                if (SourceExposes(RecordSource(text))) _exposingForms.Add(text.Kind + "." + text.Name);
            }
        }

        private static string RecordSource(AppText text) => text.Parts.FirstOrDefault(part => part.Property == "RecordSource")?.Text ?? string.Empty;

        private bool Exposes(SqlScan scan)
        {
            if (!scan.Sources.Values.Any(_exposers.Contains) || scan.Names.Any(name => name.IsAlias && Same(name.Text)))
            {
                return false;
            }
            return scan.Stars.Any(star => star.Length == 0 || scan.Sources.TryGetValue(star, out var source) && _exposers.Contains(source))
                || scan.Names.Any(name => name.InSelectList && !name.Qualifies && Same(name.Text) && IsField(scan, name) != false);
        }

        private bool SourceExposes(string source) => SqlNames.IsSql(source) ? Exposes(new SqlScan(source)) : _exposers.Contains(source.Trim('[', ']', ';', ' '));

        /// <summary>Whether the name is the target field: true, false, or null when it may be.</summary>
        private bool? IsField(SqlScan scan, SqlScan.Name name)
        {
            if (name.IsSource || name.IsAlias || name.IsFunction || name.Qualifies)
            {
                return false;
            }
            if (name.Qualifier != null)
            {
                if (name.Qualifier.Qualifier != null) return false; // Forms!Name!Control
                return scan.Sources.TryGetValue(name.Qualifier.Text, out var source) ? _exposers.Contains(source) : _exposers.Contains(name.Qualifier.Text);
            }
            var sources = scan.Sources.Values.Distinct(StringComparer.OrdinalIgnoreCase).ToList();
            if (!sources.Any(_exposers.Contains))
            {
                return sources.Count == 0 ? (bool?)null : false;
            }
            var others = sources.Where(source => !_exposers.Contains(source)).ToList();
            if (others.Any(HasField) || scan.Names.Any(other => other.IsAlias && Same(other.Text)))
            {
                return null;
            }
            // a query that does not pass the field on but has a column of that name
            return others.Any(source => _queries.TryGetValue(source, out var query) && query.Names.Any(other => Same(other.Text))) ? (bool?)null : true;
        }

        private void ScanFieldSql(AppPart part, string sql, List<int> map, SqlScan sources, bool sure)
        {
            if (sql.IndexOf(_target.Name, StringComparison.OrdinalIgnoreCase) < 0)
            {
                return;
            }
            var scan = new SqlScan(sql);
            if (scan.Sources.Count == 0 && sources != null)
            {
                foreach (var source in sources.Sources) scan.Sources[source.Key] = source.Value;
            }
            foreach (var name in scan.Names.Where(name => Same(name.Text)))
            {
                var isField = IsField(scan, name);
                if (isField != false) AddName(part, map == null ? name.Start : map[name.Start], name.Length, sure && isField == true);
            }
        }

        // DLookup("field", "source", "criteria")
        private void ScanDomain(AppPart part, string text)
        {
            foreach (Match match in Regex.Matches(text, Domain, RegexOptions.IgnoreCase))
            {
                if (_exposers.Contains(match.Groups["t"].Value.Trim('[', ']')))
                {
                    foreach (var group in new[] { match.Groups["f"], match.Groups["c"] })
                    {
                        foreach (Match name in Regex.Matches(group.Value, Reference, RegexOptions.IgnoreCase)) AddName(part, group.Index + name.Index, name.Length, true);
                    }
                }
            }
        }

        private void ScanField(AppText text)
        {
            var isForm = text.Kind == AppTextKind.Form || text.Kind == AppTextKind.Report;
            var exposing = isForm && _exposingForms.Contains(text.Kind + "." + text.Name);
            // In a form, a control of that name comes before the field; its own name does not change.
            var hasControl = isForm && text.Parts.Any(part => part.Property == "Name" && Same(part.Text) && (part.Block.ContainsKey("ControlSource") || !part.Block.ContainsKey("Caption")));
            foreach (var part in text.Parts.Where(part => !part.IsCode)) ScanFieldProperty(text, part, isForm, exposing, hasControl);
            foreach (var procedure in text.Parts.Where(part => part.IsCode).GroupBy(part => part.Procedure)) ScanFieldCode(procedure.ToList(), exposing, hasControl);
        }

        private void ScanFieldProperty(AppText text, AppPart part, bool isForm, bool exposing, bool hasControl)
        {
            if (part.Property == "Name" || part.Property == "Caption")
            {
                return;
            }
            if (part.Text.IndexOf(_target.Name, StringComparison.OrdinalIgnoreCase) < 0)
            {
                return;
            }
            if (part.Property.StartsWith("Expression of ") || part.Property.StartsWith("Rule"))
            {
                if (_exposers.Contains(text.Name)) AddMatches(part, Reference, true);
                return;
            }
            ScanDomain(part, part.Text);
            if (text.Kind == AppTextKind.Query || SqlNames.IsSql(part.Text))
            {
                ScanFieldSql(part, part.Text, null, null, true);
            }
            else if (part.Property == "ControlSource" && Same(part.Text.Trim('[', ']')))
            {
                if (exposing) AddText(part, part.Text.StartsWith("[") ? 1 : 0, true);
            }
            else if (part.Property == "LinkChildFields" || part.Property == "LinkMasterFields")
            {
                var child = part.Block.TryGetValue("SourceObject", out var source) && (_exposingForms.Contains(source.StartsWith("Form.") || source.StartsWith("Report.") ? source : "Form." + source)
                    || (source.StartsWith("Table.") || source.StartsWith("Query.")) && _exposers.Contains(source.Substring(6)));
                var certain = part.Property == "LinkChildFields" ? child : exposing && !hasControl;
                if (certain) AddMatches(part, @"(?<=^|;)\s*\[?" + N + @"\]?\s*(?=;|$)", true);
            }
            else if (part.Property == "OrderBy" || part.Property == "Filter")
            {
                if (exposing) AddMatches(part, Reference, true);
            }
            else if (part.Text.StartsWith("=") || part.Property == "Condition" || part.Property == "Argument" || part.Text.StartsWith("_AXL:"))
            {
                // Forms!Form!Name is a control or field of that form; [Name] alone is one of this form.
                foreach (Match match in Regex.Matches(part.Text, @"(?:\[?(?:Forms|Reports)\]?\s*!\s*\[?(?<form>[^\]!.]+?)\]?\s*[!.]\s*)?(?<![!.]\s*)(?<n>" + _bracketed + ")|" + @"\[?Forms\]?\s*!\s*\[?(?<form>[^\]!.]+?)\]?\s*[!.]\s*(?<n>" + _bracketed + "|" + _bare + ")", RegexOptions.IgnoreCase))
                {
                    var form = match.Groups["form"];
                    if (form.Success)
                    {
                        if (_exposingForms.Contains("Form." + form.Value)) AddName(part, match.Groups["n"].Index, match.Groups["n"].Length, false);
                    }
                    else if (!isForm || exposing) AddName(part, match.Groups["n"].Index, match.Groups["n"].Length, exposing && !hasControl && part.Property != "Argument" && part.Property != "Comment");
                }
            }
        }

        private void ScanFieldCode(IReadOnlyList<AppPart> parts, bool exposing, bool hasControl)
        {
            var strings = parts.ToDictionary(part => part, Strings);
            // All SQL of the procedure: a text built in several statements has its sources in one of them.
            var pool = new SqlScan(string.Empty);
            foreach (var text in strings.Where(item => !IsMessage(item.Key)).Select(item => item.Value.Text).Where(text => Regex.IsMatch(text, SqlStart, RegexOptions.IgnoreCase)))
            {
                foreach (var source in new SqlScan(text).Sources) pool.Sources[source.Key] = source.Value;
            }
            var recordsets = new Dictionary<string, bool>(StringComparer.OrdinalIgnoreCase);
            foreach (var part in parts)
            {
                var set = Regex.Match(CodeOnly(part.Text), @"^\s*Set\s+(\w+)\s*=.*\bOpenRecordset\s*\(\s*(""(?:[^""]|"""")*"")?", RegexOptions.IgnoreCase | RegexOptions.Singleline);
                if (set.Success)
                {
                    var exposes = set.Groups[2].Success && SourceExposes(strings[part].Text.Trim());
                    var name = set.Groups[1].Value;
                    recordsets[name] = exposes && (!recordsets.TryGetValue(name, out var other) || other);
                }
            }
            foreach (var part in parts)
            {
                var code = CodeOnly(part.Text);
                if (code.IndexOf(_target.Name, StringComparison.OrdinalIgnoreCase) < 0)
                {
                    continue;
                }
                ScanDomain(part, code);
                var (text, map) = strings[part];
                var isSql = Regex.IsMatch(text, SqlStart, RegexOptions.IgnoreCase) && !IsMessage(part);
                if (isSql) ScanFieldSql(part, text, map, pool, true);
                foreach (Match match in Regex.Matches(code, @"\bMe\s*[!.]\s*" + Reference + @"|\bMe\s*\(\s*""" + N + @"""\s*\)", RegexOptions.IgnoreCase))
                {
                    if (!exposing) continue;
                    var name = match.Groups["n"];
                    if (code[name.Index - 1] == '"') Add(part, name.Index, name.Length, !hasControl, n => n);
                    else AddName(part, name.Index, name.Length, !hasControl);
                }
                foreach (Match match in Regex.Matches(code, @"(?<rs>[\w.]*?(?<v>\w*))\s*(?:(?:\.\s*Fields\s*)?\(\s*""" + N + @"""\s*\)|!\s*" + Reference + @"|\.\s*Fields\s*!\s*" + Reference + ")", RegexOptions.IgnoreCase))
                {
                    var variable = match.Groups["v"].Value;
                    var name = match.Groups["n"];
                    if (string.Equals(variable, "Me", StringComparison.OrdinalIgnoreCase) || Regex.IsMatch(variable, "^(?:OpenRecordset|Controls|Forms|Reports|TableDefs|QueryDefs|MsgBox|OpenForm|OpenReport)$", RegexOptions.IgnoreCase)) continue;
                    var known = recordsets.TryGetValue(variable, out var exposes);
                    if (known && !exposes && pool.Sources.Count > 0 && !pool.Sources.Values.Any(_exposers.Contains)) continue;
                    if (code[name.Index - 1] == '"') Add(part, name.Index, name.Length, known && exposes, n => n);
                    else AddName(part, name.Index, name.Length, known && exposes);
                }
                if (!isSql)
                {
                    // Criteria and the like: the name alone, in brackets, or before a comparison.
                    foreach (Match match in Regex.Matches(text, @"(?<n>" + _bracketed + ")|" + _bare.Replace("(?!)", "(?!)") + @"(?=\s*(?:=|<|>|\b(?:Like|In|Is|Between)\b))", RegexOptions.IgnoreCase))
                    {
                        if (!IsMessage(part) && match.Length > 0) AddName(part, map[match.Index], match.Length, false);
                    }
                }
            }
        }

        // ---- forms, reports, macros

        private void ScanObject(AppPart part)
        {
            var text = part.IsCode ? CodeOnly(part.Text) : part.Text;
            if (text.IndexOf(_target.Name, StringComparison.OrdinalIgnoreCase) < 0 || !part.IsCode && (part.Property == "Name" || part.Property == "Caption"))
            {
                return;
            }
            if (_target.Kind == AppKind.Macro)
            {
                if (part.IsCode) AddMatches(part, @"\bRunMacro\s*\(?\s*""" + N + @"(?=""|\.)", true);
                else if (Regex.IsMatch(part.Property, "^(?:On|Before|After)[A-Z]")) AddMatches(part, "^" + N + @"(?=$|\.)", true);
                else if (part.Property == "Argument" && part.Block.TryGetValue("Action", out var action)) AddMatches(part, "^" + N + @"(?=$|\.)", action == "RunMacro");
                else if (part.Text.StartsWith("_AXL:")) AddMatches(part, "<Argument Name=\"MacroName\">" + N + @"(?=<|\.)", true);
            }
            else
            {
                var kind = _target.Kind.ToString();
                foreach (Match match in Regex.Matches(text, @"(?:\b|\[)" + kind + @"s\]?\s*!\s*" + Reference, RegexOptions.IgnoreCase)) AddName(part, match.Groups["n"].Index, match.Groups["n"].Length, true);
                if (part.IsCode)
                {
                    var prefix = kind + "_";
                    foreach (Match match in Regex.Matches(text, @"(?<![\w.!""])" + prefix + N + @"(?!\w)", RegexOptions.IgnoreCase)) AddText(part, match.Groups["n"].Index, true);
                    foreach (Match match in Regex.Matches(text, "\"" + N + "\"", RegexOptions.IgnoreCase))
                    {
                        Add(part, match.Groups["n"].Index, match.Groups["n"].Length, Regex.IsMatch(text.Substring(0, match.Index), @"(?:Open" + kind + @"\s*\(?|\b(?:All)?" + kind + @"s\s*\(|\bac" + kind + @"\s*,)\s*$", RegexOptions.IgnoreCase), name => name);
                    }
                    AddMatches(part, "\"" + kind + @"\." + N + "\"", true);
                }
                else if (part.Property == "SourceObject") AddMatches(part, "^(?:" + kind + @"\." + (_target.Kind == AppKind.Form ? "|" : "") + ")" + N + "$", true);
                else if (part.Property == "Argument" && part.Block.TryGetValue("Action", out var action)) AddMatches(part, "^" + N + "$", action == "Open" + kind);
                else if (part.Text.StartsWith("_AXL:")) AddMatches(part, "<Argument Name=\"(?:" + kind + "Name|ObjectName)\">" + N + "</", true);
            }
        }

        // ---- controls

        private void ScanControl(AppText text)
        {
            var isOwner = text.Name == _target.Owner && text.Kind == (_target.OwnerIsReport ? AppTextKind.Report : AppTextKind.Form);
            var owner = Regex.Escape(_target.Owner);
            var kind = _target.OwnerIsReport ? "Report" : "Form";
            var ownerReference = @"(?:(?:\b|\[)" + kind + @"s\]?\s*(?:!\s*(?:\[" + owner + @"\]|" + (Regex.IsMatch(_target.Owner, @"^\w+$") ? owner + @"\b" : "(?!)") + @")|\(\s*""" + owner + @"""\s*\))|(?<!\w)" + kind + "_" + owner + @"(?!\w))";
            foreach (var part in text.Parts)
            {
                var value = part.IsCode ? CodeOnly(part.Text) : part.Text;
                if (value.IndexOf(_target.Name, StringComparison.OrdinalIgnoreCase) < 0) continue;
                foreach (Match match in Regex.Matches(value, ownerReference + @"\s*[!.]\s*(?:Controls\s*(?:!\s*|\(\s*""))?" + Reference, RegexOptions.IgnoreCase))
                {
                    var name = match.Groups["n"];
                    if (value[name.Index - 1] == '"') Add(part, name.Index, name.Length, true, n => n);
                    else AddName(part, name.Index, name.Length, true);
                }
                if (!isOwner)
                {
                    AddMatches(part, @"\bParent\s*[!.]\s*" + Reference, false);
                    AddMatches(part, @"\.\s*Form\s*[!.]\s*" + Reference, false);
                }
                else if (!part.IsCode)
                {
                    if (part.Property == "Name" && Same(part.Text) && text.Parts.Any(other => other.Block == part.Block)) AddText(part, 0, true);
                    else if (part.Property == "LinkMasterFields") AddMatches(part, @"(?<=^|;)\s*\[?" + N + @"\]?\s*(?=;|$)", true);
                    else if (part.Property == "ControlSource" && !part.Text.StartsWith("=")) { } // a field
                    else if (!SqlNames.IsSql(part.Text) && part.Property != "Caption") AddMatches(part, @"(?<![!.\]]\s*)(?<n>" + _bracketed + ")", part.Text.StartsWith("=") || part.Property == "Condition");
                }
            }
            if (isOwner)
            {
                var code = text.Parts.Where(part => part.IsCode).ToList();
                var lines = code.SelectMany(part => Regex.Split(part.Text, "\r\n")).ToArray();
                var changed = ControlRename.InCode(lines, _target.Name, "\u0001");
                var line = 0;
                foreach (var part in code)
                {
                    var count = Regex.Split(part.Text, "\r\n").Length;
                    var from = line;
                    if (!lines.Skip(from).Take(count).SequenceEqual(changed.Skip(from).Take(count)))
                    {
                        _hits.RemoveAll(hit => hit.Part == part);
                        var others = ownerReference;
                        // The whole statement: event names, Me.Name, Controls("Name") and Name alone.
                        Add(part, 0, part.Text.Length, true, name => Regex.Replace(string.Join("\r\n", ControlRename.InCode(lines, _target.Name, name).Skip(from).Take(count)),
                            "(" + others + @"\s*[!.]\s*(?:Controls\s*(?:!\s*|\(\s*""))?)" + Reference, match => match.Groups[1].Value + Sql(name, match.Groups["n"].Value.StartsWith("[")), RegexOptions.IgnoreCase));
                    }
                    line += count;
                }
            }
        }
    }
}
