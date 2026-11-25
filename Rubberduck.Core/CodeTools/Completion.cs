using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Text.RegularExpressions;

namespace Rubberduck.CodeTools
{
    /// <summary>Which closing line belongs to a line that opens a block.</summary>
    public static class BlockRules
    {
        private static readonly (Regex Open, Regex Close, string Closer)[] Rules =
        {
            (Rule(@"If\b.*\bThen$"), Rule(@"End\s+If\b.*"), "End If"),
            (Rule(@"#If\b.*\bThen$"), Rule(@"#End\s+If\b.*"), "#End If"),
            (Rule(@"For\s+(?:Each\s+\S+\s+In\s+\S.*|\S.*=.*\bTo\b\s*\S.*)"), Rule(@"Next\b.*"), "Next"),
            (Rule(@"Do(?:\s+(?:While|Until)\s+\S.*)?"), Rule(@"Loop\b.*"), "Loop"),
            (Rule(@"While\s+\S.*"), Rule(@"Wend\b.*"), "Wend"),
            (Rule(@"With\s+\S.*"), Rule(@"End\s+With\b.*"), "End With"),
            (Rule(@"Select\s+Case\s+\S.*"), Rule(@"End\s+Select\b.*"), "End Select"),
            (Rule(@"(?:(?:Public|Private)\s+)?Type\s+\w+"), Rule(@"End\s+Type\b.*"), "End Type"),
            (Rule(@"(?:(?:Public|Private)\s+)?Enum\s+\w+"), Rule(@"End\s+Enum\b.*"), "End Enum")
        };

        private static Regex Rule(string pattern) => new Regex(@"^(?:\d+:?\s+)?" + pattern + "$", RegexOptions.IgnoreCase);

        /// <summary>The line to add when Enter is pressed at the end of a line, or null: no block, or it is closed already.</summary>
        public static string Closer(IReadOnlyList<string> lines, int line)
        {
            var statements = Statements(lines);
            var current = statements.FirstOrDefault(s => s.Last == line);
            if (current.Text == null)
            {
                return null;
            }
            var rule = Rules.FirstOrDefault(r => r.Open.IsMatch(current.Text));
            if (rule.Closer == null)
            {
                return null;
            }
            // Only lines of the same procedure (or the declarations) can close it.
            var procedure = VbaCode.Procedures(lines).FirstOrDefault(p => p.First <= line && line <= p.Last);
            var first = procedure?.First ?? 0;
            var last = procedure?.Last ?? lines.Count - 1;
            var balance = 0;
            foreach (var statement in statements.Where(s => s.Last >= first && s.Last <= last))
            {
                if (rule.Open.IsMatch(statement.Text))
                {
                    balance++;
                }
                else if (rule.Close.IsMatch(statement.Text))
                {
                    balance -= rule.Closer == "Next" ? statement.Text.Count(c => c == ',') + 1 : 1;
                }
            }
            return balance > 0 ? rule.Closer : null;
        }

        private static List<(string Text, int Last)> Statements(IReadOnlyList<string> lines)
        {
            var result = new List<(string, int)>();
            var text = string.Empty;
            for (var i = 0; i < lines.Count; i++)
            {
                var line = VbaCode.StripComment(lines[i]).Trim();
                if (VbaCode.IsContinued(lines[i]))
                {
                    text += line.TrimEnd('_');
                    continue;
                }
                text += line;
                // Statements on one line close their blocks themselves; they are judged one by one.
                var parts = SplitStatements(text);
                result.AddRange(parts.Count == 1 ? new[] { (parts[0], i) } : parts.Select(part => (part, i)));
                text = string.Empty;
            }
            return result;
        }

        private static List<string> SplitStatements(string text)
        {
            var parts = new List<string>();
            var start = 0;
            var inString = false;
            for (var i = 0; i < text.Length; i++)
            {
                if (text[i] == '"') inString = !inString;
                if (text[i] == ':' && !inString && (i + 1 == text.Length || text[i + 1] != '='))
                {
                    parts.Add(text.Substring(start, i - start).Trim());
                    start = i + 1;
                }
            }
            parts.Add(text.Substring(start).Trim());
            return parts;
        }
    }

    /// <summary>Enter inside a comment.</summary>
    public static class CommentRules
    {
        /// <summary>
        /// The line and the one that follows it, or null when Enter needs no help. A comment goes on when the caret is inside its
        /// text, or at the end of a comment that has another one above it; Enter in an empty comment line ends it.
        /// </summary>
        public static (string Line, string Next)? Continue(string previous, string line, int column)
        {
            var match = Regex.Match(line, @"^(\s*)'(?!@)(\s*)(.*)$");
            if (!match.Success || column <= match.Groups[1].Length || column > line.Length)
            {
                return null;
            }
            var indent = match.Groups[1].Value;
            var text = match.Groups[3].Value;
            if (text.Length == 0)
            {
                return IsComment(previous) ? (indent, (string)null) : ((string, string)?)null;
            }
            var right = line.Substring(column);
            if (right.Trim().Length == 0 && !IsComment(previous))
            {
                return null;
            }
            var space = match.Groups[2].Length == 0 ? string.Empty : match.Groups[2].Value;
            return (line.Substring(0, column).TrimEnd(), indent + "'" + space + right.TrimStart());
        }

        private static bool IsComment(string line) => line != null && Regex.IsMatch(line, @"^\s*'(?!@)");
    }

    /// <summary>A snippet's text with the places the user fills in.</summary>
    public sealed class SnippetExpansion
    {
        public sealed class Field
        {
            public string Name { get; set; }
            public int Line { get; set; }
            public int Column { get; set; }
            public int Length { get; set; }
        }

        public List<string> Lines { get; } = new List<string>();
        public List<Field> Fields { get; } = new List<Field>();

        /// <summary>The caret's final place comes last, as a field without a name.</summary>
        public static SnippetExpansion Create(string snippet, IReadOnlyDictionary<string, string> values, string indent)
        {
            var defaults = Snippets.Parameters(snippet).ToDictionary(p => p.Name, p => p.Default);
            var result = new SnippetExpansion();
            Field cursor = null;
            var lines = VbaCode.Split(Snippets.Body(snippet).TrimEnd('\r', '\n'));
            for (var i = 0; i < lines.Length; i++)
            {
                var text = new StringBuilder(lines[i].Length == 0 ? string.Empty : indent);
                var position = 0;
                foreach (Match match in Regex.Matches(lines[i], @"\$\{(\w+)(?::([^}]*))?\}|\$CURSOR\$"))
                {
                    text.Append(lines[i], position, match.Index - position);
                    position = match.Index + match.Length;
                    var name = match.Groups[1].Value;
                    if (match.Value == Snippets.Cursor)
                    {
                        cursor = new Field { Line = i, Column = text.Length };
                    }
                    else if (values.TryGetValue(name, out var value))
                    {
                        text.Append(value);
                    }
                    else
                    {
                        var standard = defaults.TryGetValue(name, out var found) && found.Length > 0 ? found : name;
                        result.Fields.Add(new Field { Name = name, Line = i, Column = text.Length, Length = standard.Length });
                        text.Append(standard);
                    }
                }
                text.Append(lines[i], position, lines[i].Length - position);
                result.Lines.Add(text.ToString());
            }
            result.Fields.Add(cursor ?? new Field { Line = lines.Length - 1, Column = result.Lines[lines.Length - 1].Length });
            return result;
        }

        /// <summary>
        /// Takes over what the user typed into a field, given the current text of its line: moves the later fields of that line
        /// and gives the fields with the same name the same text. Returns the other lines that changed, or null when the line
        /// was edited outside the field.
        /// </summary>
        public IReadOnlyList<int> Commit(Field field, string lineText)
        {
            var before = Lines[field.Line];
            var delta = lineText.Length - before.Length;
            if (field.Length + delta < 0 || field.Column > lineText.Length
                || !lineText.StartsWith(before.Substring(0, field.Column), StringComparison.OrdinalIgnoreCase)
                || !lineText.EndsWith(before.Substring(field.Column + field.Length), StringComparison.OrdinalIgnoreCase))
            {
                return null;
            }
            Lines[field.Line] = lineText;
            field.Length += delta;
            Shift(field, delta);
            var changed = new HashSet<int>();
            if (field.Name != null)
            {
                var text = lineText.Substring(field.Column, field.Length);
                foreach (var twin in Fields.Where(f => f != field && f.Name == field.Name))
                {
                    var line = Lines[twin.Line];
                    if (line.Substring(twin.Column, twin.Length) == text) continue;
                    Lines[twin.Line] = line.Substring(0, twin.Column) + text + line.Substring(twin.Column + twin.Length);
                    var moved = text.Length - twin.Length;
                    twin.Length = text.Length;
                    Shift(twin, moved);
                    changed.Add(twin.Line);
                }
            }
            return changed.ToList();
        }

        private void Shift(Field field, int delta)
        {
            foreach (var other in Fields.Where(f => f != field && f.Line == field.Line && f.Column > field.Column))
            {
                other.Column += delta;
            }
        }
    }

    public enum NameKind
    {
        Annotations,
        Tables,
        TableObjects,
        QueryObjects,
        Fields,
        Forms,
        Reports,
        Macros,
        FormControls,
        ReportControls
    }

    /// <summary>The names that fit at the caret.</summary>
    public sealed class NameRequest
    {
        /// <summary>Source name for the form or report the code belongs to.</summary>
        public const string Me = "Me";

        public NameKind Kind { get; set; }
        /// <summary>Tables, queries or SQL the fields come from, or the owner of the controls.</summary>
        public IReadOnlyList<string> Sources { get; set; } = new string[0];
        public string Fragment { get; set; }
        /// <summary>0-based column where the fragment starts (including an opening bracket).</summary>
        public int Start { get; set; }
        /// <summary>A name with unusual characters needs brackets here.</summary>
        public bool Brackets { get; set; }

        public string Text(string name) =>
            Brackets && (Regex.IsMatch(name, @"^\w+$") == false || Fragment.StartsWith("[")) ? "[" + name + "]" : name;

        public static NameRequest Find(IReadOnlyList<string> lines, int line, int column)
        {
            if (line < 0 || line >= lines.Count || column > lines[line].Length)
            {
                return null;
            }
            // The statement up to the caret, over line continuations.
            var first = line;
            while (first > 0 && VbaCode.IsContinued(lines[first - 1])) first--;
            var left = string.Concat(Enumerable.Range(first, line - first).Select(i => lines[i].TrimEnd().TrimEnd('_'))) + lines[line].Substring(0, column);
            var last = line;
            while (last < lines.Count - 1 && VbaCode.IsContinued(lines[last])) last++;
            var right = lines[line].Substring(column) + string.Concat(Enumerable.Range(line + 1, last - line).Select(i => " " + lines[i]));

            var annotation = Regex.Match(left, @"^\s*'@(\w*)$");
            if (annotation.Success)
            {
                return new NameRequest { Kind = NameKind.Annotations, Fragment = annotation.Groups[1].Value, Start = column - annotation.Groups[1].Length };
            }
            var open = StringStart(left, out var inComment);
            if (inComment)
            {
                return null;
            }
            var request = open < 0 ? Bang(lines, line, left) : InString(lines, line, left.Substring(0, open), left.Substring(open + 1), right);
            if (request != null)
            {
                request.Start = column - request.Fragment.Length;
                if (request.Start < 0) return null;
            }
            return request;
        }

        private static int StringStart(string text, out bool inComment)
        {
            inComment = false;
            var start = -1;
            for (var i = 0; i < text.Length; i++)
            {
                if (text[i] == '"') start = start < 0 ? i : -1;
                else if (text[i] == '\'' && start < 0) { inComment = true; return -1; }
            }
            return start;
        }

        private const string NamePattern = @"\[[^\]]+\]|\w+";
        private static string Clean(string name) => name.Trim().Trim('[', ']');

        private static NameRequest Bang(IReadOnlyList<string> lines, int line, string left)
        {
            var match = Regex.Match(left, @"(?:^|[^\w\])])(?<owner>(?:(?:" + NamePattern + @")[.!])*(?:" + NamePattern + @"))?!(?<fragment>\[[^\]]*|\w*)$");
            if (!match.Success)
            {
                return null;
            }
            var fragment = match.Groups["fragment"].Value;
            var owner = match.Groups["owner"].Value;
            if (owner.Length == 0)
            {
                owner = EnclosingWith(lines, line);
                if (owner == null) return null;
            }
            return Member(lines, line, owner, fragment, true);
        }

        private static NameRequest Member(IReadOnlyList<string> lines, int line, string owner, string fragment, bool brackets)
        {
            NameRequest Make(NameKind kind, params string[] sources) => new NameRequest { Kind = kind, Sources = sources, Fragment = fragment, Brackets = brackets };
            if (Regex.IsMatch(owner, @"^Me(?:\.Controls)?$", RegexOptions.IgnoreCase)) return Make(NameKind.FormControls, Me);
            if (Regex.IsMatch(owner, @"^Forms$", RegexOptions.IgnoreCase)) return Make(NameKind.Forms);
            if (Regex.IsMatch(owner, @"^Reports$", RegexOptions.IgnoreCase)) return Make(NameKind.Reports);
            var opened = Regex.Match(owner, @"^(Forms|Reports)!(" + NamePattern + @")(?:\.Controls)?$", RegexOptions.IgnoreCase);
            if (opened.Success)
            {
                return Make(char.ToUpperInvariant(owner[0]) == 'F' ? NameKind.FormControls : NameKind.ReportControls, Clean(opened.Groups[2].Value));
            }
            if (Regex.IsMatch(owner, @"^Me\.Recordset(?:Clone)?(?:\.Fields)?$", RegexOptions.IgnoreCase)) return Make(NameKind.Fields, Me);
            var recordset = Regex.Match(owner, @"^(\w+)(?:\.Fields)?$", RegexOptions.IgnoreCase);
            var source = recordset.Success ? RecordsetSource(lines, line, recordset.Groups[1].Value) : null;
            return source == null ? null : Make(NameKind.Fields, source);
        }

        private static string EnclosingWith(IReadOnlyList<string> lines, int line)
        {
            var depth = 0;
            for (var i = line; i >= 0; i--)
            {
                var text = VbaCode.StripComment(lines[i]).Trim();
                if (Regex.IsMatch(text, @"^End\s+(?:Sub|Function|Property)\b", RegexOptions.IgnoreCase)) return null;
                if (Regex.IsMatch(text, @"^End\s+With\b", RegexOptions.IgnoreCase)) depth++;
                var with = Regex.Match(text, @"^With\s+(.+)$", RegexOptions.IgnoreCase);
                if (with.Success && depth-- == 0) return with.Groups[1].Value.Trim();
            }
            return null;
        }

        /// <summary>The table, query or SQL a recordset variable was last opened on before the line; null if unknown.</summary>
        private static string RecordsetSource(IReadOnlyList<string> lines, int line, string variable)
        {
            var procedure = VbaCode.ProcedureAt(lines, line);
            var first = procedure?.First ?? 0;
            for (var i = line; i >= first; i--)
            {
                var text = VbaCode.StripComment(lines[i]);
                var match = Regex.Match(text, @"\bSet\s+" + Regex.Escape(variable) + @"\s*=\s*(.+)$", RegexOptions.IgnoreCase);
                if (!match.Success) match = Regex.Match(text, @"\b" + Regex.Escape(variable) + @"(\.Open\b.+)$", RegexOptions.IgnoreCase);
                if (!match.Success) continue;
                for (var next = i; next < line && VbaCode.IsContinued(lines[next]);)
                {
                    text += lines[++next];
                }
                var value = match.Groups[1].Value;
                if (Regex.IsMatch(value, @"^Me\.Recordset(?:Clone)?\b", RegexOptions.IgnoreCase)) return Me;
                var argument = Regex.Match(text, @"\b(?:OpenRecordset|Open)\b\s*\(?\s*(""(?:[^""]|"""")*""|\w+)", RegexOptions.IgnoreCase);
                if (!argument.Success) continue; // Set rs = New ADODB.Recordset: the source comes with rs.Open
                var source = argument.Groups[1].Value;
                if (source[0] == '"')
                {
                    return SqlVba.FromVba("x = " + text.Substring(text.IndexOf('"')));
                }
                return StringValue(lines, first, i, source);
            }
            return null;
        }

        /// <summary>The text last assigned to a string variable, including what was appended to it.</summary>
        private static string StringValue(IReadOnlyList<string> lines, int first, int line, string variable)
        {
            var assignment = new Regex(@"^\s*" + Regex.Escape(variable) + @"\s*=\s*(?<append>" + Regex.Escape(variable) + @"\s*&)?", RegexOptions.IgnoreCase);
            for (var i = line; i >= first; i--)
            {
                var match = assignment.Match(lines[i]);
                if (match.Success && !match.Groups["append"].Success)
                {
                    var code = Enumerable.Range(i, line - i + 1).Where(n => assignment.IsMatch(lines[n]) || n > i && IsPartOf(lines, n, assignment)).Select(n => lines[n]);
                    var text = SqlVba.FromVba(string.Join("\r\n", code));
                    return text.Length == 0 ? null : text;
                }
            }
            return null;
        }

        private static bool IsPartOf(IReadOnlyList<string> lines, int line, Regex assignment)
        {
            while (line > 0 && VbaCode.IsContinued(lines[line - 1])) line--;
            return assignment.IsMatch(lines[line]);
        }

        private static NameRequest InString(IReadOnlyList<string> lines, int line, string before, string text, string right)
        {
            var simple = Regex.Match(text, @"^\[?[\w ]*$").Success;
            NameRequest Make(NameKind kind, string fragment, bool brackets, params string[] sources) =>
                new NameRequest { Kind = kind, Fragment = fragment, Brackets = brackets, Sources = sources };

            var domain = Regex.Match(before, @"\bD(?:Lookup|Count|Sum|Avg|Min|Max|First|Last|StDevP?|VarP?)\s*\((?<args>(?:[^()]|\([^()]*\))*)$", RegexOptions.IgnoreCase);
            if (domain.Success)
            {
                var arguments = Headers.SplitParameters(domain.Groups["args"].Value + "#").ToList();
                var index = arguments.Count - 1;
                if (index == 1 && simple) return Make(NameKind.Tables, text, true);
                var fragment = Regex.Match(text, @"(?:\[[^\]]*|\w*)$").Value;
                var table = index >= 2 ? arguments[1].Trim('"') : Regex.Match(right, "^[^\"]*\"\\s*,\\s*\"([^\"]+)\"").Groups[1].Value;
                if (index != 1 && table.Length > 0 && !InSqlLiteral(text)) return Make(NameKind.Fields, fragment, true, Clean(table));
                return null;
            }
            if (simple)
            {
                var call = Regex.Match(before, @"\b(OpenForm|OpenReport|OpenTable|OpenQuery|RunMacro|TableDefs|QueryDefs)\b\s*\(?\s*$", RegexOptions.IgnoreCase);
                if (call.Success)
                {
                    switch (call.Groups[1].Value.ToUpperInvariant())
                    {
                        case "OPENFORM": return Make(NameKind.Forms, text, false);
                        case "OPENREPORT": return Make(NameKind.Reports, text, false);
                        case "RUNMACRO": return Make(NameKind.Macros, text, false);
                        case "OPENQUERY":
                        case "QUERYDEFS": return Make(NameKind.QueryObjects, text, false);
                        default: return Make(NameKind.TableObjects, text, false);
                    }
                }
                var close = Regex.Match(before, @"\bac(Form|Report|Table|Query|Macro)\s*,\s*$", RegexOptions.IgnoreCase);
                if (close.Success)
                {
                    var kinds = new Dictionary<string, NameKind>(StringComparer.OrdinalIgnoreCase)
                    {
                        ["Form"] = NameKind.Forms, ["Report"] = NameKind.Reports, ["Table"] = NameKind.TableObjects, ["Query"] = NameKind.QueryObjects, ["Macro"] = NameKind.Macros
                    };
                    return Make(kinds[close.Groups[1].Value], text, false);
                }
                var item = Regex.Match(before, @"(?:^|[^\w.!])(?<owner>(?:\w+[.!])*\w+)\s*\(\s*$");
                if (item.Success)
                {
                    var member = Member(lines, line, item.Groups["owner"].Value, text, false);
                    if (member != null) return member;
                }
                if (Regex.IsMatch(before, @"\b(?:OpenRecordset\s*\(?|(?:RecordSource|RowSource)\s*=)\s*$", RegexOptions.IgnoreCase)) return Make(NameKind.Tables, text, false);
            }
            return Sql(before, text, right);
        }

        private static bool InSqlLiteral(string text) => text.Count(c => c == '\'') % 2 == 1;

        private static NameRequest Sql(string before, string text, string right)
        {
            // The whole SQL of the statement: its literals before the caret, and those after it.
            var left = string.Concat(Regex.Matches(before, "\"((?:[^\"]|\"\")*)\"").Cast<Match>().Select(m => m.Groups[1].Value + " ")) + text;
            if (InSqlLiteral(left))
            {
                return null;
            }
            var rest = Regex.Match(right, "^[^\"]*").Value + " " + string.Concat(Regex.Matches(right.Substring(Regex.Match(right, "^[^\"]*\"?").Length), "\"((?:[^\"]|\"\")*)\"").Cast<Match>().Select(m => m.Groups[1].Value + " "));
            var fragment = Regex.Match(text, @"(?:\[[^\]]*|\w*)$").Value;
            var head = left.Substring(0, left.Length - fragment.Length);
            if (!Regex.IsMatch(left, @"\b(?:SELECT|UPDATE|DELETE|INSERT|TRANSFORM|FROM|WHERE|ORDER\s+BY|JOIN|HAVING)\s", RegexOptions.IgnoreCase))
            {
                return null;
            }
            NameRequest Make(NameKind kind, IReadOnlyList<string> sources) => new NameRequest { Kind = kind, Fragment = fragment, Brackets = true, Sources = sources };

            if (Regex.IsMatch(head, @"\b(?:FROM|JOIN|INTO|UPDATE)\s+\(*\s*(?:(?:" + NamePattern + @")(?:\s+(?:AS\s+)?\w+)?\s*,\s*)*$", RegexOptions.IgnoreCase))
            {
                return Make(NameKind.Tables, new string[0]);
            }
            var tables = SqlSources(left.Substring(0, left.Length - fragment.Length) + " " + rest);
            var qualifier = Regex.Match(head, @"(" + NamePattern + @")\s*[.!]$");
            if (qualifier.Success)
            {
                var alias = Clean(qualifier.Groups[1].Value);
                return Make(NameKind.Fields, new[] { tables.TryGetValue(alias, out var table) ? table : alias });
            }
            return tables.Count > 0 && Regex.IsMatch(head, @"(?:\b(?:SELECT|DISTINCT|WHERE|AND|OR|NOT|ON|SET|BY|HAVING)\s+|[,(=<>]\s*)$", RegexOptions.IgnoreCase)
                ? Make(NameKind.Fields, tables.Values.Distinct(StringComparer.OrdinalIgnoreCase).ToList())
                : null;
        }

        /// <summary>Tables and queries of an SQL text by alias.</summary>
        public static IReadOnlyDictionary<string, string> SqlSources(string sql)
        {
            var result = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
            const string reserved = @"(?!(?:INNER|LEFT|RIGHT|JOIN|ON|WHERE|ORDER|GROUP|HAVING|SET|VALUES|SELECT|UNION|IN)\b)";
            const string item = @"(?<name>\[[^\]]+\]|" + reserved + @"[A-Za-z_]\w*)(?:\s+(?:AS\s+)?(?<alias>\[[^\]]+\]|" + reserved + @"[A-Za-z_]\w*))?";
            foreach (Match clause in Regex.Matches(sql, @"\b(?:FROM|JOIN|INTO|UPDATE)\s+\(*\s*" + item + @"(?:\s*,\s*" + item + ")*", RegexOptions.IgnoreCase))
            {
                foreach (Match part in Regex.Matches(Regex.Replace(clause.Value, @"^\w+\s+\(*\s*", string.Empty), item, RegexOptions.IgnoreCase))
                {
                    var name = Clean(part.Groups["name"].Value);
                    result[part.Groups["alias"].Success ? Clean(part.Groups["alias"].Value) : name] = name;
                }
            }
            return result;
        }
    }
}
