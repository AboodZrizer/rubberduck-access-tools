using System;
using System.Collections.Generic;
using System.Linq;
using System.Text.RegularExpressions;

namespace Rubberduck.CodeTools
{
    /// <summary>One procedure of a module; lines are 0-based indexes into the module's lines.</summary>
    public sealed class VbaProcedure
    {
        public string Name { get; set; }
        /// <summary>Sub, Function or Property (what follows Exit and End).</summary>
        public string Kind { get; set; }
        public int First { get; set; }
        /// <summary>First line after the (possibly continued) declaration.</summary>
        public int BodyStart { get; set; }
        /// <summary>The End Sub/Function/Property line.</summary>
        public int Last { get; set; }
        public string Declaration { get; set; }

        public string Parameters
        {
            get
            {
                var open = Declaration.IndexOf('(');
                var close = Declaration.LastIndexOf(')');
                var depth = 0;
                for (var i = open; i >= 0 && i < Declaration.Length; i++)
                {
                    if (Declaration[i] == '(') depth++;
                    if (Declaration[i] == ')' && --depth == 0) { close = i; break; }
                }
                return open < 0 || close < open ? string.Empty : Declaration.Substring(open + 1, close - open - 1).Trim();
            }
        }

        public string ReturnType
        {
            get
            {
                var match = Regex.Match(Declaration, @"\)\s*As\s+([\w.]+(?:\(\))?)\s*$", RegexOptions.IgnoreCase);
                return match.Success ? match.Groups[1].Value : Kind == "Function" ? "Variant" : string.Empty;
            }
        }
    }

    /// <summary>Line-based reading of VBA code, independent of the parser (works on code that does not parse).</summary>
    public static class VbaCode
    {
        private static readonly Regex Header = new Regex(
            @"^\s*(?:(?:Public|Private|Friend)\s+)?(?:Static\s+)?(Sub|Function|Property\s+(?:Get|Let|Set))\s+([^\W\d]\w*)", RegexOptions.IgnoreCase | RegexOptions.Compiled);
        private static readonly Regex End = new Regex(@"^\s*(?:\d+\s+)?End\s+(Sub|Function|Property)\b", RegexOptions.IgnoreCase | RegexOptions.Compiled);

        public static string[] Split(string code) => (code ?? string.Empty).Replace("\r\n", "\n").Replace('\r', '\n').Split('\n');

        public static string Join(IEnumerable<string> lines) => string.Join("\r\n", lines);

        public static bool IsContinued(string line) => Regex.IsMatch(line, @"\s_\s*$") && !StripComment(line).Equals(string.Empty);

        /// <summary>The line without its comment; string literals are respected.</summary>
        public static string StripComment(string line)
        {
            var inString = false;
            for (var i = 0; i < line.Length; i++)
            {
                if (line[i] == '"') inString = !inString;
                else if (line[i] == '\'' && !inString) return line.Substring(0, i).TrimEnd();
            }
            return Regex.IsMatch(line, @"^\s*(?:\d+\s+)?Rem\b", RegexOptions.IgnoreCase) ? string.Empty : line.TrimEnd();
        }

        public static IReadOnlyList<VbaProcedure> Procedures(IReadOnlyList<string> lines)
        {
            var result = new List<VbaProcedure>();
            for (var i = 0; i < lines.Count; i++)
            {
                var match = Header.Match(lines[i]);
                if (!match.Success)
                {
                    continue;
                }
                var first = i;
                var declaration = lines[i];
                while (IsContinued(lines[i]) && i + 1 < lines.Count)
                {
                    declaration = Regex.Replace(declaration, @"_\s*$", string.Empty) + lines[++i].Trim();
                }
                var body = i + 1;
                while (i < lines.Count && !End.IsMatch(lines[i]))
                {
                    i++;
                }
                if (i >= lines.Count)
                {
                    break; // incomplete
                }
                result.Add(new VbaProcedure
                {
                    Name = match.Groups[2].Value,
                    Kind = match.Groups[1].Value.StartsWith("P", StringComparison.OrdinalIgnoreCase) ? "Property"
                        : match.Groups[1].Value.StartsWith("F", StringComparison.OrdinalIgnoreCase) ? "Function" : "Sub",
                    First = first, BodyStart = body, Last = i, Declaration = StripComment(declaration).Trim()
                });
            }
            return result;
        }

        public static VbaProcedure ProcedureAt(IReadOnlyList<string> lines, int line) =>
            Procedures(lines).FirstOrDefault(procedure => procedure.First <= line && line <= procedure.Last);

        public static string Fill(string template, IReadOnlyDictionary<string, string> values) =>
            Regex.Replace(template, @"\$\{(\w+)(?::([^}]*))?\}", match => values.TryGetValue(match.Groups[1].Value, out var value) ? value : match.Groups[2].Success ? match.Groups[2].Value : match.Value);
    }

    /// <summary>Adds and removes line numbers, which <c>Erl</c> reports in error handlers.</summary>
    public static class LineNumbering
    {
        private static readonly Regex Number = new Regex(@"^(\d+):?(\s+|$)", RegexOptions.Compiled);
        private static readonly Regex NotNumbered = new Regex(
            @"^\s*(?:$|#|Dim\b|Static\b|Const\b|Case\b|Else\b|ElseIf\b|[A-Za-z_]\w*:(?!=)|Rem\b|')", RegexOptions.IgnoreCase | RegexOptions.Compiled);

        public static string[] Add(IReadOnlyList<string> lines, VbaProcedure procedure, int step = 10)
        {
            var result = Remove(lines, procedure);
            var number = step + result.Skip(procedure.BodyStart).Take(procedure.Last - procedure.BodyStart)
                             .Select(line => Number.Match(line)).Where(m => m.Success).Select(m => int.Parse(m.Groups[1].Value)).DefaultIfEmpty(0).Max();
            for (var i = procedure.BodyStart; i < procedure.Last; i++)
            {
                var line = result[i];
                if (NotNumbered.IsMatch(line) || Number.IsMatch(line) || VbaCode.IsContinued(result[i - 1]))
                {
                    continue;
                }
                var text = line.TrimStart();
                var indent = line.Length - text.Length;
                result[i] = number.ToString().PadRight(Math.Max(indent, number.ToString().Length + 1)) + text;
                number += step;
            }
            return result;
        }

        /// <summary>Removes line numbers, except those a GoTo, GoSub or Resume refers to.</summary>
        public static string[] Remove(IReadOnlyList<string> lines, VbaProcedure procedure)
        {
            var result = lines.ToArray();
            var targets = new HashSet<string>(Enumerable.Range(procedure.First, procedure.Last - procedure.First + 1)
                .SelectMany(i => Regex.Matches(VbaCode.StripComment(result[i]), @"\b(?:GoTo|GoSub|Resume)\s+([\d\s,]+)", RegexOptions.IgnoreCase).Cast<Match>())
                .SelectMany(match => match.Groups[1].Value.Split(',')).Select(target => target.Trim()).Where(target => target.Length > 0 && target != "0"));
            for (var i = procedure.BodyStart; i <= procedure.Last; i++)
            {
                var match = Number.Match(result[i]);
                if (match.Success && !targets.Contains(match.Groups[1].Value) && !VbaCode.IsContinued(result[i - 1]))
                {
                    result[i] = new string(' ', match.Length) + result[i].Substring(match.Length);
                    if (string.IsNullOrWhiteSpace(result[i])) result[i] = string.Empty;
                }
            }
            return result;
        }
    }

    /// <summary>Inserts and removes an error handler made from a template.</summary>
    public static class ErrorHandlers
    {
        public const string DefaultTemplate =
            "    On Error GoTo ErrHandler\r\n" +
            "${body}\r\n" +
            "CleanExit:\r\n" +
            "    Exit ${kind}\r\n" +
            "\r\n" +
            "ErrHandler:\r\n" +
            "    MsgBox \"Error \" & Err.Number & \" in ${module}.${procedure}\" & IIf(Erl = 0, \"\", \", line \" & Erl) & \":\" & vbCrLf & Err.Description, vbExclamation\r\n" +
            "    Resume CleanExit";

        public static bool HasHandler(IReadOnlyList<string> lines, VbaProcedure procedure) =>
            Enumerable.Range(procedure.BodyStart, procedure.Last - procedure.BodyStart)
                .Any(i => Regex.IsMatch(VbaCode.StripComment(lines[i]), @"\bOn\s+Error\s+GoTo\s+(?!0\b|-1\b)\w+", RegexOptions.IgnoreCase));

        private static (string[] Before, string[] After) Parts(string template, VbaProcedure procedure, string module, string project)
        {
            var values = TemplateWords.Values(procedure, module, project, Environment.UserName, DateTime.Now);
            // Removing a handler has to find the same text later.
            foreach (var changing in new[] { "date", "time", "year", "parameters", "returns" })
            {
                values.Remove(changing);
            }
            var lines = VbaCode.Split(VbaCode.Fill(template, values));
            var body = Array.FindIndex(lines, line => line.Trim() == "${body}");
            return body < 0 ? (new string[0], lines) : (lines.Take(body).ToArray(), lines.Skip(body + 1).ToArray());
        }

        /// <summary>The module's lines with the handler, or the same lines if the procedure already has one.</summary>
        public static IReadOnlyList<string> Insert(IReadOnlyList<string> lines, VbaProcedure procedure, string module, string template = DefaultTemplate, string project = null)
        {
            if (HasHandler(lines, procedure))
            {
                return lines;
            }
            var (before, after) = Parts(template, procedure, module, project);
            return lines.Take(procedure.BodyStart).Concat(before)
                .Concat(lines.Skip(procedure.BodyStart).Take(procedure.Last - procedure.BodyStart))
                .Concat(after).Concat(lines.Skip(procedure.Last)).ToList();
        }

        /// <summary>Removes a handler that is exactly what the template produces; anything edited is left alone.</summary>
        public static IReadOnlyList<string> Remove(IReadOnlyList<string> lines, VbaProcedure procedure, string module, string template = DefaultTemplate, string project = null)
        {
            var (before, after) = Parts(template, procedure, module, project);
            bool Matches(int at, string[] part) => at >= procedure.BodyStart && at + part.Length <= procedure.Last
                && part.Select((line, i) => Regex.Replace(lines[at + i], @"^\d+:?\s", string.Empty).Trim() == line.Trim()).All(same => same);
            var end = procedure.Last - after.Length;
            if (!Matches(procedure.BodyStart, before) || !Matches(end, after) || end < procedure.BodyStart + before.Length)
            {
                return lines;
            }
            return lines.Take(procedure.BodyStart)
                .Concat(lines.Skip(procedure.BodyStart + before.Length).Take(end - procedure.BodyStart - before.Length))
                .Concat(lines.Skip(procedure.Last)).ToList();
        }
    }

    public static class Headers
    {
        public const string DefaultTemplate =
            "'---------------------------------------------------------------------------------------\r\n" +
            "' Procedure : ${procedure}\r\n" +
            "' Author    : ${user}\r\n" +
            "' Date      : ${date}\r\n" +
            "' Purpose   : \r\n" +
            "${parameters}" +
            "${returns}" +
            "'---------------------------------------------------------------------------------------";

        public static string For(VbaProcedure procedure, string module, string user, DateTime date, string template = DefaultTemplate, string project = null) =>
            VbaCode.Fill(TemplateWords.FillTime(template, date), TemplateWords.Values(procedure, module, project, user, date));

        public static IEnumerable<string> SplitParameters(string parameters)
        {
            int depth = 0, start = 0;
            var inString = false;
            for (var i = 0; i < parameters.Length; i++)
            {
                if (parameters[i] == '"') inString = !inString;
                if (inString) continue;
                if (parameters[i] == '(') depth++;
                if (parameters[i] == ')') depth--;
                if (parameters[i] == ',' && depth == 0)
                {
                    yield return parameters.Substring(start, i - start).Trim();
                    start = i + 1;
                }
            }
            if (parameters.Trim().Length > 0)
            {
                yield return parameters.Substring(start).Trim();
            }
        }
    }

    /// <summary>A snippet text: <c>${name}</c> or <c>${name:default}</c> are parameters, <c>$CURSOR$</c> is where the caret goes.</summary>
    public static class Snippets
    {
        public const string Cursor = "$CURSOR$";
        private static readonly Regex ShortcutLine = new Regex(@"\A\s*\$SHORTCUT:(\w+)\$[ \t]*(?:\r\n|\r|\n|\z)", RegexOptions.IgnoreCase);

        /// <summary>The word that expands the snippet with Tab, or null.</summary>
        public static string Shortcut(string snippet) => ShortcutLine.Match(snippet) is Match match && match.Success ? match.Groups[1].Value : null;

        /// <summary>The snippet without its shortcut line.</summary>
        public static string Body(string snippet) => ShortcutLine.Replace(snippet, string.Empty);

        /// <summary>Always there; a file with the same shortcut takes precedence.</summary>
        public static readonly IReadOnlyDictionary<string, string> Standard = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase)
        {
            ["rsloop"] = "Dim rs As DAO.Recordset\r\nSet rs = CurrentDb.OpenRecordset(\"${table:TableName}\", dbOpenSnapshot)\r\nDo Until rs.EOF\r\n    $CURSOR$\r\n    rs.MoveNext\r\nLoop\r\nrs.Close",
            ["fori"] = "For ${i:i} = ${first:1} To ${last:10}\r\n    $CURSOR$\r\nNext ${i}",
            ["fore"] = "For Each ${item:item} In ${items:items}\r\n    $CURSOR$\r\nNext ${item}",
            ["ife"] = "If ${condition:condition} Then\r\n    $CURSOR$\r\nElse\r\n\r\nEnd If",
            ["sel"] = "Select Case ${value:value}\r\n    Case ${case:1}\r\n        $CURSOR$\r\n    Case Else\r\n\r\nEnd Select",
            ["msgq"] = "If MsgBox(\"${question:Continue?}\", vbQuestion + vbYesNo) = vbYes Then\r\n    $CURSOR$\r\nEnd If",
            ["exec"] = "Dim db As DAO.Database\r\nSet db = CurrentDb\r\ndb.Execute \"${sql:SQL}\", dbFailOnError",
            ["dlk"] = "${variable:result} = Nz(DLookup(\"${field:FieldName}\", \"${table:TableName}\", \"${where:ID = 1}\"), 0)"
        };

        private static readonly string[] BuiltIn = { "module", "procedure", "project", "user", "date", "time", "year" };

        public static IReadOnlyList<(string Name, string Default)> Parameters(string snippet) =>
            Regex.Matches(snippet, @"\$\{(\w+)(?::([^}]*))?\}").Cast<Match>()
                .Where(match => !BuiltIn.Contains(match.Groups[1].Value))
                .GroupBy(match => match.Groups[1].Value)
                .Select(group => (group.Key, group.Select(match => match.Groups[2].Value).FirstOrDefault(value => value.Length > 0) ?? string.Empty))
                .ToList();

        /// <summary>The text to insert, indented like the target line, and the caret position in it (0-based; line -1: none).</summary>
        public static (string[] Lines, int Line, int Column) Expand(string snippet, IReadOnlyDictionary<string, string> values, string indent)
        {
            var lines = VbaCode.Split(VbaCode.Fill(Body(snippet), values)).Select(line => line.Length == 0 ? line : indent + line).ToArray();
            for (var i = 0; i < lines.Length; i++)
            {
                var at = lines[i].IndexOf(Cursor, StringComparison.Ordinal);
                if (at >= 0)
                {
                    lines[i] = lines[i].Replace(Cursor, string.Empty);
                    return (lines, i, at);
                }
            }
            return (lines, -1, 0);
        }
    }

    /// <summary>Scores how well a symbol name matches what the user typed; 0: no match.</summary>
    public static class FuzzyMatch
    {
        public static int Score(string pattern, string text)
        {
            if (string.IsNullOrEmpty(pattern)) return 1;
            if (string.IsNullOrEmpty(text)) return 0;
            if (string.Equals(pattern, text, StringComparison.OrdinalIgnoreCase)) return 1000;
            var index = text.IndexOf(pattern, StringComparison.OrdinalIgnoreCase);
            if (index >= 0) return (index == 0 ? 800 : IsWordStart(text, index) ? 700 : 600) - Math.Min(99, text.Length - pattern.Length);
            // Letters in order; word starts (CamelCase, after _ or .) and neighbours count more.
            int score = 0, t = 0, last = -2;
            foreach (var c in pattern)
            {
                var found = -1;
                for (var i = t; i < text.Length; i++)
                {
                    if (char.ToUpperInvariant(text[i]) != char.ToUpperInvariant(c)) continue;
                    if (found < 0) found = i;
                    if (IsWordStart(text, i)) { found = i; break; }
                    if (i == last + 1) break;
                }
                if (found < 0) return 0;
                score += IsWordStart(text, found) ? 30 : found == last + 1 ? 20 : 5;
                last = found;
                t = found + 1;
            }
            return Math.Max(1, Math.Min(500, score * 2) - Math.Min(99, text.Length - pattern.Length));
        }

        private static bool IsWordStart(string text, int i) =>
            i == 0 || text[i - 1] == '_' || text[i - 1] == '.' || char.IsUpper(text[i]) && !char.IsUpper(text[i - 1]);
    }

    /// <summary>Back/forward history of visited places.</summary>
    public sealed class NavigationHistory<T>
    {
        private readonly List<T> _items = new List<T>();
        private readonly Func<T, T, bool> _near;
        private int _current = -1;

        public NavigationHistory(Func<T, T, bool> near)
        {
            _near = near;
        }

        public int Capacity { get; set; } = 100;
        public bool CanGoBack => _current > 0;
        public bool CanGoForward => _current < _items.Count - 1;

        /// <summary>Records a visited place; a place near the current one only updates it.</summary>
        public void Visit(T place)
        {
            if (_current >= 0 && _near(_items[_current], place))
            {
                _items[_current] = place;
                return;
            }
            _items.RemoveRange(_current + 1, _items.Count - _current - 1);
            _items.Add(place);
            if (_items.Count > Capacity) _items.RemoveAt(0);
            _current = _items.Count - 1;
        }

        public T Back() => _items[--_current];
        public T Forward() => _items[++_current];
    }

    /// <summary>Cycles in a dependency graph (strongly connected components with more than one member).</summary>
    public static class Cycles
    {
        public static IReadOnlyList<IReadOnlyList<T>> Find<T>(IReadOnlyDictionary<T, IReadOnlyCollection<T>> edges)
        {
            var index = new Dictionary<T, int>();
            var low = new Dictionary<T, int>();
            var stack = new Stack<T>();
            var onStack = new HashSet<T>();
            var result = new List<IReadOnlyList<T>>();

            void Visit(T node)
            {
                index[node] = low[node] = index.Count;
                stack.Push(node);
                onStack.Add(node);
                foreach (var next in edges.TryGetValue(node, out var targets) ? targets : new T[0])
                {
                    if (!index.ContainsKey(next))
                    {
                        Visit(next);
                        low[node] = Math.Min(low[node], low[next]);
                    }
                    else if (onStack.Contains(next))
                    {
                        low[node] = Math.Min(low[node], index[next]);
                    }
                }
                if (low[node] != index[node]) return;
                var component = new List<T>();
                T member;
                do
                {
                    member = stack.Pop();
                    onStack.Remove(member);
                    component.Add(member);
                } while (!EqualityComparer<T>.Default.Equals(member, node));
                if (component.Count > 1) result.Add(component);
            }

            foreach (var node in edges.Keys.Where(node => !index.ContainsKey(node)).ToList())
            {
                if (!index.ContainsKey(node)) Visit(node);
            }
            return result;
        }
    }
}
