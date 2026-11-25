using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Text.RegularExpressions;

namespace Rubberduck.CodeTools
{
    /// <summary>Makes Declare statements work in 64-bit Office: PtrSafe, and LongPtr for handles and pointers.</summary>
    public static class ApiDeclarations
    {
        private const string Handle = @"^(?:(?:hwnd|hdc|hinst|hmod|hmenu|hkey|hicon|hcursor|hbitmap|hbrush|hrgn|hhook|hprocess|hthread|hfile|hmem|hobject|hhandle|hglobal|hfont|hpen|hdevice|himage|hparent|lpfn)\w*|wParam|lParam|dwExtraInfo|lpPrevWndFunc|\w+Ptr|phk\w*)$";
        private static readonly HashSet<string> PointerFunctions = new HashSet<string>((
            "FindWindow FindWindowEx GetDC GetWindowDC GetForegroundWindow GetActiveWindow GetDesktopWindow GetParent SetParent GetWindow GetTopWindow GetAncestor WindowFromPoint GetFocus SetFocus SetActiveWindow SetCapture GetCapture " +
            "SetWindowsHookEx CallNextHookEx SendMessage DefWindowProc CallWindowProc DialogBoxParam LoadLibrary LoadLibraryEx GetModuleHandle GetProcAddress OpenProcess OpenThread GetCurrentProcess GetCurrentThread CreateFile CreateMutex CreateEvent " +
            "CreateFileMapping MapViewOfFile FindFirstFile GlobalAlloc GlobalLock GlobalFree GlobalReAlloc GlobalHandle LocalAlloc LocalLock LocalFree HeapAlloc GetProcessHeap VirtualAlloc CreateCompatibleDC CreateCompatibleBitmap CreateDC " +
            "SelectObject GetStockObject CreateFont CreateFontIndirect CreateSolidBrush CreatePen CreateBitmap CreateRoundRectRgn CreateRectRgn CreateEllipticRgn ShellExecute LoadImage LoadIcon LoadCursor LoadBitmap CopyImage CreateWindowEx " +
            "GetClipboardData SetClipboardData SetTimer GetSystemMenu GetMenu GetSubMenu CreatePopupMenu CreateMenu MonitorFromWindow MonitorFromPoint ExtractIcon SetCursor GetProp SHBrowseForFolder SHGetFileInfo").Split(' '), StringComparer.OrdinalIgnoreCase);

        public static string[] Fix(IReadOnlyList<string> lines, List<string> notes)
        {
            var result = lines.ToArray();
            // Branches of #If that 64-bit Office does not compile stay as they are.
            var old = new Stack<bool>();
            var conditions = new Stack<bool>();
            for (var i = 0; i < lines.Count; i++)
            {
                var code = VbaCode.StripComment(lines[i]);
                var conditional = Regex.Match(code, @"^\s*#\s*(If|ElseIf|Else|End\s*If)\b(.*)$", RegexOptions.IgnoreCase);
                if (conditional.Success)
                {
                    var word = Regex.Replace(conditional.Groups[1].Value, @"\s", "").ToLowerInvariant();
                    var about7 = Regex.IsMatch(conditional.Groups[2].Value, @"\b(?:VBA7|Win64)\b", RegexOptions.IgnoreCase);
                    var not = Regex.IsMatch(conditional.Groups[2].Value, @"\bNot\b|=\s*(?:0|False)\b", RegexOptions.IgnoreCase);
                    if (word == "if") { old.Push(about7 && not); conditions.Push(about7 && !not); }
                    else if (word == "else" && old.Count > 0) { old.Pop(); old.Push(conditions.Peek()); }
                    else if (word == "endif" && old.Count > 0) { old.Pop(); conditions.Pop(); }
                    continue;
                }
                var declare = Regex.Match(code, @"^\s*(?:(?:Public|Private)\s+)?Declare\s+(?!PtrSafe\b)(Function|Sub)\s+(\w+)", RegexOptions.IgnoreCase);
                if (!declare.Success || old.Contains(true))
                {
                    continue;
                }
                var last = i;
                while (VbaCode.IsContinued(lines[last]) && last + 1 < lines.Count) last++;
                var name = declare.Groups[2].Value;
                var whole = string.Join(" ", lines.Skip(i).Take(last - i + 1));
                var alias = Regex.Match(whole, "\\bAlias\\s+\"(\\w+?)[AW]?\"", RegexOptions.IgnoreCase);
                var real = alias.Success ? alias.Groups[1].Value : Regex.Replace(name, "[AW]$", "");
                if (Regex.IsMatch(real, "^[GS]etWindowLong$", RegexOptions.IgnoreCase)) notes.Add($"Line {i + 1}: 64-bit Office needs {real}Ptr{(real.StartsWith("G") ? "" : " (with a LongPtr value)")} instead of {real}.");
                result[i] = Regex.Replace(result[i], @"\bDeclare\s+", m => "Declare PtrSafe ", RegexOptions.IgnoreCase);
                for (var l = i; l <= last; l++)
                {
                    result[l] = Regex.Replace(result[l], @"\b((?:ByVal|ByRef)\s+)?(\w+)(\s*(?:\(\s*\))?\s+As\s+)Long\b(?!Ptr)", m =>
                    {
                        var parameter = m.Groups[2].Value;
                        var byVal = m.Groups[1].Value.StartsWith("ByVal", StringComparison.OrdinalIgnoreCase);
                        var pointer = Regex.IsMatch(parameter, Handle, RegexOptions.IgnoreCase) || Regex.IsMatch(parameter, "^h[A-Z]") || byVal && Regex.IsMatch(parameter, "^(?:lp|p)[A-Z]");
                        return pointer ? m.Groups[1].Value + parameter + m.Groups[3].Value + "LongPtr" : m.Value;
                    }, RegexOptions.IgnoreCase);
                }
                if (PointerFunctions.Contains(real) || PointerFunctions.Contains(name))
                {
                    result[last] = Regex.Replace(result[last], @"(\)\s*As\s+)Long\b(?!Ptr)", "$1LongPtr", RegexOptions.IgnoreCase);
                }
                if (string.Join(" ", result.Skip(i).Take(last - i + 1)).Contains("LongPtr")) notes.Add($"Line {i + 1}: variables passed to {name}, or that receive its result, have to be LongPtr where it now is.");
                i = last;
            }
            return result;
        }
    }

    /// <summary>Early bound automation objects to late bound ones, so that no reference is needed.</summary>
    public static class LateBinding
    {
        private static readonly Dictionary<string, string[]> Libraries = new Dictionary<string, string[]>(StringComparer.OrdinalIgnoreCase)
        {
            ["Scripting"] = new[] { "Dictionary", "FileSystemObject" }, ["Excel"] = new[] { "Application" }, ["Word"] = new[] { "Application" }, ["Outlook"] = new[] { "Application" }, ["PowerPoint"] = new[] { "Application" },
            ["ADODB"] = new[] { "Connection", "Recordset", "Command", "Stream" }, ["MSXML2"] = new[] { "DOMDocument60", "XMLHTTP60", "ServerXMLHTTP60" }, ["VBScript_RegExp_55"] = new[] { "RegExp" }, ["Shell32"] = new[] { "Shell" }, ["WScript"] = new[] { "Shell" }
        };

        private static string ProgId(string library, string type)
        {
            if (library.Equals("VBScript_RegExp_55", StringComparison.OrdinalIgnoreCase)) return "VBScript.RegExp";
            if (library.Equals("Shell32", StringComparison.OrdinalIgnoreCase)) return "Shell.Application";
            return library + "." + Regex.Replace(type, "60$", ".6.0");
        }

        public static string[] Convert(IReadOnlyList<string> lines, List<string> notes)
        {
            // Without the library only names that are hardly anything else.
            string Library(string library, string type) => library.Length > 0 ? library.TrimEnd('.')
                : type.Equals("FileSystemObject", StringComparison.OrdinalIgnoreCase) || type.Equals("Dictionary", StringComparison.OrdinalIgnoreCase) ? "Scripting" : type.Equals("RegExp", StringComparison.OrdinalIgnoreCase) ? "VBScript_RegExp_55" : string.Empty;
            return lines.Select((line, i) =>
            {
                var code = VbaCode.StripComment(line);
                var comment = line.Substring(code.Length);
                var parts = Regex.Split(code, "(\"(?:[^\"]|\"\")*\")");
                for (var p = 0; p < parts.Length; p += 2)
                {
                    parts[p] = Regex.Replace(parts[p], @"\bAs\s+(New\s+)?((?:\w+\.)?)(\w+)\b", m =>
                    {
                        var library = Library(m.Groups[2].Value, m.Groups[3].Value);
                        if (!Libraries.TryGetValue(library, out var types)) return m.Value;
                        if (!m.Groups[1].Success || m.Groups[1].Length == 0) return "As Object";
                        notes.Add($"Line {i + 1}: 'As New' is not possible late bound; split it into Dim and Set.");
                        return m.Value;
                    }, RegexOptions.IgnoreCase);
                    parts[p] = Regex.Replace(parts[p], @"(=\s*)New\s+((?:\w+\.)?)(\w+)\b", m =>
                    {
                        var library = Library(m.Groups[2].Value, m.Groups[3].Value);
                        if (!Libraries.TryGetValue(library, out var types)) return m.Value;
                        if (types.Contains(m.Groups[3].Value, StringComparer.OrdinalIgnoreCase)) return $"{m.Groups[1].Value}CreateObject(\"{ProgId(library, m.Groups[3].Value)}\")";
                        notes.Add($"Line {i + 1}: there is no CreateObject name for {m.Groups[3].Value}.");
                        return m.Value;
                    }, RegexOptions.IgnoreCase);
                    foreach (Match constant in Regex.Matches(parts[p], @"(?<![\w.])(?:xl|wd|ol|pp|adOpen|adLock|adCmd|adState|adUse|adType|adSave)[A-Z]\w+"))
                    {
                        notes.Add($"Line {i + 1}: the constant {constant.Value} is not known without the reference; declare it with its value.");
                    }
                }
                return string.Concat(parts) + comment;
            }).ToArray();
        }
    }

    /// <summary>Procedures without error handling, and handling that hides errors.</summary>
    public static class ErrorChecks
    {
        public static IReadOnlyList<(int Line, string Text)> Find(IReadOnlyList<string> lines)
        {
            var result = new List<(int, string)>();
            foreach (var procedure in VbaCode.Procedures(lines))
            {
                var body = Enumerable.Range(procedure.BodyStart, Math.Max(0, procedure.Last - procedure.BodyStart))
                    .Select(i => (Line: i + 1, Code: Regex.Replace(VbaCode.StripComment(lines[i]), @"^\s*\d+\s+", "").Trim())).Where(line => line.Code.Length > 0).ToList();
                var work = body.Where(line => !Regex.IsMatch(line.Code, @"^(?:Dim|Const|Static)\b", RegexOptions.IgnoreCase)).ToList();
                var handlers = body.Where(line => Regex.IsMatch(line.Code, @"^On\s+(?:Local\s+)?Error\b", RegexOptions.IgnoreCase)).ToList();
                if (handlers.Count == 0)
                {
                    if (work.Count > 2) result.Add((procedure.First + 1, $"{procedure.Name}: no error handling"));
                    continue;
                }
                var last = handlers.Last();
                if (Regex.IsMatch(last.Code, @"Resume\s+Next", RegexOptions.IgnoreCase) && work.Any(line => line.Line > last.Line + 1 && !handlers.Contains(line) && !Regex.IsMatch(line.Code, @"\bErr\b", RegexOptions.IgnoreCase)) && !body.Any(line => line.Line > last.Line && Regex.IsMatch(line.Code, @"\bErr\b", RegexOptions.IgnoreCase)))
                {
                    result.Add((last.Line, $"{procedure.Name}: all errors after this line are ignored"));
                }
                foreach (var handler in handlers)
                {
                    var label = Regex.Match(handler.Code, @"\bGoTo\s+([A-Za-z_]\w*)", RegexOptions.IgnoreCase).Groups[1].Value;
                    if (label.Length == 0) continue;
                    var at = body.FindIndex(line => Regex.IsMatch(line.Code, "^" + label + @"\s*:", RegexOptions.IgnoreCase));
                    if (at < 0)
                    {
                        result.Add((handler.Line, $"{procedure.Name}: the label {label} does not exist"));
                        continue;
                    }
                    if (at > 0 && !Regex.IsMatch(body[at - 1].Code, @"^(?:Exit\s+(?:Sub|Function|Property)|End|GoTo\s+\w+|Resume\b.*)$", RegexOptions.IgnoreCase) && !Regex.IsMatch(body[at - 1].Code, @"^\w+:$"))
                    {
                        result.Add((body[at].Line, $"{procedure.Name}: runs into its error handler (no Exit before {label})"));
                    }
                    var statements = body.Skip(at + 1).Select(line => line.Code).Concat(new[] { Regex.Replace(body[at].Code, "^\\w+\\s*:\\s*", "") }).Where(code => code.Length > 0).ToList();
                    if (statements.All(code => Regex.IsMatch(code, @"^(?:Resume\b.*|Exit\s+\w+|Err\.Clear|\w+:)$", RegexOptions.IgnoreCase)))
                    {
                        result.Add((body[at].Line, $"{procedure.Name}: the handler hides every error"));
                    }
                }
            }
            return result.Distinct().OrderBy(item => item.Item1).ToList();
        }
    }

    /// <summary>Replaces a variable that is set once and used once, in the next statement, by its value.</summary>
    public static class InlineVariable
    {
        public static string[] Apply(IReadOnlyList<string> lines, int caretLine, string name)
        {
            InvalidOperationException Stop(string why) => new InvalidOperationException($"'{name}' cannot be inlined: {why}");
            var procedure = VbaCode.ProcedureAt(lines, caretLine) ?? throw Stop("the caret is not in a procedure.");
            var word = new Regex(@"(?<![\w.!])" + Regex.Escape(name) + @"\b(?!\s*:=)", RegexOptions.IgnoreCase);
            var range = Enumerable.Range(procedure.BodyStart, procedure.Last - procedure.BodyStart).ToList();
            string Code(int i) => Regex.Replace(VbaCode.StripComment(lines[i]), "\"(?:[^\"]|\"\")*\"", m => new string('\u0001', m.Length));
            var uses = range.Where(i => word.IsMatch(Code(i))).ToList();
            var dim = uses.Where(i => Regex.IsMatch(Code(i), @"^\s*Dim\s+" + Regex.Escape(name) + @"(?:\s+As\s+[\w.]+)?\s*$", RegexOptions.IgnoreCase)).ToList();
            if (dim.Count != 1) throw Stop("it has no Dim line of its own (and no 'As New').");
            var assignments = uses.Where(i => Regex.IsMatch(Code(i), @"^\s*(?:Set\s+|Let\s+)?" + Regex.Escape(name) + @"\s*=", RegexOptions.IgnoreCase)).ToList();
            if (assignments.Count != 1 || VbaCode.IsContinued(lines[assignments[0]])) throw Stop("it has to be assigned exactly once, in one line.");
            var others = uses.Except(dim).Except(assignments).ToList();
            if (others.Count != 1 || word.Matches(Code(others[0])).Count != 1 || word.Matches(Code(assignments[0])).Count != 1) throw Stop("it has to be used exactly once.");
            var next = range.FirstOrDefault(i => i > assignments[0] && Code(i).Trim().Length > 0);
            if (next != others[0] || Regex.IsMatch(Code(next), @"^\s*(?:For|Do|While|Loop|Wend|Next|Case|Else)\b", RegexOptions.IgnoreCase) || Code(assignments[0]).Contains(":")) throw Stop("it has to be used in the statement after the assignment.");
            var value = Regex.Match(VbaCode.StripComment(lines[assignments[0]]), @"=\s*(.*)$").Groups[1].Value.Trim();
            var hidden = Regex.Replace(value, "\"(?:[^\"]|\"\")*\"", "\"\"");
            if (Regex.IsMatch(hidden, @"^New\b", RegexOptions.IgnoreCase)) throw Stop("its value is a new object.");
            var use = word.Match(Code(next));
            // Parentheses keep the order of operations; a single name, literal or call does not need them.
            var simple = Regex.IsMatch(hidden, @"^(?:""""|-?[\d.]+|[\w.!]+(?:\([^()]*\))?)$");
            var changed = lines.ToArray();
            changed[next] = lines[next].Remove(use.Index, use.Length).Insert(use.Index, simple ? value : "(" + value + ")");
            return changed.Where((line, i) => i != dim[0] && i != assignments[0]).ToArray();
        }
    }

    /// <summary>Time measurement and call log: one line at the start of each procedure; the object's end is the procedure's end.</summary>
    public static class Probes
    {
        public const string ClassName = "RubberduckProbe";
        public const string ModuleName = "RubberduckProbes";
        private const string Line = @"^\s*Dim rdProbe As New RubberduckProbe: rdProbe\.Enter\b";

        public const string ClassCode =
@"Option Explicit
'Inserted by Rubberduck > Code Tools > Profiler; remove it there.
Private mName As String
Private mStart As Currency

Public Sub Enter(ByVal procedure As String, ParamArray values() As Variant)
    Dim text As String
    Dim i As Long
    mName = procedure
    If RubberduckProbes.LogCalls Then
        For i = LBound(values) To UBound(values)
            text = text & vbTab & CStr(Nz2(values(i)))
        Next
        RubberduckProbes.Log procedure & text
    End If
    mStart = RubberduckProbes.Ticks
End Sub

Private Function Nz2(ByVal value As Variant) As Variant
    If IsNull(value) Then Nz2 = ""Null"" Else Nz2 = value
End Function

Private Sub Class_Terminate()
    If Len(mName) > 0 Then RubberduckProbes.Leave mName, RubberduckProbes.Ticks - mStart
End Sub
";

        public static string ModuleCode(bool log) =>
@"Option Explicit
'Inserted by Rubberduck > Code Tools > Profiler; remove it there.
Private Declare PtrSafe Function QueryPerformanceCounter Lib ""kernel32"" (ByRef count As Currency) As Long
Private Declare PtrSafe Function QueryPerformanceFrequency Lib ""kernel32"" (ByRef frequency As Currency) As Long
Public Const LogCalls As Boolean = " + log + @"
Private mNames As Collection
Private mCounts(1 To 5000) As Long
Private mTimes(1 To 5000) As Currency
Private mKeys(1 To 5000) As String
Private mUsed As Long

Public Function Ticks() As Currency
    QueryPerformanceCounter Ticks
End Function

Public Sub Leave(ByVal procedure As String, ByVal time As Currency)
    Dim i As Long
    For i = 1 To mUsed
        If mKeys(i) = procedure Then Exit For
    Next
    If i > 5000 Then Exit Sub
    If i > mUsed Then mUsed = i: mKeys(i) = procedure
    mCounts(i) = mCounts(i) + 1
    mTimes(i) = mTimes(i) + time
End Sub

Public Sub Log(ByVal text As String)
    Dim file As Integer
    file = FreeFile
    Open RubberduckProbeLog() For Append As #file
    Print #file, Format$(Now, ""yyyy-mm-dd hh:nn:ss"") & vbTab & text
    Close #file
End Sub

Public Function RubberduckProbeLog() As String
    RubberduckProbeLog = Environ$(""TEMP"") & ""\rubberduck-calls.log""
End Function

Public Function RubberduckProbeReport() As String
    Dim i As Long
    Dim frequency As Currency
    QueryPerformanceFrequency frequency
    For i = 1 To mUsed
        RubberduckProbeReport = RubberduckProbeReport & mKeys(i) & vbTab & mCounts(i) & vbTab & CStr(CLng(mTimes(i) / frequency * 1000000)) & vbCrLf
    Next
End Function

Public Sub RubberduckProbeReset()
    Dim i As Long
    For i = 1 To mUsed
        mCounts(i) = 0: mTimes(i) = 0: mKeys(i) = vbNullString
    Next
    mUsed = 0
End Sub
";

        public static string[] Insert(IReadOnlyList<string> lines, string module, bool log)
        {
            var result = Remove(lines).ToList();
            foreach (var procedure in VbaCode.Procedures(result).Reverse())
            {
                if (Regex.IsMatch(procedure.Declaration, @"^\s*(?:(?:Public|Private|Friend)\s+)?Static\b", RegexOptions.IgnoreCase)) continue;
                var values = !log ? string.Empty : string.Concat(Headers.SplitParameters(procedure.Parameters)
                    .Select(parameter => Regex.Match(parameter, @"^(?:Optional\s+)?(?:(?:ByVal|ByRef)\s+)?(\w+)\s+As\s+(?:String|Long|Integer|Byte|Boolean|Date|Double|Single|Currency)\b", RegexOptions.IgnoreCase)).Where(m => m.Success).Select(m => ", " + m.Groups[1].Value));
                var accessor = Regex.Match(procedure.Declaration, @"\bProperty\s+(Get|Let|Set)\b", RegexOptions.IgnoreCase);
                result.Insert(procedure.BodyStart, $"    Dim rdProbe As New {ClassName}: rdProbe.Enter \"{module}.{procedure.Name}{(accessor.Success ? " " + accessor.Groups[1].Value : "")}\"{values}");
            }
            return result.ToArray();
        }

        public static string[] Remove(IReadOnlyList<string> lines) => lines.Where(line => !Regex.IsMatch(line, Line)).ToArray();

        public static IEnumerable<string> Names(IEnumerable<string> lines) =>
            lines.Select(line => Regex.Match(line, Line + "\\s+\"([^\"]*)\"")).Where(m => m.Success).Select(m => m.Groups[1].Value);

        /// <summary>The report of the module and all probes: time per procedure, and the procedures that never ran.</summary>
        public static string Report(string measured, IReadOnlyList<string> all)
        {
            var rows = VbaCode.Split(measured).Select(line => line.Split('\t')).Where(row => row.Length == 3)
                .Select(row => (Name: row[0], Count: long.Parse(row[1]), Microseconds: long.Parse(row[2]))).OrderByDescending(row => row.Microseconds).ToList();
            var ran = new HashSet<string>(rows.Select(row => row.Name));
            var never = all.Where(name => !ran.Contains(name)).OrderBy(name => name).ToList();
            var text = new StringBuilder($"{ran.Count} of {Math.Max(all.Count, ran.Count)} procedures ran ({(all.Count == 0 ? 100 : 100 * ran.Count / Math.Max(all.Count, ran.Count))} %).\r\nTimes include called procedures.\r\n\r\n   Total ms      Calls   Average ms  Procedure\r\n");
            rows.ForEach(row => text.Append(string.Format(System.Globalization.CultureInfo.InvariantCulture, "{0,11:0.000} {1,10} {2,12:0.0000}  {3}\r\n", row.Microseconds / 1000.0, row.Count, row.Microseconds / 1000.0 / row.Count, row.Name)));
            if (never.Count > 0) text.Append("\r\nNever ran:\r\n" + string.Join("\r\n", never) + "\r\n");
            return text.ToString();
        }
    }

    /// <summary>Line differences of two texts.</summary>
    public static class TextDiff
    {
        /// <summary>Lines with "  ", "- " (only in the first) or "+ " (only in the second) before them; null text for skipped equal lines.</summary>
        public static IReadOnlyList<string> Lines(IReadOnlyList<string> a, IReadOnlyList<string> b, int context = 3)
        {
            int first = 0, lastA = a.Count, lastB = b.Count;
            while (first < lastA && first < lastB && a[first] == b[first]) first++;
            while (lastA > first && lastB > first && a[lastA - 1] == b[lastB - 1]) { lastA--; lastB--; }
            var all = new List<string>();
            for (var i = 0; i < first; i++) all.Add("  " + a[i]);
            int n = lastA - first, m = lastB - first;
            if ((long)n * m > 4000000)
            {
                for (var i = first; i < lastA; i++) all.Add("- " + a[i]);
                for (var i = first; i < lastB; i++) all.Add("+ " + b[i]);
            }
            else
            {
                var lcs = new int[n + 1, m + 1];
                for (var i = n - 1; i >= 0; i--)
                    for (var j = m - 1; j >= 0; j--)
                        lcs[i, j] = a[first + i] == b[first + j] ? lcs[i + 1, j + 1] + 1 : Math.Max(lcs[i + 1, j], lcs[i, j + 1]);
                int x = 0, y = 0;
                while (x < n || y < m)
                {
                    if (x < n && y < m && a[first + x] == b[first + y]) { all.Add("  " + a[first + x]); x++; y++; }
                    else if (y >= m || x < n && lcs[x + 1, y] >= lcs[x, y + 1]) all.Add("- " + a[first + x++]);
                    else all.Add("+ " + b[first + y++]);
                }
            }
            for (var i = lastA; i < a.Count; i++) all.Add("  " + a[i]);
            var result = new List<string>();
            var keep = new HashSet<int>(all.Select((line, i) => (line, i)).Where(item => !item.line.StartsWith("  ")).SelectMany(item => Enumerable.Range(item.i - context, 2 * context + 1)));
            for (var i = 0; i < all.Count; i++)
            {
                if (keep.Contains(i)) result.Add(all[i]);
                else if (result.Count == 0 || result.Last() != null) result.Add(null);
            }
            return result;
        }
    }

    /// <summary>Saved queries: unknown names, slow or dangerous SQL.</summary>
    public static class QueryChecks
    {
        public static IReadOnlyList<string> Problems(string sql, DbSchema schema)
        {
            var problems = SqlNames.Problems(sql, schema).ToList();
            var text = Regex.Replace(sql, @"\s+", " ");
            bool Has(string pattern) => Regex.IsMatch(text, pattern, RegexOptions.IgnoreCase);
            var scan = new SqlScan(sql);
            var where = Regex.Match(text, @"\bWHERE\b(.*?)(?:\bGROUP BY\b|\bORDER BY\b|\bHAVING\b|;|$)", RegexOptions.IgnoreCase).Groups[1].Value;
            if (Has(@"^\s*(?:PARAMETERS[^;]*;\s*)?(?:DELETE|UPDATE)\b") && where.Length == 0) problems.Add("Changes every record: there is no WHERE");
            if (Has(@"\bSELECT (?:DISTINCT )?\*|\.\*") && !Has(@"^\s*DELETE\b") && !Has(@"\bEXISTS \(")) problems.Add("Reads all fields (*)");
            if (Has(@"\bLIKE\s+[""']\*")) problems.Add("LIKE \"*...\" cannot use an index");
            if (Has(@"\bD(?:Lookup|Count|Sum|Max|Min|Avg|First|Last)\s*\(")) problems.Add("A domain function runs once per record; use a join or subquery");
            if (Regex.IsMatch(where, @"\b(?:Format|Year|Month|Day|Left|Right|Mid|Nz|CStr|CLng|DateValue|UCase|LCase|Trim)\$?\s*\(\s*\[?\w", RegexOptions.IgnoreCase)) problems.Add("A function on a field in WHERE cannot use an index");
            if (scan.Sources.Values.Distinct(StringComparer.OrdinalIgnoreCase).Count() > 1 && !Has(@"\bJOIN\b|\bUNION\b|\bIN \(|\bEXISTS\b|\bINTO\b") && where.Length == 0) problems.Add("Several sources without a join: every combination is returned");
            foreach (Match join in Regex.Matches(text, @"(\[[^\]]+\]|\w+)\.(\[[^\]]+\]|\w+)\s*=\s*(\[[^\]]+\]|\w+)\.(\[[^\]]+\]|\w+)"))
            {
                foreach (var (source, field) in new[] { (join.Groups[1].Value, join.Groups[2].Value), (join.Groups[3].Value, join.Groups[4].Value) })
                {
                    var name = source.Trim('[', ']');
                    var table = schema.Table(scan.Sources.TryGetValue(name, out var real) ? real : name);
                    var column = field.Trim('[', ']');
                    if (table != null && !table.Linked && table.Fields.Any(f => f.Name.Equals(column, StringComparison.OrdinalIgnoreCase)) && !table.Indexed.Contains(column)) problems.Add($"{table.Name}.{column} is used in a join or comparison but has no index");
                }
            }
            return problems.Distinct().ToList();
        }

        /// <summary>The back-end file of a linked table, or null.</summary>
        public static string BackEnd(string connect)
        {
            var match = Regex.Match(connect ?? string.Empty, @"^(?:MS Access|);(?:.*;)?DATABASE=([^;]+)", RegexOptions.IgnoreCase);
            return match.Success ? match.Groups[1].Value : null;
        }
    }

    /// <summary>Names that occur nowhere in the texts of the application.</summary>
    public static class UnusedNames
    {
        /// <summary>All words, and all words of two or more in brackets or strings, of the texts.</summary>
        public static bool Occurs(string name, IReadOnlyList<string> texts)
        {
            var pattern = new Regex(@"(?<!\w)" + Regex.Escape(name) + @"(?!\w)", RegexOptions.IgnoreCase);
            return texts.Any(text => text.IndexOf(name, StringComparison.OrdinalIgnoreCase) >= 0 && pattern.IsMatch(text));
        }
    }

    /// <summary>Changes the same thing in several lines.</summary>
    public static class LineEdit
    {
        public static string[] Apply(IEnumerable<string> lines, string before, string after, string find, string replace) =>
            lines.Select(line =>
            {
                if (line.Trim().Length == 0) return line;
                var indent = Regex.Match(line, @"^\s*").Value;
                var text = line.Substring(indent.Length);
                if (find.Length > 0) text = text.Replace(find, replace);
                return indent + before + text + after;
            }).ToArray();
    }
}
