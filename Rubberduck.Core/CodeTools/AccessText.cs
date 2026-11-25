using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Text.RegularExpressions;

namespace Rubberduck.CodeTools
{
    public sealed class DbField
    {
        public string Name { get; set; }
        /// <summary>DAO DataTypeEnum value.</summary>
        public int Type { get; set; }
        public int Size { get; set; }
        public bool Required { get; set; }
        public bool AutoNumber { get; set; }
        public bool PrimaryKey { get; set; }
        public bool Calculated { get; set; }
        public bool AllowZeroLength { get; set; }
        public bool IsText => Type == 10 || Type == 12 || Type == 18;

        public string VbaType
        {
            get
            {
                switch (Type)
                {
                    case 1: return "Boolean";
                    case 2: return "Byte";
                    case 3: return "Integer";
                    case 4: return "Long";
                    case 5: return "Currency";
                    case 6: return "Single";
                    case 7: return "Double";
                    case 8: return "Date";
                    case 10: case 12: case 18: return "String";
                    case 16: return "Variant"; // BigInt: LongLong only exists in 64-bit VBA
                    default: return "Variant";
                }
            }
        }
    }

    public sealed class DbTable
    {
        public string Name { get; set; }
        public bool Linked { get; set; }
        public string Connect { get; set; } = string.Empty;
        public List<DbField> Fields { get; set; } = new List<DbField>();
        /// <summary>First fields of the indexes.</summary>
        public HashSet<string> Indexed { get; } = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        public DbField Key => Fields.Count(field => field.PrimaryKey) == 1 ? Fields.First(field => field.PrimaryKey) : null;
    }

    public sealed class DbSchema
    {
        public List<DbTable> Tables { get; set; } = new List<DbTable>();
        public Dictionary<string, string> Queries { get; set; } = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);

        /// <summary>Queries with a connection of their own; the passwords are left out.</summary>
        public Dictionary<string, (string Connect, bool ReturnsRecords, int Timeout)> PassThrough { get; } = new Dictionary<string, (string, bool, int)>(StringComparer.OrdinalIgnoreCase);

        public DbTable Table(string name) => Tables.FirstOrDefault(table => string.Equals(table.Name, name, StringComparison.OrdinalIgnoreCase));
        public bool Knows(string name) => Table(name) != null || Queries.ContainsKey(name);
    }

    /// <summary>Checks the table and field names of SQL text against a schema; only reports what it is sure about.</summary>
    public static class SqlNames
    {
        private const string Name = @"(\[[^\]]+\]|[A-Za-z_][\w$]*)";
        private static readonly Regex Source = new Regex(@"\b(?:FROM|JOIN|INTO|UPDATE)\s+\(*\s*" + Name + @"(?:\s+(?:AS\s+)?(?!(?:INNER|LEFT|RIGHT|JOIN|ON|WHERE|ORDER|GROUP|HAVING|SET|VALUES|SELECT|UNION|IN)\b)" + Name + ")?", RegexOptions.IgnoreCase);
        private static readonly Regex Qualified = new Regex(Name + @"\s*[.!]\s*" + Name, RegexOptions.IgnoreCase);

        public static bool IsSql(string text) =>
            Regex.IsMatch(text, @"^\s*(SELECT\b[\s\S]+\bFROM\b|INSERT\s+INTO\b|UPDATE\b[\s\S]+\bSET\b|DELETE\b[\s\S]*\bFROM\b)", RegexOptions.IgnoreCase);

        public static IReadOnlyList<string> Problems(string sql, DbSchema schema)
        {
            var problems = new List<string>();
            var text = Regex.Replace(sql, @"'[^']*'|#[^#]*#", "''");
            var aliases = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
            foreach (Match match in Source.Matches(text))
            {
                var table = Clean(match.Groups[1].Value);
                if (Regex.IsMatch(table, "^SELECT$", RegexOptions.IgnoreCase))
                {
                    return problems; // derived table: not analysed
                }
                aliases[table] = table;
                if (match.Groups[2].Success)
                {
                    aliases[Clean(match.Groups[2].Value)] = table;
                }
                if (!schema.Knows(table))
                {
                    problems.Add($"Unknown table or query '{table}'");
                }
            }
            foreach (Match match in Qualified.Matches(text))
            {
                var field = Clean(match.Groups[2].Value);
                if (aliases.TryGetValue(Clean(match.Groups[1].Value), out var table) && schema.Table(table) is DbTable known
                    && known.Fields.Count > 0 && known.Fields.All(f => !string.Equals(f.Name, field, StringComparison.OrdinalIgnoreCase)))
                {
                    problems.Add($"Unknown field '{field}' in '{known.Name}'");
                }
            }
            return problems.Distinct().ToList();
        }

        private static string Clean(string name) => name.Trim('[', ']');

        /// <summary>The string literals of a line; doubled quotes are one quote.</summary>
        public static IEnumerable<string> Literals(string line) =>
            Regex.Matches(VbaCode.StripComment(line), "\"((?:[^\"]|\"\")*)\"").Cast<Match>().Select(match => match.Groups[1].Value.Replace("\"\"", "\""));
    }

    /// <summary>Text form of Access objects (SaveAsText).</summary>
    public static class AccessObjectText
    {
        /// <summary>Removes what changes on every save or depends on the printer, so that Git shows real changes only.</summary>
        public static string Normalize(string text)
        {
            var result = new List<string>();
            string skipIndent = null;
            foreach (var line in VbaCode.Split(text))
            {
                if (skipIndent != null)
                {
                    if (line == skipIndent + "End") skipIndent = null;
                    continue;
                }
                var match = Regex.Match(line, @"^(\s*)(NameMap|PrtMip|PrtDevMode|PrtDevModeW|PrtDevNames|PrtDevNamesW)\s*=\s*Begin\s*$");
                if (match.Success)
                {
                    skipIndent = match.Groups[1].Value;
                    continue;
                }
                if (!Regex.IsMatch(line, @"^\s*(?:Checksum|NoSaveCTIWhenDisabled)\s*="))
                {
                    result.Add(line.TrimEnd());
                }
            }
            return VbaCode.Join(result);
        }

        /// <summary>The record source of a form or report; its text may be split over several lines.</summary>
        public static string RecordSource(string text) =>
            AppText.Design(AppTextKind.Form, string.Empty, text).Parts.FirstOrDefault(part => part.Property == "RecordSource")?.Text ?? string.Empty;

        /// <summary>Names of the controls in the text of a form or report (without its sections).</summary>
        public static IReadOnlyList<string> ControlNames(string text)
        {
            var blocks = new Stack<string>();
            var names = new List<string>();
            foreach (var line in VbaCode.Split(text))
            {
                if (line.StartsWith("CodeBehindForm")) break;
                var begin = Regex.Match(line, @"^\s*(?:\w+\s*=\s*)?Begin\b\s*(\w*)\s*$");
                if (begin.Success) blocks.Push(begin.Groups[1].Value);
                else if (Regex.IsMatch(line, @"^\s*End\s*$") && blocks.Count > 0) blocks.Pop();
                else if (blocks.Count > 0 && blocks.Peek().Length > 0 && !Regex.IsMatch(blocks.Peek(), "^(?:Form|Report|Section|FormHeader|FormFooter|PageHeader|PageFooter|BreakHeader|BreakFooter)$"))
                {
                    var name = Regex.Match(line, "^\\s*Name\\s*=\"(.*)\"\\s*$");
                    if (name.Success) names.Add(name.Groups[1].Value.Replace("\"\"", "\""));
                }
            }
            return names.OrderBy(name => name, StringComparer.OrdinalIgnoreCase).ToList();
        }

        public static string FileName(string objectName) =>
            Regex.Replace(objectName, "[<>:\"/\\\\|?*%]", match => "%" + ((int)match.Value[0]).ToString("X2"));

        public static string ObjectName(string fileName) =>
            Regex.Replace(fileName, "%([0-9A-F]{2})", match => ((char)Convert.ToInt32(match.Groups[1].Value, 16)).ToString());

        /// <summary>A connection string without its password.</summary>
        public static string RedactConnect(string connect) => Regex.Replace(connect ?? string.Empty, @"(?i)\b(PWD|Password)\s*=\s*(?:\{[^}]*\}|""[^""]*""|[^;]*)", "$1=***");
    }

    /// <summary>Renames a control in the code of its form or report.</summary>
    public static class ControlRename
    {
        private static string Event(string control) => Regex.Replace(control, @"\W", "_");

        public static string[] InCode(IReadOnlyList<string> lines, string oldName, string newName)
        {
            string oldEvent = Event(oldName), newEvent = Event(newName);
            var newReference = Regex.IsMatch(newName, @"^[A-Za-z_]\w*$") ? newName : "[" + newName + "]";
            var isIdentifier = Regex.IsMatch(oldName, @"^\w+$");
            var o = Regex.Escape(oldName);
            // A variable or parameter with the control's name hides it inside its procedure.
            var hidden = new HashSet<int>();
            foreach (var procedure in VbaCode.Procedures(lines))
            {
                var range = Enumerable.Range(procedure.First, procedure.Last - procedure.First + 1).ToList();
                if (isIdentifier && range.Any(i => Regex.IsMatch(VbaCode.StripComment(lines[i]), @"\b(?:Dim|Static|Const|ByVal|ByRef|Optional)\b[^']*\b" + o + @"\b(?!\s*[.!(])", RegexOptions.IgnoreCase)))
                {
                    hidden.UnionWith(range);
                }
            }
            return lines.Select((line, i) =>
            {
                var code = VbaCode.StripComment(line);
                var comment = line.Substring(code.Length);
                // Controls("name") is the only place where a string is certainly the control's name.
                code = Regex.Replace(code, @"(?i)\b(Controls\s*\(\s*"")" + o + @"(""\s*\))", m => m.Groups[1].Value + newName + m.Groups[2].Value);
                var parts = Regex.Split(code, "(\"(?:[^\"]|\"\")*\")");
                for (var p = 0; p < parts.Length; p += 2)
                {
                    parts[p] = Regex.Replace(parts[p], @"(?i)(?<![\w.!])" + Regex.Escape(oldEvent) + @"_(?=[A-Za-z]+\b)", newEvent + "_");
                    parts[p] = Regex.Replace(parts[p], @"(?i)\b(Me\s*[.!]\s*)(?:\[" + o + @"\]|" + (isIdentifier ? o + @"\b" : "(?!)") + ")", m => m.Groups[1].Value + newReference);
                    if (isIdentifier && !hidden.Contains(i))
                    {
                        parts[p] = Regex.Replace(parts[p], @"(?i)(?<![\w.!\[])" + o + @"\b(?!\s*:)(?=$|[^\w\]])", newReference);
                        parts[p] = Regex.Replace(parts[p], @"(?i)(?<![\w.!])\[" + o + @"\]", newReference);
                    }
                }
                return string.Concat(parts) + comment;
            }).ToArray();
        }

        /// <summary>Renames the control in a property expression, e.g. <c>=[Old]*2</c>.</summary>
        public static string InExpression(string expression, string oldName, string newName) =>
            Regex.Replace(expression, @"(?i)(?<![!.\]])\[" + Regex.Escape(oldName) + @"\]", "[" + newName + "]");
    }

    /// <summary>Standard module with helpers for tests that change data.</summary>
    public static class TestDatabaseModule
    {
        public const string Name = "RubberduckTestDatabase";

        public const string Code =
@"Option Compare Database
Option Explicit
'@Folder ""Tests""
'Helpers for tests that change data.
'  A. Transaction per test: call BeginTestTransaction in '@TestInitialize and RollbackTestTransaction in '@TestCleanup,
'     and let the tested code use TestDb() instead of CurrentDb (CurrentDb shares the same workspace for local tables).
'  B. Temporary back end: call UseTemporaryBackend in '@ModuleInitialize and RestoreBackend in '@ModuleCleanup.
'     Tables linked to an Access back end are relinked to a copy in the temp folder, so tests never touch real data.

Private mInTransaction As Boolean
Private mOriginalConnects As Collection
Private mTempFiles As Collection

Public Function TestDb() As DAO.Database
    Set TestDb = DBEngine.Workspaces(0).Databases(0)
End Function

Public Sub BeginTestTransaction()
    If mInTransaction Then RollbackTestTransaction
    DBEngine.Workspaces(0).BeginTrans
    mInTransaction = True
End Sub

Public Sub RollbackTestTransaction()
    If Not mInTransaction Then Exit Sub
    DBEngine.Workspaces(0).Rollback
    mInTransaction = False
End Sub

Public Sub UseTemporaryBackend()
    If Not mOriginalConnects Is Nothing Then Exit Sub
    Set mOriginalConnects = New Collection
    Set mTempFiles = New Collection
    Dim db As DAO.Database
    Set db = CurrentDb
    Dim tdf As DAO.TableDef
    For Each tdf In db.TableDefs
        If tdf.Connect Like "";DATABASE=*"" Then
            Dim source As String
            source = Mid$(tdf.Connect, Len("";DATABASE="") + 1)
            mOriginalConnects.Add Array(tdf.Name, tdf.Connect)
            tdf.Connect = "";DATABASE="" & TemporaryCopyOf(source)
            tdf.RefreshLink
        End If
    Next
End Sub

Public Sub RestoreBackend()
    If mOriginalConnects Is Nothing Then Exit Sub
    Dim db As DAO.Database
    Set db = CurrentDb
    Dim item As Variant
    For Each item In mOriginalConnects
        db.TableDefs(item(0)).Connect = item(1)
        db.TableDefs(item(0)).RefreshLink
    Next
    Set mOriginalConnects = Nothing
    On Error Resume Next 'a copy that is still open is left to the temp folder cleanup
    For Each item In mTempFiles
        Kill item(1)
    Next
    On Error GoTo 0
    Set mTempFiles = Nothing
End Sub

Private Function TemporaryCopyOf(ByVal source As String) As String
    Dim item As Variant
    For Each item In mTempFiles
        If item(0) = source Then
            TemporaryCopyOf = item(1)
            Exit Function
        End If
    Next
    TemporaryCopyOf = Environ$(""TEMP"") & ""\rd-test-"" & Format$(Now, ""yyyymmddhhnnss"") & ""-"" & mTempFiles.Count & Mid$(source, InStrRev(source, "".""))
    FileCopy source, TemporaryCopyOf
    mTempFiles.Add Array(source, TemporaryCopyOf)
End Function
";
    }

    /// <summary>Reports of a unit test run.</summary>
    public sealed class TestReport
    {
        public sealed class Entry
        {
            public string Module { get; set; }
            public string Test { get; set; }
            public string Outcome { get; set; }
            public string Message { get; set; }
            public long Milliseconds { get; set; }
        }

        public DateTime Started { get; set; } = DateTime.Now;
        public List<Entry> Entries { get; } = new List<Entry>();

        private static string X(string text) => System.Security.SecurityElement.Escape(Regex.Replace(text ?? string.Empty, "[\x00-\x08\x0B\x0C\x0E-\x1F]", "?"));
        private static string Seconds(long ms) => (ms / 1000.0).ToString("0.000", System.Globalization.CultureInfo.InvariantCulture);

        public string JUnit()
        {
            int Count(IEnumerable<Entry> entries, params string[] outcomes) => entries.Count(entry => outcomes.Contains(entry.Outcome));
            var xml = new StringBuilder("<?xml version=\"1.0\" encoding=\"utf-8\"?>\r\n<testsuites>\r\n");
            foreach (var suite in Entries.GroupBy(entry => entry.Module))
            {
                xml.Append($"  <testsuite name=\"{X(suite.Key)}\" tests=\"{suite.Count()}\" failures=\"{Count(suite, "Failed")}\" errors=\"{Count(suite, "Unknown")}\" skipped=\"{Count(suite, "Ignored", "Inconclusive")}\" time=\"{Seconds(suite.Sum(e => e.Milliseconds))}\" timestamp=\"{Started:yyyy-MM-ddTHH:mm:ss}\">\r\n");
                foreach (var entry in suite)
                {
                    xml.Append($"    <testcase classname=\"{X(entry.Module)}\" name=\"{X(entry.Test)}\" time=\"{Seconds(entry.Milliseconds)}\">");
                    var tag = entry.Outcome == "Failed" ? "failure" : entry.Outcome == "Unknown" ? "error" : entry.Outcome == "Succeeded" ? null : "skipped";
                    xml.Append(tag == null ? "</testcase>\r\n" : $"<{tag} message=\"{X(entry.Message)}\" /></testcase>\r\n");
                }
                xml.Append("  </testsuite>\r\n");
            }
            return xml.Append("</testsuites>\r\n").ToString();
        }

        public string Html()
        {
            var rows = string.Concat(Entries.Select(e => $"<tr class=\"{X(e.Outcome)}\"><td>{X(e.Outcome)}</td><td>{X(e.Module)}</td><td>{X(e.Test)}</td><td>{e.Milliseconds}</td><td>{X(e.Message)}</td></tr>\r\n"));
            var summary = string.Join(", ", Entries.GroupBy(e => e.Outcome).Select(g => $"{g.Count()} {X(g.Key)}"));
            return "<!doctype html><html><head><meta charset=\"utf-8\"><title>Test report</title><style>body{font-family:Segoe UI,sans-serif;margin:24px}table{border-collapse:collapse}td,th{border:1px solid #ccc;padding:4px 10px;text-align:left}.Succeeded td:first-child{color:#080}.Failed td:first-child,.Unknown td:first-child{color:#b00;font-weight:bold}</style></head><body>"
                + $"<h1>Test report</h1><p>{Started:yyyy-MM-dd HH:mm:ss}: {Entries.Count} tests ({summary})</p><table><tr><th>Outcome</th><th>Module</th><th>Test</th><th>ms</th><th>Message</th></tr>\r\n{rows}</table></body></html>";
        }

        public IEnumerable<string> LogLines() =>
            Entries.Select(e => string.Join("\t", Started.ToString("s"), e.Module, e.Test, e.Outcome, e.Milliseconds, Regex.Replace(e.Message ?? string.Empty, @"\s+", " ")));
    }
}
