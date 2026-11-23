using System;
using System.Collections.Generic;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Text.RegularExpressions;
using System.Windows.Forms;

namespace Rubberduck.CodeTools
{
    public enum SqlVbaStyle
    {
        String,
        Dao,
        DaoParameters,
        Ado
    }

    /// <summary>Converts between SQL text and the VBA code that builds it. {expression} in the SQL stands for a VBA expression.</summary>
    public static class SqlVba
    {
        private const int MaximumLiteral = 100;
        private const int LinesPerStatement = 20; // VBA allows 24 line continuations
        private static readonly Regex Expression = new Regex(@"\{([A-Za-z_\[](?:[^{}""]|""[^""]*"")*)\}");
        private static readonly Regex FormReference = new Regex(@"\[?\b(?:Forms|Reports)\b\]?(?:\s*[!.]\s*(?:\[[^\]]+\]|\w+))+", RegexOptions.IgnoreCase);
        private static readonly Regex Keywords = new Regex(
            @"\s+(?=(?:FROM|WHERE|GROUP\s+BY|HAVING|ORDER\s+BY|UNION(?:\s+ALL)?|SET|VALUES|(?:INNER|LEFT|RIGHT)(?:\s+OUTER)?\s+JOIN)\b)", RegexOptions.IgnoreCase);

        public static bool IsSelect(string sql) => Regex.IsMatch(StripParameters(sql), @"^\s*(?:SELECT\b(?![\s\S]*?\bINTO\b)|TRANSFORM\b)", RegexOptions.IgnoreCase);

        private static string StripParameters(string sql) => Regex.Replace(sql, @"^\s*PARAMETERS\b[^;]*;", string.Empty, RegexOptions.IgnoreCase);

        /// <summary>Puts each clause on its own line; text inside quotes is left alone.</summary>
        public static string Format(string sql)
        {
            var result = new StringBuilder();
            foreach (Match part in Regex.Matches(sql, @"'(?:[^']|'')*'|""(?:[^""]|"""")*""|\[[^\]]*\]|#[^#\r\n]*#|[^'""\[#]+|.", RegexOptions.Singleline))
            {
                var isText = "'\"[#".IndexOf(part.Value[0]) < 0;
                result.Append(isText ? Keywords.Replace(Regex.Replace(part.Value, @"\s+", " "), "\r\n") : part.Value);
            }
            return result.ToString().Trim();
        }

        public static string ToVba(string sql, string variable = "strSql", SqlVbaStyle style = SqlVbaStyle.String, string indent = "    ")
        {
            sql = sql.Trim();
            if (sql.Length == 0)
            {
                return string.Empty;
            }
            var lines = new List<string> { $"Dim {variable} As String" };
            lines.AddRange(Assignment(sql, variable));
            var select = IsSelect(sql);
            switch (style)
            {
                case SqlVbaStyle.Dao when select:
                    lines.AddRange(new[] { "", "Dim rs As DAO.Recordset", $"Set rs = CurrentDb.OpenRecordset({variable}, dbOpenSnapshot)" });
                    lines.AddRange(Loop());
                    break;
                case SqlVbaStyle.Dao:
                    lines.AddRange(new[] { "", "Dim db As DAO.Database", "Set db = CurrentDb", $"db.Execute {variable}, dbFailOnError", "Debug.Print db.RecordsAffected & \" records affected\"" });
                    break;
                case SqlVbaStyle.DaoParameters:
                    lines.AddRange(new[] { "", "Dim qdf As DAO.QueryDef", $"Set qdf = CurrentDb.CreateQueryDef(vbNullString, {variable})" });
                    lines.AddRange(Parameters(sql).Select(p => $"qdf.Parameters(\"{p.Name.Replace("\"", "\"\"")}\").Value = {p.Value}"));
                    if (select)
                    {
                        lines.AddRange(new[] { "", "Dim rs As DAO.Recordset", "Set rs = qdf.OpenRecordset(dbOpenSnapshot)" });
                        lines.AddRange(Loop());
                    }
                    else
                    {
                        lines.AddRange(new[] { "qdf.Execute dbFailOnError", "Debug.Print qdf.RecordsAffected & \" records affected\"" });
                    }
                    lines.Add("qdf.Close");
                    break;
                case SqlVbaStyle.Ado when select:
                    lines.AddRange(new[] { "", "Dim rs As ADODB.Recordset", "Set rs = New ADODB.Recordset", $"rs.Open {variable}, CurrentProject.Connection, adOpenForwardOnly, adLockReadOnly" });
                    lines.AddRange(Loop());
                    break;
                case SqlVbaStyle.Ado:
                    lines.AddRange(new[] { "", "Dim affected As Long", $"CurrentProject.Connection.Execute {variable}, affected, adCmdText + adExecuteNoRecords", "Debug.Print affected & \" records affected\"" });
                    break;
            }
            return VbaCode.Join(lines.Select(line => line.Length == 0 ? line : indent + line));
        }

        private static IEnumerable<string> Loop() => new[] { "Do Until rs.EOF", "    ' rs.Fields(0).Value", "    rs.MoveNext", "Loop", "rs.Close" };

        /// <summary>Declared parameters and references to form controls.</summary>
        public static IReadOnlyList<(string Name, string Value)> Parameters(string sql)
        {
            var result = new List<(string Name, string Value)>();
            var declared = Regex.Match(sql, @"^\s*PARAMETERS\b([^;]*);", RegexOptions.IgnoreCase);
            if (declared.Success)
            {
                foreach (Match match in Regex.Matches(declared.Groups[1].Value, @"(?:^|,)\s*((?:\[[^\]]*\][!.]?)+|\w+)"))
                {
                    var name = match.Groups[1].Value;
                    result.Add(FormReference.IsMatch(name) ? (name, name) : (name.Trim('[', ']'), "Null ' TODO: value"));
                }
            }
            var text = Regex.Replace(StripParameters(sql), @"'(?:[^']|'')*'|""(?:[^""]|"""")*""", "''");
            foreach (Match match in FormReference.Matches(text))
            {
                if (result.All(parameter => !string.Equals(Bare(parameter.Name), Bare(match.Value), StringComparison.OrdinalIgnoreCase)))
                {
                    result.Add((match.Value, match.Value));
                }
            }
            return result;
        }

        private static string Bare(string name) => name.Replace("[", string.Empty).Replace("]", string.Empty);

        private static IEnumerable<string> Assignment(string sql, string variable)
        {
            // Pieces of text, each ending a source line.
            var pieces = new List<string>();
            var source = VbaCode.Split(sql);
            for (var i = 0; i < source.Length; i++)
            {
                var line = source[i].TrimEnd();
                var last = i == source.Length - 1;
                var chunks = Chunks(line).ToList();
                for (var c = 0; c < chunks.Count; c++)
                {
                    pieces.Add(Concatenation(chunks[c]) + (c == chunks.Count - 1 && !last ? " & vbCrLf" : string.Empty));
                }
            }
            for (var start = 0; start < pieces.Count; start += LinesPerStatement)
            {
                var part = pieces.Skip(start).Take(LinesPerStatement).ToList();
                for (var i = 0; i < part.Count; i++)
                {
                    var prefix = i > 0 ? "    " : start == 0 ? variable + " = " : $"{variable} = {variable} & ";
                    yield return prefix + part[i] + (i < part.Count - 1 ? " & _" : string.Empty);
                }
            }
        }

        private static IEnumerable<string> Chunks(string line)
        {
            while (line.Length > MaximumLiteral)
            {
                // At a blank, but never inside an {expression}.
                var expressions = Expression.Matches(line).Cast<Match>().ToList();
                var at = -1;
                for (var i = 0; i < line.Length - 1; i++)
                {
                    if (line[i] == ' ' && (i < MaximumLiteral || at < 0) && expressions.All(e => i < e.Index || i >= e.Index + e.Length))
                    {
                        at = i;
                        if (i >= MaximumLiteral) break;
                    }
                }
                if (at < 0)
                {
                    break;
                }
                yield return line.Substring(0, at + 1);
                line = line.Substring(at + 1);
            }
            yield return line;
        }

        private static string Concatenation(string text)
        {
            var parts = new List<string>();
            var position = 0;
            void Literal(string value) { if (value.Length > 0) parts.Add("\"" + value.Replace("\"", "\"\"") + "\""); }
            foreach (Match match in Expression.Matches(text))
            {
                if (match.Value.StartsWith("{guid", StringComparison.OrdinalIgnoreCase)) continue;
                Literal(text.Substring(position, match.Index - position));
                parts.Add(match.Groups[1].Value);
                position = match.Index + match.Length;
            }
            Literal(text.Substring(position));
            return parts.Count == 0 ? "\"\"" : string.Join(" & ", parts);
        }

        /// <summary>The text that VBA string code builds; expressions become {expression}.</summary>
        public static string FromVba(string code)
        {
            var result = new StringBuilder();
            foreach (var line in LogicalLines(code))
            {
                var assignment = Regex.Match(line, @"^\s*(?:(?:Public|Private|Global)?\s*Const\s+)?([A-Za-z_][\w.]*)\s*(?:As\s+String\s*)?=\s*(.*)$", RegexOptions.IgnoreCase);
                if (!assignment.Success && !line.TrimStart().StartsWith("\""))
                {
                    if (line.IndexOf('"') < 0 || !Regex.IsMatch(line, @"\b(?:Execute|OpenRecordset|RunSQL|CreateQueryDef)\b", RegexOptions.IgnoreCase)) continue;
                }
                var variable = assignment.Success ? assignment.Groups[1].Value : string.Empty;
                var value = assignment.Success ? assignment.Groups[2].Value : line.Substring(line.IndexOf('"'));
                if (value.IndexOf('"') < 0) continue;
                var expression = new StringBuilder();
                void Flush()
                {
                    var text = expression.ToString().Trim();
                    expression.Clear();
                    if (text.Length == 0 || string.Equals(text, variable, StringComparison.OrdinalIgnoreCase)) return;
                    if (Regex.IsMatch(text, "^(?:vbCrLf|vbNewLine|vbLf|vbCr)$", RegexOptions.IgnoreCase)) result.Append("\r\n");
                    else if (Regex.IsMatch(text, "^vbTab$", RegexOptions.IgnoreCase)) result.Append("\t");
                    else result.Append("{" + text + "}");
                }
                var depth = 0;
                var done = false;
                foreach (Match token in Regex.Matches(value, @"""(?:[^""]|"""")*""|[&+()]|[^""&+()]+"))
                {
                    if (done) break;
                    if (token.Value[0] == '"' && depth == 0)
                    {
                        Flush();
                        result.Append(token.Value.Substring(1, token.Length - 2).Replace("\"\"", "\""));
                    }
                    else if ((token.Value == "&" || token.Value == "+") && depth == 0)
                    {
                        Flush();
                    }
                    else
                    {
                        if (token.Value == "(") depth++;
                        if (token.Value == ")" && --depth < 0) { done = true; break; }
                        // The end of the argument of a call such as db.Execute "...", dbFailOnError
                        if (depth == 0 && !assignment.Success && token.Value.TrimStart().StartsWith(",")) { done = true; break; }
                        expression.Append(token.Value);
                    }
                }
                Flush();
            }
            return result.ToString().Trim();
        }

        private static IEnumerable<string> LogicalLines(string code)
        {
            var current = string.Empty;
            foreach (var line in VbaCode.Split(code))
            {
                var text = VbaCode.StripComment(line).TrimEnd();
                if (Regex.IsMatch(text, @"(?:^|\s)_$"))
                {
                    current += text.Substring(0, text.Length - 1);
                    continue;
                }
                yield return current + text;
                current = string.Empty;
            }
            if (current.Length > 0) yield return current;
        }
    }

    /// <summary>SQL on top, VBA below; each side converts to the other.</summary>
    internal sealed class SqlVbaForm : Form
    {
        private static readonly (string Title, SqlVbaStyle Style)[] Styles =
        {
            ("String only", SqlVbaStyle.String), ("DAO: run or open recordset", SqlVbaStyle.Dao),
            ("DAO: QueryDef with parameters", SqlVbaStyle.DaoParameters), ("ADO: run or open recordset", SqlVbaStyle.Ado)
        };

        private static TextBox Box(string name) => new TextBox { Multiline = true, AcceptsReturn = true, WordWrap = false, ScrollBars = ScrollBars.Both, Dock = DockStyle.Fill, Font = new Font("Consolas", 9.5f), MaxLength = 0, AccessibleName = name };

        private readonly TextBox _sql = Box("SQL");
        private readonly TextBox _vba = Box("VBA");

        public SqlVbaForm(IReadOnlyDictionary<string, string> queries, string vba, Action<string> insert)
        {
            Text = "Rubberduck - SQL / VBA Converter";
            Size = new Size(900, 680);
            StartPosition = FormStartPosition.CenterScreen;
            TopMost = true;
            Font = SystemFonts.MessageBoxFont;

            var style = new ComboBox { DropDownStyle = ComboBoxStyle.DropDownList, Width = 230, AccessibleName = "Code" };
            style.Items.AddRange(Styles.Select(s => (object)s.Title).ToArray());
            style.SelectedIndex = 0;
            var variable = new TextBox { Text = "strSql", Width = 100, AccessibleName = "Variable" };
            var query = new ComboBox { DropDownStyle = ComboBoxStyle.DropDownList, Width = 220, AccessibleName = "Query" };
            query.Items.AddRange(queries.Keys.OrderBy(name => name).Cast<object>().ToArray());
            query.SelectedIndexChanged += (s, e) => _sql.Text = VbaCode.Join(VbaCode.Split(queries[(string)query.SelectedItem]));
            query.Enabled = queries.Count > 0;

            void Convert()
            {
                var name = Regex.IsMatch(variable.Text, @"^[A-Za-z_]\w*$") ? variable.Text : "strSql";
                _vba.Text = SqlVba.ToVba(_sql.Text, name, Styles[style.SelectedIndex].Style);
            }
            _sql.TextChanged += (s, e) => Convert();
            style.SelectedIndexChanged += (s, e) => Convert();
            variable.TextChanged += (s, e) => Convert();

            Button Button(string text, Action action)
            {
                var button = new Button { Text = text, AutoSize = true };
                button.Click += (s, e) => action();
                return button;
            }
            FlowLayoutPanel Row(params Control[] controls)
            {
                var row = new FlowLayoutPanel { AutoSize = true, Dock = DockStyle.Fill };
                row.Controls.AddRange(controls);
                return row;
            }
            Label Label(string text) => new Label { Text = text, AutoSize = true, Margin = new Padding(3, 7, 3, 0) };

            var layout = new TableLayoutPanel { Dock = DockStyle.Fill, ColumnCount = 1, RowCount = 5, Padding = new Padding(8) };
            layout.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));
            layout.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            layout.RowStyles.Add(new RowStyle(SizeType.Percent, 45));
            layout.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            layout.RowStyles.Add(new RowStyle(SizeType.Percent, 55));
            layout.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            layout.Controls.Add(Row(Label("SQL    Saved query:"), query, Button("One Clause per Line", () => _sql.Text = SqlVba.Format(_sql.Text)), Label("{Me.txtId} stands for a VBA expression")), 0, 0);
            layout.Controls.Add(_sql, 0, 1);
            layout.Controls.Add(Row(Label("VBA    Code:"), style, Label("Variable:"), variable,
                Button("VBA to SQL (up)", () => { var sql = SqlVba.FromVba(_vba.Text); if (sql.Length > 0) _sql.Text = sql; })), 0, 2);
            layout.Controls.Add(_vba, 0, 3);
            layout.Controls.Add(Row(Button("Insert at Caret", () => insert(_vba.Text)), Button("Copy VBA", () => { if (_vba.TextLength > 0) Clipboard.SetText(_vba.Text); }),
                Button("Copy SQL", () => { if (_sql.TextLength > 0) Clipboard.SetText(_sql.Text); }), Button("Close", Close)), 0, 4);
            Controls.Add(layout);
            ActiveControl = _sql;
            _sql.Text = SqlVba.FromVba(vba ?? string.Empty);
        }
    }
}
