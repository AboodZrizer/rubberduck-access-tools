using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Text.RegularExpressions;

namespace Rubberduck.CodeTools
{
    /// <summary>How a generated search procedure compares a field.</summary>
    public enum SearchMatch { Contains, StartsWith, Equal, Range }

    /// <summary>Makes VBA code from a table definition.</summary>
    public static class SchemaCode
    {
        private const string ModuleHead = "Option Compare Database\r\nOption Explicit\r\n\r\n";

        // Not possible as a property name, or used by the class itself.
        private static readonly HashSet<string> Reserved = new HashSet<string>((
            "AddressOf And Any As Boolean ByRef Byte ByVal Call Case CBool CByte CCur CDate CDbl CDec CInt CLng CLngLng CLngPtr Close Const CSng CStr Currency CVar CVErr Date Debug Declare " +
            "DefBool DefByte DefCur DefDate DefDbl DefInt DefLng DefObj DefSng DefStr DefVar Dim Do Double Each Else ElseIf Empty End EndIf Enum Eqv Erase Event Exit Fix For Friend Function Get " +
            "Global GoSub GoTo If Imp Implements In Input Int Integer Is LBound Len LenB Let Like Lock Long LongLong LongPtr Loop LSet Me Mod New Next Not Nothing Null On Open Option Optional Or " +
            "ParamArray Preserve Print Private Property PSet Public Put RaiseEvent ReDim Rem Resume Return RSet Scale Seek Select Set Sgn Shared Single Spc Static Stop String Sub Tab Then To True " +
            "False Type TypeOf UBound Unlock Until Variant Wend While With WithEvents Write Xor Abs Array Circle Attribute LoadFrom SaveTo ChangedFields IsNull InStr Nz").Split(' '), StringComparer.OrdinalIgnoreCase);

        public static string Identifier(string name)
        {
            var id = Regex.Replace(name, @"\W+", "_").Trim('_');
            return id.Length == 0 || char.IsDigit(id[0]) ? "F_" + id : id;
        }

        /// <summary>The fields a record has a single value for, with their property names.</summary>
        private static List<(DbField Field, string Name)> Members(DbTable table)
        {
            var used = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            var members = new List<(DbField, string)>();
            foreach (var field in table.Fields.Where(field => field.Type < 101))
            {
                var id = Identifier(field.Name);
                if (Reserved.Contains(id)) id += "_";
                var unique = id;
                for (var i = 2; !used.Add(unique); i++) unique = id + i;
                members.Add((field, unique));
            }
            return members;
        }

        private static string Member(DbTable table, DbField field) => Members(table).First(member => member.Field == field).Name;
        private static string Quoted(string name) => name.Replace("\"", "\"\"");
        private static bool IsNullable(DbField field) => !field.Required && !field.PrimaryKey && field.Type != 1 && !field.Calculated;
        private static string TypeOf(DbField field) => IsNullable(field) || field.Calculated ? "Variant" : field.VbaType;

        public static string Class(DbTable table)
        {
            var members = Members(table);
            var code = new StringBuilder(ModuleHead + "' One record of " + table.Name + ". A field without a value is Null. Only fields that were assigned are written.\r\n\r\nPrivate changedFields As String\r\n");
            foreach (var (_, id) in members)
            {
                code.Append($"Private m{id} As Variant\r\n");
            }
            foreach (var (field, id) in members)
            {
                var type = TypeOf(field);
                code.Append($"\r\nPublic Property Get {id}() As {type}\r\n    {id} = m{id}\r\nEnd Property\r\n");
                if (field.Calculated)
                {
                    continue;
                }
                code.Append($"\r\nPublic Property Let {id}(ByVal newValue As {type})\r\n{Assign(field, id)}    changedFields = changedFields & \"|{id}|\"\r\nEnd Property\r\n");
            }
            code.Append("\r\nPublic Sub LoadFrom(ByVal rs As DAO.Recordset)\r\n");
            foreach (var (field, id) in members)
            {
                code.Append($"    m{id} = rs.Fields(\"{Quoted(field.Name)}\").Value\r\n");
            }
            code.Append("    changedFields = \"\"\r\nEnd Sub\r\n\r\nPublic Sub SaveTo(ByVal rs As DAO.Recordset)\r\n");
            foreach (var (field, id) in members.Where(member => !member.Field.AutoNumber && !member.Field.Calculated))
            {
                code.Append($"    If InStr(changedFields, \"|{id}|\") > 0 Then rs.Fields(\"{Quoted(field.Name)}\").Value = m{id}\r\n");
            }
            return code.Append("End Sub\r\n").ToString();
        }

        private static string Assign(DbField field, string id)
        {
            if (!IsNullable(field) || Conversion(field) == null)
            {
                return $"    m{id} = newValue\r\n";
            }
            var isNull = field.IsText && field.AllowZeroLength ? "IsNull(newValue)" : "Len(newValue & \"\") = 0";
            return $"    If {isNull} Then\r\n        m{id} = Null\r\n    Else\r\n        m{id} = {Conversion(field)}(newValue)\r\n    End If\r\n";
        }

        /// <summary>The function that converts a value to the field's type; null for binary data and the like.</summary>
        private static string Conversion(DbField field)
        {
            switch (field.Type)
            {
                case 1: return "CBool";
                case 2: return "CByte";
                case 3: return "CInt";
                case 4: return "CLng";
                case 5: return "CCur";
                case 6: return "CSng";
                case 7: return "CDbl";
                case 8: return "CDate";
                case 10: case 12: case 18: return "CStr";
                case 16: case 19: case 20: return "CDec";
                default: return null;
            }
        }

        /// <summary>Find, list, insert, update and delete procedures that use query parameters; only list and insert without a single-field key.</summary>
        public static string Crud(DbTable table)
        {
            var key = table.Key;
            var id = Identifier(table.Name);
            var sqlName = "[" + Quoted(table.Name) + "]";
            var code = new StringBuilder(ModuleHead);
            string Head(string name, string by, string kind) => $"' {name}\r\nPublic {kind}{id}(ByVal db As DAO.Database, {by})";

            code.Append(Head("All records. orderBy is a list of fields for ORDER BY, for example \"[Name], [ID] DESC\"; do not pass user input.", "Optional ByVal orderBy As String", "Function List") + " As Collection\r\n"
                + $"    Dim items As Collection\r\n    Dim item As cls{id}\r\n    Dim sql As String\r\n    Dim rs As DAO.Recordset\r\n    sql = \"SELECT * FROM {sqlName}\"\r\n"
                + "    If Len(orderBy) > 0 Then sql = sql & \" ORDER BY \" & orderBy\r\n    Set rs = db.OpenRecordset(sql, dbOpenSnapshot)\r\n"
                + Collect(id) + $"    Set List{id} = items\r\nEnd Function\r\n\r\n");
            code.Append(Head("Adds a record; afterwards item has the stored values, with AutoNumber and defaults.", $"ByVal item As cls{id}", "Sub Insert") + "\r\n"
                + $"    Dim rs As DAO.Recordset\r\n    Set rs = db.OpenRecordset(\"SELECT * FROM {sqlName}\", dbOpenDynaset, dbAppendOnly Or dbSeeChanges)\r\n    rs.AddNew\r\n    item.SaveTo rs\r\n    rs.Update\r\n"
                + "    rs.Bookmark = rs.LastModified\r\n    item.LoadFrom rs\r\n    rs.Close\r\nEnd Sub\r\n");
            if (key == null)
            {
                return code.Append("\r\n' Find, update and delete need a primary key with one field.\r\n").ToString();
            }

            var keyId = Member(table, key);
            var parameter = "keyValue";
            string Query(string sql) => $"    Dim qdf As DAO.QueryDef\r\n    Set qdf = db.CreateQueryDef(\"\", \"{(SqlType(key) == null ? "" : "PARAMETERS pKey " + SqlType(key) + "; ")}{sql} FROM {sqlName} WHERE [{Quoted(key.Name)}] = pKey\")\r\n    qdf.Parameters(\"pKey\").Value = {parameter}\r\n";
            code.Append("\r\n" + Head("The record with this key, or Nothing.", $"ByVal {parameter} As {key.VbaType}", "Function Find") + $" As cls{id}\r\n"
                + Query("SELECT *")
                + $"    Dim rs As DAO.Recordset\r\n    Dim item As cls{id}\r\n    Set rs = qdf.OpenRecordset(dbOpenSnapshot)\r\n"
                + $"    If Not rs.EOF Then\r\n        Set item = New cls{id}\r\n        item.LoadFrom rs\r\n        Set Find{id} = item\r\n    End If\r\n    rs.Close\r\nEnd Function\r\n\r\n");
            code.Append(Head("Writes the assigned fields of item; afterwards item has the stored values.", $"ByVal item As cls{id}", "Sub Update") + "\r\n"
                + $"    Dim {parameter} As {key.VbaType}\r\n    {parameter} = item.{keyId}\r\n"
                + Query("SELECT *")
                + $"    Dim rs As DAO.Recordset\r\n    Set rs = qdf.OpenRecordset(dbOpenDynaset, dbSeeChanges)\r\n    If rs.EOF Then Err.Raise vbObjectError + 513, \"Update{id}\", \"The record does not exist.\"\r\n"
                + "    rs.Edit\r\n    item.SaveTo rs\r\n    rs.Update\r\n    rs.Bookmark = rs.LastModified\r\n    item.LoadFrom rs\r\n    rs.Close\r\nEnd Sub\r\n\r\n");
            code.Append(Head("Deletes the record; raises an error when it does not exist.", $"ByVal {parameter} As {key.VbaType}", "Sub Delete") + "\r\n"
                + Query("DELETE")
                + $"    qdf.Execute dbFailOnError Or dbSeeChanges\r\n    If qdf.RecordsAffected = 0 Then Err.Raise vbObjectError + 513, \"Delete{id}\", \"The record does not exist.\"\r\nEnd Sub\r\n");
            return code.ToString();
        }

        private static string Collect(string id) =>
            $"    Set items = New Collection\r\n    Do Until rs.EOF\r\n        Set item = New cls{id}\r\n        item.LoadFrom rs\r\n        items.Add item\r\n        rs.MoveNext\r\n    Loop\r\n    rs.Close\r\n";

        /// <summary>The comparisons that make sense for the type of the field, the usual one first; none when it cannot be searched.</summary>
        public static IReadOnlyList<SearchMatch> Matches(DbField field)
        {
            if (Conversion(field) == null || field.Type >= 101) return new SearchMatch[0];
            if (field.IsText) return new[] { SearchMatch.Contains, SearchMatch.StartsWith, SearchMatch.Equal };
            if (field.Type == 1) return new[] { SearchMatch.Equal };
            return field.Type == 8 ? new[] { SearchMatch.Range, SearchMatch.Equal } : new[] { SearchMatch.Equal, SearchMatch.Range };
        }

        /// <summary>A search procedure with one optional argument per field (two for a range); arguments without a value are not searched for.</summary>
        public static string Search(DbTable table, IReadOnlyList<(DbField Field, SearchMatch Match)> fields)
        {
            var id = Identifier(table.Name);
            var arguments = new List<string>();
            var body = new StringBuilder();
            var values = new StringBuilder();
            foreach (var (field, match) in fields)
            {
                if (!Matches(field).Contains(match)) throw new ArgumentException($"{field.Name}: {match}");
                var member = Member(table, field);
                void Criterion(string prefix, string condition, string value)
                {
                    var name = prefix + member;
                    arguments.Add($"Optional ByVal {name} As Variant");
                    body.Append($"    If HasValue({name}) Then\r\n{(SqlType(field) == null ? "" : $"        parameterList = parameterList & \", p_{name} {SqlType(field)}\"\r\n")}        criteria = criteria & \" AND {condition.Replace("{f}", "[" + Quoted(field.Name) + "]").Replace("{p}", "p_" + name)}\"\r\n    End If\r\n");
                    values.Append($"    If HasValue({name}) Then qdf.Parameters(\"p_{name}\").Value = {value.Replace("{v}", name)}\r\n");
                }
                var typed = (field.Type == 16 ? "CDbl" : Conversion(field)) + "({v})";
                if (match == SearchMatch.Contains) Criterion("by", "{f} LIKE p_by" + member, "\"*\" & LikeText({v}) & \"*\"");
                else if (match == SearchMatch.StartsWith) Criterion("by", "{f} LIKE p_by" + member, "LikeText({v}) & \"*\"");
                else if (field.Type == 8)
                {
                    // whole days, so that a time of day in the field does not matter
                    if (match == SearchMatch.Equal) Criterion("on", "{f} >= {p} AND {f} < DateAdd('d', 1, {p})", "DateValue(CDate({v}))");
                    else
                    {
                        Criterion("from", "{f} >= {p}", "DateValue(CDate({v}))");
                        Criterion("to", "{f} < {p}", "DateAdd(\"d\", 1, DateValue(CDate({v})))");
                    }
                }
                else if (match == SearchMatch.Range)
                {
                    Criterion("from", "{f} >= {p}", typed);
                    Criterion("to", "{f} <= {p}", typed);
                }
                else Criterion("by", "{f} = {p}", typed);
            }
            arguments.Add("Optional ByVal orderBy As String");
            return ModuleHead
                + "' Records that match all given values; missing, Null and empty values are ignored. Form controls can be passed directly.\r\n"
                + "' Dates are compared by whole days. orderBy is a list of fields for ORDER BY; do not pass user input.\r\n"
                + $"Public Function Search{id}(ByVal db As DAO.Database{string.Concat(arguments.Select((argument, i) => ", " + (i % 5 == 4 ? "_\r\n        " : "") + argument))}) As Collection\r\n"
                + $"    Dim items As Collection\r\n    Dim item As cls{id}\r\n    Dim parameterList As String\r\n    Dim criteria As String\r\n    Dim sql As String\r\n    Dim qdf As DAO.QueryDef\r\n    Dim rs As DAO.Recordset\r\n"
                + body
                + $"    sql = \"SELECT * FROM [{Quoted(table.Name)}]\"\r\n    If Len(criteria) > 0 Then sql = sql & \" WHERE \" & Mid$(criteria, 6)\r\n    If Len(parameterList) > 0 Then sql = \"PARAMETERS \" & Mid$(parameterList, 3) & \"; \" & sql\r\n"
                + "    If Len(orderBy) > 0 Then sql = sql & \" ORDER BY \" & orderBy\r\n    Set qdf = db.CreateQueryDef(\"\", sql)\r\n"
                + values
                + "    Set rs = qdf.OpenRecordset(dbOpenSnapshot)\r\n" + Collect(id) + $"    Set Search{id} = items\r\nEnd Function\r\n\r\n"
                + "Private Function HasValue(ByVal value As Variant) As Boolean\r\n    If Not IsError(value) Then HasValue = Len(value & \"\") > 0\r\nEnd Function\r\n"
                + (fields.Any(field => field.Match == SearchMatch.Contains || field.Match == SearchMatch.StartsWith)
                    ? "\r\n' Wildcards in the searched text are ordinary characters.\r\nPrivate Function LikeText(ByVal value As Variant) As String\r\n"
                        + "    LikeText = Replace(Replace(Replace(Replace(CStr(value), \"[\", \"[[]\"), \"*\", \"[*]\"), \"?\", \"[?]\"), \"#\", \"[#]\")\r\nEnd Function\r\n"
                    : string.Empty);
        }

        private static string SqlType(DbField field)
        {
            switch (field.Type)
            {
                case 1: return "Bit";
                case 2: return "Byte";
                case 3: return "Short";
                case 5: return "Currency";
                case 6: return "IEEESingle";
                case 7: case 16: return "IEEEDouble"; // a BigInt field matches neither a Decimal nor an undeclared parameter
                case 8: return "DateTime";
                case 10: case 18: return "Text(255)";
                case 12: return "LongText";
                case 15: return "Guid";
                case 19: case 20: return null; // not possible in a PARAMETERS clause; the parameter takes the field's type
                default: return "Long";
            }
        }

        public static string Enum(string name, IEnumerable<(int Value, string Text)> rows)
        {
            var used = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            var code = new StringBuilder($"Public Enum {Identifier(name)}\r\n");
            foreach (var (value, text) in rows)
            {
                var id = Identifier(name) + "_" + Identifier(text);
                var unique = id;
                for (var i = 2; !used.Add(unique); i++) unique = id + i;
                code.Append($"    {unique} = {value}\r\n");
            }
            return code.Append("End Enum\r\n").ToString();
        }
    }
}
