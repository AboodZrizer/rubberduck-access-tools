using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using System.Text;
using System.Text.RegularExpressions;

namespace Rubberduck.CodeTools
{
    public enum ContextItemKind { Button, Menu, Standard }

    /// <summary>An entry of a right-click menu: a button for a procedure, a submenu, or a command of Access.</summary>
    public sealed class ContextItem
    {
        public ContextItemKind Kind { get; set; }
        public string Caption { get; set; } = string.Empty;
        /// <summary>The number of an Office icon (0: none), or the number of the command of Access.</summary>
        public int Number { get; set; }
        public bool BeginGroup { get; set; }
        /// <summary>"Module.Procedure" or "Procedure".</summary>
        public string Procedure { get; set; } = string.Empty;
        public List<ContextItem> Items { get; } = new List<ContextItem>();

        public override string ToString() => (BeginGroup ? "— " : string.Empty) + (Caption.Length == 0 ? "(no caption)" : Caption);
    }

    public sealed class ContextMenuModel
    {
        public string Name { get; set; } = string.Empty;
        public List<ContextItem> Items { get; } = new List<ContextItem>();

        public IEnumerable<ContextItem> All()
        {
            IEnumerable<ContextItem> Of(IEnumerable<ContextItem> items) => items.SelectMany(item => new[] { item }.Concat(Of(item.Items)));
            return Of(Items);
        }
    }

    /// <summary>A public procedure of a standard module.</summary>
    public sealed class LinkTarget
    {
        public string Module { get; set; }
        public string Name { get; set; }
        public string Kind { get; set; }
        public int Required { get; set; }
        public int Total { get; set; }
        public string FullName => Module + "." + Name;

        public static IEnumerable<LinkTarget> In(string module, IReadOnlyList<string> lines) =>
            VbaCode.Procedures(lines).Where(p => p.Kind != "Property" && !Regex.IsMatch(p.Declaration, @"^\s*(?:Private|Friend)\b", RegexOptions.IgnoreCase)).Select(p =>
            {
                var parameters = p.Parameters.Length == 0 ? new string[0] : Headers.SplitParameters(p.Parameters).ToArray();
                return new LinkTarget { Module = module, Name = p.Name, Kind = p.Kind, Total = parameters.Length, Required = parameters.Count(x => !Regex.IsMatch(x, @"^\s*(?:Optional|ParamArray)\b", RegexOptions.IgnoreCase)) };
            });

        /// <summary>The procedure with this name; null when there is none or several modules have one.</summary>
        public static LinkTarget Find(IEnumerable<LinkTarget> all, string name)
        {
            var found = all.Where(t => string.Equals(t.FullName, name, StringComparison.OrdinalIgnoreCase) || string.Equals(t.Name, name, StringComparison.OrdinalIgnoreCase)).Take(2).ToList();
            return found.Count == 1 ? found[0] : null;
        }

        public static bool IsName(string name) => Regex.IsMatch(name ?? string.Empty, @"^[A-Za-z]\w*(?:\.[A-Za-z]\w*)?$");
    }

    /// <summary>
    /// The module with the right-click menus. It is their only storage: the menus are read from its comments, the procedures
    /// from its wrapper functions, so that renaming a procedure in the code is not lost. Users of the database need no Rubberduck.
    /// </summary>
    public static class ContextMenuCode
    {
        public const string ModuleName = "mod_ContextMenus";
        public const string Create = "CreateContextMenus";
        private const string Mark = "'RD ";

        public static readonly IReadOnlyList<(string Caption, int Id)> StandardCommands = new[]
        {
            ("Cut", 21), ("Copy", 19), ("Paste", 22), ("Undo", 128), ("Sort Ascending", 210), ("Sort Descending", 211), ("Filter By Selection", 640), ("Filter Excluding Selection", 3017),
            ("Remove Filter/Sort", 605), ("Find", 141), ("New Record", 539), ("Delete Record", 644), ("Save", 3), ("Print", 4), ("Close", 106)
        };

        public static readonly IReadOnlyList<(string Caption, int Id)> Icons = new[]
        {
            ("No icon", 0), ("Save", 3), ("Print", 4), ("Print preview", 109), ("Copy", 19), ("Cut", 21), ("Paste", 22), ("Open", 23), ("New", 18), ("Delete", 478), ("Find", 141),
            ("Undo", 128), ("Sort ascending", 210), ("Sort descending", 211), ("Help", 984), ("Close", 106), ("Mail", 24), ("Filter", 640), ("Remove filter", 605), ("Refresh", 459), ("Properties", 222), ("Check", 1087), ("Calculator", 283), ("Calendar", 125), ("Lock", 225), ("Person", 607)
        };

        private static string Escape(string text) => Regex.Replace(text ?? string.Empty, @"[^ -$&-{}~]", m => "%" + ((int)m.Value[0]).ToString("X4"));
        private static string Unescape(string text) => Regex.Replace(text, "%([0-9A-F]{4})", m => ((char)Convert.ToInt32(m.Groups[1].Value, 16)).ToString());

        /// <summary>A text as a VBA expression; characters outside of ASCII as ChrW, because a VBA module only keeps those of the system's code page.</summary>
        public static string Literal(string text)
        {
            var parts = Regex.Matches(text ?? string.Empty, "[ -~]+|[^ -~]").Cast<Match>().Select(m => m.Value[0] >= ' ' && m.Value[0] <= '~' ? "\"" + m.Value.Replace("\"", "\"\"") + "\"" : $"ChrW({(int)m.Value[0]})").ToList();
            // A line of VBA may be continued 24 times; long texts are put together in steps of one line.
            return parts.Count == 0 ? "\"\"" : string.Join(" & ", parts);
        }

        public static string Generate(IReadOnlyList<ContextMenuModel> menus)
        {
            var text = new StringBuilder();
            var wrappers = new StringBuilder();
            void Line(string line = "") => text.Append(line + "\r\n");
            Line("'@IgnoreModule ProcedureNotUsed, FunctionReturnValueNotUsed, NonReturningFunction, ImplicitPublicMember");
            Line("Option Compare Database");
            Line("Option Explicit");
            Line("'Right-click menus, made by Rubberduck > Access and Data > Menus and Ribbon. Change them there: this module is written anew.");
            for (var m = 0; m < menus.Count; m++)
            {
                Line($"{Mark}menu|{Escape(menus[m].Name)}");
                var number = 0;
                void Describe(IEnumerable<ContextItem> items, int level)
                {
                    foreach (var item in items)
                    {
                        Line($"{Mark}{level}|{item.Kind}|{item.Number}|{(item.BeginGroup ? 1 : 0)}|{(item.Kind == ContextItemKind.Button ? $"ContextMenu{m + 1}_{++number}" : "")}|{Escape(item.Caption)}");
                        Describe(item.Items, level + 1);
                    }
                }
                Describe(menus[m].Items, 0);
            }
            Line();
            Line("'@Description \"Makes the right-click menus again. Access keeps them in the database, so this is only needed after the code was imported into another one.\"");
            Line($"Public Sub {Create}()");
            for (var m = 0; m < menus.Count; m++) Line($"    MakeMenu{m + 1}");
            Line("End Sub");
            for (var m = 0; m < menus.Count; m++)
            {
                var number = 0;
                Line();
                Line($"Private Sub MakeMenu{m + 1}()");
                Line($"    Dim levels(0 To {Depth(menus[m].Items)}) As Object, item As Object");
                Line($"    Set levels(0) = NewMenu({Literal(menus[m].Name)})");
                void Make(IEnumerable<ContextItem> items, int level)
                {
                    foreach (var item in items)
                    {
                        var add = item.Kind == ContextItemKind.Menu ? "10" : item.Kind == ContextItemKind.Standard ? "1, " + item.Number.ToString(CultureInfo.InvariantCulture) : "1";
                        Line($"    Set item = levels({level}).Controls.Add({add})");
                        if (item.Kind != ContextItemKind.Standard)
                        {
                            var caption = Literal(item.Caption);
                            Line("    item.Caption = " + (caption.Length < 900 ? caption : Literal(item.Caption.Substring(0, Math.Min(60, item.Caption.Length)))));
                        }
                        if (item.BeginGroup) Line("    item.BeginGroup = True");
                        if (item.Kind == ContextItemKind.Menu)
                        {
                            Line($"    Set levels({level + 1}) = item");
                            Make(item.Items, level + 1);
                        }
                        else if (item.Kind == ContextItemKind.Button)
                        {
                            var name = $"ContextMenu{m + 1}_{++number}";
                            if (item.Number > 0) Line($"    item.FaceId = {item.Number}");
                            if (item.Procedure.Length == 0) continue;
                            Line($"    item.OnAction = \"={name}()\"");
                            wrappers.Append($"\r\nPublic Function {name}()\r\n    On Error GoTo Failed\r\n    {item.Procedure}\r\n    Exit Function\r\nFailed:\r\n    MsgBox Err.Description, vbExclamation\r\nEnd Function\r\n");
                        }
                    }
                }
                Make(menus[m].Items, 0);
                Line("End Sub");
            }
            Line();
            Line("Private Function NewMenu(ByVal menuName As String) As Object");
            Line("    Dim bar As Object");
            Line("    For Each bar In CommandBars");
            Line("        If bar.Name = menuName And Not bar.BuiltIn Then bar.Delete: Exit For");
            Line("    Next");
            Line("    Set NewMenu = CommandBars.Add(menuName, 5, False, False)");
            Line("End Function");
            return text.Append(wrappers).ToString();
        }

        private static int Depth(IReadOnlyCollection<ContextItem> items) => items.Count == 0 ? 0 : items.Max(item => item.Kind == ContextItemKind.Menu ? 1 + Depth(item.Items) : 0);

        public static List<ContextMenuModel> Parse(IReadOnlyList<string> lines)
        {
            var menus = new List<ContextMenuModel>();
            var procedures = VbaCode.Procedures(lines).ToDictionary(p => p.Name, p => p, StringComparer.OrdinalIgnoreCase);
            var levels = new List<List<ContextItem>>();
            foreach (var parts in lines.Where(line => line.StartsWith(Mark)).Select(line => line.Substring(Mark.Length).Split('|')))
            {
                if (parts[0] == "menu" && parts.Length == 2)
                {
                    menus.Add(new ContextMenuModel { Name = Unescape(parts[1]) });
                    levels = new List<List<ContextItem>> { menus.Last().Items };
                }
                else if (parts.Length == 6 && int.TryParse(parts[0], out var level) && level < levels.Count && Enum.TryParse(parts[1], out ContextItemKind kind) && int.TryParse(parts[2], out var number))
                {
                    var item = new ContextItem { Kind = kind, Number = number, BeginGroup = parts[3] == "1", Caption = Unescape(parts[5]) };
                    if (procedures.TryGetValue(parts[4], out var wrapper)) item.Procedure = lines.Skip(wrapper.BodyStart).Take(wrapper.Last - wrapper.BodyStart).Select(l => l.Trim()).FirstOrDefault(l => l.Length > 0 && !l.StartsWith("On Error")) ?? string.Empty;
                    levels[level].Add(item);
                    levels.RemoveRange(level + 1, levels.Count - level - 1);
                    levels.Add(item.Items);
                }
                else
                {
                    throw new InvalidOperationException($"{ModuleName} was changed by hand and cannot be read: {string.Join("|", parts)}");
                }
            }
            return menus;
        }

        public static IReadOnlyList<string> Problems(IReadOnlyList<ContextMenuModel> menus, IReadOnlyList<LinkTarget> targets)
        {
            var problems = new List<string>();
            foreach (var menu in menus)
            {
                if (menu.Name.Trim().Length == 0) problems.Add("A menu has no name.");
                if (menus.Count(other => string.Equals(other.Name, menu.Name, StringComparison.OrdinalIgnoreCase)) > 1) problems.Add($"Two menus are named '{menu.Name}'.");
                if (menu.Items.Count == 0) problems.Add($"{menu.Name}: the menu is empty.");
                foreach (var item in menu.All())
                {
                    var name = $"{menu.Name} > {item.Caption}";
                    if (item.Caption.Trim().Length == 0) problems.Add($"{menu.Name}: an item has no caption.");
                    if (item.Caption.Length > 60) problems.Add($"{name}: the caption is longer than 60 characters.");
                    if (item.Kind == ContextItemKind.Menu && item.Items.Count == 0) problems.Add($"{name}: the submenu is empty.");
                    if (item.Kind != ContextItemKind.Button) continue;
                    var target = LinkTarget.Find(targets, item.Procedure);
                    if (item.Procedure.Length == 0) problems.Add($"{name}: choose a procedure.");
                    else if (!LinkTarget.IsName(item.Procedure)) problems.Add($"{name}: '{item.Procedure}' is not the name of a procedure.");
                    else if (target == null && targets.Any(t => string.Equals(t.Name, item.Procedure, StringComparison.OrdinalIgnoreCase))) problems.Add($"{name}: several modules have '{item.Procedure}'. Write Module.Procedure.");
                    else if (target != null && target.Required > 0) problems.Add($"{name}: '{item.Procedure}' needs arguments; a menu cannot give them.");
                }
            }
            return problems;
        }

        /// <summary>Linked procedures that do not exist yet.</summary>
        public static IReadOnlyList<string> Missing(IEnumerable<ContextMenuModel> menus, IReadOnlyList<LinkTarget> targets) =>
            menus.SelectMany(menu => menu.All()).Where(item => item.Kind == ContextItemKind.Button && LinkTarget.IsName(item.Procedure) && LinkTarget.Find(targets, item.Procedure) == null)
                .Select(item => item.Procedure).Distinct(StringComparer.OrdinalIgnoreCase).ToList();
    }
}
