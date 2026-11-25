using System;
using System.Collections.Generic;
using System.Drawing;
using System.IO.Abstractions;
using System.Linq;
using System.Runtime.InteropServices;
using System.Text;
using System.Windows.Forms;
using NLog;
using Rubberduck.CodeAnalysis.Settings;
using Rubberduck.Parsing.Symbols;
using Rubberduck.Parsing.VBA;
using Rubberduck.Resources;
using Rubberduck.UI.Command;
using Rubberduck.VBEditor;
using Rubberduck.VBEditor.SafeComWrappers;
using Rubberduck.VBEditor.SafeComWrappers.Abstract;
using Timer = System.Windows.Forms.Timer;

namespace Rubberduck.CodeTools
{
    public sealed class CodeTool
    {
        public CodeTool(string group, string title, Action run)
        {
            Group = group;
            Title = title;
            Run = run;
        }

        public string Group { get; }
        public string Title { get; }
        public Action Run { get; }
    }

    /// <summary>A group of tools shown in the Rubberduck tools menu (Editing toolbar and Rubberduck menu).</summary>
    public interface ICodeToolSet
    {
        IEnumerable<CodeTool> Tools();
    }

    /// <summary>Reads and changes the active module as lines; only the lines that differ are replaced.</summary>
    public sealed class ActiveModuleEditor
    {
        private readonly IVBE _vbe;

        public ActiveModuleEditor(IVBE vbe)
        {
            _vbe = vbe;
        }

        /// <summary>Runs an edit on (lines, caret line 0-based, module name); returns false without an active module.</summary>
        public bool Edit(Func<IReadOnlyList<string>, int, QualifiedModuleName, IReadOnlyList<string>> edit)
        {
            using (var pane = _vbe.ActiveCodePane)
            {
                if (pane == null || pane.IsWrappingNullReference)
                {
                    return false;
                }
                var selection = pane.Selection;
                var top = pane.TopLine;
                using (var module = pane.CodeModule)
                {
                    var before = Read(module);
                    var after = edit(before, selection.StartLine - 1, pane.QualifiedModuleName);
                    Replace(module, before, after);
                }
                pane.Selection = selection;
                pane.TopLine = top;
                return true;
            }
        }

        public static string[] Read(ICodeModule module)
        {
            var count = module.CountOfLines;
            return count == 0 ? new string[0] : VbaCode.Split(module.GetLines(1, count));
        }

        public static void Replace(ICodeModule module, IReadOnlyList<string> before, IReadOnlyList<string> after)
        {
            int prefix = 0, suffix = 0;
            while (prefix < before.Count && prefix < after.Count && before[prefix] == after[prefix]) prefix++;
            while (suffix < before.Count - prefix && suffix < after.Count - prefix && before[before.Count - 1 - suffix] == after[after.Count - 1 - suffix]) suffix++;
            var removed = before.Count - prefix - suffix;
            var added = after.Skip(prefix).Take(after.Count - prefix - suffix).ToList();
            if (removed > 0)
            {
                module.DeleteLines(prefix + 1, removed);
            }
            if (added.Count > 0)
            {
                module.InsertLines(prefix + 1, VbaCode.Join(added));
            }
        }
    }

    /// <summary>Goes to places in the code and remembers visited ones for Back and Forward.</summary>
    public sealed class CodeNavigation : IDisposable
    {
        private static readonly Logger Logger = LogManager.GetCurrentClassLogger();
        private readonly IVBE _vbe;
        private readonly Timer _timer = new Timer { Interval = 800 };
        private readonly NavigationHistory<(QualifiedModuleName Module, Selection Selection)> _history =
            new NavigationHistory<(QualifiedModuleName Module, Selection Selection)>((a, b) => a.Module.Equals(b.Module) && Math.Abs(a.Selection.StartLine - b.Selection.StartLine) < 10);

        public CodeNavigation(IVBE vbe)
        {
            _vbe = vbe;
            _timer.Tick += (s, e) => Sample();
            _timer.Start();
        }

        private void Sample()
        {
            try
            {
                using (var pane = _vbe.ActiveCodePane)
                {
                    if (pane != null && !pane.IsWrappingNullReference)
                    {
                        _history.Visit((pane.QualifiedModuleName, pane.Selection));
                    }
                }
            }
            catch (COMException)
            {
                // the pane was just closed, or the host is busy: next time
            }
        }

        public void GoTo(QualifiedModuleName module, Selection selection)
        {
            Sample();
            Show(module, selection);
            Sample();
        }

        // Through the VBE rather than the parser, so that it also works before the first parse.
        private IVBComponent Component(QualifiedModuleName module)
        {
            using (var projects = _vbe.VBProjects)
            {
                foreach (var project in projects)
                {
                    using (project)
                    {
                        if (project.ProjectId != module.ProjectId)
                        {
                            continue;
                        }
                        using (var components = project.VBComponents)
                        {
                            return components[module.ComponentName];
                        }
                    }
                }
            }
            return null;
        }

        private bool Show(QualifiedModuleName module, Selection selection)
        {
            try
            {
                using (var component = Component(module))
                using (var code = component?.CodeModule)
                using (var pane = code?.CodePane)
                {
                    if (pane == null)
                    {
                        return false;
                    }
                    pane.Show();
                    var line = Math.Max(1, Math.Min(selection.StartLine, code.CountOfLines));
                    pane.Selection = new Selection(line, selection.StartColumn, line, selection.StartLine == selection.EndLine ? selection.EndColumn : selection.StartColumn);
                    pane.TopLine = Math.Max(1, line - pane.CountOfVisibleLines / 3);
                }
                return true;
            }
            catch (COMException exception)
            {
                Logger.Debug(exception, "Navigation failed.");
                return false;
            }
        }

        public void Back()
        {
            Sample();
            while (_history.CanGoBack)
            {
                var place = _history.Back();
                if (Show(place.Module, place.Selection)) return;
            }
        }

        public void Forward()
        {
            while (_history.CanGoForward)
            {
                var place = _history.Forward();
                if (Show(place.Module, place.Selection)) return;
            }
        }

        public void Dispose() => _timer.Dispose();
    }

    [ComVisible(false)]
    public class NavigateBackCommand : CommandBase
    {
        private readonly CodeNavigation _navigation;
        public NavigateBackCommand(CodeNavigation navigation) { _navigation = navigation; }
        protected override void OnExecute(object parameter) => _navigation.Back();
    }

    [ComVisible(false)]
    public class NavigateForwardCommand : CommandBase
    {
        private readonly CodeNavigation _navigation;
        public NavigateForwardCommand(CodeNavigation navigation) { _navigation = navigation; }
        protected override void OnExecute(object parameter) => _navigation.Forward();
    }

    [ComVisible(false)]
    public class SearchSymbolsCommand : CommandBase
    {
        private readonly RubberduckParserState _state;
        private readonly CodeNavigation _navigation;

        public SearchSymbolsCommand(RubberduckParserState state, CodeNavigation navigation)
        {
            _state = state;
            _navigation = navigation;
        }

        protected override void OnExecute(object parameter)
        {
            var declarations = _state.AllUserDeclarations
                .Where(d => !d.DeclarationType.HasFlag(DeclarationType.Project) && !string.IsNullOrEmpty(d.IdentifierName) && d.DeclarationType != DeclarationType.LineLabel)
                .ToList();
            if (declarations.Count == 0)
            {
                _state.OnParseRequested(this);
                MessageBox.Show("The project is being parsed. Search again when Rubberduck is ready.", "Rubberduck - Search Symbols");
                return;
            }
            using (var form = new SymbolSearchForm(declarations))
            {
                if (form.ShowDialog() == DialogResult.OK && form.Selected is Declaration selected)
                {
                    _navigation.GoTo(selected.QualifiedName.QualifiedModuleName, selected.Selection);
                }
            }
        }
    }

    internal static class CodeToolRunner
    {
        /// <summary>After a tool ran; the menus check whether their content changed.</summary>
        public static event Action ToolRan;

        private static readonly Logger Logger = LogManager.GetCurrentClassLogger();

        public static void Later(Action action)
        {
            var timer = new Timer { Interval = 100 };
            timer.Tick += (s, e) =>
            {
                timer.Dispose();
                action();
            };
            timer.Start();
        }

        public static void Run(CodeTool tool)
        {
            // After the menu closed: tools may show dialogs or change the code.
            Later(() =>
            {
                try
                {
                    tool.Run();
                    ToolRan?.Invoke();
                }
                catch (Exception exception)
                {
                    Logger.Error(exception, $"The tool '{tool.Title}' failed.");
                    MessageBox.Show((exception.InnerException ?? exception).Message, "Rubberduck - " + tool.Title, MessageBoxButtons.OK, MessageBoxIcon.Warning);
                }
            });
        }
    }

    public sealed class EditingToolSet : ICodeToolSet
    {
        private readonly IVBE _vbe;
        private readonly IFileSystem _files;
        private readonly ActiveModuleEditor _editor;

        public EditingToolSet(IVBE vbe, IFileSystem files)
        {
            _vbe = vbe;
            _files = files;
            _editor = new ActiveModuleEditor(vbe);
        }

        private string Folder => _files.Path.Combine(ApplicationConstants.RUBBERDUCK_FOLDER_PATH, "CodeTools");

        private string Template(string name, string content)
        {
            var path = _files.Path.Combine(Folder, name);
            if (!_files.File.Exists(path))
            {
                _files.Directory.CreateDirectory(Folder);
                _files.File.WriteAllText(path, content);
            }
            return _files.File.ReadAllText(path).TrimEnd('\r', '\n');
        }

        private string ErrorTemplate() => Template("ErrorHandler.txt", ErrorHandlers.DefaultTemplate);
        private string HeaderTemplate() => Template("ProcedureHeader.txt", Headers.DefaultTemplate);

        private void EachProcedure(bool wholeModule, Func<IReadOnlyList<string>, VbaProcedure, QualifiedModuleName, IReadOnlyList<string>> edit) =>
            _editor.Edit((lines, caret, module) =>
            {
                var procedures = wholeModule ? VbaCode.Procedures(lines).Reverse().ToList() : new[] { VbaCode.ProcedureAt(lines, caret) }.Where(p => p != null).ToList();
                return procedures.Aggregate(lines, (current, procedure) => edit(current, procedure, module));
            });

        public IEnumerable<CodeTool> Tools()
        {
            foreach (var module in new[] { false, true })
            {
                var where = module ? "All Procedures of Module" : "Procedure";
                yield return new CodeTool("Error Handler", "Insert in " + where, () => EachProcedure(module, (l, p, m) => ErrorHandlers.Insert(l, p, m.ComponentName, ErrorTemplate(), m.ProjectName)));
                yield return new CodeTool("Error Handler", "Remove from " + where, () => EachProcedure(module, (l, p, m) => ErrorHandlers.Remove(l, p, m.ComponentName, ErrorTemplate(), m.ProjectName)));
                yield return new CodeTool("Line Numbers", "Add to " + where, () => EachProcedure(module, (l, p, m) => LineNumbering.Add(l, p)));
                yield return new CodeTool("Line Numbers", "Remove from " + where, () => EachProcedure(module, (l, p, m) => LineNumbering.Remove(l, p)));
                yield return new CodeTool("Headers", "Insert for " + where, () => EachProcedure(module, (l, p, m) => InsertHeader(l, p, m)));
            }
            yield return new CodeTool("Error Handler", "Edit Template...", () => EditTemplate("Error Handler Template", "ErrorHandler.txt", ErrorTemplate(), ErrorHandlers.DefaultTemplate, TemplateWords.ErrorHandler, PreviewError, TemplateWords.ErrorHandlerProblem));
            yield return new CodeTool("Headers", "Edit Template...", () => EditTemplate("Header Template", "ProcedureHeader.txt", HeaderTemplate(), Headers.DefaultTemplate, TemplateWords.Header, PreviewHeader, null));

            foreach (var (title, path) in SnippetFiles())
            {
                yield return new CodeTool("Snippets", title, () => InsertSnippet(_files.File.ReadAllText(path)));
            }
            foreach (var standard in Snippets.Standard)
            {
                yield return new CodeTool("Snippets", $"Built-in: {standard.Key} (Tab)", () => InsertSnippet(standard.Value));
            }
            yield return new CodeTool("Snippets", "Save Selection as Snippet...", SaveSnippet);
            yield return new CodeTool("Snippets", "New Snippet...", () => EditSnippet("Dim ${name:value} As String\r\n$CURSOR$", string.Empty));
            yield return new CodeTool("Snippets", "Edit Snippet...", ChooseSnippet);
            yield return new CodeTool("Snippets", "Open Personal Folder", () => OpenFolder(PersonalSnippets()));
            yield return new CodeTool("Snippets", "Set Team Folder...", SetTeamFolder);
        }

        private IReadOnlyList<string> InsertHeader(IReadOnlyList<string> lines, VbaProcedure procedure, QualifiedModuleName module)
        {
            // A comment directly above (also an annotation) means there already is a header.
            if (procedure.First > 0 && lines[procedure.First - 1].TrimStart().StartsWith("'"))
            {
                return lines;
            }
            var header = VbaCode.Split(Headers.For(procedure, module.ComponentName, Environment.UserName, DateTime.Now, HeaderTemplate(), module.ProjectName));
            return lines.Take(procedure.First).Concat(header).Concat(lines.Skip(procedure.First)).ToList();
        }

        private static void OpenFolder(string path) => System.Diagnostics.Process.Start("explorer.exe", "\"" + path + "\"");

        private string PersonalSnippets()
        {
            var folder = _files.Path.Combine(ApplicationConstants.RUBBERDUCK_FOLDER_PATH, "Snippets");
            if (!_files.Directory.Exists(folder))
            {
                _files.Directory.CreateDirectory(folder);
                _files.File.WriteAllText(_files.Path.Combine(folder, "Recordset loop.snippet"),
                    "Dim rs As DAO.Recordset\r\nSet rs = CurrentDb.OpenRecordset(\"${table:TableName}\", dbOpenSnapshot)\r\nDo Until rs.EOF\r\n    $CURSOR$\r\n    rs.MoveNext\r\nLoop\r\nrs.Close");
            }
            return folder;
        }

        private string TeamFile => _files.Path.Combine(Folder, "TeamSnippetsFolder.txt");
        private string TeamSnippets() => _files.File.Exists(TeamFile) ? _files.File.ReadAllText(TeamFile).Trim() : string.Empty;

        private IEnumerable<(string Title, string Path)> SnippetFiles()
        {
            var folders = new[] { (Prefix: string.Empty, Path: PersonalSnippets()), (Prefix: "Team: ", Path: TeamSnippets()) };
            return folders.Where(folder => folder.Path.Length > 0 && _files.Directory.Exists(folder.Path))
                .SelectMany(folder => _files.Directory.GetFiles(folder.Path, "*.snippet").OrderBy(file => file)
                    .Select(file => (folder.Prefix + _files.Path.GetFileNameWithoutExtension(file), file)));
        }

        /// <summary>The snippet for a shortcut: its $SHORTCUT line, or its file name; null if there is none.</summary>
        internal string ByShortcut(string word)
        {
            var files = SnippetFiles().Select(file => (file.Title, Text: _files.File.ReadAllText(file.Path))).ToList();
            var match = files.FirstOrDefault(file => string.Equals(Snippets.Shortcut(file.Text), word, StringComparison.OrdinalIgnoreCase)).Text
                ?? files.FirstOrDefault(file => string.Equals(file.Title.Replace("Team: ", string.Empty), word, StringComparison.OrdinalIgnoreCase)).Text;
            return match ?? (Snippets.Standard.TryGetValue(word, out var standard) ? standard : null);
        }

        internal IReadOnlyDictionary<string, string> SnippetValues(QualifiedModuleName module, IReadOnlyList<string> lines, int line)
        {
            var values = new Dictionary<string, string>
            {
                ["user"] = Environment.UserName, ["module"] = module.ComponentName, ["project"] = module.ProjectName,
                ["procedure"] = VbaCode.ProcedureAt(lines, line)?.Name ?? string.Empty
            };
            TemplateWords.AddTime(values, DateTime.Now);
            return values;
        }

        private void InsertSnippet(string snippet)
        {
            var parameters = Snippets.Parameters(snippet);
            var values = new Dictionary<string, string> { ["user"] = Environment.UserName };
            TemplateWords.AddTime(values, DateTime.Now);
            snippet = TemplateWords.FillTime(snippet, DateTime.Now);
            if (parameters.Count > 0)
            {
                var answers = PromptForm.Ask("Insert Snippet", parameters.Select(p => new PromptField(p.Name, p.Default)).ToArray());
                if (answers == null)
                {
                    return;
                }
                for (var i = 0; i < parameters.Count; i++)
                {
                    values[parameters[i].Name] = answers[i];
                }
            }
            (int Line, int Column) cursor = (-1, 0);
            _editor.Edit((lines, caret, module) =>
            {
                values["module"] = module.ComponentName;
                values["project"] = module.ProjectName;
                values["procedure"] = VbaCode.ProcedureAt(lines, caret)?.Name ?? string.Empty;
                var current = caret < lines.Count ? lines[caret] : string.Empty;
                var indent = current.Substring(0, current.Length - current.TrimStart().Length);
                var (text, line, column) = Snippets.Expand(snippet.TrimEnd('\r', '\n'), values, indent);
                var blank = string.IsNullOrWhiteSpace(current) && caret < lines.Count;
                cursor = line < 0 ? (-1, 0) : (caret + line + 1, column + 1);
                return lines.Take(caret).Concat(text).Concat(lines.Skip(caret + (blank ? 1 : 0))).ToList();
            });
            if (cursor.Line > 0)
            {
                using (var pane = _vbe.ActiveCodePane)
                {
                    pane.Selection = new Selection(cursor.Line, cursor.Column, cursor.Line, cursor.Column);
                }
            }
        }

        private void SaveSnippet()
        {
            using (var pane = _vbe.ActiveCodePane)
            {
                if (pane == null || pane.IsWrappingNullReference)
                {
                    return;
                }
                string text;
                using (var module = pane.CodeModule)
                {
                    var selection = pane.Selection;
                    text = module.GetLines(selection.StartLine, selection.EndLine - selection.StartLine + 1);
                }
                EditSnippet(text, string.Empty);
            }
        }

        private void EditSnippet(string text, string name)
        {
            var edited = TemplateForm.Edit("Snippet", text, null, TemplateWords.Snippet, PreviewSnippet);
            if (edited == null)
            {
                return;
            }
            var answer = PromptForm.Ask("Save Snippet", ("Name", name));
            if (!string.IsNullOrWhiteSpace(answer?[0]))
            {
                _files.File.WriteAllText(_files.Path.Combine(PersonalSnippets(), AccessObjectText.FileName(answer[0].Trim()) + ".snippet"), edited);
            }
        }

        private void ChooseSnippet()
        {
            var files = SnippetFiles().Where(file => !file.Title.StartsWith("Team: ")).ToList();
            var answer = PromptForm.Ask("Edit Snippet", PromptField.Choice("Snippet", files.Select(file => file.Title)));
            if (answer != null)
            {
                EditSnippet(_files.File.ReadAllText(files.First(file => file.Title == answer[0]).Path), answer[0]);
            }
        }

        private void EditTemplate(string title, string file, string template, string standard, IReadOnlyList<TemplateWord> words, Func<string, string> preview, Func<string, string> problem)
        {
            var edited = TemplateForm.Edit(title, template, standard, words, preview, problem);
            if (edited != null)
            {
                _files.File.WriteAllText(_files.Path.Combine(Folder, file), edited);
            }
        }

        private static readonly string[] Sample = { "Public Function GetPrice(ByVal itemId As Long, Optional ByVal discount As Double) As Currency", "    GetPrice = 10", "End Function" };

        private static string PreviewError(string template) =>
            VbaCode.Join(ErrorHandlers.Insert(Sample, VbaCode.Procedures(Sample)[0], "Module1", template, "MyProject"));

        private static string PreviewHeader(string template) =>
            Headers.For(VbaCode.Procedures(Sample)[0], "Module1", Environment.UserName, DateTime.Now, template.TrimEnd('\r', '\n'), "MyProject") + "\r\n" + VbaCode.Join(Sample);

        private static string PreviewSnippet(string snippet)
        {
            var values = TemplateWords.Values(VbaCode.Procedures(Sample)[0], "Module1", "MyProject", Environment.UserName, DateTime.Now);
            return VbaCode.Join(Snippets.Expand(TemplateWords.FillTime(snippet, DateTime.Now), values, string.Empty).Lines);
        }

        private void SetTeamFolder()
        {
            var folder = AccessToolSet.AskFolder("Folder with your team's snippets");
            if (folder != null)
            {
                _files.Directory.CreateDirectory(Folder);
                _files.File.WriteAllText(TeamFile, folder);
            }
        }
    }

    internal sealed class AnalysisToolSet : ICodeToolSet
    {
        private readonly IVBE _vbe;
        private readonly RubberduckParserState _state;
        private readonly CodeNavigation _navigation;

        public AnalysisToolSet(IVBE vbe, RubberduckParserState state, CodeNavigation navigation)
        {
            _vbe = vbe;
            _state = state;
            _navigation = navigation;
        }

        public IEnumerable<CodeTool> Tools()
        {
            yield return new CodeTool("Analysis", "Call Hierarchy of Procedure", ShowCallHierarchy);
            yield return new CodeTool("Analysis", "Module Dependencies and Cycles", ShowDependencies);
            yield return new CodeTool("Analysis", "Project Documentation (Markdown)", ShowDocumentation);
            yield return new CodeTool("Checks", "Inspection Options...", EditInspectionOptions);
        }

        private Declaration CurrentProcedure()
        {
            using (var pane = _vbe.ActiveCodePane)
            {
                if (pane == null || pane.IsWrappingNullReference)
                {
                    return null;
                }
                var module = pane.QualifiedModuleName;
                var line = pane.Selection.StartLine;
                return _state.AllUserDeclarations.OfType<ModuleBodyElementDeclaration>()
                    .FirstOrDefault(d => d.QualifiedName.QualifiedModuleName.Equals(module) && d.Context != null && d.Context.Start.Line <= line && line <= d.Context.Stop.Line);
            }
        }

        private void ShowCallHierarchy()
        {
            var root = CurrentProcedure();
            if (root == null)
            {
                MessageBox.Show("Put the caret in a parsed procedure first.", "Rubberduck");
                return;
            }
            var form = new TreeForm("Call Hierarchy - " + root.IdentifierName);
            form.AddRoot("Callers", () => Callers(root).Select(d => Node(d, Callers)));
            form.AddRoot("Calls", () => Callees(root).Select(d => Node(d, Callees)));
            form.Show();
        }

        private TreeForm.Item Node(Declaration declaration, Func<Declaration, IEnumerable<Declaration>> next) =>
            new TreeForm.Item($"{declaration.ComponentName}.{declaration.IdentifierName}", () => next(declaration).Select(d => Node(d, next)),
                () => _navigation.GoTo(declaration.QualifiedName.QualifiedModuleName, declaration.Selection));

        private static IEnumerable<Declaration> Callers(Declaration procedure) =>
            procedure.References.Select(reference => reference.ParentScoping).OfType<ModuleBodyElementDeclaration>()
                .Where(caller => !caller.Equals(procedure)).Distinct().OrderBy(d => d.ComponentName).ThenBy(d => d.IdentifierName);

        private IEnumerable<Declaration> Callees(Declaration procedure) =>
            _state.DeclarationFinder.IdentifierReferences(procedure.QualifiedName.QualifiedModuleName)
                .Where(reference => procedure.Equals(reference.ParentScoping) && reference.Declaration.IsUserDefined && !procedure.Equals(reference.Declaration))
                .Select(reference => reference.Declaration).OfType<ModuleBodyElementDeclaration>().Distinct()
                .OrderBy(d => d.ComponentName).ThenBy(d => d.IdentifierName);

        private Dictionary<QualifiedModuleName, IReadOnlyCollection<QualifiedModuleName>> Dependencies()
        {
            var modules = _state.AllUserDeclarations.OfType<ModuleDeclaration>().Select(d => d.QualifiedModuleName).Distinct().ToList();
            return modules.ToDictionary(module => module, module => (IReadOnlyCollection<QualifiedModuleName>)_state.DeclarationFinder.IdentifierReferences(module)
                .Where(reference => reference.Declaration.IsUserDefined && !(reference.Declaration is ProjectDeclaration))
                .Select(reference => reference.Declaration.QualifiedName.QualifiedModuleName)
                .Where(target => !target.Equals(module) && modules.Contains(target)).Distinct().ToList());
        }

        private void ShowDependencies()
        {
            var edges = Dependencies();
            var cycles = Cycles.Find(edges);
            var form = new TreeForm("Module Dependencies");
            form.AddRoot($"Circular dependencies ({cycles.Count})", () => cycles.Select(cycle => new TreeForm.Item(string.Join(" <-> ", cycle.Select(m => m.ComponentName).OrderBy(n => n)), null, null)));
            TreeForm.Item ModuleItem(QualifiedModuleName module, bool uses) => new TreeForm.Item(module.ComponentName,
                () => (uses ? edges[module] : edges.Where(e => e.Value.Contains(module)).Select(e => e.Key)).OrderBy(m => m.ComponentName).Select(m => ModuleItem(m, uses)),
                () => _navigation.GoTo(module, new Selection(1, 1)));
            form.AddRoot("Uses", () => edges.Keys.OrderBy(m => m.ComponentName).Select(m => ModuleItem(m, true)));
            form.AddRoot("Used by", () => edges.Keys.OrderBy(m => m.ComponentName).Select(m => ModuleItem(m, false)));
            form.Show();
        }

        private void ShowDocumentation()
        {
            var text = new StringBuilder();
            foreach (var module in _state.AllUserDeclarations.OfType<ModuleDeclaration>().OrderBy(d => d.ProjectName).ThenBy(d => d.IdentifierName))
            {
                text.Append($"## {module.IdentifierName} ({module.DeclarationType})\r\n\r\n{module.DescriptionString}\r\n\r\n");
                var members = module.Members.OfType<ModuleBodyElementDeclaration>().Where(m => m.Accessibility != Accessibility.Private).OrderBy(m => m.IdentifierName).ToList();
                if (members.Count > 0)
                {
                    text.Append("| Member | Kind | Returns | Description |\r\n|---|---|---|---|\r\n");
                    foreach (var member in members)
                    {
                        var parameters = string.Join(", ", member.Parameters.Select(p => $"{p.IdentifierName} As {p.AsTypeName}"));
                        text.Append($"| `{member.IdentifierName}({parameters})` | {member.DeclarationType} | {member.AsTypeName} | {member.DescriptionString} |\r\n");
                    }
                    text.Append("\r\n");
                }
            }
            new TextForm("Project Documentation", text.ToString(), "md").Show();
        }

        private static void EditInspectionOptions()
        {
            var options = InspectionOptions.Load(new FileSystem(), InspectionOptions.DefaultPath);
            using (var form = new ToolForm { Text = "Rubberduck - Inspection Options", Size = new Size(460, 420), StartPosition = FormStartPosition.CenterScreen, ShowInTaskbar = false })
            using (var grid = new PropertyGrid { Dock = DockStyle.Fill, SelectedObject = options })
            using (var buttons = new FlowLayoutPanel { Dock = DockStyle.Bottom, AutoSize = true, FlowDirection = FlowDirection.RightToLeft })
            {
                var ok = new Button { Text = "OK", DialogResult = DialogResult.OK };
                var cancel = new Button { Text = "Cancel", DialogResult = DialogResult.Cancel };
                buttons.Controls.AddRange(new Control[] { cancel, ok });
                form.Controls.Add(grid);
                form.Controls.Add(buttons);
                form.CancelButton = cancel;
                if (form.ShowDialog() == DialogResult.OK)
                {
                    options.Save();
                    InspectionOptions.Current = options;
                }
            }
        }
    }
}
