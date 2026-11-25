using System;
using System.Collections.Generic;
using System.Data;
using System.Drawing;
using System.IO.Abstractions;
using System.Linq;
using System.Runtime.InteropServices;
using System.Text;
using System.Text.RegularExpressions;
using System.Threading;
using System.Threading.Tasks;
using System.Windows.Forms;
using NLog;
using Rubberduck.AutoComplete;
using Rubberduck.CodeAnalysis.Inspections;
using Rubberduck.CodeAnalysis.QuickFixes;
using Rubberduck.Parsing.UIContext;
using Rubberduck.Parsing.VBA;
using Rubberduck.Resources;
using Rubberduck.UI.Progress;
using Rubberduck.VBEditor;
using Rubberduck.VBEditor.SafeComWrappers;
using Rubberduck.VBEditor.SafeComWrappers.Abstract;
using Timer = System.Windows.Forms.Timer;

namespace Rubberduck.CodeTools
{
    /// <summary>Shows differences; optionally with a button that applies them.</summary>
    internal sealed class DiffForm : ToolForm
    {
        private readonly RichTextBox _box = new RichTextBox { Dock = DockStyle.Fill, ReadOnly = true, WordWrap = false, Font = new Font("Consolas", 9.5f), BackColor = SystemColors.Window, DetectUrls = false, AccessibleName = "Differences" };

        public DiffForm(string title, string apply = null, string note = null)
        {
            Text = "Rubberduck - " + title;
            Size = new Size(900, 600);
            StartPosition = FormStartPosition.CenterScreen;
            ShowInTaskbar = apply == null;
            Controls.Add(_box);
            if (!string.IsNullOrEmpty(note)) Controls.Add(new TextBox { Text = note, Multiline = true, ReadOnly = true, ScrollBars = ScrollBars.Vertical, Dock = DockStyle.Bottom, Height = 90 });
            if (apply != null)
            {
                var ok = new Button { Text = apply, DialogResult = DialogResult.OK, AutoSize = true };
                var cancel = new Button { Text = "Cancel", DialogResult = DialogResult.Cancel };
                var buttons = new FlowLayoutPanel { Dock = DockStyle.Bottom, AutoSize = true, FlowDirection = FlowDirection.RightToLeft };
                buttons.Controls.AddRange(new Control[] { cancel, ok });
                Controls.Add(buttons);
                CancelButton = cancel;
            }
        }

        public DiffForm Fill(IReadOnlyList<string> before, IReadOnlyList<string> after)
        {
            Fill(_box, before, after);
            return this;
        }

        public static void Fill(RichTextBox box, IReadOnlyList<string> before, IReadOnlyList<string> after)
        {
            box.Clear();
            if (before.SequenceEqual(after))
            {
                box.AppendText("No differences.");
                return;
            }
            foreach (var line in TextDiff.Lines(before, after))
            {
                box.SelectionColor = line == null ? Color.Gray : line.StartsWith("- ") ? Color.Firebrick : line.StartsWith("+ ") ? Color.DarkGreen : box.ForeColor;
                box.SelectionBackColor = line != null && line.StartsWith("- ") ? Color.MistyRose : line != null && line.StartsWith("+ ") ? Color.Honeydew : box.BackColor;
                box.AppendText((line ?? "    ...") + "\n");
            }
            box.Select(0, 0);
        }
    }

    /// <summary>Checks and conversions of the active module.</summary>
    public sealed class ModuleToolSet : ICodeToolSet
    {
        private readonly IVBE _vbe;
        private readonly CodeNavigation _navigation;
        private readonly ActiveModuleEditor _editor;

        public ModuleToolSet(IVBE vbe, CodeNavigation navigation)
        {
            _vbe = vbe;
            _navigation = navigation;
            _editor = new ActiveModuleEditor(vbe);
        }

        public IEnumerable<CodeTool> Tools()
        {
            yield return new CodeTool("Checks", "Error Handling of Module", CheckErrors);
            yield return new CodeTool("Checks", "Make API Declarations 64-bit...", () => Convert("64-bit Declarations", ApiDeclarations.Fix));
            yield return new CodeTool("Checks", "Convert to Late Binding...", () => Convert("Late Binding", LateBinding.Convert));
            yield return new CodeTool("Editing", "Inline Variable", Inline);
            yield return new CodeTool("Editing", "Edit Selected Lines...", EditLines);
        }

        private void CheckErrors()
        {
            using (var pane = _vbe.ActiveCodePane)
            {
                if (pane == null || pane.IsWrappingNullReference) throw new InvalidOperationException("No code window is open.");
                var module = pane.QualifiedModuleName;
                IReadOnlyList<(int Line, string Text)> found;
                using (var code = pane.CodeModule) found = ErrorChecks.Find(ActiveModuleEditor.Read(code));
                var form = new TreeForm("Error Handling - " + module.ComponentName);
                form.AddRoot(found.Count == 0 ? "Nothing found" : $"{found.Count} findings", () => found.Select(item => new TreeForm.Item($"Line {item.Line}: {item.Text}", null, () => _navigation.GoTo(module, new Selection(item.Line, 1)))));
                form.Show();
            }
        }

        private void Convert(string title, Func<IReadOnlyList<string>, List<string>, string[]> convert)
        {
            var notes = new List<string>();
            var found = _editor.Edit((lines, caret, module) =>
            {
                var after = convert(lines, notes);
                if (after.SequenceEqual(lines))
                {
                    MessageBox.Show("There is nothing to change." + (notes.Count > 0 ? "\r\n\r\n" + string.Join("\r\n", notes) : ""), "Rubberduck - " + title);
                    return lines;
                }
                using (var form = new DiffForm(title + " - " + module.ComponentName, "Apply", string.Join("\r\n", notes)).Fill(lines, after))
                {
                    return form.ShowDialog() == DialogResult.OK ? after : lines;
                }
            });
            if (!found) throw new InvalidOperationException("No code window is open.");
        }

        private void Inline()
        {
            string name;
            using (var pane = _vbe.ActiveCodePane)
            {
                if (pane == null || pane.IsWrappingNullReference) throw new InvalidOperationException("No code window is open.");
                var caret = pane.Selection;
                using (var module = pane.CodeModule)
                {
                    var line = module.GetLines(caret.StartLine, 1);
                    name = Regex.Matches(line, @"[A-Za-z_]\w*").Cast<Match>().FirstOrDefault(m => caret.StartColumn - 1 >= m.Index && caret.StartColumn - 1 <= m.Index + m.Length)?.Value;
                }
            }
            if (name == null) throw new InvalidOperationException("Put the caret on a variable.");
            _editor.Edit((lines, caret, module) => InlineVariable.Apply(lines, caret, name));
        }

        private void EditLines()
        {
            using (var pane = _vbe.ActiveCodePane)
            {
                if (pane == null || pane.IsWrappingNullReference) throw new InvalidOperationException("No code window is open.");
                var selection = pane.Selection;
                var last = selection.EndLine > selection.StartLine && selection.EndColumn == 1 ? selection.EndLine - 1 : selection.EndLine;
                var answer = PromptForm.Ask(last == selection.StartLine ? "Edit Line" : $"Edit {last - selection.StartLine + 1} Lines", ("Insert before each line", ""), ("Insert after each line", ""), ("Find", ""), ("Replace with", ""));
                if (answer == null)
                {
                    return;
                }
                using (var module = pane.CodeModule)
                {
                    var before = ActiveModuleEditor.Read(module);
                    var edited = LineEdit.Apply(before.Skip(selection.StartLine - 1).Take(last - selection.StartLine + 1), answer[0], answer[1], answer[2], answer[3]);
                    ActiveModuleEditor.Replace(module, before, before.Take(selection.StartLine - 1).Concat(edited).Concat(before.Skip(last)).ToList());
                }
            }
        }
    }

    /// <summary>Alt+Enter: the inspection results of the caret's line with their quick fixes.</summary>
    public sealed class QuickFixToolSet : ICodeToolSet, IDisposable
    {
        private readonly IVBE _vbe;
        private readonly RubberduckParserState _state;
        private readonly IInspector _inspector;
        private readonly IQuickFixProvider _fixes;
        private readonly IUiDispatcher _ui;
        private ContextMenuStrip _menu;
        private bool _running;

        public QuickFixToolSet(IVBE vbe, RubberduckParserState state, IInspector inspector, IQuickFixProvider fixes, IUiDispatcher ui)
        {
            _vbe = vbe;
            _state = state;
            _inspector = inspector;
            _fixes = fixes;
            _ui = ui;
            CodeCompletionController.QuickFixesRequested = () => CodeToolRunner.Run(new CodeTool("Checks", "Quick Fixes", Run));
        }

        public IEnumerable<CodeTool> Tools()
        {
            yield return new CodeTool("Checks", "Quick Fixes at Caret (Alt+Enter)", Run);
        }

        private void Run()
        {
            if (_running)
            {
                return;
            }
            if (_state.Status != ParserState.Ready)
            {
                _state.OnParseRequested(this);
                Show(new[] { new ToolStripMenuItem("The code is being parsed; press Alt+Enter again when Rubberduck is ready.") { Enabled = false } });
                return;
            }
            QualifiedModuleName module;
            int line;
            using (var pane = _vbe.ActiveCodePane)
            {
                if (pane == null || pane.IsWrappingNullReference)
                {
                    return;
                }
                module = pane.QualifiedModuleName;
                line = pane.Selection.StartLine;
            }
            _running = true;
            _inspector.FindIssuesAsync(_state, CancellationToken.None).ContinueWith(task => _ui.Invoke(() =>
            {
                _running = false;
                if (task.IsFaulted)
                {
                    LogManager.GetCurrentClassLogger().Warn(task.Exception, "Quick fixes failed.");
                    return;
                }
                var results = task.Result.Where(result => result.QualifiedSelection.QualifiedName.Equals(module) && result.QualifiedSelection.Selection.StartLine <= line && result.QualifiedSelection.Selection.EndLine >= line
                    && (result.QualifiedSelection.Selection.StartLine == line || result.QualifiedSelection.Selection.EndLine - result.QualifiedSelection.Selection.StartLine < 5)).ToList();
                var items = results.Select(result =>
                {
                    var item = new ToolStripMenuItem(result.Description.Length > 100 ? result.Description.Substring(0, 100) + "..." : result.Description);
                    foreach (var fix in _fixes.QuickFixes(result).Where(fix => _fixes.CanFix(fix, result)))
                    {
                        item.DropDownItems.Add(fix.Description(result), null, (s, e) => CodeToolRunner.Run(new CodeTool("Checks", "Quick Fix", () => _fixes.Fix(fix, result))));
                    }
                    return item;
                }).ToArray();
                Show(items.Length > 0 ? items : new[] { new ToolStripMenuItem("No inspection results on this line.") { Enabled = false } });
            }));
        }

        private void Show(ToolStripItem[] items)
        {
            _menu?.Dispose();
            _menu = new ContextMenuStrip();
            _menu.Items.AddRange(items);
            var info = new GuiThreadInfo { Size = Marshal.SizeOf(typeof(GuiThreadInfo)) };
            var place = new Point(info.CaretLeft, info.CaretTop + 20);
            if (GetGUIThreadInfo(GetCurrentThreadId(), ref info) && info.CaretWindow != IntPtr.Zero)
            {
                place = new Point(info.CaretLeft, info.CaretBottom);
                ClientToScreen(info.CaretWindow, ref place);
            }
            else place = Cursor.Position;
            _menu.Show(place);
            if (_menu.Items.Count > 0) _menu.Items[0].Select();
        }

        public void Dispose()
        {
            CodeCompletionController.QuickFixesRequested = null;
            _menu?.Dispose();
        }

        [StructLayout(LayoutKind.Sequential)]
        private struct GuiThreadInfo
        {
            public int Size, Flags;
            public IntPtr Active, Focus, Capture, MenuOwner, MoveSize, CaretWindow;
            public int CaretLeft, CaretTop, CaretRight, CaretBottom;
        }

        [DllImport("user32.dll")]
        private static extern bool GetGUIThreadInfo(uint thread, ref GuiThreadInfo info);
        [DllImport("kernel32.dll")]
        private static extern uint GetCurrentThreadId();
        [DllImport("user32.dll")]
        private static extern bool ClientToScreen(IntPtr window, ref Point point);
    }

    /// <summary>Versions of the modules, saved while they are edited, and texts copied in the VBE (kept in memory only).</summary>
    public sealed class HistoryToolSet : ICodeToolSet, IDisposable
    {
        private const int VersionsPerModule = 60;
        private const int MaximumClips = 25;
        private static readonly Logger Logger = LogManager.GetCurrentClassLogger();
        private readonly IVBE _vbe;
        private readonly IFileSystem _files;
        private readonly Timer _timer = new Timer { Interval = 15000 };
        private readonly Dictionary<string, string> _last = new Dictionary<string, string>();
        private readonly List<string> _clips = new List<string>();
        private readonly ClipboardWindow _clipboard;

        public HistoryToolSet(IVBE vbe, IFileSystem files)
        {
            _vbe = vbe;
            _files = files;
            _timer.Tick += (s, e) => Snapshot();
            _timer.Start();
            _clipboard = new ClipboardWindow(Copied);
        }

        public IEnumerable<CodeTool> Tools()
        {
            yield return new CodeTool("History", "Versions of Module...", ShowVersions);
            yield return new CodeTool("History", "Paste from Clipboard History...", Paste);
        }

        private string Folder(QualifiedModuleName module)
        {
            string project;
            try { project = module.ProjectPath; }
            catch (COMException) { project = string.Empty; }
            if (string.IsNullOrEmpty(project)) project = module.ProjectName;
            string key;
            using (var sha = System.Security.Cryptography.SHA256.Create())
            {
                key = BitConverter.ToString(sha.ComputeHash(Encoding.UTF8.GetBytes(project.ToUpperInvariant()))).Replace("-", "").Substring(0, 12);
            }
            return _files.Path.Combine(ApplicationConstants.RUBBERDUCK_LOCAL_FOLDER_PATH, "History", AccessObjectText.FileName(module.ProjectName) + "-" + key, AccessObjectText.FileName(module.ComponentName));
        }

        /// <summary>Saves the active module if it has changed: cheap, and what is edited is the active module.</summary>
        private void Snapshot()
        {
            try
            {
                using (var pane = _vbe.ActiveCodePane)
                {
                    if (pane == null || pane.IsWrappingNullReference) return;
                    string text;
                    using (var module = pane.CodeModule)
                    {
                        var lines = ActiveModuleEditor.Read(module);
                        text = VbaCode.Join(lines);
                        if (lines.All(line => line.Trim().Length == 0)) return;
                    }
                    var folder = Folder(pane.QualifiedModuleName);
                    if (!_last.TryGetValue(folder, out var last))
                    {
                        var newest = Versions(folder).FirstOrDefault();
                        last = newest == null ? null : _files.File.ReadAllText(newest);
                    }
                    if (last != text)
                    {
                        _files.Directory.CreateDirectory(folder);
                        _files.File.WriteAllText(_files.Path.Combine(folder, DateTime.Now.ToString("yyyyMMdd-HHmmss") + ".bas"), text);
                        foreach (var old in Versions(folder).Skip(VersionsPerModule)) _files.File.Delete(old);
                    }
                    _last[folder] = text;
                }
            }
            catch (Exception exception)
            {
                Logger.Debug(exception, "The module version was not saved."); // the VBE is busy: next time
            }
        }

        private IReadOnlyList<string> Versions(string folder) =>
            _files.Directory.Exists(folder) ? _files.Directory.GetFiles(folder, "*.bas").OrderByDescending(file => file, StringComparer.Ordinal).ToList() : new List<string>();

        private void ShowVersions()
        {
            Snapshot();
            using (var pane = _vbe.ActiveCodePane)
            {
                if (pane == null || pane.IsWrappingNullReference) throw new InvalidOperationException("No code window is open.");
                var versions = Versions(Folder(pane.QualifiedModuleName));
                if (versions.Count == 0) throw new InvalidOperationException("No versions are saved yet.");
                using (var module = pane.CodeModule)
                {
                    var now = ActiveModuleEditor.Read(module);
                    var restored = VersionsForm.Ask(pane.QualifiedModuleName.ComponentName, versions, file => VbaCode.Split(_files.File.ReadAllText(file)), now);
                    if (restored != null)
                    {
                        ActiveModuleEditor.Replace(module, now, restored);
                        Snapshot();
                    }
                }
            }
        }

        private void Copied()
        {
            try
            {
                if (!GetWindowThreadProcessId(GetForegroundWindow(), out var process).Equals(0u) && process == System.Diagnostics.Process.GetCurrentProcess().Id && Clipboard.ContainsText())
                {
                    var text = Clipboard.GetText();
                    if (text.Trim().Length == 0 || text.Length > 100000) return;
                    _clips.Remove(text);
                    _clips.Insert(0, text);
                    if (_clips.Count > MaximumClips) _clips.RemoveAt(MaximumClips);
                }
            }
            catch (ExternalException)
            {
                // another program has the clipboard
            }
        }

        private void Paste()
        {
            if (_clips.Count == 0) throw new InvalidOperationException("Nothing was copied in this session.");
            string Title(string text, int i) => $"{i + 1}. " + Regex.Replace(text.Length > 90 ? text.Substring(0, 90) + "..." : text, @"\s+", " ").Trim();
            var titles = _clips.Select(Title).ToList();
            var answer = PromptForm.Ask("Clipboard History", PromptField.Choice("Text", titles));
            if (answer == null)
            {
                return;
            }
            var clip = _clips[titles.IndexOf(answer[0])];
            using (var pane = _vbe.ActiveCodePane)
            {
                if (pane == null || pane.IsWrappingNullReference)
                {
                    Clipboard.SetText(clip);
                    return;
                }
                var selection = pane.Selection;
                using (var module = pane.CodeModule)
                {
                    var before = ActiveModuleEditor.Read(module);
                    var first = before.Length == 0 ? "" : before[selection.StartLine - 1];
                    var last = before.Length == 0 ? "" : before[selection.EndLine - 1];
                    var text = first.Substring(0, Math.Min(first.Length, selection.StartColumn - 1)) + clip + last.Substring(Math.Min(last.Length, selection.EndColumn - 1));
                    ActiveModuleEditor.Replace(module, before, before.Take(selection.StartLine - 1).Concat(VbaCode.Split(text)).Concat(before.Skip(selection.EndLine)).ToList());
                }
            }
        }

        public void Dispose()
        {
            _timer.Dispose();
            _clipboard.DestroyHandle();
        }

        [DllImport("user32.dll")]
        private static extern IntPtr GetForegroundWindow();
        [DllImport("user32.dll")]
        private static extern uint GetWindowThreadProcessId(IntPtr window, out int process);

        private sealed class ClipboardWindow : NativeWindow
        {
            private readonly Action _changed;

            public ClipboardWindow(Action changed)
            {
                _changed = changed;
                CreateHandle(new CreateParams { Parent = new IntPtr(-3) });
                AddClipboardFormatListener(Handle);
            }

            public override void DestroyHandle()
            {
                RemoveClipboardFormatListener(Handle);
                base.DestroyHandle();
            }

            protected override void WndProc(ref Message message)
            {
                if (message.Msg == 0x031D) _changed();
                base.WndProc(ref message);
            }

            [DllImport("user32.dll")]
            private static extern bool AddClipboardFormatListener(IntPtr window);
            [DllImport("user32.dll")]
            private static extern bool RemoveClipboardFormatListener(IntPtr window);
        }
    }

    internal static class VersionsForm
    {
        public static string[] Ask(string module, IReadOnlyList<string> files, Func<string, string[]> read, string[] now)
        {
            using (var form = new ToolForm { Text = "Rubberduck - Versions of " + module, Size = new Size(1000, 620), StartPosition = FormStartPosition.CenterScreen, ShowInTaskbar = false, Font = SystemFonts.MessageBoxFont })
            {
                var list = new ListBox { Dock = DockStyle.Left, Width = 170, IntegralHeight = false, AccessibleName = "Versions" };
                var box = new RichTextBox { Dock = DockStyle.Fill, ReadOnly = true, WordWrap = false, Font = new Font("Consolas", 9.5f), BackColor = SystemColors.Window, DetectUrls = false };
                foreach (var file in files)
                {
                    var name = file.Substring(file.LastIndexOfAny(new[] { '\\', '/' }) + 1);
                    list.Items.Add(DateTime.TryParseExact(name.Substring(0, Math.Min(15, name.Length)), "yyyyMMdd-HHmmss", null, System.Globalization.DateTimeStyles.None, out var time) ? time.ToString("yyyy-MM-dd HH:mm:ss") : name);
                }
                list.SelectedIndexChanged += (s, e) => { if (list.SelectedIndex >= 0) DiffForm.Fill(box, read(files[list.SelectedIndex]), now); };
                var restore = new Button { Text = "Restore This Version", DialogResult = DialogResult.OK, AutoSize = true };
                var cancel = new Button { Text = "Close", DialogResult = DialogResult.Cancel };
                var buttons = new FlowLayoutPanel { Dock = DockStyle.Bottom, AutoSize = true, FlowDirection = FlowDirection.RightToLeft };
                buttons.Controls.AddRange(new Control[] { cancel, restore });
                form.Controls.Add(box);
                form.Controls.Add(list);
                form.Controls.Add(new Label { Text = "Red: in the version. Green: now.", Dock = DockStyle.Top, AutoSize = true, Padding = new Padding(6) });
                form.Controls.Add(buttons);
                form.CancelButton = cancel;
                list.SelectedIndex = 0;
                return form.ShowDialog() == DialogResult.OK && list.SelectedIndex >= 0 ? read(files[list.SelectedIndex]) : null;
            }
        }
    }

    /// <summary>Time per procedure, procedures that never ran, and a log of the calls.</summary>
    public sealed class ProfilerToolSet : ICodeToolSet
    {
        private readonly IVBE _vbe;
        private readonly IFileSystem _files;
        private readonly AccessApplication _access;

        public ProfilerToolSet(IVBE vbe, IFileSystem files)
        {
            _vbe = vbe;
            _files = files;
            _access = new AccessApplication(vbe, files);
        }

        public IEnumerable<CodeTool> Tools()
        {
            yield return new CodeTool("Profiler", "Add Probes to Module", () => Add(false, false));
            yield return new CodeTool("Profiler", "Add Probes to Project", () => Add(true, false));
            yield return new CodeTool("Profiler", "Add Probes with Call Log to Module", () => Add(false, true));
            yield return new CodeTool("Profiler", "Show Times and Coverage", ShowReport);
            yield return new CodeTool("Profiler", "Reset Times", () => { RequireProbes(); Call("RubberduckProbeReset"); MessageBox.Show("The times start from zero.", "Rubberduck - Profiler"); });
            yield return new CodeTool("Profiler", "Show Call Log", ShowLog);
            yield return new CodeTool("Profiler", "Remove All Probes", Remove);
        }

        private void EachModule(Action<IVBComponent, ICodeModule> action)
        {
            using (var project = _vbe.ActiveVBProject)
            using (var components = project.VBComponents)
            {
                foreach (var component in components)
                {
                    using (component)
                    using (var module = component.CodeModule)
                    {
                        action(component, module);
                    }
                }
            }
        }

        private static bool IsProbe(string module) => module == Probes.ClassName || module == Probes.ModuleName;

        private void Add(bool project, bool log)
        {
            string active = null;
            using (var pane = _vbe.ActiveCodePane)
            {
                if (pane != null && !pane.IsWrappingNullReference) active = pane.QualifiedModuleName.ComponentName;
            }
            if (!project && active == null) throw new InvalidOperationException("No code window is open.");
            if (MessageBox.Show($"One line is inserted at the start of each procedure of {(project ? "the project" : active)}, and two modules are added. 'Remove All Probes' takes everything out again.{(log ? "\r\n\r\nThe call log contains the values of simple parameters, which may be personal data." : "")}", "Rubberduck - Profiler", MessageBoxButtons.OKCancel) != DialogResult.OK)
            {
                return;
            }
            SetModule(Probes.ClassName, ComponentType.ClassModule, Probes.ClassCode);
            SetModule(Probes.ModuleName, ComponentType.StandardModule, Probes.ModuleCode(log));
            EachModule((component, module) =>
            {
                if (IsProbe(component.Name) || !project && component.Name != active) return;
                var before = ActiveModuleEditor.Read(module);
                ActiveModuleEditor.Replace(module, before, Probes.Insert(before, component.Name, log));
            });
        }

        private void SetModule(string name, ComponentType type, string code)
        {
            using (var project = _vbe.ActiveVBProject)
            using (var components = project.VBComponents)
            {
                var exists = false;
                EachModule((component, module) =>
                {
                    if (component.Name != name) return;
                    exists = true;
                    ActiveModuleEditor.Replace(module, ActiveModuleEditor.Read(module), VbaCode.Split(code));
                });
                if (exists) return;
                using (var component = components.Add(type))
                using (var module = component.CodeModule)
                {
                    component.Name = name;
                    module.Clear();
                    module.InsertLines(1, code);
                }
            }
        }

        private object Call(string procedure)
        {
            using (var com = new ComScope())
            {
                return com.Call(_access.Application, "Run", procedure);
            }
        }

        private void ShowReport()
        {
            var all = new List<string>();
            EachModule((component, module) => all.AddRange(Probes.Names(ActiveModuleEditor.Read(module))));
            if (all.Count == 0) throw new InvalidOperationException("There are no probes. Add them first, then run the code.");
            new TextForm("Times and Coverage", Probes.Report(Convert.ToString(Call("RubberduckProbeReport")), all), "txt").Show();
        }

        private List<string> RequireProbes()
        {
            var all = new List<string>();
            EachModule((component, module) => all.AddRange(Probes.Names(ActiveModuleEditor.Read(module))));
            if (all.Count == 0) throw new InvalidOperationException("There are no probes. Add them first, then run the code.");
            return all;
        }

        private void ShowLog()
        {
            RequireProbes();
            var path = Convert.ToString(Call("RubberduckProbeLog"));
            new TextForm("Call Log", _files.File.Exists(path) ? _files.File.ReadAllText(path, Encoding.Default) : "No calls are logged.", "log").Show();
        }

        private void Remove()
        {
            EachModule((component, module) =>
            {
                var before = ActiveModuleEditor.Read(module);
                ActiveModuleEditor.Replace(module, before, Probes.Remove(before));
            });
            using (var project = _vbe.ActiveVBProject)
            using (var components = project.VBComponents)
            {
                foreach (var name in new[] { Probes.ClassName, Probes.ModuleName })
                {
                    var exists = false;
                    EachModule((component, module) => exists |= component.Name == name);
                    if (!exists) continue;
                    using (var component = components[name]) components.Remove(component);
                }
            }
        }
    }

    /// <summary>Compare, unused objects, query checks, SQL runner and build: for Access.</summary>
    public sealed class AccessCheckToolSet : ICodeToolSet
    {
        private readonly IVBE _vbe;
        private readonly RubberduckParserState _state;
        private readonly IProgressRunner _progress;
        private readonly IFileSystem _files;
        private readonly AccessApplication _access;
        private readonly AppRenamer _application;

        public AccessCheckToolSet(IVBE vbe, RubberduckParserState state, IProgressRunner progress, IFileSystem files)
        {
            _vbe = vbe;
            _state = state;
            _progress = progress;
            _files = files;
            _access = new AccessApplication(vbe, files);
            _application = new AppRenamer(_access, files);
        }

        public IEnumerable<CodeTool> Tools()
        {
            if (!AccessApplication.IsHost) yield break;
            yield return new CodeTool("Git", "Compare and Merge with Git Folder...", Compare);
            yield return new CodeTool("Application", "Find Unused Objects and Fields", FindUnused);
            yield return new CodeTool("Application", "Build...", Build);
            yield return new CodeTool("SQL", "Run SQL...", RunSql);
            yield return new CodeTool("SQL", "Check Saved Queries and Links", CheckQueries);
        }

        private void Compare()
        {
            var folder = AccessToolSet.AskFolder("Folder with exported objects to compare with (export the other database to a folder first)");
            if (folder == null)
            {
                return;
            }
            var mine = _files.Path.Combine(_files.Path.GetTempPath(), "rubberduck-compare-" + DateTime.Now.ToString("yyyyMMdd-HHmmss"));
            var failed = new List<string>();
            if (!_progress.Run("Rubberduck - Compare", _access.Objects().Count, progress => failed.AddRange(_access.Export(mine, progress).Failed)))
            {
                return;
            }
            var options = _access.Options(folder);
            var here = _access.ImportFiles(mine).Where(file => !options.Skips(file.Type == 1 ? "queries" : file.Type == 2 ? "forms" : file.Type == 3 ? "reports" : file.Type == 4 ? "macros" : file.Type == AccessApplication.RibbonType ? "ribbons" : "modules", file.Name)).ToDictionary(file => (file.Type, file.Name.ToUpperInvariant()));
            var there = _access.ImportFiles(folder).ToDictionary(file => (file.Type, file.Name.ToUpperInvariant()));
            var items = new List<CompareForm.Item>();
            foreach (var key in here.Keys.Union(there.Keys).OrderBy(key => key))
            {
                var a = here.TryGetValue(key, out var h) ? h.Path : null;
                var b = there.TryGetValue(key, out var t) ? t.Path : null;
                string[] before = _access.ComparableText(a, b), after = _access.ComparableText(b, a);
                if (a == null || b == null || !before.SequenceEqual(after))
                {
                    items.Add(new CompareForm.Item { Type = key.Type, Name = a == null ? t.Name : h.Name, Path = b, Here = before, There = after, State = a == null ? "Only in folder" : b == null ? "Only here" : "Different" });
                }
            }
            if (items.Count == 0)
            {
                MessageBox.Show("There are no differences." + (failed.Count > 0 ? "\r\nNot compared:\r\n" + string.Join("\r\n", failed) : ""), "Rubberduck - Compare");
                return;
            }
            var chosen = CompareForm.Ask(items);
            if (chosen == null || chosen.Count == 0)
            {
                return;
            }
            var open = _application.OpenObjects();
            if (open.Count > 0) throw new InvalidOperationException("Close these forms and reports first: " + string.Join(", ", open));
            var unsaved = _application.UnsavedModules();
            if (unsaved.Count > 0) throw new InvalidOperationException("Save your code first (Ctrl+S). Not saved: " + string.Join(", ", unsaved));
            if (failed.Count > 0) throw new InvalidOperationException("Nothing was imported, because not every object could be backed up:\r\n" + string.Join("\r\n", failed));
            if (MessageBox.Show($"{chosen.Count} objects are created or REPLACED here. The current ones are kept in {mine}. Continue?", "Rubberduck - Compare", MessageBoxButtons.YesNo, MessageBoxIcon.Warning, MessageBoxDefaultButton.Button2) != DialogResult.Yes)
            {
                return;
            }
            var errors = new List<string>();
            foreach (var item in chosen)
            {
                try { _access.Import(item.Type, item.Name, item.Path); }
                catch (Exception exception) when (exception is COMException || exception is InvalidOperationException) { errors.Add($"{item.Name}: {exception.Message}"); }
            }
            _state.OnParseRequested(this);
            MessageBox.Show($"{chosen.Count - errors.Count} objects were imported. Backup: {mine}" + (errors.Count > 0 ? "\r\n\r\nFailed:\r\n" + string.Join("\r\n", errors) : ""), "Rubberduck - Compare");
        }

        private void FindUnused()
        {
            var schema = _access.Schema();
            var skipped = new List<string>();
            IReadOnlyList<AppText> texts = null;
            try
            {
                _progress.Run("Rubberduck - Find Unused", _access.Objects().Count, progress => texts = _application.Texts(schema, (done, name) =>
                {
                    if (progress.CancellationRequested) throw new OperationCanceledException();
                    progress.Report(done, name);
                }, skipped));
            }
            catch (OperationCanceledException) { }
            if (texts == null) return;
            if (skipped.Count > 0) throw new InvalidOperationException("Close these forms and reports first: " + string.Join(", ", skipped));
            var found = Unused(schema, texts, _access.Objects().Where(item => item.Type != 5).Select(item => (item.Type, item.Name)).ToList(), _application.StartObjects());
            var form = new TreeForm("Names that Occur Nowhere");
            foreach (var group in found.GroupBy(item => item.Kind)) form.AddRoot($"{group.Key} ({group.Count()})", () => group.Select(item => new TreeForm.Item(item.Name, null, null)));
            if (found.Count == 0) form.AddRoot("Nothing found", () => new TreeForm.Item[0]);
            form.AddRoot("Please note", () => new[] { "Objects opened by hand from the navigation pane, ribbon XML, data macros, conditional formatting and other databases are not seen.", "A field may be used through SELECT * or by its position." }.Select(text => new TreeForm.Item(text, null, null)));
            form.Show();
        }

        internal static IReadOnlyList<(string Kind, string Name)> Unused(DbSchema schema, IReadOnlyList<AppText> texts, IReadOnlyList<(int Type, string Name)> objects, IReadOnlyList<string> start)
        {
            var result = new List<(string, string)>();
            // Everything except an object's own captions and names; a query's own text does not count for its name.
            string Text(AppText text) => string.Join("\r\n", text.Parts.Where(part => part.Property != "Caption").Select(part => part.Text));
            var all = texts.Select(text => (text.Kind, text.Name, Content: Text(text))).ToList();
            IReadOnlyList<string> Others(AppTextKind kind, string name) => all.Where(item => item.Kind != kind || item.Name != name).Select(item => item.Content).Concat(start).ToList();
            bool IsName(AppTextKind kind, string name, string source) => UnusedNames.Occurs(name, Others(kind, name));
            foreach (var table in schema.Tables.Where(table => !IsName(AppTextKind.Table, table.Name, ""))) result.Add(("Tables", table.Name));
            foreach (var query in schema.Queries.Keys.Where(query => !IsName(AppTextKind.Query, query, ""))) result.Add(("Queries", query));
            foreach (var (type, name) in objects)
            {
                var kind = type == 2 ? AppTextKind.Form : type == 3 ? AppTextKind.Report : AppTextKind.Macro;
                if (!IsName(kind, name, "") && !(type == 4 && Regex.IsMatch(name, "^(?:AutoExec|AutoKeys)$", RegexOptions.IgnoreCase))) result.Add((kind + "s", name));
            }
            var everything = all.Select(item => item.Content).ToList();
            foreach (var table in schema.Tables)
            {
                foreach (var field in table.Fields.Where(field => !field.PrimaryKey && !UnusedNames.Occurs(field.Name, everything))) result.Add(("Fields", table.Name + "." + field.Name));
            }
            return result;
        }

        private void CheckQueries()
        {
            var schema = _access.Schema();
            var form = new TreeForm("Saved Queries and Links");
            var queries = schema.Queries.Select(query => (query.Key, Problems: QueryChecks.Problems(query.Value, schema))).Where(item => item.Problems.Count > 0).OrderBy(item => item.Key).ToList();
            form.AddRoot($"Queries ({queries.Count})", () => queries.Select(query => new TreeForm.Item(query.Key, () => query.Problems.Select(problem => new TreeForm.Item(problem, null, null)), null)));
            var links = schema.Tables.Where(table => table.Linked).Select(table => (table.Name, File: QueryChecks.BackEnd(table.Connect), table.Fields.Count))
                .Where(table => table.File != null && !_files.File.Exists(table.File) || table.Count == 0).ToList();
            form.AddRoot($"Broken links ({links.Count})", () => links.Select(link => new TreeForm.Item(link.Name + (link.File == null ? ": cannot be read" : ": " + link.File), null, null)));
            form.Show();
        }

        private void RunSql()
        {
            var sql = string.Empty;
            using (var pane = _vbe.ActiveCodePane)
            {
                if (pane != null && !pane.IsWrappingNullReference)
                {
                    var selection = pane.Selection;
                    using (var module = pane.CodeModule)
                    {
                        var lines = ActiveModuleEditor.Read(module);
                        if (lines.Length > 0)
                        {
                            int first = selection.StartLine - 1, last = selection.EndLine - 1;
                            while (first > 0 && VbaCode.IsContinued(lines[first - 1])) first--;
                            while (last < lines.Length - 1 && VbaCode.IsContinued(lines[last])) last++;
                            var code = string.Join("\r\n", lines.Skip(first).Take(last - first + 1));
                            sql = SqlVba.FromVba(code);
                            if (!SqlNames.IsSql(sql)) sql = string.Concat(SqlNames.Literals(code.Replace("\r\n", " "))).Trim();
                            if (!SqlNames.IsSql(sql)) sql = string.Empty;
                        }
                    }
                }
            }
            new SqlRunForm(sql, _access).Show();
        }

        private void Build()
        {
            var settings = PromptForm.Ask("Build", ("Version", DateTime.Now.ToString("yyyy.MM.dd")), PromptField.Choice("Make ACCDE", new[] { "Yes", "No" }), ("Back end the copy is linked to (empty: unchanged)", ""));
            if (settings == null)
            {
                return;
            }
            var folder = AccessToolSet.AskFolder("Folder for the build");
            if (folder == null)
            {
                return;
            }
            var open = _application.OpenObjects();
            if (open.Count > 0) throw new InvalidOperationException("Close these forms and reports first: " + string.Join(", ", open));
            var builder = new AppBuilder(_access, _files);
            MessageBox.Show(builder.Build(folder, settings[0].Trim(), settings[1] == "Yes", settings[2].Trim()), "Rubberduck - Build");
        }
    }

    /// <summary>Makes a release copy; the open database is only compiled and saved.</summary>
    internal sealed class AppBuilder
    {
        private readonly AccessApplication _access;
        private readonly IFileSystem _files;

        public AppBuilder(AccessApplication access, IFileSystem files)
        {
            _access = access;
            _files = files;
        }

        public string Build(string folder, string version, bool accde, string backEnd)
        {
            if (!Regex.IsMatch(version, @"^[\w.\-]+$")) throw new InvalidOperationException("Enter a version, for example 1.2.0.");
            if (backEnd.Length > 0 && !_files.File.Exists(backEnd)) throw new InvalidOperationException("The back end does not exist: " + backEnd);
            using (var com = new ComScope())
            {
                var app = _access.Application;
                var source = com.Text(com.Get(app, "CurrentProject"), "FullName");
                var name = _files.Path.GetFileNameWithoutExtension(source) + "-" + version;
                var extension = _files.Path.GetExtension(source);
                if (accde && !extension.Equals(".accdb", StringComparison.OrdinalIgnoreCase)) throw new InvalidOperationException("An ACCDE is made from an .accdb file.");
                var target = _files.Path.Combine(folder, name + extension);
                var locked = _files.Path.Combine(folder, name + ".accde");
                foreach (var file in accde ? new[] { target, locked } : new[] { target })
                {
                    if (_files.File.Exists(file)) throw new InvalidOperationException("The file already exists: " + file);
                }
                var copy = _files.Path.Combine(_files.Path.GetTempPath(), "rubberduck-build-" + Guid.NewGuid().ToString("N") + extension);
                try
                {
                    try
                    {
                    using (var input = _files.FileStream.Create(source, System.IO.FileMode.Open, System.IO.FileAccess.Read, System.IO.FileShare.ReadWrite))
                    using (var output = _files.File.Create(copy))
                    {
                        input.CopyTo(output);
                    }
                    }
                    catch (System.IO.IOException exception)
                    {
                        throw new InvalidOperationException("Access has locked the database, as it does after design changes. Close and reopen it, then build again.", exception);
                    }
                    // After the copy: compiling locks the file.
                    if (!Convert.ToBoolean(com.Get(app, "IsCompiled"))) com.Call(app, "RunCommand", 126);
                    if (!Convert.ToBoolean(com.Get(app, "IsCompiled"))) throw new InvalidOperationException("The code does not compile.");
                    var engine = com.Get(app, "DBEngine");
                    var relinked = 0;
                    var database = com.Call(engine, "OpenDatabase", copy);
                    try
                    {
                        SetProperty(com, database, "AppVersion", version);
                        if (backEnd.Length > 0)
                        {
                            foreach (var table in com.Items(com.Get(database, "TableDefs")).Where(table => QueryChecks.BackEnd(com.Text(table, "Connect")) != null).ToList())
                            {
                                com.Set(table, "Connect", ";DATABASE=" + backEnd);
                                com.Call(table, "RefreshLink");
                                relinked++;
                            }
                        }
                    }
                    finally
                    {
                        com.Call(database, "Close");
                    }
                    com.Call(engine, "CompactDatabase", copy, target);
                    var made = target;
                    if (accde)
                    {
                        MakeAccde(target, locked);
                        made += "\r\n" + locked;
                    }
                    return $"Version {version} (database property AppVersion)\r\n{made}{(relinked > 0 ? $"\r\n{relinked} tables linked to {backEnd}" : "")}";
                }
                finally
                {
                    _files.File.Delete(copy);
                }
            }
        }

        private static void SetProperty(ComScope com, object database, string name, string value)
        {
            try { com.Set(com.Get(com.Get(database, "Properties"), "Item", name), "Value", value); }
            catch (COMException) { com.Call(com.Get(database, "Properties"), "Append", com.Call(database, "CreateProperty", name, 10, value)); }
        }

        // In an Access of its own without a database, so that nothing of the application runs.
        private void MakeAccde(string source, string target)
        {
            var type = Type.GetTypeFromProgID("Access.Application") ?? throw new InvalidOperationException("Access is not registered.");
            var access = Activator.CreateInstance(type);
            try
            {
                using (var com = new ComScope())
                {
                    com.Set(access, "AutomationSecurity", 1);
                    com.Call(access, "SysCmd", 603, source, target);
                }
                if (!_files.File.Exists(target)) throw new InvalidOperationException("Access did not make the ACCDE. The .accdb of the build is ready: " + source);
            }
            finally
            {
                using (var com = new ComScope()) com.Call(access, "Quit", 2);
                Marshal.FinalReleaseComObject(access);
            }
        }
    }

    internal static class CompareForm
    {
        public sealed class Item
        {
            public int Type;
            public string Name, Path, State;
            public string[] Here, There;
        }

        public static IReadOnlyList<Item> Ask(IReadOnlyList<Item> items)
        {
            using (var form = new ToolForm { Text = "Rubberduck - Compare", Size = new Size(1100, 640), StartPosition = FormStartPosition.CenterScreen, ShowInTaskbar = false, Font = SystemFonts.MessageBoxFont })
            {
                var list = new ListView { View = View.Details, CheckBoxes = true, FullRowSelect = true, MultiSelect = false, HideSelection = false, Dock = DockStyle.Left, Width = 380, AccessibleName = "Differences" };
                list.Columns.Add("Object", 230);
                list.Columns.Add("State", 120);
                var box = new RichTextBox { Dock = DockStyle.Fill, ReadOnly = true, WordWrap = false, Font = new Font("Consolas", 9.5f), BackColor = SystemColors.Window, DetectUrls = false };
                string Kind(int type) => type == 1 ? "Query" : type == 2 ? "Form" : type == 3 ? "Report" : type == 4 ? "Macro" : type == AccessApplication.RibbonType ? "Ribbon" : "Module";
                foreach (var item in items) list.Items.Add(new ListViewItem(new[] { Kind(item.Type) + " " + item.Name, item.State }) { Tag = item });
                list.ItemCheck += (s, e) => { if (((Item)list.Items[e.Index].Tag).Path == null) e.NewValue = CheckState.Unchecked; };
                list.SelectedIndexChanged += (s, e) => { if (list.SelectedItems.Count == 1) DiffForm.Fill(box, ((Item)list.SelectedItems[0].Tag).Here, ((Item)list.SelectedItems[0].Tag).There); };
                var import = new Button { Text = "Import Ticked Objects...", DialogResult = DialogResult.OK, AutoSize = true };
                var close = new Button { Text = "Close", DialogResult = DialogResult.Cancel };
                var buttons = new FlowLayoutPanel { Dock = DockStyle.Bottom, AutoSize = true, FlowDirection = FlowDirection.RightToLeft };
                buttons.Controls.AddRange(new Control[] { close, import });
                form.Controls.Add(box);
                form.Controls.Add(list);
                form.Controls.Add(new Label { Text = "Red: here. Green: in the folder. Tick what you want from the folder.", Dock = DockStyle.Top, AutoSize = true, Padding = new Padding(6) });
                form.Controls.Add(buttons);
                form.CancelButton = close;
                return form.ShowDialog() == DialogResult.OK ? list.Items.Cast<ListViewItem>().Where(item => item.Checked).Select(item => (Item)item.Tag).ToList() : null;
            }
        }
    }

    /// <summary>Runs a SELECT of the open database and shows the records; nothing is changed.</summary>
    internal sealed class SqlRunForm : ToolForm
    {
        private readonly TextBox _sql = new TextBox { Multiline = true, Dock = DockStyle.Top, Height = 120, ScrollBars = ScrollBars.Both, Font = new Font("Consolas", 10), AccessibleName = "SQL" };
        private readonly DataGridView _grid = new DataGridView { Dock = DockStyle.Fill, ReadOnly = true, AllowUserToAddRows = false, AllowUserToDeleteRows = false, BackgroundColor = SystemColors.Window, AccessibleName = "Records" };
        private readonly Label _status = new Label { Dock = DockStyle.Bottom, Height = 22 };
        private readonly AccessApplication _access;

        public SqlRunForm(string sql, AccessApplication access)
        {
            _access = access;
            Text = "Rubberduck - Run SQL (read only)";
            Size = new Size(900, 600);
            StartPosition = FormStartPosition.CenterScreen;
            _sql.Text = sql;
            var run = new Button { Text = "Run (F5)" };
            var bar = new FlowLayoutPanel { Dock = DockStyle.Top, AutoSize = true, Padding = new Padding(0, 6, 0, 6) };
            bar.Controls.Add(run);
            run.Click += (s, e) => Run();
            KeyPreview = true;
            KeyDown += (s, e) => { if (e.KeyCode == Keys.F5) { e.Handled = true; Run(); } };
            _grid.DataError += (s, e) => e.ThrowException = false;
            Controls.Add(_grid);
            Controls.Add(bar);
            Controls.Add(_sql);
            ActiveControl = _sql;
            Controls.Add(_status);
        }

        private void Run()
        {
            try
            {
                var table = Read(_access, _sql.Text, name => PromptForm.Ask("Parameter", (name, ""))?[0]);
                if (table == null) return;
                _grid.DataSource = table;
                _status.Text = $"{table.Rows.Count} records" + (table.Rows.Count == 1000 ? " (only the first 1000 are shown)" : "");
            }
            catch (Exception exception) when (exception is COMException || exception is InvalidOperationException)
            {
                _status.Text = exception.Message;
            }
        }

        public static DataTable Read(AccessApplication access, string sql, Func<string, string> ask)
        {
            if (!Regex.IsMatch(sql, @"^\s*(?:PARAMETERS\b[^;]*;\s*)?(?:SELECT|TRANSFORM)\b", RegexOptions.IgnoreCase) || Regex.IsMatch(Regex.Replace(sql, @"'[^']*'|""[^""]*""|\[[^\]]*\]", ""), @"\bINTO\b", RegexOptions.IgnoreCase))
            {
                throw new InvalidOperationException("Only SELECT queries are run here.");
            }
            using (var com = new ComScope())
            {
                var query = com.Call(com.Call(access.Application, "CurrentDb"), "CreateQueryDef", "", sql);
                foreach (var parameter in com.Items(com.Get(query, "Parameters")))
                {
                    var name = com.Text(parameter, "Name");
                    object value;
                    try { value = com.Call(access.Application, "Eval", name); } // a control of an open form
                    catch (Exception)
                    {
                        value = ask(name);
                        if (value == null) return null;
                    }
                    com.Set(parameter, "Value", value);
                }
                var records = com.Call(query, "OpenRecordset", 4);
                var table = new DataTable();
                try
                {
                    var fields = com.Items(com.Get(records, "Fields")).ToList();
                    for (var i = 0; i < fields.Count; i++)
                    {
                        var name = com.Text(fields[i], "Name");
                        table.Columns.Add(table.Columns.Contains(name) ? name + " " + (i + 1) : name);
                    }
                    while (!Convert.ToBoolean(com.Get(records, "EOF")) && table.Rows.Count < 1000)
                    {
                        table.Rows.Add(fields.Select(field =>
                        {
                            var value = com.Get(field, "Value");
                            return value is byte[] bytes ? $"({bytes.Length} bytes)" : Marshal.IsComObject(value) ? "(several values)" : value;
                        }).ToArray());
                        com.Call(records, "MoveNext");
                    }
                }
                finally
                {
                    com.Call(records, "Close");
                }
                return table;
            }
        }
    }

    /// <summary>
    /// Runs tests and inspections without the user when development/Run-Rubberduck.ps1 has left a
    /// signal file for this process with the folder for the results. Does nothing otherwise.
    /// </summary>
    public sealed class CommandLineToolSet : ICodeToolSet, IDisposable
    {
        private static readonly Logger Logger = LogManager.GetCurrentClassLogger();
        private readonly RubberduckParserState _state;
        private readonly IInspector _inspector;
        private readonly UnitTesting.ITestEngine _engine;
        private readonly TestRunMonitor _monitor;
        private readonly IFileSystem _files;
        private readonly IUiDispatcher _ui;
        private readonly string _folder;
        private readonly Timer _timer = new Timer { Interval = 1000 };
        private bool _requested;

        public CommandLineToolSet(RubberduckParserState state, IInspector inspector, UnitTesting.ITestEngine engine, TestRunMonitor monitor, IFileSystem files, IUiDispatcher ui)
        {
            _state = state;
            _inspector = inspector;
            _engine = engine;
            _monitor = monitor;
            _files = files;
            _ui = ui;
            var signal = _files.Path.Combine(_files.Path.GetTempPath(), $"rubberduck-run-{System.Diagnostics.Process.GetCurrentProcess().Id}.txt");
            _folder = _files.File.Exists(signal) ? _files.File.ReadAllText(signal).Trim() : null;
            if (!string.IsNullOrEmpty(_folder) && _files.Directory.Exists(_folder))
            {
                _timer.Tick += (s, e) => Step();
                _timer.Start();
            }
        }

        public IEnumerable<CodeTool> Tools() => new CodeTool[0];

        private void Step()
        {
            try
            {
                if (_state.Status == ParserState.Ready)
                {
                    _timer.Stop();
                    _inspector.FindIssuesAsync(_state, CancellationToken.None).ContinueWith(task => _ui.Invoke(() => Inspected(task)));
                }
                else if (_state.Status >= ParserState.Error && _state.Status != ParserState.Ready && _requested)
                {
                    Finish("The code could not be parsed: " + _state.Status);
                }
                else if (!_requested)
                {
                    _requested = true;
                    _state.OnParseRequested(this);
                }
            }
            catch (Exception exception)
            {
                Finish(exception.Message);
            }
        }

        private void Inspected(Task<IEnumerable<IInspectionResult>> task)
        {
            try
            {
                string Cell(string text) => "\"" + text.Replace("\"", "\"\"") + "\"";
                var rows = task.Result.OrderBy(result => result.QualifiedSelection.QualifiedName.ComponentName).ThenBy(result => result.QualifiedSelection.Selection.StartLine)
                    .Select(result => string.Join(",", Cell(result.Inspection.Severity.ToString()), Cell(result.Inspection.Name), Cell(result.QualifiedSelection.QualifiedName.ComponentName), result.QualifiedSelection.Selection.StartLine.ToString(), Cell(result.Description)));
                _files.File.WriteAllText(_files.Path.Combine(_folder, "inspections.csv"), "Severity,Inspection,Module,Line,Description\r\n" + string.Join("\r\n", rows) + "\r\n", new UTF8Encoding(true));
                var tests = _engine.Tests.ToList();
                if (tests.Count == 0 || !_engine.CanRun)
                {
                    Finish(tests.Count == 0 ? "" : "The tests cannot be run now.");
                    return;
                }
                _engine.TestRunCompleted += OnTested;
                _engine.Run(tests);
            }
            catch (Exception exception)
            {
                Finish((exception.InnerException ?? exception).Message);
            }
        }

        private void OnTested(object sender, UnitTesting.TestRunCompletedEventArgs e)
        {
            _engine.TestRunCompleted -= OnTested;
            _files.File.WriteAllText(_files.Path.Combine(_folder, "tests.xml"), _monitor.JUnit);
            Finish("");
        }

        private void Finish(string problem)
        {
            _timer.Stop();
            if (problem.Length > 0) Logger.Warn(problem);
            _files.File.WriteAllText(_files.Path.Combine(_folder, "done.txt"), problem);
        }

        public void Dispose() => _timer.Dispose();
    }
}
