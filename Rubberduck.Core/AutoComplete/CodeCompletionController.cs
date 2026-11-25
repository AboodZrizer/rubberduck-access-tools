using System;
using System.Collections.Generic;
using System.Drawing;
using System.IO.Abstractions;
using System.Linq;
using System.Runtime.InteropServices;
using System.Text.RegularExpressions;
using System.Windows.Forms;
using NLog;
using Rubberduck.CodeTools;
using Rubberduck.Settings;
using Rubberduck.VBEditor;
using Rubberduck.VBEditor.Events;
using Rubberduck.VBEditor.SafeComWrappers;
using Rubberduck.VBEditor.SafeComWrappers.Abstract;
using Rubberduck.VBEditor.WindowsApi;

namespace Rubberduck.AutoComplete
{
    /// <summary>
    /// Snippets by Tab, and a list of Access names (tables, fields, controls, ...) where the VBE offers none. A keyboard hook of
    /// the VBE's thread sees the keys before the VBE does; the list never takes the focus.
    /// </summary>
    public sealed class CodeCompletionController : IDisposable
    {
        private static readonly Logger Logger = LogManager.GetCurrentClassLogger();
        private readonly IVBE _vbe;
        private readonly EditingToolSet _snippets;
        private readonly AccessNames _names;
        private readonly Timer _update = new Timer { Interval = 70 };
        private readonly Timer _watch = new Timer { Interval = 200 };
        private readonly HookProc _proc;
        private IntPtr _hook;
        private CompletionPopup _popup;
        private AutoCompleteSettings.CompletionSettings _settings;
        private bool _vbeListShown;
        private bool _asked;
        private IntPtr _popupFocus;
        private NameRequest _request;
        private (QualifiedModuleName Module, int Line) _place;

        private SnippetExpansion _expansion;
        private int _field;
        private (QualifiedModuleName Module, int FirstLine) _expansionPlace;

        /// <summary>Alt+Enter in the code.</summary>
        internal static Action QuickFixesRequested;

        public CodeCompletionController(IVBE vbe, EditingToolSet snippets, IFileSystem files)
        {
            _vbe = vbe;
            _snippets = snippets;
            _names = new AccessNames(new AccessApplication(vbe, files));
            _proc = OnKey;
            _update.Tick += (s, e) => { _update.Stop(); Guarded(UpdateList); };
            _watch.Tick += (s, e) => Guarded(CheckFocus);
        }

        public void Apply(AutoCompleteSettings settings)
        {
            _settings = settings.Completion;
            var enabled = settings.IsEnabled && (_settings.Snippets || _settings.AccessNames);
            if (enabled && _hook == IntPtr.Zero)
            {
                using (var main = _vbe.MainWindow)
                {
                    _hook = SetWindowsHookEx(WH_KEYBOARD, _proc, IntPtr.Zero, GetWindowThreadProcessId(new IntPtr(main.HWnd), out _));
                }
                VbeNativeServices.IntelliSenseChanged += OnVbeList;
            }
            else if (!enabled)
            {
                Stop();
            }
        }

        private void Stop()
        {
            if (_hook != IntPtr.Zero)
            {
                UnhookWindowsHookEx(_hook);
                _hook = IntPtr.Zero;
                VbeNativeServices.IntelliSenseChanged -= OnVbeList;
            }
            CloseList();
            _expansion = null;
        }

        private void OnVbeList(object sender, IntelliSenseEventArgs e)
        {
            _vbeListShown = e.Visible;
            if (e.Visible)
            {
                CloseList();
            }
        }

        private static void Guarded(Action action)
        {
            try
            {
                action();
            }
            catch (Exception exception)
            {
                Logger.Debug(exception, "Code completion failed.");
            }
        }

        private IntPtr OnKey(int code, IntPtr key, IntPtr data)
        {
            if (code == HC_ACTION && (data.ToInt64() & 0x80000000) == 0)
            {
                var swallow = false;
                Guarded(() => swallow = HandleKey((Keys)key.ToInt32()));
                if (swallow)
                {
                    return new IntPtr(1);
                }
            }
            return CallNextHookEx(_hook, code, key, data);
        }

        private bool HandleKey(Keys key)
        {
            if (_settings == null || GetFocus().ToWindowType() != WindowType.CodePane)
            {
                return false;
            }
            var control = (GetKeyState((int)Keys.ControlKey) & 0x8000) != 0;
            var alt = (GetKeyState((int)Keys.Menu) & 0x8000) != 0;
            var shift = (GetKeyState((int)Keys.ShiftKey) & 0x8000) != 0;
            if (alt)
            {
                CloseList();
                if (key == Keys.Enter && !control && !shift && QuickFixesRequested != null)
                {
                    Later(() => QuickFixesRequested());
                    return true;
                }
                return false;
            }
            if (_popup != null && _popup.Visible && !control)
            {
                switch (key)
                {
                    case Keys.Down: _popup.Move(1); return true;
                    case Keys.Up: _popup.Move(-1); return true;
                    case Keys.PageDown: _popup.Move(CompletionPopup.Rows); return true;
                    case Keys.PageUp: _popup.Move(-CompletionPopup.Rows); return true;
                    case Keys.Escape: CloseList(); return true;
                    case Keys.Tab:
                    case Keys.Enter:
                        if (shift) break;
                        var name = _popup.Selected;
                        var request = _request;
                        var place = _place;
                        CloseList();
                        Later(() => Accept(name, request, place));
                        return true;
                    case Keys.Left:
                    case Keys.Right:
                    case Keys.Home:
                    case Keys.End: CloseList(); return false;
                }
            }
            if (key == Keys.Tab && !control && !shift && _settings.Snippets && !_vbeListShown)
            {
                if (_expansion != null && InExpansion())
                {
                    Later(NextField);
                    return true;
                }
                _expansion = null;
                var snippet = SnippetAtCaret();
                if (snippet != null)
                {
                    Later(() => Expand(snippet));
                    return true;
                }
                return false;
            }
            if (key == Keys.Escape || key == Keys.Enter)
            {
                _expansion = null;
                return false;
            }
            if (_settings.AccessNames && !_vbeListShown)
            {
                if (control && key == Keys.Space)
                {
                    if (FindRequest(out _, out _) == null)
                    {
                        return false;
                    }
                    _asked = true;
                    Restart();
                    return true;
                }
                if (!control && (key >= Keys.A && key <= Keys.Z || key >= Keys.D0 && key <= Keys.D9 || key >= Keys.Oem1 && key <= Keys.Oem102 || key >= Keys.Oemplus && key <= Keys.OemPeriod
                    || key == Keys.Space || key == Keys.Back || key == Keys.Delete || key == Keys.ProcessKey || key == Keys.Packet))
                {
                    Restart();
                }
            }
            return false;
        }

        private void Restart()
        {
            _update.Stop();
            _update.Start();
        }

        /// <summary>The code is changed after the hook returned.</summary>
        private static void Later(Action action)
        {
            var timer = new Timer { Interval = 10 };
            timer.Tick += (s, e) =>
            {
                timer.Dispose();
                Guarded(action);
            };
            timer.Start();
        }

        // ---- names

        private NameRequest FindRequest(out QualifiedModuleName module, out int line)
        {
            module = default;
            line = 0;
            if (!_vbe.IsInDesignMode)
            {
                return null;
            }
            using (var pane = _vbe.ActiveCodePane)
            {
                if (pane == null || pane.IsWrappingNullReference)
                {
                    return null;
                }
                var caret = pane.Selection;
                if (caret.StartLine != caret.EndLine || caret.StartColumn != caret.EndColumn)
                {
                    return null;
                }
                module = pane.QualifiedModuleName;
                line = caret.StartLine;
                using (var code = pane.CodeModule)
                {
                    // The procedure is enough, and much faster than a long module on every key.
                    var first = Math.Max(1, line - 300);
                    var count = Math.Min(code.CountOfLines, line + 25) - first + 1;
                    if (count <= 0)
                    {
                        return null;
                    }
                    return NameRequest.Find(VbaCode.Split(code.GetLines(first, count)), line - first, caret.StartColumn - 1);
                }
            }
        }

        private void UpdateList()
        {
            var asked = _asked;
            _asked = false;
            if (_vbeListShown || GetFocus().ToWindowType() != WindowType.CodePane)
            {
                CloseList();
                return;
            }
            var request = FindRequest(out var module, out var line);
            if (request == null)
            {
                CloseList();
                return;
            }
            var typed = request.Fragment.TrimStart('[');
            var names = _names.Get(request, module.ComponentName)
                .Select(name => (Name: name, Score: FuzzyMatch.Score(typed, name)))
                .Where(item => item.Score > 0)
                .OrderByDescending(item => typed.Length == 0 ? 0 : item.Score).ThenBy(item => item.Name, StringComparer.CurrentCultureIgnoreCase)
                .Select(item => item.Name).ToList();
            if (names.Count == 0 || !asked && names.Count == 1 && string.Equals(names[0], typed, StringComparison.OrdinalIgnoreCase) || !CaretRectangle(out var caret))
            {
                CloseList();
                return;
            }
            _request = request;
            _place = (module, line);
            _popupFocus = GetFocus();
            if (_popup == null)
            {
                _popup = new CompletionPopup();
                _popup.Picked += (s, e) =>
                {
                    var name = _popup.Selected;
                    var current = _request;
                    var place = _place;
                    CloseList();
                    Later(() => Accept(name, current, place));
                };
            }
            _popup.ShowNames(names, caret);
            _watch.Start();
        }

        private void CheckFocus()
        {
            if (_popup == null || !_popup.Visible)
            {
                _watch.Stop();
                return;
            }
            var moved = GetFocus() != _popupFocus;
            if (!moved)
            {
                using (var pane = _vbe.ActiveCodePane)
                {
                    moved = pane == null || pane.IsWrappingNullReference || pane.Selection.StartLine != _place.Line;
                }
            }
            if (moved)
            {
                CloseList();
            }
        }

        private void CloseList()
        {
            _update.Stop();
            _watch.Stop();
            if (_popup != null && _popup.Visible)
            {
                _popup.Hide();
            }
        }

        private void Accept(string name, NameRequest request, (QualifiedModuleName Module, int Line) place)
        {
            using (var pane = _vbe.ActiveCodePane)
            {
                if (name == null || pane == null || pane.IsWrappingNullReference || !pane.QualifiedModuleName.Equals(place.Module) || pane.Selection.StartLine != place.Line)
                {
                    return;
                }
                using (var module = pane.CodeModule)
                {
                    var line = module.GetLines(place.Line, 1);
                    var end = Math.Min(pane.Selection.StartColumn - 1, line.Length);
                    if (end < request.Start)
                    {
                        return;
                    }
                    var text = request.Text(name);
                    var right = line.Substring(end);
                    if (text.EndsWith("]") && right.StartsWith("]"))
                    {
                        right = right.Substring(1);
                    }
                    module.ReplaceLine(place.Line, line.Substring(0, request.Start) + text + right);
                    var column = module.GetLines(place.Line, 1).Length - right.Length + 1;
                    pane.Selection = new Selection(place.Line, column, place.Line, column);
                }
            }
        }

        // ---- snippets

        private string SnippetAtCaret()
        {
            using (var pane = _vbe.ActiveCodePane)
            {
                if (pane == null || pane.IsWrappingNullReference)
                {
                    return null;
                }
                var caret = pane.Selection;
                if (caret.StartLine != caret.EndLine || caret.StartColumn != caret.EndColumn)
                {
                    return null;
                }
                using (var module = pane.CodeModule)
                {
                    if (caret.StartLine > module.CountOfLines)
                    {
                        return null;
                    }
                    var line = module.GetLines(caret.StartLine, 1);
                    var word = Regex.Match(line, @"^\s*(\w+)\s*$");
                    return word.Success && caret.StartColumn - 1 == word.Groups[1].Index + word.Groups[1].Length
                        ? _snippets.ByShortcut(word.Groups[1].Value)
                        : null;
                }
            }
        }

        private void Expand(string snippet)
        {
            using (var pane = _vbe.ActiveCodePane)
            using (var module = pane.CodeModule)
            {
                var caret = pane.Selection;
                var line = module.GetLines(caret.StartLine, 1);
                var indent = line.Substring(0, line.Length - line.TrimStart().Length);
                var name = pane.QualifiedModuleName;
                var values = _snippets.SnippetValues(name, ActiveModuleEditor.Read(module), caret.StartLine - 1);
                var expansion = SnippetExpansion.Create(TemplateWords.FillTime(snippet, DateTime.Now), values, indent);
                module.ReplaceLine(caret.StartLine, VbaCode.Join(expansion.Lines));
                // The VBE may have reformatted a line: its columns are no longer known.
                for (var i = 0; i < expansion.Lines.Count; i++)
                {
                    var actual = module.GetLines(caret.StartLine + i, 1);
                    if (actual.Length != expansion.Lines[i].Length)
                    {
                        expansion.Fields.RemoveAll(field => field.Line == i && field.Name != null);
                    }
                    expansion.Lines[i] = actual;
                }
                _expansion = expansion;
                _expansionPlace = (name, caret.StartLine);
                _field = -1;
                SelectNext(pane, module);
            }
        }

        private bool InExpansion()
        {
            using (var pane = _vbe.ActiveCodePane)
            {
                return pane != null && !pane.IsWrappingNullReference && pane.QualifiedModuleName.Equals(_expansionPlace.Module)
                    && _field >= 0 && pane.Selection.StartLine == _expansionPlace.FirstLine + _expansion.Fields[_field].Line;
            }
        }

        private void NextField()
        {
            using (var pane = _vbe.ActiveCodePane)
            using (var module = pane.CodeModule)
            {
                var field = _expansion.Fields[_field];
                var changed = _expansion.Commit(field, module.GetLines(_expansionPlace.FirstLine + field.Line, 1));
                if (changed == null)
                {
                    _expansion = null;
                    return;
                }
                foreach (var line in changed)
                {
                    module.ReplaceLine(_expansionPlace.FirstLine + line, _expansion.Lines[line]);
                }
                SelectNext(pane, module);
            }
        }

        private void SelectNext(ICodePane pane, ICodeModule module)
        {
            var done = _expansion.Fields.Take(_field + 1).Select(f => f.Name).ToList();
            do
            {
                _field++;
            }
            while (_field < _expansion.Fields.Count - 1 && done.Contains(_expansion.Fields[_field].Name));

            var field = _expansion.Fields[_field];
            var line = _expansionPlace.FirstLine + field.Line;
            pane.Selection = new Selection(line, field.Column + 1, line, field.Column + field.Length + 1);
            if (_field == _expansion.Fields.Count - 1)
            {
                _expansion = null;
            }
        }

        public void Dispose()
        {
            Stop();
            _update.Dispose();
            _watch.Dispose();
            _popup?.Dispose();
            _popup = null;
        }

        // ---- Win32

        private const int WH_KEYBOARD = 2;
        private const int HC_ACTION = 0;
        private delegate IntPtr HookProc(int code, IntPtr key, IntPtr data);
        [StructLayout(LayoutKind.Sequential)] private struct RECT { public int Left, Top, Right, Bottom; }
        [StructLayout(LayoutKind.Sequential)] private struct POINT { public int X, Y; }
        [StructLayout(LayoutKind.Sequential)] private struct GUITHREADINFO { public int cbSize, flags; public IntPtr hwndActive, hwndFocus, hwndCapture, hwndMenuOwner, hwndMoveSize, hwndCaret; public RECT rcCaret; }
        [DllImport("user32.dll")] private static extern IntPtr SetWindowsHookEx(int id, HookProc proc, IntPtr module, uint thread);
        [DllImport("user32.dll")] private static extern bool UnhookWindowsHookEx(IntPtr hook);
        [DllImport("user32.dll")] private static extern IntPtr CallNextHookEx(IntPtr hook, int code, IntPtr key, IntPtr data);
        [DllImport("user32.dll")] private static extern uint GetWindowThreadProcessId(IntPtr window, out uint process);
        [DllImport("user32.dll")] private static extern IntPtr GetFocus();
        [DllImport("user32.dll")] private static extern short GetKeyState(int key);
        [DllImport("user32.dll")] private static extern bool GetGUIThreadInfo(uint thread, ref GUITHREADINFO info);
        [DllImport("user32.dll")] private static extern bool ClientToScreen(IntPtr window, ref POINT point);
        [DllImport("kernel32.dll")] private static extern uint GetCurrentThreadId();

        private static bool CaretRectangle(out Rectangle caret)
        {
            caret = Rectangle.Empty;
            var info = new GUITHREADINFO { cbSize = Marshal.SizeOf(typeof(GUITHREADINFO)) };
            if (!GetGUIThreadInfo(GetCurrentThreadId(), ref info) || info.hwndCaret == IntPtr.Zero)
            {
                return false;
            }
            var point = new POINT { X = info.rcCaret.Left, Y = info.rcCaret.Top };
            ClientToScreen(info.hwndCaret, ref point);
            caret = new Rectangle(point.X, point.Y, 1, Math.Max(12, info.rcCaret.Bottom - info.rcCaret.Top));
            return true;
        }
    }

    /// <summary>Names of the open Access database, remembered for a short time.</summary>
    internal sealed class AccessNames
    {
        private static readonly TimeSpan Lifetime = TimeSpan.FromSeconds(60);
        private readonly AccessApplication _access;
        private readonly Dictionary<string, (DateTime Read, IReadOnlyList<string> Names)> _cache = new Dictionary<string, (DateTime, IReadOnlyList<string>)>(StringComparer.OrdinalIgnoreCase);

        public AccessNames(AccessApplication access)
        {
            _access = access;
        }

        private IReadOnlyList<string> Cached(string key, Func<IEnumerable<string>> read)
        {
            if (_cache.TryGetValue(key, out var entry) && DateTime.UtcNow - entry.Read < Lifetime)
            {
                return entry.Names;
            }
            IReadOnlyList<string> names;
            try
            {
                names = read().Distinct(StringComparer.OrdinalIgnoreCase).ToList();
            }
            catch (Exception exception) when (exception is COMException || exception is InvalidOperationException)
            {
                names = new string[0]; // not Access, no database, or the table cannot be reached
            }
            _cache[key] = (DateTime.UtcNow, names);
            return names;
        }

        private static readonly string[] AnnotationNames = ("Folder Description ModuleDescription VariableDescription Ignore IgnoreModule TestModule TestMethod IgnoreTest ModuleInitialize ModuleCleanup TestInitialize TestCleanup " +
            "PredeclaredId Exposed Interface EntryPoint DefaultMember Enumerator ExcelHotkey MemberAttribute ModuleAttribute VariableAttribute NoIndent Obsolete").Split(' ');

        public IReadOnlyList<string> Get(NameRequest request, string module)
        {
            switch (request.Kind)
            {
                case NameKind.Annotations: return AnnotationNames;
                case NameKind.TableObjects: return Cached("tables", () => _access.TableNames());
                case NameKind.QueryObjects: return Cached("queries", () => _access.QueryNames());
                case NameKind.Tables: return Cached("tables", () => _access.TableNames()).Concat(Cached("queries", () => _access.QueryNames())).ToList();
                case NameKind.Forms: return Cached("forms", () => _access.Objects().Where(o => o.Type == 2).Select(o => o.Name));
                case NameKind.Reports: return Cached("reports", () => _access.Objects().Where(o => o.Type == 3).Select(o => o.Name));
                case NameKind.Macros: return Cached("macros", () => _access.Objects().Where(o => o.Type == 4).Select(o => o.Name));
                case NameKind.FormControls:
                case NameKind.ReportControls:
                    var (type, owner) = request.Sources[0] == NameRequest.Me ? Owner(module) : (request.Kind == NameKind.FormControls ? 2 : 3, request.Sources[0]);
                    return owner == null ? new string[0] : Cached($"controls{type} {owner}", () => _access.ControlNames(type, owner));
                default:
                    return request.Sources.SelectMany(source => Fields(source, module)).Distinct(StringComparer.OrdinalIgnoreCase).ToList();
            }
        }

        private static (int Type, string Name) Owner(string module) =>
            module.StartsWith("Form_", StringComparison.OrdinalIgnoreCase) ? (2, module.Substring(5))
            : module.StartsWith("Report_", StringComparison.OrdinalIgnoreCase) ? (3, module.Substring(7)) : (0, null);

        private IEnumerable<string> Fields(string source, string module)
        {
            if (source == NameRequest.Me)
            {
                var (type, owner) = Owner(module);
                if (owner == null)
                {
                    return new string[0];
                }
                var record = Cached($"source{type} {owner}", () => new[] { _access.RecordSource(type, owner) });
                return record.Count == 0 || string.IsNullOrEmpty(record[0]) || record[0] == NameRequest.Me ? new string[0] : Fields(record[0], module);
            }
            if (Regex.IsMatch(source, @"^\s*(?:SELECT|TRANSFORM|PARAMETERS)\b", RegexOptions.IgnoreCase))
            {
                return Regex.Matches(source, @"\bAS\s+(\[[^\]]+\]|\w+)\s*(?=,|\bFROM\b)", RegexOptions.IgnoreCase).Cast<Match>().Select(m => m.Groups[1].Value.Trim('[', ']'))
                    .Concat(NameRequest.SqlSources(source).Values.SelectMany(table => Fields(table, module)));
            }
            return Cached("fields " + source, () => _access.FieldNames(source));
        }
    }

    /// <summary>List below the caret that never takes the focus.</summary>
    internal sealed class CompletionPopup : Form
    {
        public const int Rows = 10;
        private IReadOnlyList<string> _names = new string[0];
        private int _selected;
        private int _top;
        private int _row = 18;

        public event EventHandler Picked;

        public CompletionPopup()
        {
            FormBorderStyle = FormBorderStyle.None;
            ShowInTaskbar = false;
            StartPosition = FormStartPosition.Manual;
            AutoScaleMode = AutoScaleMode.None;
            DoubleBuffered = true;
            BackColor = SystemColors.Window;
            Font = SystemFonts.MessageBoxFont;
            AccessibleName = "Rubberduck completion";
            Text = "Rubberduck completion";
        }

        protected override bool ShowWithoutActivation => true;

        protected override CreateParams CreateParams
        {
            get
            {
                var parameters = base.CreateParams;
                parameters.ExStyle |= 0x08000000 /* NOACTIVATE */ | 0x80 /* TOOLWINDOW */ | 0x8 /* TOPMOST */;
                parameters.ClassStyle |= 0x20000 /* DROPSHADOW */;
                return parameters;
            }
        }

        public string Selected => _selected >= 0 && _selected < _names.Count ? _names[_selected] : null;

        public void ShowNames(IReadOnlyList<string> names, Rectangle caret)
        {
            _names = names;
            _selected = 0;
            _top = 0;
            _row = TextRenderer.MeasureText("Wg", Font).Height + 3;
            var width = Math.Min(420, Math.Max(160, names.Take(200).Max(name => TextRenderer.MeasureText(name, Font).Width) + 30));
            var size = new Size(width, _row * Math.Min(Rows, names.Count) + 2);
            var area = Screen.FromPoint(caret.Location).WorkingArea;
            var y = caret.Bottom + 2 + size.Height > area.Bottom ? caret.Top - size.Height - 2 : caret.Bottom + 2;
            Bounds = new Rectangle(Math.Max(area.Left, Math.Min(caret.Left, area.Right - size.Width)), y, size.Width, size.Height);
            if (!Visible)
            {
                Show();
            }
            Invalidate();
        }

        public new void Move(int rows)
        {
            _selected = Math.Max(0, Math.Min(_names.Count - 1, _selected + rows));
            _top = Math.Max(Math.Min(_top, _selected), _selected - Rows + 1);
            Invalidate();
        }

        protected override void OnPaint(PaintEventArgs e)
        {
            for (var i = 0; i < Rows && _top + i < _names.Count; i++)
            {
                var bounds = new Rectangle(1, 1 + i * _row, Width - 2, _row);
                var selected = _top + i == _selected;
                e.Graphics.FillRectangle(selected ? SystemBrushes.Highlight : SystemBrushes.Window, bounds);
                TextRenderer.DrawText(e.Graphics, _names[_top + i], Font, Rectangle.Inflate(bounds, -4, 0), selected ? SystemColors.HighlightText : SystemColors.WindowText,
                    TextFormatFlags.VerticalCenter | TextFormatFlags.Left | TextFormatFlags.EndEllipsis | TextFormatFlags.NoPrefix);
            }
            if (_names.Count > Rows)
            {
                var track = Height - 2;
                var thumb = Math.Max(8, track * Rows / _names.Count);
                e.Graphics.FillRectangle(SystemBrushes.ControlDark, Width - 5, 1 + (track - thumb) * _top / (_names.Count - Rows), 4, thumb);
            }
            e.Graphics.DrawRectangle(SystemPens.ControlDark, 0, 0, Width - 1, Height - 1);
        }

        protected override void OnMouseDown(MouseEventArgs e)
        {
            var index = _top + (e.Y - 1) / _row;
            if (index >= 0 && index < _names.Count)
            {
                _selected = index;
                Picked?.Invoke(this, EventArgs.Empty);
            }
        }

        protected override void OnMouseWheel(MouseEventArgs e) => Move(e.Delta > 0 ? -3 : 3);

        protected override void WndProc(ref Message m)
        {
            if (m.Msg == 0x21 /* WM_MOUSEACTIVATE */)
            {
                m.Result = new IntPtr(3); // MA_NOACTIVATE
                return;
            }
            base.WndProc(ref m);
        }
    }
}
