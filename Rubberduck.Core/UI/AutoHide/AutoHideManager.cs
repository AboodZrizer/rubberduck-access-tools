using System;
using System.Collections.Generic;
using System.Drawing;
using System.IO.Abstractions;
using System.Linq;
using System.Runtime.InteropServices;
using System.Text;
using System.Windows.Forms;
using NLog;
using Rubberduck.Resources;
using Rubberduck.VBEditor.SafeComWrappers;
using Rubberduck.VBEditor.SafeComWrappers.Abstract;
using Timer = System.Windows.Forms.Timer;

namespace Rubberduck.UI.AutoHide
{
    /// <summary>A window that can be auto-hidden, as listed in menus.</summary>
    public sealed class AutoHideWindowInfo
    {
        public AutoHideWindowInfo(string id, string title, bool enabled, EdgeSide side, bool shown)
        {
            Id = id;
            Title = title;
            Enabled = enabled;
            Side = side;
            Shown = shown;
        }

        public string Id { get; }
        public string Title { get; }
        public bool Enabled { get; }
        public EdgeSide Side { get; }
        public bool Shown { get; }
    }

    public interface IAutoHideManager : IDisposable
    {
        /// <summary>Starts managing the windows. Must be called on the VBE's UI thread.</summary>
        void Start();

        IReadOnlyList<AutoHideWindowInfo> Windows { get; }

        void SetEnabled(string id, bool enabled);
        void SetSide(string id, EdgeSide side);

        /// <summary>Shows an auto-hidden window in its docked place, or collapses it again.</summary>
        void Toggle(string id);

        /// <summary>Content shown in a strip directly above the code area (the module tabs), <paramref name="height"/> pixels high.</summary>
        void SetTopContent(Control content, int height);

        /// <summary>Shows or hides the strip above the code area (remembered per user).</summary>
        bool TopContentVisible { get; set; }
    }

    /// <summary>One window the manager can auto-hide: a VBE window (by type) or a Rubberduck panel (by its presenter).</summary>
    public sealed class AutoHideCandidate
    {
        public AutoHideCandidate(string id, string title, EdgeSide defaultSide, bool enabledByDefault, Func<IVBE, IWindow> find, Action show = null, string caption = null)
        {
            Caption = caption;
            Id = id;
            Title = title;
            DefaultSide = defaultSide;
            EnabledByDefault = enabledByDefault;
            Find = find;
            Show = show;
        }

        public string Id { get; }
        public string Title { get; }
        public EdgeSide DefaultSide { get; }
        public bool EnabledByDefault { get; }
        public Func<IVBE, IWindow> Find { get; }

        /// <summary>Caption of a window found by caption; null when it is found by window type.</summary>
        public string Caption { get; }

        /// <summary>Optional way to show the window (Rubberduck panels use their presenter, which docks them on first use).</summary>
        public Action Show { get; }
    }

    /// <summary>
    /// Visual Studio-style auto-hide for VBE tool windows, reimplemented after VbeTabDock's <c>AutoHideManager</c>.
    /// An auto-hidden window is hidden with <c>Window.Visible</c> and listed as a tab on an edge bar; clicking the tab shows
    /// it in its own docked place (the VBE re-lays out; no window is reparented or restyled), and it collapses again as soon
    /// as the keyboard focus moves elsewhere in the VBE. Unlike VbeTabDock, the edge bars are child windows of the VBE placed
    /// in space taken from the code area (the MDI client is narrowed by one bar thickness), so they never cover code.
    /// Everything is restored when auto-hide is turned off and when Rubberduck disconnects.
    /// </summary>
    public sealed class AutoHideManager : IAutoHideManager
    {
        private const int TickMs = 150;
        private const int MaxFailures = 5;
        private const int DiscoverEveryTicks = 14;
        private const int PinEveryTicks = 3;
        public const string DiscoveredPrefix = "tw:";
        private int _ticks;
        private static readonly Logger Logger = LogManager.GetCurrentClassLogger();

        private readonly IVBE _vbe;
        private readonly List<AutoHideCandidate> _candidates;
        private readonly string _settingsPath;
        private readonly IFileSystem _fileSystem;
        private readonly Dictionary<string, State> _states = new Dictionary<string, State>();
        private readonly Dictionary<EdgeSide, EdgeBar> _bars = new Dictionary<EdgeSide, EdgeBar>();
        private AutoHideSettings _settings;
        private Timer _timer;
        private IntPtr _main;
        private Rectangle _natural;
        private Rectangle _applied;
        private IntPtr _lastFocus;
        private bool _ticking;
        private bool _disposed;
        private int _failures;
        private ContextMenuStrip _menu;
        private Control _topContent;
        private int _topHeight;
        private VbeChildHost _topHost;

        private sealed class State
        {
            public IWindow Window;
            public bool Engaged;
            public bool OriginalVisible;
            public bool Shown;
            public bool WasDocked;
            public Rectangle FlyoutRect;
            public int AdjustWidth;
            public int AdjustHeight;
        }

        public AutoHideManager(IVBE vbe, IFileSystem fileSystem, IEnumerable<AutoHideCandidate> candidates, string settingsPath = null)
        {
            _vbe = vbe;
            _fileSystem = fileSystem;
            _candidates = candidates.ToList();
            _settingsPath = settingsPath ?? fileSystem.Path.Combine(ApplicationConstants.RUBBERDUCK_FOLDER_PATH, "AutoHide.xml");
            foreach (var candidate in _candidates)
            {
                _states[candidate.Id] = new State();
            }
        }

        public void Start()
        {
            if (_disposed || _timer != null)
            {
                return;
            }
            _settings = AutoHideSettings.Load(_fileSystem, _settingsPath, Defaults);
            foreach (var candidate in _candidates)
            {
                _settings.GetOrAdd(candidate.Id, candidate.DefaultSide);
            }
            // Panels of other add-ins chosen in an earlier session: their windows may be created later.
            foreach (var entry in _settings.Windows.Where(entry => entry.Id.StartsWith(DiscoveredPrefix, StringComparison.Ordinal)).ToList())
            {
                AddDiscovered(entry.Id.Substring(DiscoveredPrefix.Length), entry.Side);
            }
            using (var mainWindow = _vbe.MainWindow)
            {
                _main = new IntPtr(mainWindow.HWnd);
            }
            _timer = new Timer { Interval = TickMs };
            _timer.Tick += (s, e) => Tick();
            _timer.Start();
        }

        private AutoHideSettings Defaults()
        {
            var settings = new AutoHideSettings();
            foreach (var candidate in _candidates)
            {
                settings.Windows.Add(new AutoHideEntry { Id = candidate.Id, Enabled = candidate.EnabledByDefault, Side = candidate.DefaultSide });
            }
            return settings;
        }

        public IReadOnlyList<AutoHideWindowInfo> Windows =>
            _candidates.Select(candidate =>
            {
                var entry = _settings?.Get(candidate.Id);
                return new AutoHideWindowInfo(candidate.Id, candidate.Title, entry?.Enabled ?? false, entry?.Side ?? candidate.DefaultSide, _states[candidate.Id].Shown);
            }).ToList();

        public void SetEnabled(string id, bool enabled)
        {
            var candidate = _candidates.FirstOrDefault(c => c.Id == id);
            if (candidate == null || _settings == null)
            {
                return;
            }
            var entry = _settings.GetOrAdd(id, candidate.DefaultSide);
            if (entry.Enabled == enabled)
            {
                return;
            }
            entry.Enabled = enabled;
            SaveSettings();
            if (!enabled)
            {
                // Like Visual Studio's pin: the window docks back, visible.
                Disengage(id, visible: true);
            }
            Tick();
        }

        public void SetTopContent(Control content, int height)
        {
            _topContent = content;
            _topHeight = height;
            Tick();
        }

        public bool TopContentVisible
        {
            get => _settings?.TabsVisible ?? true;
            set
            {
                if (_settings == null || _settings.TabsVisible == value)
                {
                    return;
                }
                _settings.TabsVisible = value;
                SaveSettings();
                Tick();
            }
        }

        public void SetSide(string id, EdgeSide side)
        {
            var entry = _settings?.Get(id);
            if (entry == null || entry.Side == side)
            {
                return;
            }
            entry.Side = side;
            SaveSettings();
            Tick();
        }

        public void Toggle(string id)
        {
            if (!_states.TryGetValue(id, out var state) || !state.Engaged || state.Window == null)
            {
                return;
            }
            try
            {
                if (state.Window.IsVisible)
                {
                    Collapse(id, state);
                    FocusCode();
                    return;
                }
                foreach (var other in _states.Where(pair => pair.Key != id && pair.Value.Shown).ToList())
                {
                    Collapse(other.Key, other.Value);
                }
                FlyOut(id, state);
            }
            catch (COMException exception)
            {
                Logger.Warn(exception, "Showing an auto-hidden window failed.");
            }
            Tick();
        }

        /// <summary>Shows the window floating against its edge bar, over the code area, and gives it the focus.</summary>
        private void FlyOut(string id, State state)
        {
            var entry = _settings.Get(id);
            if (!state.Window.IsVisible)
            {
                state.Window.IsVisible = true;
            }
            Undock(state);
            if (entry != null && TryGetScreenRect(CodeArea(), out var code) && _bars.TryGetValue(entry.Side, out var bar) && bar.IsHandleCreated
                && GetWindowRect(bar.Handle, out var barRect))
            {
                var rect = AutoHideLayout.FlyoutRect(entry.Side, code, Rectangle.FromLTRB(barRect.Left, barRect.Top, barRect.Right, barRect.Bottom),
                    entry.FlyoutSize, (int)(160 * DpiScale()));
                try
                {
                    state.Window.Left = rect.Left;
                    state.Window.Top = rect.Top;
                    state.Window.Width = rect.Width;
                    state.Window.Height = rect.Height;
                    state.FlyoutRect = rect;
                    state.AdjustWidth = 0;
                    state.AdjustHeight = 0;

                    // Verified in Access x64: the VBE's Left/Top for a floating window are not plain screen coordinates
                    // (they shift with the main window's frame), and Windows 10/11 add invisible resize borders. So the
                    // visible frame actually obtained is measured and the placement corrected by the difference once.
                    var palette = FindPane(state.Window);
                    Logger.Debug("Flyout {0}: target {1}, window {2:X}.", id, rect, palette.ToInt64());
                    if (palette != IntPtr.Zero
                        && DwmGetWindowAttribute(palette, DWMWA_EXTENDED_FRAME_BOUNDS, out var visible, Marshal.SizeOf(typeof(RECT))) == 0)
                    {
                        int dx = rect.Left - visible.Left, dy = rect.Top - visible.Top;
                        int dw = rect.Width - (visible.Right - visible.Left), dh = rect.Height - (visible.Bottom - visible.Top);
                        if ((dx | dy | dw | dh) != 0 && Math.Abs(dx) < 200 && Math.Abs(dy) < 200 && Math.Abs(dw) < 200 && Math.Abs(dh) < 200)
                        {
                            state.Window.Left = rect.Left + dx;
                            state.Window.Top = rect.Top + dy;
                            state.Window.Width = rect.Width + dw;
                            state.Window.Height = rect.Height + dh;
                            state.AdjustWidth = dw;
                            state.AdjustHeight = dh;
                        }
                    }
                }
                catch (COMException exception)
                {
                    Logger.Debug(exception, "Placing a flown-out window failed (it may have been docked again).");
                }
            }
            state.Shown = true;
            state.Window.SetFocus();
            _lastFocus = GetFocus();
        }

        /// <summary>Floats a docked window (it must be visible), remembering that it was docked so it can go back.</summary>
        private void Undock(State state)
        {
            try
            {
                var window = state.Window;
                using (var frame = window.LinkedWindowFrame)
                {
                    if (frame == null || frame.IsWrappingNullReference || frame.Type != WindowKind.MainWindow)
                    {
                        return;
                    }
                }
                using (var main = _vbe.MainWindow)
                using (var linked = main.LinkedWindows)
                {
                    linked.Remove(state.Window);
                }
                state.WasDocked = true;
            }
            catch (COMException exception)
            {
                Logger.Debug(exception, "Undocking an auto-hidden window failed.");
            }
        }

        private void FocusCode()
        {
            using (var pane = _vbe.ActiveCodePane)
            {
                if (pane != null && !pane.IsWrappingNullReference)
                {
                    pane.Show();
                }
            }
        }

        private void Collapse(string id, State state)
        {
            try
            {
                RememberFlyoutSize(id, state);
                state.Window.IsVisible = false;
            }
            catch (COMException exception)
            {
                Logger.Debug(exception, "Collapsing an auto-hidden window failed.");
            }
            state.Shown = false;
        }

        /// <summary>Keeps the width (left/right) or height (bottom) the user gave the flown-out window.</summary>
        private void RememberFlyoutSize(string id, State state)
        {
            var entry = _settings.Get(id);
            if (entry == null || state.FlyoutRect == Rectangle.Empty)
            {
                return;
            }
            var size = entry.Side == EdgeSide.Bottom ? state.Window.Height - state.AdjustHeight : state.Window.Width - state.AdjustWidth;
            var placed = entry.Side == EdgeSide.Bottom ? state.FlyoutRect.Height : state.FlyoutRect.Width;
            if (size > 0 && Math.Abs(size - placed) > 4 && size != entry.FlyoutSize)
            {
                entry.FlyoutSize = size;
                SaveSettings();
            }
            state.FlyoutRect = Rectangle.Empty;
        }

        private void Tick()
        {
            if (_disposed || _ticking || _settings == null)
            {
                return;
            }
            _ticking = true;
            try
            {
                if (_main == IntPtr.Zero || !IsWindowVisible(_main) || IsIconic(_main))
                {
                    HideBars();
                    return;
                }

                var focus = GetFocus();
                var busy = InMenuOrMoveSize() || Control.MouseButtons != MouseButtons.None || !IsWindowEnabled(_main);
                if (_ticks++ % DiscoverEveryTicks == 0)
                {
                    Discover();
                }
                foreach (var candidate in _candidates.ToList())
                {
                    var entry = _settings.Get(candidate.Id);
                    var state = _states[candidate.Id];
                    if (entry == null || !entry.Enabled)
                    {
                        continue;
                    }
                    try
                    {
                        TickCandidate(candidate, state, ref focus, busy);
                    }
                    catch (COMException exception)
                    {
                        // The window is gone (its add-in was unloaded): look for it again later.
                        Logger.Debug(exception, "An auto-hidden window is no longer available.");
                        state.Window?.Dispose();
                        state.Window = null;
                        state.Engaged = false;
                        state.Shown = false;
                    }
                }
                if (_ticks % PinEveryTicks == 0)
                {
                    UpdatePins(busy);
                }
                if (!busy)
                {
                    // A focus change during a click (button still down) must still count once the button is released.
                    _lastFocus = focus;
                }
                Layout();
                _failures = 0;
            }
            catch (Exception exception)
            {
                if (++_failures == 1)
                {
                    Logger.Warn(exception, "Auto-hide update failed; retrying.");
                }
                if (_failures >= MaxFailures * 20)
                {
                    Logger.Warn("Auto-hide stopped after repeated failures; restoring windows.");
                    RestoreAll();
                    _timer?.Stop();
                }
            }
            finally
            {
                _ticking = false;
            }
        }

        private void TickCandidate(AutoHideCandidate candidate, State state, ref IntPtr focus, bool busy)
        {
            if (!EnsureWindow(candidate, state))
            {
                return;
            }
            if (!state.Engaged)
            {
                Engage(candidate.Id, state);
                return;
            }

            var visible = state.Window.IsVisible;
            if (visible && !state.Shown)
            {
                // Shown through the VBE or a Rubberduck command rather than the edge bar: fly it out.
                Layout();
                FlyOut(candidate.Id, state);
                focus = GetFocus();
            }
            else if (!visible)
            {
                state.Shown = false;
            }

            if (state.Shown)
            {
                var pane = FindPane(state.Window);
                var collapse = AutoHideLayout.ShouldCollapse(
                    focusKnown: pane != IntPtr.Zero && focus != IntPtr.Zero,
                    focusInVbe: focus != IntPtr.Zero && GetAncestor(focus, GA_ROOTOWNER) == _main,
                    focusInWindow: pane != IntPtr.Zero && (focus == pane || IsChild(pane, focus)),
                    focusMovedSinceShown: focus != _lastFocus,
                    modalOrMenu: busy);
                if (collapse)
                {
                    Collapse(candidate.Id, state);
                }
            }
        }

        private bool EnsureWindow(AutoHideCandidate candidate, State state)
        {
            if (state.Window != null && !state.Window.IsWrappingNullReference)
            {
                return true;
            }
            state.Window = candidate.Find(_vbe);
            return state.Window != null && !state.Window.IsWrappingNullReference;
        }

        private void Engage(string id, State state)
        {
            state.OriginalVisible = state.Window.IsVisible;
            state.Engaged = true;
            state.Shown = false;
            // A docked window is floated once (it has to be visible for that), so that it can later fly out over the code
            // instead of making the VBE re-lay out its docked windows.
            if (!state.OriginalVisible)
            {
                state.Window.IsVisible = true;
            }
            Undock(state);
            state.Window.IsVisible = false;
            Logger.Info("Auto-hide engaged for {0} (was visible: {1}, was docked: {2}).", id, state.OriginalVisible, state.WasDocked);
        }

        private void Disengage(string id, bool visible)
        {
            if (!_states.TryGetValue(id, out var state) || !state.Engaged)
            {
                return;
            }
            try
            {
                if (state.Window != null && !state.Window.IsWrappingNullReference)
                {
                    if (state.WasDocked)
                    {
                        // Dock it back (the VBE chooses the place, as for any window docked through its object model).
                        state.Window.IsVisible = true;
                        using (var main = _vbe.MainWindow)
                        using (var linked = main.LinkedWindows)
                        {
                            linked.Add(state.Window);
                        }
                        state.WasDocked = false;
                    }
                    state.Window.IsVisible = visible;
                }
            }
            catch (COMException exception)
            {
                Logger.Debug(exception, "Restoring an auto-hidden window failed.");
            }
            state.Engaged = false;
            state.Shown = false;
            Logger.Info("Auto-hide released for {0}.", id);
        }

        private void RestoreAll()
        {
            foreach (var pair in _states.ToList())
            {
                if (pair.Value.Engaged)
                {
                    Disengage(pair.Key, pair.Value.OriginalVisible);
                }
            }
            RestoreCodeArea();
            HideBars();
        }

        /// <summary>Reserves space for the bars next to the code area and places them there.</summary>
        private void Layout()
        {
            var items = new Dictionary<EdgeSide, List<EdgeBarItem>>();
            foreach (var candidate in _candidates)
            {
                var entry = _settings.Get(candidate.Id);
                var state = _states[candidate.Id];
                if (entry == null || !entry.Enabled || !state.Engaged)
                {
                    continue;
                }
                if (!items.TryGetValue(entry.Side, out var list))
                {
                    items[entry.Side] = list = new List<EdgeBarItem>();
                }
                list.Add(new EdgeBarItem(candidate.Id, candidate.Title, state.Shown));
            }

            var mdi = CodeArea();
            if (mdi == IntPtr.Zero || !TryGetChildRect(mdi, out var current))
            {
                HideBars();
                return;
            }
            if (current != _applied)
            {
                _natural = current; // the VBE laid out its windows again
            }

            var topHeight = _topContent != null && TopContentVisible ? _topHeight : 0;
            var reservation = AutoHideLayout.Reserve(_natural, items.Keys, EdgeBar.ThicknessFor(DpiScale()), topHeight);
            if (reservation.CodeArea != current)
            {
                MoveWindow(mdi, reservation.CodeArea.X, reservation.CodeArea.Y, reservation.CodeArea.Width, reservation.CodeArea.Height, true);
            }
            _applied = reservation.CodeArea;
            PlaceTopContent(reservation.Top);

            foreach (EdgeSide side in Enum.GetValues(typeof(EdgeSide)))
            {
                if (!reservation.Bars.TryGetValue(side, out var rect) || !items.TryGetValue(side, out var list))
                {
                    if (_bars.TryGetValue(side, out var unused) && unused.IsHandleCreated)
                    {
                        ShowWindow(unused.Handle, SW_HIDE);
                    }
                    continue;
                }
                var bar = GetBar(side);
                bar.SetItems(list);
                SetWindowPos(bar.Handle, HWND_TOP, rect.X, rect.Y, rect.Width, rect.Height, SWP_NOACTIVATE | SWP_SHOWWINDOW);
            }
        }

        private void PlaceTopContent(Rectangle rect)
        {
            if (_topContent == null)
            {
                return;
            }
            if (rect.IsEmpty)
            {
                if (_topHost != null && _topHost.IsHandleCreated)
                {
                    ShowWindow(_topHost.Handle, SW_HIDE);
                }
                return;
            }
            if (_topHost == null)
            {
                _topHost = new VbeChildHost(_main);
                _topHost.CreateControl();
                _topContent.Dock = DockStyle.Fill;
                _topHost.Controls.Add(_topContent);
            }
            SetWindowPos(_topHost.Handle, HWND_TOP, rect.X, rect.Y, rect.Width, rect.Height, SWP_NOACTIVATE | SWP_SHOWWINDOW);
        }

        private EdgeBar GetBar(EdgeSide side)
        {
            if (_bars.TryGetValue(side, out var bar))
            {
                return bar;
            }
            bar = new EdgeBar(side, _main);
            bar.CreateControl();
            bar.TabClicked += (s, e) => Toggle(e.Id);
            bar.TabMenuRequested += (s, e) => ShowTabMenu(e.Id, e.ScreenLocation);
            _bars[side] = bar;
            return bar;
        }

        private readonly Dictionary<string, PinButton> _pins = new Dictionary<string, PinButton>();

        private AutoHideCandidate AddDiscovered(string caption, EdgeSide side)
        {
            var candidate = new AutoHideCandidate(DiscoveredPrefix + caption, caption, side, false,
                vbe => AutoHideCandidates.FindWindow(vbe, window => window.Type == WindowKind.ToolWindow && window.Caption == caption), null, caption);
            _candidates.Add(candidate);
            _states[candidate.Id] = new State();
            return candidate;
        }

        /// <summary>Adds every visible tool window of any add-in (MZ-Tools included) that is not managed yet.</summary>
        private void Discover()
        {
            using (var windows = _vbe.Windows)
            {
                foreach (var window in windows)
                {
                    using (window)
                    {
                        if (window.Type != WindowKind.ToolWindow || !window.IsVisible)
                        {
                            continue;
                        }
                        var caption = window.Caption;
                        if (!string.IsNullOrWhiteSpace(caption) && _candidates.All(candidate => candidate.Caption != caption))
                        {
                            AddDiscovered(caption, EdgeSide.Right);
                        }
                    }
                }
            }
        }

        /// <summary>Puts a pin on the caption of every visible panel: docked panels auto-hide, flown-out ones dock again.</summary>
        private void UpdatePins(bool busy)
        {
            var wanted = new Dictionary<string, (AutoHideCandidate Candidate, bool Pinned)>();
            foreach (var candidate in _candidates)
            {
                var state = _states[candidate.Id];
                try
                {
                    if (EnsureWindow(candidate, state) && state.Window.IsVisible)
                    {
                        wanted[state.Window.Caption] = (candidate, !state.Engaged);
                    }
                }
                catch (COMException)
                {
                    state.Window?.Dispose();
                    state.Window = null;
                }
            }

            var found = new HashSet<string>();
            var panes = busy ? new Dictionary<string, IntPtr>() : FindPanes(wanted.Keys);
            foreach (var pane in panes)
            {
                var (candidate, pinned) = wanted[pane.Key];
                found.Add(candidate.Id);
                var palette = GetParent(pane.Value) == IntPtr.Zero || GetAncestor(pane.Value, GA_ROOT) == pane.Value;
                if (!GetWindowRect(pane.Value, out var r))
                {
                    continue;
                }
                var scale = DpiScale();
                int size = (int)(16 * scale), border = palette ? (int)(8 * scale) : 0;
                var location = new Point(r.Right - border - (int)(46 * scale), r.Top + (int)((palette ? 8 : 3) * scale));
                if (r.Right - r.Left < 4 * size || r.Bottom - r.Top < size)
                {
                    found.Remove(candidate.Id); // squeezed to nothing
                    continue;
                }
                if (_pins.TryGetValue(candidate.Id, out var pin) && pin.OwnerWindow != (palette ? pane.Value : _main))
                {
                    pin.Dispose();
                    _pins.Remove(candidate.Id);
                    pin = null;
                }
                if (pin == null)
                {
                    pin = new PinButton(candidate.Title, palette ? pane.Value : _main);
                    _pins[candidate.Id] = pin;
                    var id = candidate.Id;
                    pin.Click += (s, e) => pin.BeginInvoke(new Action(() => TogglePin(id)));
                }
                if (pin.Pinned != pinned || pin.AccessibleName == null)
                {
                    pin.Pinned = pinned;
                }
                var bounds = new Rectangle(location, new Size(size, size));
                if (!pin.Visible || pin.Bounds != bounds)
                {
                    pin.Bounds = bounds;
                    SetWindowPos(pin.Handle, HWND_TOP, bounds.X, bounds.Y, bounds.Width, bounds.Height, SWP_NOACTIVATE | SWP_SHOWWINDOW);
                    pin.Visible = true;
                }
            }
            if (!busy)
            {
                foreach (var id in _pins.Keys.Where(id => !found.Contains(id)).ToList())
                {
                    _pins[id].Dispose();
                    _pins.Remove(id);
                }
            }
        }

        private void TogglePin(string id)
        {
            var info = Windows.FirstOrDefault(window => window.Id == id);
            if (info == null)
            {
                return;
            }
            if (!info.Enabled && TryGetScreenRect(CodeArea(), out var code) && _pins.TryGetValue(id, out var pin))
            {
                // Auto-hide to the edge the panel is docked at.
                _settings.GetOrAdd(id, info.Side).Side =
                    pin.Top >= code.Bottom - 8 ? EdgeSide.Bottom : pin.Right <= code.Left ? EdgeSide.Left : EdgeSide.Right;
            }
            SetEnabled(id, !info.Enabled);
        }

        /// <summary>The windows with these captions: floating palettes of this thread, and docked panes of the VBE main window.</summary>
        private Dictionary<string, IntPtr> FindPanes(ICollection<string> captions)
        {
            var result = new Dictionary<string, IntPtr>();
            if (captions.Count == 0)
            {
                return result;
            }
            EnumWindowsProc match = (hwnd, lParam) =>
            {
                if (IsWindowVisible(hwnd))
                {
                    var text = new StringBuilder(256);
                    GetWindowText(hwnd, text, text.Capacity);
                    var caption = text.ToString();
                    if (caption.Length > 0 && captions.Contains(caption) && !result.ContainsKey(caption))
                    {
                        result[caption] = hwnd;
                    }
                }
                return true;
            };
            EnumThreadWindows(GetCurrentThreadId(), match, IntPtr.Zero);
            EnumChildWindows(_main, match, IntPtr.Zero);
            GC.KeepAlive(match);
            return result;
        }

        private const uint GA_ROOT = 2;
        [DllImport("user32.dll")] private static extern IntPtr GetParent(IntPtr hwnd);

        private void ShowTabMenu(string id, Point screen)
        {
            var info = Windows.FirstOrDefault(window => window.Id == id);
            if (info == null)
            {
                return;
            }
            _menu?.Dispose();
            _menu = new ContextMenuStrip();
            _menu.Items.Add(info.Shown ? $"Hide {info.Title}" : $"Show {info.Title}", null, (s, e) => Toggle(id));
            _menu.Items.Add($"Dock {info.Title} (pin)", null, (s, e) => SetEnabled(id, false));
            _menu.Items.Add(new ToolStripSeparator());
            foreach (EdgeSide side in Enum.GetValues(typeof(EdgeSide)))
            {
                var target = side;
                _menu.Items.Add(new ToolStripMenuItem($"Move to {side} Edge", null, (s, e) => SetSide(id, target)) { Checked = info.Side == side, Enabled = info.Side != side });
            }
            _menu.Show(screen);
        }

        private void HideBars()
        {
            foreach (var pin in _pins.Values)
            {
                pin.Dispose();
            }
            _pins.Clear();
            if (_topHost != null && _topHost.IsHandleCreated)
            {
                ShowWindow(_topHost.Handle, SW_HIDE);
            }
            foreach (var bar in _bars.Values.Where(bar => bar.IsHandleCreated))
            {
                ShowWindow(bar.Handle, SW_HIDE);
            }
        }

        private void RestoreCodeArea()
        {
            var mdi = _main == IntPtr.Zero ? IntPtr.Zero : FindWindowEx(_main, IntPtr.Zero, "MDIClient", null);
            if (mdi != IntPtr.Zero && _natural != Rectangle.Empty && TryGetChildRect(mdi, out var current) && current == _applied && current != _natural)
            {
                MoveWindow(mdi, _natural.X, _natural.Y, _natural.Width, _natural.Height, true);
            }
            _applied = Rectangle.Empty;
        }

        private void SaveSettings()
        {
            try
            {
                _settings.Save(_fileSystem, _settingsPath);
            }
            catch (Exception exception) when (exception is System.IO.IOException || exception is UnauthorizedAccessException)
            {
                Logger.Warn(exception, "Could not save the auto-hide settings.");
            }
        }

        /// <summary>
        /// The window of a flown-out tool window: its floating palette (a top-level window of this thread owned by the VBE),
        /// or, if the user docked it again, its pane among the VBE main window's descendants. Found by caption.
        /// </summary>
        private IntPtr FindPane(IWindow window)
        {
            string caption;
            try
            {
                caption = window.Caption;
            }
            catch (COMException)
            {
                return IntPtr.Zero;
            }
            if (string.IsNullOrEmpty(caption))
            {
                return IntPtr.Zero;
            }
            var found = IntPtr.Zero;
            EnumWindowsProc match = (hwnd, lParam) =>
            {
                if (!IsWindowVisible(hwnd))
                {
                    return true;
                }
                var text = new StringBuilder(256);
                GetWindowText(hwnd, text, text.Capacity);
                if (text.ToString() == caption)
                {
                    found = hwnd;
                    return false;
                }
                return true;
            };
            EnumThreadWindows(GetCurrentThreadId(), match, IntPtr.Zero);
            if (found == IntPtr.Zero)
            {
                EnumChildWindows(_main, match, IntPtr.Zero);
            }
            GC.KeepAlive(match);
            return found;
        }

        private IntPtr CodeArea() => _main == IntPtr.Zero ? IntPtr.Zero : FindWindowEx(_main, IntPtr.Zero, "MDIClient", null);

        private static bool TryGetScreenRect(IntPtr hwnd, out Rectangle rect)
        {
            rect = Rectangle.Empty;
            if (hwnd == IntPtr.Zero || !GetWindowRect(hwnd, out var r))
            {
                return false;
            }
            rect = Rectangle.FromLTRB(r.Left, r.Top, r.Right, r.Bottom);
            return true;
        }

        private bool TryGetChildRect(IntPtr hwnd, out Rectangle rect)
        {
            rect = Rectangle.Empty;
            if (!GetWindowRect(hwnd, out var r))
            {
                return false;
            }
            var points = new[] { new POINT { X = r.Left, Y = r.Top }, new POINT { X = r.Right, Y = r.Bottom } };
            MapWindowPoints(IntPtr.Zero, _main, points, 2);
            rect = Rectangle.FromLTRB(points[0].X, points[0].Y, points[1].X, points[1].Y);
            return true;
        }

        private static float DpiScale()
        {
            try
            {
                using (var graphics = Graphics.FromHwnd(IntPtr.Zero))
                {
                    return graphics.DpiX / 96f;
                }
            }
            catch (Exception)
            {
                return 1f;
            }
        }

        private static bool InMenuOrMoveSize()
        {
            var info = new GUITHREADINFO { cbSize = Marshal.SizeOf(typeof(GUITHREADINFO)) };
            return GetGUIThreadInfo(GetCurrentThreadId(), ref info) && (info.flags & (GUI_INMENUMODE | GUI_INMOVESIZE | GUI_POPUPMENUMODE | GUI_SYSTEMMENUMODE)) != 0;
        }

        public void Dispose()
        {
            if (_disposed)
            {
                return;
            }
            try
            {
                if (_timer != null)
                {
                    _timer.Stop();
                    _timer.Dispose();
                    _timer = null;
                }
                RestoreAll();
            }
            catch (Exception exception)
            {
                Logger.Warn(exception, "Restoring auto-hidden windows on shutdown failed.");
            }
            finally
            {
                _disposed = true;
                if (_topHost != null)
                {
                    // The content (the module tab panel) belongs to the IoC container; only the host is ours.
                    _topHost.Controls.Clear();
                    _topHost.Dispose();
                    _topHost = null;
                }
                foreach (var pin in _pins.Values)
                {
                    pin.Dispose();
                }
                _pins.Clear();
                foreach (var bar in _bars.Values)
                {
                    bar.Dispose();
                }
                _bars.Clear();
                _menu?.Dispose();
                foreach (var state in _states.Values)
                {
                    state.Window?.Dispose();
                    state.Window = null;
                }
            }
        }

        #region Win32

        private const int SW_HIDE = 0;
        private static readonly IntPtr HWND_TOP = IntPtr.Zero;
        private const uint SWP_NOACTIVATE = 0x0010;
        private const uint SWP_SHOWWINDOW = 0x0040;
        private const int GUI_INMENUMODE = 0x4;
        private const int GUI_INMOVESIZE = 0x2;
        private const int GUI_POPUPMENUMODE = 0x10;
        private const int GUI_SYSTEMMENUMODE = 0x8;

        [StructLayout(LayoutKind.Sequential)]
        private struct RECT { public int Left, Top, Right, Bottom; }

        [StructLayout(LayoutKind.Sequential)]
        private struct POINT { public int X, Y; }

        [StructLayout(LayoutKind.Sequential)]
        private struct GUITHREADINFO
        {
            public int cbSize;
            public int flags;
            public IntPtr hwndActive, hwndFocus, hwndCapture, hwndMenuOwner, hwndMoveSize, hwndCaret;
            public RECT rcCaret;
        }

        private delegate bool EnumWindowsProc(IntPtr hwnd, IntPtr lParam);

        [DllImport("user32.dll")] private static extern IntPtr GetFocus();
        [DllImport("user32.dll")] private static extern bool IsChild(IntPtr parent, IntPtr child);
        [DllImport("user32.dll")] private static extern bool IsWindowVisible(IntPtr hwnd);
        [DllImport("user32.dll")] private static extern bool IsIconic(IntPtr hwnd);
        [DllImport("user32.dll")] private static extern bool GetWindowRect(IntPtr hwnd, out RECT rect);
        [DllImport("user32.dll")] private static extern int MapWindowPoints(IntPtr from, IntPtr to, [In, Out] POINT[] points, int count);
        [DllImport("user32.dll")] private static extern bool MoveWindow(IntPtr hwnd, int x, int y, int width, int height, bool repaint);
        [DllImport("user32.dll")] private static extern bool SetWindowPos(IntPtr hwnd, IntPtr after, int x, int y, int cx, int cy, uint flags);
        [DllImport("user32.dll")] private static extern bool ShowWindow(IntPtr hwnd, int command);
        [DllImport("user32.dll", CharSet = CharSet.Unicode)] private static extern IntPtr FindWindowEx(IntPtr parent, IntPtr after, string className, string windowName);
        [DllImport("user32.dll")] private static extern bool EnumChildWindows(IntPtr parent, EnumWindowsProc callback, IntPtr lParam);
        [DllImport("user32.dll", CharSet = CharSet.Unicode)] private static extern int GetWindowText(IntPtr hwnd, StringBuilder text, int count);
        [DllImport("user32.dll")] private static extern bool GetGUIThreadInfo(uint threadId, ref GUITHREADINFO info);
        [DllImport("kernel32.dll")] private static extern uint GetCurrentThreadId();
        [DllImport("user32.dll")] private static extern bool EnumThreadWindows(uint threadId, EnumWindowsProc callback, IntPtr lParam);
        [DllImport("user32.dll")] private static extern IntPtr GetAncestor(IntPtr hwnd, uint flags);
        [DllImport("user32.dll")] private static extern bool IsWindowEnabled(IntPtr hwnd);
        private const uint GA_ROOTOWNER = 3;
        private const int DWMWA_EXTENDED_FRAME_BOUNDS = 9;
        [DllImport("dwmapi.dll")] private static extern int DwmGetWindowAttribute(IntPtr hwnd, int attribute, out RECT value, int size);

        #endregion
    }
}
