using System;
using System.Collections.Generic;
using System.Drawing;
using System.Linq;
using System.Windows.Forms;
using Rubberduck.VBEditor.SafeComWrappers;

namespace Rubberduck.UI.Tabs
{
    /// <summary>
    /// Owner-drawn document-style tab strip for open code windows. Visual model and interaction follow VbeTabDock's tab strip
    /// (reimplemented, not copied): colour marker per component kind, highlighted active tab with bold title, close glyph per
    /// tab, middle-click to close, hover feedback, tooltips, tabs that shrink before they scroll, scroll arrows, mouse wheel,
    /// a list button for all tabs and a menu button. DPI-scaled, double-buffered, uses system colours.
    /// </summary>
    public sealed class ModuleTabStrip : Control
    {
        private IReadOnlyList<OpenCodeWindow> _tabs = new OpenCodeWindow[0];
        private string[] _titles = new string[0];
        private Func<string, bool> _isPinned = _ => false;
        private string _activeKey;
        private IReadOnlyList<TabSlot> _slots = new TabSlot[0];
        private int _offset;
        private int _total;
        private int _hotIndex = -1;
        private bool _hotClose;
        private bool _overflow;
        private Rectangle _tabsArea;
        private Rectangle _leftButton;
        private Rectangle _rightButton;
        private Rectangle _listButton;
        private Rectangle _menuButton;
        private Rectangle _helpButton;
        private const int HelpToolTip = -3;

        /// <summary>Every tab has this width (at 96 DPI); longer names end with an ellipsis and have a tooltip, and the strip scrolls.</summary>
        public const int TabWidth = 150;
        private float _scale = 1f;
        private readonly ToolTip _toolTip = new ToolTip();
        private int _toolTipIndex = -2;
        private Font _boldFont;
        private string _emptyText = "No open code windows";

        public event EventHandler<TabEventArgs> TabActivated;
        public event EventHandler<TabEventArgs> TabCloseRequested;
        public event EventHandler<TabEventArgs> TabContextRequested;
        public event EventHandler<TabEventArgs> MenuRequested;
        public event EventHandler<TabEventArgs> ListRequested;

        public ModuleTabStrip()
        {
            SetStyle(ControlStyles.AllPaintingInWmPaint | ControlStyles.UserPaint | ControlStyles.OptimizedDoubleBuffer
                     | ControlStyles.ResizeRedraw | ControlStyles.Selectable, true);
            SetStyle(ControlStyles.Selectable, false);
            Font = SystemFonts.MessageBoxFont;
            Dock = DockStyle.Fill;
        }

        /// <summary>Titles shown, in display order (diagnostics and tests).</summary>
        public IReadOnlyList<string> Titles => _titles;

        public string ActiveKey => _activeKey;

        public bool IsOverflowing => _overflow;

        public string EmptyText
        {
            get => _emptyText;
            set { _emptyText = value ?? string.Empty; Invalidate(); }
        }

        private Font BoldFont => _boldFont ?? (_boldFont = new Font(Font, FontStyle.Bold));

        /// <summary>
        /// Height of the tab row. The tabs keep a compact height at the top of the control however tall the VBE makes the
        /// docked tool window (its height cannot be set through the VBE object model).
        /// </summary>
        public int StripHeight => Math.Max(1, Math.Min(Height, S(30)));

        private int S(int value) => (int)Math.Round(value * _scale);

        public void SetTabs(IReadOnlyList<OpenCodeWindow> tabs, Func<OpenCodeWindow, string> title, Func<string, bool> isPinned)
        {
            _tabs = tabs ?? new OpenCodeWindow[0];
            _isPinned = isPinned ?? (_ => false);
            _titles = _tabs.Select(tab => (_isPinned(tab.Key) ? "● " : string.Empty) + title(tab)).ToArray();
            var active = _tabs.FirstOrDefault(tab => tab.IsActive)?.Key;
            var activeChanged = active != _activeKey;
            _activeKey = active;

            RecalculateLayout();
            if (activeChanged && _activeKey != null)
            {
                var index = IndexOf(_activeKey);
                var revealed = TabStripLayout.OffsetToReveal(_slots, index, _tabsArea.Width, _offset);
                if (revealed != _offset)
                {
                    _offset = revealed;
                    RecalculateLayout();
                }
            }
            Invalidate();
        }

        private int IndexOf(string key)
        {
            for (var i = 0; i < _tabs.Count; i++)
            {
                if (_tabs[i].Key == key)
                {
                    return i;
                }
            }
            return -1;
        }

        private void RecalculateLayout()
        {
            try
            {
                using (var graphics = CreateGraphics())
                {
                    _scale = graphics.DpiX / 96f;
                }
            }
            catch
            {
                _scale = 1f;
            }

            var button = S(22);
            _menuButton = new Rectangle(Math.Max(0, Width - button), 0, button, StripHeight);
            _helpButton = new Rectangle(Math.Max(0, _menuButton.Left - button), 0, button, StripHeight);
            var right = _helpButton.Left;
            var natural = Enumerable.Repeat(S(TabWidth), _titles.Length).ToList();

            _slots = TabStripLayout.Place(natural, right, S(TabWidth), _offset, out var total, out var effective);
            _overflow = total > right;
            var available = right;
            if (_overflow)
            {
                _listButton = new Rectangle(right - button, 0, button, StripHeight);
                _rightButton = new Rectangle(_listButton.Left - button, 0, button, StripHeight);
                _leftButton = new Rectangle(_rightButton.Left - button, 0, button, StripHeight);
                available = Math.Max(1, _leftButton.Left);
                _slots = TabStripLayout.Place(natural, available, S(TabWidth), _offset, out total, out effective);
            }
            _total = total;
            _offset = effective;
            _tabsArea = new Rectangle(0, 0, available, StripHeight);
        }

        protected override void OnHandleCreated(EventArgs e)
        {
            base.OnHandleCreated(e);
            RecalculateLayout();
        }

        protected override void OnResize(EventArgs e)
        {
            base.OnResize(e);
            RecalculateLayout();
        }

        protected override void OnFontChanged(EventArgs e)
        {
            _boldFont?.Dispose();
            _boldFont = null;
            base.OnFontChanged(e);
            RecalculateLayout();
        }

        private Rectangle TabRect(TabSlot slot) =>
            new Rectangle(_tabsArea.Left + slot.X, S(3), slot.Width - 1, Math.Max(1, StripHeight - S(3)));

        private Rectangle CloseRect(Rectangle tab)
        {
            var size = S(14);
            return new Rectangle(tab.Right - size - S(4), tab.Top + (tab.Height - size) / 2, size, size);
        }

        /// <summary>Colour marker per kind of component (standard, class, form, document).</summary>
        public static Color KindColor(ComponentType kind)
        {
            switch (kind)
            {
                case ComponentType.StandardModule: return Color.FromArgb(70, 130, 180);
                case ComponentType.ClassModule: return Color.FromArgb(60, 160, 90);
                case ComponentType.UserForm:
                case ComponentType.VBForm:
                case ComponentType.MDIForm: return Color.FromArgb(230, 150, 40);
                case ComponentType.Document: return Color.FromArgb(160, 90, 170);
                default: return Color.FromArgb(140, 140, 140);
            }
        }

        private static Color Blend(Color a, Color b, float t) =>
            Color.FromArgb((int)(a.R + (b.R - a.R) * t), (int)(a.G + (b.G - a.G) * t), (int)(a.B + (b.B - a.B) * t));

        protected override void OnPaint(PaintEventArgs e)
        {
            var g = e.Graphics;
            g.Clear(SystemColors.Control);
            using (var border = new Pen(SystemColors.ControlDark))
            {
                g.DrawLine(border, 0, StripHeight - 1, Width, StripHeight - 1);
            }

            if (_tabs.Count == 0)
            {
                TextRenderer.DrawText(g, _emptyText, Font, new Rectangle(S(8), 0, Math.Max(1, _tabsArea.Width - S(8)), StripHeight),
                    SystemColors.GrayText, TextFormatFlags.VerticalCenter | TextFormatFlags.EndEllipsis | TextFormatFlags.NoPrefix);
            }

            g.SetClip(_tabsArea);
            for (var i = 0; i < _slots.Count; i++)
            {
                if (_tabs[i].Key != _activeKey) DrawTab(g, i, _slots[i]);
            }
            for (var i = 0; i < _slots.Count; i++)
            {
                if (_tabs[i].Key == _activeKey) DrawTab(g, i, _slots[i]);
            }
            g.ResetClip();

            if (_overflow)
            {
                DrawArrow(g, _leftButton, -1, _offset > 0);
                DrawArrow(g, _rightButton, 1, _offset < _total - _tabsArea.Width);
                DrawDown(g, _listButton);
            }
            DrawMenuGlyph(g, _menuButton);
            DrawHelpGlyph(g, _helpButton);
        }

        /// <summary>How to use the strip. Shown by the ? button (tooltip, balloon on click), not drawn.</summary>
        public const string HintText =
            "Click a tab to go to its code window. Middle-click or \u00D7 closes it; right-click to pin, close others or close all. " +
            "\u2261 reopens closed windows, opens the Rubberduck panels and sets which windows auto-hide to the edge bars. " +
            "Rubberduck > Windows > Module Tabs hides or shows this strip.";

        private void DrawHelpGlyph(Graphics g, Rectangle r)
        {
            var size = S(14);
            var circle = new Rectangle(r.Left + (r.Width - size) / 2, r.Top + (r.Height - size) / 2, size, size);
            using (var pen = new Pen(SystemColors.GrayText))
            {
                g.DrawEllipse(pen, circle);
            }
            TextRenderer.DrawText(g, "?", BoldFont, circle, SystemColors.GrayText,
                TextFormatFlags.HorizontalCenter | TextFormatFlags.VerticalCenter | TextFormatFlags.NoPadding | TextFormatFlags.NoPrefix);
        }

        private void DrawTab(Graphics g, int index, TabSlot slot)
        {
            var tab = _tabs[index];
            var active = tab.Key == _activeKey;
            var r = TabRect(slot);
            var hot = index == _hotIndex;

            var fill = active ? SystemColors.Window : Blend(SystemColors.Control, SystemColors.ControlDark, hot ? 0.15f : 0.30f);
            using (var brush = new SolidBrush(fill))
            {
                g.FillRectangle(brush, r);
            }
            using (var pen = new Pen(SystemColors.ControlDark))
            {
                g.DrawLine(pen, r.Left, r.Top, r.Left, r.Bottom);
                g.DrawLine(pen, r.Right, r.Top, r.Right, r.Bottom);
                g.DrawLine(pen, r.Left, r.Top, r.Right, r.Top);
            }
            if (active)
            {
                using (var accent = new SolidBrush(SystemColors.Highlight))
                {
                    g.FillRectangle(accent, r.Left + 1, r.Top, r.Width - 1, S(3));
                }
                using (var open = new Pen(SystemColors.Window))
                {
                    g.DrawLine(open, r.Left + 1, StripHeight - 1, r.Right - 1, StripHeight - 1);
                }
            }

            var markerSize = S(8);
            var marker = new Rectangle(r.Left + S(6), r.Top + (r.Height - markerSize) / 2, markerSize, markerSize);
            using (var kind = new SolidBrush(KindColor(tab.Kind)))
            {
                g.FillRectangle(kind, marker);
            }

            var close = CloseRect(r);
            if (!_isPinned(tab.Key))
            {
                if (hot && _hotClose)
                {
                    using (var hotBrush = new SolidBrush(Color.FromArgb(70, SystemColors.ControlDark)))
                    {
                        g.FillRectangle(hotBrush, close);
                    }
                }
                if (active || hot)
                {
                    using (var x = new Pen(SystemColors.ControlText, 1.4f))
                    {
                        var m = S(4);
                        g.DrawLine(x, close.Left + m, close.Top + m, close.Right - m - 1, close.Bottom - m - 1);
                        g.DrawLine(x, close.Left + m, close.Bottom - m - 1, close.Right - m - 1, close.Top + m);
                    }
                }
            }

            var text = new Rectangle(marker.Right + S(5), r.Top, Math.Max(1, close.Left - marker.Right - S(7)), r.Height);
            TextRenderer.DrawText(g, _titles[index], active ? BoldFont : Font, text,
                active ? SystemColors.ControlText : Blend(SystemColors.ControlText, SystemColors.ControlDark, 0.35f),
                TextFormatFlags.VerticalCenter | TextFormatFlags.EndEllipsis | TextFormatFlags.NoPrefix);
        }

        private void DrawArrow(Graphics g, Rectangle r, int direction, bool enabled)
        {
            int cx = r.Left + r.Width / 2, cy = r.Top + r.Height / 2, s = S(4);
            var points = direction < 0
                ? new[] { new Point(cx + s / 2, cy - s), new Point(cx + s / 2, cy + s), new Point(cx - s / 2, cy) }
                : new[] { new Point(cx - s / 2, cy - s), new Point(cx - s / 2, cy + s), new Point(cx + s / 2, cy) };
            using (var brush = new SolidBrush(enabled ? SystemColors.ControlText : SystemColors.GrayText))
            {
                g.FillPolygon(brush, points);
            }
        }

        private void DrawDown(Graphics g, Rectangle r)
        {
            int cx = r.Left + r.Width / 2, cy = r.Top + r.Height / 2, s = S(4);
            using (var brush = new SolidBrush(SystemColors.ControlText))
            {
                g.FillPolygon(brush, new[] { new Point(cx - s, cy - s / 2), new Point(cx + s, cy - s / 2), new Point(cx, cy + s / 2 + 1) });
            }
        }

        private void DrawMenuGlyph(Graphics g, Rectangle r)
        {
            int cx = r.Left + r.Width / 2, cy = r.Top + r.Height / 2, w = S(10);
            using (var pen = new Pen(SystemColors.ControlText, 1.5f))
            {
                for (var i = -1; i <= 1; i++)
                {
                    g.DrawLine(pen, cx - w / 2, cy + i * S(4), cx + w / 2, cy + i * S(4));
                }
            }
        }

        private int HitTab(Point p) => _tabsArea.Contains(p) ? TabStripLayout.HitTest(_slots, p.X - _tabsArea.Left) : -1;

        protected override void OnMouseMove(MouseEventArgs e)
        {
            base.OnMouseMove(e);
            var index = HitTab(e.Location);
            var onClose = index >= 0 && !_isPinned(_tabs[index].Key) && CloseRect(TabRect(_slots[index])).Contains(e.Location);
            if (index != _hotIndex || onClose != _hotClose)
            {
                _hotIndex = index;
                _hotClose = onClose;
                Invalidate();
            }
            var tip = index >= 0 ? index : _helpButton.Contains(e.Location) ? HelpToolTip : -1;
            if (tip != _toolTipIndex)
            {
                _toolTipIndex = tip;
                _toolTip.SetToolTip(this, index >= 0 ? $"{_tabs[index].ProjectName}.{_tabs[index].ModuleName}" : tip == HelpToolTip ? HintText : string.Empty);
            }
        }

        protected override void OnMouseLeave(EventArgs e)
        {
            base.OnMouseLeave(e);
            if (_hotIndex != -1)
            {
                _hotIndex = -1;
                _hotClose = false;
                _toolTipIndex = -2;
                Invalidate();
            }
        }

        protected override void OnMouseWheel(MouseEventArgs e)
        {
            base.OnMouseWheel(e);
            if (_overflow)
            {
                ScrollTabs(e.Delta > 0 ? -1 : 1);
            }
        }

        /// <summary>Scrolls the tabs by one step (negative = left). No effect when everything fits.</summary>
        public void ScrollTabs(int direction)
        {
            _offset += direction * S(90);
            RecalculateLayout();
            Invalidate();
        }

        protected override void OnMouseDown(MouseEventArgs e)
        {
            base.OnMouseDown(e);
            if (e.Button == MouseButtons.Left && _helpButton.Contains(e.Location))
            {
                _toolTip.Show(HintText, this, Math.Max(0, _helpButton.Left - S(320)), StripHeight, 10000);
                return;
            }
            if (e.Button == MouseButtons.Left && _menuButton.Contains(e.Location))
            {
                MenuRequested?.Invoke(this, new TabEventArgs(null, PointToScreen(new Point(_menuButton.Left, _menuButton.Bottom))));
                return;
            }
            if (_overflow && e.Button == MouseButtons.Left)
            {
                if (_leftButton.Contains(e.Location)) { ScrollTabs(-1); return; }
                if (_rightButton.Contains(e.Location)) { ScrollTabs(1); return; }
                if (_listButton.Contains(e.Location))
                {
                    ListRequested?.Invoke(this, new TabEventArgs(null, PointToScreen(new Point(_listButton.Left, _listButton.Bottom))));
                    return;
                }
            }

            var index = HitTab(e.Location);
            _closePressKey = null;
            if (index < 0)
            {
                return;
            }
            var tab = _tabs[index];
            var screen = PointToScreen(e.Location);
            switch (e.Button)
            {
                case MouseButtons.Left:
                    if (!_isPinned(tab.Key) && CloseRect(TabRect(_slots[index])).Contains(e.Location))
                    {
                        BeginClosePress(tab.Key, MouseButtons.Left);
                    }
                    else
                    {
                        TabActivated?.Invoke(this, new TabEventArgs(tab, screen));
                    }
                    break;
                case MouseButtons.Middle:
                    if (!_isPinned(tab.Key))
                    {
                        BeginClosePress(tab.Key, MouseButtons.Middle);
                    }
                    break;
                case MouseButtons.Right:
                    TabContextRequested?.Invoke(this, new TabEventArgs(tab, screen));
                    break;
            }
        }

        // A tab closes when the button is released over the same tab (over its × for the left button), like a button.
        // Verified in Access x64: a code window closed from the mouse-down (while the press is still in progress) stays
        // open, so the close is requested on release. The VBE dock pane hosting the strip can take the mouse capture of
        // a left press (window dragging), in which case the strip gets no mouse-up: a short timer watches for the release.
        private string _closePressKey;
        private MouseButtons _closePressButton;
        private Timer _releaseTimer;

        private void BeginClosePress(string key, MouseButtons button)
        {
            _closePressKey = key;
            _closePressButton = button;
            if (_releaseTimer == null)
            {
                _releaseTimer = new Timer { Interval = 40 };
                _releaseTimer.Tick += (s, e) =>
                {
                    if ((MouseButtons & _closePressButton) == 0)
                    {
                        CompleteClosePress(_closePressButton, PointToClient(Cursor.Position));
                    }
                };
            }
            _releaseTimer.Start();
        }

        private void CompleteClosePress(MouseButtons button, Point location)
        {
            _releaseTimer?.Stop();
            var key = _closePressKey;
            _closePressKey = null;
            if (key == null || button != _closePressButton)
            {
                return;
            }
            var index = HitTab(location);
            if (index < 0 || _tabs[index].Key != key)
            {
                return;
            }
            if (button == MouseButtons.Left && !CloseRect(TabRect(_slots[index])).Contains(location))
            {
                return;
            }
            TabCloseRequested?.Invoke(this, new TabEventArgs(_tabs[index], PointToScreen(location)));
        }

        protected override void OnMouseUp(MouseEventArgs e)
        {
            base.OnMouseUp(e);
            CompleteClosePress(e.Button, e.Location);
        }

        protected override AccessibleObject CreateAccessibilityInstance() => new StripAccessibleObject(this);

        /// <summary>Exposes each tab to accessibility clients (screen readers, UI Automation) as a page tab.</summary>
        private sealed class StripAccessibleObject : ControlAccessibleObject
        {
            private readonly ModuleTabStrip _strip;

            public StripAccessibleObject(ModuleTabStrip strip) : base(strip)
            {
                _strip = strip;
            }

            public override AccessibleRole Role => AccessibleRole.PageTabList;
            public override string Name => "Module tabs";
            public override int GetChildCount() => _strip._slots.Count;
            public override AccessibleObject GetChild(int index) =>
                index >= 0 && index < _strip._slots.Count ? new TabAccessibleObject(_strip, this, index) : null;
        }

        private sealed class TabAccessibleObject : AccessibleObject
        {
            private readonly ModuleTabStrip _strip;
            private readonly AccessibleObject _parent;
            private readonly int _index;

            public TabAccessibleObject(ModuleTabStrip strip, AccessibleObject parent, int index)
            {
                _strip = strip;
                _parent = parent;
                _index = index;
            }

            private OpenCodeWindow Tab => _strip._tabs[_index];
            public override string Name => _strip._titles[_index];
            public override string Description => $"{Tab.ProjectName}.{Tab.ModuleName}";
            public override AccessibleRole Role => AccessibleRole.PageTab;
            public override AccessibleObject Parent => _parent;
            public override string DefaultAction => "Switch";

            public override AccessibleStates State =>
                AccessibleStates.Selectable | (Tab.Key == _strip._activeKey ? AccessibleStates.Selected : AccessibleStates.None)
                | (_strip.TabRect(_strip._slots[_index]).IntersectsWith(_strip._tabsArea) ? AccessibleStates.None : AccessibleStates.Offscreen);

            public override Rectangle Bounds => _strip.RectangleToScreen(Rectangle.Intersect(_strip.TabRect(_strip._slots[_index]), _strip._tabsArea));

            public override void DoDefaultAction() =>
                _strip.TabActivated?.Invoke(_strip, new TabEventArgs(Tab, Bounds.Location));
        }

        /// <summary>Screen-independent hit test (diagnostics and tests): index of the tab at a client X position.</summary>
        public int TabIndexAt(int clientX) => HitTab(new Point(clientX, StripHeight / 2));

        protected override void Dispose(bool disposing)
        {
            if (disposing)
            {
                _toolTip.Dispose();
                _releaseTimer?.Dispose();
                _boldFont?.Dispose();
            }
            base.Dispose(disposing);
        }
    }

    public sealed class TabEventArgs : EventArgs
    {
        public TabEventArgs(OpenCodeWindow tab, Point screenLocation)
        {
            Tab = tab;
            ScreenLocation = screenLocation;
        }

        public OpenCodeWindow Tab { get; }
        public Point ScreenLocation { get; }
    }
}
