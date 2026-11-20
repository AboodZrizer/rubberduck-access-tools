using System;
using System.Collections.Generic;
using System.Drawing;
using System.Linq;
using System.Windows.Forms;

namespace Rubberduck.UI.AutoHide
{
    /// <summary>A tab on an edge bar: one auto-hidden window.</summary>
    public sealed class EdgeBarItem
    {
        public EdgeBarItem(string id, string text, bool open)
        {
            Id = id;
            Text = text;
            Open = open;
        }

        public string Id { get; }
        public string Text { get; }
        public bool Open { get; }
    }

    public sealed class EdgeBarEventArgs : EventArgs
    {
        public EdgeBarEventArgs(string id, Point screenLocation)
        {
            Id = id;
            ScreenLocation = screenLocation;
        }

        public string Id { get; }
        public Point ScreenLocation { get; }
    }

    /// <summary>
    /// Visual Studio-style strip of tabs along one edge of the VBE code area, one tab per auto-hidden window (vertical text
    /// on the left and right edges). It is a child window of the VBE main window placed in space reserved next to the
    /// code area, so it never covers code and moves with the VBE without any z-order or activation tricks.
    /// </summary>
    public sealed class EdgeBar : Control
    {
        private const int WS_CHILD = 0x40000000;
        private const int WS_VISIBLE = 0x10000000;
        private const int WS_CLIPSIBLINGS = 0x04000000;

        private readonly IntPtr _parent;
        private IReadOnlyList<EdgeBarItem> _items = new EdgeBarItem[0];
        private IReadOnlyList<Rectangle> _rects = new Rectangle[0];
        private int _hot = -1;
        private int _pressed = -1;
        private readonly ToolTip _toolTip = new ToolTip();

        public event EventHandler<EdgeBarEventArgs> TabClicked;
        public event EventHandler<EdgeBarEventArgs> TabMenuRequested;

        public EdgeBar(EdgeSide side, IntPtr parent)
        {
            Side = side;
            _parent = parent;
            SetStyle(ControlStyles.AllPaintingInWmPaint | ControlStyles.UserPaint | ControlStyles.OptimizedDoubleBuffer | ControlStyles.ResizeRedraw, true);
            SetStyle(ControlStyles.Selectable, false);
            Font = SystemFonts.MessageBoxFont;
            AccessibleName = $"Auto-hidden windows ({side})";
        }

        public EdgeSide Side { get; }

        private bool Vertical => Side != EdgeSide.Bottom;

        protected override CreateParams CreateParams
        {
            get
            {
                var cp = base.CreateParams;
                if (_parent != IntPtr.Zero)
                {
                    cp.Parent = _parent;
                    cp.Style = WS_CHILD | WS_VISIBLE | WS_CLIPSIBLINGS;
                    cp.ExStyle = 0;
                }
                return cp;
            }
        }

        public static int ThicknessFor(float dpiScale) => (int)Math.Round(24 * dpiScale);

        public IReadOnlyList<EdgeBarItem> Items => _items;

        public void SetItems(IReadOnlyList<EdgeBarItem> items)
        {
            var same = items.Count == _items.Count
                       && items.Zip(_items, (a, b) => a.Id == b.Id && a.Text == b.Text && a.Open == b.Open).All(equal => equal);
            if (same)
            {
                return;
            }
            _items = items;
            Relayout();
            Invalidate();
        }

        private float _dpiScale = 1f;

        private int S(int value) => (int)Math.Round(value * _dpiScale);

        private void Relayout()
        {
            try
            {
                using (var graphics = Graphics.FromHwnd(IntPtr.Zero))
                {
                    _dpiScale = graphics.DpiX / 96f;
                }
            }
            catch (Exception)
            {
                _dpiScale = 1f;
            }
            var lengths = _items.Select(item => TextRenderer.MeasureText(item.Text, Font, Size.Empty, TextFormatFlags.NoPrefix).Width).ToList();
            _rects = AutoHideLayout.TabRects(lengths, Vertical, ThicknessFor(_dpiScale), S(10), S(4));
        }

        protected override void OnFontChanged(EventArgs e)
        {
            base.OnFontChanged(e);
            Relayout();
        }

        protected override void OnPaint(PaintEventArgs e)
        {
            var g = e.Graphics;
            g.Clear(SystemColors.Control);
            for (var i = 0; i < _items.Count && i < _rects.Count; i++)
            {
                DrawTab(g, _items[i], _rects[i], i == _hot);
            }
        }

        private void DrawTab(Graphics g, EdgeBarItem item, Rectangle r, bool hot)
        {
            var inset = Vertical ? new Rectangle(r.Left + S(2), r.Top, r.Width - S(4), r.Height) : new Rectangle(r.Left, r.Top + S(2), r.Width, r.Height - S(4));
            var fill = item.Open ? SystemColors.Window : hot ? SystemColors.ControlLightLight : SystemColors.Control;
            using (var brush = new SolidBrush(fill))
            {
                g.FillRectangle(brush, inset);
            }

            // Accent line on the side facing the code area, as in Visual Studio's auto-hide tabs.
            var accentSize = S(item.Open || hot ? 4 : 3);
            Rectangle accent;
            switch (Side)
            {
                case EdgeSide.Left: accent = new Rectangle(inset.Right - accentSize, inset.Top, accentSize, inset.Height); break;
                case EdgeSide.Right: accent = new Rectangle(inset.Left, inset.Top, accentSize, inset.Height); break;
                default: accent = new Rectangle(inset.Left, inset.Top, inset.Width, accentSize); break;
            }
            using (var brush = new SolidBrush(item.Open || hot ? SystemColors.Highlight : SystemColors.ControlDark))
            {
                g.FillRectangle(brush, accent);
            }

            var color = SystemColors.ControlText;
            if (Vertical)
            {
                // GDI text (TextRenderer) ignores world transforms, so rotated labels are drawn with GDI+.
                var state = g.Save();
                g.TextRenderingHint = System.Drawing.Text.TextRenderingHint.ClearTypeGridFit;
                g.TranslateTransform(inset.Right, inset.Top);
                g.RotateTransform(90);
                using (var brush = new SolidBrush(color))
                using (var format = new StringFormat(StringFormatFlags.NoWrap)
                {
                    Alignment = StringAlignment.Center,
                    LineAlignment = StringAlignment.Center,
                    Trimming = StringTrimming.EllipsisCharacter
                })
                {
                    g.DrawString(item.Text, Font, brush, new RectangleF(0, 0, inset.Height, inset.Width), format);
                }
                g.Restore(state);
            }
            else
            {
                TextRenderer.DrawText(g, item.Text, Font, inset, color,
                    TextFormatFlags.HorizontalCenter | TextFormatFlags.VerticalCenter | TextFormatFlags.NoPrefix | TextFormatFlags.EndEllipsis);
            }
        }

        private int HitTest(Point p)
        {
            for (var i = 0; i < _rects.Count; i++)
            {
                if (_rects[i].Contains(p)) return i;
            }
            return -1;
        }

        protected override void OnMouseMove(MouseEventArgs e)
        {
            base.OnMouseMove(e);
            var hit = HitTest(e.Location);
            if (hit != _hot)
            {
                _hot = hit;
                _toolTip.SetToolTip(this, hit >= 0 ? (_items[hit].Open ? $"Hide {_items[hit].Text}" : $"Show {_items[hit].Text}") + " (right-click for options)" : string.Empty);
                Invalidate();
            }
        }

        protected override void OnMouseLeave(EventArgs e)
        {
            base.OnMouseLeave(e);
            _hot = -1;
            Invalidate();
        }

        protected override void OnMouseDown(MouseEventArgs e)
        {
            base.OnMouseDown(e);
            _pressed = e.Button == MouseButtons.Left ? HitTest(e.Location) : -1;
            if (e.Button == MouseButtons.Right)
            {
                var hit = HitTest(e.Location);
                if (hit >= 0)
                {
                    TabMenuRequested?.Invoke(this, new EdgeBarEventArgs(_items[hit].Id, PointToScreen(e.Location)));
                }
            }
        }

        protected override void OnMouseUp(MouseEventArgs e)
        {
            base.OnMouseUp(e);
            var hit = HitTest(e.Location);
            if (e.Button == MouseButtons.Left && hit >= 0 && hit == _pressed)
            {
                TabClicked?.Invoke(this, new EdgeBarEventArgs(_items[hit].Id, PointToScreen(e.Location)));
            }
            _pressed = -1;
        }

        protected override AccessibleObject CreateAccessibilityInstance() => new BarAccessibleObject(this);

        protected override void Dispose(bool disposing)
        {
            if (disposing)
            {
                _toolTip.Dispose();
            }
            base.Dispose(disposing);
        }

        /// <summary>The bar is a page tab list; each auto-hidden window is a page tab (selected = shown).</summary>
        private sealed class BarAccessibleObject : ControlAccessibleObject
        {
            private readonly EdgeBar _bar;

            public BarAccessibleObject(EdgeBar bar) : base(bar)
            {
                _bar = bar;
            }

            public override AccessibleRole Role => AccessibleRole.PageTabList;
            public override string Name => _bar.AccessibleName;
            public override int GetChildCount() => _bar._items.Count;
            public override AccessibleObject GetChild(int index) =>
                index >= 0 && index < _bar._items.Count && index < _bar._rects.Count ? new TabAccessibleObject(_bar, index, this) : null;
        }

        private sealed class TabAccessibleObject : AccessibleObject
        {
            private readonly EdgeBar _bar;
            private readonly int _index;
            private readonly AccessibleObject _parent;

            public TabAccessibleObject(EdgeBar bar, int index, AccessibleObject parent)
            {
                _bar = bar;
                _index = index;
                _parent = parent;
            }

            private EdgeBarItem Item => _bar._items[_index];
            public override AccessibleObject Parent => _parent;
            public override AccessibleRole Role => AccessibleRole.PageTab;
            public override string Name => Item.Text;
            public override string Description => Item.Id;
            public override string DefaultAction => Item.Open ? "Hide" : "Show";
            public override AccessibleStates State => AccessibleStates.Selectable | (Item.Open ? AccessibleStates.Selected : AccessibleStates.None);
            public override Rectangle Bounds => _bar.RectangleToScreen(_bar._rects[_index]);

            public override void DoDefaultAction() =>
                _bar.TabClicked?.Invoke(_bar, new EdgeBarEventArgs(Item.Id, Bounds.Location));
        }
    }
}
