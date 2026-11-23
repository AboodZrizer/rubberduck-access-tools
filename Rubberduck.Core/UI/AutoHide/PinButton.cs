using System;
using System.Drawing;
using System.Windows.Forms;

namespace Rubberduck.UI.AutoHide
{
    /// <summary>
    /// Visual Studio-style pin shown on the caption of a VBE panel. A pinned (docked) panel has an upright pin; clicking it
    /// auto-hides the panel to an edge. On a flown-out panel the pin lies on its side; clicking it docks the panel again.
    /// It is a small non-activating popup owned by the window it sits on, so clicking it never moves the keyboard focus.
    /// </summary>
    public sealed class PinButton : Form
    {
        private const int WM_MOUSEACTIVATE = 0x21;
        private const int MA_NOACTIVATE = 3;
        private readonly IntPtr _owner;
        private bool _hot;
        private bool _pinned = true;

        public PinButton(string panel, IntPtr owner)
        {
            _owner = owner;
            Panel = panel;
            FormBorderStyle = FormBorderStyle.None;
            ShowInTaskbar = false;
            StartPosition = FormStartPosition.Manual;
            AutoScaleMode = AutoScaleMode.None;
            SetStyle(ControlStyles.AllPaintingInWmPaint | ControlStyles.UserPaint | ControlStyles.OptimizedDoubleBuffer, true);
            SetStyle(ControlStyles.Selectable, false);
        }

        public string Panel { get; }
        public IntPtr OwnerWindow => _owner;

        public bool Pinned
        {
            get => _pinned;
            set
            {
                _pinned = value;
                AccessibleName = (value ? "Auto-hide " : "Pin ") + Panel;
                AccessibleRole = AccessibleRole.PushButton;
                Invalidate();
            }
        }

        protected override bool ShowWithoutActivation => true;

        protected override CreateParams CreateParams
        {
            get
            {
                var cp = base.CreateParams;
                cp.Style = unchecked((int)0x80000000);   // WS_POPUP
                cp.ExStyle = 0x08000000 | 0x00000080;    // WS_EX_NOACTIVATE | WS_EX_TOOLWINDOW
                cp.Parent = _owner;                      // owner of the popup
                return cp;
            }
        }

        protected override void WndProc(ref Message m)
        {
            if (m.Msg == WM_MOUSEACTIVATE)
            {
                m.Result = (IntPtr)MA_NOACTIVATE;
                return;
            }
            base.WndProc(ref m);
        }

        protected override void OnMouseEnter(EventArgs e) { base.OnMouseEnter(e); _hot = true; Invalidate(); }
        protected override void OnMouseLeave(EventArgs e) { base.OnMouseLeave(e); _hot = false; Invalidate(); }

        protected override void OnPaint(PaintEventArgs e)
        {
            var g = e.Graphics;
            g.Clear(_hot ? SystemColors.Highlight : SystemColors.Control);
            g.SmoothingMode = System.Drawing.Drawing2D.SmoothingMode.AntiAlias;
            g.TranslateTransform(ClientSize.Width / 2f, ClientSize.Height / 2f);
            if (!_pinned)
            {
                g.RotateTransform(90);
            }
            var u = Math.Min(ClientSize.Width, ClientSize.Height) / 16f;
            using (var pen = new Pen(_hot ? SystemColors.HighlightText : SystemColors.ControlText, 1.4f * u))
            {
                g.DrawRectangle(pen, -2.5f * u, -5 * u, 5 * u, 5.5f * u);
                g.DrawLine(pen, -4.5f * u, 0.8f * u, 4.5f * u, 0.8f * u);
                g.DrawLine(pen, 0, 0.8f * u, 0, 5.5f * u);
            }
        }
    }
}
