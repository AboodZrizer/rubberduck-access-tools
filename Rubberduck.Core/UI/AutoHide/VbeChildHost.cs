using System;
using System.Windows.Forms;

namespace Rubberduck.UI.AutoHide
{
    /// <summary>
    /// A plain child window of the VBE main window hosting a WinForms control (the module tab strip) in space reserved next
    /// to the code area. Unlike a VBE tool window it has no caption bar and no docking frame, and its size is exactly the
    /// reserved strip.
    /// </summary>
    public sealed class VbeChildHost : Control
    {
        private const int WS_CHILD = 0x40000000;
        private const int WS_VISIBLE = 0x10000000;
        private const int WS_CLIPSIBLINGS = 0x04000000;
        private const int WS_CLIPCHILDREN = 0x02000000;

        private readonly IntPtr _parent;

        public VbeChildHost(IntPtr parent)
        {
            _parent = parent;
            SetStyle(ControlStyles.Selectable, false);
        }

        protected override CreateParams CreateParams
        {
            get
            {
                var cp = base.CreateParams;
                if (_parent != IntPtr.Zero)
                {
                    cp.Parent = _parent;
                    cp.Style = WS_CHILD | WS_VISIBLE | WS_CLIPSIBLINGS | WS_CLIPCHILDREN;
                    cp.ExStyle = 0;
                }
                return cp;
            }
        }
    }
}
