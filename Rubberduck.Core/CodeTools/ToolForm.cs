using System;
using System.Collections.Generic;
using System.Drawing;
using System.Linq;
using System.Runtime.InteropServices;
using System.Text;
using System.Windows.Forms;

namespace Rubberduck.CodeTools
{
    /// <summary>
    /// The base of all windows of the code tools: the same font, spacing, buttons and grids, scaling with the display,
    /// Esc closes, and Show opens it above the VBE (a window without an owner disappears behind it).
    /// </summary>
    internal class ToolForm : Form
    {
        private const string VbeWindowClass = "wndclass_desked_gsk";
        private bool _styled;

        public ToolForm()
        {
            AutoScaleDimensions = new SizeF(96, 96);
            AutoScaleMode = AutoScaleMode.Dpi;
            Font = SystemFonts.MessageBoxFont;
            BackColor = SystemColors.Window;
            StartPosition = FormStartPosition.CenterScreen;
            ShowIcon = false;
            KeyPreview = true;
        }

        /// <summary>Opens the window next to the VBE and above it, or brings it to the front.</summary>
        public new void Show()
        {
            var vbe = Vbe();
            if (Visible) Activate();
            else if (vbe == IntPtr.Zero) base.Show();
            else Show(new Owning(vbe));
        }

        private sealed class Owning : IWin32Window
        {
            public Owning(IntPtr handle) { Handle = handle; }
            public IntPtr Handle { get; }
        }

        protected override void OnLoad(EventArgs e)
        {
            if (!_styled)
            {
                _styled = true;
                Style(this);
                if (Padding == Padding.Empty && !(Controls.Count == 1 && Controls[0] is TreeView)) Padding = new Padding(Scale(this, 10));
                if (FormBorderStyle == FormBorderStyle.Sizable && MinimumSize.IsEmpty) MinimumSize = new Size(Math.Min(Width, 420), Math.Min(Height, 300));
                var screen = Screen.FromHandle(Handle).WorkingArea;
                if (Height > screen.Height || Width > screen.Width) Size = new Size(Math.Min(Width, screen.Width), Math.Min(Height, screen.Height));
            }
            base.OnLoad(e);
            CenterOnVbe();
        }

        protected override void OnShown(EventArgs e)
        {
            base.OnShown(e);
            if (!Modal) ToolFormKeys.Add(this);
            foreach (var box in Controls.OfType<TextBox>().Where(text => text.ReadOnly)) box.Select(0, 0);
        }

        protected override void OnFormClosed(FormClosedEventArgs e)
        {
            ToolFormKeys.Remove(this);
            base.OnFormClosed(e);
        }

        protected override bool ProcessCmdKey(ref Message msg, Keys keyData)
        {
            // A text the user is writing is not thrown away with Esc.
            if (keyData == Keys.Escape && CancelButton == null && !IsEditing(FromChildHandle(msg.HWnd)))
            {
                Close();
                return true;
            }
            return base.ProcessCmdKey(ref msg, keyData);
        }

        private static bool IsEditing(Control control)
        {
            return control is ComboBox combo && combo.DroppedDown || control is DataGridViewTextBoxEditingControl || control is TextBoxBase text && text.Multiline && !text.ReadOnly && text.TextLength > 0;
        }

        private void CenterOnVbe()
        {
            var vbe = Vbe();
            if (StartPosition != FormStartPosition.CenterScreen || vbe == IntPtr.Zero || !GetWindowRect(vbe, out var r)) return;
            var screen = Screen.FromHandle(vbe).WorkingArea;
            Location = new Point(Math.Max(screen.Left, Math.Min(screen.Right - Width, (r.Left + r.Right - Width) / 2)), Math.Max(screen.Top, Math.Min(screen.Bottom - Height, (r.Top + r.Bottom - Height) / 2)));
        }

        private static void Style(Control parent)
        {
            foreach (var control in parent.Controls.Cast<Control>().ToList())
            {
                switch (control)
                {
                    case Button button:
                        button.FlatStyle = FlatStyle.System;
                        button.AutoSize = true;
                        button.AutoSizeMode = AutoSizeMode.GrowOnly;
                        button.MinimumSize = new Size(Scale(button, 88), Scale(button, 27));
                        break;
                    case FlowLayoutPanel panel when panel.Dock == DockStyle.Bottom && panel.Controls.OfType<Button>().Any():
                        panel.Padding = new Padding(0, Scale(panel, 8), 0, 0);
                        break;
                    case DataGridView grid:
                        grid.BorderStyle = BorderStyle.None;
                        grid.BackgroundColor = SystemColors.Window;
                        grid.GridColor = SystemColors.ControlLight;
                        grid.EnableHeadersVisualStyles = false;
                        grid.ColumnHeadersBorderStyle = DataGridViewHeaderBorderStyle.Single;
                        grid.ColumnHeadersDefaultCellStyle.BackColor = SystemColors.Control;
                        grid.ColumnHeadersDefaultCellStyle.SelectionBackColor = SystemColors.Control;
                        grid.ColumnHeadersDefaultCellStyle.SelectionForeColor = SystemColors.ControlText;
                        grid.RowHeadersVisible = false;
                        grid.RowTemplate.Height = Scale(grid, 24);
                        break;
                    case TextBox text when text.Multiline && text.ReadOnly:
                        text.BackColor = SystemColors.Window;
                        break;
                    case TreeView tree:
                        tree.BorderStyle = BorderStyle.None;
                        tree.ShowLines = false;
                        tree.FullRowSelect = true;
                        tree.HotTracking = true;
                        tree.ItemHeight = Scale(tree, 24);
                        SetWindowTheme(tree.Handle, "explorer", null);
                        break;
                    case ListView list:
                        list.BorderStyle = BorderStyle.None;
                        SetWindowTheme(list.Handle, "explorer", null);
                        if (list.Columns.Count > 0) FillLastColumn(list);
                        break;
                }
                if (!(control is DataGridView)) Style(control);
            }
        }

        private static void FillLastColumn(ListView list)
        {
            void Fill()
            {
                var width = list.ClientSize.Width - list.Columns.Cast<ColumnHeader>().Take(list.Columns.Count - 1).Sum(column => column.Width);
                if (width > 60) list.Columns[list.Columns.Count - 1].Width = width;
            }
            list.SizeChanged += (s, e) => Fill();
            Fill();
        }

        private static int Scale(Control control, int pixels) => (int)(pixels * (control.FindForm()?.CurrentAutoScaleDimensions.Width ?? 96) / 96);

        /// <summary>The main window of the VBE on this thread.</summary>
        public static IntPtr Vbe()
        {
            var found = IntPtr.Zero;
            EnumThreadWindows(GetCurrentThreadId(), (window, _) =>
            {
                var name = new StringBuilder(64);
                GetClassName(window, name, name.Capacity);
                if (name.ToString() == VbeWindowClass && IsWindowVisible(window)) found = window;
                return found == IntPtr.Zero;
            }, IntPtr.Zero);
            return found;
        }

        private delegate bool EnumProc(IntPtr window, IntPtr parameter);
        [StructLayout(LayoutKind.Sequential)]
        private struct Rect { public int Left, Top, Right, Bottom; }
        [DllImport("user32.dll")] private static extern bool EnumThreadWindows(uint thread, EnumProc callback, IntPtr parameter);
        [DllImport("user32.dll")] private static extern bool IsWindowVisible(IntPtr window);
        [DllImport("user32.dll")] private static extern bool GetWindowRect(IntPtr window, out Rect rect);
        [DllImport("user32.dll", CharSet = CharSet.Unicode)] private static extern int GetClassName(IntPtr window, StringBuilder name, int length);
        [DllImport("kernel32.dll")] private static extern uint GetCurrentThreadId();
        [DllImport("uxtheme.dll", CharSet = CharSet.Unicode)] private static extern int SetWindowTheme(IntPtr window, string app, string ids);
    }

    /// <summary>
    /// Keys of windows that are open next to the VBE: its message loop knows neither Tab nor Esc of these windows,
    /// and would run its own shortcuts (F5 starts a macro) before they see the key.
    /// </summary>
    internal static class ToolFormKeys
    {
        private static readonly HashSet<ToolForm> Forms = new HashSet<ToolForm>();
        private static readonly HookProc Callback = OnMessage;
        private static IntPtr _hook;

        public static void Add(ToolForm form)
        {
            Forms.Add(form);
            if (_hook == IntPtr.Zero) _hook = SetWindowsHookEx(3, Callback, IntPtr.Zero, GetCurrentThreadId()); // WH_GETMESSAGE
        }

        public static void Remove(ToolForm form)
        {
            Forms.Remove(form);
            if (Forms.Count > 0 || _hook == IntPtr.Zero) return;
            UnhookWindowsHookEx(_hook);
            _hook = IntPtr.Zero;
        }

        /// <summary>When Rubberduck is unloaded.</summary>
        public static void CloseAll() => Forms.ToList().ForEach(form => form.Close());

        private static IntPtr OnMessage(int code, IntPtr removed, IntPtr parameter)
        {
            if (code == 0 && removed.ToInt32() == 1)
            {
                var message = Marshal.PtrToStructure<Msg>(parameter);
                if (message.Message >= 0x100 && message.Message <= 0x109 && Control.FromChildHandle(message.Window) is Control control && control.FindForm() is ToolForm form && Forms.Contains(form))
                {
                    var m = Message.Create(message.Window, message.Message, message.WParam, message.LParam);
                    try
                    {
                        if (!control.PreProcessMessage(ref m))
                        {
                            TranslateMessage(ref message);
                            DispatchMessage(ref message);
                        }
                    }
                    catch (Exception exception) // must not leave the hook
                    {
                        NLog.LogManager.GetCurrentClassLogger().Error(exception);
                    }
                    message.Message = 0;
                    Marshal.StructureToPtr(message, parameter, false);
                }
            }
            return CallNextHookEx(_hook, code, removed, parameter);
        }

        private delegate IntPtr HookProc(int code, IntPtr wParam, IntPtr lParam);
        [StructLayout(LayoutKind.Sequential)]
        private struct Msg { public IntPtr Window; public int Message; public IntPtr WParam, LParam; public int Time, X, Y; }
        [DllImport("user32.dll")] private static extern IntPtr SetWindowsHookEx(int type, HookProc callback, IntPtr module, uint thread);
        [DllImport("user32.dll")] private static extern bool UnhookWindowsHookEx(IntPtr hook);
        [DllImport("user32.dll")] private static extern IntPtr CallNextHookEx(IntPtr hook, int code, IntPtr wParam, IntPtr lParam);
        [DllImport("user32.dll")] private static extern bool TranslateMessage(ref Msg message);
        [DllImport("user32.dll")] private static extern IntPtr DispatchMessage(ref Msg message);
        [DllImport("kernel32.dll")] private static extern uint GetCurrentThreadId();
    }
}
