# Real-input helpers for UI tests (dot-source). Clicks go through the same path as a user's mouse.
Add-Type @'
using System; using System.Runtime.InteropServices;
public static class UiInput {
  [DllImport("user32.dll")] static extern bool SetForegroundWindow(IntPtr h);
  [DllImport("user32.dll")] static extern IntPtr GetForegroundWindow();
  [DllImport("user32.dll")] static extern bool SetCursorPos(int x, int y);
  [DllImport("user32.dll")] static extern void mouse_event(uint f, uint dx, uint dy, uint d, UIntPtr e);
  [DllImport("user32.dll")] static extern void keybd_event(byte vk, byte scan, uint flags, UIntPtr extra);
  [DllImport("user32.dll")] static extern bool ShowWindow(IntPtr h, int cmd);
  public static IntPtr Front() { return GetForegroundWindow(); }
  public static bool Foreground(IntPtr h) {
    ShowWindow(h, 9);
    keybd_event(0x12, 0, 0, UIntPtr.Zero); keybd_event(0x12, 0, 2, UIntPtr.Zero);   // ALT tap lifts the foreground lock
    SetForegroundWindow(h);
    System.Threading.Thread.Sleep(300);
    return GetForegroundWindow() == h;
  }
  /// Presses Shift+Down <c>lines</c> times (extends the selection in the focused code pane).
  public static void ShiftDown(int lines) {
    keybd_event(0x10, 0, 0, UIntPtr.Zero);
    for (var i = 0; i < lines; i++) { keybd_event(0x28, 0, 0, UIntPtr.Zero); keybd_event(0x28, 0, 2, UIntPtr.Zero); System.Threading.Thread.Sleep(50); }
    keybd_event(0x10, 0, 2, UIntPtr.Zero);
    System.Threading.Thread.Sleep(300);
  }
  [StructLayout(LayoutKind.Sequential)] public struct RECT { public int Left, Top, Right, Bottom; }
  [DllImport("user32.dll")] static extern bool GetWindowRect(IntPtr h, out RECT r);
  [DllImport("user32.dll")] static extern bool IsWindowVisible(IntPtr h);
  [DllImport("user32.dll", CharSet = CharSet.Unicode)] static extern int GetClassName(IntPtr h, System.Text.StringBuilder s, int n);
  delegate bool EnumProc(IntPtr h, IntPtr l);
  [DllImport("user32.dll")] static extern bool EnumChildWindows(IntPtr parent, EnumProc p, IntPtr l);
  /// Screen rectangle of the first visible VBE code pane (window class "VbaWindow") under the VBE main window.
  public static RECT CodePaneRect(IntPtr vbeMain) {
    var found = new RECT(); var done = false;
    EnumChildWindows(vbeMain, (h, l) => {
      var c = new System.Text.StringBuilder(64); GetClassName(h, c, 64);
      if (!done && c.ToString() == "VbaWindow" && IsWindowVisible(h)) { GetWindowRect(h, out found); done = true; }
      return !done; }, IntPtr.Zero);
    return found;
  }
  public static void Click(int x, int y) {
    SetCursorPos(x, y); System.Threading.Thread.Sleep(120);
    mouse_event(0x02, 0, 0, 0, UIntPtr.Zero); System.Threading.Thread.Sleep(60); mouse_event(0x04, 0, 0, 0, UIntPtr.Zero);
    System.Threading.Thread.Sleep(400);
  }
}
'@
function Click-Control($control) {
    $x = [int]($control.Left + $control.Width / 2); $y = [int]($control.Top + $control.Height / 2)
    [UiInput]::Click($x, $y)
}
