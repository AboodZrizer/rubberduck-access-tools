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
using Rubberduck.VBEditor.SafeComWrappers.Abstract;
using Timer = System.Windows.Forms.Timer;

namespace Rubberduck.CodeTools
{
    public enum VbeIconKind { Office, Rubberduck, File }

    public sealed class VbeIconSettings
    {
        public VbeIconKind Kind { get; set; } = VbeIconKind.Rubberduck;
        public string Path { get; set; } = string.Empty;
        public bool OwnTaskbarButton { get; set; } = true;

        public string Write() => $"Kind={Kind}\r\nPath={Path}\r\nOwnTaskbarButton={OwnTaskbarButton}\r\n";

        public static VbeIconSettings Read(string text)
        {
            var values = SettingLines.Read(text);
            var settings = new VbeIconSettings();
            if (values.TryGetValue("Kind", out var kind) && Enum.TryParse(kind, out VbeIconKind parsed)) settings.Kind = parsed;
            if (values.TryGetValue("Path", out var path)) settings.Path = path;
            if (values.TryGetValue("OwnTaskbarButton", out var own)) settings.OwnTaskbarButton = own != bool.FalseString;
            return settings;
        }
    }

    internal static class SettingLines
    {
        public static Dictionary<string, string> Read(string text) =>
            VbaCode.Split(text).Select(line => line.Split(new[] { '=' }, 2)).Where(pair => pair.Length == 2).GroupBy(pair => pair[0]).ToDictionary(group => group.Key, group => group.Last()[1]);
    }

    /// <summary>
    /// Gives the VBE's main window its own icon and, if wanted, its own taskbar button. Only that window is touched (messages and
    /// window properties, nothing on disk), and it gets its original icon back when Rubberduck unloads.
    /// </summary>
    public sealed class VbeIconToolSet : ICodeToolSet, IDisposable
    {
        private const string VbeWindowClass = "wndclass_desked_gsk";
        private static readonly Logger Logger = LogManager.GetCurrentClassLogger();
        private readonly IVBE _vbe;
        private readonly IFileSystem _files;
        private readonly Timer _timer = new Timer { Interval = 2000 };
        private VbeIconSettings _settings;
        private Icon _small;
        private Icon _big;
        private IntPtr _window;
        private IntPtr _originalSmall;
        private IntPtr _originalBig;
        private bool _ownButton;
        private string _originalId;

        public VbeIconToolSet(IVBE vbe, IFileSystem files)
        {
            _vbe = vbe;
            _files = files;
            _settings = VbeIconSettings.Read(_files.File.Exists(SettingsPath) ? _files.File.ReadAllText(SettingsPath) : string.Empty);
            _timer.Tick += (s, e) => Check();
            _timer.Start();
        }

        private string SettingsPath => _files.Path.Combine(ApplicationConstants.RUBBERDUCK_FOLDER_PATH, "CodeTools", "VbeIcon.txt");

        public IEnumerable<CodeTool> Tools()
        {
            yield return new CodeTool("Appearance", "VBE Icon...", Choose);
        }

        private void Choose()
        {
            if (!VbeIconForm.Ask(_settings, out var settings))
            {
                return;
            }
            if (settings.Kind == VbeIconKind.File)
            {
                using (new Icon(settings.Path)) { } // reports a file that is no icon
            }
            _files.Directory.CreateDirectory(_files.Path.GetDirectoryName(SettingsPath));
            _files.File.WriteAllText(SettingsPath, settings.Write());
            Restore();
            _settings = settings;
            Check();
        }

        private void Check()
        {
            try
            {
                if (_settings.Kind == VbeIconKind.Office)
                {
                    return;
                }
                if (_window != IntPtr.Zero && !IsWindow(_window))
                {
                    _window = IntPtr.Zero;
                    DisposeIcons();
                }
                if (_window == IntPtr.Zero)
                {
                    Apply();
                }
                else if (SendMessage(_window, WM_GETICON, ICON_BIG, IntPtr.Zero) != _big.Handle || SendMessage(_window, WM_GETICON, ICON_SMALL, IntPtr.Zero) != _small.Handle)
                {
                    SetIcons(_small.Handle, _big.Handle);
                }
            }
            catch (Exception exception)
            {
                _timer.Stop();
                Logger.Warn(exception, "The VBE icon could not be set.");
            }
        }

        private void Apply()
        {
            IntPtr window;
            using (var main = _vbe.MainWindow)
            {
                window = new IntPtr(main.HWnd);
            }
            var name = new StringBuilder(64);
            GetClassName(window, name, name.Capacity);
            if (name.ToString() != VbeWindowClass)
            {
                return; // never the window of the host
            }
            LoadIcons();
            _originalSmall = SendMessage(window, WM_GETICON, ICON_SMALL, IntPtr.Zero);
            _originalBig = SendMessage(window, WM_GETICON, ICON_BIG, IntPtr.Zero);
            _window = window;
            SetIcons(_small.Handle, _big.Handle);
            if (_settings.OwnTaskbarButton)
            {
                _originalId = TaskbarId.Get(window);
                _ownButton = TaskbarId.Set(window, "Rubberduck.VBE");
            }
        }

        private void LoadIcons()
        {
            DisposeIcons();
            if (_settings.Kind == VbeIconKind.File && _files.File.Exists(_settings.Path))
            {
                _small = new Icon(_settings.Path, SystemInformation.SmallIconSize);
                _big = new Icon(_settings.Path, SystemInformation.IconSize);
                return;
            }
            var assembly = typeof(VbeIconToolSet).Assembly;
            Icon Load(Size size)
            {
                using (var stream = assembly.GetManifestResourceStream("Rubberduck.Ducky.ico"))
                {
                    return new Icon(stream, size);
                }
            }
            _small = Load(SystemInformation.SmallIconSize);
            _big = Load(SystemInformation.IconSize);
        }

        private void SetIcons(IntPtr small, IntPtr big)
        {
            SendMessage(_window, WM_SETICON, ICON_SMALL, small);
            SendMessage(_window, WM_SETICON, ICON_BIG, big);
        }

        private void Restore()
        {
            if (_window != IntPtr.Zero && IsWindow(_window))
            {
                SetIcons(_originalSmall, _originalBig);
                if (_ownButton)
                {
                    TaskbarId.Set(_window, _originalId);
                }
            }
            _window = IntPtr.Zero;
            _ownButton = false;
            DisposeIcons();
        }

        private void DisposeIcons()
        {
            _small?.Dispose();
            _big?.Dispose();
            _small = _big = null;
        }

        public void Dispose()
        {
            _timer.Dispose();
            Restore();
        }

        private const int WM_GETICON = 0x7F;
        private const int WM_SETICON = 0x80;
        private static readonly IntPtr ICON_SMALL = IntPtr.Zero;
        private static readonly IntPtr ICON_BIG = new IntPtr(1);

        [DllImport("user32.dll", CharSet = CharSet.Unicode)]
        private static extern IntPtr SendMessage(IntPtr window, int message, IntPtr wParam, IntPtr lParam);
        [DllImport("user32.dll")]
        private static extern bool IsWindow(IntPtr window);
        [DllImport("user32.dll", CharSet = CharSet.Unicode)]
        private static extern int GetClassName(IntPtr window, StringBuilder name, int size);
    }

    /// <summary>The application id of one window, by which the taskbar groups its buttons.</summary>
    internal static class TaskbarId
    {
        [StructLayout(LayoutKind.Sequential, Pack = 4)]
        private struct PropertyKey
        {
            public Guid Format;
            public int Id;
        }

        [StructLayout(LayoutKind.Sequential)]
        private struct PropVariant
        {
            public ushort Type;
            public ushort Reserved1, Reserved2, Reserved3;
            public IntPtr Value;
            public IntPtr Value2;
        }

        [ComImport, Guid("886D8EEB-8CF2-4446-8D02-CDBA1DBDCF99"), InterfaceType(ComInterfaceType.InterfaceIsIUnknown)]
        private interface IPropertyStore
        {
            [PreserveSig] int GetCount(out int count);
            [PreserveSig] int GetAt(int index, out PropertyKey key);
            [PreserveSig] int GetValue(ref PropertyKey key, out PropVariant value);
            [PreserveSig] int SetValue(ref PropertyKey key, ref PropVariant value);
            [PreserveSig] int Commit();
        }

        [DllImport("shell32.dll")]
        private static extern int SHGetPropertyStoreForWindow(IntPtr window, ref Guid iid, [MarshalAs(UnmanagedType.Interface)] out IPropertyStore store);
        [DllImport("ole32.dll")]
        private static extern int PropVariantClear(ref PropVariant value);

        private const ushort VT_LPWSTR = 31;

        private static T With<T>(IntPtr window, Func<IPropertyStore, T> action)
        {
            var iid = typeof(IPropertyStore).GUID;
            if (SHGetPropertyStoreForWindow(window, ref iid, out var store) != 0)
            {
                return default;
            }
            try
            {
                return action(store);
            }
            finally
            {
                Marshal.ReleaseComObject(store);
            }
        }

        private static PropertyKey Key => new PropertyKey { Format = new Guid("9F4C2855-9F79-4B39-A8D0-E1D42DE1D5F3"), Id = 5 };

        public static string Get(IntPtr window) => With(window, store =>
        {
            var key = Key;
            if (store.GetValue(ref key, out var value) != 0) return null;
            var id = value.Type == VT_LPWSTR ? Marshal.PtrToStringUni(value.Value) : null;
            PropVariantClear(ref value);
            return id;
        });

        /// <param name="id">null removes the window's own id.</param>
        public static bool Set(IntPtr window, string id) => With(window, store =>
        {
            var key = Key;
            var value = id == null ? new PropVariant() : new PropVariant { Type = VT_LPWSTR, Value = Marshal.StringToCoTaskMemUni(id) };
            var result = store.SetValue(ref key, ref value);
            PropVariantClear(ref value);
            return result == 0 && store.Commit() >= 0;
        });
    }

    internal static class VbeIconForm
    {
        public static bool Ask(VbeIconSettings current, out VbeIconSettings settings)
        {
            settings = null;
            using (var form = new ToolForm { Text = "Rubberduck - VBE Icon", FormBorderStyle = FormBorderStyle.FixedDialog, MaximizeBox = false, MinimizeBox = false, ShowInTaskbar = false, StartPosition = FormStartPosition.CenterScreen, AutoSize = true, AutoSizeMode = AutoSizeMode.GrowAndShrink, Font = SystemFonts.MessageBoxFont, Padding = new Padding(12) })
            {
                var office = new RadioButton { Text = "Office icon (unchanged)", AutoSize = true, Checked = current.Kind == VbeIconKind.Office };
                var duck = new RadioButton { Text = "Rubberduck icon", AutoSize = true, Checked = current.Kind == VbeIconKind.Rubberduck };
                var own = new RadioButton { Text = "My icon file (.ico)", AutoSize = true, Checked = current.Kind == VbeIconKind.File };
                var path = new TextBox { Width = 300, Text = current.Path, AccessibleName = "Icon file" };
                var browse = new Button { Text = "Browse..." };
                browse.Click += (s, e) =>
                {
                    using (var dialog = new OpenFileDialog { Filter = "Icons (*.ico)|*.ico" })
                    {
                        if (dialog.ShowDialog() == DialogResult.OK)
                        {
                            path.Text = dialog.FileName;
                            own.Checked = true;
                        }
                    }
                };
                var file = new FlowLayoutPanel { AutoSize = true };
                file.Controls.AddRange(new Control[] { path, browse });
                var taskbar = new CheckBox { Text = "Own taskbar button (not grouped with Access)", AutoSize = true, Checked = current.OwnTaskbarButton };
                var ok = new Button { Text = "OK", DialogResult = DialogResult.OK };
                var cancel = new Button { Text = "Cancel", DialogResult = DialogResult.Cancel };
                var buttons = new FlowLayoutPanel { AutoSize = true, Anchor = AnchorStyles.Right, Margin = new Padding(0, 10, 0, 0) };
                buttons.Controls.AddRange(new Control[] { ok, cancel });
                var layout = new FlowLayoutPanel { AutoSize = true, FlowDirection = FlowDirection.TopDown, Dock = DockStyle.Fill };
                layout.Controls.AddRange(new Control[] { office, duck, own, file, taskbar, buttons });
                form.Controls.Add(layout);
                form.AcceptButton = ok;
                form.CancelButton = cancel;
                if (form.ShowDialog() != DialogResult.OK)
                {
                    return false;
                }
                settings = new VbeIconSettings { Kind = own.Checked ? VbeIconKind.File : duck.Checked ? VbeIconKind.Rubberduck : VbeIconKind.Office, Path = path.Text.Trim(), OwnTaskbarButton = taskbar.Checked };
                return true;
            }
        }
    }
}
