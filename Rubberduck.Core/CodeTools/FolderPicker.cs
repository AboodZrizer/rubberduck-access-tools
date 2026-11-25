using System;
using System.Runtime.InteropServices;

namespace Rubberduck.CodeTools
{
    /// <summary>The folder dialog of the Explorer; Windows remembers the last folder.</summary>
    internal static class FolderPicker
    {
        private const uint PickFolders = 0x20, FileSystemOnly = 0x40, PathMustExist = 0x800;
        private const uint FileSystemPath = 0x80058000;

        /// <summary>The chosen folder, or null when cancelled.</summary>
        public static string Ask(string title)
        {
            var dialog = (IFileOpenDialog)new FileOpenDialog();
            try
            {
                var id = new Guid("6A1D0E52-5F0D-4C0B-9B7E-2D8B5B1B9A43");
                dialog.SetClientGuid(ref id);
                dialog.SetOptions(PickFolders | FileSystemOnly | PathMustExist);
                dialog.SetTitle("Rubberduck - " + title);
                if (dialog.Show(ToolForm.Vbe()) != 0)
                {
                    return null;
                }
                dialog.GetResult(out var item);
                try
                {
                    item.GetDisplayName(FileSystemPath, out var path);
                    return path;
                }
                finally
                {
                    Marshal.ReleaseComObject(item);
                }
            }
            finally
            {
                Marshal.ReleaseComObject(dialog);
            }
        }

        [ComImport, Guid("DC1C5A9C-E88A-4DDE-A5A1-60F82A20AEF7")]
        private class FileOpenDialog { }

        // The methods are in the order of the COM interface; unused ones only keep their places.
        [ComImport, Guid("D57C7288-D4AD-4768-BE02-9D969532D960"), InterfaceType(ComInterfaceType.InterfaceIsIUnknown)]
        private interface IFileOpenDialog
        {
            [PreserveSig] int Show(IntPtr owner);
            void SetFileTypes(uint count, IntPtr types);
            void SetFileTypeIndex(uint index);
            void GetFileTypeIndex(out uint index);
            void Advise(IntPtr events, out uint cookie);
            void Unadvise(uint cookie);
            void SetOptions(uint options);
            void GetOptions(out uint options);
            void SetDefaultFolder(IShellItem item);
            void SetFolder(IShellItem item);
            void GetFolder(out IShellItem item);
            void GetCurrentSelection(out IShellItem item);
            void SetFileName([MarshalAs(UnmanagedType.LPWStr)] string name);
            void GetFileName([MarshalAs(UnmanagedType.LPWStr)] out string name);
            void SetTitle([MarshalAs(UnmanagedType.LPWStr)] string title);
            void SetOkButtonLabel([MarshalAs(UnmanagedType.LPWStr)] string text);
            void SetFileNameLabel([MarshalAs(UnmanagedType.LPWStr)] string text);
            void GetResult(out IShellItem item);
            void AddPlace(IShellItem item, int place);
            void SetDefaultExtension([MarshalAs(UnmanagedType.LPWStr)] string extension);
            void Close(int result);
            void SetClientGuid(ref Guid id);
        }

        [ComImport, Guid("43826D1E-E718-42EE-BC55-A1E261C37BFE"), InterfaceType(ComInterfaceType.InterfaceIsIUnknown)]
        private interface IShellItem
        {
            void BindToHandler(IntPtr context, ref Guid handler, ref Guid id, out IntPtr result);
            void GetParent(out IShellItem parent);
            void GetDisplayName(uint kind, [MarshalAs(UnmanagedType.LPWStr)] out string name);
        }
    }
}
