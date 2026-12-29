using System;
using System.IO;
using System.Runtime.InteropServices;
using System.Windows.Forms;

namespace Topr.App
{
    /// <summary>
    /// Folder choice through the modern Windows file dialog (IFileOpenDialog with FOS_PICKFOLDERS):
    /// it has the address bar and opens in the folder given as the start. If the modern dialog is not
    /// available, the classic folder browser is used instead.
    /// Returns the chosen full path, or null when the user cancelled.
    /// </summary>
    internal static class FolderPicker
    {
        private const uint FOS_PICKFOLDERS = 0x00000020;
        private const uint FOS_FORCEFILESYSTEM = 0x00000040;
        private const uint FOS_PATHMUSTEXIST = 0x00000800;
        private const uint SIGDN_FILESYSPATH = 0x80058000;
        private const int HRESULT_CANCELLED = unchecked((int)0x800704C7); // HRESULT_FROM_WIN32(ERROR_CANCELLED)

        private static readonly Guid CLSID_FileOpenDialog = new Guid("DC1C5A9C-E88A-4dde-A5A1-60F82A20AEF7");
        private static readonly Guid IID_IShellItem = new Guid("43826d1e-e718-42ee-bc55-a1e261c37bfe");

        public static string Pick(IWin32Window owner, string startFolder, string title)
        {
            try
            {
                // Null here means the user cancelled in the modern dialog: that is an answer, not a failure.
                return PickModern(owner, startFolder, title);
            }
            catch (Exception)
            {
                // Modern dialog unavailable: fall through to the classic one.
            }

            using (FolderBrowserDialog dialog = new FolderBrowserDialog())
            {
                dialog.Description = title;
                dialog.ShowNewFolderButton = true;
                if (!string.IsNullOrEmpty(startFolder) && Directory.Exists(startFolder)) dialog.SelectedPath = startFolder;
                if (dialog.ShowDialog(owner) != DialogResult.OK) return null;
                return dialog.SelectedPath;
            }
        }

        private static string PickModern(IWin32Window owner, string startFolder, string title)
        {
            IFileOpenDialog dialog = (IFileOpenDialog)Activator.CreateInstance(Type.GetTypeFromCLSID(CLSID_FileOpenDialog));
            try
            {
                uint options;
                Check(dialog.GetOptions(out options));
                Check(dialog.SetOptions(options | FOS_PICKFOLDERS | FOS_FORCEFILESYSTEM | FOS_PATHMUSTEXIST));
                Check(dialog.SetTitle(title ?? string.Empty));

                IShellItem start = ItemFromPath(startFolder);
                if (start != null)
                {
                    try
                    {
                        Check(dialog.SetFolder(start));
                    }
                    finally
                    {
                        Marshal.ReleaseComObject(start);
                    }
                }

                IntPtr parent = owner == null ? IntPtr.Zero : owner.Handle;
                int hr = dialog.Show(parent);
                if (hr == HRESULT_CANCELLED) return null;
                Check(hr);

                IShellItem result;
                Check(dialog.GetResult(out result));
                try
                {
                    return DisplayPath(result);
                }
                finally
                {
                    Marshal.ReleaseComObject(result);
                }
            }
            finally
            {
                Marshal.ReleaseComObject(dialog);
            }
        }

        private static IShellItem ItemFromPath(string path)
        {
            if (string.IsNullOrEmpty(path) || !Directory.Exists(path)) return null;
            Guid iid = IID_IShellItem;
            IShellItem item;
            Check(SHCreateItemFromParsingName(path, IntPtr.Zero, ref iid, out item));
            return item;
        }

        private static string DisplayPath(IShellItem item)
        {
            IntPtr text;
            Check(item.GetDisplayName(SIGDN_FILESYSPATH, out text));
            try
            {
                return Marshal.PtrToStringUni(text);
            }
            finally
            {
                Marshal.FreeCoTaskMem(text);
            }
        }

        private static void Check(int hresult)
        {
            if (hresult < 0) Marshal.ThrowExceptionForHR(hresult);
        }

        [DllImport("shell32.dll", CharSet = CharSet.Unicode)]
        private static extern int SHCreateItemFromParsingName(
            [MarshalAs(UnmanagedType.LPWStr)] string path, IntPtr bindContext, ref Guid riid,
            [MarshalAs(UnmanagedType.Interface)] out IShellItem item);

        [ComImport, Guid("43826d1e-e718-42ee-bc55-a1e261c37bfe"), InterfaceType(ComInterfaceType.InterfaceIsIUnknown)]
        private interface IShellItem
        {
            [PreserveSig] int BindToHandler(IntPtr bindContext, ref Guid handlerId, ref Guid riid, out IntPtr ppv);
            [PreserveSig] int GetParent(out IShellItem parent);
            [PreserveSig] int GetDisplayName(uint sigdnName, out IntPtr name);
            [PreserveSig] int GetAttributes(uint mask, out uint attributes);
            [PreserveSig] int Compare(IShellItem other, uint hint, out int order);
        }

        // Method order follows the Windows vtable (IModalWindow, IFileDialog, IFileOpenDialog). Do not reorder.
        [ComImport, Guid("d57c7288-d4ad-4768-be02-9d969532d960"), InterfaceType(ComInterfaceType.InterfaceIsIUnknown)]
        private interface IFileOpenDialog
        {
            [PreserveSig] int Show(IntPtr parent);
            [PreserveSig] int SetFileTypes(uint count, IntPtr filters);
            [PreserveSig] int SetFileTypeIndex(uint index);
            [PreserveSig] int GetFileTypeIndex(out uint index);
            [PreserveSig] int Advise(IntPtr events, out uint cookie);
            [PreserveSig] int Unadvise(uint cookie);
            [PreserveSig] int SetOptions(uint options);
            [PreserveSig] int GetOptions(out uint options);
            [PreserveSig] int SetDefaultFolder(IShellItem item);
            [PreserveSig] int SetFolder(IShellItem item);
            [PreserveSig] int GetFolder(out IShellItem item);
            [PreserveSig] int GetCurrentSelection(out IShellItem item);
            [PreserveSig] int SetFileName([MarshalAs(UnmanagedType.LPWStr)] string name);
            [PreserveSig] int GetFileName(out IntPtr name);
            [PreserveSig] int SetTitle([MarshalAs(UnmanagedType.LPWStr)] string title);
            [PreserveSig] int SetOkButtonLabel([MarshalAs(UnmanagedType.LPWStr)] string text);
            [PreserveSig] int SetFileNameLabel([MarshalAs(UnmanagedType.LPWStr)] string text);
            [PreserveSig] int GetResult(out IShellItem item);
            [PreserveSig] int AddPlace(IShellItem item, uint placement);
            [PreserveSig] int SetDefaultExtension([MarshalAs(UnmanagedType.LPWStr)] string extension);
            [PreserveSig] int Close(int hresult);
            [PreserveSig] int SetClientGuid(ref Guid guid);
            [PreserveSig] int ClearClientData();
            [PreserveSig] int SetFilter(IntPtr filter);
            [PreserveSig] int GetResults(out IntPtr items);
            [PreserveSig] int GetSelectedItems(out IntPtr items);
        }
    }
}
