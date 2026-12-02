using System;
using System.Globalization;
using System.IO;
using System.Reflection;
using System.Runtime.InteropServices;
using Skrypton.RuntimeSupport.Components;

namespace Skrypton.Windows
{
    /// <summary>
    /// The members of the built-in Shell.Application that only the shell of Windows has (the desktop, the services, the virtual folders, the
    /// context menu of a file): they are called on the shell's own Shell.Application (late bound)
    /// </summary>
    public sealed class WindowsHostShellHostService : IHostShellHostService
    {
        private readonly Lazy<object> _shell = new Lazy<object>(CreateShell);

        public object? InvokeShell(string member, object?[] arguments) => Invoke(_shell.Value, member, BindingFlags.InvokeMethod, arguments);

        public object? InvokeFolderItem(string path, string member, object?[] arguments)
        {
            if (path == null)
                throw new ArgumentNullException(nameof(path));
            string full = Path.GetFullPath(path);
            object folder = Invoke(_shell.Value, "NameSpace", BindingFlags.InvokeMethod, new object?[] { Path.GetDirectoryName(full) ?? full })
                ?? throw new DirectoryNotFoundException($"Shell.Application: the folder of '{path}' does not exist");
            object item = Invoke(folder, "ParseName", BindingFlags.InvokeMethod, new object?[] { Path.GetFileName(full) })
                ?? throw new FileNotFoundException($"Shell.Application: '{path}' does not exist", path);
            // GetLink is a property of the FolderItem, Verbs and InvokeVerb are methods
            BindingFlags kind = string.Equals(member, "GetLink", StringComparison.OrdinalIgnoreCase) ? BindingFlags.GetProperty : BindingFlags.InvokeMethod;
            return Invoke(item, member, kind, arguments);
        }

        // SHGetFileInfoW SHGFI_DISPLAYNAME: as Explorer shows the name
        public string? GetDisplayName(string path)
        {
            const uint DisplayName = 0x200; // SHGFI_DISPLAYNAME
            var info = new NativeMethods.ShellFileInfo();
            IntPtr result = NativeMethods.SHGetFileInfoW(path ?? "", 0, ref info, (uint)Marshal.SizeOf<NativeMethods.ShellFileInfo>(), DisplayName);
            return (result != IntPtr.Zero) ? info.DisplayName : null;
        }

        private static object? Invoke(object target, string member, BindingFlags kind, object?[] arguments)
        {
            try
            {
                return target.GetType().InvokeMember(member, kind, null, target, arguments, CultureInfo.InvariantCulture);
            }
            catch (TargetInvocationException e) when (e.InnerException != null)
            {
                throw e.InnerException;
            }
        }

        private static object CreateShell()
        {
            Type type = Type.GetTypeFromProgID("Shell.Application")
                ?? throw new InvalidOperationException("Shell.Application: the shell of Windows is not registered");
            return Activator.CreateInstance(type) ?? throw new InvalidOperationException("Shell.Application: the shell of Windows could not be started");
        }

        private static class NativeMethods
        {
            [DllImport("shell32.dll", CharSet = CharSet.Unicode)]
            internal static extern IntPtr SHGetFileInfoW(string pszPath, uint dwFileAttributes, ref ShellFileInfo psfi, uint cbFileInfo, uint uFlags);

            [StructLayout(LayoutKind.Sequential, CharSet = CharSet.Unicode)]
            internal struct ShellFileInfo
            {
                public IntPtr Icon;
                public int IconIndex;
                public uint Attributes;
                [MarshalAs(UnmanagedType.ByValTStr, SizeConst = 260)]
                public string DisplayName;
                [MarshalAs(UnmanagedType.ByValTStr, SizeConst = 80)]
                public string TypeName;
            }
        }
    }
}
