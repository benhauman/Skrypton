using System;
using System.Runtime.InteropServices;
using Skrypton.RuntimeSupport.Components;

namespace Skrypton.Windows
{
    /// <summary>
    /// The file system of the process with what Windows knows of a drive and .NET does not: the serial number and the volume name
    /// (GetVolumeInformationW, also of a network share), the share of a mapped drive letter (WNetGetConnectionW) and the sizes of a network share
    /// (GetDiskFreeSpaceExW) - as the scripting runtime's Drive object reads them
    /// </summary>
    public sealed class WindowsHostFileSystemHostService : DefaultHostFileSystemHostService
    {
        protected override HostFileSystemDriveInfo CompleteDrive(HostFileSystemDriveInfo drive)
        {
            if (drive == null)
                throw new ArgumentNullException(nameof(drive));
            bool isShare = drive.Path.StartsWith(@"\\", StringComparison.Ordinal) || drive.Path.StartsWith("//", StringComparison.Ordinal);
            string root = drive.Path + @"\";
            if (drive.IsReady)
            {
                var volumeName = new char[261];
                var fileSystem = new char[261];
                if (NativeMethods.GetVolumeInformationW(root, volumeName, volumeName.Length, out uint serialNumber, out _, out _, fileSystem, fileSystem.Length))
                {
                    drive.SerialNumber = unchecked((int)serialNumber);
                    drive.VolumeName = Text(volumeName);
                    if (isShare)
                        drive.FileSystem = Text(fileSystem);
                }
                if (isShare && NativeMethods.GetDiskFreeSpaceExW(root, out ulong available, out ulong total, out ulong free))
                {
                    drive.AvailableSpace = (long)available;
                    drive.TotalSize = (long)total;
                    drive.FreeSpace = (long)free;
                }
            }
            if (!isShare && (drive.DriveType == 3))
            {
                var remoteName = new char[1024];
                int length = remoteName.Length;
                if (NativeMethods.WNetGetConnectionW(drive.Path, remoteName, ref length) == 0)
                    drive.ShareName = Text(remoteName);
            }
            return drive;
        }

        /// <summary>
        /// The short (8.3) form of the path, as the file system has it (GetShortPathNameW); the path itself if it has none
        /// </summary>
        public override string GetShortPath(string path)
        {
            var buffer = new char[32768];
            int length = NativeMethods.GetShortPathNameW(path ?? "", buffer, buffer.Length);
            return ((length > 0) && (length < buffer.Length)) ? new string(buffer, 0, length) : (path ?? "");
        }

        /// <summary>
        /// The long form of the path, as the file system has it (GetLongPathNameW); the path itself if it does not exist
        /// </summary>
        public override string GetLongPath(string path)
        {
            var buffer = new char[32768];
            int length = NativeMethods.GetLongPathNameW(path ?? "", buffer, buffer.Length);
            return ((length > 0) && (length < buffer.Length)) ? new string(buffer, 0, length) : (path ?? "");
        }

        /// <summary>
        /// The type as the shell names it ("Text Document", "File folder" - SHGetFileInfoW SHGFI_TYPENAME)
        /// </summary>
        public override string GetTypeName(string path, bool isFolder)
        {
            const uint FileAttributeDirectory = 0x10;
            const uint FileAttributeNormal = 0x80;
            const uint TypeName = 0x400; // SHGFI_TYPENAME
            const uint UseFileAttributes = 0x10; // SHGFI_USEFILEATTRIBUTES
            var info = new NativeMethods.ShellFileInfo();
            IntPtr result = NativeMethods.SHGetFileInfoW(path ?? "", isFolder ? FileAttributeDirectory : FileAttributeNormal, ref info, (uint)Marshal.SizeOf<NativeMethods.ShellFileInfo>(), TypeName | UseFileAttributes);
            return (result != IntPtr.Zero) ? (info.TypeName ?? "") : base.GetTypeName(path ?? "", isFolder);
        }

        private static string Text(char[] buffer)
        {
            int end = Array.IndexOf(buffer, '\0');
            return new string(buffer, 0, (end < 0) ? buffer.Length : end);
        }

        private static class NativeMethods
        {
            [DllImport("kernel32.dll", CharSet = CharSet.Unicode, SetLastError = true)]
            [return: MarshalAs(UnmanagedType.Bool)]
            internal static extern bool GetVolumeInformationW(string lpRootPathName, [Out] char[] lpVolumeNameBuffer, int nVolumeNameSize, out uint lpVolumeSerialNumber, out uint lpMaximumComponentLength, out uint lpFileSystemFlags, [Out] char[] lpFileSystemNameBuffer, int nFileSystemNameSize);

            [DllImport("kernel32.dll", CharSet = CharSet.Unicode, SetLastError = true)]
            [return: MarshalAs(UnmanagedType.Bool)]
            internal static extern bool GetDiskFreeSpaceExW(string lpDirectoryName, out ulong lpFreeBytesAvailable, out ulong lpTotalNumberOfBytes, out ulong lpTotalNumberOfFreeBytes);

            [DllImport("mpr.dll", CharSet = CharSet.Unicode)]
            internal static extern int WNetGetConnectionW(string lpLocalName, [Out] char[] lpRemoteName, ref int lpnLength);

            [DllImport("kernel32.dll", CharSet = CharSet.Unicode, SetLastError = true)]
            internal static extern int GetShortPathNameW(string lpszLongPath, [Out] char[] lpszShortPath, int cchBuffer);

            [DllImport("kernel32.dll", CharSet = CharSet.Unicode, SetLastError = true)]
            internal static extern int GetLongPathNameW(string lpszShortPath, [Out] char[] lpszLongPath, int cchBuffer);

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
