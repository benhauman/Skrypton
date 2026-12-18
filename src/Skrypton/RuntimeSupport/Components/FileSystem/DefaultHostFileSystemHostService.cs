using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;

namespace Skrypton.RuntimeSupport.Components
{
    /// <summary>
    /// The file system of the process (System.IO) - used by the built-in Scripting.FileSystemObject when the host has not registered an
    /// IHostFileSystemHostService of its own (moved from the test project, where it was WindowsFileSystem; it is not Windows specific). A host can
    /// derive from it to complete what .NET does not know of a drive (Skrypton.Windows: WindowsHostFileSystemHostService - the serial number and
    /// the share of a drive).
    /// </summary>
    public class DefaultHostFileSystemHostService : HostFileSystemHostServiceBase, IHostFileSystemHostService
    {
        internal static readonly DefaultHostFileSystemHostService Instance = new DefaultHostFileSystemHostService();

        protected DefaultHostFileSystemHostService()
        {
        }

        public bool FileExists(string path) => File.Exists(path);
        public bool DirectoryExists(string path) => Directory.Exists(path);

        // FileShare.Delete: as with scrrun, a file that a script still has open (a TextStream that is not closed yet - VBScript releases objects
        // immediately, .NET only when collected) can be deleted or replaced
        public StreamReader OpenTextFileRead(string path) => new StreamReader(new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.ReadWrite | FileShare.Delete));
        public Stream OpenTextFileWrite(string path, bool createIfNotExists, bool overwriteIfExists, bool append)// => new StreamWriter(path, append, unicode ? Encoding.Unicode : null);
        {
            if (path == null) throw new ArgumentNullException(nameof(path));

            if (File.Exists(path))
            {
                if (append)
                {
                    return new FileStream(path, FileMode.Append, FileAccess.Write, FileShare.ReadWrite | FileShare.Delete);
                }
                else
                {
                    if (overwriteIfExists)
                    {
                        return new FileStream(path, FileMode.Create, FileAccess.Write, FileShare.ReadWrite | FileShare.Delete);
                    }
                    else
                    {
                        throw new System.IO.IOException("File overwrite is forbidden. file: " + path);
                    }
                }
            }
            else
            {
                if (createIfNotExists)
                {
                    return new FileStream(path, FileMode.CreateNew, FileAccess.Write, FileShare.ReadWrite | FileShare.Delete);
                }
                else
                {
                    throw new System.IO.IOException("File not found. file: " + path);
                }
            }
        }

        public HostFileSystemDirectoryInfo CreateDirectory(string path) => new HostFileSystemDirectoryInfo(path, Directory.CreateDirectory(path).Name, true);

        public void DeleteFile(string path) => File.Delete(path);
        public FileAttributes GetAttributes(string path) => File.GetAttributes(path);

        public void SetAttributes(string path, FileAttributes attributes) => File.SetAttributes(path, attributes);

        public void SetLastWriteTime(string path, DateTime lastWriteTime)
        {
            if (Directory.Exists(path))
                Directory.SetLastWriteTime(path, lastWriteTime);
            else
                File.SetLastWriteTime(path, lastWriteTime);
        }

        public void DeleteDirectory(string path, bool recursive) =>
            Directory.Delete(path, recursive);

        public void MoveFile(string src, string dst) => File.Move(src, dst);
        public void MoveDirectory(string src, string dst) => Directory.Move(src, dst);

        public void CopyFile(string src, string dst, bool overwrite) =>
            File.Copy(src, dst, overwrite);

        /// <summary>
        /// The files of a directory, by name as on NTFS (the order of Folder.Files on Windows) - on Linux a listing has the order of the directory
        /// entries
        /// </summary>
        public IEnumerable<HostFileSystemFileInfo> GetFiles(string directory) => new DirectoryInfo(directory).EnumerateFiles().OrderBy(info => info.Name, StringComparer.OrdinalIgnoreCase).Select(ToFileInfo).ToArray(); // the data of the listing: no call per file (Files.Count of a folder of many files - CI time)

        /// <summary>
        /// The subdirectories of a directory, by name as GetFiles
        /// </summary>
        public IEnumerable<HostFileSystemDirectoryInfo> GetDirectories(string directory)
        {
            return new DirectoryInfo(directory).EnumerateDirectories().OrderBy(info => info.Name, StringComparer.OrdinalIgnoreCase).Select(info => ToDirectoryInfo(info.FullName, info)).ToArray(); // the data of the listing
        }

        public bool DriveExists(string path)
        {
            string root = Path.GetPathRoot(path);
            if (string.IsNullOrEmpty(root)) return false;

            root = root.TrimEnd(Path.DirectorySeparatorChar) + Path.DirectorySeparatorChar;

            return DriveInfo.GetDrives()
                .Any(d => string.Equals(d.Name, root, StringComparison.OrdinalIgnoreCase));
        }

        public HostFileSystemDirectoryInfo GetDirectoryInfo(string path)
        {
            DirectoryInfo nfo = new DirectoryInfo(path);
            if (!nfo.Exists)
                throw new System.IO.DirectoryNotFoundException(path);
            return ToDirectoryInfo(path, nfo);
        }

        private static HostFileSystemDirectoryInfo ToDirectoryInfo(string path, DirectoryInfo nfo)
        {
            return new HostFileSystemDirectoryInfo(path, nfo.Name, nfo.Exists)
            {
                DateCreated = nfo.CreationTime,
                DateLastModified = nfo.LastWriteTime,
                DateLastAccessed = nfo.LastAccessTime,
            };
        }
        private static HostFileSystemFileInfo ToFileInfo(FileInfo info)
        {
            return info.Exists
                ? new HostFileSystemFileInfo(info.FullName, info.Name, true, info.Length, info.CreationTime, info.LastWriteTime, info.LastAccessTime)
                : new HostFileSystemFileInfo(info.FullName, info.Name, false);
        }

        public HostFileSystemFileInfo GetFileInfo(string path)
        {
            var nfo = new FileInfo(path);
            if (!nfo.Exists)
                throw new System.IO.FileNotFoundException(path);
            return ToFileInfo(nfo);
        }

        public void CopyDirectory(string sourcePath, string newPath, bool overwrite)
        {
            Directory.CreateDirectory(newPath);
            foreach (var file in Directory.GetFiles(sourcePath))
            {
                var dest = System.IO.Path.Combine(newPath, System.IO.Path.GetFileName(file));
                File.Copy(file, dest, overwrite);
            }
            foreach (var folder in Directory.GetDirectories(sourcePath))
                CopyDirectory(folder, System.IO.Path.Combine(newPath, System.IO.Path.GetFileName(folder)), overwrite);
        }

        // the temporary folder without a separator at the end, as scrrun
        public HostFileSystemDirectoryInfo GetSpecialFolderTemp()
        {
            string path = TrimSeparator(Path.GetTempPath());
            DirectoryInfo nfo = new DirectoryInfo(path);
            if (!nfo.Exists)
                throw new System.IO.DirectoryNotFoundException(path);
            return new HostFileSystemDirectoryInfo(path, nfo.Name, nfo.Exists);
        }

        public string GetCurrentDirectory() => Directory.GetCurrentDirectory();

        public void SetCurrentDirectory(string path) => Directory.SetCurrentDirectory(path);

        // the folder as the system defines it, also if it has not been created (as WSH)
        public string GetSpecialFolderPath(Environment.SpecialFolder folder)
        {
            string path = Environment.GetFolderPath(folder, Environment.SpecialFolderOption.DoNotVerify);
            // .NET (not .NET Framework) has no path for PrinterShortcuts; on Windows it is the default of FOLDERID_PrintHood
            if ((path.Length == 0) && (folder == Environment.SpecialFolder.PrinterShortcuts) && System.Runtime.InteropServices.RuntimeInformation.IsOSPlatform(System.Runtime.InteropServices.OSPlatform.Windows))
                path = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.ApplicationData, Environment.SpecialFolderOption.DoNotVerify), "Microsoft", "Windows", "Printer Shortcuts");
            return path;
        }

        // the drives of System.IO.DriveInfo ("C:\" is the drive "C:"; on Linux and macOS the mount points); .NET has no serial number and no
        // share name of a mapped drive
        public IReadOnlyList<HostFileSystemDriveInfo> GetDrives() => DriveInfo.GetDrives().Select(d => CompleteDrive(ToDriveInfo(d))).ToList();

        /// <summary>
        /// Completes what .NET does not know of a drive (SerialNumber, ShareName, the sizes of a network share) - nothing here
        /// </summary>
        protected virtual HostFileSystemDriveInfo CompleteDrive(HostFileSystemDriveInfo drive) => drive;

        // the volume label of System.IO.DriveInfo (Windows; other systems: PlatformNotSupportedException)
        public void SetVolumeName(string drivePath, string volumeName) => new DriveInfo(drivePath + Path.DirectorySeparatorChar).VolumeLabel = volumeName;

        // .NET has no short (8.3) names: the path itself (Skrypton.Windows: GetShortPathNameW)
        public virtual string GetShortPath(string path) => path;

        // Windows only: on other systems scripts append "\" to the path, which must stay "/tmp/\name" (a file of /tmp)
        private static string TrimSeparator(string path)
        {
            string root = Path.GetPathRoot(path) ?? "";
            return ((Path.DirectorySeparatorChar == '\\') && (path.Length > root.Length)) ? path.TrimEnd(Path.DirectorySeparatorChar, Path.AltDirectorySeparatorChar) : path;
        }

        // .NET has no short (8.3) names: the path itself (Skrypton.Windows: GetLongPathNameW)
        public virtual string GetLongPath(string path) => path;

        // the names that Windows gives a type it does not know ("TXT File"); Skrypton.Windows asks the shell (SHGetFileInfoW)
        public virtual string GetTypeName(string path, bool isFolder)
        {
            if (isFolder)
                return "File folder";
            string extension = Path.GetExtension(path ?? "").TrimStart('.');
            return (extension.Length == 0) ? "File" : extension.ToUpperInvariant() + " File";
        }

        public HostFileSystemDriveInfo? GetDrive(string drivePath)
        {
            string path = drivePath ?? "";
            if (path.StartsWith(@"\\", StringComparison.Ordinal) || path.StartsWith("//", StringComparison.Ordinal))
            {
                // a network share: a drive of the type network while the share can be reached; .NET has no sizes for it
                return Directory.Exists(path + Path.DirectorySeparatorChar)
                    ? CompleteDrive(new HostFileSystemDriveInfo(path, 3, isReady: true) { ShareName = path })
                    : null;
            }
            return GetDrives().FirstOrDefault(d => string.Equals(d.Path, path, StringComparison.OrdinalIgnoreCase));
        }

        private static HostFileSystemDriveInfo ToDriveInfo(DriveInfo drive)
        {
            string path = drive.Name.TrimEnd('\\', '/');
            if (path.Length == 0)
                path = drive.Name; // "/"
            int driveType = drive.DriveType switch
            {
                DriveType.Removable => 1,
                DriveType.Fixed => 2,
                DriveType.Network => 3,
                DriveType.CDRom => 4,
                DriveType.Ram => 5,
                _ => 0,
            };
            var info = new HostFileSystemDriveInfo(path, driveType, drive.IsReady);
            if (drive.IsReady)
            {
                info.FileSystem = drive.DriveFormat;
                info.VolumeName = drive.VolumeLabel;
                info.TotalSize = drive.TotalSize;
                info.FreeSpace = drive.TotalFreeSpace;
                info.AvailableSpace = drive.AvailableFreeSpace;
            }
            return info;
        }
    }
}
