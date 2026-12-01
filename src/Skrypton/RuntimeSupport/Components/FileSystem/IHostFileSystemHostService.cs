using System;
using System.Collections.Generic;

namespace Skrypton.RuntimeSupport.Components;

public interface IHostFileSystemHostService
{
    bool FileExists(string path);
    bool DirectoryExists(string path);
    System.IO.StreamReader OpenTextFileRead(string path);
    System.IO.Stream OpenTextFileWrite(string path, bool createIfNotExists, bool overwriteIfExists, bool append);
    HostFileSystemDirectoryInfo CreateDirectory(string path);
    void DeleteFile(string path);
    void DeleteDirectory(string path, bool recursive);
    void MoveFile(string src, string dst);
    void MoveDirectory(string src, string dst);
    void CopyFile(string src, string dst, bool overwrite);

    IEnumerable<HostFileSystemFileInfo> GetFiles(string directory);
    IEnumerable<HostFileSystemDirectoryInfo> GetDirectories(string directory);
    bool DriveExists(string path); // OS‑dependent implementation

    /// <summary>
    /// The current directory of the script (WshShell.CurrentDirectory)
    /// </summary>
    string GetCurrentDirectory();

    /// <summary>
    /// Changes the current directory (WshShell.CurrentDirectory); a directory that does not exist raises a DirectoryNotFoundException
    /// </summary>
    void SetCurrentDirectory(string path);

    /// <summary>
    /// The path of a special folder of the system, "" if it has none (WshShell.SpecialFolders)
    /// </summary>
    string GetSpecialFolderPath(Environment.SpecialFolder folder);

    HostFileSystemDirectoryInfo GetDirectoryInfo(string path);
    HostFileSystemFileInfo GetFileInfo(string path);
    void CopyDirectory(string sourcePath, string newPath, bool overwrite);
    HostFileSystemDirectoryInfo GetSpecialFolderTemp();

    /// <summary>
    /// The attributes of a file or a folder (ReadOnly, Hidden, System, Directory, Archive ..) - File.Attributes / Folder.Attributes, and Force of
    /// DeleteFile / DeleteFolder (a read-only one is Permission denied without Force)
    /// </summary>
    System.IO.FileAttributes GetAttributes(string path);

    void SetAttributes(string path, System.IO.FileAttributes attributes);

    /// <summary>
    /// Set the time of the last change of a file or a folder - Shell.Application FolderItem.ModifyDate
    /// </summary>
    void SetLastWriteTime(string path, DateTime lastWriteTime);

    /// <summary>
    /// The drives of the system (FileSystemObject.Drives)
    /// </summary>
    IReadOnlyList<HostFileSystemDriveInfo> GetDrives();

    /// <summary>
    /// The drive "X:" or the network share "\\server\share" (FileSystemObject.GetDrive, File.Drive, Folder.Drive) - null if there is none
    /// </summary>
    HostFileSystemDriveInfo? GetDrive(string drivePath);

    /// <summary>
    /// The short (8.3) form of the path - File.ShortPath / Folder.ShortPath; the path itself where the file system has no short names
    /// </summary>
    string GetShortPath(string path);

    /// <summary>
    /// The long form of a path that has short (8.3) names in it - Shell.Application's paths; the path itself where the file system has no short names
    /// </summary>
    string GetLongPath(string path);

    /// <summary>
    /// The type of a file or a folder as the shell names it ("Text Document", "File folder") - File.Type / Folder.Type
    /// </summary>
    string GetTypeName(string path, bool isFolder);

    /// <summary>
    /// Sets the volume name of a drive (Drive.VolumeName = ...); a user that may not raises an UnauthorizedAccessException
    /// </summary>
    void SetVolumeName(string drivePath, string volumeName);
}

/// <summary>
/// A drive as the scripting runtime's Drive object shows it
/// </summary>
public sealed class HostFileSystemDriveInfo
{
    public HostFileSystemDriveInfo(string path, int driveType, bool isReady)
    {
        Path = path ?? throw new ArgumentNullException(nameof(path));
        DriveType = driveType;
        IsReady = isReady;
    }

    /// <summary>
    /// "C:" or "\\server\share"
    /// </summary>
    public string Path { get; }

    /// <summary>
    /// The DriveTypeConst of the scripting runtime: 0 unknown, 1 removable, 2 fixed, 3 network, 4 CD-ROM, 5 RAM disk
    /// </summary>
    public int DriveType { get; }

    public bool IsReady { get; }

    public string FileSystem { get; set; } = "";

    public string VolumeName { get; set; } = "";

    /// <summary>
    /// The serial number of the volume (0 if the host does not know it)
    /// </summary>
    public int SerialNumber { get; set; }

    /// <summary>
    /// The network share of the drive ("" for a local drive)
    /// </summary>
    public string ShareName { get; set; } = "";

    public long TotalSize { get; set; }

    public long FreeSpace { get; set; }

    public long AvailableSpace { get; set; }
}
public sealed class HostFileSystemDirectoryInfo
{
    public string Path { get; }
    public string Name { get; }
    public bool Exists { get; }

    public HostFileSystemDirectoryInfo(string path, string name, bool exists)
    {
        Path = path ?? throw new ArgumentNullException(nameof(path));
        Name = name ?? throw new ArgumentNullException(nameof(name));
        Exists = exists;
    }

    /// <summary>
    /// The times of the folder (Folder.DateCreated, DateLastModified, DateLastAccessed) - DateTime.MinValue if the host service does not provide them
    /// </summary>
    public DateTime DateCreated { get; set; }

    public DateTime DateLastModified { get; set; }

    public DateTime DateLastAccessed { get; set; }
}
public sealed class HostFileSystemFileInfo
{
    public string Path { get; }
    public string Name { get; }
    public bool Exists { get; }

    public HostFileSystemFileInfo(string path, string name, bool exists)
    {
        Path = path ?? throw new ArgumentNullException(nameof(path));
        Name = name ?? throw new ArgumentNullException(nameof(name));
        Exists = exists;
    }

    /// <summary>
    /// A file with its size and times (File.Size, DateCreated, DateLastModified, DateLastAccessed)
    /// </summary>
    public HostFileSystemFileInfo(string path, string name, bool exists, long size, DateTime dateCreated, DateTime dateLastModified, DateTime dateLastAccessed)
        : this(path, name, exists)
    {
        Size = size;
        DateCreated = dateCreated;
        DateLastModified = dateLastModified;
        DateLastAccessed = dateLastAccessed;
    }

    /// <summary>
    /// The size in bytes (0 if the host service does not provide it)
    /// </summary>
    public long Size { get; }

    public DateTime DateCreated { get; }

    public DateTime DateLastModified { get; }

    public DateTime DateLastAccessed { get; }
}
public abstract class HostFileSystemHostServiceBase
{
    protected HostFileSystemHostServiceBase()
    {
    }
}