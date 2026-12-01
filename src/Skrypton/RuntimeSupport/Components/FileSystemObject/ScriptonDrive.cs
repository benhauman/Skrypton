using System;
using System.Collections.Generic;
using System.Linq;
using System.Reflection;
using System.Runtime.InteropServices;
using Skrypton.RuntimeSupport.Attributes;
using Skrypton.RuntimeSupport.Exceptions;

namespace Skrypton.RuntimeSupport.Components
{
    /// <summary>
    /// The Drive object of the scripting runtime (FileSystemObject.GetDrive, Drives, File.Drive, Folder.Drive) on the host's
    /// IHostFileSystemHostService. As scrrun (verified with cscript): Path ("C:", the default member), DriveLetter ("C", "" for a network share),
    /// DriveType (0 unknown, 1 removable, 2 fixed, 3 network, 4 CD-ROM, 5 RAM disk), the sizes as Doubles; a drive that is not ready raises 71
    /// (Disk not ready) for the properties of its volume.
    /// </summary>
    [SourceClassName("Drive")]
    [ComVisible(true)]
    [DefaultMember("Path")]
    internal sealed class ScriptonDrive
    {
        private readonly IHostFileSystemHostService _hostFileSystem;
        private readonly HostFileSystemDriveInfo _info;

        public ScriptonDrive(IHostFileSystemHostService hostFileSystem, HostFileSystemDriveInfo info)
        {
            _hostFileSystem = hostFileSystem ?? throw new ArgumentNullException(nameof(hostFileSystem));
            _info = info ?? throw new ArgumentNullException(nameof(info));
        }

        [DispId(0)]
        [IsDefault]
        public string Path => _info.Path;

        public string DriveLetter => ((_info.Path.Length == 2) && (_info.Path[1] == ':')) ? _info.Path.Substring(0, 1) : "";

        public int DriveType => _info.DriveType;

        public bool IsReady => _info.IsReady;

        public string ShareName => _info.ShareName;

        public string FileSystem => Ready().FileSystem;

        /// <summary>
        /// The name of the volume; setting it needs the right to (otherwise 70 Permission denied, as scrrun)
        /// </summary>
        public string VolumeName
        {
            get => Ready().VolumeName;
            set
            {
                try
                {
                    _hostFileSystem.SetVolumeName(Ready().Path, value ?? "");
                }
                catch (Exception e) when ((e is UnauthorizedAccessException) || (e is System.IO.IOException) || (e is System.Security.SecurityException) || (e is PlatformNotSupportedException))
                {
                    throw ScriptonFileSystemObject.PermissionDenied();
                }
                _info.VolumeName = value ?? "";
            }
        }

        public int SerialNumber => Ready().SerialNumber;

        public double TotalSize => Ready().TotalSize;

        public double FreeSpace => Ready().FreeSpace;

        public double AvailableSpace => Ready().AvailableSpace;

        /// <summary>
        /// The root folder of the drive ("C:\")
        /// </summary>
        public IFolder RootFolder
        {
            get
            {
                string root = Ready().Path + (_info.Path.StartsWith("/", StringComparison.Ordinal) ? "" : @"\");
                return new ScriptonFolder(_hostFileSystem, _hostFileSystem.GetDirectoryInfo(root));
            }
        }

        private HostFileSystemDriveInfo Ready() => _info.IsReady ? _info : throw new CustomException(71, ScriptonFileSystemObject.ErrorSource, "Disk not ready");
    }

    /// <summary>
    /// FileSystemObject.Drives: Count, Item(drive letter: "C", "c:", "C:\") and For Each over the Drive objects; a number is error 5, a drive that
    /// does not exist error 68 (Device unavailable), as scrrun
    /// </summary>
    [SourceClassName("Drives")]
    [ComVisible(true)]
    [DefaultMember("Item")]
    internal sealed class ScriptonDrives : IReadOnlyCollection<ScriptonDrive>
    {
        private readonly IHostFileSystemHostService _hostFileSystem;
        private readonly List<ScriptonDrive> _drives;

        public ScriptonDrives(IHostFileSystemHostService hostFileSystem)
        {
            _hostFileSystem = hostFileSystem ?? throw new ArgumentNullException(nameof(hostFileSystem));
            _drives = hostFileSystem.GetDrives().Select(d => new ScriptonDrive(hostFileSystem, d)).ToList();
        }

        public int Count => _drives.Count;

        [DispId(0)]
        [IsDefault]
        public ScriptonDrive Item(object Key)
        {
            string drivePath = ((Key is string key) ? ScriptonFileSystemObject.DrivePathOf(key) : null)
                ?? throw new InvalidProcedureCallOrArgumentException($"'Drives.Item' ({Key} is not a drive)");
            return _drives.FirstOrDefault(d => string.Equals(d.Path, drivePath, StringComparison.OrdinalIgnoreCase))
                ?? ScriptonFileSystemObject.DriveOf(_hostFileSystem, drivePath);
        }

        public IEnumerator<ScriptonDrive> GetEnumerator() => _drives.GetEnumerator();

        System.Collections.IEnumerator System.Collections.IEnumerable.GetEnumerator() => GetEnumerator();
    }
}
