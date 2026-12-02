using System;
using System.Collections;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Runtime.InteropServices;
using System.Text.RegularExpressions;
using Skrypton.RuntimeSupport.Attributes;
using Skrypton.RuntimeSupport.Exceptions;

namespace Skrypton.RuntimeSupport.Components
{
    /// <summary>
    /// Shell.Application's Folder of a folder of the file system (Shell.NameSpace, FolderItem.GetFolder) through the host's
    /// IHostFileSystemHostService. As Windows (verified with cscript): TypeName "Folder3"; the default member is Title (the name of the folder;
    /// "Local Disk (C:)" for the root of a drive); Items lists the folders and files that are not hidden, sorted by name.
    /// </summary>
    [SourceClassName("Folder3")]
    [ComVisible(true)]
    [ClassInterface(ClassInterfaceType.AutoDispatch)]
    [System.Reflection.DefaultMember("Title")]
    internal sealed class ScriptonShellFolder
    {
        private readonly ScriptonShellApplication _shell;

        public ScriptonShellFolder(ScriptonShellApplication shell, string path)
        {
            _shell = shell ?? throw new ArgumentNullException(nameof(shell));
            FolderPath = path ?? throw new ArgumentNullException(nameof(path));
        }

        internal string FolderPath { get; }

        [DispId(0)]
        [IsDefault]
        public string Title => ScriptonShellFolderItem.DisplayName(_shell, FolderPath, isFolder: true);

        [DispId(0x60020001)]
        public object Application => _shell;

        /// <summary>
        /// The Folder of the folder that contains this one (the root of a drive: the shell's "This PC" of the host, Nothing without one)
        /// </summary>
        [DispId(0x60020003)]
        public object? ParentFolder
        {
            [return: MarshalAs(UnmanagedType.IDispatch)]
            get
            {
                string? parent = Path.GetDirectoryName(FolderPath);
                if (!string.IsNullOrEmpty(parent))
                    return new ScriptonShellFolder(_shell, parent!);
                return (_shell.TryGetShell() is IHostShellHostService shell) ? shell.InvokeShell(nameof(ScriptonShellApplication.NameSpace), new object?[] { 17 }) : null;
            }
        }

        /// <summary>
        /// The FolderItem of this folder (Folder2.Self)
        /// </summary>
        [DispId(0x60030000)]
        public ScriptonShellFolderItem Self => new ScriptonShellFolderItem(_shell, FolderPath, isFolder: true);

        [DispId(0x60020004)]
        public ScriptonShellFolderItems Items() => new ScriptonShellFolderItems(_shell, this, ListItems());

        /// <summary>
        /// The FolderItem of a folder or file of the folder (not case-sensitive; also a hidden one); Nothing if there is none, as Windows
        /// </summary>
        [DispId(0x60020005)]
        [return: MarshalAs(UnmanagedType.IDispatch)]
        public object? ParseName([In, MarshalAs(UnmanagedType.BStr)] string bName)
        {
            if (string.IsNullOrEmpty(bName) || (bName.IndexOfAny(Separators) >= 0))
                return null;
            IHostFileSystemHostService fileSystem = _shell.FileSystem;
            HostFileSystemDirectoryInfo? folder = fileSystem.GetDirectories(FolderPath).FirstOrDefault(d => string.Equals(d.Name, bName, StringComparison.OrdinalIgnoreCase));
            if (folder != null)
                return new ScriptonShellFolderItem(_shell, folder.Path, isFolder: true);
            HostFileSystemFileInfo? file = fileSystem.GetFiles(FolderPath).FirstOrDefault(f => string.Equals(f.Name, bName, StringComparison.OrdinalIgnoreCase));
            return (file == null) ? null : new ScriptonShellFolderItem(_shell, file.Path, isFolder: false);
        }

        /// <summary>
        /// Creates a folder in the folder (nothing if it exists, as Windows)
        /// </summary>
        [DispId(0x60020006)]
        public void NewFolder([In, MarshalAs(UnmanagedType.BStr)] string bName, [In, Optional] object? vOptions)
        {
            string path = Path.Combine(FolderPath, bName ?? "");
            if (!_shell.FileSystem.DirectoryExists(path))
                _shell.FileSystem.CreateDirectory(path);
        }

        /// <summary>
        /// Moves files and folders into the folder - a path (wildcards in the name), a FolderItem or FolderItems; vOptions is ignored: there is no
        /// dialog, a file or folder of the same name is replaced (as "Yes to All")
        /// </summary>
        [DispId(0x60020007)]
        public void MoveHere([In] object? vItem, [In, Optional] object? vOptions) => Transfer(vItem, move: true);

        /// <summary>
        /// Copies files and folders into the folder - as MoveHere
        /// </summary>
        [DispId(0x60020008)]
        public void CopyHere([In] object? vItem, [In, Optional] object? vOptions) => Transfer(vItem, move: false);

        /// <summary>
        /// The details of an item of the folder as the columns of Explorer's details view show them: 0 Name, 1 Size ("1.95 KB", "" for a
        /// folder), 2 Item type, 3 Date modified, 4 Date created; other columns "". The item Nothing / Empty: the names of the columns.
        /// </summary>
        [DispId(0x60020009)]
        public string GetDetailsOf([In] object? vItem, [In] int iColumn)
        {
            if (!(ScriptonShellApplication.Unwrap(vItem) is ScriptonShellFolderItem item))
                return ((iColumn >= 0) && (iColumn < ColumnNames.Length)) ? ColumnNames[iColumn] : "";
            switch (iColumn)
            {
                case 0:
                    return item.Name;
                case 1:
                    return item.IsFolder ? "" : FormatByteSize(item.Size);
                case 2:
                    return item.Type;
                case 3:
                    return FormatDate(item.ModifyDate);
                case 4:
                    return FormatDate(item.IsFolder ? _shell.FileSystem.GetDirectoryInfo(item.Path).DateCreated : _shell.FileSystem.GetFileInfo(item.Path).DateCreated);
                default:
                    return "";
            }
        }

        private static readonly char[] Separators = { '\\', '/' };

        private static readonly char[] Wildcards = { '*', '?' };

        private static readonly string[] ColumnNames = { "Name", "Size", "Item type", "Date modified", "Date created" };

        /// <summary>
        /// The size as Windows' StrFormatByteSize: "N bytes", or three significant digits (cut, not rounded) of KB, MB, GB, TB
        /// </summary>
        internal static string FormatByteSize(long size)
        {
            if (size < 1024)
                return size.ToString(CultureInfo.CurrentCulture) + " bytes";
            string[] units = { "KB", "MB", "GB", "TB", "PB" };
            double value = size / 1024.0;
            int unit = 0;
            while ((value >= 1000) && (unit < units.Length - 1))
            {
                value /= 1024;
                unit++;
            }
            int decimals = (value < 10) ? 2 : (value < 100) ? 1 : 0;
            double factor = Math.Pow(10, decimals);
            double cut = Math.Floor(value * factor) / factor;
            return cut.ToString("F" + decimals.ToString(CultureInfo.InvariantCulture), CultureInfo.CurrentCulture) + " " + units[unit];
        }

        private static string FormatDate(DateTime date)
        {
            DateTimeFormatInfo format = CultureInfo.CurrentCulture.DateTimeFormat;
            return date.ToString(format.ShortDatePattern + " " + format.ShortTimePattern, CultureInfo.CurrentCulture);
        }

        /// <summary>
        /// The folders and files of the folder that are not hidden, sorted by name (as Explorer)
        /// </summary>
        private List<ScriptonShellFolderItem> ListItems()
        {
            IHostFileSystemHostService fileSystem = _shell.FileSystem;
            IEnumerable<ScriptonShellFolderItem> folders = fileSystem.GetDirectories(FolderPath).Select(d => new ScriptonShellFolderItem(_shell, d.Path, isFolder: true));
            IEnumerable<ScriptonShellFolderItem> files = fileSystem.GetFiles(FolderPath).Select(f => new ScriptonShellFolderItem(_shell, f.Path, isFolder: false));
            return folders.Concat(files)
                .Where(i => (fileSystem.GetAttributes(i.Path) & FileAttributes.Hidden) == 0)
                .OrderBy(i => i.Name, StringComparer.OrdinalIgnoreCase)
                .ToList();
        }

        private void Transfer(object? vItem, bool move)
        {
            IHostFileSystemHostService fileSystem = _shell.FileSystem;
            foreach (string source in SourcesOf(ScriptonShellApplication.Unwrap(vItem)))
            {
                string name = Path.GetFileName(source.TrimEnd(Path.DirectorySeparatorChar, Path.AltDirectorySeparatorChar));
                string target = Path.Combine(FolderPath, name);
                if (fileSystem.DirectoryExists(source))
                {
                    string full = ScriptonShellApplication.FolderPath(source);
                    if (string.Equals(full, FolderPath, StringComparison.OrdinalIgnoreCase)
                        || FolderPath.StartsWith(full + Path.DirectorySeparatorChar, StringComparison.OrdinalIgnoreCase))
                        throw new InvalidProcedureCallOrArgumentException($"'Folder.{(move ? "MoveHere" : "CopyHere")}' (a folder cannot be copied or moved into itself)");
                    if (string.Equals(ScriptonShellApplication.FolderPath(Path.GetDirectoryName(full) ?? full), FolderPath, StringComparison.OrdinalIgnoreCase))
                        continue; // it is in the folder already
                    if (move)
                    {
                        if (fileSystem.DirectoryExists(target))
                            fileSystem.DeleteDirectory(target, recursive: true);
                        fileSystem.MoveDirectory(full, target);
                    }
                    else
                    {
                        fileSystem.CopyDirectory(full, target, overwrite: true);
                    }
                }
                else if (fileSystem.FileExists(source))
                {
                    if (string.Equals(Path.GetFullPath(source), Path.GetFullPath(target), StringComparison.OrdinalIgnoreCase))
                        continue; // it is in the folder already
                    if (move)
                    {
                        if (fileSystem.FileExists(target))
                            fileSystem.DeleteFile(target);
                        fileSystem.MoveFile(source, target);
                    }
                    else
                    {
                        fileSystem.CopyFile(source, target, overwrite: true);
                    }
                }
                else
                {
                    throw ScriptonFileSystemObject.FileNotFound(source);
                }
            }
        }

        // the paths of the argument of CopyHere / MoveHere
        private IEnumerable<string> SourcesOf(object? item)
        {
            if (item is ScriptonShellFolderItem folderItem)
                return new[] { folderItem.Path };
            if (item is ScriptonShellFolderItems folderItems)
                return folderItems.Select(i => i.Path).ToList();
            if (item is ScriptonShellFolder folder)
                return new[] { folder.FolderPath };
            string path = Convert.ToString(item, CultureInfo.InvariantCulture) ?? "";
            string name = Path.GetFileName(path);
            if (name.IndexOfAny(Wildcards) < 0)
                return new[] { path };
            string directory = Path.GetDirectoryName(path) ?? "";
            Regex pattern = new Regex("^" + Regex.Escape(name).Replace(@"\*", ".*").Replace(@"\?", ".") + "$", RegexOptions.IgnoreCase | RegexOptions.CultureInvariant);
            List<string> matches = _shell.FileSystem.GetFiles(directory).Where(f => pattern.IsMatch(f.Name)).Select(f => f.Path)
                .Concat(_shell.FileSystem.GetDirectories(directory).Where(d => pattern.IsMatch(d.Name)).Select(d => d.Path))
                .ToList();
            return (matches.Count == 0) ? throw ScriptonFileSystemObject.FileNotFound(path) : matches;
        }
    }

    /// <summary>
    /// Shell.Application's FolderItems (Folder.Items): TypeName "FolderItems3"; Item() is the folder itself, Item(index) / Item(name) Nothing for
    /// an item that does not exist, as Windows; For Each lists the items
    /// </summary>
    [SourceClassName("FolderItems3")]
    [ComVisible(true)]
    [ClassInterface(ClassInterfaceType.AutoDispatch)]
    internal sealed class ScriptonShellFolderItems : IEnumerable<ScriptonShellFolderItem>
    {
        private readonly ScriptonShellApplication _shell;
        private readonly ScriptonShellFolder _folder;
        private readonly List<ScriptonShellFolderItem> _items;

        public ScriptonShellFolderItems(ScriptonShellApplication shell, ScriptonShellFolder folder, List<ScriptonShellFolderItem> items)
        {
            _shell = shell ?? throw new ArgumentNullException(nameof(shell));
            _folder = folder ?? throw new ArgumentNullException(nameof(folder));
            _items = items ?? throw new ArgumentNullException(nameof(items));
        }

        [DispId(0x60020000)]
        public int Count => _items.Count;

        [DispId(0x60020001)]
        public object Application => _shell;

        [DispId(0x60020003)]
        [return: MarshalAs(UnmanagedType.IDispatch)]
        public object? Item([In, Optional] object? index)
        {
            object? key = ScriptonShellApplication.Unwrap(index);
            if (ScriptonShellApplication.IsMissing(key))
                return _folder.Self;
            if (key is string name)
                return _items.FirstOrDefault(i => string.Equals(i.Name, name, StringComparison.OrdinalIgnoreCase) || string.Equals(Path.GetFileName(i.Path), name, StringComparison.OrdinalIgnoreCase));
            if (!(key is IConvertible convertible) || (key is DBNull))
                return null;
            int position = convertible.ToInt32(CultureInfo.InvariantCulture);
            return ((position >= 0) && (position < _items.Count)) ? _items[position] : null;
        }

        public IEnumerator<ScriptonShellFolderItem> GetEnumerator() => _items.GetEnumerator();

        IEnumerator IEnumerable.GetEnumerator() => GetEnumerator();
    }

    /// <summary>
    /// Shell.Application's FolderItem of a folder or file of the file system: TypeName "FolderItem2"; the default member is Name (as Explorer
    /// shows it: a shortcut without .lnk / .url); setting Name renames, setting ModifyDate changes the time of the last change. Verbs, InvokeVerb
    /// and GetLink go to the shell of the host (IHostShellHostService).
    /// </summary>
    [SourceClassName("FolderItem2")]
    [ComVisible(true)]
    [ClassInterface(ClassInterfaceType.AutoDispatch)]
    [System.Reflection.DefaultMember("Name")]
    internal sealed class ScriptonShellFolderItem
    {
        private readonly ScriptonShellApplication _shell;

        public ScriptonShellFolderItem(ScriptonShellApplication shell, string path, bool isFolder)
        {
            _shell = shell ?? throw new ArgumentNullException(nameof(shell));
            Path = path ?? throw new ArgumentNullException(nameof(path));
            IsFolder = isFolder;
        }

        [DispId(0x60020000)]
        public object Application => _shell;

        /// <summary>
        /// The Folder that contains the item (Nothing for the root of a drive)
        /// </summary>
        [DispId(0x60020001)]
        public object? Parent
        {
            [return: MarshalAs(UnmanagedType.IDispatch)]
            get
            {
                string? parent = System.IO.Path.GetDirectoryName(Path);
                return string.IsNullOrEmpty(parent) ? null : new ScriptonShellFolder(_shell, parent!);
            }
        }

        [DispId(0)]
        [IsDefault]
        public string Name
        {
            get => DisplayName(_shell, Path, IsFolder);
            set
            {
                string name = value ?? "";
                string extension = IsFolder ? "" : System.IO.Path.GetExtension(Path);
                if ((extension.Length != 0) && !Name.EndsWith(extension, StringComparison.OrdinalIgnoreCase))
                    name += extension; // the file keeps its extension that Name does not show (a shortcut; Explorer hides the extensions): "E.txt" is "E.txt.txt", as Windows
                string target = System.IO.Path.Combine(System.IO.Path.GetDirectoryName(Path) ?? "", name);
                if (IsFolder)
                    _shell.FileSystem.MoveDirectory(Path, target);
                else
                    _shell.FileSystem.MoveFile(Path, target);
                Path = target;
            }
        }

        [DispId(0x60020004)]
        public string Path { get; private set; }

        [DispId(0x60020005)]
        public object? GetLink => IsLink ? _shell.Shell.InvokeFolderItem(Path, nameof(GetLink), Array.Empty<object?>()) : throw ScriptonShellApplication.Unspecified();

        /// <summary>
        /// The Folder of a folder; a file is error 0x80004005, as Windows
        /// </summary>
        [DispId(0x60020006)]
        public ScriptonShellFolder GetFolder => IsFolder ? new ScriptonShellFolder(_shell, Path) : throw ScriptonShellApplication.Unspecified();

        [DispId(0x60020007)]
        public bool IsLink => !IsFolder && string.Equals(System.IO.Path.GetExtension(Path), ".lnk", StringComparison.OrdinalIgnoreCase);

        [DispId(0x60020008)]
        public bool IsFolder { get; }

        [DispId(0x60020009)]
        public bool IsFileSystem => Path.Length != 0; // an item of the file system: it has a path

        [DispId(0x6002000A)]
        public bool IsBrowsable => !IsFileSystem; // as Windows, an item of the file system is not browsable

        [DispId(0x6002000B)]
        public DateTime ModifyDate
        {
            get => IsFolder ? _shell.FileSystem.GetDirectoryInfo(Path).DateLastModified : _shell.FileSystem.GetFileInfo(Path).DateLastModified;
            set => _shell.FileSystem.SetLastWriteTime(Path, value);
        }

        /// <summary>
        /// The size of a file in bytes (a Long; 0 for a folder)
        /// </summary>
        [DispId(0x6002000D)]
        public int Size => IsFolder ? 0 : (int)Math.Min(int.MaxValue, _shell.FileSystem.GetFileInfo(Path).Size);

        [DispId(0x6002000E)]
        public string Type => _shell.FileSystem.GetTypeName(Path, IsFolder);

        [DispId(0x6002000F)]
        public object? Verbs() => _shell.Shell.InvokeFolderItem(Path, nameof(Verbs), Array.Empty<object?>());

        [DispId(0x60020010)]
        public void InvokeVerb([In, Optional] object? vVerb) =>
            _shell.Shell.InvokeFolderItem(Path, nameof(InvokeVerb), ScriptonShellApplication.IsMissing(vVerb) ? Array.Empty<object?>() : new[] { ScriptonShellApplication.Unwrap(vVerb) });

        /// <summary>
        /// The name as Explorer shows it: the shell of the host's (Windows: also without the extension if Explorer hides the extensions of known
        /// types); without one a shortcut without its extension, the root of a drive "Local Disk (C:)" (its volume label if it has one)
        /// </summary>
        internal static string DisplayName(ScriptonShellApplication shell, string path, bool isFolder)
        {
            string? shown = shell.TryGetShell()?.GetDisplayName(path);
            if (!string.IsNullOrEmpty(shown))
                return shown!;
            string root = System.IO.Path.GetPathRoot(path) ?? "";
            if (isFolder && (root.Length != 0) && string.Equals(root, path, StringComparison.OrdinalIgnoreCase))
            {
                string drive = root.TrimEnd(System.IO.Path.DirectorySeparatorChar, System.IO.Path.AltDirectorySeparatorChar);
                if (drive.Length == 0)
                    return root; // "/"
                string label = shell.FileSystem.GetDrive(drive)?.VolumeName ?? "";
                return ((label.Length == 0) ? "Local Disk" : label) + " (" + drive + ")";
            }
            string name = System.IO.Path.GetFileName(path);
            return (!isFolder && IsShortcut(path)) ? System.IO.Path.GetFileNameWithoutExtension(path) : name;
        }

        private static bool IsShortcut(string path)
        {
            string extension = System.IO.Path.GetExtension(path);
            return string.Equals(extension, ".lnk", StringComparison.OrdinalIgnoreCase) || string.Equals(extension, ".url", StringComparison.OrdinalIgnoreCase);
        }
    }
}
