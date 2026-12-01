# Scripting.FileSystemObject - coverage

**Microsoft documentation:** https://learn.microsoft.com/en-us/office/vba/language/reference/user-interface-help/filesystemobject-object (objects: [Drive](https://learn.microsoft.com/en-us/office/vba/language/reference/user-interface-help/drive-object), [Drives](https://learn.microsoft.com/en-us/office/vba/language/reference/user-interface-help/drives-collection), [File](https://learn.microsoft.com/en-us/office/vba/language/reference/user-interface-help/file-object), [Files](https://learn.microsoft.com/en-us/office/vba/language/reference/user-interface-help/files-collection), [Folder](https://learn.microsoft.com/en-us/office/vba/language/reference/user-interface-help/folder-object), [Folders](https://learn.microsoft.com/en-us/office/vba/language/reference/user-interface-help/folders-collection), [TextStream](https://learn.microsoft.com/en-us/office/vba/language/reference/user-interface-help/textstream-object))
**Implementation:** `src/Skrypton/RuntimeSupport/Components/FileSystemObject/ScriptonFileSystemObject.cs`, `ScriptonDrive.cs` (Drive, Drives), file system access through `IHostFileSystemHostService` (default: `src/Skrypton/RuntimeSupport/Components/FileSystem/DefaultHostFileSystemHostService.cs`, System.IO)
**Parity tests:** `ComParity_ScriptingFileSystemObject.vbs`, `ComParity_FileSystemObjectEncodings.vbs`, `ComParity_BooleanArguments.vbs`, `ComParity_ErrObject.vbs`, `ComParity_FileSystemObjectDeleteForce.vbs` (Windows only) (expected output captured with cscript and the real COM component); `tests/Skrypton.Windows.Tests/Drives.vbs` (Drives, GetDrive, the Drive object, File.Drive, Folder.Drive, GetDriveName: run live with cscript and the command line tool on the drives of the machine, Windows only); FSO is also used as a helper in other ComParity scripts

## Summary

| Members (MSDN) | Implemented | Partial | Not implemented | Not applicable | Coverage |
|---|---|---|---|---|---|
| 92 | 59 | 18 | 15 | 0 | 74% |

Coverage = (implemented + partial / 2) / (members - not applicable). Basis: all members that the MSDN pages list for the objects below. The FileSystemObject page also lists Move, OpenAsTextStream, WriteLine, Name, Path, Size and Type; these are members of File / Folder / TextStream and are counted there only. The Folder page lists Add; it is the Folders collection method and is counted there.

## FileSystemObject object

| Member | Kind | Status | Parity test | Notes |
|---|---|---|---|---|
| BuildPath | Method | Implemented | yes | Text only; keeps `\` or `/` style of the path. |
| CopyFile | Method | Partial | yes | No wildcards. Destination ending with a separator or an existing folder works. OverWriteFiles = False on an existing file raises a .NET IOException, not error 58. |
| CopyFolder | Method | Partial | no | No wildcards. Copies only the files directly in the folder, no subfolders. |
| CreateFolder | Method | Partial | no | An existing folder does not raise error 58 (Directory.CreateDirectory succeeds). |
| CreateTextFile | Method | Implemented | yes | Overwrite and Unicode arguments; Overwrite = False on an existing file raises error 58. |
| DeleteFile | Method | Partial | yes | No wildcards. A read-only file: 70 Permission denied without Force, deleted with Force. Missing file raises error 53. |
| DeleteFolder | Method | Partial | yes | No wildcards. The folder with all it has; a read-only file or folder in it: 70 Permission denied without Force (nothing deleted), deleted with Force. Missing folder raises error 76. |
| DriveExists | Method | Implemented | no | Uses System.IO DriveInfo. |
| FileExists | Method | Implemented | yes | |
| FolderExists | Method | Implemented | no | |
| GetAbsolutePathName | Method | Implemented | no | System.IO Path.GetFullPath; on Linux Windows-style paths are resolved as relative paths. |
| GetBaseName | Method | Implemented | yes | |
| GetDrive | Method | Implemented | yes | "C", "C:", "C:\" or a network share "\servershare"; another path is error 5, a missing drive error 68 (Device unavailable). |
| GetDriveName | Method | Partial | yes | Only `X:` paths; UNC paths (`\\server\share`) return "". |
| GetExtensionName | Method | Implemented | yes | |
| GetFile | Method | Implemented | yes | Missing file raises error 53. |
| GetFileName | Method | Implemented | yes | `\` and `/` are separators on every platform. |
| GetFolder | Method | Implemented | yes | Missing folder raises error 76. |
| GetParentFolderName | Method | Implemented | yes | |
| GetSpecialFolder | Method | Partial | yes | Only TemporaryFolder (2). WindowsFolder (0) and SystemFolder (1) throw NotSupportedException. |
| GetTempName | Method | Implemented | yes | `radXXXXX.tmp`. |
| MoveFile | Method | Partial | no | No wildcards. Destination folder handling as CopyFile. |
| MoveFolder | Method | Partial | no | No wildcards. |
| OpenTextFile | Method | Implemented | yes | IOMode 1/2/8, Create, Format (TristateFalse/True/UseDefault, ANSI and UTF-16 LE). Missing file without Create raises error 53. |
| Drives | Property | Implemented | yes | The Drives collection of the host's IHostFileSystemHostService.GetDrives. |

## Drive object

Through IHostFileSystemHostService (GetDrives / GetDrive; the default host service: System.IO.DriveInfo).

| Member | Kind | Status | Parity test | Notes |
|---|---|---|---|---|
| AvailableSpace | Property | Implemented | yes | |
| DriveLetter | Property | Implemented | yes | |
| DriveType | Property | Implemented | yes | 0 unknown, 1 removable, 2 fixed, 3 network, 4 CD-ROM, 5 RAM disk. |
| FileSystem | Property | Implemented | yes | |
| FreeSpace | Property | Implemented | yes | |
| IsReady | Property | Implemented | yes | |
| Path | Property | Implemented | yes | |
| RootFolder | Property | Implemented | yes | |
| SerialNumber | Property | Partial | yes | A Long; 0 with the default host service (.NET has no volume serial number). |
| ShareName | Property | Partial | yes | The share of a UNC drive; "" for a mapped drive letter with the default host service. |
| TotalSize | Property | Implemented | yes | Doubles (also FreeSpace, AvailableSpace); a drive that is not ready: 71 Disk not ready. |
| VolumeName | Property | Partial | yes | Read only (scrrun can also set it). |

## Drives collection

| Member | Kind | Status | Parity test | Notes |
|---|---|---|---|---|
| Count | Property | Implemented | yes | |
| Item | Property | Implemented | yes | Default member; "C", "c:", "C:\"; a number is error 5, a missing drive 68. |

## File object

| Member | Kind | Status | Parity test | Notes |
|---|---|---|---|---|
| Copy | Method | Partial | no | Overwrite argument is required (scrrun: optional, default True). Destination folder ending with a separator is not handled. |
| Delete | Method | Implemented | yes | A read-only file: 70 Permission denied without Force, deleted with Force. |
| Move | Method | Partial | no | Destination folder ending with a separator is not handled. |
| OpenAsTextStream | Method | Implemented | yes | IOMode and Tristate as OpenTextFile. |
| Attributes | Property | Implemented | yes | ReadOnly, Hidden, System, Archive can be set; Directory, Alias, Compressed are read (.NET Normal is 0). |
| DateCreated | Property | Implemented | no | From the host service file info. |
| DateLastAccessed | Property | Implemented | no | |
| DateLastModified | Property | Implemented | no | |
| Drive | Property | Implemented | yes | |
| Name | Property | Partial | yes | Read only; setting Name (rename) is missing. |
| ParentFolder | Property | Partial | no | Returns the folder path as a String, not a Folder object. |
| Path | Property | Implemented | no | Default member. |
| ShortName | Property | Not implemented | no | |
| ShortPath | Property | Not implemented | no | |
| Size | Property | Implemented | yes | Long, Double for 2 GB and more. |
| Type | Property | Not implemented | no | |

## Files collection

| Member | Kind | Status | Parity test | Notes |
|---|---|---|---|---|
| Count | Property | Implemented | yes | |
| Item | Property | Implemented | no | Default member; by name or full path, case-insensitive. Missing raises error 53. |

## Folder object

| Member | Kind | Status | Parity test | Notes |
|---|---|---|---|---|
| Copy | Method | Partial | no | Overwrite argument is required. Copies only the files directly in the folder, no subfolders. |
| CreateTextFile | Method | Not implemented | no | |
| Delete | Method | Implemented | yes | Force is optional; the folder with all it has; read-only content: 70 without Force, deleted with Force. |
| Move | Method | Implemented | no | |
| Attributes | Property | Implemented | yes | As File.Attributes (Directory 16). |
| DateCreated | Property | Not implemented | no | |
| DateLastAccessed | Property | Not implemented | no | |
| DateLastModified | Property | Not implemented | no | |
| Drive | Property | Implemented | yes | |
| Files | Property | Implemented | yes | Files collection (Count, Item, For Each). |
| IsRootFolder | Property | Implemented | yes | |
| Name | Property | Partial | no | Read only; setting Name (rename) is missing. |
| ParentFolder | Property | Not implemented | no | |
| Path | Property | Implemented | yes | Default member (used through `fso.GetSpecialFolder(2)` as a string). |
| ShortName | Property | Not implemented | no | |
| ShortPath | Property | Not implemented | no | |
| Size | Property | Not implemented | no | Commented out in the code. |
| SubFolders | Property | Implemented | yes | Folders collection (Count, Item, For Each). |
| Type | Property | Not implemented | no | |

## Folders collection

| Member | Kind | Status | Parity test | Notes |
|---|---|---|---|---|
| Add | Method | Not implemented | no | |
| Count | Property | Implemented | yes | |
| Item | Property | Implemented | no | Default member; by name or full path, case-insensitive. Missing raises error 76. |

## TextStream object

| Member | Kind | Status | Parity test | Notes |
|---|---|---|---|---|
| Close | Method | Implemented | yes | |
| Read | Method | Implemented | no | |
| ReadAll | Method | Implemented | yes | |
| ReadLine | Method | Implemented | yes | |
| Skip | Method | Implemented | no | |
| SkipLine | Method | Implemented | no | |
| Write | Method | Implemented | yes | |
| WriteBlankLines | Method | Implemented | no | |
| WriteLine | Method | Implemented | yes | |
| AtEndOfLine | Property | Implemented | no | |
| AtEndOfStream | Property | Implemented | yes | |
| Column | Property | Not implemented | no | |
| Line | Property | Not implemented | no | |

## Known differences

- Reading past the end (ReadLine, Read, ReadAll at end of stream) does not raise error 62 (Input past end of file); .NET returns null / "".
- Reading from a stream opened for writing, or writing to a stream opened for reading, throws a .NET InvalidOperationException instead of error 54 (Bad file mode).
- An invalid IOMode throws a .NET ArgumentException instead of error 5.
- UTF-16 reading of invalid code units: .NET produces U+FFFD, scrrun keeps the code units (issue #163).
- No wildcard support in CopyFile, CopyFolder, DeleteFile, DeleteFolder, MoveFile, MoveFolder.
- All access goes through the host's IHostFileSystemHostService; a host can restrict or redirect it.
- Read-only (Force of DeleteFile / DeleteFolder / Delete, Attributes ReadOnly): on Linux and macOS .NET maps ReadOnly to the write permission of the file; a user that may write anyway (root) never sees a read-only file, so Force makes no difference there. ComParity_FileSystemObjectDeleteForce runs on Windows only.
- Drives: the default host service lists System.IO.DriveInfo (on Linux and macOS the mount points, eg. "/"); .NET has no volume serial number (SerialNumber 0) and no share of a mapped drive letter (ShareName ""); a network share ("\\server\share") is a drive while it can be reached, without sizes.
- scrrun's Drives.Item raises 5 for a key passed by reference (eg. the variable of a For Each over an array of letters) and only takes a literal or a value; Skrypton takes both.
