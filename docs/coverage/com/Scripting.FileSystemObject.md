# Scripting.FileSystemObject - coverage

**Microsoft documentation:** https://learn.microsoft.com/en-us/office/vba/language/reference/user-interface-help/filesystemobject-object (objects: [Drive](https://learn.microsoft.com/en-us/office/vba/language/reference/user-interface-help/drive-object), [Drives](https://learn.microsoft.com/en-us/office/vba/language/reference/user-interface-help/drives-collection), [File](https://learn.microsoft.com/en-us/office/vba/language/reference/user-interface-help/file-object), [Files](https://learn.microsoft.com/en-us/office/vba/language/reference/user-interface-help/files-collection), [Folder](https://learn.microsoft.com/en-us/office/vba/language/reference/user-interface-help/folder-object), [Folders](https://learn.microsoft.com/en-us/office/vba/language/reference/user-interface-help/folders-collection), [TextStream](https://learn.microsoft.com/en-us/office/vba/language/reference/user-interface-help/textstream-object))
**Implementation:** `src/Skrypton/RuntimeSupport/Components/FileSystemObject/ScriptonFileSystemObject.cs`, `ScriptonDrive.cs` (Drive, Drives), file system access through `IHostFileSystemHostService` (default: `src/Skrypton/RuntimeSupport/Components/FileSystem/DefaultHostFileSystemHostService.cs`, System.IO); Skrypton.Windows: `src/Skrypton.Windows/WindowsHostFileSystemHostService.cs` (serial number, share, short names, type names)
**Parity tests:** `ComParity_ScriptingFileSystemObject.vbs`, `ComParity_FileSystemObjectEncodings.vbs`, `ComParity_BooleanArguments.vbs`, `ComParity_ErrObject.vbs`, `ComParity_FileSystemObjectDeleteForce.vbs` (Windows only), `ComParity_FileSystemObjectOperations.vbs` (wildcards, CopyFolder, File / Folder members, TextStream Line / Column) (expected output captured with cscript and the real COM component); `tests/Skrypton.Windows.Tests/Drives.vbs` (Drives, GetDrive, the Drive object, File.Drive, Folder.Drive, GetDriveName) and `FileSystemObject.vbs` (also File.Type / Folder.Type, GetSpecialFolder 0 / 1): run live with cscript and the command line tool on the drives of the machine, Windows only); FSO is also used as a helper in other ComParity scripts

## Summary

| Members (MSDN) | Implemented | Partial | Not implemented | Not applicable | Coverage |
|---|---|---|---|---|---|
| 92 | 92 | 0 | 0 | 0 | 100% |

Coverage = (implemented + partial / 2) / (members - not applicable). Basis: all members that the MSDN pages list for the objects below. The FileSystemObject page also lists Move, OpenAsTextStream, WriteLine, Name, Path, Size and Type; these are members of File / Folder / TextStream and are counted there only. The Folder page lists Add; it is the Folders collection method and is counted there.

## FileSystemObject object

| Member | Kind | Status | Parity test | Notes |
|---|---|---|---|---|
| BuildPath | Method | Implemented | yes | Text only; keeps `\` or `/` style of the path. |
| CopyFile | Method | Implemented | yes | Wildcards (* and ?) in the last part of the source: into the destination folder; no match is error 53. Destination ending with a separator or an existing folder: into it. OverWriteFiles = False on an existing file raises 58. |
| CopyFolder | Method | Implemented | yes | With its files and subfolders; wildcards; destination ending with a separator: into it; OverWriteFiles = False on an existing file raises 58. |
| CreateFolder | Method | Implemented | yes | An existing file or folder raises 58 (File already exists), a missing parent 76 (Path not found). |
| CreateTextFile | Method | Implemented | yes | Overwrite and Unicode arguments; Overwrite = False on an existing file raises error 58. |
| DeleteFile | Method | Implemented | yes | Wildcards; no match is error 53. A read-only file: 70 Permission denied without Force, deleted with Force. |
| DeleteFolder | Method | Implemented | yes | Wildcards; no match is error 76. The folder with all it has; a read-only file or folder in it: 70 Permission denied without Force (nothing deleted), deleted with Force. |
| DriveExists | Method | Implemented | no | Uses System.IO DriveInfo. |
| FileExists | Method | Implemented | yes | |
| FolderExists | Method | Implemented | no | |
| GetAbsolutePathName | Method | Implemented | no | System.IO Path.GetFullPath; on Linux Windows-style paths are resolved as relative paths. |
| GetBaseName | Method | Implemented | yes | |
| GetDrive | Method | Implemented | yes | "C", "C:", "C:\" or a network share "\servershare"; another path is error 5, a missing drive error 68 (Device unavailable). |
| GetDriveName | Method | Implemented | yes | `X:` and UNC paths (`\\server\share`, also with `/`). |
| GetExtensionName | Method | Implemented | yes | |
| GetFile | Method | Implemented | yes | Missing file raises error 53. |
| GetFileName | Method | Implemented | yes | `\` and `/` are separators on every platform. |
| GetFolder | Method | Implemented | yes | Missing folder raises error 76. |
| GetParentFolderName | Method | Implemented | yes | |
| GetSpecialFolder | Method | Implemented | yes | WindowsFolder (0), SystemFolder (1), TemporaryFolder (2: on Windows without a separator at the end, as scrrun - on other systems "/tmp/", so that scripts that append "\" stay in it; .NET gives its long path where scrrun keeps the short names of TEMP); other values raise 5. |
| GetTempName | Method | Implemented | yes | `radXXXXX.tmp`. |
| MoveFile | Method | Implemented | yes | Wildcards; destination folder handling as CopyFile; an existing destination raises 58. |
| MoveFolder | Method | Implemented | yes | Wildcards; destination ending with a separator: into it; an existing destination raises 58. |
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
| SerialNumber | Property | Implemented | yes | A Long; Skrypton.Windows (WindowsHostFileSystemHostService): the serial number of the volume; the default host service: 0 (.NET has none). |
| ShareName | Property | Implemented | yes | The share of a UNC drive; Skrypton.Windows also the share of a mapped drive letter ("" with the default host service). |
| TotalSize | Property | Implemented | yes | Doubles (also FreeSpace, AvailableSpace); a drive that is not ready: 71 Disk not ready. |
| VolumeName | Property | Implemented | yes | Read and write; setting it without the right is 70 Permission denied (as scrrun). |

## Drives collection

| Member | Kind | Status | Parity test | Notes |
|---|---|---|---|---|
| Count | Property | Implemented | yes | |
| Item | Property | Implemented | yes | Default member; "C", "c:", "C:\"; a number is error 5, a missing drive 68. |

## File object

| Member | Kind | Status | Parity test | Notes |
|---|---|---|---|---|
| Copy | Method | Implemented | yes | As CopyFile; OverWriteFiles is optional (True). |
| Delete | Method | Implemented | yes | A read-only file: 70 Permission denied without Force, deleted with Force. |
| Move | Method | Implemented | yes | As MoveFile (into a destination that ends with a separator); the File has the new path then. |
| OpenAsTextStream | Method | Implemented | yes | IOMode and Tristate as OpenTextFile. |
| Attributes | Property | Implemented | yes | ReadOnly, Hidden, System, Archive can be set; Directory, Alias, Compressed are read (.NET Normal is 0). |
| DateCreated | Property | Implemented | no | From the host service file info. |
| DateLastAccessed | Property | Implemented | no | |
| DateLastModified | Property | Implemented | no | |
| Drive | Property | Implemented | yes | |
| Name | Property | Implemented | yes | Setting it renames the file; an existing name raises 58. |
| ParentFolder | Property | Implemented | yes | A Folder object (its default member is the path). |
| Path | Property | Implemented | no | Default member. |
| ShortName | Property | Implemented | yes | Through IHostFileSystemHostService.GetShortPath (Skrypton.Windows: GetShortPathNameW; the default host service: the name itself). |
| ShortPath | Property | Implemented | yes | As ShortName. |
| Size | Property | Implemented | yes | Long, Double for 2 GB and more. |
| Type | Property | Implemented | yes | Through IHostFileSystemHostService.GetTypeName (Skrypton.Windows: the shell's type name, eg. "Text Document"; the default host service: "TXT File"). |

## Files collection

| Member | Kind | Status | Parity test | Notes |
|---|---|---|---|---|
| Count | Property | Implemented | yes | |
| Item | Property | Implemented | no | Default member; by name or full path, case-insensitive. Missing raises error 53. |

## Folder object

| Member | Kind | Status | Parity test | Notes |
|---|---|---|---|---|
| Copy | Method | Implemented | yes | As CopyFolder; OverWriteFiles is optional (True). |
| CreateTextFile | Method | Implemented | yes | A text file in the folder, as FileSystemObject.CreateTextFile (Overwrite False on an existing file: 58). |
| Delete | Method | Implemented | yes | Force is optional; the folder with all it has; read-only content: 70 without Force, deleted with Force. |
| Move | Method | Implemented | yes | Into a destination that ends with a separator; an existing destination raises 58; the Folder has the new path then. |
| Attributes | Property | Implemented | yes | As File.Attributes (Directory 16). |
| DateCreated | Property | Implemented | yes | From the host service folder info. |
| DateLastAccessed | Property | Implemented | yes | |
| DateLastModified | Property | Implemented | yes | |
| Drive | Property | Implemented | yes | |
| Files | Property | Implemented | yes | Files collection (Count, Item, For Each). |
| IsRootFolder | Property | Implemented | yes | |
| Name | Property | Implemented | yes | Setting it renames the folder; an existing name raises 58. |
| ParentFolder | Property | Implemented | yes | A Folder object; Nothing for a root folder. |
| Path | Property | Implemented | yes | Default member (used through `fso.GetSpecialFolder(2)` as a string). |
| ShortName | Property | Implemented | yes | As File.ShortName. |
| ShortPath | Property | Implemented | yes | As File.ShortPath. |
| Size | Property | Implemented | yes | The files of the folder and its subfolders - a Long, a Double for 2 GB and more. |
| SubFolders | Property | Implemented | yes | Folders collection (Count, Item, For Each). |
| Type | Property | Implemented | yes | As File.Type ("File folder"). |

## Folders collection

| Member | Kind | Status | Parity test | Notes |
|---|---|---|---|---|
| Add | Method | Implemented | yes | Creates the folder and returns it; an existing one raises 58. |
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
| Write | Method | Implemented | yes | The text of the value as VBScript has it (a Date in the format of the locale, a number, a Boolean), Null is error 13 (fixed: a Date had the .NET text - #374, ComParity_TextStreamWriteValues). |
| WriteBlankLines | Method | Implemented | no | |
| WriteLine | Method | Implemented | yes | Without the argument: a line end (fixed: it was error 5 - #374, [WriteLine](https://learn.microsoft.com/en-us/previous-versions/t5399c99(v=vs.85))). |
| AtEndOfLine | Property | Implemented | no | |
| AtEndOfStream | Property | Implemented | yes | |
| Column | Property | Implemented | yes | Reading and writing, as scrrun (a line feed begins the next line). |
| Line | Property | Implemented | yes | |

## Known differences

- Reading past the end (ReadLine, Read, ReadAll at end of stream) does not raise error 62 (Input past end of file); .NET returns null / "".
- Reading from a stream opened for writing, or writing to a stream opened for reading, throws a .NET InvalidOperationException instead of error 54 (Bad file mode).
- An invalid IOMode throws a .NET ArgumentException instead of error 5.
- UTF-16 reading of invalid code units: .NET produces U+FFFD, scrrun keeps the code units (issue #163).
- Wildcards (* and ?) as in scrrun only in the last part of the source path.
- All access goes through the host's IHostFileSystemHostService; a host can restrict or redirect it.
- Read-only (Force of DeleteFile / DeleteFolder / Delete, Attributes ReadOnly): on Linux and macOS .NET maps ReadOnly to the write permission of the file; a user that may write anyway (root) never sees a read-only file, so Force makes no difference there. ComParity_FileSystemObjectDeleteForce runs on Windows only.
- Drives: the default host service lists System.IO.DriveInfo (on Linux and macOS the mount points, eg. "/"); .NET has no volume serial number (SerialNumber 0) and no share of a mapped drive letter (ShareName ""); a network share ("\\server\share") is a drive while it can be reached, without sizes.
- scrrun's Drives.Item raises 5 for a key passed by reference (eg. the variable of a For Each over an array of letters) and only takes a literal or a value; Skrypton takes both.
- A TextStream that a script does not close keeps its file open until .NET finalizes it (scrrun: until the last reference goes). Its text is written at once (as scrrun); a move, rename or delete that fails because of such a file is tried again after the streams that are no longer referenced are finalized.
- The default host service has no short (8.3) names (ShortName / ShortPath are the long ones) and no shell type names ("TXT File"); Skrypton.Windows (WindowsHostFileSystemHostService) has both.
