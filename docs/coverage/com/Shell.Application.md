# Shell.Application - coverage

**Microsoft documentation:** [Shell object](https://learn.microsoft.com/en-us/windows/win32/shell/shell) ([Folder](https://learn.microsoft.com/en-us/windows/win32/shell/folder), [FolderItem](https://learn.microsoft.com/en-us/windows/win32/shell/folderitem), [FolderItems](https://learn.microsoft.com/en-us/windows/win32/shell/folderitems))
**Implementation:** `src/Skrypton/RuntimeSupport/Components/ShellApplication/ScriptonShellApplication.cs` (Shell), `ScriptonShellFolder.cs` (Folder, FolderItems, FolderItem) over the host's IHostFileSystemHostService; the shell of the system through `IHostShellHostService` (`src/Skrypton.Windows/WindowsHostShellHostService.cs`: the shell's own Shell.Application, late bound); ShellExecute through `src/Skrypton.Windows/WindowsHostProcessControlHostService.cs`
**Parity tests:** `tests/Skrypton.Windows.Tests/ShellApplication.vbs` (CliParityTests.ShellApplicationAsWindows: run live with cscript and the command line tool on a folder of its own, Windows only - NameSpace, Folder, FolderItems, FolderItem, CopyHere / MoveHere / NewFolder / renaming, the virtual folders, Windows, Verbs, GetLink, IsRestricted, GetSystemInformation, IsServiceRunning, CanStartStopService, ExplorerPolicy, GetSetting); `ScriptonShellApplicationTests` (the file system part on every platform, without a shell of the host; ShellExecute); `ComParity_WScriptShellScriptletWmiAdodbTypeNames.vbs` (TypeName)

## Summary

| Members (MSDN) | Implemented | Partial | Not implemented | Not applicable | Coverage |
|---|---|---|---|---|---|
| 69 | 66 | 0 | 0 | 3 | 100% |

Coverage = (implemented + partial / 2) / (members - not applicable). Basis: all members of the MSDN pages of the Shell, Folder, FolderItem and FolderItems objects. Implemented = the member is present and its tested paths behave as Windows; the members that show UI or change the system (MinimizeAll, ShutdownWindows, ServiceStart, ...) are forwarded to the shell of the host and not run by the tests.

"Shell of the host" below: forwarded to the host's IHostShellHostService (Skrypton.Windows: the shell's own Shell.Application); without one an error.

## Shell object

| Member | Kind | Status | Parity test | Notes |
|---|---|---|---|---|
| Application | Property | Implemented | yes | The Shell object. |
| Parent | Property | Implemented | yes | The Shell object. |
| AddToRecent | Method | Implemented | no | Shell of the host; not run by the tests (it changes the system). A FolderItem argument is passed as its path. |
| BrowseForFolder | Method | Implemented | no | Shell of the host; not run by the tests (UI). The result is the Folder of the shell, not the built-in Folder. |
| CanStartStopService | Method | Implemented | yes | Shell of the host. |
| CascadeWindows | Method | Implemented | no | Shell of the host; not run by the tests (UI). |
| ControlPanelItem | Method | Implemented | no | Shell of the host; not run by the tests (UI). |
| EjectPC | Method | Implemented | no | Shell of the host; not run by the tests (changes the system). |
| Explore | Method | Implemented | no | Shell of the host; not run by the tests (UI). A Folder / FolderItem argument is passed as its path. |
| ExplorerPolicy | Method | Implemented | yes | Shell of the host. |
| FileRun | Method | Implemented | no | Shell of the host; not run by the tests (UI). |
| FindComputer | Method | Implemented | no | Shell of the host; not run by the tests (UI). |
| FindFiles | Method | Implemented | no | Shell of the host; not run by the tests (UI). |
| FindPrinter | Method | Implemented | no | Shell of the host; not run by the tests (UI). |
| GetSetting | Method | Implemented | yes | Shell of the host. A Boolean. |
| GetSystemInformation | Method | Implemented | yes | Shell of the host. |
| Help | Method | Implemented | no | Shell of the host; not run by the tests (UI). |
| IsRestricted | Method | Implemented | yes | Shell of the host. A Long. |
| IsServiceRunning | Method | Implemented | yes | Shell of the host. |
| MinimizeAll | Method | Implemented | no | Shell of the host; not run by the tests (UI). The error without a host is tested (ScriptonShellApplicationTests). |
| NameSpace | Method | Implemented | yes | A path: Folder3 of the folder (with its long path), Nothing if it does not exist, the path of a file is 0x80004005; a FolderItem of a folder; a ShellSpecialFolderConstants value: the special folders of the file system through the host's IHostFileSystemHostService (Environment.SpecialFolder), the virtual ones (17 "This PC", 10 the recycle bin, ...) and "::{CLSID}" / "shell:" paths from the shell of the host (Nothing without one). |
| Open | Method | Implemented | no | Shell of the host; not run by the tests (UI). |
| RefreshMenu | Method | Implemented | no | Shell of the host; not run by the tests (UI). |
| SearchCommand | Method | Implemented | no | Shell of the host; not run by the tests (UI). |
| ServiceStart | Method | Implemented | no | Shell of the host; not run by the tests (changes the system). |
| ServiceStop | Method | Implemented | no | Shell of the host; not run by the tests (changes the system). |
| SetTime | Method | Implemented | no | Shell of the host; not run by the tests (UI). |
| ShellExecute | Method | Implemented | no | File, vArgs, vDir, vOperation, vShow; fire and forget. Needs IHostProcessControlHostService, otherwise an error (ScriptonShellApplicationTests). |
| ShowBrowserBar | Method | Implemented | no | Shell of the host; not run by the tests (UI). |
| ShutdownWindows | Method | Implemented | no | Shell of the host; not run by the tests (UI). |
| Suspend | Method | Implemented | no | Shell of the host; not run by the tests (changes the system). |
| TileHorizontally | Method | Implemented | no | Shell of the host; not run by the tests (UI). |
| TileVertically | Method | Implemented | no | Shell of the host; not run by the tests (UI). |
| ToggleDesktop | Method | Implemented | no | Shell of the host; not run by the tests (UI). |
| TrayProperties | Method | Implemented | no | Shell of the host; not run by the tests (UI). |
| UndoMinimizeALL | Method | Implemented | no | Shell of the host; not run by the tests (UI). |
| Windows | Method | Implemented | yes | Shell of the host: the ShellWindows of the shell. |
| WindowsSecurity | Method | Implemented | no | Shell of the host; not run by the tests (UI). |
| WindowSwitcher | Method | Implemented | no | Shell of the host; not run by the tests (UI). |

## Folder object

| Member | Kind | Status | Parity test | Notes |
|---|---|---|---|---|
| Application | Property | Implemented | yes | The Shell object. |
| Parent | Property | Not applicable | no | MSDN: "Not implemented" in Windows. |
| ParentFolder | Property | Implemented | yes | The Folder of the containing folder; the root of a drive: "This PC" of the shell of the host (Nothing without one). |
| Title | Property | Implemented | yes | Default member. The name of the folder as the shell shows it (as FolderItem.Name); the root of a drive "Local Disk (C:)" (or its volume label). |
| CopyHere | Method | Implemented | yes | A path, a FolderItem or FolderItems (also wildcards in the name). No dialog: vOptions is ignored, an existing item is replaced ("Yes to All"), a folder is copied with its content. |
| GetDetailsOf | Method | Implemented | yes | Columns 0 Name, 1 Size ("5 bytes", "1.95 KB", "" for a folder), 2 Item type, 3 Date modified, 4 Date created; other columns "". The item Nothing / Empty: the names of the columns. |
| Items | Method | Implemented | yes | FolderItems3: the folders and files that are not hidden, sorted by name. |
| MoveHere | Method | Implemented | yes | As CopyHere. |
| NewFolder | Method | Implemented | yes | Nothing happens if the folder exists, as Windows. |
| ParseName | Method | Implemented | yes | Not case-sensitive, also a hidden item; Nothing if there is none. |

## FolderItem object

| Member | Kind | Status | Parity test | Notes |
|---|---|---|---|---|
| Application | Property | Implemented | yes | The Shell object. |
| GetFolder | Property | Implemented | yes | Folder3 of a folder; a file is 0x80004005, as Windows. |
| GetLink | Property | Implemented | yes | Shell of the host: the ShellLinkObject of a .lnk; another item is 0x80004005. |
| IsBrowsable | Property | Implemented | yes | False (an item of the file system). |
| IsFileSystem | Property | Implemented | yes | True. |
| IsFolder | Property | Implemented | yes | |
| IsLink | Property | Implemented | yes | A .lnk file. |
| ModifyDate | Property | Implemented | yes | Read and write (the time of the last change; IHostFileSystemHostService.SetLastWriteTime). |
| Name | Property | Implemented | yes | Default member. As the shell shows it (IHostShellHostService.GetDisplayName; Skrypton.Windows: SHGetFileInfoW, without the extension if Explorer hides the extensions of known types); without a shell of the host the file name, a shortcut (.lnk / .url) without its extension. Setting it renames the item and keeps an extension that Name does not show ("E.txt" is "E.txt.txt", as Windows). Tested with both settings of Explorer. |
| Parent | Property | Implemented | yes | The Folder that contains the item. |
| Path | Property | Implemented | yes | |
| Size | Property | Implemented | yes | A Long; 0 for a folder. |
| Type | Property | Implemented | yes | IHostFileSystemHostService.GetTypeName (Skrypton.Windows: the name of the shell, "Text Document", "Shortcut"). |
| InvokeVerb | Method | Implemented | no | Shell of the host; not run by the tests (it runs the verb). |
| Verbs | Method | Implemented | yes | Shell of the host: the FolderItemVerbs of the shell. |

## FolderItems object

| Member | Kind | Status | Parity test | Notes |
|---|---|---|---|---|
| Application | Property | Implemented | yes | The Shell object. |
| Count | Property | Implemented | yes | A Long. |
| Parent | Property | Not applicable | no | MSDN: "Not implemented" in Windows. |
| Item | Method | Implemented | yes | Item() is the FolderItem of the folder itself; Item(index) / Item(name); Nothing for an item that does not exist, as Windows. |
| _NewEnum | Method | Not applicable | no | MSDN: "Not implemented" in Windows (For Each works). |

## Known differences

- The members of the shell of the system (the desktop, the services, the virtual folders, Verbs / InvokeVerb / GetLink) need an IHostShellHostService (Skrypton.Windows registers one); without one they raise an error and NameSpace of a virtual folder is Nothing. Their results are the objects of the shell (ShellWindows, FolderItemVerbs, ShellLinkObject, the Folder of BrowseForFolder and of a virtual folder), not the built-in Folder.
- CopyHere / MoveHere show no dialog and no progress: vOptions is ignored, an existing item is replaced, an item that does not exist is error 53 (Windows shows a dialog), copying a folder into itself is error 5. Wildcards in the name are taken (Windows: a dialog).
- Items sorts by name without the numeric order of Explorer ("file10" before "file2"); hidden items are left out whatever the setting of Explorer is.
- GetDetailsOf knows the columns 0 - 4; the dates are the short date and time of the current culture (Windows adds left-to-right marks).
- FolderItem.ModifyDate reads the time of the file system each time (Windows keeps the value that the FolderItem was created with).
- Members of Folder2 / FolderItems3 / FolderItem2 beyond the MSDN pages: only Folder.Self.
- TypeName of the objects: "IShellDispatch6", "Folder3", "FolderItems3", "FolderItem2" as with Windows.
