# Shell.Application - coverage

**Microsoft documentation:** [Shell object](https://learn.microsoft.com/en-us/windows/win32/shell/shell) ([Folder](https://learn.microsoft.com/en-us/windows/win32/shell/folder), [FolderItem](https://learn.microsoft.com/en-us/windows/win32/shell/folderitem), [FolderItems](https://learn.microsoft.com/en-us/windows/win32/shell/folderitems))
**Implementation:** `src/Skrypton/RuntimeSupport/Components/ShellApplication/ScriptonShellApplication.cs`; ShellExecute through `src/Skrypton.Windows/WindowsHostProcessControlHostService.cs`
**Parity tests:** `ComParity_WScriptShellScriptletWmiAdodbTypeNames.vbs` (TypeName only) (expected output captured with cscript and the real COM component)

## Summary

| Members (MSDN) | Implemented | Partial | Not implemented | Not applicable | Coverage |
|---|---|---|---|---|---|
| 69 | 1 | 0 | 65 | 3 | 1.5% |

Coverage = (implemented + partial / 2) / (members - not applicable). Basis: all members of the MSDN pages of the Shell, Folder, FolderItem and FolderItems objects.

## Shell object

| Member | Kind | Status | Parity test | Notes |
|---|---|---|---|---|
| Application | Property | Not implemented | no | |
| Parent | Property | Not implemented | no | |
| AddToRecent | Method | Not implemented | no | |
| BrowseForFolder | Method | Not implemented | no | |
| CanStartStopService | Method | Not implemented | no | |
| CascadeWindows | Method | Not implemented | no | |
| ControlPanelItem | Method | Not implemented | no | |
| EjectPC | Method | Not implemented | no | |
| Explore | Method | Not implemented | no | |
| ExplorerPolicy | Method | Not implemented | no | |
| FileRun | Method | Not implemented | no | |
| FindComputer | Method | Not implemented | no | |
| FindFiles | Method | Not implemented | no | |
| FindPrinter | Method | Not implemented | no | |
| GetSetting | Method | Not implemented | no | |
| GetSystemInformation | Method | Not implemented | no | |
| Help | Method | Not implemented | no | |
| IsRestricted | Method | Not implemented | no | |
| IsServiceRunning | Method | Not implemented | no | |
| MinimizeAll | Method | Not implemented | no | |
| NameSpace | Method | Not implemented | no | So Folder, FolderItem and FolderItems cannot be reached. |
| Open | Method | Not implemented | no | |
| RefreshMenu | Method | Not implemented | no | |
| SearchCommand | Method | Not implemented | no | |
| ServiceStart | Method | Not implemented | no | |
| ServiceStop | Method | Not implemented | no | |
| SetTime | Method | Not implemented | no | |
| ShellExecute | Method | Implemented | no | File, vArgs, vDir, vOperation, vShow; fire and forget. Needs IHostProcessControlHostService, otherwise an error. |
| ShowBrowserBar | Method | Not implemented | no | |
| ShutdownWindows | Method | Not implemented | no | |
| Suspend | Method | Not implemented | no | |
| TileHorizontally | Method | Not implemented | no | |
| TileVertically | Method | Not implemented | no | |
| ToggleDesktop | Method | Not implemented | no | |
| TrayProperties | Method | Not implemented | no | |
| UndoMinimizeALL | Method | Not implemented | no | |
| Windows | Method | Not implemented | no | |
| WindowsSecurity | Method | Not implemented | no | |
| WindowSwitcher | Method | Not implemented | no | |

## Folder object

| Member | Kind | Status | Parity test | Notes |
|---|---|---|---|---|
| Application | Property | Not implemented | no | |
| Parent | Property | Not applicable | no | MSDN: "Not implemented" in Windows. |
| ParentFolder | Property | Not implemented | no | |
| Title | Property | Not implemented | no | |
| CopyHere | Method | Not implemented | no | |
| GetDetailsOf | Method | Not implemented | no | |
| Items | Method | Not implemented | no | |
| MoveHere | Method | Not implemented | no | |
| NewFolder | Method | Not implemented | no | |
| ParseName | Method | Not implemented | no | |

## FolderItem object

| Member | Kind | Status | Parity test | Notes |
|---|---|---|---|---|
| Application | Property | Not implemented | no | |
| GetFolder | Property | Not implemented | no | |
| GetLink | Property | Not implemented | no | |
| IsBrowsable | Property | Not implemented | no | |
| IsFileSystem | Property | Not implemented | no | |
| IsFolder | Property | Not implemented | no | |
| IsLink | Property | Not implemented | no | |
| ModifyDate | Property | Not implemented | no | |
| Name | Property | Not implemented | no | |
| Parent | Property | Not implemented | no | |
| Path | Property | Not implemented | no | |
| Size | Property | Not implemented | no | |
| Type | Property | Not implemented | no | |
| InvokeVerb | Method | Not implemented | no | |
| Verbs | Method | Not implemented | no | |

## FolderItems object

| Member | Kind | Status | Parity test | Notes |
|---|---|---|---|---|
| Application | Property | Not implemented | no | |
| Count | Property | Not implemented | no | |
| Parent | Property | Not applicable | no | MSDN: "Not implemented" in Windows. |
| Item | Method | Not implemented | no | |
| _NewEnum | Method | Not applicable | no | MSDN: "Not implemented" in Windows. |

## Known differences

- Only ShellExecute exists; every other member is error 438 (Object doesn't support this property or method).
- TypeName of the object is "IShellDispatch6" as with Windows.
