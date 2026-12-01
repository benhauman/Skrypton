# WScript.Shell - coverage

**Microsoft documentation:** [WshShell Object](https://learn.microsoft.com/en-us/previous-versions/windows/internet-explorer/ie-developer/windows-scripting/aew9yb99(v=vs.84)) ([Windows Script Host Object Model](https://learn.microsoft.com/en-us/previous-versions/windows/internet-explorer/ie-developer/windows-scripting/a74hyyw0(v=vs.84)))
**Implementation:** `src/Skrypton/RuntimeSupport/Components/WScriptShell` (`ScriptonWScriptShell.cs`, `ScriptonWshEnvironment.cs`, `ScriptonWshShortcut.cs`, host service interfaces); Windows host services `src/Skrypton.Windows/WindowsHostProcessControlHostService.cs`, `WindowsHostEnvironmentVariablesHostService.cs`, `WindowsHostRegistryHostService.cs`, `WindowsHostEventLogHostService.cs`, `WindowsHostShortcutHostService.cs`
**Parity tests:** `ComParity_WScriptShellScriptletWmiAdodbTypeNames.vbs` (TypeName, ExpandEnvironmentStrings); `tests/Skrypton.Windows.Tests/CreateShortcut.vbs` (CreateShortcut, WshShortcut, WshURLShortcut: run live with cscript and the command line tool, Windows only); `ComParity_ExcelApplication.vbs` and `ComParity_WordApplication.vbs` use ExpandEnvironmentStrings (expected output captured with cscript and the real COM component)

## Summary

| Members (MSDN) | Implemented | Partial | Not implemented | Not applicable | Coverage |
|---|---|---|---|---|---|
| 41 | 27 | 4 | 10 | 0 | 70.7% |

Coverage = (implemented + partial / 2) / (members - not applicable). Basis: all members of the MSDN pages of WshShell, [WshEnvironment](https://learn.microsoft.com/en-us/previous-versions/windows/internet-explorer/ie-developer/windows-scripting/6s7w15a0(v=vs.84)), [WshScriptExec](https://learn.microsoft.com/en-us/previous-versions/windows/internet-explorer/ie-developer/windows-scripting/2f38xsxe(v=vs.84)), [WshShortcut](https://learn.microsoft.com/en-us/previous-versions/windows/internet-explorer/ie-developer/windows-scripting/xk6kst2k(v=vs.84)), [WshUrlShortcut](https://learn.microsoft.com/en-us/previous-versions/windows/internet-explorer/ie-developer/windows-scripting/265a4017(v=vs.84)) and [WshSpecialFolders](https://learn.microsoft.com/en-us/previous-versions/windows/internet-explorer/ie-developer/windows-scripting/9x9e7edx(v=vs.84)).

## WshShell object

| Member | Kind | Status | Parity test | Notes |
|---|---|---|---|---|
| CurrentDirectory | Property | Not implemented | no | |
| Environment | Property | Implemented | no | PROCESS, SYSTEM (default), USER, VOLATILE (issue #107); through IHostEnvironmentVariablesHostService, otherwise the process environment. |
| SpecialFolders | Property | Not implemented | no | |
| AppActivate | Method | Partial | no | Only a process id; activating by window title raises NotSupportedException. Wait is ignored. |
| CreateShortcut | Method | Implemented | yes | A WshShortcut for ".lnk", a WshURLShortcut for ".url" (not case-sensitive; other names 0x80020009 "The shortcut pathname must end with .lnk or .url."). Needs IHostShortcutHostService (Skrypton.Windows: the shell's ShellLink and InternetShortcut, as WSH). |
| Exec | Method | Partial | no | Runs the command to the end before it returns (Status is always 1); no StdIn. Needs IHostProcessControlHostService. |
| ExpandEnvironmentStrings | Method | Implemented | yes | Unknown variables stay as `%NAME%`. |
| LogEvent | Method | Implemented | no | Types 0, 1, 2, 4, 8, 16, other types error 5 (issues #116, #139); Windows Application log, source WSH. |
| Popup | Method | Not implemented | no | |
| RegDelete | Method | Not implemented | no | |
| RegRead | Method | Implemented | no | REG_SZ, REG_EXPAND_SZ, REG_DWORD, REG_MULTI_SZ, REG_BINARY as WSH; REG_QWORD is a Type mismatch; WSH errors for bad roots and missing keys (issue #122). Needs IHostRegistryHostService. |
| RegWrite | Method | Not implemented | no | |
| Run | Method | Implemented | no | WindowStyle and WaitOnReturn; start errors as HRESULT_FROM_WIN32 (issue #165). Needs IHostProcessControlHostService. |
| SendKeys | Method | Not implemented | no | |

## WshEnvironment object

| Member | Kind | Status | Parity test | Notes |
|---|---|---|---|---|
| Item | Property | Implemented | no | Default member, read and write; "" for a missing variable. |
| Length | Property | Implemented | no | |
| Count | Method | Implemented | no | |
| Remove | Method | Implemented | no | No error if the variable does not exist. For Each lists "NAME=value". |

## WshScriptExec object

| Member | Kind | Status | Parity test | Notes |
|---|---|---|---|---|
| ExitCode | Property | Implemented | no | |
| ProcessID | Property | Implemented | no | |
| Status | Property | Partial | no | Always 1 (WshFinished): Exec waits for the process. |
| StdErr | Property | Implemented | no | Read-only TextStream over the captured output (AtEndOfStream, Read, ReadLine, ReadAll). |
| StdIn | Property | Not implemented | no | |
| StdOut | Property | Implemented | no | As StdErr. |
| Terminate | Method | Partial | no | No-op: the process has already finished. |

## WshShortcut object

| Member | Kind | Status | Parity test | Notes |
|---|---|---|---|---|
| Arguments | Property | Implemented | yes | |
| Description | Property | Implemented | yes | |
| FullName | Property | Implemented | yes | |
| Hotkey | Property | Implemented | yes | The key names of WSH ("Alt+Ctrl+N"; modifiers Alt, Ctrl, Shift, Ext; VK names such as Back, Return, Prior, NUMPAD5, F1 - F24; other names error 5). |
| IconLocation | Property | Implemented | yes | "path,index" ("" is error 5). |
| RelativePath | Property | Implemented | yes | Can only be set (reading it is 438, as WSH). |
| TargetPath | Property | Implemented | yes | |
| WindowStyle | Property | Implemented | yes | |
| WorkingDirectory | Property | Implemented | yes | |
| Save | Method | Implemented | yes | |

## WshUrlShortcut object

| Member | Kind | Status | Parity test | Notes |
|---|---|---|---|---|
| FullName | Property | Implemented | yes | |
| TargetPath | Property | Implemented | yes | |
| Save | Method | Implemented | yes | |

## WshSpecialFolders object

| Member | Kind | Status | Parity test | Notes |
|---|---|---|---|---|
| Item | Property | Not implemented | no | No SpecialFolders property. |
| Length | Property | Not implemented | no | |
| Count | Method | Not implemented | no | |

## Known differences

- Run, Exec, AppActivate, RegRead and CreateShortcut raise an error if the host has not registered the needed host service (process control, registry, shortcuts); Skrypton.Windows registers them.
- Exec is synchronous: the script cannot poll `Status = 0` or write to StdIn while the program runs.
- TypeName of the object is "IWshShell3" as with Windows.
