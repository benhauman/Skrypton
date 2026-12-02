# WScript.Shell - coverage

**Microsoft documentation:** [WshShell Object](https://learn.microsoft.com/en-us/previous-versions/windows/internet-explorer/ie-developer/windows-scripting/aew9yb99(v=vs.84)) ([Windows Script Host Object Model](https://learn.microsoft.com/en-us/previous-versions/windows/internet-explorer/ie-developer/windows-scripting/a74hyyw0(v=vs.84)))
**Implementation:** `src/Skrypton/RuntimeSupport/Components/WScriptShell` (`ScriptonWScriptShell.cs`, `ScriptonWshEnvironment.cs`, `ScriptonWshSpecialFolders.cs`, `ScriptonWshShortcut.cs`, host service interfaces); Windows host services `src/Skrypton.Windows/WindowsHostProcessControlHostService.cs`, `WindowsHostEnvironmentVariablesHostService.cs`, `WindowsHostRegistryHostService.cs`, `WindowsHostEventLogHostService.cs`, `WindowsHostShortcutHostService.cs`, `WindowsHostSendKeysHostService.cs`, `WindowsHostDialogsHostServices.cs` (Popup)
**Parity tests:** `tests/Skrypton.Windows.Tests/WshExec.vbs` (Exec, WshScriptExec, AppActivate of a title - live with cscript); `ComParity_WScriptShellScriptletWmiAdodbTypeNames.vbs` (TypeName, ExpandEnvironmentStrings); `ComParity_WScriptShellFoldersAndDirectory.vbs` (CurrentDirectory, SpecialFolders); `tests/Skrypton.Windows.Tests/RegRead.vbs`, `RegWrite.vbs` and `CreateShortcut.vbs` (RegRead, RegWrite, RegDelete, CreateShortcut, WshShortcut, WshURLShortcut: run live with cscript and the command line tool, Windows only); `ComParity_ExcelApplication.vbs` and `ComParity_WordApplication.vbs` use ExpandEnvironmentStrings (expected output captured with cscript and the real COM component)

## Summary

| Members (MSDN) | Implemented | Partial | Not implemented | Not applicable | Coverage |
|---|---|---|---|---|---|
| 41 | 41 | 0 | 0 | 0 | 100% |

Coverage = (implemented + partial / 2) / (members - not applicable). Basis: all members of the MSDN pages of WshShell, [WshEnvironment](https://learn.microsoft.com/en-us/previous-versions/windows/internet-explorer/ie-developer/windows-scripting/6s7w15a0(v=vs.84)), [WshScriptExec](https://learn.microsoft.com/en-us/previous-versions/windows/internet-explorer/ie-developer/windows-scripting/2f38xsxe(v=vs.84)), [WshShortcut](https://learn.microsoft.com/en-us/previous-versions/windows/internet-explorer/ie-developer/windows-scripting/xk6kst2k(v=vs.84)), [WshUrlShortcut](https://learn.microsoft.com/en-us/previous-versions/windows/internet-explorer/ie-developer/windows-scripting/265a4017(v=vs.84)) and [WshSpecialFolders](https://learn.microsoft.com/en-us/previous-versions/windows/internet-explorer/ie-developer/windows-scripting/9x9e7edx(v=vs.84)).

## WshShell object

| Member | Kind | Status | Parity test | Notes |
|---|---|---|---|---|
| CurrentDirectory | Property | Implemented | yes | Read and write, through IHostFileSystemHostService (GetCurrentDirectory / SetCurrentDirectory); the errors of WSH (0x80070002, 0x80070003, 0x8007007B, 0x8007010B without a description). |
| Environment | Property | Implemented | no | PROCESS, SYSTEM (default), USER, VOLATILE (issue #107); through IHostEnvironmentVariablesHostService, otherwise the process environment. |
| SpecialFolders | Property | Implemented | yes | The WshSpecialFolders collection; `SpecialFolders(name)` is its Item. Paths through IHostFileSystemHostService.GetSpecialFolderPath. |
| AppActivate | Method | Implemented | yes | A process id, or the title of a window (as it is, else the window whose title begins, else ends with it, without case - as WSH; IHostWindowActivationHostService); False if there is none. Wait is ignored. |
| CreateShortcut | Method | Implemented | yes | A WshShortcut for ".lnk", a WshURLShortcut for ".url" (not case-sensitive; other names 0x80020009 "The shortcut pathname must end with .lnk or .url."). Needs IHostShortcutHostService (Skrypton.Windows: the shell's ShellLink and InternetShortcut, as WSH). |
| Exec | Method | Implemented | yes | The application runs while the script goes on (IHostProcessExecHostService; Skrypton.Windows registers it): Status, StdIn, StdOut / StdErr read while it runs, Terminate. A host without it: the command runs to its end before Exec returns (IHostProcessControlHostService.ProcessExec, Status 1). |
| ExpandEnvironmentStrings | Method | Implemented | yes | Unknown variables stay as `%NAME%`. |
| LogEvent | Method | Implemented | no | Types 0, 1, 2, 4, 8, 16, other types error 5 (issues #116, #139); Windows Application log, source WSH. |
| Popup | Method | Implemented | no | Through IHostMessageBoxHostService (Skrypton.Windows: MessageBoxTimeoutW of user32); the title "Windows Script Host" if there is none; -1 if SecondsToWait ran out. Unit tests (a message box cannot run on CI); the timeout and the errors were compared with cscript by hand. |
| RegDelete | Method | Implemented | yes | A value, or a key if the name ends with "\"; a key with subkeys is not deleted (0x80070005) and the other errors of WSH. Needs IHostRegistryHostService (DeleteValue / DeleteKey). |
| RegRead | Method | Implemented | yes | REG_SZ, REG_EXPAND_SZ, REG_DWORD, REG_MULTI_SZ, REG_BINARY as WSH; REG_QWORD is a Type mismatch; WSH errors for bad roots and missing keys (issue #122). Needs IHostRegistryHostService. |
| RegWrite | Method | Implemented | yes | REG_SZ (default), REG_EXPAND_SZ, REG_DWORD, REG_BINARY (case-sensitive; other types error 5) with the conversions of WSH: True is "-1" as a string, REG_DWORD rounds to even (Overflow beyond a Long), REG_BINARY writes the bytes of a Byte, an Integer or a Long; the key and its parents are created; access denied 0x80070005. Needs IHostRegistryHostService (WriteValue). |
| Run | Method | Implemented | no | WindowStyle and WaitOnReturn; start errors as HRESULT_FROM_WIN32 (issue #165). Needs IHostProcessControlHostService. |
| SendKeys | Method | Implemented | no | Through IHostSendKeysHostService (Skrypton.Windows: System.Windows.Forms.SendKeys, the syntax of WSH); an invalid syntax is error 5 and nothing is sent. Unit tests (keystrokes would go to the active window); the errors were compared with cscript by hand. |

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
| ExitCode | Property | Implemented | yes | 0 while the application runs and after Terminate, as WSH. |
| ProcessID | Property | Implemented | yes | |
| Status | Property | Implemented | yes | 0 (WshRunning) while the application runs, then 1 (WshFinished). |
| StdErr | Property | Implemented | yes | TextStream of the output while the application runs (Read, ReadLine, ReadAll, Skip, SkipLine, AtEndOfStream / AtEndOfLine wait for output, Line, Column); writing: 54 Bad file mode. |
| StdIn | Property | Implemented | yes | TextStream of the input of the application (Write, WriteLine, WriteBlankLines, Close, Line, Column); reading: 54 Bad file mode, after Close 91, as WSH; writing to an application that has ended is 0x800700E8 (WSH reports it on some machines, not on others). |
| StdOut | Property | Implemented | yes | As StdErr. |
| Terminate | Method | Implemented | yes | Ends the application; nothing if it has ended. |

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
| Item | Property | Implemented | yes | Default member. By name (AllUsersDesktop .. Templates, also AppData; not case-sensitive; "" for an unknown name - a String, not Empty as VBScript in a Nutshell writes) or by index (18 items in the order of WSH; rounded to even; Null / Empty / Nothing are 0; other indexes error 9). Read-only (438). |
| Length | Property | Implemented | yes | 18 |
| Count | Method | Implemented | yes | 18 |

## Known differences

- Run, Exec, AppActivate, RegRead, RegWrite, RegDelete, CreateShortcut, Popup and SendKeys raise an error if the host has not registered the needed host service (process control, registry, shortcuts, message box, keystrokes); Skrypton.Windows registers them.
- Exec runs the application while the script goes on only with a host that registers IHostProcessExecHostService (Skrypton.Windows does); otherwise it is synchronous (Status 1 when Exec returns, StdIn writes nothing).
- TypeName of the object is "IWshShell3" as with Windows.
- CurrentDirectory: a path with 8.3 short names (eg. `C:\Users\LONGNA~1\AppData\Local\Temp`) is read back in its long form (.NET expands it when it changes the directory); WSH keeps the path as it was set. It is the same folder.
- SpecialFolders("PrintHood"): .NET has no path for it; on Windows it is the default `%APPDATA%\Microsoft\Windows\Printer Shortcuts` (a redirected PrintHood is not seen). On Linux and macOS the folders are those of .NET (Environment.GetFolderPath) and several are "".
