# WScript - coverage

**Microsoft documentation:** [WScript Object](https://learn.microsoft.com/en-us/previous-versions/windows/internet-explorer/ie-developer/windows-scripting/at5ydy31(v=vs.84)) ([WshArguments](https://learn.microsoft.com/en-us/previous-versions/windows/internet-explorer/ie-developer/windows-scripting/ss1ysb2a(v=vs.84)), [WshNamed](https://learn.microsoft.com/en-us/previous-versions/windows/internet-explorer/ie-developer/windows-scripting/d6y04sbb(v=vs.84)), [WshUnnamed](https://learn.microsoft.com/en-us/previous-versions/windows/internet-explorer/ie-developer/windows-scripting/ah2hawwc(v=vs.84)))
**Implementation:** `src/Skrypton.Windows/ScriptonWScript.cs` (WScript, WshArguments, StdIn / StdOut / StdErr text streams), `src/Skrypton.Windows/ScriptonScriptRunner.cs` (adds the WScript object to scripts run as with cscript.exe)
**Parity tests:** `tests/Skrypton.Windows.Tests/AdodbEvents.vbs` (CreateObject with a prefix: live with cscript and the command line tool); the ComParity scripts write with `Out`, not WScript

## Summary

| Members (MSDN) | Implemented | Partial | Not implemented | Not applicable | Coverage |
|---|---|---|---|---|---|
| 33 | 14 | 6 | 13 | 0 | 51.5% |

Coverage = (implemented + partial / 2) / (members - not applicable). Basis: all members of the MSDN pages of the WScript, WshArguments, WshNamed and WshUnnamed objects, plus WScript.Timeout (WSH 5.6 property, not on the WScript object page).

## WScript object

| Member | Kind | Status | Parity test | Notes |
|---|---|---|---|---|
| Arguments | Property | Implemented | no | Returns WshArguments. |
| BuildVersion | Property | Not implemented | no | |
| FullName | Property | Implemented | no | Path of the host executable (entry assembly), not cscript.exe. |
| Interactive | Property | Partial | no | Read / write, but has no effect. |
| Name | Property | Implemented | no | "Windows Script Host". |
| Path | Property | Implemented | no | Folder of FullName. |
| ScriptFullName | Property | Implemented | no | |
| ScriptName | Property | Implemented | no | |
| StdErr | Property | Partial | no | TextStream with Write, WriteLine, WriteBlankLines, Close; no Line, Column. |
| StdIn | Property | Partial | no | TextStream with Read, ReadLine, ReadAll, SkipLine, AtEndOfStream; no Skip, AtEndOfLine, Line, Column. |
| StdOut | Property | Partial | no | As StdErr. |
| Timeout | Property | Partial | no | Read / write, but the script is not stopped after the timeout. |
| Version | Property | Implemented | no | "5.812". |
| ConnectObject | Method | Not implemented | no | |
| CreateObject | Method | Implemented | yes | With a Prefix the events of the object call the procedures Prefix + event name (ADODB.Connection, ADODB.Recordset; events without a procedure are not raised); an object without events raises 0x80020009 "Could not connect object." (as Windows Script Host). |
| DisconnectObject | Method | Not implemented | no | |
| Echo | Method | Partial | no | Up to 8 arguments, separated by spaces; Boolean as -1 / 0, Null as "null", text up to the first Chr(0) (issues #119, #152, #244). |
| GetObject | Method | Implemented | no | |
| Quit | Method | Implemented | no | Exit code is the process exit code. |
| Sleep | Method | Implemented | no | |

## WshArguments object

| Member | Kind | Status | Parity test | Notes |
|---|---|---|---|---|
| Item | Property | Implemented | no | Default member, 0-based; out of range is Subscript out of range. For Each is supported. |
| Length | Property | Implemented | no | |
| Named | Property | Not implemented | no | |
| Unnamed | Property | Not implemented | no | |
| Count | Method | Implemented | no | |
| ShowUsage | Method | Not implemented | no | Needs a .wsf `<runtime>` element. |

## WshNamed object

| Member | Kind | Status | Parity test | Notes |
|---|---|---|---|---|
| Item | Property | Not implemented | no | No Arguments.Named. |
| Length | Property | Not implemented | no | |
| Count | Method | Not implemented | no | |
| Exists | Method | Not implemented | no | |

## WshUnnamed object

| Member | Kind | Status | Parity test | Notes |
|---|---|---|---|---|
| Item | Property | Not implemented | no | No Arguments.Unnamed. |
| Length | Property | Not implemented | no | |
| Count | Method | Not implemented | no | |

## Known differences

- The WScript object exists only for scripts run by `ScriptonScriptRunner` (the cscript.exe replacement); script code run through the ScriptControl has no WScript object unless the host adds one.
- Echo always writes to StdOut (console behaviour, as cscript.exe); there is no wscript.exe message box mode.
- `/name:value` arguments are only available as plain strings through WScript.Arguments(i).
