# WScript - coverage

**Microsoft documentation:** [WScript Object](https://learn.microsoft.com/en-us/previous-versions/windows/internet-explorer/ie-developer/windows-scripting/at5ydy31(v=vs.84)) ([WshArguments](https://learn.microsoft.com/en-us/previous-versions/windows/internet-explorer/ie-developer/windows-scripting/ss1ysb2a(v=vs.84)), [WshNamed](https://learn.microsoft.com/en-us/previous-versions/windows/internet-explorer/ie-developer/windows-scripting/d6y04sbb(v=vs.84)), [WshUnnamed](https://learn.microsoft.com/en-us/previous-versions/windows/internet-explorer/ie-developer/windows-scripting/ah2hawwc(v=vs.84)))
**Implementation:** `src/Skrypton.Windows/ScriptonWScript.cs` (WScript, WshArguments, WshNamed, WshUnnamed, StdIn / StdOut / StdErr text streams), `src/Skrypton/RuntimeSupport/ScriptEvents.cs` (ConnectObject / DisconnectObject), `src/Skrypton.Windows/ScriptonScriptRunner.cs` (adds the WScript object to scripts run as with cscript.exe)
**Parity tests:** `tests/Skrypton.Windows.Tests/WScriptObject.vbs` (CliParityTests.WScriptObjectAsWsh: live with cscript and the command line tool with the same 14 arguments - Arguments, Named, Unnamed, ShowUsage, BuildVersion, StdOut Line / Column, ConnectObject / DisconnectObject, TypeName); `AdodbEvents.vbs` (CreateObject with a prefix); the ComParity scripts write with `Out`, not WScript

## Summary

| Members (MSDN) | Implemented | Partial | Not implemented | Not applicable | Coverage |
|---|---|---|---|---|---|
| 33 | 30 | 3 | 0 | 0 | 95.5% |

Coverage = (implemented + partial / 2) / (members - not applicable). Basis: all members of the MSDN pages of the WScript, WshArguments, WshNamed and WshUnnamed objects, plus WScript.Timeout (WSH 5.6 property, not on the WScript object page).

## WScript object

| Member | Kind | Status | Parity test | Notes |
|---|---|---|---|---|
| Arguments | Property | Implemented | yes | Returns WshArguments (TypeName "Object", as WSH). |
| BuildVersion | Property | Implemented | yes | The last part of the file version of the system's cscript.exe (a Long), as WSH; 0 if there is none. |
| FullName | Property | Implemented | no | Path of the host executable (entry assembly), not cscript.exe. |
| Interactive | Property | Partial | no | Read / write, but has no effect. |
| Name | Property | Implemented | no | "Windows Script Host". |
| Path | Property | Implemented | no | Folder of FullName. |
| ScriptFullName | Property | Implemented | no | |
| ScriptName | Property | Implemented | no | |
| StdErr | Property | Implemented | yes | TextStream (TypeName "TextStream") with Write, WriteLine, WriteBlankLines, Close, Line, Column (1-based; what the stream wrote). |
| StdIn | Property | Implemented | no | TextStream with Read, ReadLine, ReadAll, Skip, SkipLine, AtEndOfLine, AtEndOfStream, Line, Column (what was read). Not in the live test: cscript would read the console of the test. |
| StdOut | Property | Implemented | yes | As StdErr; Echo and ShowUsage do not count in Line / Column, as WSH. |
| Timeout | Property | Partial | no | Read / write, but the script is not stopped after the timeout. |
| Version | Property | Implemented | no | "5.812". |
| ConnectObject | Method | Implemented | yes | As CreateObject(ProgID, Prefix) for an object that exists. As WSH: Nothing is error 5, a value that is not an object 13, an object whose events WSH cannot find 0x80020009 "Could not connect object." (source "WScript.CreateObject") - also the ADODB objects: WSH cannot connect them with ConnectObject (no IProvideClassInfo), only with CreateObject(ProgID, Prefix). |
| CreateObject | Method | Implemented | yes | With a Prefix the events of the object call the procedures Prefix + event name (ADODB.Connection, ADODB.Recordset; events without a procedure are not raised); an object without events raises 0x80020009 "Could not connect object." (as Windows Script Host). |
| DisconnectObject | Method | Implemented | yes | The events of the object no longer call the procedures of the script (also an object of CreateObject(ProgID, Prefix)); nothing for an object that is not connected; Nothing is 0x80004003, a value that is not an object 13, as WSH. |
| Echo | Method | Partial | no | Up to 8 arguments, separated by spaces; Boolean as -1 / 0, Null as "null", text up to the first Chr(0) (issues #119, #152, #244). |
| GetObject | Method | Implemented | no | |
| Quit | Method | Implemented | no | Exit code is the process exit code. |
| Sleep | Method | Implemented | no | |

## WshArguments object

| Member | Kind | Status | Parity test | Notes |
|---|---|---|---|---|
| Item | Property | Implemented | yes | Default member, 0-based; out of range is Subscript out of range, a name 13. For Each is supported. |
| Length | Property | Implemented | yes | |
| Named | Property | Implemented | yes | WshNamed: the arguments that start with "/". |
| Unnamed | Property | Implemented | yes | WshUnnamed: the other arguments (also "-c:3"). |
| Count | Method | Implemented | yes | |
| ShowUsage | Method | Implemented | yes | "Usage: name.vbs", as WSH for a .vbs (Skrypton runs no .wsf files, so there is no `<runtime>` element). |

## WshNamed object

| Member | Kind | Status | Parity test | Notes |
|---|---|---|---|---|
| Item | Property | Implemented | yes | Default member; not case-sensitive, the first of a name given twice; "/q" is Empty, "/e:" "", "/f+" True, "/g-" False, "/h:x:y" "x:y"; a name that is not there Empty, as WSH. For Each lists the names (a name given twice twice). |
| Length | Property | Implemented | yes | |
| Count | Method | Implemented | yes | |
| Exists | Method | Implemented | yes | Not case-sensitive. |

## WshUnnamed object

| Member | Kind | Status | Parity test | Notes |
|---|---|---|---|---|
| Item | Property | Implemented | yes | Default member, 0-based; out of range 9, a name 13, as WSH. For Each is supported. |
| Length | Property | Implemented | yes | |
| Count | Method | Implemented | yes | |

## Known differences

- The WScript object exists only for scripts run by `ScriptonScriptRunner` (the cscript.exe replacement); script code run through the ScriptControl has no WScript object unless the host adds one.
- Echo always writes to StdOut (console behaviour, as cscript.exe); there is no wscript.exe message box mode.
- WScript.Timeout keeps its value but does not stop the script (cscript writes "Script execution time was exceeded on script ..." and ends it).
