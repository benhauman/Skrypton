# MSScriptControl.ScriptControl - coverage

**Microsoft documentation:** MSScriptControl (Microsoft Script Control 1.0, `msscript.ocx`) - the type library `Interop.MSScriptControl.dll`; Microsoft no longer hosts its reference pages, the members below are those of the type library
**Implementation:** `src/Skrypton/ScriptControlSupport/IScriptControl.cs`, `ScriptControlClass.cs`
**Parity tests:** `tests/Skrypton.Tests/ScriptControlSupport/*Tests.cs`, `tests/Skrypton.Tests/Application/ScriptControlTests.cs` (behaviour of MSScriptControl checked by hand, see the issues)

## Summary

| Members | Implemented | Partial | Not implemented | Not applicable | Coverage |
|---|---|---|---|---|---|
| 19 | 7 | 6 | 6 | 0 | 53% |

Coverage = (implemented + partial / 2) / (members - not applicable). Basis: all members of the `ScriptControl` interface of the type library (properties, methods, events).

## ScriptControl object

| Member | Kind | Status | Parity test | Notes |
|---|---|---|---|---|
| AddCode | Method | Implemented | yes | the code is kept and compiled with each ExecuteStatement / Run (compiled once per script version - cache) |
| AddObject | Method | Implemented | yes | named items: assignment to the default property (#304), C# keyword names (#306), a name of a built-in function hides it (#305); `addMembers` |
| ExecuteStatement | Method | Partial | yes | no session (#302): each call compiles the code of AddCode with the statement and runs it from the start - global variables are not kept between calls |
| Run | Method | Implemented | yes | arguments ByRef (written back) |
| Eval | Method | Not implemented | no | NotImplementedException (#300) - planned with the session (#256 C3 step 4) |
| Reset | Method | Not implemented | no | NotImplementedException - planned with the session (#302) |
| _AboutBox | Method | Implemented | yes | the name and version of the control through the message box of the host (as MsgBox); a host without user interface shows nothing |
| Error | Property | Implemented | yes | Number, Description, Source, Line, Column, Text, Clear |
| Procedures | Property | Implemented | yes | parsed once per script version |
| Language | Property | Partial | no | VBScript only (JScript is not supported); the value is stored |
| State | Property | Partial | no | get: yes; set (Initialized / Connected): NotImplementedException |
| Timeout | Property | Partial | no | the value is stored, a running script is not stopped after the time |
| AllowUI | Property | Partial | no | the value is stored, MsgBox / InputBox do not check it |
| UseSafeSubset | Property | Partial | no | get: yes; set: NotImplementedException |
| SitehWnd | Property | Implemented | no | stored (no window) |
| Modules | Property | Not implemented | no | NotImplementedException |
| CodeObject | Property | Not implemented | no | NotImplementedException - planned with the global scope of the session (#256 C3) |
| Error | Event | Not implemented | no | |
| Timeout | Event | Not implemented | no | |

## Known differences

- No session (#302): MSScriptControl runs the code of AddCode once and keeps its global variables; Skrypton runs the code again for each ExecuteStatement.
- Eval is not supported (#300).
