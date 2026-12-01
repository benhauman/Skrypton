# MSScriptControl.ScriptControl - coverage

**Microsoft documentation:** MSScriptControl (Microsoft Script Control 1.0, `msscript.ocx`) - the type library `Interop.MSScriptControl.dll`; Microsoft no longer hosts its reference pages, the members below are those of the type library
**Implementation:** `src/Skrypton/ScriptControlSupport/IScriptControl.cs`, `ScriptControlClass.cs`
**Parity tests:** `tests/Skrypton.Tests/ScriptControlSupport/*Tests.cs`, `tests/Skrypton.Tests/Application/ScriptControlTests.cs` (behaviour of MSScriptControl checked by hand, see the issues)

## Summary

| Members | Implemented | Partial | Not implemented | Not applicable | Coverage |
|---|---|---|---|---|---|
| 19 | 10 | 5 | 4 | 0 | 66% |

Coverage = (implemented + partial / 2) / (members - not applicable). Basis: all members of the `ScriptControl` interface of the type library (properties, methods, events).

## ScriptControl object

| Member | Kind | Status | Parity test | Notes |
|---|---|---|---|---|
| AddCode | Method | Implemented | yes | keepSession: true (#302) - the statements run once, now; the variables and procedures stay for the session (a later AddCode joins it). Default: the code is kept and compiled with each ExecuteStatement / Run (compiled once per script version - cache) |
| AddObject | Method | Implemented | yes | named items: assignment to the default property (#304), C# keyword names (#306), a name of a built-in function hides it (#305); `addMembers` |
| ExecuteStatement | Method | Implemented | yes | with ScriptControlConfiguration keepSession: true (#302) as MSScriptControl - the statement runs in the global scope of the session (a Dim there is a global of the session); without it (default) each call compiles the code of AddCode with the statement and runs it from the start, with new global variables |
| Run | Method | Implemented | yes | arguments ByRef (written back); keepSession: true - a procedure of the session |
| Eval | Method | Implemented | yes | keepSession: true (#300) - the value of the expression in the global scope of the session ("=" is a comparison); without the session: NotImplementedException |
| Reset | Method | Implemented | yes | the code of AddCode is discarded; keepSession: true - the session ends (its variables and procedures) |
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
| CodeObject | Property | Not implemented | no | NotImplementedException - the global scope of the session could give it |
| Error | Event | Not implemented | no | |
| Timeout | Event | Not implemented | no | |

## Known differences

- The session of MSScriptControl (#302) is opt-in: ScriptControlConfiguration keepSession: true. Without it (default) Skrypton runs the code of AddCode again for each ExecuteStatement, with new global variables (a host that reuses one control for many requests gets no state from the previous one).
- Eval (#300) needs the session (keepSession: true).
