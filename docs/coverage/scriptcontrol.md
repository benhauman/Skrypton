# MSScriptControl.ScriptControl - coverage

**Microsoft documentation:** MSScriptControl (Microsoft Script Control 1.0, `msscript.ocx`) - the type library `Interop.MSScriptControl.dll`; Microsoft no longer hosts its reference pages, the members below are those of the type library
**Implementation:** `src/Skrypton/ScriptControlSupport/IScriptControl.cs`, `ScriptControlClass.cs`
**Parity tests:** `tests/Skrypton.Tests/ScriptControlSupport/*Tests.cs`, `tests/Skrypton.Tests/Application/ScriptControlTests.cs` (behaviour of MSScriptControl checked by hand, see the issues)

## Summary

| Members | Implemented | Partial | Not implemented | Not applicable | Coverage |
|---|---|---|---|---|---|
| 19 | 16 | 1 | 2 | 0 | 87% |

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
| Error | Property | Implemented | yes | Number, Description, Source, Line, Column, Text, Clear; an error of the C# compiler (code that the translation does not support) is at the line of the script that the failing C# line was translated from, with the first error of the compiler as the description (`Compilation failed - CS0111: ...` - #422 T5, Issue422CSharpErrorLineTests); IEagerScriptEngine.Errors of a verification (CollectAllIssues) also lists the hints of the code analysis (Severity Hint, Stage Analysis): SKY201 an unused variable of a procedure (with a fix that removes it), SKY202 an unused private procedure of a class, SKY203 an If / ElseIf condition that is always True or False (#422 T6), SKY204 a Warning: a member of a host object that its type of DeclareObject does not have - error 438 when the line runs (not for a late-bound type: object, COM, IReflect, dynamic - #422 T7, Issue422CodeAnalysisTests); SKY205 a Warning: a call of a Sub / Function of the script with another number of arguments - error 450 when the line runs; SKY206 a Warning: `Set` with a value that is not an object (`Set x = 5`) - error 424 when the line runs; SKY207 a value of a `Case` that an earlier `Case` of the Select has; SKY208 a statement after `Exit` in its block, which never runs; SKY209 a variable of a procedure that is assigned but never read (with a fix that keeps what the script does - #455: "Remove 'x' and its assignments", preferred, when no value does anything - a literal, a built-in value, literals joined with &, an object variable with Set - or "Remove 'x', keep the call(s)" when the other values are calls - x = f(a) is f a, the arguments passed as before, none in a With block, a single-line If, an assignment over more lines or another value - Issue422CodeAnalysisTests, CliParityTests.NeverReadFixes); SKY210 an empty `If` (no statement up to its `End If`) or an empty loop; no hint on a line with an error (#422 T6); the errors of the block structure have the number, the message and the position of Windows VBScript - a terminator without its block (`Loop` 1038 'loop' without 'do', `Next` 1055 Unexpected 'Next', `End If` / `Wend` / `Case` / `Else` 1024 Expected statement), a string that is not closed (1033 Unterminated string constant, at the end of the line), `Exit` outside of its block (1039 Invalid 'exit' statement, at the kind), a second `Else` (1042 Must be first statement on the line), a procedure in a procedure and a class in a procedure or a class (Syntax error), a block that is not closed (Expected 'End' 1014, 'Loop' 1019, 'Next' 1020, 'Wend' 1018 - at the first line of the block, see the known differences of the language); code of the run time without a line break at its end is parsed as with one - they were messages of Skrypton or "Insufficient tokens" (#422, CliParityTests.BlockStructureErrorsAsCscript, CliParityTests.BlocksThatAreNotClosedInCodeOfTheRunTimeAsCscript, Issue422BlockStructureErrorTests); with Option Explicit each statement that uses a variable that is not declared is an error of its own (Variable is undefined, 500), all from one translation - the script is not translated again for each of them (#464 O8, Issue464FurtherErrorsTests) |
| Procedures | Property | Implemented | yes | parsed once per script version |
| Language | Property | Partial | no | VBScript only (JScript is not supported); the value is stored |
| State | Property | Implemented | yes | Initialized / Connected (the code and the variables stay, as MSScriptControl - Reset discards them); another value: ArgumentOutOfRangeException "The value is not a valid state." (MSScriptControl: error 380) |
| Timeout | Property | Implemented | yes | milliseconds; ExecuteStatement / Eval / Run / AddCode (session) abort after the time - also in On Error Resume Next - with ScriptAbortedException, Error 0x80004005 "The script was aborted because execution exceeded the specified timeout period." (source ScriptControl), the events Error and Timeout; -1 (NoTimeout) or 0: no limit; below -1: ArgumentOutOfRangeException "The timeout value must be greater than or equal to 0." (MSScriptControl: error 380) |
| AllowUI | Property | Implemented | yes | True by default (as MSScriptControl); False: MsgBox and InputBox are error 70 Permission denied ("Permission denied: 'MsgBox'" for the host) |
| UseSafeSubset | Property | Implemented | yes | False by default (as MSScriptControl); True: CreateObject creates only the built-in objects that Windows marks safe for scripting (Scripting.Dictionary, VBScript.RegExp, the DOMDocuments, Msxml2.XMLHTTP / Microsoft.XMLHTTP, ADODB.Connection / Recordset, Shell.Application, htmlfile, WbemScripting.SWbemDateTime) and the objects of the host's own factories - others 429; GetObject 429 ('GetObject'); a change once code was added or run (until Reset): InvalidOperationException "Cannot set safety options for engine." (MSScriptControl: 0x80004005) |
| SitehWnd | Property | Implemented | no | stored (no window) |
| Modules | Property | Not implemented | no | NotImplementedException |
| CodeObject | Property | Not implemented | no | NotImplementedException - the global scope of the session could give it |
| Error | Event | Implemented | yes | ScriptControlClass.Error (EventHandler): an error reached the host (Error describes it), before the call throws it; not for an error that On Error Resume Next trapped |
| Timeout | Event | Implemented | yes | ScriptControlClass.Timeout (EventHandler): the time limit aborted the script - after the Error event, as MSScriptControl |

## Known differences

- The session of MSScriptControl (#302) is opt-in: ScriptControlConfiguration keepSession: true. Without it (default) Skrypton runs the code of AddCode again for each ExecuteStatement, with new global variables (a host that reuses one control for many requests gets no state from the previous one).
- Eval (#300) needs the session (keepSession: true).
- Timeout is -1 (no limit) by default - MSScriptControl has 10000 ms and then asks the user (AllowUI) whether to continue; Skrypton does not stop a script of a host that did not set a limit, and does not ask: the script is aborted after the time.
- The Error and Timeout events are .NET events of ScriptControlClass (not of the IScriptControl interface, whose Error is the property).
- UseSafeSubset knows the built-in objects (the list above); the objects of COM activation of the host (IHostComActivationHostService) are not created in the safe subset.
