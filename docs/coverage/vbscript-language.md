# VBScript language - coverage

**Microsoft documentation:** [VBScript Language Reference](https://learn.microsoft.com/en-us/previous-versions/d1wf56tt(v=vs.85))
**Implementation:** translator `src/Skrypton/CSharpWriter`, parser `src/Skrypton/LegacyParser`, runtime `src/Skrypton/RuntimeSupport/Implementations/DefaultRuntimeFunctionalityProvider*.cs`
**Parity tests:** `tests/Skrypton.Tests/VbsResources/ComParity_*.vbs` - the expected output was captured with Windows `cscript.exe`; the test compares line by line.

## Summary

| Area | Members (MSDN) | Implemented | Partial | Not implemented | Not applicable | Coverage |
|---|---|---|---|---|---|---|
| Functions | 89 | 89 | 0 | 0 | 0 | 100% |
| Statements | 29 | 29 | 0 | 0 | 0 | 100% |
| Objects and collections | 6 | 6 | 0 | 0 | 0 | 100% |
| Events | 2 | 2 | 0 | 0 | 0 | 100% |
| Operators | all | all | 0 | 0 | 0 | 100% |
| Constants | all | all | 0 | 0 | 0 | 100% |
| **Language** | | | | | | **100%** |

Coverage = (implemented + partial / 2) / (members - not applicable). Implemented means: present and behaving as documented in the tested paths - it does not mean that every argument combination was compared with `cscript.exe`.

Comparison operators ([MSDN](https://learn.microsoft.com/en-us/previous-versions/9hck4s70(v=vs.85))): a number and a string of variables are not equal, the number is less; a string literal converts the other side to a string (`n = "3"`); a comparison with Null is Null (fixed: a number and a numeric string were compared as numbers, `Null = ""` was True - #371, ComParity_ComparisonNumberString).

## Functions

| Function | Status | Parity test | Notes |
|---|---|---|---|
| Abs, Array, Asc, Atn, Cos, Exp, Fix, Hex, Int, Log, Oct, Rnd, Round, Sgn, Sin, Sqr, Tan | Implemented | yes (Atn, Cos, Sin, Rnd: no) | Rnd: values are random, not compared; Round: the Double value times 10 ^ decimal places, rounded half to even, as VBScript - fixed: it rounded a Decimal of 15 digits (`Round(1.275, 2)` was 1.28), more than 16 decimal places is error 5 (#397, ComParity_RoundOfDoubles, [Round](https://learn.microsoft.com/en-us/previous-versions/se6f2zfx(v=vs.85))) |
| CBool, CByte, CCur, CDate, CDbl, CInt, CLng, CSng, CStr | Implemented | yes | fixed (#375, ComParity_NegativeZeroAndExponent): a negative zero is 0 (`Round(-0.4)` was "-0"), a number below 1 that needs more than 15 decimal places (7 for a Single) has the exponent (`1/30` is 3.33333333333333E-02) - see [CStr](https://learn.microsoft.com/en-us/previous-versions/0zk841e9(v=vs.85)) |
| Chr, InStr, InStrRev, Join, LCase, Left, Len, LTrim, Mid, Replace, Right, RTrim, Space, Split, StrComp, String, StrReverse, Trim, UCase, Filter, Escape, Unescape | Implemented | yes (LTrim, RTrim: no) | StrComp / InStr / InStrRev with vbTextCompare compare with the rules of the locale - on Windows those of Windows (NLS), as VBScript: the command line tool on .NET sets System.Globalization.UseNls (fixed: ICU ordered punctuation differently, InStr compared ordinally - `InStr(1, "Straße", "SS", 1)` is 5; #399, CliParityTests.TextCompareAsCscript, [StrComp](https://learn.microsoft.com/en-us/previous-versions/ya4w6fwy(v=vs.85))) |
| Date, DateAdd, DateDiff, DatePart, DateSerial, DateValue, Day, Hour, Minute, Month, MonthName, Now, Second, Time, Timer, TimeSerial, TimeValue, Weekday, WeekdayName, Year | Implemented | yes (Date, Now, Timer: no - the current time) | a date with a fraction of a second is shown and taken apart rounded to the closest second (CStr, FormatDateTime, Second, DateDiff, DateValue / TimeValue) - fixed: it was cut, and a number was rounded to 6 decimal places of a day as a date (#401, ComParity_DateFractionOfASecond, [CDate](https://learn.microsoft.com/en-us/previous-versions/2dt118h2(v=vs.85))) |
| FormatCurrency, FormatDateTime, FormatNumber, FormatPercent, GetLocale | Implemented | yes | |
| GetUILanguage | Implemented | yes | not on the reference pages (not counted); the language identifier of the user interface as an Integer (1033 English - United States), used by Microsoft's slmgr.vbs (#381, ComParity_GetUILanguage) |
| IsArray, IsDate, IsEmpty, IsNull, IsNumeric, IsObject, LBound, UBound, TypeName, VarType | Implemented | yes | fixed (#376, ComParity_IsDateOfNumbers): IsDate of a number is False (`IsDate(1.5)` was True) - see [IsDate](https://learn.microsoft.com/en-us/previous-versions/48y0723t(v=vs.85)) |
| CreateObject, GetObject | Implemented | yes | the ProgIDs: see [COM objects](README.md#com-objects) |
| GetRef | Implemented | yes | #297; `obj.Member = GetRef(..)` (Let) passes the procedure to a property that takes an IDispatch (MSXML onreadystatechange), any other target gets its value (the procedure is called), as VBScript |
| RGB | Implemented | yes | fixed: green took the value of red, a value above 255 was an error (it is 255), a negative value was error 9 (it is 5) - see [MSDN](https://learn.microsoft.com/en-us/previous-versions/windows/internet-explorer/ie-developer/scripting-articles/676k6dt6(v=vs.84)), [VBScript in a Nutshell, RGB](https://www.oreilly.com/library/view/vbscript-in-a/0596004885/re161.html) |
| ScriptEngine, ScriptEngineMajorVersion, ScriptEngineMinorVersion, ScriptEngineBuildVersion | Implemented | yes (BuildVersion: no) | |
| InputBox, MsgBox | Implemented | no | dialogs of the host (Windows); not part of a console comparison; InputBox(prompt[, title[, default]]); a ScriptControl with AllowUI False: error 70 Permission denied |
| Eval | Implemented | yes | code known at translation time (translated with the script) and code of the run time (translated, compiled and cached when it runs) - in the code of the script, a procedure and a method of a class (the scope of the call, Me) (#256) |
| LoadPicture | Implemented | yes | a StdPicture object (TypeName Picture, default property Handle, Type, Width / Height in HIMETRIC, hPal); the file is read through the file system of the host and its header decoded in Skrypton (bitmap, GIF, JPEG, icon / cursor, metafile) - on every platform. Handle identifies the picture, it is not a GDI handle (an ActiveX control cannot draw it). Sizes at 96 dpi; errors 76, 432, 481, 94 as Windows. See also [VBScript in a Nutshell, LoadPicture](https://www.oreilly.com/library/view/vbscript-in-a/1565927206/re128.html) |
| SetLocale | Implemented | yes | the locale of the run of the script (not of the process): numbers, currency, dates, month / weekday names, CDate / CDbl from now on; LCID, name or number as a string, 0 / no argument: the default of the user; 447 for an LCID that does not exist. Fixed with it: WeekdayName was always English, a number in a string used the invariant separators ("1,5" was 15 in German) |

## Statements

| Statement | Status | Parity test | Notes |
|---|---|---|---|
| Call, Class, Const, Dim, Do...Loop, Erase, Exit, For...Next, For Each...Next, Function, If...Then...Else, On Error, Private, Property Get, Property Let, Property Set, Public, Randomize, ReDim, Rem, Select Case, Set, Sub, While...Wend, With | Implemented | yes | A Sub / Function of the script with the name of a built-in function hides the function (ComParity_ProceduresNamedLikeBuiltIns); a Sub used as a value is error 13 before it runs (ComParity_SubUsedAsValue). Fixed (#371, ComParity_ComparisonNumberString): `Case "3"` (a string literal) matches the number 3 - the target is compared as a string, as in an expression. Fixed: `Select Case` on a ByRef argument with On Error Resume Next did not compile (#382, ComParity_SelectCaseByRefWithErrorTrapping); a string `Const` with a backslash or doubled quotes was not escaped in the C# (`Const ns = "root\cimv2"` - #378, ComParity_ConstStringEscapes); `Private Const` / `Public Const` of the script was a compilation error (#379, ComParity_PrivateConstOfScript); a `Const` of a procedure with the name and the value of a built-in constant (`Const vbTextCompare = 1`) was a compilation error (#380, ComParity_ConstNamedLikeBuiltIn) - see [Const](https://learn.microsoft.com/en-us/previous-versions/16twy8ed(v=vs.85)). Fixed: a `Property Let` and a `Property Set` of the same name did not compile - `Set o.P = obj` calls the Property Set, `o.P = value` the Property Let (#386, ComParity_PropertyLetAndSet, [Property Set](https://learn.microsoft.com/en-us/previous-versions/zzhy86w7(v=vs.85))); a method named like a C# keyword (`Add`, `Remove`) of a class with an indexed property was error 438 (#385, ComParity_KeywordNamedMembersOfIndexedClass). Fixed: a number literal followed by a keyword without a space (`If e = 1Then`, `For i = 1To 3Step 2`, `3And 1`) did not compile - the number ends at the first character that cannot continue it (#404, ComParity_NumberBeforeKeyword); an assignment to a Sub / Function of the script (`LogText = "x"`) did not compile (CS7036) - it is error 501 Illegal assignment when the line runs, after the value (#405, ComParity_AssignmentToProcedure, [VBScript Run-time Errors](https://learn.microsoft.com/en-us/previous-versions/xe43cc8d(v=vs.85))). Fixed: `Name redefined` is error 1041 (was 1002) at the later of the two declarations - `Dim A` then `Sub A()` is reported at the Sub, as cscript (#416, Issue416NameRedefinedTests, CliParityTests.NameRedefinedAsCscript, [Dim](https://learn.microsoft.com/en-us/previous-versions/zexdsyc0(v=vs.85))). Fixed (#422, ComParity_ValidSyntax): valid VBScript that did not compile - `Not` after an operator applies to the rest up to the next `And` / `Or` / `Xor` / `Eqv` / `Imp` (`1 = Not y`; `2 * Not 0 + 1` is -4); a unary `+` returns its operand unchanged (`(+b) * c`, `TypeName(+"2")` is String, `S +b`); a further value of a `Case` against a number literal is compared as in an expression (`Case 2, "1"` matches 1); an undeclared name called in a procedure is its local variable (Type mismatch when it runs); `Call (1)` / `Call 1` is Type mismatch when it runs and `Call (S)` calls S; a built-in function with a wrong number of arguments (`CreateObject()`, `Len()`) is 450 when it runs, an empty argument stays a compile error ([Operator Precedence](https://learn.microsoft.com/en-us/previous-versions/6s7zy3d1(v=vs.85)), [Select Case](https://learn.microsoft.com/en-us/previous-versions/6ef9w614(v=vs.85))). Fixed: `Set` without `=` (a name with a space in it: `Set oMa ilRequest = session("x")`) is the compilation error `Expected '='` (1011) at the token where the `=` was expected - it compiled as a call of the first name (#420, Issue420SetWithoutEqualsTests, CliParityTests.SetWithoutEqualsAsCscript, [Set](https://learn.microsoft.com/en-us/previous-versions/4afksd44(v=vs.85))). |
| Option Explicit | Implemented | yes (the error: CliParityTests.OptionExplicitErrorIsTheOneOfCscript) | an undeclared variable is reported when the script is translated (strict default - decided); Windows VBScript raises error 500 when the line runs. Also a name that only code of the run time declares (ExecuteGlobal "Dim x" : x = 1) is a translation error in Skrypton - Windows VBScript accepts it. Skrypton reports all the undeclared variables at once (line and procedure) after the error of VBScript; fixed with it: an undeclared For Each variable was not reported |
| Stop | Implemented | no | does nothing (as `cscript.exe` without a debugger) |
| Execute | Implemented | yes | as Eval; a Sub / Function / Class that Execute defines in a procedure has the global scope and belongs to that call of the procedure only (MSDN) (#256) |
| ExecuteGlobal | Implemented | yes | code of the run time: in the code of the script, a procedure and a method of a class; a Sub / Function / Class that it defines belongs to the script (calls, GetRef, New; a Sub / Function can be redefined, a Class not - 1041 Name redefined, as VBScript) |

## Objects, collections and events

| Member | Status | Parity test | Notes |
|---|---|---|---|
| Class object (New, Me, Nothing) | Implemented | yes | |
| Err object (Number, Description, Source, Raise, Clear, HelpFile, HelpContext) | Implemented | yes | fixed (#373, ComParity_ErrRaiseKeepsErrValues): Raise without a source / description uses the values that Err has (not cleared) - `Err.Raise Err.Number` raises the error again with its source and description; a given "" stays empty - see [Raise](https://learn.microsoft.com/en-us/previous-versions/h1hea41c(v=vs.85)) |
| RegExp, Match, Matches, SubMatches | Implemented | yes | see [VBScript.RegExp](com/VBScript.RegExp.md) |
| Class_Initialize, Class_Terminate | Implemented | yes | Class_Terminate is deterministic (`IDisposable`) |

## Known differences

- A date is a .NET DateTime (milliseconds): a time exactly half a second apart from a second can round to the other second in rare cases (where the Double of VBScript is below the half second by less than a millisecond), and CDbl of a negative date with a time keeps neither the sign of the time nor digits below the millisecond (#401).
- Text compare (vbTextCompare) on Linux, and in a .NET host on Windows that does not set `System.Globalization.UseNls`, uses ICU: punctuation and some letters are ordered differently from Windows VBScript (#399).
- A `Const` of a procedure with the name of a built-in constant and another value (`Const vbCrLf = 3`) is a translation error; Windows VBScript accepts it (the same value is accepted - #380).
- A syntax error in code that is known when the script is translated (also of Execute / Eval with a literal) is reported before the script runs - Windows VBScript reports it when the statement runs (strict default, #256).
- A syntax error in code of the run time (Execute / Eval) is error 1002 (Syntax error); Windows VBScript reports the specific error (eg. 1006 Expected ')').
- `WScript.Echo Nothing` writes an empty line; Windows Script Host raises error 13 (#288).
- `Option Explicit`: an undeclared name is a translation error (decided) - Windows VBScript raises error 500 when the line runs, and accepts a name that code of the run time declares (`ExecuteGlobal "Dim x"` before `x = 1`).
