# Scriptlet.TypeLib - coverage

**Microsoft documentation:** no learn.microsoft.com page found. Members from the Windows Script Components documentation "Creating a Script Component Type Library" (mirror: [vbsedit.com](https://www.vbsedit.com/html/c67f43f5-bc70-4b2b-b4c6-0208e937f96c.asp)); GUID use: [How Can I Create a GUID Using a Script?](https://devblogs.microsoft.com/scripting/how-can-i-create-a-guid-using-a-script/)
**Implementation:** `src/Skrypton/RuntimeSupport/Components/ScriptletTypeLib/ScriptonScriptletTypeLib.cs`; Write through `IHostScriptletTypeLibHostService` (`src/Skrypton.Windows/WindowsHostScriptletTypeLibHostService.cs`: the system's Scriptlet.TypeLib, scrobj.dll, late bound)
**Parity tests:** `tests/Skrypton.Windows.Tests/ScriptletTypeLib.vbs` (CliParityTests.ScriptletTypeLibAsWindows: run live with cscript and the command line tool, Windows only - all members, the type library of a script component); `ScriptonScriptletTypeLibTests` (every platform); `ComParity_WScriptShellScriptletWmiAdodbTypeNames.vbs` (TypeName, VarType, GUID format) (expected output captured with cscript and the real COM component)

## Summary

| Members (MSDN) | Implemented | Partial | Not implemented | Not applicable | Coverage |
|---|---|---|---|---|---|
| 9 | 9 | 0 | 0 | 0 | 100% |

Coverage = (implemented + partial / 2) / (members - not applicable). Basis: all members listed in "Creating a Script Component Type Library".

## Scriptlet.TypeLib object

| Member | Kind | Status | Parity test | Notes |
|---|---|---|---|---|
| Doc | Property | Implemented | yes | "Scriptlet Type Library"; read and write (a String). |
| GUID | Property | Implemented | yes | A GUID of its own for each object, the same for each read: registry format, upper case, plus two characters (40 characters as with Windows; the 39th is NUL, Windows' 40th is whatever its memory has, Skrypton's NUL). Setting it takes a GUID with braces (upper-cased); another value is 0x80004005. Not the default member. |
| MajorVersion | Property | Implemented | yes | 1; 0 - 65535, an Integer is taken as its bits (-1 is 65535), another number is error 6, a value that is not a number 13. |
| MinorVersion | Property | Implemented | yes | 0; as MajorVersion. |
| Name | Property | Implemented | yes | "ScriptletTypeLib"; read and write. |
| Path | Property | Implemented | yes | "scriptlet.tlb"; read and write. |
| AddURL | Method | Implemented | yes | Adds a script component (.wsc); it is read when Write runs. |
| Reset | Method | Implemented | yes | Forgets the script components of AddURL; the properties stay, as Windows. |
| Write | Method | Implemented | yes | Through the host's IHostScriptletTypeLibHostService (Skrypton.Windows: the system's Scriptlet.TypeLib writes the type library); its error is the HRESULT of Windows (0x800C0005 for a script component that cannot be read; 0x8002801C when the type library cannot be registered without administrator rights - the file is written). Without a host service an error. |

## Known differences

- MajorVersion / MinorVersion are a Long; Windows has an unsigned 16-bit number that VBScript can assign but not use in an expression (TypeName, &: error 458).
- Write needs the host's IHostScriptletTypeLibHostService (Skrypton.Windows registers one); other platforms cannot generate type libraries.
