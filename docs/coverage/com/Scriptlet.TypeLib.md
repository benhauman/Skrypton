# Scriptlet.TypeLib - coverage

**Microsoft documentation:** no learn.microsoft.com page found. Members from the Windows Script Components documentation "Creating a Script Component Type Library" (mirror: [vbsedit.com](https://www.vbsedit.com/html/c67f43f5-bc70-4b2b-b4c6-0208e937f96c.asp)); GUID use: [How Can I Create a GUID Using a Script?](https://devblogs.microsoft.com/scripting/how-can-i-create-a-guid-using-a-script/)
**Implementation:** `src/Skrypton/RuntimeSupport/Components/ScriptletTypeLib/ScriptonScriptletTypeLib.cs`
**Parity tests:** `ComParity_WScriptShellScriptletWmiAdodbTypeNames.vbs` (TypeName, VarType, GUID format) (expected output captured with cscript and the real COM component)

## Summary

| Members (MSDN) | Implemented | Partial | Not implemented | Not applicable | Coverage |
|---|---|---|---|---|---|
| 9 | 0 | 1 | 8 | 0 | 5.6% |

Coverage = (implemented + partial / 2) / (members - not applicable). Basis: all members listed in "Creating a Script Component Type Library".

## Scriptlet.TypeLib object

| Member | Kind | Status | Parity test | Notes |
|---|---|---|---|---|
| Doc | Property | Not implemented | no | |
| GUID | Property | Partial | yes | Read only: a new GUID in registry format plus two NUL characters (40 characters, as with Windows). Setting it is not supported. |
| MajorVersion | Property | Not implemented | no | |
| MinorVersion | Property | Not implemented | no | |
| Name | Property | Not implemented | no | |
| Path | Property | Not implemented | no | |
| AddURL | Method | Not implemented | no | |
| Reset | Method | Not implemented | no | |
| Write | Method | Not implemented | no | Generating a type library from .wsc files is not supported. |

## Known differences

- The object is only a GUID generator (the common use in scripts); it cannot build type libraries.
- GUID is not the default member: VarType(CreateObject("Scriptlet.TypeLib")) is 9, as with Windows.
