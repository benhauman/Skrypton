# Scripting.Dictionary - coverage

**Microsoft documentation:** https://learn.microsoft.com/en-us/office/vba/language/reference/user-interface-help/dictionary-object
**Implementation:** `src/Skrypton/RuntimeSupport/Components/ScriptingDictionary/ScriptonScriptingDictionary.cs`
**Parity tests:** `ComParity_ScriptingDictionary.vbs`, `ComParity_BooleanArguments.vbs`, `ComParity_CallArguments.vbs`, `ComParity_ArrayCopy.vbs`, `ComParity_ForEach.vbs`, `ComParity_FunctionNameMemberAccess.vbs`, `ComParity_Msxml2SelectNothing.vbs` (expected output captured with cscript and the real COM component)

## Summary

| Members (MSDN) | Implemented | Partial | Not implemented | Not applicable | Coverage |
|---|---|---|---|---|---|
| 10 | 9 | 1 | 0 | 0 | 95% |

Coverage = (implemented + partial / 2) / (members - not applicable). Basis: all methods and properties that the MSDN Dictionary object page lists.

## Dictionary object

| Member | Kind | Status | Parity test | Notes |
|---|---|---|---|---|
| Add | Method | Implemented | yes | Duplicate key raises error 457. |
| Exists | Method | Implemented | yes | |
| Items | Method | Implemented | yes | Array in insertion order. |
| Keys | Method | Implemented | yes | Array in insertion order. |
| Remove | Method | Implemented | yes | Missing key raises error 32811. |
| RemoveAll | Method | Implemented | yes | |
| CompareMode | Property | Partial | yes | 0 (binary) and 1 (text) work. Values > 2 (locale IDs, allowed by MSDN) raise error 5. Change on a non-empty dictionary raises error 5, as scrrun. |
| Count | Property | Implemented | yes | |
| Item | Property | Implemented | yes | Default member. Reading a missing key adds it with Empty, as scrrun. |
| Key | Property | Implemented | yes | `d.Key(old) = new` keeps position and value. Missing key raises 32811, existing new key raises 457. |

## Known differences

- Key comparison: numbers compare by value across subtypes, a number and a string are different keys, objects compare by reference, Nothing keys are equal. Matches the parity script; other exotic key types (arrays, Null) not verified.
- For Each enumerates a snapshot of the keys taken when the loop starts.
- Text compare mode (1) uses .NET ordinal case-insensitive comparison; scrrun uses a locale-based comparison, so non-ASCII case folding may differ.
