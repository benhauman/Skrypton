# Scripting.Dictionary - coverage

**Microsoft documentation:** https://learn.microsoft.com/en-us/office/vba/language/reference/user-interface-help/dictionary-object
**Implementation:** `src/Skrypton/RuntimeSupport/Components/ScriptingDictionary/ScriptonScriptingDictionary.cs`
**Parity tests:** `ComParity_ScriptingDictionary.vbs`, `ComParity_ScriptingDictionaryCompareMode.vbs`, `ComParity_ScriptingDictionaryKeys.vbs`, `ComParity_BooleanArguments.vbs`, `ComParity_CallArguments.vbs`, `ComParity_ArrayCopy.vbs`, `ComParity_ForEach.vbs`, `ComParity_FunctionNameMemberAccess.vbs`, `ComParity_Msxml2SelectNothing.vbs` (expected output captured with cscript and the real COM component)

## Summary

| Members (MSDN) | Implemented | Partial | Not implemented | Not applicable | Coverage |
|---|---|---|---|---|---|
| 10 | 10 | 0 | 0 | 0 | 100% |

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
| CompareMode | Property | Implemented | yes | 0 (binary), 1 (text), 2 (database), 3 and locale IDs (eg. 1031, 1033; also 1024 / 2048 / 4096, the default locales) as scrrun; other values (an LCID that does not exist, negative, 32767 and above, True) raise error 5, Null 13. Text and a locale ID compare as the locale without case; database without case character by character. Change on a non-empty dictionary raises error 5, as scrrun. |
| Count | Property | Implemented | yes | |
| Item | Property | Implemented | yes | Default member. Reading a missing key adds it with Empty, as scrrun. |
| Key | Property | Implemented | yes | `d.Key(old) = new` keeps position and value. Missing key raises 32811, existing new key raises 457. |

## Known differences

- Keys as scrrun compares them (ComParity_ScriptingDictionaryKeys, verified with cscript): Empty is the same key as 0 / False and as "" (0 and "" are different keys); numbers, Booleans (True is -1) and Dates (their number) by value - a Currency rounded to 4 decimals, a Single with a Double as Singles; a number and a string are different keys; Null is only Null; objects by reference; an array is error 5. For Each reaches keys added in the loop and not the ones removed. HashVal (not documented) as scrrun for strings and numbers; an object hashes by its identity (scrrun: by its address, so the values differ). The hash of the .NET dictionary rounds numbers to whole ones: a Currency or a Single equal to a Double across a .5 boundary (eg. CCur(2.5) and 2.49999) may not be found as the same key.

- Text compare (1, 3, a locale ID) uses the culture comparison of .NET (ICU) without case; scrrun uses the one of Windows (NLS). ASCII and accented letters agree; linguistic equivalences differ: scrrun treats "ß" as "ss", "æ" as "ae" and "ı" as "I", .NET (ICU) does not. Database compare (2) is ordinal without case, as scrrun for the cases tested.
- Calling a member with the wrong number of arguments raises the error of the .NET binding (eg. d.Add "a" is 0x8002000E Parameter count mismatch, scrrun 450), and Count() with parentheses works (scrrun 438).
