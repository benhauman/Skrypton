# VBScript.RegExp - coverage

**Microsoft documentation:** [Regular Expression (RegExp) Object](https://learn.microsoft.com/en-us/previous-versions/yab2dx62(v=vs.85)) ([Properties and Methods](https://learn.microsoft.com/en-us/previous-versions/kxt24tyh(v=vs.85)), [Match Object](https://learn.microsoft.com/en-us/previous-versions/xk0ecsf3(v=vs.85)), [Matches Collection](https://learn.microsoft.com/en-us/previous-versions/tx0sf6z1(v=vs.85)))
**Implementation:** `src/Skrypton/RuntimeSupport/Components/VBScriptRegExp` (`ScriptonVBScriptRegExp.cs`, pattern translation in `VBScriptRegexPattern.cs`)
**Parity tests:** `ComParity_VBScriptRegExp.vbs`, `ComParity_RegExpPatterns.vbs` (expected output captured with cscript and the real COM component)

## Summary

| Members (MSDN) | Implemented | Partial | Not implemented | Not applicable | Coverage |
|---|---|---|---|---|---|
| 15 | 15 | 0 | 0 | 0 | 100% |

Coverage = (implemented + partial / 2) / (members - not applicable). Basis: the members of the RegExp object, Match object, Matches collection and SubMatches collection in the VBScript reference, plus the VBScript 5.5 type library members that the reference pages do not list (RegExp.Multiline, Match.SubMatches, Matches.Item, SubMatches.Count / Item).

## RegExp object

| Member | Kind | Status | Parity test | Notes |
|---|---|---|---|---|
| Global | Property | Implemented | yes | Replace replaces only the first match unless Global is True. |
| IgnoreCase | Property | Implemented | yes | |
| Pattern | Property | Implemented | yes | JScript pattern syntax is translated to .NET: ASCII `\d \w \s`, `^` / `$` with CR and LF, errors 5017 - 5021 (issue #245). |
| Multiline | Property | Implemented | yes | Type library member (IRegExp2), not on the reference page. A Boolean, as Global (fixed: it was a Long 0 / 1 - #372). |
| Execute | Method | Implemented | yes | Returns a Matches collection (TypeName "IMatchCollection2"); only the first match unless Global is True (fixed: it returned all - #372, ComParity_RegExpGlobalExecute, [Global](https://learn.microsoft.com/en-us/previous-versions/tdte5kwf(v=vs.85))). |
| Replace | Method | Implemented | yes | `$1`..`$99`, `$&`; `$0` stays the text "$0" (issue #245). |
| Test | Method | Implemented | yes | |

## Match object

| Member | Kind | Status | Parity test | Notes |
|---|---|---|---|---|
| FirstIndex | Property | Implemented | yes | 0-based. |
| Length | Property | Implemented | yes | |
| Value | Property | Implemented | yes | Default member. |
| SubMatches | Property | Implemented | yes | VBScript 5.5 member. |

## Matches collection

| Member | Kind | Status | Parity test | Notes |
|---|---|---|---|---|
| Count | Property | Implemented | yes | |
| Item | Property | Implemented | yes | Default member; an index out of range is error 5 (issue #245). For Each is supported. |

## SubMatches collection

| Member | Kind | Status | Parity test | Notes |
|---|---|---|---|---|
| Count | Property | Implemented | yes | |
| Item | Property | Implemented | yes | Default member; a group that did not take part in the match is Empty. |

## Known differences

- The object has an extra `Compare` property that the real RegExp does not have (a script that uses it gets no error 438).
- For Each over a SubMatches collection returns "" for a group that did not take part in the match; `SubMatches(i)` returns Empty as with VBScript.
- The regular expression engine is .NET `System.Text.RegularExpressions`; the pattern is translated (issue #245), so constructs that the translation does not cover can behave differently from the JScript engine.
