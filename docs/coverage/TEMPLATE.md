# <ProgID> - coverage

**Microsoft documentation:** <link to the learn.microsoft.com object model page>
**Implementation:** `<path to the Skrypton implementation folder/file>`
**Parity tests:** `<ComParity_*.vbs files that use it>` (expected output captured with cscript and the real COM component) - or "none"

## Summary

| Members (MSDN) | Implemented | Partial | Not implemented | Not applicable | Coverage |
|---|---|---|---|---|---|
| n | n | n | n | n | n% |

Coverage = (implemented + partial / 2) / (members - not applicable). Basis: <all members of the MSDN object model / for large object models (Office): the members that the documentation lists for the objects below>.

## <Object name> object

| Member | Kind | Status | Parity test | Notes |
|---|---|---|---|---|
| Name | Property / Method / Event / Collection | Implemented / Partial / Not implemented / Not applicable | yes / no | what differs, what is missing |

(one section per object of the object model: e.g. FileSystemObject, File, Folder, Drive, TextStream ...)

## Known differences

- <behaviour that differs from the real component, with the issue number if there is one>
