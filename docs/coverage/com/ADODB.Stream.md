# ADODB.Stream - coverage

**Microsoft documentation:** https://learn.microsoft.com/en-us/sql/ado/reference/ado-api/stream-object-properties-methods-and-events
**Implementation:** `src/Skrypton/RuntimeSupport/Components/ADODB/ScriptonADODB.cs` (`ScriptonADODBStream`)
**Parity tests:** `ComParity_ADODBStreamCommandConnection.vbs`, `ComParity_ADODBSaveOpen.vbs`, `ComParity_ByteFunctions.vbs`, `ComParity_FileSystemObjectEncodings.vbs`, `ComParity_Msxml2BinaryData.vbs`, `ComParity_WScriptShellScriptletWmiAdodbTypeNames.vbs` (expected output captured with cscript and the real COM component), `tests/Skrypton.Windows.Tests/Adodb.vbs` (live with cscript)

## Summary

| Members (MSDN) | Implemented | Partial | Not implemented | Not applicable | Coverage |
|---|---|---|---|---|---|
| 22 | 10 | 3 | 9 | 0 | 52% |

Coverage = (implemented + partial / 2) / (members - not applicable). Basis: all properties and methods that the MSDN "Stream Object Properties, Methods, and Events" page lists (no events).

## Stream object

The stream is an in-memory buffer. LoadFromFile / SaveToFile use the host `IHostFileSystemHostService` (or the process file system).

| Member | Kind | Status | Parity test | Notes |
|---|---|---|---|---|
| Charset | Property | Implemented | yes | Default "Unicode"; only at position 0 (3219), an unknown name 3219. |
| EOS | Property | Implemented | yes |  |
| LineSeparator | Property | Implemented | yes | adCRLF (default), adLF, adCR. |
| Mode | Property | Implemented | yes | Kept; only while closed (3705). |
| Position | Property | Implemented | yes |  |
| Size | Property | Implemented | yes | Closed 3704. |
| State | Property | Implemented | yes | 0 / 1. |
| Type | Property | Implemented | yes | adTypeText (default) / adTypeBinary; while open only at position 0 (3219). |
| Cancel | Method | Implemented | yes | In memory: nothing runs. |
| Close | Method | Implemented | yes | Closed 3704. |
| CopyTo | Method | Implemented | yes | The bytes (or characters of a text stream) from the position to another Stream. |
| Flush | Method | Implemented | yes |  |
| LoadFromFile | Method | Implemented | no | Through the host's IHostFileSystemHostService. |
| Open | Method | Implemented | yes | In memory (a URL or a Record as source is not opened). |
| Read | Method | Implemented | yes | Returns a Byte array; NumBytes or all (adReadAll). |
| ReadText | Method | Implemented | yes | adReadAll, adReadLine (with LineSeparator) or a number of characters. |
| SaveToFile | Method | Implemented | no | adSaveCreateNotExist / adSaveCreateOverWrite. |
| SetEOS | Method | Implemented | yes |  |
| SkipLine | Method | Implemented | yes |  |
| Stat | Method | Implemented | yes |  |
| Write | Method | Implemented | no | Byte array only. |
| WriteText | Method | Implemented | yes | adWriteChar / adWriteLine (LineSeparator). |

## Known differences

- The stream is in memory: Open of a URL or of a Record is not supported; LoadFromFile / SaveToFile go through the host's IHostFileSystemHostService.
