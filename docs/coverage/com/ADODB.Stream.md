# ADODB.Stream - coverage

**Microsoft documentation:** https://learn.microsoft.com/en-us/sql/ado/reference/ado-api/stream-object-properties-methods-and-events
**Implementation:** `src/Skrypton/RuntimeSupport/Components/ADODB/ScriptonADODB.cs` (`ScriptonADODBStream`)
**Parity tests:** `ComParity_ByteFunctions.vbs`, `ComParity_FileSystemObjectEncodings.vbs`, `ComParity_Msxml2BinaryData.vbs`, `ComParity_WScriptShellScriptletWmiAdodbTypeNames.vbs` (expected output captured with cscript and the real COM component)

## Summary

| Members (MSDN) | Implemented | Partial | Not implemented | Not applicable | Coverage |
|---|---|---|---|---|---|
| 22 | 10 | 3 | 9 | 0 | 52% |

Coverage = (implemented + partial / 2) / (members - not applicable). Basis: all properties and methods that the MSDN "Stream Object Properties, Methods, and Events" page lists (no events).

## Stream object

The stream is an in-memory buffer. LoadFromFile / SaveToFile use the host `IHostFileSystemHostService` (or the process file system).

| Member | Kind | Status | Parity test | Notes |
|---|---|---|---|---|
| Charset | Property | Implemented | yes | Default "Unicode". Any .NET encoding name (utf-8, us-ascii, iso-8859-1, ...). |
| EOS | Property | Implemented | no | |
| LineSeparator | Property | Not implemented | no | WriteText with adWriteLine always appends CR LF. |
| Mode | Property | Not implemented | no | |
| Position | Property | Implemented | yes | |
| Size | Property | Implemented | no | |
| State | Property | Not implemented | no | |
| Type | Property | Partial | yes | 1 binary, 2 text (default). The value is not enforced: Read/Write work in text mode and ReadText/WriteText in binary mode (ADO raises an error). |
| Cancel | Method | Not implemented | no | |
| Close | Method | Implemented | yes | |
| CopyTo | Method | Not implemented | no | |
| Flush | Method | Not implemented | no | |
| LoadFromFile | Method | Implemented | yes | Replaces the content, Position 0. |
| Open | Method | Partial | yes | Always opens an empty in-memory stream. Source (URL / Record), Mode, Options, UserName, Password are ignored. |
| Read | Method | Implemented | yes | Returns a Byte array; NumBytes or all (adReadAll). |
| ReadText | Method | Partial | no | NumChars or all; adReadLine (-2) reads all instead of one line. Skips the BOM at the start. |
| SaveToFile | Method | Implemented | yes | adSaveCreateNotExist (1), adSaveCreateOverWrite (2). |
| SetEOS | Method | Not implemented | no | |
| SkipLine | Method | Not implemented | no | |
| Stat | Method | Not implemented | no | |
| Write | Method | Implemented | no | Byte array only. |
| WriteText | Method | Implemented | yes | adWriteLine (1) appends CR LF. Writes the BOM first for UTF-8 and Unicode, as ADO. |

## Known differences

- Errors are .NET exceptions with Skrypton messages, not the ADO error numbers (for example 3704 on a closed stream).
- Changing Type or Charset does not require Position 0, as ADO does.
