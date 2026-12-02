# ADODB.Command - coverage

**Microsoft documentation:** https://learn.microsoft.com/en-us/sql/ado/reference/ado-api/command-object-properties-methods-and-events (Parameters: https://learn.microsoft.com/en-us/sql/ado/reference/ado-api/parameters-collection-ado, Parameter: https://learn.microsoft.com/en-us/sql/ado/reference/ado-api/parameter-object)
**Implementation:** `src/Skrypton/RuntimeSupport/Components/ADODB/ScriptonADODB.cs` (`ScriptonADODBCommand`, `ScriptonADODBParameters`, `ScriptonADODBParameter`), `ScriptonADODBShared.cs`
**Parity tests:** `ComParity_ADODBRecordset.vbs` (a disconnected recordset: AddNew / Update / CancelUpdate / Delete, Move, bookmarks, Sort, Filter, Find, GetRows, GetString, pages, Clone, the errors), `ComParity_ADODBSaveOpen.vbs` (Save / Open of a file or a Stream), `ComParity_ADODBStreamCommandConnection.vbs` (Stream, Command and Connection without a database) (expected output captured with cscript), `tests/Skrypton.Windows.Tests/Adodb.vbs` (live with cscript: the OLE DB providers of the machine), `ScriptonADODBWriteBackTests` (the write-back to a database: unit tests on the test database), `ComParity_WScriptShellScriptletWmiAdodbTypeNames.vbs`

## Summary

| Members (MSDN) | Implemented | Partial | Not implemented | Not applicable | Coverage |
|---|---|---|---|---|---|
| 30 | 14 | 2 | 14 | 0 | 50% |

Coverage = (implemented + partial / 2) / (members - not applicable). Basis: all properties, collections and methods that the MSDN pages list for the Command object (no events), the Parameters collection and the Parameter object.

## Command object

| Member | Kind | Status | Parity test | Notes |
|---|---|---|---|---|
| ActiveConnection | Property | Implemented | yes | A Connection or a connection string (issue #177); Nothing until set. |
| CommandStream | Property | Implemented | no | A Stream with the command text (instead of CommandText). |
| CommandText | Property | Implemented | no |  |
| CommandTimeout | Property | Implemented | no | Default 30. |
| CommandType | Property | Implemented | yes | adCmdText, adCmdTable (SELECT * FROM), adCmdStoredProc, adCmdUnknown (default); other values 3001. |
| Dialect | Property | Implemented | yes | Kept (DBGUID_DEFAULT). |
| Name | Property | Implemented | yes |  |
| NamedParameters | Property | Implemented | yes | Kept. |
| Parameters | Collection | Implemented | yes | Default member. |
| Prepared | Property | Implemented | yes | Kept (the provider prepares as it does). |
| Properties | Collection | Implemented | yes | Command Time Out, Preserve on Abort; with a connection of ADsDSOObject also the search properties of ADSI (Page size, SearchScope, Timeout, Size Limit, Sort On, Cache Results, Chase referrals ..: kept, see ADODB.Connection.md). |
| State | Property | Implemented | yes | 0, 4 (adStateExecuting) while Execute runs. |
| Cancel | Method | Implemented | yes | Cancels the command that runs. |
| CreateParameter | Method | Implemented | no | Name, Type, Direction, Size, Value. |
| Execute | Method | Implemented | no | Returns a Recordset; Parameters (an array of input values), RecordsAffected, output / return values; without an open connection 3709. |

## Parameters collection

| Member | Kind | Status | Parity test | Notes |
|---|---|---|---|---|
| Count | Property | Implemented | no |  |
| Item | Property | Implemented | no | Default member; by name or index; unknown 3265. |
| Append | Method | Implemented | no | A Parameter of CreateParameter; another object 3001. |
| Delete | Method | Implemented | no |  |
| Refresh | Method | Implemented | yes | The parameters that were appended (the provider is not asked). |

## Parameter object

| Member | Kind | Status | Parity test | Notes |
|---|---|---|---|---|
| Attributes | Property | Implemented | yes | adParamSigned, adParamNullable, adParamLong. |
| Direction | Property | Implemented | no | 1 input (default), 2 output, 3 input/output, 4 return value. |
| Name | Property | Implemented | no |  |
| NumericScale | Property | Implemented | yes | A Byte; passed to the provider. |
| Precision | Property | Implemented | yes | A Byte; passed to the provider. |
| Properties | Collection | Implemented | yes | None (as most providers). |
| Size | Property | Implemented | no |  |
| Type | Property | Implemented | no | DataTypeEnum mapped to DbType (integers, floats, currency, decimal, boolean, GUID, dates, strings, binary); unmapped values are left to the provider. |
| Value | Property | Implemented | no | Default member. |
| AppendChunk | Method | Implemented | yes | A long parameter (adParamLong); another one 3219. |

## Known differences

- Parameters.Refresh does not ask the provider for the parameters of a stored procedure.
- Prepared, NamedParameters and Dialect are kept; the provider prepares as it does.
