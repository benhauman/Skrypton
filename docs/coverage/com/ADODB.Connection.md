# ADODB.Connection - coverage

**Microsoft documentation:** https://learn.microsoft.com/en-us/sql/ado/reference/ado-api/connection-object-properties-methods-and-events
**Implementation:** `src/Skrypton/RuntimeSupport/Components/ADODB/ScriptonADODB.cs` (`ScriptonADODBConnection`), `src/Skrypton/RuntimeSupport/Components/ADODB/IHostDatabaseConnectionFactoryHostService.cs`, `src/Skrypton.Windows/WindowsHostOleDbConnectionFactoryHostService.cs` (OLE DB provider connections on Windows)
**Parity tests:** `ComParity_WScriptShellScriptletWmiAdodbTypeNames.vbs` (TypeName only; expected output captured with cscript and the real COM component). No parity test for the members: a parity test would need a database.

## Summary

| Members (MSDN) | Implemented | Partial | Not implemented | Not applicable | Coverage |
|---|---|---|---|---|---|
| 30 | 6 | 4 | 20 | 0 | 27% |

Coverage = (implemented + partial / 2) / (members - not applicable). Basis: all properties, collections, methods and events that the MSDN "Connection Object Properties, Methods, and Events" page lists.

## Connection object

| Member | Kind | Status | Parity test | Notes |
|---|---|---|---|---|
| Attributes | Property | Not implemented | no | |
| CommandTimeout | Property | Implemented | no | Default 30. Used by Execute and Recordset.Open. |
| ConnectionString | Property | Implemented | no | Default member (`cmd.ActiveConnection = cn` without Set gives the string, issue #177). |
| ConnectionTimeout | Property | Partial | no | Stored (default 15), not passed to the provider. |
| CursorLocation | Property | Not implemented | no | |
| DefaultDatabase | Property | Not implemented | no | |
| Errors | Collection | Not implemented | no | Provider errors are raised as script errors; no Errors collection. |
| IsolationLevel | Property | Not implemented | no | |
| Mode | Property | Not implemented | no | |
| Properties | Collection | Not implemented | no | |
| Provider | Property | Not implemented | no | Provider is only read from the connection string (Windows host: OLE DB, default MSDASQL). |
| State | Property | Implemented | no | 0 (adStateClosed) or 1 (adStateOpen). |
| Version | Property | Not implemented | no | |
| BeginTrans | Method | Partial | no | Local transaction of the connection, returns 1. Nested transactions raise an error. Not enlisted in a host TransactionScope (issue #99). |
| CommitTrans | Method | Implemented | no | |
| RollbackTrans | Method | Implemented | no | |
| Cancel | Method | Not implemented | no | |
| Close | Method | Implemented | no | Disposes an open transaction. |
| Execute | Method | Partial | no | Returns a static read-only Recordset (closed if no rows), RecordsAffected is set. Of Options only adCmdStoredProc (4) is used; adCmdTable, adExecuteNoRecords, async options are ignored. |
| Open | Method | Partial | no | Needs a host `IHostDatabaseConnectionFactoryHostService` (no default; Windows host uses OLE DB). Options (adAsyncConnect) ignored. Opening an open connection raises an error. |
| OpenSchema | Method | Not implemented | no | |
| BeginTransComplete | Event | Not implemented | no | Events need an event sink (WScript.CreateObject with a prefix); Skrypton does not connect COM events yet. |
| CommitTransComplete | Event | Not implemented | no | See BeginTransComplete. |
| RollbackTransComplete | Event | Not implemented | no | See BeginTransComplete. |
| ConnectComplete | Event | Not implemented | no | See BeginTransComplete. |
| Disconnect | Event | Not implemented | no | See BeginTransComplete. |
| ExecuteComplete | Event | Not implemented | no | See BeginTransComplete. |
| InfoMessage | Event | Not implemented | no | See BeginTransComplete. |
| WillConnect | Event | Not implemented | no | See BeginTransComplete. |
| WillExecute | Event | Not implemented | no | See BeginTransComplete. |

## Known differences

- Errors are .NET exceptions with Skrypton messages (for example "the connection is not open"), not the ADO error numbers (3704, 3709, ...) and provider descriptions.
- Without a host database connection factory, Open fails; there is no built-in provider in the portable core.
- The connection is opened outside an ambient System.Transactions transaction, as Windows ADO does (issue #99).
