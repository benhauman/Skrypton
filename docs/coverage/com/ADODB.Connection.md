# ADODB.Connection - coverage

**Microsoft documentation:** https://learn.microsoft.com/en-us/sql/ado/reference/ado-api/connection-object-properties-methods-and-events
**Implementation:** `src/Skrypton/RuntimeSupport/Components/ADODB/ScriptonADODB.cs` (`ScriptonADODBConnection`), `ScriptonADODBShared.cs` (Errors, Properties, the errors of ADO), `src/Skrypton/RuntimeSupport/Components/ADODB/IHostDatabaseConnectionFactoryHostService.cs`
**Parity tests:** `ComParity_ADODBRecordset.vbs` (a disconnected recordset: AddNew / Update / CancelUpdate / Delete, Move, bookmarks, Sort, Filter, Find, GetRows, GetString, pages, Clone, the errors), `ComParity_ADODBSaveOpen.vbs` (Save / Open of a file or a Stream), `ComParity_ADODBStreamCommandConnection.vbs` (Stream, Command and Connection without a database) (expected output captured with cscript), `tests/Skrypton.Windows.Tests/Adodb.vbs` (live with cscript: the OLE DB providers of the machine), `ScriptonADODBWriteBackTests` (the write-back to a database: unit tests on the test database), `ComParity_WScriptShellScriptletWmiAdodbTypeNames.vbs`

## Summary

| Members (MSDN) | Implemented | Partial | Not implemented | Not applicable | Coverage |
|---|---|---|---|---|---|
| 30 | 30 | 0 | 0 | 0 | 100.0% |

Coverage = (implemented + partial / 2) / (members - not applicable). Basis: all properties, collections, methods and events that the MSDN "Connection Object Properties, Methods, and Events" page lists.

## Connection object

| Member | Kind | Status | Parity test | Notes |
|---|---|---|---|---|
| Attributes | Property | Implemented | yes | Kept. |
| CommandTimeout | Property | Implemented | no | Default 30. Used by Execute and Recordset.Open. |
| ConnectionString | Property | Implemented | no | Default member (`cmd.ActiveConnection = cn` without Set gives the string, issue #177). |
| ConnectionTimeout | Property | Implemented | no | Kept (default 15); the host creates the connection. |
| CursorLocation | Property | Implemented | yes | Kept (default adUseServer, 2). |
| DefaultDatabase | Property | Implemented | no | The database of the open connection (ChangeDatabase); closed 3704. |
| Errors | Collection | Implemented | yes | The error of the provider of an Open that failed (Count, Item, Clear, Refresh). |
| IsolationLevel | Property | Implemented | yes | Default adXactReadCommitted; BeginTrans uses it. |
| Mode | Property | Implemented | yes | Kept; only while closed (3705). |
| Properties | Collection | Implemented | no | Data Source, Initial Catalog, Connect Timeout, Provider Name, DBMS Version (fewer than a provider has). ADsDSOObject also User ID, Password, Encrypt Password, ADSI Flag (settable before Open). |
| Provider | Property | Implemented | yes | From the connection string (MSDASQL by default); only while closed. |
| State | Property | Implemented | yes | 0 (adStateClosed) or 1 (adStateOpen). |
| Version | Property | Implemented | yes | "10.0". |
| BeginTrans | Method | Implemented | no | Local transaction of the connection with IsolationLevel, returns 1. Nested transactions raise an error. Not enlisted in a host TransactionScope (issue #99). |
| CommitTrans | Method | Implemented | no |  |
| RollbackTrans | Method | Implemented | no |  |
| Cancel | Method | Implemented | no | Cancels the statement that runs. |
| Close | Method | Implemented | yes | Disposes an open transaction; closed 3704. |
| Execute | Method | Implemented | no | Returns a Recordset (closed if no rows), RecordsAffected is set; Options adCmdStoredProc (4). |
| Open | Method | Implemented | yes | ADsDSOObject (ADSI): Open "Active Directory Provider" or "Provider=ADsDSOObject;" - the connection string afterwards as ADO reports it ("Provider=ADsDSOObject;Encrypt Password=False;Data Source=..;Mode=Read;Bind Flags=0;ADSI Flag=-2147483648;"), see LDAP.RootDSE.md. Through the host's IHostDatabaseConnectionFactoryHostService (Windows host: OLE DB); a provider that cannot be found 3706. |
| OpenSchema | Method | Implemented | no | adSchemaCatalogs, Columns, Indexes, Procedures, Tables, Views as a Recordset (DbConnection.GetSchema); others 3251. |
| BeginTransComplete | Event | Implemented | no | TransactionLevel 1. |
| CommitTransComplete | Event | Implemented | no |  |
| RollbackTransComplete | Event | Implemented | no |  |
| ConnectComplete | Event | Implemented | no | After Open: pError Nothing, or the Error of the provider with adStatusErrorsOccurred. |
| Disconnect | Event | Implemented | no | At Close. |
| ExecuteComplete | Event | Implemented | no | After them, with the Recordset. |
| InfoMessage | Event | Implemented | no | The informational messages of the database (eg. PRINT) when the host's database factory reports them (IHostDatabaseInfoMessages; Skrypton.Windows: OleDbConnection.InfoMessage). |
| WillConnect | Event | Implemented | yes | Before Open (also when the provider cannot be found: then no ConnectComplete, as ADO). |
| WillExecute | Event | Implemented | no | Before Execute, Command.Execute (pCommand) and Recordset.Open (pRecordset). |

## Known differences

- ADsDSOObject: the queries of the directory (LDAP and SQL dialect) run on the OLE DB provider of Windows; the search properties of a command (Page Size, SearchScope, Timeout, Sort On, Cache Results ..) are kept but not passed to it (.NET's OLE DB cannot set them): a query returns at most the MaxPageSize of the server (1000 by default) records, Sort On does not sort, Cache Results False does not make the Recordset forward-only.
- Without a host database connection factory, Open fails; there is no built-in provider in the portable core.
- The connection is opened outside an ambient System.Transactions transaction, as Windows ADO does (issue #99).
- Errors of the provider (after Open) are those of the .NET provider (number, description).
- Events reach a script through WScript.CreateObject(ProgID, Prefix) (Skrypton.Windows); setting adStatus in a handler does not cancel the operation (as ADO from VBScript).
