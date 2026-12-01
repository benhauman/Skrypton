# ADODB.Command - coverage

**Microsoft documentation:** https://learn.microsoft.com/en-us/sql/ado/reference/ado-api/command-object-properties-methods-and-events (Parameters: https://learn.microsoft.com/en-us/sql/ado/reference/ado-api/parameters-collection-ado, Parameter: https://learn.microsoft.com/en-us/sql/ado/reference/ado-api/parameter-object)
**Implementation:** `src/Skrypton/RuntimeSupport/Components/ADODB/ScriptonADODB.cs` (`ScriptonADODBCommand`, `ScriptonADODBParameters`, `ScriptonADODBParameter`)
**Parity tests:** `ComParity_WScriptShellScriptletWmiAdodbTypeNames.vbs` (TypeName and VarType only; expected output captured with cscript and the real COM component). No parity test for the members: a parity test would need a database.

## Summary

| Members (MSDN) | Implemented | Partial | Not implemented | Not applicable | Coverage |
|---|---|---|---|---|---|
| 30 | 14 | 2 | 14 | 0 | 50% |

Coverage = (implemented + partial / 2) / (members - not applicable). Basis: all properties, collections and methods that the MSDN pages list for the Command object (no events), the Parameters collection and the Parameter object.

## Command object

| Member | Kind | Status | Parity test | Notes |
|---|---|---|---|---|
| ActiveConnection | Property | Implemented | no | Set to a Connection shares it; a connection string (or a Connection without Set, issue #177) opens a new connection. |
| CommandStream | Property | Not implemented | no | |
| CommandText | Property | Implemented | no | |
| CommandTimeout | Property | Implemented | no | Default 30. |
| CommandType | Property | Partial | no | Only adCmdStoredProc (4) changes behaviour; every other value is run as text (adCmdTable is not turned into SELECT * FROM). |
| Dialect | Property | Not implemented | no | |
| Name | Property | Not implemented | no | |
| NamedParameters | Property | Not implemented | no | |
| Parameters | Collection | Implemented | no | Default member: `cmd(0)`, `cmd("name")`. |
| Prepared | Property | Not implemented | no | |
| Properties | Collection | Not implemented | no | |
| State | Property | Not implemented | no | |
| Cancel | Method | Not implemented | no | |
| CreateParameter | Method | Implemented | no | Name, Type, Direction, Size, Value. |
| Execute | Method | Partial | no | Returns a static read-only Recordset, sets RecordsAffected, takes a Parameters array (input values in order), copies output/return values back. Of Options only adCmdStoredProc is used; adExecuteNoRecords and async options are ignored. |

## Parameters collection

| Member | Kind | Status | Parity test | Notes |
|---|---|---|---|---|
| Count | Property | Implemented | no | |
| Item | Property | Implemented | no | Default member. By 0-based index or name (case-insensitive). For Each works. |
| Append | Method | Implemented | no | Only Parameter objects from CreateParameter. |
| Delete | Method | Implemented | no | |
| Refresh | Method | Not implemented | no | No provider parameter discovery. |

## Parameter object

| Member | Kind | Status | Parity test | Notes |
|---|---|---|---|---|
| Attributes | Property | Not implemented | no | |
| Direction | Property | Implemented | no | 1 input (default), 2 output, 3 input/output, 4 return value. |
| Name | Property | Implemented | no | |
| NumericScale | Property | Not implemented | no | |
| Precision | Property | Not implemented | no | |
| Properties | Collection | Not implemented | no | |
| Size | Property | Implemented | no | |
| Type | Property | Implemented | no | DataTypeEnum mapped to DbType (integers, floats, currency, decimal, boolean, GUID, dates, strings, binary); unmapped values are left to the provider. |
| Value | Property | Implemented | no | Default member. Empty/Nothing is sent as NULL. |
| AppendChunk | Method | Not implemented | no | |

## Known differences

- Errors are .NET exceptions with Skrypton messages, not the ADO error numbers.
- A placeholder `?` in CommandText is passed to the provider as is; parameter binding depends on the host provider (OLE DB on Windows).
