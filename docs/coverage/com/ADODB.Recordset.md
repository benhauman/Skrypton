# ADODB.Recordset - coverage

**Microsoft documentation:** https://learn.microsoft.com/en-us/sql/ado/reference/ado-api/recordset-object-properties-methods-and-events (Fields: https://learn.microsoft.com/en-us/sql/ado/reference/ado-api/fields-collection-ado, Field: https://learn.microsoft.com/en-us/sql/ado/reference/ado-api/field-object)
**Implementation:** `src/Skrypton/RuntimeSupport/Components/ADODB/ScriptonADODB.cs` (`ScriptonADODBRecordset`, `ScriptonADODBFields`, `ScriptonADODBField`)
**Parity tests:** `ComParity_WScriptShellScriptletWmiAdodbTypeNames.vbs` (TypeName and VarType only; expected output captured with cscript and the real COM component). No parity test for the members: a parity test would need a database.

## Summary

| Members (MSDN) | Implemented | Partial | Not implemented | Not applicable | Coverage |
|---|---|---|---|---|---|
| 87 | 13 | 3 | 68 | 3 | 17% |

Coverage = (implemented + partial / 2) / (members - not applicable). Basis: all properties, collections, methods and events that the MSDN pages list for the Recordset object (BOF/EOF and the four Move methods counted one by one), the Fields collection and the Field object.

## Recordset object

The Recordset reads all rows when it is opened and navigates them in memory: it behaves like adOpenStatic / adLockReadOnly.

| Member | Kind | Status | Parity test | Notes |
|---|---|---|---|---|
| AbsolutePage | Property | Not implemented | no | |
| AbsolutePosition | Property | Partial | no | Read-only (1-based). At EOF it gives RecordCount + 1, not adPosEOF (-3). Cannot be set. |
| ActiveCommand | Property | Not implemented | no | |
| ActiveConnection | Property | Not implemented | no | Only as the argument of Open. |
| BOF | Property | Implemented | no | Error when the recordset is closed. |
| EOF | Property | Implemented | no | Error when the recordset is closed. |
| Bookmark | Property | Not implemented | no | |
| CacheSize | Property | Not implemented | no | |
| CursorLocation | Property | Not implemented | no | |
| CursorType | Property | Not implemented | no | Open ignores the CursorType argument. |
| DataMember | Property | Not applicable | no | Data binding of VB/data consumers; not usable from VBScript. |
| DataSource | Property | Not applicable | no | Needs a data-binding (IDataSource) object; not usable from VBScript. |
| EditMode | Property | Not implemented | no | |
| Fields | Collection | Implemented | no | Default member: `rs("name")`, `rs(0)`, `rs.Fields("name")`. |
| Filter | Property | Not implemented | no | |
| Index | Property | Not implemented | no | |
| LockType | Property | Not implemented | no | Open ignores the LockType argument; always read-only. |
| MarshalOptions | Property | Not implemented | no | |
| MaxRecords | Property | Not implemented | no | |
| PageCount | Property | Not implemented | no | |
| PageSize | Property | Not implemented | no | |
| Properties | Collection | Not implemented | no | |
| RecordCount | Property | Implemented | no | Real count (static cursor), never -1. |
| Sort | Property | Not implemented | no | |
| Source | Property | Not implemented | no | |
| State | Property | Implemented | no | 0 or 1. |
| Status | Property | Not implemented | no | |
| StayInSync | Property | Not implemented | no | |
| AddNew | Method | Not implemented | no | Recordset is read-only. |
| Cancel | Method | Not implemented | no | |
| CancelBatch | Method | Not implemented | no | |
| CancelUpdate | Method | Not implemented | no | |
| Clone | Method | Not implemented | no | |
| Close | Method | Implemented | no | Error when already closed. |
| CompareBookmarks | Method | Not implemented | no | |
| Delete | Method | Not implemented | no | |
| Find | Method | Not implemented | no | |
| GetRows | Method | Not implemented | no | |
| GetString | Method | Not implemented | no | |
| Move | Method | Not implemented | no | |
| MoveFirst | Method | Implemented | no | |
| MoveLast | Method | Implemented | no | |
| MoveNext | Method | Implemented | no | Error at EOF. |
| MovePrevious | Method | Implemented | no | Error at BOF. |
| NextRecordset | Method | Not implemented | no | Only the first result set is read. |
| Open | Method | Partial | no | Source must be an SQL text (not a Command object or table name); ActiveConnection a Connection or a connection string. CursorType and LockType ignored; of Options only adCmdStoredProc (4) is used. |
| Requery | Method | Not implemented | no | |
| Resync | Method | Not implemented | no | |
| Save | Method | Not implemented | no | |
| Seek | Method | Not implemented | no | |
| Supports | Method | Not implemented | no | |
| Update | Method | Not implemented | no | Recordset is read-only. |
| UpdateBatch | Method | Not implemented | no | |
| EndOfRecordset | Event | Not implemented | no | Events need an event sink (WScript.CreateObject with a prefix); Skrypton does not connect COM events yet. |
| FetchComplete | Event | Not implemented | no | See EndOfRecordset. |
| FetchProgress | Event | Not implemented | no | See EndOfRecordset. |
| WillChangeField | Event | Not implemented | no | See EndOfRecordset. |
| FieldChangeComplete | Event | Not implemented | no | See EndOfRecordset. |
| WillChangeRecord | Event | Not implemented | no | See EndOfRecordset. |
| RecordChangeComplete | Event | Not implemented | no | See EndOfRecordset. |
| WillChangeRecordset | Event | Not implemented | no | See EndOfRecordset. |
| RecordsetChangeComplete | Event | Not implemented | no | See EndOfRecordset. |
| WillMove | Event | Not implemented | no | See EndOfRecordset. |
| MoveComplete | Event | Not implemented | no | See EndOfRecordset. |

## Fields collection

| Member | Kind | Status | Parity test | Notes |
|---|---|---|---|---|
| Count | Property | Implemented | no | |
| Item | Property | Implemented | no | Default member. By name (case-insensitive) or 0-based index. For Each works. |
| Append | Method | Not implemented | no | |
| CancelUpdate | Method | Not implemented | no | |
| Delete | Method | Not implemented | no | |
| Refresh | Method | Not implemented | no | |
| Resync | Method | Not implemented | no | |
| Update | Method | Not implemented | no | |

## Field object

| Member | Kind | Status | Parity test | Notes |
|---|---|---|---|---|
| ActualSize | Property | Not implemented | no | |
| Attributes | Property | Not implemented | no | |
| DataFormat | Property | Not applicable | no | Needs a StdDataFormat object (VB data binding). |
| DefinedSize | Property | Not implemented | no | |
| Name | Property | Implemented | no | |
| NumericScale | Property | Not implemented | no | |
| OriginalValue | Property | Not implemented | no | |
| Precision | Property | Not implemented | no | |
| Properties | Collection | Not implemented | no | |
| Status | Property | Not implemented | no | |
| Type | Property | Not implemented | no | |
| UnderlyingValue | Property | Not implemented | no | |
| Value | Property | Partial | no | Default member, read-only (database NULL is Null). Cannot be assigned. Error at BOF/EOF. |
| AppendChunk | Method | Not implemented | no | |
| GetChunk | Method | Not implemented | no | |

## Known differences

- Errors are .NET exceptions with Skrypton messages, not the ADO error numbers (3021, 3265, 3704, ...).
- A missing field name raises an error that lists the existing fields (ADO: 3265 "Item cannot be found").
- `Set rs = CreateObject("ADODB.Recordset")` then Open works; a Recordset from Connection.Execute of a statement without rows is closed, as with ADO.
