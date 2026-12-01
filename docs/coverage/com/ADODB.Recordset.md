# ADODB.Recordset - coverage

**Microsoft documentation:** https://learn.microsoft.com/en-us/sql/ado/reference/ado-api/recordset-object-properties-methods-and-events (Fields: https://learn.microsoft.com/en-us/sql/ado/reference/ado-api/fields-collection-ado, Field: https://learn.microsoft.com/en-us/sql/ado/reference/ado-api/field-object)
**Implementation:** `src/Skrypton/RuntimeSupport/Components/ADODB/ScriptonADODBRecordset.cs` (`ScriptonADODBRecordset`, `ScriptonADODBFields`, `ScriptonADODBField`, the criteria of Filter / Find, the XML of Save), `ScriptonADODBShared.cs` (the errors of ADO, Properties)
**Parity tests:** `ComParity_ADODBRecordset.vbs` (a disconnected recordset: AddNew / Update / CancelUpdate / Delete, Move, bookmarks, Sort, Filter, Find, GetRows, GetString, pages, Clone, the errors), `ComParity_ADODBSaveOpen.vbs` (Save / Open of a file or a Stream), `ComParity_ADODBStreamCommandConnection.vbs` (Stream, Command and Connection without a database) (expected output captured with cscript), `tests/Skrypton.Windows.Tests/Adodb.vbs` (live with cscript: the OLE DB providers of the machine), `ScriptonADODBWriteBackTests` (the write-back to a database: unit tests on the test database), `ComParity_WScriptShellScriptletWmiAdodbTypeNames.vbs`

## Summary

| Members (MSDN) | Implemented | Partial | Not implemented | Not applicable | Coverage |
|---|---|---|---|---|---|
| 87 | 87 | 0 | 0 | 0 | 100.0% |

Coverage = (implemented + partial / 2) / (members - not applicable). Basis: all properties, collections, methods and events that the MSDN pages list for the Recordset object (BOF/EOF and the four Move methods counted one by one), the Fields collection and the Field object.

## Recordset object

The Recordset reads all rows when it is opened and navigates them in memory: it behaves like adOpenStatic / adLockReadOnly.

| Member | Kind | Status | Parity test | Notes |
|---|---|---|---|---|
| AbsolutePage | Property | Implemented | yes | With PageSize; -1 / -2 / -3 without a current record (as ADO). |
| AbsolutePosition | Property | Implemented | yes | 1-based, -1 / -2 (BOF) / -3 (EOF); setting it beyond the last record is EOF, 0 is error 3001. |
| ActiveCommand | Property | Implemented | no | The Command that Open used; Nothing otherwise. |
| ActiveConnection | Property | Implemented | yes | The Connection of a recordset of a database; Nothing for a disconnected one. |
| BOF | Property | Implemented | yes | Error when the recordset is closed. |
| EOF | Property | Implemented | yes | Error when the recordset is closed. |
| Bookmark | Property | Implemented | yes | A Double; without a current record 3021, an unknown one 3001. |
| CacheSize | Property | Implemented | yes | Kept (all rows are in memory). |
| CursorLocation | Property | Implemented | yes | Kept; a disconnected recordset is adUseClient (3). Only while closed (3705). |
| CursorType | Property | Implemented | yes | Kept (the rows are in memory: a static client cursor). Only while closed. |
| DataMember | Property | Implemented | yes | Kept (data binding of controls). |
| DataSource | Property | Implemented | yes | Kept (data binding of controls). |
| EditMode | Property | Implemented | yes | 0 / 1 / 2 / 4; with adLockBatchOptimistic the pending state of a record; without a current record 3021. |
| Fields | Collection | Implemented | yes | Default member (rs("name")). |
| Filter | Property | Implemented | yes | Criteria (= <> < > <= >= LIKE with * or %, AND / OR, parentheses, 'text', #date#, NULL) or 0 / 1 (adFilterPendingRecords); invalid criteria 3001. |
| Index | Property | Implemented | yes | As ADO's cursor engine: setting it is 3251 (no index). |
| LockType | Property | Implemented | yes | adLockReadOnly (1) by default: a recordset of a database is not updatable then (3251). Only while closed. |
| MarshalOptions | Property | Implemented | yes | Kept (no marshaling). |
| MaxRecords | Property | Implemented | no | The number of rows that Open reads (0: all). |
| PageCount | Property | Implemented | yes | With PageSize. |
| PageSize | Property | Implemented | yes | Default 10. |
| Properties | Collection | Implemented | yes | Unique Table, Update Criteria, Batch Size, Bookmarkable (none while closed). |
| RecordCount | Property | Implemented | yes | The records of the filter. |
| Sort | Property | Implemented | yes | "Field [ASC|DESC], .." (Null first). |
| Source | Property | Implemented | no | The SQL, the file of Open. |
| State | Property | Implemented | yes | 0 / 1. |
| Status | Property | Implemented | yes | RecordStatusEnum of the current record (adRecNew, adRecModified, adRecDBDeleted ..); without one 3021. |
| StayInSync | Property | Implemented | yes | Kept (no chapters). |
| AddNew | Method | Implemented | yes | The new record is in the recordset at once (its fields Empty); FieldList / Values add it at once. |
| Cancel | Method | Implemented | yes | The rows are read at Open: nothing runs. |
| CancelBatch | Method | Implemented | no | Undoes the pending changes of adLockBatchOptimistic. |
| CancelUpdate | Method | Implemented | yes | Undoes the edit; a record that is added (also a pending new record of a batch) is removed; without a current record 3021. |
| Clone | Method | Implemented | yes | The same rows, a position of its own. |
| Close | Method | Implemented | yes | A closed recordset is 3704. |
| CompareBookmarks | Method | Implemented | yes | 0 / 1 / 2 (4 not comparable); Empty is 3421. |
| Delete | Method | Implemented | yes | The record is no longer counted; its values are an error (0x80040E23) until the next move. |
| Find | Method | Implemented | yes | One criterion (as Filter), SkipRows, adSearchForward / adSearchBackward, Start; none: EOF / BOF. |
| GetRows | Method | Implemented | yes | A two-dimensional array (field, record); Rows, Start, Fields. |
| GetString | Method | Implemented | yes | adClipString with the delimiters and NullExpr (True is "-1", as ADO). |
| Move | Method | Implemented | yes | From the current record or a bookmark; beyond the records: EOF / BOF. |
| MoveFirst | Method | Implemented | yes |  |
| MoveLast | Method | Implemented | yes |  |
| MoveNext | Method | Implemented | yes | At EOF 3021; after Delete the record after the deleted one. |
| MovePrevious | Method | Implemented | yes | At BOF 3021. |
| NextRecordset | Method | Implemented | yes | The next result of the query (Nothing after the last); a recordset without a query 3251. |
| Open | Method | Implemented | yes | SQL with a Connection or a connection string, a Command, a file that Save wrote (adCmdFile) or a Stream, or nothing (the fields of Fields.Append: a disconnected recordset). |
| Requery | Method | Implemented | no | Runs the query again; a recordset without a query 3219. |
| Resync | Method | Implemented | yes | Requery for a recordset with key columns; otherwise 0x80004005 (as ADO's cursor engine without a key). |
| Save | Method | Implemented | yes | adPersistXML (adPersistADTG is written as XML too) to a file or a Stream; an existing file 58. |
| Seek | Method | Implemented | yes | As ADO's cursor engine: 3251 (no index). |
| Supports | Method | Implemented | yes | All but adIndex / adSeek; updating not for a read-only recordset of a database. |
| Update | Method | Implemented | yes | Saves the record (a field without a value is Null if it may be Null); a recordset of a database writes it to its base table (INSERT / UPDATE with the key or all original values; at UpdateBatch with adLockBatchOptimistic). |
| UpdateBatch | Method | Implemented | no | Writes the pending changes (INSERT / UPDATE / DELETE). |
| EndOfRecordset | Event | Implemented | yes | When a move reaches the end, at a Filter / Sort (all rows are read) and at AddNew at the end. |
| FetchComplete | Event | Implemented | no | As FetchProgress. |
| FetchProgress | Event | Implemented | no | With adAsyncFetch / adAsyncFetchNonBlocking: once, after the rows are read (they are read at Open). |
| WillChangeField | Event | Implemented | yes | cFields 1, Fields an array of the Field (Object()); not for the values of AddNew / Update. |
| FieldChangeComplete | Event | Implemented | yes | After the value is set. |
| WillChangeRecord | Event | Implemented | yes | adRsnAddNew, adRsnDelete, adRsnUpdate (a changed record, not one that AddNew added), adRsnUndoUpdate / adRsnUndoAddNew (CancelUpdate), adRsnFirstChange (the first change of a record read from the source). |
| RecordChangeComplete | Event | Implemented | yes | After it, as WillChangeRecord. |
| WillChangeRecordset | Event | Implemented | no | adRsnRequery (Requery), adRsnResynch (Resync). |
| RecordsetChangeComplete | Event | Implemented | yes | After them, and adRsnClose at Close (as ADO, without WillChangeRecordset). |
| WillMove | Event | Implemented | yes | adRsnMove (Open: adStatusCantDeny, Move, AbsolutePosition, Bookmark, Find), adRsnMoveFirst / Next / Previous / Last, adRsnRequery (Filter, Sort), adRsnAddNew. Setting adStatus does not cancel (as ADO from VBScript). |
| MoveComplete | Event | Implemented | yes | After each move, as WillMove. |

## Fields collection

| Member | Kind | Status | Parity test | Notes |
|---|---|---|---|---|
| Count | Property | Implemented | yes |  |
| Item | Property | Implemented | yes | Default member; by name or index; unknown 3265. |
| Append | Method | Implemented | yes | Name, Type, DefinedSize, Attrib before Open; when open 3219, an unknown type or name 3001. |
| CancelUpdate | Method | Implemented | yes | As Recordset.CancelUpdate. |
| Delete | Method | Implemented | yes | Before Open; unknown 3265. |
| Refresh | Method | Implemented | yes | The fields of the recordset. |
| Resync | Method | Implemented | yes | As Recordset.Resync. |
| Update | Method | Implemented | yes | As Recordset.Update. |

## Field object

| Member | Kind | Status | Parity test | Notes |
|---|---|---|---|---|
| ActualSize | Property | Implemented | yes | The length of a text or binary value, the size of a fixed type; 0 for Null. |
| Attributes | Property | Implemented | yes | As appended, with adFldUpdatable and adFldFixed (for the fixed types), as ADO. |
| DataFormat | Property | Implemented | yes | Kept (Nothing; data binding of controls). |
| DefinedSize | Property | Implemented | yes | As appended; the size of a fixed type. |
| Name | Property | Implemented | yes |  |
| NumericScale | Property | Implemented | yes |  |
| OriginalValue | Property | Implemented | no | The value as it was read (before the changes). |
| Precision | Property | Implemented | yes |  |
| Properties | Collection | Implemented | yes | BASECOLUMNNAME, KEYCOLUMN, ISAUTOINCREMENT. |
| Status | Property | Implemented | yes | adFieldOK, adFieldPendingChange, adFieldPendingInsert. |
| Type | Property | Implemented | yes | DataTypeEnum as appended or of the database column. |
| UnderlyingValue | Property | Implemented | no | As OriginalValue (the rows are not read again). |
| Value | Property | Implemented | yes | Default member; read and write (converted to the type: a value that cannot be converted 0x80040E21); a database NULL is Null, a field of a new record without a value Empty. |
| AppendChunk | Method | Implemented | no | Long fields (adFldLong); another field 3219. |
| GetChunk | Method | Implemented | no | Long fields (adFldLong); another field 3219. |

## Known differences

- All rows are in memory (a static client cursor, whatever CursorType and CursorLocation say); a recordset of a database reads its rows at Open.
- The write-back of a recordset of a database (Update, Delete, UpdateBatch) builds INSERT / UPDATE / DELETE for its base table (BaseTableName of the provider, or the table after FROM); a row is found by its key columns, or by all its original values. Joins and computed columns are not written back.
- Save writes the XML of adPersistXML also for adPersistADTG (Skrypton reads it again; Windows ADO expects its binary format then).
- Filter / Find compare text without case with the culture of the run (.NET); Index / Seek are not supported (3251, as ADO's cursor engine).
- Events reach a script through WScript.CreateObject(ProgID, Prefix) (Skrypton.Windows); setting adStatus in a handler does not cancel the operation (as ADO from VBScript).
- GetString / Filter / Sort format and compare text with the culture of the thread (the command line tool sets it to the culture of the run); SetLocale in the script does not change it.
