' Parity script: the expected output (ComParity_ADODBRecordset.expected.txt) was captured with Windows cscript.exe.
' The test runs this script through Skrypton (Out writes a line) and compares the output line by line.
' ADODB.Recordset: a disconnected recordset (Fields.Append, Open), AddNew / Update / CancelUpdate / Delete, Move, bookmarks, Sort, Filter, Find, GetRows, GetString, pages, Clone, the errors of ADO
On Error Resume Next
Sub Show(label)
  Out label & ": " & Err.Number & " " & Hex(Err.Number) & " [" & Err.Description & "] [" & Err.Source & "]" : Err.Clear
End Sub
Function Dump(rs)
  Dim s, f
  s = ""
  If rs.BOF Or rs.EOF Then Dump = "<no record>" : Exit Function
  For Each f In rs.Fields
    s = s & f.Name & "=" & f.Value & ";"
  Next
  Dump = s
End Function
Set rs = CreateObject("ADODB.Recordset")
Out "new: State " & rs.State & " CursorLocation " & rs.CursorLocation & " CursorType " & rs.CursorType & " LockType " & rs.LockType & " MaxRecords " & rs.MaxRecords & " CacheSize " & rs.CacheSize & " PageSize " & rs.PageSize & " Source [" & rs.Source & "] TypeName(ActiveConnection) " & TypeName(rs.ActiveConnection)
x = rs.EOF
Show "EOF closed"
x = rs.RecordCount
Show "RecordCount closed"
rs.MoveNext
Show "MoveNext closed"
rs.Fields.Append "ID", 3
rs.Fields.Append "Name", 200, 20
rs.Fields.Append "Amount", 6, , 32
rs.Fields.Append "Born", 7, , &H20
rs.Fields.Append "Flag", 11
Show "Append"
Out "Fields before open " & rs.Fields.Count
rs.Fields.Append "Bad", 999
Show "Append bad type"
rs.Fields.Delete "Bad"
Show "Delete bad"
rs.CursorLocation = 3
rs.CursorType = 3
rs.LockType = 4
rs.Open
Show "Open"
Out "State " & rs.State & " RecordCount " & rs.RecordCount & " BOF " & rs.BOF & " EOF " & rs.EOF & " AbsolutePosition " & rs.AbsolutePosition & " EditMode " & rs.EditMode
x = rs("ID").Value
Show "Value at EOF"
rs.MoveNext
Show "MoveNext at EOF"
rs.Fields.Append "Late", 3
Show "Append when open"
rs.AddNew
Show "AddNew"
Out "EditMode " & rs.EditMode & " RecordCount " & rs.RecordCount & " AbsolutePosition " & rs.AbsolutePosition & " ID [" & rs("ID") & "] " & TypeName(rs("ID").Value)
rs("ID") = 1
rs("Name") = "Alpha"
rs("Amount") = 12.5
rs("Born") = DateSerial(1990, 5, 1)
rs("Flag") = True
rs.Update
Show "Update"
Out "EditMode " & rs.EditMode & " " & Dump(rs) & " Status " & rs.Status
rs.AddNew Array("ID", "Name", "Amount"), Array(2, "Beta", 7)
Show "AddNew with arrays"
rs.AddNew "ID", 3
Show "AddNew with one field"
rs("Name") = "Gamma"
rs.Update
rs.AddNew
rs("ID") = 4
rs("Name") = "Delta"
rs.Update "Amount", 99
Show "Update with field"
Out "RecordCount " & rs.RecordCount & " " & Dump(rs)
rs("Name") = "Delta2"
Out "edit EditMode " & rs.EditMode & " Value " & rs("Name").Value & " OriginalValue " & rs("Name").OriginalValue & " UnderlyingValue " & rs("Name").UnderlyingValue
rs.CancelUpdate
Out "after CancelUpdate " & rs("Name") & " EditMode " & rs.EditMode
rs("Name") = "ThisIsAVeryLongNameMoreThan20"
Show "too long"
rs("ID") = "abc"
Show "type mismatch"
rs.CancelUpdate
rs.MoveFirst
Out "first " & Dump(rs) & " AbsolutePosition " & rs.AbsolutePosition
rs.Move 2
Out "Move 2 " & Dump(rs)
rs.Move -1
Out "Move -1 " & Dump(rs)
rs.Move 10
Out "Move 10 EOF " & rs.EOF
Show "Move 10"
rs.Move -20
Show "Move -20"
Out "BOF " & rs.BOF
rs.Move 1, 1
Show "Move 1 from first"
Out Dump(rs)
rs.AbsolutePosition = 3
Out "AbsolutePosition 3 " & Dump(rs)
rs.AbsolutePosition = 9
Show "AbsolutePosition 9"
b = rs.Bookmark
Out "Bookmark " & TypeName(b)
rs.MoveFirst
rs.Bookmark = b
Out "back to bookmark " & Dump(rs)
rs.MoveFirst
b1 = rs.Bookmark
Out "CompareBookmarks " & rs.CompareBookmarks(b1, b) & " " & rs.CompareBookmarks(b, b1) & " " & rs.CompareBookmarks(b, b)
rs.Sort = "Name DESC"
Show "Sort"
rs.MoveFirst
Out "sorted first " & Dump(rs) & " Sort [" & rs.Sort & "]"
rs.Sort = ""
rs.Filter = "Amount > 10"
Show "Filter"
Out "filter RecordCount " & rs.RecordCount & " " & Dump(rs) & " Filter [" & rs.Filter & "]"
rs.Filter = "Name LIKE 'D*'"
Out "LIKE " & rs.RecordCount & " " & Dump(rs)
rs.Filter = "Name = 'Beta' OR ID = 1"
Out "OR " & rs.RecordCount
rs.Filter = 0
Out "filter none " & rs.RecordCount & " Filter [" & rs.Filter & "] " & TypeName(rs.Filter)
rs.Filter = "Nonsense ="
Show "bad filter"
rs.MoveFirst
rs.Find "Name = 'Gamma'"
Out "Find " & Dump(rs)
rs.Find "Name = 'Nope'"
Out "Find none EOF " & rs.EOF
Show "Find none"
rs.MoveLast
rs.Find "ID < 3", 0, -1
Out "Find backward " & Dump(rs)
rs.MoveFirst
v = rs.GetRows
Out "GetRows " & TypeName(v) & " " & UBound(v, 1) & " " & UBound(v, 2) & " " & v(1, 0) & " EOF " & rs.EOF
rs.MoveFirst
v = rs.GetRows(2, , Array("Name", "ID"))
Out "GetRows 2 " & UBound(v, 1) & " " & UBound(v, 2) & " " & v(0, 1)
rs.MoveFirst
s = rs.GetString(2, -1, "|", "#", "(null)")
Out "GetString " & s
rs.MoveFirst
rs.PageSize = 2
Out "PageSize 2 PageCount " & rs.PageCount & " AbsolutePage " & rs.AbsolutePage
rs.AbsolutePage = 2
Out "page 2 " & Dump(rs)
Set c = rs.Clone
Show "Clone"
Out "clone RecordCount " & c.RecordCount & " " & Dump(c) & " State " & c.State
c.MoveFirst
c.Delete
Show "Delete"
Out "after delete " & rs.RecordCount & " " & c.RecordCount & " Status " & c.Status
x = c("ID")
Show "deleted record value"
c.MoveNext
Out "next " & Dump(c)
Out "Supports " & rs.Supports(&H1000400) & " " & rs.Supports(&H10000) & " " & rs.Supports(&H4000) & " " & rs.Supports(&H200)
Set f = rs("Amount")
Out "Field: Type " & f.Type & " DefinedSize " & f.DefinedSize & " ActualSize " & f.ActualSize & " Attributes " & f.Attributes & " Precision " & f.Precision & " NumericScale " & f.NumericScale & " Status " & f.Status
Set f = rs("Name")
Out "Name: Type " & f.Type & " DefinedSize " & f.DefinedSize & " ActualSize " & f.ActualSize & " Attributes " & f.Attributes
Set f = rs("ID")
Out "ID: Type " & f.Type & " DefinedSize " & f.DefinedSize & " Attributes " & f.Attributes & " Precision " & f.Precision
Out "Born: " & TypeName(rs("Born").Value) & " Flag " & TypeName(rs("Flag").Value) & " Amount " & TypeName(rs("Amount").Value) & " ID " & TypeName(rs("ID").Value) & " Name " & TypeName(rs("Name").Value)
Out "Properties " & TypeName(rs.Properties) & " " & (rs.Properties.Count > 0) & " Field Properties " & TypeName(f.Properties)
Set n = rs.NextRecordset
Out "NextRecordset " & TypeName(n)
Show "NextRecordset"
rs.Requery
Show "Requery"
rs.Resync
Show "Resync"
rs.Seek 1
Show "Seek"
rs.Index = "x"
Show "Index"
rs.UpdateBatch
Show "UpdateBatch"
rs.CancelBatch
Show "CancelBatch"
rs.Close
Show "Close"
rs.Close
Show "Close again"
' edge cases: an empty recordset, EOF / BOF, bookmarks
Set rs = CreateObject("ADODB.Recordset")
rs.Fields.Append "A", 3
rs.Open
x = rs.AbsolutePosition : Out "AbsolutePosition " & x & " " & Err.Number : Err.Clear
x = rs.EditMode : Out "EditMode " & x & " " & Err.Number : Err.Clear
x = rs.Status : Out "Status " & x & " " & Err.Number : Err.Clear
x = rs.AbsolutePage : Out "AbsolutePage " & x & " " & Err.Number : Err.Clear
x = rs.Bookmark : Out "Bookmark " & TypeName(x) & " " & Err.Number : Err.Clear
rs.AddNew : rs("A") = 1 : rs.Update
rs.AddNew : rs("A") = 2 : rs.Update
rs.MoveFirst
x = rs.Bookmark : Out "Bookmark " & TypeName(x) & " " & x & " " & Err.Number : Err.Clear
rs.MoveNext : rs.MoveNext
x = rs.AbsolutePosition : Out "EOF AbsolutePosition " & x & " " & Err.Number : Err.Clear
x = rs.EditMode : Out "EOF EditMode " & x & " " & Err.Number & " " & Err.Description : Err.Clear
x = rs.Bookmark : Out "EOF Bookmark " & Err.Number & " " & Err.Description : Err.Clear
x = rs.AbsolutePage : Out "EOF AbsolutePage " & x & " " & Err.Number : Err.Clear
rs.MoveFirst : rs.MovePrevious
x = rs.AbsolutePosition : Out "BOF AbsolutePosition " & x & " " & Err.Number : Err.Clear
rs.Bookmark = Empty : Out "Bookmark = Empty " & Err.Number & " " & Err.Description : Err.Clear
rs.Bookmark = 99 : Out "Bookmark = 99 " & Err.Number & " " & Err.Description : Err.Clear
rs.AbsolutePosition = 0 : Out "AbsolutePosition = 0 " & Err.Number & " " & Err.Description : Err.Clear
rs.AbsolutePosition = 5 : Out "AbsolutePosition = 5 " & Err.Number & " EOF " & rs.EOF : Err.Clear
rs.MoveFirst : rs.Move 5 : Out "Move 5 " & Err.Number & " EOF " & rs.EOF : Err.Clear
rs.MoveLast : rs.Move 1 : Out "Move 1 from last " & Err.Number & " EOF " & rs.EOF : Err.Clear
rs.MoveFirst : rs.Move -5 : Out "Move -5 " & Err.Number & " BOF " & rs.BOF : Err.Clear
rs.MoveFirst : x = rs.CompareBookmarks(rs.Bookmark, Empty) : Out "Compare Empty " & Err.Number & " " & Err.Description : Err.Clear
