' WScript.CreateObject(ProgID, Prefix): the events of ADODB.Recordset and ADODB.Connection call the procedures Prefix + event name - the test
' runs this script with cscript and with the command line tool and compares the output (the order and the arguments of the events)
On Error Resume Next
Dim cancelMove
Sub Note(s)
  WScript.Echo "  " & s
End Sub
Function Kind(o)
  Kind = TypeName(o)
End Function
Sub rs_WillMove(adReason, adStatus, pRecordset)
  Note "WillMove " & adReason & " " & adStatus & " " & Kind(pRecordset)
  If cancelMove Then adStatus = 4
End Sub
Sub rs_MoveComplete(adReason, pError, adStatus, pRecordset)
  Note "MoveComplete " & adReason & " " & Kind(pError) & " " & adStatus
End Sub
Sub rs_WillChangeField(cFields, Fields, adStatus, pRecordset)
  Note "WillChangeField " & cFields & " " & TypeName(Fields) & " " & adStatus
End Sub
Sub rs_FieldChangeComplete(cFields, Fields, pError, adStatus, pRecordset)
  Note "FieldChangeComplete " & cFields & " " & Kind(pError) & " " & adStatus
End Sub
Sub rs_WillChangeRecord(adReason, cRecords, adStatus, pRecordset)
  Note "WillChangeRecord " & adReason & " " & cRecords & " " & adStatus
End Sub
Sub rs_RecordChangeComplete(adReason, cRecords, pError, adStatus, pRecordset)
  Note "RecordChangeComplete " & adReason & " " & cRecords & " " & Kind(pError) & " " & adStatus
End Sub
Sub rs_WillChangeRecordset(adReason, adStatus, pRecordset)
  Note "WillChangeRecordset " & adReason & " " & adStatus
End Sub
Sub rs_RecordsetChangeComplete(adReason, pError, adStatus, pRecordset)
  Note "RecordsetChangeComplete " & adReason & " " & Kind(pError) & " " & adStatus
End Sub
Sub rs_EndOfRecordset(fMoreData, adStatus, pRecordset)
  Note "EndOfRecordset " & fMoreData & " " & adStatus
End Sub
Sub rs_FetchComplete(pError, adStatus, pRecordset)
  Note "FetchComplete " & Kind(pError) & " " & adStatus
End Sub
Sub rs_FetchProgress(Progress, MaxProgress, adStatus, pRecordset)
  Note "FetchProgress " & Progress & " " & MaxProgress & " " & adStatus
End Sub
Sub cn_WillConnect(ConnectionString, UserID, Password, Options, adStatus, pConnection)
  Note "WillConnect [" & ConnectionString & "] [" & UserID & "] " & Options & " " & adStatus & " " & Kind(pConnection)
End Sub
Sub cn_ConnectComplete(pError, adStatus, pConnection)
  Note "ConnectComplete " & Kind(pError) & " " & adStatus
  If Not pError Is Nothing Then Note "  error " & pError.Number & " " & pError.Description
End Sub
Sub cn_Disconnect(adStatus, pConnection)
  Note "Disconnect " & adStatus
End Sub
Sub cn_InfoMessage(pError, adStatus, pConnection)
  Note "InfoMessage"
End Sub

Set rs = WScript.CreateObject("ADODB.Recordset", "rs_")
WScript.Echo "created " & Err.Number
rs.Fields.Append "ID", 3
rs.Fields.Append "Name", 202, 20, &H20
WScript.Echo "Open"
rs.Open
WScript.Echo "AddNew"
rs.AddNew
WScript.Echo "set ID"
rs("ID") = 1
WScript.Echo "set Name"
rs("Name") = "a"
WScript.Echo "Update"
rs.Update
WScript.Echo "AddNew with values"
rs.AddNew Array("ID", "Name"), Array(2, "b")
WScript.Echo "MoveFirst"
rs.MoveFirst
WScript.Echo "MoveNext"
rs.MoveNext
WScript.Echo "MoveNext to EOF"
rs.MoveNext
WScript.Echo "MovePrevious"
rs.MovePrevious
WScript.Echo "MoveLast"
rs.MoveLast
WScript.Echo "edit Name"
rs("Name") = "c"
WScript.Echo "MoveFirst (saves the edit)"
rs.MoveFirst
WScript.Echo "cancelled move"
cancelMove = True
rs.MoveNext
WScript.Echo "  err " & Err.Number & " " & Err.Description & " ID " & rs("ID") : Err.Clear
cancelMove = False
WScript.Echo "Delete"
rs.Delete
WScript.Echo "Filter"
rs.Filter = "ID = 2"
WScript.Echo "Sort"
rs.Sort = "Name"
WScript.Echo "Close"
rs.Close
Set cn = WScript.CreateObject("ADODB.Connection", "cn_")
WScript.Echo "Connection Open bad"
cn.Open "Provider=NoSuchProvider.1;Data Source=x", "user", "pw"
WScript.Echo "  err " & Err.Number : Err.Clear
Set d = WScript.CreateObject("Scripting.Dictionary", "d_")
WScript.Echo "Dictionary with prefix " & Err.Number & " " & TypeName(d) : Err.Clear
