' Parity script: the expected output (ComParity_ADODBSaveOpen.expected.txt) was captured with Windows cscript.exe.
' The test runs this script through Skrypton (Out writes a line) and compares the output line by line.
' ADODB.Recordset.Save / Open of a file or a Stream (adPersistXML)
On Error Resume Next
Set fso = CreateObject("Scripting.FileSystemObject")
Sub Show(label)
  Out label & ": " & Err.Number & " [" & Err.Description & "]" : Err.Clear
End Sub
Set rs = CreateObject("ADODB.Recordset")
rs.Fields.Append "ID", 3
rs.Fields.Append "Name", 202, 50, 32
rs.Fields.Append "Price", 6, , 32
rs.Fields.Append "Day", 7, , 32
rs.Fields.Append "Ok", 11, , 32
rs.Fields.Append "Ratio", 5, , 32
rs.Open
rs.AddNew Array("ID", "Name", "Price", "Day", "Ok", "Ratio"), Array(1, "O'Neil & <Co>", 12.3456, DateSerial(2020, 2, 29) + TimeSerial(13, 45, 0), True, 0.25)
rs.AddNew Array("ID", "Name"), Array(2, "Second")
path = fso.BuildPath(fso.GetSpecialFolder(2).Path, "skrypton_ado_save.xml")
If fso.FileExists(path) Then fso.DeleteFile path
rs.Save path, 1
Show "Save"
rs.Save path, 1
Show "Save again"
Set r2 = CreateObject("ADODB.Recordset")
r2.Open path, "Provider=MSPersist", , , 256
Show "Open file"
Out "count " & r2.RecordCount & " fields " & r2.Fields.Count
For Each f In r2.Fields
  Out "  " & f.Name & " Type " & f.Type & " " & TypeName(f.Value) & " [" & f.Value & "]"
Next
r2.MoveNext
Out "second " & r2("ID") & " " & r2("Name") & " " & TypeName(r2("Price").Value)
Set st = CreateObject("ADODB.Stream")
st.Open
rs.Save st, 1
Show "Save to stream"
Set r3 = CreateObject("ADODB.Recordset")
r3.Open st
Show "Open stream"
Out "stream count " & r3.RecordCount & " " & r3("Name")
fso.DeleteFile path
Set r4 = CreateObject("ADODB.Recordset")
r4.Open "no-such-file.xml", "Provider=MSPersist", , , 256
Show "Open missing file"
