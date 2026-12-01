' Parity script: the expected output (ComParity_ADODBStreamCommandConnection.expected.txt) was captured with Windows cscript.exe.
' The test runs this script through Skrypton (Out writes a line) and compares the output line by line.
' ADODB.Stream (lines, SetEOS, CopyTo, Type / Charset / Mode), ADODB.Command and ADODB.Connection without a database
On Error Resume Next
Sub Show(label)
  Out label & ": " & Err.Number & " " & Hex(Err.Number) & " [" & Err.Description & "] [" & Err.Source & "]" : Err.Clear
End Sub
Set st = CreateObject("ADODB.Stream")
Out "new Stream: State " & st.State & " Type " & st.Type & " Mode " & st.Mode & " LineSeparator " & st.LineSeparator & " Charset " & st.Charset
x = st.Size
Show "Size closed"
st.Open
Out "open State " & st.State & " Mode " & st.Mode
st.WriteText "line1", 1
st.WriteText "line2", 1
st.WriteText "end"
Out "Size " & st.Size & " Position " & st.Position
st.Position = 0
Out "ReadText -2 [" & st.ReadText(-2) & "] Position " & st.Position
st.SkipLine
Out "after SkipLine [" & st.ReadText(-2) & "] EOS " & st.EOS
st.Position = 0
Out "ReadText 3 [" & st.ReadText(3) & "]"
st.LineSeparator = 10
Show "LineSeparator 10"
st.LineSeparator = -1
Out "LineSeparator " & st.LineSeparator
st.Position = 2
st.SetEOS
Out "SetEOS Size " & st.Size
st.Type = 1
Show "Type to binary at position 2"
st.Position = 0
st.Type = 1
Show "Type to binary at 0"
b = st.Read
Out "Read " & TypeName(b) & " " & LenB(b)
Set st2 = CreateObject("ADODB.Stream")
st2.Type = 1
st2.Open
st.Position = 0
st.CopyTo st2
Show "CopyTo"
Out "copied " & st2.Size & " src pos " & st.Position
st.Position = 0
st.CopyTo st2, 1
Out "copied 1 more " & st2.Size
st2.Flush
Show "Flush"
st2.Cancel
Show "Cancel"
st2.Stat
Show "Stat"
st.Close
st.Type = 2
st.Charset = "utf-8"
st.Open
st.WriteText "a" & ChrW(228) & "b"
Out "utf-8 size " & st.Size
st.Charset = "ascii"
Show "Charset change not at 0"
st.Position = 0
st.Charset = "iso-8859-1"
Out "charset now " & st.Charset & " text [" & Len(st.ReadText) & "]"
st.Charset = "no-such-charset"
Show "bad charset"
st.Mode = 1
Show "Mode while open"
st.Close
st.Mode = 1
Out "Mode " & st.Mode
st.Close
Show "Close closed"
Set c = CreateObject("ADODB.Command")
Out "Command: State " & c.State & " Name [" & c.Name & "] Prepared " & c.Prepared & " NamedParameters " & c.NamedParameters & " CommandType " & c.CommandType & " Dialect " & c.Dialect & " CommandStream " & TypeName(c.CommandStream) & " Properties " & TypeName(c.Properties) & " TypeName(ActiveConnection) " & TypeName(c.ActiveConnection)
c.Name = "q"
c.Prepared = True
c.CommandType = 99
Show "CommandType 99"
c.Execute
Show "Execute without connection"
c.Cancel
Show "Cancel"
c.Parameters.Refresh
Show "Parameters.Refresh"
Set p = c.CreateParameter("p", 3, 1, 4, 5)
Out "Parameter: Attributes " & p.Attributes & " NumericScale " & p.NumericScale & " Precision " & p.Precision & " Properties " & TypeName(p.Properties)
p.AppendChunk "x"
Show "Parameter.AppendChunk on int"
Set p2 = c.CreateParameter("b", 205, 1, 10)
p2.Attributes = 128
p2.AppendChunk "ab"
Show "AppendChunk long binary"
Set cn = CreateObject("ADODB.Connection")
Out "Connection: State " & cn.State & " Attributes " & cn.Attributes & " CursorLocation " & cn.CursorLocation & " DefaultDatabase [" & cn.DefaultDatabase & "] IsolationLevel " & cn.IsolationLevel & " Mode " & cn.Mode & " Provider " & cn.Provider & " Version " & cn.Version & " Errors " & TypeName(cn.Errors) & " " & cn.Errors.Count & " Properties " & TypeName(cn.Properties) & " " & (cn.Properties.Count > 0)
cn.Execute "select 1"
Show "Execute closed"
cn.BeginTrans
Show "BeginTrans closed"
cn.Cancel
Show "Cancel closed"
Set sch = cn.OpenSchema(20)
Show "OpenSchema closed"
cn.Close
Show "Close closed"
cn.CursorLocation = 3
cn.Provider = "MSDASQL"
cn.IsolationLevel = 256
cn.Mode = 3
Out "set: " & cn.CursorLocation & " " & cn.Provider & " " & cn.IsolationLevel & " " & cn.Mode
