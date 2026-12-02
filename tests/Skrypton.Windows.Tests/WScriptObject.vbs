' WScript: the test runs this script with cscript and with the command line tool with the same arguments and compares the output - Arguments,
' Named, Unnamed, ShowUsage, BuildVersion, StdOut Line and Column (StdErr: no output, the test wants none), ConnectObject / DisconnectObject, TypeName of the objects
On Error Resume Next
Sub Show(l) : WScript.Echo l & ": " & Err.Number & " " & Hex(Err.Number) & " [" & Err.Description & "] [" & Err.Source & "]" : Err.Clear : End Sub
Set a = WScript.Arguments
WScript.Echo "TypeName " & TypeName(WScript) & " " & TypeName(a) & " " & TypeName(a.Named) & " " & TypeName(a.Unnamed) & " " & TypeName(WScript.StdOut)
WScript.Echo "Arguments " & a.Count & " " & a.Length
For i = 0 To a.Count - 1 : WScript.Echo "  a(" & i & ")=[" & a(i) & "]" : Next
Set n = a.Named
WScript.Echo "Named " & n.Count & " " & n.Length
For Each k In n : WScript.Echo "  [" & k & "]=[" & n(k) & "] " & TypeName(n(k)) & " " & TypeName(n.Item(k)) : Next
WScript.Echo "Exists foo " & n.Exists("foo") & " FOO " & n.Exists("FOO") & " nope " & n.Exists("nope") & " Item nope " & TypeName(n.Item("nope")) & " n(0) " & TypeName(n(0))
Show "Named"
Set u = a.Unnamed
WScript.Echo "Unnamed " & u.Count & " " & u.Length & " u(0) " & u(0) & " u.Item(1) " & u.Item(1) & " u(""1"") " & u("1")
For Each k In u : WScript.Echo "  [" & k & "]" : Next
x = u(9) : Show "u(9)"
x = u("a") : Show "u(a)"
x = a(99) : Show "a(99)"
x = a("a") : Show "a(a)"
a.ShowUsage : Show "ShowUsage"
WScript.Echo "BuildVersion " & TypeName(WScript.BuildVersion) & " " & (WScript.BuildVersion > 0)
WScript.StdOut.Write "abc"
c1 = WScript.StdOut.Column : l1 = WScript.StdOut.Line
WScript.StdOut.WriteLine "de"
WScript.StdOut.WriteBlankLines 2
WScript.StdOut.Write "x"
c2 = WScript.StdOut.Column : l2 = WScript.StdOut.Line
WScript.StdOut.WriteLine
WScript.Echo "StdOut Column " & c1 & " Line " & l1 & " / Column " & c2 & " Line " & l2 & " (Echo does not count) " & WScript.StdOut.Line
WScript.Echo "StdErr Column " & WScript.StdErr.Column & " Line " & WScript.StdErr.Line
Sub RS_MoveComplete(a, b, c, d) : WScript.Echo "  RS_MoveComplete" : End Sub
Set rs = CreateObject("ADODB.Recordset")
WScript.ConnectObject rs, "RS_" : Show "ConnectObject Recordset"
WScript.ConnectObject CreateObject("Scripting.Dictionary"), "D_" : Show "ConnectObject Dictionary"
WScript.ConnectObject Nothing, "RS_" : Show "ConnectObject Nothing"
WScript.ConnectObject 5, "RS_" : Show "ConnectObject 5"
WScript.DisconnectObject rs : Show "DisconnectObject"
WScript.DisconnectObject Nothing : Show "DisconnectObject Nothing"
WScript.DisconnectObject "x" : Show "DisconnectObject x"
Set rs2 = WScript.CreateObject("ADODB.Recordset", "RS_")
rs2.Fields.Append "a", 3
rs2.Open
rs2.AddNew : rs2("a") = 1 : rs2.Update
rs2.MoveFirst
WScript.DisconnectObject rs2 : Show "DisconnectObject connected"
rs2.MoveFirst
WScript.Echo "after DisconnectObject"
