' Parity script: the expected output (ComParity_ExecuteClassInProcedure.expected.txt) was captured with Windows cscript.exe.
' The test runs this script through Skrypton (Out writes a line) and compares the output line by line.
' A Class that Execute defines in a procedure: a class of that call only - New outside of it is 506 Class not defined, a second call defines it again (issue #256)
Sub P1
  c = "Class Inner : Public V : End Class"
  c = c & ""
  Execute c
  Set o = New Inner
  o.V = 5
  Out "in P1 " & o.V & " " & TypeName(o)
End Sub
P1
On Error Resume Next
Set q = New Inner
Out "outside: " & Err.Number & " " & Err.Description & " " & TypeName(q)
Err.Clear
P1
Out "second call: " & Err.Number & " " & Err.Description
