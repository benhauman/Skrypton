' Parity script: the expected output (ComParity_ExecuteKnownValues.expected.txt) was captured with Windows cscript.exe.
' The test runs this script through Skrypton (Out writes a line) and compares the output line by line.
' Execute with a variable that holds one of known constant values (C2): Select Case on the value; Execute of Empty / Null / a number is a Type mismatch (issue #256)
' C2: one of known values
Sub Run(kind)
  If kind = 1 Then
    code = "a = 1" & vbCrLf & "b = ""x"""
  Else
    code = "a = 2 : b = ""y"""
  End If
  Execute code
  Out "kind " & kind & " a=" & a & " b=" & b
End Sub
Run 1
Run 2
' a global variable changed by a procedure
c1 = "v = 11"
Sub P : c1 = "v = 22" : End Sub
P
Execute c1
Out "v=" & v
' not assigned yet: nothing
Dim e
On Error Resume Next : Execute e : Out "Execute Empty: " & Err.Number : On Error GoTo 0
e = "w = 5"
Out "w=[" & w & "]"
' a loop with known values
For Each s In Array("n = n + 1", "n = n * 10")
  t = s
Next
cmd = "n = 1"
Execute cmd
cmd = "n = n + 1"
Execute cmd
cmd = "n = n * 10"
Execute cmd
Out "n=" & n
' Execute of a value that is not a string, Execute "", Eval(Empty)
On Error Resume Next
e = ""
Execute e
Out "s " & Err.Number
Err.Clear
Execute Null
Out "n " & Err.Number
Err.Clear
Execute 5
Out "5 " & Err.Number
Err.Clear
f = Empty
ExecuteGlobal f
Out "g " & Err.Number
Err.Clear
Out Eval(f)
Out "ev " & Err.Number
