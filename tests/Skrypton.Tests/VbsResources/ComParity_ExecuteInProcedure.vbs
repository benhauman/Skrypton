' Parity script: the expected output (ComParity_ExecuteInProcedure.expected.txt) was captured with Windows cscript.exe.
' The test runs this script through Skrypton (Out writes a line) and compares the output line by line.
' Execute / Eval with code of the run time in a procedure (C3 step 2): the scope of the call, ByRef parameters, On Error (issue #256)
' Execute / Eval with code of the run time in a procedure: parameters (ByRef / ByVal), Dim, undeclared names, a new name is global
Sub P(a, ByVal b)
  Dim loc : loc = 1
  impl = 2
  code = "loc = loc + a"
  code = code & " + b + impl : newG = 5 : a = a + 1"
  Execute code
  e = "loc"
  e = e & " * 2"
  Out "loc=" & loc & " a=" & a & " " & Eval(e)
End Sub
pv = 10
P pv, 20
Out "pv=" & pv & " newG=" & newG & " impl=[" & impl & "]"
' On Error: the code of Execute has its own On Error state (as a call); Err and the variables are shared
Sub P1 ' no On Error in P1; caller has Resume Next
  Out "P1 a"
  x = 1 / 0
  Out "P1 b (after error)"
End Sub
Sub P2 ' Resume Next at the beginning
  On Error Resume Next
  x = 1 / 0
  Out "P2 after error, Err=" & Err.Number
End Sub
Sub P3 ' Resume Next in the middle
  y = 1 / 0
  On Error Resume Next
  Out "P3 never"
End Sub
Sub P4 ' error inside Execute code, P4 has Resume Next
  On Error Resume Next
  c = "Out ""chunk 1"" : z = 1 / 0 : Out ""chunk 2"""
  c = c & ""
  Execute c
  Out "P4 after Execute, Err=" & Err.Number
End Sub
Sub P5 ' On Error Resume Next inside the Execute code: does it stay for P5?
  c = "On Error Resume Next"
  c = c & ""
  Execute c
  w = 1 / 0
  Out "P5 after error, Err=" & Err.Number
End Sub
Sub P6 ' Resume Next inside the code, error inside the code
  c = "On Error Resume Next : q = 1 / 0 : Out ""chunk after error Err="" & Err.Number"
  c = c & ""
  Execute c
  Out "P6 after Execute, Err=" & Err.Number
End Sub
Sub P7 ' Goto 0 in the code while P7 has Resume Next
  On Error Resume Next
  c = "On Error GoTo 0"
  c = c & ""
  Execute c
  r = 1 / 0
  Out "P7 after error, Err=" & Err.Number
End Sub
On Error Resume Next
P1
Out "caller after P1, Err=" & Err.Number : Err.Clear
P2
Out "caller after P2, Err=" & Err.Number : Err.Clear
P3
Out "caller after P3, Err=" & Err.Number : Err.Clear
P4
Out "caller after P4, Err=" & Err.Number : Err.Clear
P5
Out "caller after P5, Err=" & Err.Number : Err.Clear
P6
Out "caller after P6, Err=" & Err.Number : Err.Clear
P7
Out "caller after P7, Err=" & Err.Number : Err.Clear
On Error GoTo 0
' Dim in the code of Execute in a procedure: a local variable
Sub T3
  c = "Dim d : d = 1" : c = c & ""
  Execute c
  Out "T3 in d=" & d
End Sub
T3
Out "T3 global d=[" & d & "]"
Sub T8
  c = "Dim d8 : d8 = 8" : c = c & ""
  Execute c
  Execute "Out ""T8 in d8="" & d8"
End Sub
T8
Out "T8 global d8=[" & d8 & "]"
