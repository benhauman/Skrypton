' Parity script: the expected output (ComParity_ByRefVariableNamedLikeBuiltIn.expected.txt) was captured with Windows cscript.exe.
' The test runs this script through Skrypton (Out writes a line) and compares the output line by line.
' a variable with the name of a built-in function (log) passed ByRef is written back, also in a Function with On Error Resume Next (issue #197)
Function F1(ByRef s)
  s = "x"
End Function
Function F2(ByRef s)
  On Error Resume Next
  s = "y"
End Function
Function F3(ByRef s)
  On Error Resume Next
  F3 = 1
  Err.Raise 5
  If Err.Number = 5 Then
    F3 = 20 : s = Err.Description
  End If
End Function
Dim a, b, c, d, r
F1 a : Out "F1 statement [" & a & "]"
r = F1(b) : Out "F1 call [" & b & "]"
r = F2(c) : Out "F2 call [" & c & "]"
r = F3(d) : Out "F3 call " & r & " [" & d & "]"
Dim log
r = F3(log) : Out "F3 log " & r & " [" & log & "]"
