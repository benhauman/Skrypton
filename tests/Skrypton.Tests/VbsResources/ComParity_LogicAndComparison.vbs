' Parity script: the expected output (ComParity_LogicAndComparison.expected.txt) was captured with Windows cscript.exe.
' The test runs this script through Skrypton (Out writes a line) and compares the output line by line.
' And Or Xor Eqv Imp Not and = <> < >= for every pair of subtypes with Null, a Date compared with a number (issues #228, #229) (issue #228)
Dim vals(9), names, i, j, r, s, op
vals(0) = Empty : vals(1) = Null : vals(2) = True : vals(3) = False : vals(4) = CByte(6) : vals(5) = CInt(3) : vals(6) = CLng(70000) : vals(7) = 2.5 : vals(8) = DateSerial(2020,1,1) : vals(9) = "43831"
names = Array("E", "N", "T", "F", "Y", "I", "L", "D", "Dt", "St")
On Error Resume Next
For Each op In Array("And", "Or", "Xor", "Eqv", "Imp", "=", "<>", "<", ">=")
For i = 0 To 9
  s = op & " " & names(i) & ":"
  For j = 0 To 9
    Err.Clear
    Select Case op
      Case "And" : r = vals(i) And vals(j)
      Case "Or" : r = vals(i) Or vals(j)
      Case "Xor" : r = vals(i) Xor vals(j)
      Case "Eqv" : r = vals(i) Eqv vals(j)
      Case "Imp" : r = vals(i) Imp vals(j)
      Case "=" : r = vals(i) = vals(j)
      Case "<>" : r = vals(i) <> vals(j)
      Case "<" : r = vals(i) < vals(j)
      Case ">=" : r = vals(i) >= vals(j)
    End Select
    If Err.Number <> 0 Then
      s = s & " " & names(j) & "=E" & Err.Number
    Else
      s = s & " " & names(j) & "=" & TypeName(r) & "(" & r & ")"
    End If
  Next
  Out s
Next
Next
s = "not:"
For i = 0 To 9
  Err.Clear : r = Not vals(i)
  If Err.Number <> 0 Then s = s & " " & names(i) & "=E" & Err.Number Else s = s & " " & names(i) & "=" & TypeName(r) & "(" & r & ")"
Next
Out s
Dim d, n : d = DateSerial(2020,1,1) : n = 43831
Out (DateSerial(2020,1,1) = 43831) & " " & (DateSerial(2020,1,1) < 43832) & " " & (CDate(43831) = 43831) & " " & (d = n) & " " & (d = 43831) & " " & (43831 = d) & " " & (d > 43830.5) & " " & (d = "43831") & " " & (#1/1/2020# = 43831) & " " & (DateSerial(1899,12,29) = -1)
