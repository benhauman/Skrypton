' Parity script: the expected output (ComParity_Arithmetic.expected.txt) was captured with Windows cscript.exe.
' The test runs this script through Skrypton (Out writes a line) and compares the output line by line.
' + - * / and negation: the subtype of the result for every pair of subtypes (issues #219, #221, #227) (issue #219)
Dim vals(10), names, i, j, r, s, op
vals(0) = Empty : vals(1) = True : vals(2) = CByte(200) : vals(3) = CInt(30000) : vals(4) = CLng(2000000000)
vals(5) = CSng(1.5) : vals(6) = CDbl(2.25) : vals(7) = CCur(3.5) : vals(8) = DateSerial(2020,1,2) : vals(9) = "4" : vals(10) = CByte(3)
names = Array("E", "B", "Y", "I", "L", "S", "D", "C", "T", "St", "y")
On Error Resume Next
For Each op In Array("+", "-", "*", "/")
For i = 0 To 10
  s = op & " " & names(i) & ":"
  For j = 0 To 10
    Err.Clear
    Select Case op
      Case "+" : r = vals(i) + vals(j)
      Case "-" : r = vals(i) - vals(j)
      Case "*" : r = vals(i) * vals(j)
      Case "/" : r = vals(i) / vals(j)
    End Select
    If Err.Number <> 0 Then
      s = s & " " & names(j) & "=E" & Err.Number
    Else
      If op = "/" Then s = s & " " & names(j) & "=" & TypeName(r) Else s = s & " " & names(j) & "=" & TypeName(r) & "(" & r & ")"
    End If
  Next
  Out s
Next
Next
s = "neg:"
For i = 0 To 10
  Err.Clear : r = -vals(i)
  If Err.Number <> 0 Then s = s & " " & names(i) & "=E" & Err.Number Else s = s & " " & names(i) & "=" & TypeName(r) & "(" & r & ")"
Next
Out s
Dim t : t = DateSerial(2020,1,2)
Out TypeName(False+False) & " " & TypeName(False-False) & " " & TypeName(True-False) & "(" & (True-False) & ") " & TypeName(False-True) & "(" & (False-True) & ")"
Out TypeName(t+t) & "(" & (t+t) & ") " & TypeName(Empty-CByte(0)) & " " & TypeName(CByte(0)-Empty) & " " & TypeName(CSng(3E38)+CSng(3E38)) & " " & TypeName(CSng(1)-CDbl(1)) & " " & TypeName(CSng(2)*CCur(2))
Out TypeName(-CSng(1)) & " " & TypeName("2"-"1") & " " & TypeName("2"+1) & " " & TypeName(Empty-"1") & " " & TypeName(CCur(1)-"1") & " " & TypeName(#1/1/2020# - "1")
Out (#1/1/1800# - 1) & " " & (1 - #1/2/2020#) & " " & (CDate(-1.25) + 0) & " " & TypeName(-True) & " " & TypeName(-CByte(0))
