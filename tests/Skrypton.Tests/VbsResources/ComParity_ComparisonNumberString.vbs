' Parity script: the expected output (ComParity_ComparisonNumberString.expected.txt) was captured with Windows cscript.exe.
' The test runs this script through Skrypton (Out writes a line) and compares the output line by line.
' A number and a string of variables are not equal (the number is less); a string literal converts the other side - also in Select Case (issue #371)
Dim n, s, d, e, nl, b : n = 3 : s = "3" : d = 3.5 : nl = Null : b = True
Out "variables " & (n = s) & " " & (n < s) & " " & (s > n) & " " & (n <> s) & " " & (d = "3.5")
Out "literals " & (n = "3") & " " & ("3" = n) & " " & (s = 3) & " " & (3 = s)
Out "array " & (Array(1, "1")(0) = Array(1, "1")(1))
Out "null " & IsNull(nl = "") & " " & IsNull(nl <> "a") & " " & IsNull("" = nl)
Select Case n : Case "3" : Out "case literal" : Case Else : Out "case literal else" : End Select
Select Case n : Case s : Out "case variable" : Case Else : Out "case variable else" : End Select
Select Case s : Case 3 : Out "case number" : Case Else : Out "case number else" : End Select
Select Case "3" : Case n : Out "target literal" : Case Else : Out "target literal else" : End Select
Select Case e : Case "" : Out "empty" : Case Else : Out "empty else" : End Select
Select Case nl : Case "" : Out "null" : Case Else : Out "null else" : End Select
Select Case d : Case "3.5" : Out "double" : Case Else : Out "double else" : End Select
Select Case b : Case "True" : Out "boolean" : Case Else : Out "boolean else" : End Select
