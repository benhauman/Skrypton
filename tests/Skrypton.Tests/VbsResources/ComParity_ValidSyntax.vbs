' Parity script: the expected output (ComParity_ValidSyntax.expected.txt) was captured with Windows cscript.exe.
' The test runs this script through Skrypton (Out writes a line) and compares the output line by line.
' Valid VBScript that Skrypton rejected (issue #422 T1): Not after an operator, unary +, a further Case value against a number literal,
' an undeclared name called in a procedure, Call with a value, a built-in function with a wrong number of arguments (450 when it runs)
On Error Resume Next
Sub T(label)
  Out label & ": " & Err.Number & " [" & Err.Description & "]" : Err.Clear
End Sub
Sub Twice(a)
  Out "  Twice " & TypeName(a) & " " & (a * 2)
End Sub
Sub S
  Out "  S ran"
End Sub
Dim y, b, strOne, n, e
y = False : b = 2 : strOne = "1" : n = 1
Out "1 = Not y: " & CStr(1 = Not y)
Out "1 + Not 0: " & CStr(1 + Not 0)
Out "2 * Not 0 + 1: " & CStr(2 * Not 0 + 1)
Out "Not 0 = 0: " & CStr(Not 0 = 0)
Out "5 And Not 1: " & CStr(5 And Not 1)
Out "1 = Not 1 = 1: " & CStr(1 = Not 1 = 1)
Out "1 Or Not 1 And 0: " & CStr(1 Or Not 1 And 0)
Out "(+b) * 3: " & ((+b) * 3)
Out "TypeName(+""2""): " & TypeName(+"2")
Out "TypeName(+True): " & TypeName(+True)
Out "TypeName(+Empty): " & TypeName(+Empty)
Out "TypeName(+Null): " & TypeName(+Null)
Out "1 + +b: " & (1 + +b)
Out "-+b: " & (-+b)
Twice +b
Twice +3
Twice -b
Select Case 1 : Case 2, strOne : Out "Case 2, strOne: match" : Case Else : Out "Case 2, strOne: no" : End Select
Select Case 1 : Case 2, "1" : Out "Case 2, ""1"": match" : Case Else : Out "Case 2, ""1"": no" : End Select
Select Case 1 : Case 2, n : Out "Case 2, n: match" : Case Else : Out "Case 2, n: no" : End Select
Select Case 1 : Case 2, "x" : Out "Case 2, ""x"": match" : Case Else : Out "Case 2, ""x"": no" : End Select
Select Case 1 : Case 2, e : Out "Case 2, e: match" : Case Else : Out "Case 2, e: no" : End Select
Select Case 1 : Case 2, Null : Out "Case 2, Null: match" : Case Else : Out "Case 2, Null: no" : End Select
Select Case 1 : Case 2, " 1" : Out "Case 2, "" 1"": match" : Case Else : Out "Case 2, "" 1"": no" : End Select
Select Case 1 : Case 2, True : Out "Case 2, True: match" : Case Else : Out "Case 2, True: no" : End Select
Select Case -1 : Case 2, True : Out "Case -1 2, True: match" : Case Else : Out "Case -1 2, True: no" : End Select
Sub CallsUndeclared
  undeclaredName
End Sub
CallsUndeclared : T "undeclared name called in a Sub"
Sub CaseWithUndeclared
  Select Case 1 : Case 2, other : Out "  other matched" : Case Else : Out "  no match" : End Select
End Sub
CaseWithUndeclared : T "Case 2, other (undeclared, in a Sub)"
Call (1) : T "Call (1)"
Call 1 : T "Call 1"
Call "x" : T "Call ""x"""
Call (S) : T "Call (S)"
Dim c : c = 1
Call (c) : T "Call (c)"
Dim o
Set o = CreateObject() : T "CreateObject()"
c = Len() : T "Len()"
c = Left("abc") : T "Left(""abc"")"
Sub X(a)
  Out "  X ran"
End Sub
X X = Not y : T "X X = Not y"
