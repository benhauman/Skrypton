' Parity script: the expected output (ComParity_SelectCase.expected.txt) was captured with Windows cscript.exe.
' The test runs this script through Skrypton (Out writes a line) and compares the output line by line.
' Select Case: values that are expressions, a statement after the value on the same line, Null (issues #233, #246) (issue #246)
Dim x, y, r : x = 3
Function Pick(v)
    Select Case v
        Case 1, 9 : Pick = "one-or-nine"
        Case x + 2 : Pick = "x+2"
        Case (x * 2) : Pick = "x*2"
        Case "A" Pick = "letter A"
        Case 3 Pick = "three"
        Case Else Pick = "else"
    End Select
End Function
For Each y In Array(1, 9, 11, 5, 6, 3, 7)
    r = r & Pick(y) & ";"
Next
Out r
Select Case True
    Case x > 2 : Out "big x"
    Case Else : Out "small x"
End Select
Select Case False
    Case x > 2, x < 0
        Out "between"
    Case Else
        Out "outside"
End Select
Select Case x ' comment
    Case 3 ' comment
        Out "three again"
End Select
Select Case Null
    Case 1 : Out "one"
    Case Else : Out "null else"
End Select
Select Case 1
    Case Null : Out "case null"
    Case Else : Out "1 else"
End Select
Select Case Empty
    Case 0 : Out "empty is 0"
End Select
