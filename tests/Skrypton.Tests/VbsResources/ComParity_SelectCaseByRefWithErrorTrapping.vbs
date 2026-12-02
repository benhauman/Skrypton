' Parity script: the expected output (ComParity_SelectCaseByRefWithErrorTrapping.expected.txt) was captured with Windows cscript.exe.
' The test runs this script through Skrypton (Out writes a line) and compares the output line by line.
' Select Case on a ByRef argument with On Error Resume Next (issue #382)
Sub G(c)
    On Error Resume Next
    Select Case c
        Case "a": Out "is a"
        Case Else: Out "else " & c
    End Select
    c = c & "!"
End Sub
Dim v : v = "a" : G v : Out v
G "b"
Function F(ByRef n)
    On Error Resume Next
    Select Case n
        Case 1 : F = "one"
        Case 1 / 0 : F = "error case"
        Case Else : F = "other"
    End Select
    n = n + 1
End Function
Dim m : m = 1 : Out F(m) & " " & m
m = 5 : Out F(m) & " " & m
