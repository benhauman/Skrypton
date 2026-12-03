' Parity script: the expected output (ComParity_AssignmentToProcedure.expected.txt) was captured with Windows cscript.exe.
' The test runs this script through Skrypton (Out writes a line) and compares the output line by line.
' An assignment to a Sub / Function of the script compiles and is error 501 (Illegal assignment) when it runs - after the value, whose own error comes first (issue #405)
Sub LogText(s) : Out "LogText " & s : End Sub
Function Other() : Other = 1 : End Function
Function Rhs() : Out "rhs evaluated" : Rhs = 5 : End Function
Class Holder : Public V : End Class
Sub Main(flag)
    Out "before"
    If flag Then LogText = "x"
    Out "after"
End Sub
Main False
Sub Assignments()
    On Error Resume Next
    LogText = "y" : Out "Sub " & Err.Number & " " & Err.Description : Err.Clear
    Other = 2 : Out "Function " & Err.Number & " " & Err.Description : Err.Clear
    LogText = Rhs() : Out "value first " & Err.Number : Err.Clear
    LogText = 1 / 0 : Out "error of the value " & Err.Number : Err.Clear
    Set LogText = Nothing : Out "Set Sub " & Err.Number : Err.Clear
    Assignments = 1 : Out "own Sub " & Err.Number : Err.Clear
End Sub
Assignments
On Error Resume Next
LogText = "z" : Out "global Sub " & Err.Number : Err.Clear
Other = 3 : Out "global Function " & Err.Number : Err.Clear
Out "Other still " & Other()
