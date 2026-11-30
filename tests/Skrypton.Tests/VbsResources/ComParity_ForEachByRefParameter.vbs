' Parity script: the expected output (ComParity_ForEachByRefParameter.expected.txt) was captured with Windows cscript.exe.
' The test runs this script through Skrypton (Out writes a line) and compares the output line by line.
' For Each over a ByRef parameter under On Error Resume Next (issue #198)
Function Identity(a) : Identity = a : End Function
Sub Report(c)
    Dim x, s
    On Error Resume Next
    For Each x In c
        s = s & x & ";"
    Next
    Out s
    For Each x In Identity(c)
        s = s & x & ","
    Next
    Out s
    c = Array(7)
End Sub
Sub NoTrap(c)
    Dim x, s
    For Each x In Identity(c)
        s = s & x & ","
    Next
    Out s
End Sub
Sub Bad(c)
    Dim x, s
    On Error Resume Next
    For Each x In c
        s = s & "in"
    Next
    Out s & "|" & Err.Number
End Sub
Dim a : a = Array(1, 2, 3)
Report a
Out a(0)
NoTrap a
Bad 5
Sub LoopVarIsParameter(c)
    On Error Resume Next
    Dim s
    For Each c In Array("x", "y")
        s = s & c
    Next
    Out s & "|" & IsEmpty(c)
End Sub
Dim v : v = 1
LoopVarIsParameter v
Out IsEmpty(v)
