' Parity script: the expected output (ComParity_BuiltInNamesAsVariables.expected.txt) was captured with Windows cscript.exe.
' The test runs this script through Skrypton (Out writes a line) and compares the output line by line.
' A built-in function name (Log, Len, Left, Array, Date, Time, Abs, Space) as a parameter or a variable (issue #197)
Function Twice(log)
    Twice = log & log
End Function
Out Twice("ab")
Function Join4(len, left, array, x)
    Join4 = len & left & array & x
End Function
Out Join4(1, 2, 3, 4)
Sub ByValByRef(ByVal date, ByRef time)
    date = date + 1
    time = "t"
    Out date
End Sub
Dim q : ByValByRef 1, q
Out q
Dim abs : abs = 5
Out abs
Dim space : space = "s"
Out space
Out Log(1) & "|" & Len("abc") & "|" & Left("abc", 1)
