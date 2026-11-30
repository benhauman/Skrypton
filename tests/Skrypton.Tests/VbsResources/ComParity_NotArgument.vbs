' Parity script: the expected output (ComParity_NotArgument.expected.txt) was captured with Windows cscript.exe.
' The test runs this script through Skrypton (Out writes a line) and compares the output line by line.
' A call without brackets whose first argument starts with Not (issue #250)
Sub S(v) : Out TypeName(v) & " " & v : End Sub
Sub T(a, b) : Out a & "|" & b : End Sub
Dim y : y = False
S Not y
S Not 1 = 2
T Not y, 5
T Not 0, Not -1
Out Not 1 = 2
Call S(Not y)
S (Not y)
Dim z : z = Not y : S z
S -1
