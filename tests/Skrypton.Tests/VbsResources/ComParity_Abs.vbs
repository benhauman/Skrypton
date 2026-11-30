' Parity script: the expected output (ComParity_Abs.expected.txt) was captured with Windows cscript.exe.
' The test runs this script through Skrypton (Out writes a line) and compares the output line by line.
' Abs keeps the subtype of its argument (issue #216)
Dim v
For Each v In Array(True, False, Empty, CByte(5), CInt(-3), CInt(-32768), CLng(-5), CLng(-2147483647), -2147483647 - 1, CSng(-1.5), -2.5, CCur(-1.25), #1/2/2020#, "-7", "3.5")
 Out TypeName(v) & " -> " & Abs(v) & " " & TypeName(Abs(v))
Next
Out IsNull(Abs(Null))
