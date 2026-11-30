' Parity script: the expected output (ComParity_NestedSingleLineIf.expected.txt) was captured with Windows cscript.exe.
' The test runs this script through Skrypton (Out writes a line) and compares the output line by line.
' Nested single-line If: the Else belongs to the inner If (issue #224)
Dim a, b
For Each a In Array(0, 1)
For Each b In Array(0, 1)
If a Then If b Then Out a & b & " TT" Else Out a & b & " T-F"
If a Then Out a & b & " 3T" Else If b Then Out a & b & " 3FT" Else Out a & b & " 3FF"
Next
Next
If 1 Then If 0 Then Out "a" Else Out "b"
If 0 Then If 1 Then Out "c" Else Out "d"
If 1 Then If 1 Then Out "e" End If
Out "end"
