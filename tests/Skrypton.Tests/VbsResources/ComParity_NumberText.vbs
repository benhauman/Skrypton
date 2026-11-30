' Parity script: the expected output (ComParity_NumberText.expected.txt) was captured with Windows cscript.exe.
' The test runs this script through Skrypton (Out writes a line) and compares the output line by line.
' The text of Doubles and Singles: small numbers without an exponent while they need at most 15 (7) decimal places (issue #234)
Dim v
For Each v In Array(0.00001, 0.0000001234, 1E-20, 0.0001, 1.5E-7, 123456789012345, 1234567890123456, 1E15, 1E16, 1.5E+20, -0.000012, 3.14159265358979, 1/3, 2/3*1E-10, 1E-15, 1.234E-16, 0.1+0.2, 100, 1.5, CSng(0.00001), CSng(1.5E-7), CSng(1E20), CSng(123456789), CSng(1/3))
 Out CStr(v)
Next
