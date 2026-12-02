' Parity script: the expected output (ComParity_NegativeZeroAndExponent.expected.txt) was captured with Windows cscript.exe.
' The test runs this script through Skrypton (Out writes a line) and compares the output line by line.
' A negative zero is 0; a number below 1 that needs more than 15 decimal places (7 for a Single) is written with the exponent (issue #375)
Out "negative zero " & Round(-0.4) & " " & Fix(-0.5) & " " & (-1.5 * 0) & " " & Int(-0.2 * 0) & " " & -CDbl(0) & " " & Round(CSng(-0.4)) & " " & Round(-0.04, 1) & " " & CStr(-0.0 * 1)
Dim z : z = Round(-0.4) : Out "negative zero value " & TypeName(z) & " " & (z = 0) & " " & FormatNumber(-0.0001, 2)
Out "exponent " & 1/30 & " " & CSng(1/30) & " " & CStr(-0.0631 / 7) & " " & 2/3000000 & " " & 1/7000 & " " & CSng(1/70)
Out "fixed " & 0.012345678901234 & " " & 0.5 & " " & 1/3 & " " & -1/3 & " " & 0.00001 & " " & 1.5E-7 & " " & CSng(1/7) & " " & CSng(0.001)
Out "large " & 1E-20 & " " & 123456789012345678 & " " & 1 / (1/30)
