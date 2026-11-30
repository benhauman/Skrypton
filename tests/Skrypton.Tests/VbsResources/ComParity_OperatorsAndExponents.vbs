' Parity script: the expected output (ComParity_OperatorsAndExponents.expected.txt) was captured with Windows cscript.exe.
' The test runs this script through Skrypton (Out writes a line) and compares the output line by line.
' ^ without spaces and number literals with a signed exponent (issues #217, #218) (issue #218)
Dim a, b : a = 3
Out CStr(2^3) & " " & -2^31 & " " & a^2 & " " & 2^-1 & " " & 2^a^2
b = 1E-5 : Out b * 100000 & " " & TypeName(b) & " " & 1E+2 & " " & 1E-2*3 & " " & 1e3 & " " & 2E10
Out 1.5E-7 * 1E7 & " " & 3.0E-3 & " " & .5E+1 & " " & 12.25e-2 & " " & 1E-5-1 & " " & a-1E2
Out TypeName(1E2) & " " & TypeName(1.5E-7) & " " & TypeName(&HE) & " " & &HE
