' Parity script: the expected output (ComParity_AscAnsi.expected.txt) was captured with Windows cscript.exe.
' The test runs this script through Skrypton (Out writes a line) and compares the output line by line.
' Asc of the characters of the ANSI code page, Len / Asc / AscW of byte strings (issue #237)
Dim i, s
For Each i In Array(65, 128, 150, 163, 200, 233, 255)
 s = s & Asc(Chr(i)) & ","
Next
Out s
Out Asc(ChrW(8364)) & " " & Asc(ChrW(1000)) & " " & LenB(ChrB(65)) & " " & AscB(ChrB(200)) & " " & Asc("abc") & " " & AscW(ChrW(8364))
Dim r
On Error Resume Next
r = Len(ChrB(65)) : Out "len " & Err.Number & " " & r : Err.Clear
r = AscW(ChrB(65)) : Out "ascw " & Err.Number & " " & r : Err.Clear
r = Asc(ChrB(65)) : Out "asc " & Err.Number & " " & r : Err.Clear
r = AscW(ChrB(65) & ChrB(66)) : Out "ascw2 " & Err.Number & " " & r : Err.Clear
r = Len(ChrB(65) & ChrB(66)) : Out "len2 " & Err.Number & " " & r : Err.Clear
r = AscB(ChrB(200)) : Out "ascb " & Err.Number & " " & r : Err.Clear
