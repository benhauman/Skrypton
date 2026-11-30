' Parity script: the expected output (ComParity_ConversionOfLiterals.expected.txt) was captured with Windows cscript.exe.
' The test runs this script through Skrypton (Out writes a line) and compares the output line by line.
' CInt / CLng / CDbl around a number literal keep their result type (issue #199)
Out TypeName(CLng(7)) & "|" & TypeName(CDbl(13)) & "|" & TypeName(CDbl(100388)) & "|" & TypeName(CLng(7.0))
Out TypeName(CInt(7)) & "|" & TypeName(CLng(40000)) & "|" & TypeName(CDbl(1.5)) & "|" & TypeName(CInt(7.0)) & "|" & TypeName(CDbl(3000000000))
Out TypeName(CLng(-7)) & "|" & TypeName(CDbl(-13)) & "|" & TypeName(CInt(-40000 / 2)) & "|" & TypeName(CLng(&H10)) & "|" & TypeName(CDbl(&H10))
Out CLng(7.5) & "|" & CInt(2.5) & "|" & CLng(3.5) & "|" & CDbl(1) / 3
Dim x : x = 5
Out (x = CLng(5)) & "|" & (CDbl(5) = x) & "|" & TypeName(CSng(2)) & "|" & TypeName(CByte(2)) & "|" & TypeName(CCur(2))
