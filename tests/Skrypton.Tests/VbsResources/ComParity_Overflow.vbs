' Parity script: the expected output (ComParity_Overflow.expected.txt) was captured with Windows cscript.exe.
' The test runs this script through Skrypton (Out writes a line) and compares the output line by line.
' Overflow of Double / Single results and of CDbl / CSng / CByte (issue #236)
Dim x
On Error Resume Next
Err.Clear : x = Empty : x = 1E308 * 10 : Out "1E308 * 10 -> " & Err.Number & " " & TypeName(x)
Err.Clear : x = Empty : x = 1E308 + 1E308 : Out "1E308 + 1E308 -> " & Err.Number & " " & TypeName(x)
Err.Clear : x = Empty : x = -1E308 - 1E308 : Out "-1E308 - 1E308 -> " & Err.Number & " " & TypeName(x)
Err.Clear : x = Empty : x = 1E308 / 0.1 : Out "1E308 / 0.1 -> " & Err.Number & " " & TypeName(x)
Err.Clear : x = Empty : x = 1E200 ^ 2 : Out "1E200 ^ 2 -> " & Err.Number & " " & TypeName(x)
Err.Clear : x = Empty : x = Exp(710) : Out "Exp(710) -> " & Err.Number & " " & TypeName(x)
Err.Clear : x = Empty : x = Exp(709) : Out "Exp(709) -> " & Err.Number & " " & TypeName(x)
Err.Clear : x = Empty : x = CSng(1E39) : Out "CSng(1E39) -> " & Err.Number & " " & TypeName(x)
Err.Clear : x = Empty : x = CSng(-1E39) : Out "CSng(-1E39) -> " & Err.Number & " " & TypeName(x)
Err.Clear : x = Empty : x = CSng(3E38) : Out "CSng(3E38) -> " & Err.Number & " " & TypeName(x)
Err.Clear : x = Empty : x = CDbl("1.7976931348623157E308") : Out "CDbl(""1.7976931348623157E308"") -> " & Err.Number & " " & TypeName(x)
Err.Clear : x = Empty : x = CDbl("1.8E308") : Out "CDbl(""1.8E308"") -> " & Err.Number & " " & TypeName(x)
Err.Clear : x = Empty : x = CSng(1E38) * CSng(10) : Out "CSng(1E38) * CSng(10) -> " & Err.Number & " " & TypeName(x)
Err.Clear : x = Empty : x = CLng(2147483648) : Out "CLng(2147483648) -> " & Err.Number & " " & TypeName(x)
Err.Clear : x = Empty : x = CInt(32768) : Out "CInt(32768) -> " & Err.Number & " " & TypeName(x)
Err.Clear : x = Empty : x = CByte(256) : Out "CByte(256) -> " & Err.Number & " " & TypeName(x)
Err.Clear : x = Empty : x = -CDbl("1.7976931348623157E308") : Out "-CDbl(""1.7976931348623157E308"") -> " & Err.Number & " " & TypeName(x)
Err.Clear : x = Empty : x = Log(0) : Out "Log(0) -> " & Err.Number & " " & TypeName(x)
Err.Clear : x = Empty : x = Sqr(-1) : Out "Sqr(-1) -> " & Err.Number & " " & TypeName(x)
Err.Clear : x = Empty : x = 1E308 * -10 : Out "1E308 * -10 -> " & Err.Number & " " & TypeName(x)
Err.Clear : x = Empty : x = CDbl(1E30) * 2 : Out "CDbl(1E30) * 2 -> " & Err.Number & " " & TypeName(x)
Err.Clear : x = Empty : x = CDbl(1E30) : Out "CDbl(1E30) -> " & Err.Number & " " & TypeName(x)
Err.Clear : x = Empty : x = CDbl("1E30") : Out "CDbl(""1E30"") -> " & Err.Number & " " & TypeName(x)
Err.Clear : x = Empty : x = CDbl(1E308) * 1E308 : Out "CDbl(1E308) * 1E308 -> " & Err.Number & " " & TypeName(x)
Err.Clear : x = Empty : x = 1E300 * 1E10 / 1E10 : Out "1E300 * 1E10 / 1E10 -> " & Err.Number & " " & TypeName(x)
Err.Clear : x = Empty : x = CSng(1E30) + CSng(1E30) : Out "CSng(1E30) + CSng(1E30) -> " & Err.Number & " " & TypeName(x)
Dim v, r2
For Each v In Array(Null, Empty, "", 255.5, 254.5, -0.4, -0.5, -0.6, "256", 256, 255, "12", True, 2.5, 3.5)
 Err.Clear : r2 = Empty : r2 = CByte(v)
 Out TypeName(v) & " " & v & " -> " & Err.Number & " " & TypeName(r2) & " " & r2
Next
