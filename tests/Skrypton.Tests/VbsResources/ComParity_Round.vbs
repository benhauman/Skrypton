' Parity script: the expected output (ComParity_Round.expected.txt) was captured with Windows cscript.exe.
' The test runs this script through Skrypton (Out writes a line) and compares the output line by line.
' Round keeps the subtype of its argument (issue #220)
Dim v, s
On Error Resume Next
For Each v In Array(Empty, True, False, CByte(3), CInt(-7), CLng(100000), CSng(2.5), CSng(3.5), 2.5, 3.5, -2.5, 1.005, CCur(2.5), CCur(1.2346), #1/2/2020 6:00:00 PM#, "2.5", "x")
 Err.Clear : s = Round(v)
 If Err.Number = 0 Then Out TypeName(v) & " " & v & " -> " & TypeName(s) & " " & s Else Out TypeName(v) & " E" & Err.Number
 Err.Clear : s = Round(v, 2)
 If Err.Number = 0 Then Out "  ,2 -> " & TypeName(s) & " " & s Else Out "  ,2 E" & Err.Number
Next
Out IsNull(Round(Null)) & " " & Round(1.005, 2) & " " & Round(2.675, 2) & " " & Round(-1.5) & " " & Round(0.5) & " " & Round(1234.5678, 3)
Err.Clear : s = Round(1.5, -1) : Out "neg " & Err.Number
Err.Clear : s = Round(1.5, 2.6) : Out "frac " & Err.Number & " " & s
On Error Resume Next
Dim x : x = Round(Null) : Out Err.Number & " " & IsNull(x)
Err.Clear
Out Round(1.005, 2) & " " & Round(2.675, 2) & " " & Round(-1.5) & " " & Round(0.5) & " " & Round(1234.5678, 3) & " " & Round(0.125, 2) & " " & Round(2.5E15 + 0.5) & " " & Round(123456789.125, 2)
