' Parity script: the expected output (ComParity_RoundOfDoubles.expected.txt) was captured with Windows cscript.exe.
' The test runs this script through Skrypton (Out writes a line) and compares the output line by line.
' Round of a Double: the value times 10 ^ decimal places rounded half to even (Round(1.275, 2) is 1.27); more than 16 decimal places is error 5 (issue #397)
Dim v, i, s
For Each v In Array(1.275, 2.675, 1.005, 1.015, 1.025, 1.035, 1.045, 2.5, 3.5, -1.245, 1.5 * 3.3, 0.125, 0.375, 4.35, 8.325, 1234.5675, 12345678.125, 0.1 + 0.2)
    Out v & " " & Round(v, 2) & " " & Round(v, 1) & " " & Round(v) & " " & Round(CSng(v), 2)
Next
Out Round(1/3, 16) & " " & Round(1E300, 2) & " " & Round(1E20, 5) & " " & Round(2.5E-10, 10) & " " & Round(CCur(2.675), 2) & " " & TypeName(Round(CSng(1.275), 2))
On Error Resume Next
v = Round(1.5, 17) : Out "17 decimal places " & Err.Number : Err.Clear
v = Round(1.5, -1) : Out "-1 decimal places " & Err.Number : Err.Clear
On Error GoTo 0
s = ""
For i = -2000 To 3000
    s = s & Round(i / 1000, 2) & " "
    If i Mod 250 = 0 Then Out s : s = ""
Next
Out s
