' Parity script: the expected output (ComParity_Currency.expected.txt) was captured with Windows cscript.exe.
' The test runs this script through Skrypton (Out writes a line) and compares the output line by line.
' Currency: CCur rounds to 4 decimal places (of the exact Double), VarType 6, arithmetic, the range (issue #235)
Dim c : c = CCur(1.23456)
Out c & " " & VarType(c) & " " & TypeName(c) & " " & CStr(CCur(0.00005)) & " " & CCur(1.5) * CCur(2) & " " & CCur(0.00015) & " " & CCur(0.00025) & " " & CCur("1.23455") & " " & CCur(-1.23455)
Out CCur(1.2345) * CCur(1.5) & " " & (CCur(1) + 0.123456) & " " & (CCur(1) - 0.123456) & " " & CCur(10) / 3 & " " & TypeName(CCur(10) / 3) & " " & (CCur(2) * 1.23456) & " " & TypeName(CCur(2) * 1.23456) & " " & (CCur(2) * 3)
Out VarType(CCur(1) + 1) & " " & VarType(Abs(CCur(-1))) & " " & CCur(922337203685477) & " " & CCur(True) & " " & CCur(CByte(3))
On Error Resume Next
c = CCur(922337203685478) : Out "ov " & Err.Number
Out CCur(0.00005) & " " & CCur(0.00015) & " " & CCur(0.00025) & " " & CCur(0.00035) & " " & CCur(0.00045) & " " & CCur(0.00125) & " " & CCur(2.5) & " " & CCur(0.5) & " " & CCur(-0.00005) & " " & CCur(-0.00025) & " " & CCur(CSng(0.00025))
Dim v2, r2
On Error Resume Next
For Each v2 In Array("922337203685477.5807", "922337203685477.580701", "922337203685477.58075", "922337203685477.5808", "-922337203685477.5808", "-922337203685477.580801", "-922337203685477.5809")
 Err.Clear : r2 = CCur(v2)
 Out v2 & " -> " & Err.Number & " " & r2
Next
r2 = -CCur("922337203685477.5807") : Out Err.Number & " " & r : Err.Clear
r = -CCur("-922337203685477.5808") : Out Err.Number & " " & r
