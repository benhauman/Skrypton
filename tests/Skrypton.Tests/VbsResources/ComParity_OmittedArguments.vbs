' Parity script: the expected output (ComParity_OmittedArguments.expected.txt) was captured with Windows cscript.exe.
' The test runs this script through Skrypton (Out writes a line) and compares the output line by line.
' Omitted arguments of built-in functions; Split with count and compare (issue #284)
Dim r
On Error Resume Next
Sub Q(a)
 Out UBound(a) & ":" & Join(a, "|")
End Sub
Sub T(n)
 If Err.Number <> 0 Then Out n & " -> ERR " & Err.Number Else Out n & " -> " & TypeName(r) & " [" & r & "]"
 Err.Clear
 r = Empty
End Sub
r = FormatNumber(-1.5, 2, , True) : T "FormatNumber(-1.5, 2, , True)"
r = FormatNumber(1234.5, , , , False) : T "FormatNumber(1234.5, , , , False)"
r = FormatCurrency(-1, , , False) : T "FormatCurrency(-1, , , False)"
r = FormatPercent(0.5, , True) : T "FormatPercent(0.5, , True)"
r = InStr(, "abc", "b") : T "InStr(, abc, b)"
r = Replace("abcb", "b", "x", , , 1) : T "Replace(abcb, b, x, , , 1)"
r = Replace("abcb", "b", "x", , 1) : T "Replace(abcb, b, x, , 1)"
r = Join(Split("a,b", ",", , 1), "|") : T "Split(a,b , , , 1)"
r = InStrRev("abcb", "b", , 1) : T "InStrRev(abcb, b, , 1)"
r = Join(Filter(Array("a","b"), "a", , 1), "|") : T "Filter(.., a, , 1)"
r = WeekdayName(1, , 1) : T "WeekdayName(1, , 1)"
r = DatePart("d", #1/2/2020#, , 1) : T "DatePart(d, date, , 1)"
r = TypeName(Array(1, , 2)(1)) : T "Array(1, , 2)(1)"
Q Split("a,b,c", ",", 2)
Q Split("a,b,c", ",", -1)
Q Split("aXbxc", "x", -1, 1)
Q Split("aXbxc", "x", -1, 0)
Q Split("aXbxc", "x", 2, 1)
Q Split("a,b,c", ",", 0)
Q Split("", ",")
Q Split("abc", "")
Q Split("a  b")
On Error Resume Next
Q Split("a,b", ",", -2)
Out "Err " & Err.Number
Err.Clear
Q Split("a,b", ",", -1, 2)
Out "Err " & Err.Number
Err.Clear
Q Split(Null)
Out "Err " & Err.Number
