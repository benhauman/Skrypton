' Parity script: the expected output (ComParity_DateDiffIntervals.expected.txt) was captured with Windows cscript.exe.
' The test runs this script through Skrypton (Out writes a line) and compares the output line by line.
' DateDiff with all intervals, firstdayofweek, Null; WeekdayName with firstdayofweek (issue #255)
Dim r
Sub T(n, i, a, b)
  On Error Resume Next
  r = Empty
  r = DateDiff(i, a, b)
  If Err.Number <> 0 Then Out n & " " & i & " ERR " & Err.Number Else Out n & " " & i & " " & TypeName(r) & " " & r
End Sub
Sub T4(n, i, a, b, f)
  On Error Resume Next
  r = Empty
  r = DateDiff(i, a, b, f)
  If Err.Number <> 0 Then Out n & " " & i & " ERR " & Err.Number Else Out n & " " & i & " " & TypeName(r) & " " & r
End Sub
Dim intervals : intervals = Array("yyyy", "q", "m", "y", "d", "w", "ww", "h", "n", "s")
Dim pairs : pairs = Array( _
  Array(#1/1/2020#, #3/15/2021 10:00#), _
  Array(#3/15/2021 10:00#, #1/1/2020#), _
  Array(#1/1/2020 12:00#, #1/2/2020 11:00#), _
  Array(#1/2/2020 11:00#, #1/1/2020 12:00#), _
  Array(#12/31/2019 23:59:59#, #1/1/2020#), _
  Array(#1/4/2020#, #1/5/2020#), _
  Array(#1/5/2020#, #1/11/2020#), _
  Array(#1/1/2020 10:30:59#, #1/1/2020 11:29:00#), _
  Array(#1/1/2020 10:00:00 AM#, #1/1/2020 10:00:00 AM#), _
  Array(#1/1/1800#, #1/1/2020#), _
  Array(#1/1/1899 6:00#, #12/31/1899 18:00#))
Dim p, i, k
For k = 0 To UBound(pairs)
  For Each i In intervals
    T k, i, pairs(k)(0), pairs(k)(1)
  Next
Next
T "case", "YYYY", #1/1/2020#, #1/1/2021#
T "sp", " d", #1/1/2020#, #1/2/2020#
T "bad", "x", #1/1/2020#, #1/2/2020#
T "null1", "d", Null, #1/2/2020#
T "null2", "d", #1/2/2020#, Null
T "nulli", Null, #1/2/2020#, #1/3/2020#
T "str", "d", "1/1/2020", "1/5/2020"
T "num", "d", 1, 10
T "emp", "d", Empty, 10
T "bads", "d", "x", 10
T4 "mon", "ww", #1/1/2020#, #1/31/2020#, vbMonday
T4 "sat", "ww", #1/1/2020#, #1/31/2020#, 7
T4 "sys", "ww", #1/1/2020#, #1/31/2020#, 0
T4 "bad8", "ww", #1/1/2020#, #1/31/2020#, 8
T4 "monw", "w", #1/1/2020#, #1/31/2020#, vbMonday
T4 "mond", "d", #1/1/2020#, #1/31/2020#, vbMonday
T4 "nullf", "d", #1/1/2020#, #1/31/2020#, Null
On Error Resume Next
Out "5 args " & DateDiff("d", #1/1/2020#, #1/10/2020#, vbMonday, vbFirstFourDays)
Out "5 args ww " & DateDiff("ww", #1/1/2020#, #1/10/2020#, vbMonday, vbFirstFullWeek)
Out WeekdayName(1, False, vbMonday) & " " & WeekdayName(7, True, 2) & " " & WeekdayName(1, False, 0) & " " & WeekdayName(3, False, 7)
Out WeekdayName(1, False, 8)
Out "E " & Err.Number
