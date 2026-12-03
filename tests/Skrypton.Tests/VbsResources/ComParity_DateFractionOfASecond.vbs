' Parity script: the expected output (ComParity_DateFractionOfASecond.expected.txt) was captured with Windows cscript.exe.
' The test runs this script through Skrypton (Out writes a line) and compares the output line by line.
' A date with a fraction of a second is shown and taken apart rounded to the closest second; a number keeps its fraction as a date (issue #401)
Dim v, t, d, i, s
For Each v In Array(1.4, 1.5, 1.6, 2.5, 59.5, 59.6, 86399.5, 86399.6, 0.49)
    t = v / 86400
    Out v & ": " & CDate(t) & " | " & Second(t) & " " & Minute(t) & " " & Hour(t) & " " & Day(t) & " | " & DateDiff("s", 0, t) & " | " & DateAdd("s", 0, t) & " | " & FormatDateTime(t, 3) & " | " & TimeValue(CDate(t)) & " | " & CDbl(CDate(t))
Next
d = #1/1/2000# + 86399.6 / 86400 : Out d & " " & Day(d) & " " & FormatDateTime(d) & " " & Weekday(d) & " " & DatePart("s", d)
For Each v In Array(86399.6, 86369.6, 3599.5, 1.6)
    t = 36526 + v / 86400
    Out FormatDateTime(t, 3) & " | " & FormatDateTime(t, 4) & " | " & TimeValue(CDate(t)) & " | " & FormatDateTime(t, 1) & " | " & FormatDateTime(t, 2) & " | " & FormatDateTime(t, 0) & " | " & DateValue(CDate(t))
Next
For i = 0 To 600
    t = 36526 + (i * 28.83 + 0.5) / 86400
    s = s & CStr(CDate(t)) & "|" & Second(t) & "|" & DateDiff("s", #1/1/2000#, t) & "|" & FormatDateTime(t, 3) & "|" & FormatDateTime(t, 4) & "|" & TimeValue(CDate(t)) & "|" & DatePart("n", t) & ";"
    If i Mod 30 = 0 Then Out s : s = ""
Next
Out s
d = #1/1/2000 10:00:00 AM# : For i = 1 To 200 : d = d + 1.37 / 86400 : Next : Out d & " " & Second(d)
