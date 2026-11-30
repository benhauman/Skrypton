' Parity script: the expected output (ComParity_FormatDateTime.expected.txt) was captured with Windows cscript.exe.
' The test runs this script through Skrypton (Out writes a line) and compares the output line by line.
' FormatDateTime with every format, dates, times, numbers, strings, invalid formats (issue #239)
Dim d, t, r
d = #3/4/2020 5:06:07 PM# : t = #5:06:07 AM#
On Error Resume Next
Err.Clear : r = Empty : r = FormatDateTime(d) : Out "d -> " & Err.Number & " [" & r & "] " & TypeName(r)
Err.Clear : r = Empty : r = FormatDateTime(d, 0) : Out "d, 0 -> " & Err.Number & " [" & r & "] " & TypeName(r)
Err.Clear : r = Empty : r = FormatDateTime(d, 1) : Out "d, 1 -> " & Err.Number & " [" & r & "] " & TypeName(r)
Err.Clear : r = Empty : r = FormatDateTime(d, 2) : Out "d, 2 -> " & Err.Number & " [" & r & "] " & TypeName(r)
Err.Clear : r = Empty : r = FormatDateTime(d, 3) : Out "d, 3 -> " & Err.Number & " [" & r & "] " & TypeName(r)
Err.Clear : r = Empty : r = FormatDateTime(d, 4) : Out "d, 4 -> " & Err.Number & " [" & r & "] " & TypeName(r)
Err.Clear : r = Empty : r = FormatDateTime(t) : Out "t -> " & Err.Number & " [" & r & "] " & TypeName(r)
Err.Clear : r = Empty : r = FormatDateTime(t, 4) : Out "t, 4 -> " & Err.Number & " [" & r & "] " & TypeName(r)
Err.Clear : r = Empty : r = FormatDateTime(t, 2) : Out "t, 2 -> " & Err.Number & " [" & r & "] " & TypeName(r)
Err.Clear : r = Empty : r = FormatDateTime(0) : Out "0 -> " & Err.Number & " [" & r & "] " & TypeName(r)
Err.Clear : r = Empty : r = FormatDateTime(#1/2/2020#) : Out "#1/2/2020# -> " & Err.Number & " [" & r & "] " & TypeName(r)
Err.Clear : r = Empty : r = FormatDateTime(#1/2/2020#, 3) : Out "#1/2/2020#, 3 -> " & Err.Number & " [" & r & "] " & TypeName(r)
Err.Clear : r = Empty : r = FormatDateTime(d, 5) : Out "d, 5 -> " & Err.Number & " [" & r & "] " & TypeName(r)
Err.Clear : r = Empty : r = FormatDateTime(d, -1) : Out "d, -1 -> " & Err.Number & " [" & r & "] " & TypeName(r)
Err.Clear : r = Empty : r = FormatDateTime(Null) : Out "Null -> " & Err.Number & " [" & r & "] " & TypeName(r)
Err.Clear : r = Empty : r = FormatDateTime("3/4/2020") : Out """3/4/2020"" -> " & Err.Number & " [" & r & "] " & TypeName(r)
Err.Clear : r = Empty : r = FormatDateTime(43831.5) : Out "43831.5 -> " & Err.Number & " [" & r & "] " & TypeName(r)
Err.Clear : r = Empty : r = FormatDateTime(d, "2") : Out "d, ""2"" -> " & Err.Number & " [" & r & "] " & TypeName(r)
Err.Clear : r = Empty : r = FormatDateTime(d, 2.6) : Out "d, 2.6 -> " & Err.Number & " [" & r & "] " & TypeName(r)
