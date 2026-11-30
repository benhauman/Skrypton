' Parity script: the expected output (ComParity_DateSerial.expected.txt) was captured with Windows cscript.exe.
' The test runs this script through Skrypton (Out writes a line) and compares the output line by line.
' DateSerial with parts out of range, two-digit and three-digit years (issue #238)
Dim r
On Error Resume Next
Err.Clear : r = Empty : r = DateSerial(2020,2,30) : Out "2020,2,30 -> " & Err.Number & " " & r
Err.Clear : r = Empty : r = DateSerial(2020,0,0) : Out "2020,0,0 -> " & Err.Number & " " & r
Err.Clear : r = Empty : r = DateSerial(2020,-1,31) : Out "2020,-1,31 -> " & Err.Number & " " & r
Err.Clear : r = Empty : r = DateSerial(99,1,1) : Out "99,1,1 -> " & Err.Number & " " & r
Err.Clear : r = Empty : r = DateSerial(29,1,1) : Out "29,1,1 -> " & Err.Number & " " & r
Err.Clear : r = Empty : r = DateSerial(0,1,1) : Out "0,1,1 -> " & Err.Number & " " & r
Err.Clear : r = Empty : r = DateSerial(100,1,1) : Out "100,1,1 -> " & Err.Number & " " & r
Err.Clear : r = Empty : r = DateSerial(99,14,10) : Out "99,14,10 -> " & Err.Number & " " & r
Err.Clear : r = Empty : r = DateSerial(2017,13,1) : Out "2017,13,1 -> " & Err.Number & " " & r
Err.Clear : r = Empty : r = DateSerial(2020,1,-1) : Out "2020,1,-1 -> " & Err.Number & " " & r
Err.Clear : r = Empty : r = DateSerial(2020,12,32) : Out "2020,12,32 -> " & Err.Number & " " & r
Err.Clear : r = Empty : r = DateSerial(2020,1,400) : Out "2020,1,400 -> " & Err.Number & " " & r
Err.Clear : r = Empty : r = DateSerial(1999,1,1) : Out "1999,1,1 -> " & Err.Number & " " & r
Err.Clear : r = Empty : r = DateSerial(9999,12,31) : Out "9999,12,31 -> " & Err.Number & " " & r
Err.Clear : r = Empty : r = DateSerial(10000,1,1) : Out "10000,1,1 -> " & Err.Number & " " & r
Err.Clear : r = Empty : r = DateSerial(-1,1,1) : Out "-1,1,1 -> " & Err.Number & " " & r
Err.Clear : r = Empty : r = DateSerial(2020,2.5,1) : Out "2020,2.5,1 -> " & Err.Number & " " & r
Err.Clear : r = Empty : r = DateSerial(2020,1,1.5) : Out "2020,1,1.5 -> " & Err.Number & " " & r
Err.Clear : r = Empty : r = DateSerial(2020,1,0) : Out "2020,1,0 -> " & Err.Number & " " & r
Err.Clear : r = Empty : r = DateSerial(99,0,1) : Out "99,0,1 -> " & Err.Number & " " & r
Err.Clear : r = Empty : r = DateSerial(2020,26,1) : Out "2020,26,1 -> " & Err.Number & " " & r
Err.Clear : r = Empty : r = DateSerial(100,0,1) : Out "100,0,1 -> " & Err.Number & " " & r
Err.Clear : r = Empty : r = DateSerial(100,1,0) : Out "100,1,0 -> " & Err.Number & " " & r
Err.Clear : r = Empty : r = DateSerial("2020","3","4") : Out """2020"",""3"",""4"" -> " & Err.Number & " " & r
