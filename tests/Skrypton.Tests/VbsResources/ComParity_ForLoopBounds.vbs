' Parity script: the expected output (ComParity_ForLoopBounds.expected.txt) was captured with Windows cscript.exe.
' The test runs this script through Skrypton (Out writes a line) and compares the output line by line.
' For with a variable / string / fractional Step and loops that are not entered set the loop variable (issues #225, #247) (issue #247)
Dim i, n, s
n = 2
For i = 1 To 5 Step n : s = s & i : Next : Out s & "|" & i
n = -2 : s = ""
For i = 5 To 1 Step n : s = s & i : Next : Out s & "|" & i
n = "2" : s = ""
For i = 1 To 5 Step n : s = s & i : Next : Out s & "|" & i
n = 0.5 : s = ""
For i = 1 To 2 Step n : s = s & i & "," : Next : Out s & "|" & i
n = 2 : s = ""
For i = 5 To 1 Step n : s = s & i : Next : Out s & "[" & i & "]"
Dim a, b
i = 7 : For i = 1 To 0 : Next : Out i
i = 7 : For i = 1 To 5 Step -1 : Next : Out i
i = 7 : For i = 5 To 1 : Next : Out i
a = 5 : b = 1 : i = 7 : For i = a To b : Next : Out i
a = 1 : b = 5 : i = 7 : For i = a To b Step -1 : Next : Out i
Sub T(n)
  On Error Resume Next
  Dim k : k = 9
  For k = 3 To n : Next : Out k
  For k = n To 3 Step -1 : Next : Out k
End Sub
T 1
