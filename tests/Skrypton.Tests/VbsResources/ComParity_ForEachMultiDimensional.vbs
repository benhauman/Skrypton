' Parity script: the expected output (ComParity_ForEachMultiDimensional.expected.txt) was captured with Windows cscript.exe.
' The test runs this script through Skrypton (Out writes a line) and compares the output line by line.
' For Each over multi-dimensional arrays: the first index varies fastest (issue #230)
Dim a(1, 1), b(2, 1, 1), x, s, i, j, k
a(0,0) = "a" : a(1,0) = "b" : a(0,1) = "c" : a(1,1) = "d"
For Each x In a : s = s & x : Next : Out s
s = ""
For i = 0 To 2 : For j = 0 To 1 : For k = 0 To 1 : b(i, j, k) = i & j & k : Next : Next : Next
For Each x In b : s = s & x & " " : Next : Out s
s = "" : For Each x In Array(1, 2) : s = s & x : Next : Out s
Dim e() : ReDim e(1, 0) : e(0, 0) = 1 : e(1, 0) = 2 : s = "" : For Each x In e : s = s & x : Next : Out s
