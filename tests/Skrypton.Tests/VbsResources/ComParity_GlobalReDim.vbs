' Parity script: the expected output (ComParity_GlobalReDim.expected.txt) was captured with Windows cscript.exe.
' The test runs this script through Skrypton (Out writes a line) and compares the output line by line.
' ReDim of an undeclared variable of the script declares it (issue #231)
ReDim f(2) : f(0) = 1 : Out UBound(f)
ReDim Preserve f(4) : Out UBound(f) & " " & f(0)
Sub S
  ReDim f(6) : Out UBound(f)
End Sub
S
Out UBound(f)
Out TypeName(g) & " " & IsArray(g)
ReDim g(1)
Out TypeName(g) & " " & UBound(g)
Function UseG()
  UseG = UBound(g)
End Function
Out UseG()
Dim h
ReDim h(3)
Out UBound(h)
ReDim m(1, 2) : m(1, 2) = "x" : Out UBound(m, 2) & m(1, 2)
