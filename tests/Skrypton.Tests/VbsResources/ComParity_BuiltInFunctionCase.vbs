' Parity script: the expected output (ComParity_BuiltInFunctionCase.expected.txt) was captured with Windows cscript.exe.
' The test runs this script through Skrypton (Out writes a line) and compares the output line by line.
' Built-in functions in any case (int, INT, string, join) inside procedures (issue #251)
Function Half(n) : Half = int(n / 2) : End Function
Function Up(n) : Up = INT(n + 0.5) & iNt(1.5) : End Function
Function Rep(n) : Rep = string(n, "a") & String(2, "b") & STRING(1, 66) : End Function
Function J(a) : J = join(a, "-") & JOIN(a) : End Function
Sub S : Dim x : x = int(3.7) : Out x & " " & cstr(int(-2.5)) & " " & lcase("AB") & " " & ubound(array(1,2)) : End Sub
Out Half(7) & " " & Up(2.4) & " " & Rep(3) & " " & J(Array("x","y"))
S
Out int(9.9) & string(2, "z")
