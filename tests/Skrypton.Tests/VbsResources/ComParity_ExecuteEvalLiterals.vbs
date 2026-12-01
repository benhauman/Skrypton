' Parity script: the expected output (ComParity_ExecuteEvalLiterals.expected.txt) was captured with Windows cscript.exe.
' The test runs this script through Skrypton (Out writes a line) and compares the output line by line.
' Execute / ExecuteGlobal / Eval with code known at translation time (a literal, a constant expression, a variable assigned once) (issue #256)
Function F(n) : F = n * 3 : End Function
Sub P : Out "P called x=" & x : End Sub
' EX-A: Execute with a literal, at script level
Execute "x = 5 : P"
Out "EX-A1 x=" & x
' EX-A / EX-S3: Eval with a literal ("=" is a comparison)
Out "EX-A2 " & Eval("x * 2") & " " & Eval("F(3)") & " " & Eval("x = 5") & " " & TypeName(Eval("x = 5")) & " x=" & x
' EX-A: Execute(...) in brackets, Eval in an expression
Execute("y = 7")
Out "EX-A3 y=" & y & " " & (Eval("y + 1") * 2)
' EX-B: a constant expression
Const PART = "z = "
Execute PART & "9" & " : z = z + 1"
Out "EX-B1 z=" & z & " " & Eval("""a"" & " & """b""")
Execute "w1 = 1" & vbCrLf & "w2 = 2"
Out "EX-B2 " & w1 & w2
' EX-C1: a variable assigned once from a constant
code = "v = 11"
Execute code
Out "EX-C1 v=" & v
' EX-S1: Execute in a procedure uses the local scope
Sub Q
  Dim loc : loc = 1
  Execute "loc = loc + 41 : newLocal = 3"
  Out "EX-S1 loc=" & loc & " newLocal=" & newLocal & " " & Eval("loc + newLocal")
End Sub
Q
Out "EX-S1 after [" & newLocal & "] [" & loc & "]"
' EX-S2 / EX-S5: ExecuteGlobal in a procedure - global scope, definitions
Sub R
  Dim g : g = "local"
  ExecuteGlobal "g = ""global"" : Function Sq(n) : Sq = n * n : End Function"
  Out "EX-S2 in R g=" & g
End Sub
R
Out "EX-S2 g=" & g & " Sq(4)=" & Sq(4)
' ExecuteGlobal at script level with a Sub and a Dim
ExecuteGlobal "Dim dg : dg = 3 : Sub Hello : Out ""Hello "" & dg : End Sub"
Hello
' EX-S7: only when the statement runs
If False Then Execute "never = 1"
Out "EX-S7 [" & never & "]"
' single-line If with Execute
If True Then Execute "sl = 1 : sl2 = 2" Else Execute "sl = 9"
Out "single-line If " & sl & sl2
' nested Execute
Execute "Execute ""nest = 5"""
Out "nested " & nest
' EX-S1: Execute in a procedure - local variables (used before, Dim, parameter) stay local, a new name is a global variable
Sub T1
  a = 1
  Execute "a = 2"
  Out "T1 local a=" & a
End Sub
T1
Out "T1 global a=[" & a & "]"
Sub T2
  Execute "b = 2"
  Out "T2 in b=" & b
  b = 3
  Out "T2 in after b=" & b
End Sub
T2
Out "T2 global b=[" & b & "]"
Sub T3
  Execute "Dim d : d = 1"
  Out "T3 in d=" & d
End Sub
T3
Out "T3 global d=[" & d & "]"
Sub T4(p4)
  Execute "p4 = p4 + 1 : q4 = p4"
  Out "T4 p4=" & p4 & " q4=" & q4
End Sub
T4 5
Out "T4 global q4=[" & q4 & "] p4=[" & p4 & "]"
