' Parity script: the expected output (ComParity_ExecuteCodeOfTheRunTime.expected.txt) was captured with Windows cscript.exe.
' The test runs this script through Skrypton (Out writes a line) and compares the output line by line.
' Execute / ExecuteGlobal / Eval with code that is built when the script runs (C3), in the code of the script: variables (implicit and Dim), procedures, Eval, ExecuteGlobal, a syntax error is an error when the statement runs (issue #256)
Dim declared
Function Twice(n) : Twice = n * 2 : End Function
Sub Hello(who) : Out "Hello " & who : End Sub
parts = Array("x = 5", "y = x + 1", "declared = ""d""", "Hello ""chunk""", "z = Twice(21)")
For Each p In parts
  Execute p
Next
Out "x=" & x & " y=" & y & " declared=" & declared & " z=" & z
e = "x * 10"
Out "Eval=" & Eval(e) & " " & Eval("x " & "= 5") & " " & TypeName(Eval("x = 5"))
ExecuteGlobal "g1 = " & "7"
Out "g1=" & g1
On Error Resume Next
bad = "x = (" : bad = bad & "1" : Execute bad
Out "syntax err=" & (Err.Number <> 0)
