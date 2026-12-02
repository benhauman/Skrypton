' Parity script: the expected output (ComParity_SubUsedAsValue.expected.txt) was captured with Windows cscript.exe.
' The test runs this script through Skrypton (Out writes a line) and compares the output line by line.
' A Sub of the script used as a value (x = S(1), If S(1), an argument, an operand) is error 13 before it runs; as a statement, a method of a class or through GetRef it runs
On Error Resume Next
Sub Foo(s)
  Out "  Foo ran " & s
End Sub
Sub Bar()
  Out "  Bar ran"
End Sub
Class C
  Sub M(s)
    Out "  M ran " & s
  End Sub
End Class
Sub T(label)
  Out label & ": " & Err.Number & " [" & Err.Description & "]" : Err.Clear
End Sub
x = Foo(1) : T "x = Foo(1)"
If Foo(2) Then Out "  then"
T "If Foo(2)"
Out Foo(3) : T "Echo Foo(3)"
y = Bar : T "y = Bar"
z = Bar() : T "z = Bar()"
Foo 4 : T "Foo 4"
Foo(5) : T "Foo(5)"
Call Foo(6) : T "Call Foo(6)"
Set o = New C
w = o.M(7) : T "w = o.M(7)"
o.M 8 : T "o.M 8"
v = 1 + Foo(9) : T "1 + Foo(9)"
Set r = GetRef("Foo")
u = r(10) : T "u = r(10)"
