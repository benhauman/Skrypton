' Parity script: the expected output (ComParity_ExecuteGlobalDefinitions.expected.txt) was captured with Windows cscript.exe.
' The test runs this script through Skrypton (Out writes a line) and compares the output line by line.
' ExecuteGlobal with a Sub / Function of the run time: a procedure of the script (calls from the script, procedures, Execute, GetRef, ByRef, redefinition) (issue #256)
code = "Function Twice(n) : Twice = n * 2 : End Function"
code = code & vbCrLf & "Sub Hello(who) : Out ""Hello "" & who : End Sub"
ExecuteGlobal code
Out "Twice=" & Twice(21)
Hello "script"
Call Hello("call")
Execute "Hello ""from Execute"""
Sub P : Hello "from P" : Out "in P " & Twice(5) : End Sub
P
Set f = GetRef("Twice")
Out "GetRef=" & f(4)
c2 = "Function Twice(n) : Twice = n * 3 : End Function"
c2 = c2 & ""
ExecuteGlobal c2
Out "redefined=" & Twice(2)
Function Base(n) : Base = n + 1000 : End Function
total = 5
c3 = "Sub AddTo(ByRef v, n) : v = v + n : total = total + n : End Sub"
c3 = c3 & vbCrLf & "Function UsesBase(n) : UsesBase = Base(n) + Twice(n) : End Function"
ExecuteGlobal c3
x = 1
AddTo x, 10
Out "ByRef x=" & x & " total=" & total & " UsesBase=" & UsesBase(1)
