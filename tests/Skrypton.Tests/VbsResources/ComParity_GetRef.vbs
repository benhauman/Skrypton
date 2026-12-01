' Parity script: the expected output (ComParity_GetRef.expected.txt) was captured with Windows cscript.exe.
' The test runs this script through Skrypton (Out writes a line) and compares the output line by line.
' GetRef: a reference to a procedure of the script (issue #256)
Function Hello : Hello = "hi" : End Function
Function Add(a, b) : Add = a + b : End Function
Sub Inc(ByRef n) : n = n + 1 : End Sub
Class K
  Function M : M = "m" : End Function
  Function UseRef : Set UseRef = GetRef("Hello") : End Function
End Class
Dim f, x, kk
Set f = GetRef("Hello") : Out f()
Set f = GetRef("add") : Out f(2, 3)
Out TypeName(f) & " " & VarType(f) & " " & IsObject(f)
x = 5 : Set f = GetRef("Inc") : f x : Out x
Call f(x) : Out x
Set kk = New K : Set f = kk.UseRef() : Out f()
On Error Resume Next
Set f = GetRef("NoSuch") : Out "nosuch " & Err.Number : Err.Clear
Set f = GetRef("M") : Out "class method " & Err.Number : Err.Clear
Set f = GetRef("Add") : x = f(1) : Out "argcount " & Err.Number : Err.Clear
x = GetRef("Hello") : Out "no set " & Err.Number & " " & x : Err.Clear
Set f = GetRef(Null) : Out "null " & Err.Number : Err.Clear
