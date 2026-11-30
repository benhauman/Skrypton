' Parity script: the expected output (ComParity_ArrayCopy.expected.txt) was captured with Windows cscript.exe.
' The test runs this script through Skrypton (Out writes a line) and compares the output line by line.
' An array is a value: an assignment, a return value and a ByVal argument copy it, ByRef shares it (issue #203)
Sub Change(ByVal p)
    p(0) = 9
End Sub
Sub ChangeRef(p)
    p(1) = 8
End Sub
Function Ret(p) : Ret = p : End Function
Dim a, b, c, d
a = Array(1, 2)
b = a
b(0) = 5
c = Array(1, 2)
Change c
ChangeRef c
d = Ret(c)
d(0) = 7
Out a(0) & "|" & c(0) & "|" & c(1) & "|" & UBound(a) & "|" & Join(a, ",")
Dim dict
Dim m(1, 1), n, f(2), g, nested, copyNested, h, i, s
m(0, 0) = 1 : n = m : n(0, 0) = 2
Out m(0, 0) & "|" & n(0, 0) & "|" & UBound(n, 2)
f(0) = "a" : g = f : g(0) = "b" : Out f(0) & g(0)
nested = Array(Array(1, 2), 3) : copyNested = nested : copyNested(0)(0) = 9
Out nested(0)(0) & "|" & copyNested(0)(0)
Set dict = CreateObject("Scripting.Dictionary")
h = Array(1) : dict("k") = h : h(0) = 5 : Out dict("k")(0) & "|" & h(0)
Class Holder
    Public Items
    Sub Init(ByVal p) : p(0) = "changed" : Items = p : End Sub
    Sub Use(x) : Dim l : l = x : Init l : Out l(0) & "|" & Items(0) : End Sub
End Class
Dim o : Set o = New Holder
Dim arr : arr = Array("orig")
o.Use arr
Dim items : items = o.Items : Out arr(0) & "|" & items(0)
items(0) = "x" : Dim items2 : items2 = o.Items : Out items(0) & items2(0)
ReDim Preserve g(5) : Out UBound(f) & "|" & UBound(g)
Dim objs : objs = Array(dict) : Dim objs2 : objs2 = objs : objs2(0)("k") = "same" : Out dict("k")
Dim big(20000) : For i = 0 To UBound(big) : big(i) = i : s = s + big(i) : Next : Out s
Class LetTarget
    Property Let Value(ByVal p) : p(0) = "let" : Out p(0) : End Property
End Class
Dim letObject : Set letObject = New LetTarget
Dim letValue : letValue = Array("before")
letObject.Value = letValue
Out letValue(0)
