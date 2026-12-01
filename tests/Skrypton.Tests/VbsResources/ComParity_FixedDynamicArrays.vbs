' Parity script: the expected output (ComParity_FixedDynamicArrays.expected.txt) was captured with Windows cscript.exe.
' The test runs this script through Skrypton (Out writes a line) and compares the output line by line.
' Fixed and dynamic arrays: Erase, ReDim (error 10), UBound of an unallocated array (error 9), assignment (error 13) (issue #232)
Dim a(2), c(), z(1), d()
a(0) = 5
Erase a : Out UBound(a) & " " & IsEmpty(a(0))
On Error Resume Next
ReDim a(5) : Out "redim fixed " & Err.Number : Err.Clear
ReDim Preserve a(5) : Out "redim preserve fixed " & Err.Number : Err.Clear
Out UBound(c) : Out "ubound c() " & Err.Number : Err.Clear
Out LBound(c) : Out "lbound c() " & Err.Number : Err.Clear
z = 1 : Out "assign fixed " & Err.Number : Err.Clear
Out TypeName(z) & " " & UBound(z)
z = Array(1, 2) : Out "assign array to fixed " & Err.Number : Err.Clear
d = 1 : Out "assign dynamic " & Err.Number & " " & TypeName(d) : Err.Clear
ReDim d(3) : Out "redim dynamic " & Err.Number & " " & UBound(d) : Err.Clear
Erase d : Out "erase dynamic " & Err.Number : Err.Clear
Out UBound(d) : Out "ubound erased " & Err.Number : Err.Clear
Out TypeName(c) & " " & IsArray(c) & " " & TypeName(d)
For Each x In c : Out "x" : Next : Out "foreach c() " & Err.Number : Err.Clear
Dim e(1, 2) : e(1, 2) = 3 : Erase e : Out UBound(e, 2) & " " & IsEmpty(e(1, 2))
Dim s(1) : Set s(0) = New RegExp : Erase s : Out TypeName(s(0))
Dim d2(), v, w(1)
d2 = Array(1, 2) : Out "dyn = array " & Err.Number & " " & UBound(d2) : Err.Clear
Set d2 = Nothing : Out "set dyn " & Err.Number : Err.Clear
d2 = Empty : Out "dyn = empty " & Err.Number : Err.Clear
v = Array(1) : ReDim v(4) : Out "redim plain " & Err.Number & " " & UBound(v) : Err.Clear
Erase v : Out "erase plain array " & Err.Number & " " & TypeName(v) : Err.Clear
v = 5 : Erase v : Out "erase plain scalar " & Err.Number : Err.Clear
Sub Q
  Dim l(2), m()
  l(1) = 4
  Erase l : Out "local erase " & UBound(l) & " " & IsEmpty(l(1))
  ReDim l(3) : Out "local redim fixed " & Err.Number : Err.Clear
  Out UBound(m) : Out "local ubound m() " & Err.Number : Err.Clear
  m = 3 : Out "local assign m() " & Err.Number : Err.Clear
End Sub
Q
Class K
  Public f(2)
  Public g()
  Sub T
    Erase f : Out "class erase " & UBound(f)
    ReDim f(1) : Out "class redim fixed " & Err.Number : Err.Clear
    Out UBound(g) : Out "class ubound g() " & Err.Number : Err.Clear
  End Sub
End Class
Dim kk : Set kk = New K : kk.T
w(0) = 1 : Out Join(w, ",") & " " & Err.Number
