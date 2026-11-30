' Parity script: the expected output (ComParity_ClassVariableIndex.expected.txt) was captured with Windows cscript.exe.
' The test runs this script through Skrypton (Out writes a line) and compares the output line by line.
' Indexing an array in a variable of a class through the member access: o.Items(0), o.Items(0) = value (issue #210)
Class Holder
    Public Items, Grid, Empty1, Dict
    Private Hidden
    Sub Init : Hidden = Array(1, 2) : Hidden(1) = 5 : Out Hidden(1) & "|" & Me.Items(0) : End Sub
    Public Function F() : F = Array(4) : End Function
End Class
Dim o : Set o = New Holder
o.Items = Array(3, 4)
Out o.Items(0) & "|" & o.Items(1) & "|" & UBound(o.Items)
o.Items(0) = 7
Out o.Items(0)
Dim g(1, 1) : o.Grid = g : o.Grid(1, 1) = "x" : Out o.Grid(1, 1)
o.Init
Set o.Dict = CreateObject("Scripting.Dictionary")
o.Dict("k") = 1 : Out o.Dict("k")
o.Items = Array(Array(1, 2))
Out o.Items(0)(1)
On Error Resume Next
Out o.Empty1(0) : Out Err.Number : Err.Clear
o.Empty1(0) = 1 : Out Err.Number : Err.Clear
Out o.Items(5) : Out Err.Number : Err.Clear
Out o.F(0) : Out Err.Number : Err.Clear
Class Values
 Public V
End Class
Dim v : Set v = New Values
Dim x
For Each x In Array(Empty, 5, "ab", Null)
 v.V = x
 Out v.V(0) : Out Err.Number : Err.Clear
 v.V(0) = 1 : Out Err.Number : Err.Clear
Next
Set v.V = Nothing
Out v.V(0) : Out Err.Number : Err.Clear
v.V(0) = 1 : Out Err.Number : Err.Clear
