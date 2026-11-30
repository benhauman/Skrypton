' Parity script: the expected output (ComParity_PropertyParameters.expected.txt) was captured with Windows cscript.exe.
' The test runs this script through Skrypton (Out writes a line) and compares the output line by line.
' Property Get / Let / Set with parameters and a Default Property with parameters (issue #248)
Class C
    Private d(2)
    Public Property Get Item(i) : Item = d(i) : End Property
    Public Property Let Item(i, v) : d(i) = v : End Property
End Class
Class Grid
    Private m
    Public Default Property Get Cell(r, c) : Cell = r * 10 + c : End Property
    Public Property Set Obj(k, o) : Set m = o : End Property
    Public Property Get Obj(k) : Set Obj = m : End Property
End Class
Dim o : Set o = New C : o.Item(1) = "x" : Out o.Item(1) & "|" & IsEmpty(o.Item(0))
Dim t : Set t = New Grid : Out t.Cell(2, 3) & " " & t(4, 5)
Set t.Obj("a") = o : Out t.Obj("a").Item(1)
