' Parity script: the expected output (ComParity_PropertyLetAndSet.expected.txt) was captured with Windows cscript.exe.
' The test runs this script through Skrypton (Out writes a line) and compares the output line by line.
' A Property Let and a Property Set of the same name: Set calls the Property Set, a value the Property Let (issue #386)
Class Holder
    Private m
    Public Property Get Value() : If IsObject(m) Then Set Value = m Else Value = m
    End Property
    Public Property Let Value(v) : m = v : Out "Let " & v : End Property
    Public Property Set Value(v) : Set m = v : Out "Set " & TypeName(v) : End Property
End Class
Dim h : Set h = New Holder
h.Value = 5 : Out h.Value
Set h.Value = CreateObject("Scripting.Dictionary") : Out TypeName(h.Value)
h.Value = "x" : Out h.Value
Class Bag
    Private items(3)
    Public Property Get Item(i) : If IsObject(items(i)) Then Set Item = items(i) Else Item = items(i)
    End Property
    Public Property Let Item(i, v) : items(i) = v : Out "Let Item " & i : End Property
    Public Property Set Item(i, v) : Set items(i) = v : Out "Set Item " & i : End Property
End Class
Dim b : Set b = New Bag
b.Item(1) = "a" : Set b.Item(2) = CreateObject("Scripting.Dictionary") : b.Item(3) = 7
Out b.Item(1) & " " & TypeName(b.Item(2)) & " " & b.Item(3)
