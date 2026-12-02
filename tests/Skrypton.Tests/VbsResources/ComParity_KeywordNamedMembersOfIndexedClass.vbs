' Parity script: the expected output (ComParity_KeywordNamedMembersOfIndexedClass.expected.txt) was captured with Windows cscript.exe.
' The test runs this script through Skrypton (Out writes a line) and compares the output line by line.
' Methods and properties named like C# keywords (Add, Remove, Lock, String, Object) of a class with an indexed property (issue #385)
Class List
    Private items(), count
    Private Sub Class_Initialize() : ReDim items(9) : count = 0 : End Sub
    Public Default Property Get Item(i) : Item = items(i) : End Property
    Public Property Let Item(i, v) : items(i) = v : End Property
    Public Sub Add(v) : items(count) = v : count = count + 1 : End Sub
    Public Function Remove(i) : Remove = items(i) : items(i) = Empty : End Function
    Public Sub Lock() : Out "locked " & count : End Sub
    Public Property Get String() : String = Join(items, ",") : End Property
    Public Property Get Object() : Set Object = Me : End Property
End Class
Dim l : Set l = New List
l.Add "a" : l.Add "b" : l.Add "c"
Out l.Item(1) & " " & l(2) & " " & l.Remove(0)
l.Lock
l.Item(0) = "z"
Out l.String
Out TypeName(l.Object) & " " & l.Object.Item(1)
