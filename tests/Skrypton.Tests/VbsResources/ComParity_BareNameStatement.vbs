' Parity script: the expected output (ComParity_BareNameStatement.expected.txt) was captured with Windows cscript.exe.
' The test runs this script through Skrypton (Out writes a line) and compares the output line by line.
' A statement that is only a name: VBScript calls it - 13 for a value that is not an object or Nothing, 438 for an object without a parameter-less default member (issue #328)
Sub P : Out "P ran" : End Sub
Class WithDefault : Public Default Function Run() : Out "default ran" : End Function : End Class
Class NoDefault : Public Name : End Class
On Error Resume Next
NeverSet
Out "Empty: " & Err.Number & " " & Err.Description : Err.Clear
x = 5 : x
Out "number: " & Err.Number : Err.Clear
s = "a" : s
Out "string: " & Err.Number : Err.Clear
nl = Null : nl
Out "Null: " & Err.Number & " " & Err.Description : Err.Clear
Set d = CreateObject("Scripting.Dictionary") : d
Out "Dictionary: " & Err.Number & " " & Err.Description : Err.Clear
Set n = Nothing : n
Out "Nothing: " & Err.Number & " " & Err.Description : Err.Clear
Set f = GetRef("P") : f
Out "GetRef: " & Err.Number : Err.Clear
Set w = New WithDefault : w
Out "class with default: " & Err.Number : Err.Clear
Set o = New NoDefault : o
Out "class without default: " & Err.Number & " " & Err.Description : Err.Clear
a = Array(1, 2) : a
Out "array: " & Err.Number & " " & Err.Description : Err.Clear
P
Out "procedure: " & Err.Number
' the example of the Execute statement (MSDN): a Sub that Execute defines in a procedure is not callable outside of it
Dim XX
XX = "Global"
Sub Proc1
  Dim XX
  XX = "Local"
  c = "Sub Proc2: Out ""Proc2 XX="" & XX: End Sub"
  c = c & ""
  Execute c
  Out "Eval XX=" & Eval("XX")
  Proc2
  Execute "Proc2"
End Sub
Proc1

Proc2
Out "outside: " & Err.Number & " " & Err.Description
Err.Clear
c2 = "Sub Proc2: Out ""global Proc2 XX="" & XX: End Sub"
c2 = c2 & ""
Execute c2
Proc2
Out "after global Execute: " & Err.Number
