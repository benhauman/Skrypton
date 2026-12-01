' Parity script: the expected output (ComParity_ExecuteGlobalClasses.expected.txt) was captured with Windows cscript.exe.
' The test runs this script through Skrypton (Out writes a line) and compares the output line by line.
' ExecuteGlobal with a Class of the run time: New in the script, a procedure and Execute; Class_Initialize; a global of the script in a method; Name redefined (1041); Class not defined (506) (issue #256)
code = "Class Point : Public X, Y : Public Function Sum() : Sum = X + Y : End Function : End Class"
code = code & ""
ExecuteGlobal code
Set p = New Point
p.X = 3 : p.Y = 4
Out "Sum=" & p.Sum() & " TypeName=" & TypeName(p)
Sub MakeOne : Set q = New Point : q.X = 1 : Out "in Sub " & q.X : End Sub
MakeOne
Execute "Set r = New Point : r.Y = 9 : Out ""Execute "" & r.Y"
prefix = "n:"
c2 = "Class Counter : Private n : Private Sub Class_Initialize : n = 10 : End Sub : Public Function NextValue() : n = n + 1 : NextValue = prefix & n : End Function : End Class"
c2 = c2 & ""
ExecuteGlobal c2
Set k = New Counter
Out k.NextValue() & " " & k.NextValue() & " " & TypeName(k)
' a Class cannot be defined again (unlike a Sub / Function); New of a class that does not exist
On Error Resume Next
c = "Class A : End Class"
c = c & ""
ExecuteGlobal c
ExecuteGlobal c
Out "redefined: " & Err.Number & " " & Err.Description & " src=" & Err.Source
Err.Clear
Execute "Set u = New NotDefinedAnywhere"
Out "undefined: " & Err.Number & " " & Err.Description
