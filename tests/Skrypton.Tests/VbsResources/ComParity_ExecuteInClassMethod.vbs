' Parity script: the expected output (ComParity_ExecuteInClassMethod.expected.txt) was captured with Windows cscript.exe.
' The test runs this script through Skrypton (Out writes a line) and compares the output line by line.
' Execute / Eval with code of the run time in a method of a class (C3 step 3): the members of the class, Me, its methods, the procedures of the script, ByRef, Dim, a new global, nested Execute (issue #256)
Class Counter
  Private count
  Public Name
  Private Sub Class_Initialize : count = 0 : End Sub
  Public Sub Increment(byVal step)
    code = "count = count + step : Name = ""n"" & count"
    code = code & ""
    Execute code
  End Sub
  Public Function Report()
    e = "Name & "":"" & count"
    e = e & ""
    Report = Eval(e)
  End Function
  Public Sub Run(cc)
    Execute cc
  End Sub
End Class
Set cc = New Counter
cc.Increment 5
cc.Increment 2
Out cc.Report()
cc.Run "Me.Name = ""via Me"" : Out Me.Name"
Function Twice(n) : Twice = n * 2 : End Function
g = "global"
Class Box
  Private items
  Public Title
  Private Sub Class_Initialize : items = 0 : Title = "box" : End Sub
  Public Function Count() : Count = items : End Function
  Public Sub Add(n) : items = items + n : End Sub
  Public Sub RunCode(c) : Execute c : End Sub
  Public Function Calc(e) : Calc = Eval(e) : End Function
  Public Sub ByRefTest(ByRef v)
    c = "v = v + 100"
    c = c & ""
    Execute c
  End Sub
  Public Sub Locals()
    c = "Dim lv : lv = 5"
    c = c & ""
    Execute c
    Out "lv=" & lv
  End Sub
End Class
Set b = New Box
b.RunCode "Add 3 : Add 4"
Out "Count=" & b.Count()
b.RunCode "Title = Title & ""!"" & Twice(items) & g"
Out "Title=" & b.Title
Out "Calc=" & b.Calc("items * 10 + Count()") & " " & b.Calc("Title = ""x""")
b.RunCode "newGlobal = 42"
Out "newGlobal=" & newGlobal
x = 1
b.ByRefTest x
Out "x=" & x
b.Locals
b.RunCode "Execute ""items = items + 1"""
Out "nested Count=" & b.Count()
b.RunCode "Me.Title = TypeName(Me)"
Out "TypeName via Me=" & b.Title
