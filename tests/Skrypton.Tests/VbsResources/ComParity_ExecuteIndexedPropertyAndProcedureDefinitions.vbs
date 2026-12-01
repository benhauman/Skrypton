' Parity script: the expected output (ComParity_ExecuteIndexedPropertyAndProcedureDefinitions.expected.txt) was captured with Windows cscript.exe.
' The test runs this script through Skrypton (Out writes a line) and compares the output line by line.
' Execute / Eval in a method of a class with an indexed property; Execute in a procedure that defines a Sub (MSDN example: global scope, only in the context of the procedure) (issue #256)
Class Grid
  Private cells
  Private Sub Class_Initialize : Set cells = CreateObject("Scripting.Dictionary") : End Sub
  Public Property Get Cell(r, c) : Cell = cells(r & "," & c) : End Property
  Public Property Let Cell(r, c, v) : cells(r & "," & c) = v : End Property
  Public Sub RunCode(code) : Execute code : End Sub
  Public Function Calc(e) : Calc = Eval(e) : End Function
End Class
Set g = New Grid
g.Cell(1, 2) = "a"
g.RunCode "cells(""9,9"") = ""from Execute"" : Me.Cell(3, 4) = ""via Me"""
Out g.Cell(1, 2) & " " & g.Cell(9, 9) & " " & g.Cell(3, 4) & " " & g.Calc("cells.Count") & " " & g.Calc("Cell(1, 2)")
' Execute in a procedure with a Sub (MSDN): the new procedure's scope is global, it can only be called in the context of the procedure
Dim X
X = "Global"
Sub Proc1
  Dim X
  X = "Local"
  c = "Sub Proc2: Out ""Proc2 X="" & X: End Sub"
  c = c & ""
  Execute c
  Out "Eval X=" & Eval("X")
  Proc2
  Execute "Proc2"
End Sub
Proc1
c2 = "Sub Proc2: Out ""global Proc2 X="" & X: End Sub"
c2 = c2 & ""
Execute c2
Proc2
Out "after global Execute: " & Err.Number
