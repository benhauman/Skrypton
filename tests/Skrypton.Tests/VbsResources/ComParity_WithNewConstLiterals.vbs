' Parity script: the expected output (ComParity_WithNewConstLiterals.expected.txt) was captured with Windows cscript.exe.
' The test runs this script through Skrypton (Out writes a line) and compares the output line by line.
' With New, Const with a date literal / True / Null / Empty / Nothing / (literal), Nothing.Member (issue #254)
Class K
  Public V
End Class
With New RegExp : .Pattern = "a" : Out .Test("abc") : End With
With New K
  .V = 5
  Out .V
End With
Const C1 = #1/2/2020#
Const C2 = #1/2/2020 10:30#
Const C3 = True, C4 = Null, C5 = Empty, C6 = (5), C7 = ("s")
Out C1 & " " & TypeName(C1)
Out C2 & " " & TypeName(C2)
Out TypeName(C3) & " " & TypeName(C4) & " " & TypeName(C5) & " " & TypeName(C6) & " " & TypeName(C7)
Sub LocalConsts
  Const L1 = #3/4/2021#, L2 = False, L3 = Nothing
  Out L1 & " " & TypeName(L1) & " " & TypeName(L2) & " " & TypeName(L3)
End Sub
LocalConsts
On Error Resume Next
Dim y : y = Nothing.Foo : Out Err.Number : Err.Clear
y = Null.Foo : Out Err.Number : Err.Clear
y = Empty.Foo : Out Err.Number : Err.Clear
