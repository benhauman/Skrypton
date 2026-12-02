' Parity script: the expected output (ComParity_ConstStringEscapes.expected.txt) was captured with Windows cscript.exe.
' The test runs this script through Skrypton (Out writes a line) and compares the output line by line.
' A string Const keeps a backslash and doubled quotes as the script has them (issue #378)
Const k = "a\b", p = "path\to", ns = "root\cimv2"
Const h = "say ""hi"" now", e = "", q = """"
Out k & " " & p & " " & ns & " " & Len(k) & " " & Len(p)
Out h & " [" & e & "] " & q & " " & Len(q)
Sub Show() : Const t = "c:\temp\new\n" : Out t & " " & Len(t) : End Sub
Show
Class Holder : Public Sub Show() : Const z = "x\y""z" : Out z : End Sub : End Class
Dim o : Set o = New Holder : o.Show
