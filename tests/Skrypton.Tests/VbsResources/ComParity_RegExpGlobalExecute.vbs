' Parity script: the expected output (ComParity_RegExpGlobalExecute.expected.txt) was captured with Windows cscript.exe.
' The test runs this script through Skrypton (Out writes a line) and compares the output line by line.
' RegExp.Execute returns only the first match when Global is False; Multiline is a Boolean (issue #372)
Dim re, m, s : Set re = New RegExp : re.Pattern = "\d+"
Out "default " & re.Execute("a1b22c333").Count & " " & re.Execute("a1b22c333")(0).Value
re.Global = True
s = "" : For Each m In re.Execute("a1b22c333") : s = s & m.Value & "@" & m.FirstIndex & " " : Next
Out "global " & re.Execute("a1b22c333").Count & " " & s
re.Global = False
Out "none " & re.Execute("abc").Count
Out "multiline " & re.Multiline & " " & TypeName(re.Multiline) & " " & TypeName(re.Global) & " " & TypeName(re.IgnoreCase)
re.Multiline = True : re.Pattern = "^b" : re.Global = True
Out "multiline " & re.Multiline & " " & re.Execute("a" & vbLf & "b" & vbLf & "b").Count
