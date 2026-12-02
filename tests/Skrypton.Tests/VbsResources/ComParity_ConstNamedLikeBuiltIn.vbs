' Parity script: the expected output (ComParity_ConstNamedLikeBuiltIn.expected.txt) was captured with Windows cscript.exe.
' The test runs this script through Skrypton (Out writes a line) and compares the output line by line.
' A Const of a procedure with the name of a built-in constant and its value (issue #380)
Function TrimChar(s, c)
    Const vbTextCompare = 1
    TrimChar = InStr(1, s, c, vbTextCompare)
End Function
Out TrimChar("ABC", "b")
Sub Several()
    Const vbBinaryCompare = 0, X = 5, vbTextCompare = 1
    Out X & " " & InStr(1, "ABC", "b", vbBinaryCompare) & " " & InStr(1, "ABC", "b", vbTextCompare)
End Sub
Several
