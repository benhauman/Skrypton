' Parity script: the expected output (ComParity_NumberBeforeKeyword.expected.txt) was captured with Windows cscript.exe.
' The test runs this script through Skrypton (Out writes a line) and compares the output line by line.
' A number literal ends at the first character that cannot continue it: If e = 1Then, For i = 1To 3Step 2, 3And 1, &H1Then (issue #404)
Dim e, i, r : e = 1
If e = 1Then Out "Then"
If e = 1Then
    Out "Then block"
End If
If e = 2Then Out "no" Else Out "Else"
For i = 1To 3Step 2 : Out "To Step " & i : Next
r = 3And 1 : Out "And " & r
r = 2Or 1 : Out "Or " & r
r = 3Xor 1 : Out "Xor " & r
r = 7Mod 4 : Out "Mod " & r
r = 0Imp 1 : Out "Imp " & r
If e < 1E1Then Out "exponent"
If e = &H1Then Out "hex"
If e = &O1Then Out "octal"
If e = 1.0Then Out "decimal"
Do While e < 3And e > 0 : e = e + 1 : Loop : Out "Do " & e
Out "end"
