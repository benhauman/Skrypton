' Parity script: the expected output (ComParity_Keywords.expected.txt) was captured with Windows cscript.exe.
' The test runs this script through Skrypton (Out writes a line) and compares the output line by line.
' Statements with the keywords While..Wend, Randomize, Rem, Default Property, On Error (they did not compile)
Dim i, j, s
i = 0
While i < 3
    j = 0
    While j < 2
        s = s & i & j & ","
        j = j + 1
    Wend
    i = i + 1
Wend
Out s
Sub CountTo(n)
    Dim k : k = 0
    While k < n : k = k + 1 : Wend
    Out k
End Sub
CountTo 4
While False
    Out "never"
Wend
Randomize
Randomize 7
Rem a comment
i = 1 : Rem a comment after a statement
REM upper case
Out i
Class Holder
    Public Default Property Get Value : Value = "default" : End Property
End Class
Dim o : Set o = New Holder
Out o
On Error Resume Next
i = 1 / 0
Out Err.Number
On Error GoTo 0
Out "end"
