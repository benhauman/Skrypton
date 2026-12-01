' Parity script: the expected output (ComParity_ProceduresNamedLikeBuiltIns.expected.txt) was captured with Windows cscript.exe.
' The test runs this script through Skrypton (Out writes a line) and compares the output line by line.
' A Sub / Function of the script with the name of a built-in function (Log, Left, Trim, Beep) is called, not the built-in function
Sub Log(s)
  Out "my Log " & s
End Sub
Function Left(s, n)
  Left = "my Left"
End Function
Function Trim(s)
  Trim = "my Trim"
End Function
Sub Beep()
  Out "my Beep"
End Sub
Log "a"
Log("b")
Call Log("c")
Out Left("abc", 1) & " " & Trim(" x ")
