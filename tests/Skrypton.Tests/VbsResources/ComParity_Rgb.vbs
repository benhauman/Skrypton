' Parity script: the expected output (ComParity_Rgb.expected.txt) was captured with Windows cscript.exe.
' The test runs this script through Skrypton (Out writes a line) and compares the output line by line.
' RGB: the bytes (red low, blue high), above 255 is 255, rounding, the errors - MSDN https://learn.microsoft.com/en-us/previous-versions/windows/internet-explorer/ie-developer/scripting-articles/676k6dt6(v=vs.84), VBScript in a Nutshell (O'Reilly) https://www.oreilly.com/library/view/vbscript-in-a/0596004885/re161.html
Function RevRGB(red, green, blue) ' the example of the MSDN page: the bytes reversed
  RevRGB = CLng(blue + (green * 256) + (red * 65536))
End Function
Sub Show(label, r, g, b)
  On Error Resume Next
  Dim v : v = RGB(r, g, b)
  If Err.Number <> 0 Then
    Out label & ": error " & Err.Number & " " & Err.Description
  Else
    Out label & ": " & v & " " & TypeName(v) & " &H" & Hex(v)
  End If
End Sub
Show "black", 0, 0, 0
Show "red", 255, 0, 0
Show "green", 0, 255, 0
Show "blue", 0, 0, 255
Show "white", 255, 255, 255
Show "mixed", 18, 52, 86
Show "above 255", 300, 1000, 256
Show "fraction 1.5", 1.5, 2.5, 0.4
Show "fraction 254.6", 254.6, 0, 0
Show "negative", -1, 0, 0
Show "string", "10", "20", "30"
Show "Empty", Empty, 0, 0
Show "Null", Null, 0, 0
Show "Boolean True", True, 0, 0
Show "text", "red", 0, 0
Show "large", 1E+20, 0, 0
Out "RevRGB(18, 52, 86)=" & RevRGB(18, 52, 86) & " &H" & Hex(RevRGB(18, 52, 86))
