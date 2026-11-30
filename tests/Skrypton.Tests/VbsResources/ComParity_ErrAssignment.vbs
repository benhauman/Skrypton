' Parity script: the expected output (ComParity_ErrAssignment.expected.txt) was captured with Windows cscript.exe.
' The test runs this script through Skrypton (Out writes a line) and compares the output line by line.
' Assigning Err.Number, Err.Description, Err.Source, Err.HelpFile, Err.HelpContext (issue #252)
Dim n
n = Err.Number
Err.Number = 5
Err.Description = "x"
Out Err.Number & " " & Err.Description & " [" & Err.Source & "]"
Err.Source = "s" : Err.HelpContext = 3 : Err.HelpFile = "f"
Out Err.Source & Err.HelpContext & Err.HelpFile
Err.Clear : Out Err.Number & "[" & Err.Description & "]"
On Error Resume Next
Err.Number = 13 : Out Err.Description
Err.Number = 1000 : Out "[" & Err.Description & "]"
On Error Resume Next
Err.HelpFile = "h" : Err.HelpContext = 7 : Err.Clear : Out "[" & Err.HelpFile & Err.HelpContext & "]"
Err.Raise 5 : Out Err.Number & " " & Err.Description : Err.Description = "mine" : Out Err.Number & " " & Err.Description
Err.Number = 0 : Out Err.Number & "[" & Err.Description & "]"
