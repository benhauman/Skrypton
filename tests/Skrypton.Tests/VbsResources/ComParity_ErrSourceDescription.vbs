' Parity script: the expected output (ComParity_ErrSourceDescription.expected.txt) was captured with Windows cscript.exe.
' The test runs this script through Skrypton (Out writes a line) and compares the output line by line.
' Err.Source and Err.Description after Err.Raise (issue #258)
On Error Resume Next
Err.Raise 1000 : Out "1 " & Err.Number & " [" & Err.Source & "] [" & Err.Description & "]" : Err.Clear
Err.Raise 5 : Out "3 " & Err.Number & " [" & Err.Source & "] [" & Err.Description & "]" : Err.Clear
Err.Raise vbObjectError + 1 : Out "4 " & Err.Number & " [" & Err.Source & "] [" & Err.Description & "]" : Err.Clear
Err.Raise 1000, "Src" : Out "5 " & Err.Number & " [" & Err.Source & "] [" & Err.Description & "]" : Err.Clear
Err.Raise 1000, , "Desc" : Out "6 " & Err.Number & " [" & Err.Source & "] [" & Err.Description & "]" : Err.Clear
Err.Raise 13 : Out "7 " & Err.Number & " [" & Err.Source & "] [" & Err.Description & "]" : Err.Clear
Err.Raise 65535 : Out "8 " & Err.Number & " [" & Err.Source & "] [" & Err.Description & "]" : Err.Clear
Err.Raise 450 : Out "9 " & Err.Number & " [" & Err.Source & "] [" & Err.Description & "]" : Err.Clear
Err.Raise 5017 : Out "10 " & Err.Number & " [" & Err.Source & "] [" & Err.Description & "]" : Err.Clear
x = 1 / 0 : Out "11 " & Err.Number & " [" & Err.Source & "] [" & Err.Description & "]" : Err.Clear
