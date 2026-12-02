' Parity script: the expected output (ComParity_ErrRaiseKeepsErrValues.expected.txt) was captured with Windows cscript.exe.
' The test runs this script through Skrypton (Out writes a line) and compares the output line by line.
' Err.Raise without a source or a description uses the values that Err has (not cleared) (issue #373)
On Error Resume Next
Sub R(l) : Out l & " " & Err.Number & " [" & Err.Source & "] [" & Err.Description & "]" : End Sub
Err.Raise 1000, "S1", "D1" : R "given"
Err.Raise Err.Number : R "again"
Err.Raise 1001 : R "number only"
Err.Raise 1002, "S2" : R "source only"
Err.Raise 1003, , "D3" : R "description only"
Err.Clear : Err.Raise 1004 : R "after Clear"
Err.Clear : x = 1 / 0 : R "runtime error"
Err.Raise 1005 : R "after runtime error"
Err.Raise 5 : R "standard after runtime error"
Err.Clear : Err.Raise 5 : R "standard"
Err.Clear : Err.Source = "S6" : Err.Raise 13 : R "assigned source"
Err.Clear : Err.Description = "D7" : Err.Raise 13 : R "assigned description"
Err.Clear : Err.Raise vbObjectError + 1, "S8", "D8" : R "vbObjectError given"
Err.Raise vbObjectError + 2 : R "vbObjectError again"
Err.Clear : Err.Raise vbObjectError + 3 : R "vbObjectError after Clear"
Err.Raise 1006, "", "" : R "empty given"
Sub Cleanup() : Dim n, s, d : n = Err.Number : s = Err.Source : d = Err.Description : Err.Clear : Err.Raise n, s, d : End Sub
Err.Raise 1007, "S9", "D9" : Cleanup : R "rethrown"
