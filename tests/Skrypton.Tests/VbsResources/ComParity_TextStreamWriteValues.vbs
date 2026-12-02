' Parity script: the expected output (ComParity_TextStreamWriteValues.expected.txt) was captured with Windows cscript.exe.
' The test runs this script through Skrypton (Out writes a line) and compares the output line by line.
' TextStream.WriteLine without an argument writes a line end; Write of a Date, a number or a Boolean writes the text of VBScript, of Null is a Type mismatch (issue #374)
On Error Resume Next
Dim fso, ts, p : Set fso = CreateObject("Scripting.FileSystemObject") : p = fso.BuildPath(fso.GetSpecialFolder(2), "skrypton-textstream-write.txt")
Set ts = fso.CreateTextFile(p, True)
ts.WriteLine : Out "WriteLine " & Err.Number & " line " & ts.Line : Err.Clear
ts.Write #1/2/2000 10:30:00 AM# : ts.WriteLine : ts.Write #1/2/2000# : ts.WriteLine : ts.Write #10:30:00 AM# : ts.WriteLine
ts.Write 1.5 : ts.WriteLine 2.25 : ts.Write True : ts.WriteLine False : ts.WriteLine Empty : ts.Write CCur(3.5) : ts.WriteLine
ts.Write Null : Out "Write Null " & Err.Number : Err.Clear
ts.WriteLine Null : Out "WriteLine Null " & Err.Number : Err.Clear
Out "line " & ts.Line & " column " & ts.Column
ts.Close
Set ts = fso.OpenTextFile(p) : Out "[" & Replace(ts.ReadAll, vbCrLf, "|") & "]" : ts.Close
fso.DeleteFile p
