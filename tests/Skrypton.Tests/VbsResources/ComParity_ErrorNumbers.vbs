' Parity script: the expected output (ComParity_ErrorNumbers.expected.txt) was captured with Windows cscript.exe.
' The test runs this script through Skrypton (Out writes a line) and compares the output line by line.
' Error numbers: calling Empty (13), wrong number of arguments (450), Err.Raise number range (issue #257)
Function F2(a, b) : F2 = a & b : End Function
Sub S2(a, b) : End Sub
Class C
  Public Function M(a) : M = a : End Function
End Class
Dim x, y, dict, o
Set dict = CreateObject("Scripting.Dictionary")
Set o = New C
On Error Resume Next
x = UnknownFn(1) : Out "1 " & Err.Number & " " & Err.Description : Err.Clear
x = F2(1) : Out "2 " & Err.Number & " " & Err.Description : Err.Clear
x = F2(1, 2, 3) : Out "3 " & Err.Number & " " & Err.Description : Err.Clear
y = dict : Out "4 " & Err.Number & " " & Err.Description : Err.Clear
Err.Raise 65536 : Out "5 " & Err.Number & " " & Err.Description : Err.Clear
x = Val("12") : Out "6 " & Err.Number & " " & Err.Description : Err.Clear
Err.Raise 0 : Out "7 " & Err.Number & " " & Err.Description : Err.Clear
Err.Raise -1 : Out "8 " & Err.Number & " [" & Err.Description & "] " & Err.Source : Err.Clear
Err.Raise 65535 : Out "9 " & Err.Number & " " & Err.Description : Err.Clear
Err.Raise -2147483648 : Out "10 " & Err.Number & " " & Err.Description : Err.Clear
Err.Raise 4294967295 : Out "11 " & Err.Number & " " & Err.Description : Err.Clear
x = o.M() : Out "12 " & Err.Number & " " & Err.Description : Err.Clear
x = o.M(1, 2) : Out "13 " & Err.Number & " " & Err.Description : Err.Clear
y = o : Out "14 " & Err.Number & " " & Err.Description : Err.Clear
x = UnknownFn : Out "15 " & Err.Number & " " & Err.Description : Err.Clear
UnknownSub 1 : Out "16 " & Err.Number & " " & Err.Description : Err.Clear
Call UnknownSub(1) : Out "17 " & Err.Number & " " & Err.Description : Err.Clear
x = dict.NoSuch : Out "18 " & Err.Number & " " & Err.Description : Err.Clear
x = o.NoSuch : Out "19 " & Err.Number & " " & Err.Description : Err.Clear
