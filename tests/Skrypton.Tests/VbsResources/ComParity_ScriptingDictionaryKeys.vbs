' Parity script: the expected output (ComParity_ScriptingDictionaryKeys.expected.txt) was captured with Windows cscript.exe.
' The test runs this script through Skrypton (Out writes a line) and compares the output line by line.
' Scripting.Dictionary keys (Empty / 0 / "", numbers, Dates, Currency, Single), HashVal, For Each while the keys change
On Error Resume Next
Function Same(a, b)
  On Error Resume Next
  Dim d : Set d = CreateObject("Scripting.Dictionary")
  d.Add a, 1
  If Err.Number <> 0 Then
    Same = "ERR" & Err.Number
    Err.Clear
    Exit Function
  End If
  d.Add b, 2
  If Err.Number = 457 Then
    Same = "same"
  ElseIf Err.Number <> 0 Then
    Same = "ERR" & Err.Number
  Else
    Same = "diff"
  End If
  Err.Clear
End Function
Sub T(label, a, b)
  Out label & ": " & Same(a, b)
End Sub
T "empty/0", Empty, 0
T "empty/""""", Empty, ""
T """""/0", "", 0
T "empty/null", Empty, Null
T "null/0", Null, 0
T "null/""""", Null, ""
T "empty/False", Empty, False
T "0/False", 0, False
T "True/-1", True, -1
T "True/1", True, 1
T "16777216/16777217", 16777216, 16777217
T "CLng 16777217/CDbl", CLng(16777217), CDbl(16777217)
T "1e10/1e10+1", 1E10, 1E10 + 1
T "0.1/0.1+1e-9", 0.1, 0.1 + 1E-9
T "0.1/0.1000001", 0.1, 0.1000001
T "0.1/0.10001", 0.1, 0.10001
T "CSng0.1/0.1", CSng(0.1), 0.1
T "5/5.0000001", 5, 5.0000001
T "5/5.00001", 5, 5.00001
T "5/5.0001", 5, 5.0001
T "CCur5/5.00001", CCur(5), 5.00001
T "date/number", CDate("2001-01-01"), 36892
T "datetime/number", CDate("2001-01-01 12:00"), 36892.5
T "datetime/date", CDate("2001-01-01 00:00:01"), CDate("2001-01-01")
T "date/string", CDate("2001-01-01"), "1/1/2001"
T "1/""1""", 1, "1"
T "nothing/nothing", Nothing, Nothing
T "nothing/empty", Nothing, Empty
T "-0/0", -0.0, 0
T "byte/int", CByte(255), 255
T "1e20/1e20+1e5", 1E20, 1E20 + 1E5
Set d = CreateObject("Scripting.Dictionary")
For Each k In Array("", "a", "b", "ab", "abc", "A", 0, 1, 2, 255, 256, -1, 1.5, True, False, CDate("2001-01-01"), Empty, Null, CCur(5), 5, 1E10, "aaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaa")
  Out "HashVal [" & k & "] " & TypeName(k) & ": " & d.HashVal(k) & " " & Err.Number
  Err.Clear
Next
d.CompareMode = 1
Out "text HashVal a/A: " & d.HashVal("a") & " " & d.HashVal("A") & " " & d.HashVal("ab") & " " & d.HashVal("AB")
v = d.HashVal(Array(1))
Out "HashVal array: " & Err.Number : Err.Clear
Set d2 = CreateObject("Scripting.Dictionary")
d2.Add "a", 1 : d2.Add "b", 2 : d2.Add "c", 3
For Each k In d2
  If k = "a" Then d2.Remove "b" : d2.Add "z", 26
  Out "For Each " & k
Next
Out Join(d2.Keys, ",")
v = d2.Item(Array(1))
Out "Item(array): " & Err.Number : Err.Clear
d2.Add Array(1), 1
Out "Add array: " & Err.Number : Err.Clear
