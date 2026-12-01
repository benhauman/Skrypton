' Parity script: the expected output (ComParity_ScriptingDictionaryCompareMode.expected.txt) was captured with Windows cscript.exe.
' The test runs this script through Skrypton (Out writes a line) and compares the output line by line.
' Scripting.Dictionary.CompareMode: the values that scrrun takes (0 binary, 1 text, 2 database, 3, a locale ID) and the keys that are the same in each
On Error Resume Next
For Each m In Array(0, 1, 2, 3, 4, 1024, 1025, 1031, 1033, 1036, 2048, 4096, 1000, 32767, 99999, -1, "1", 1.6, True, Null, Empty)
  Set d = CreateObject("Scripting.Dictionary")
  d.CompareMode = m
  e = Err.Number : Err.Clear
  Out "CompareMode = " & m & " (" & TypeName(m) & "): " & e & " -> " & d.CompareMode & " " & TypeName(d.CompareMode)
Next
For Each m In Array(0, 1, 2, 3, 1031, 1033)
  Set d = CreateObject("Scripting.Dictionary")
  d.CompareMode = m
  s = ""
  For Each p In Array(Array("a", "A"), Array("abc", "ABC"), Array(ChrW(233), ChrW(201)), Array("Stra" & ChrW(223) & "e", "STRA" & ChrW(223) & "E"), Array("a", "a "), Array("", " "), Array("1", 1), Array("a", ChrW(228)))
    d.RemoveAll
    d.Add p(0), 1
    d.Add p(1), 2
    If Err.Number <> 0 Then s = s & "=" Else s = s & "."
    Err.Clear
  Next
  Out "CompareMode " & m & " same keys: " & s & " Exists(" & ChrW(34) & "X" & ChrW(34) & ") after Add " & ChrW(34) & "x" & ChrW(34) & ": " & AddAndExists(m)
Next
Function AddAndExists(m)
  Dim d : Set d = CreateObject("Scripting.Dictionary")
  d.CompareMode = m
  d.Add "x", 1
  AddAndExists = d.Exists("X") & " " & d.Item("X") & " " & d.Count
End Function
Set d = CreateObject("Scripting.Dictionary")
d.Add "a", 1
d.CompareMode = 1
Out "change when not empty: " & Err.Number & " [" & Err.Description & "] " & d.CompareMode : Err.Clear
d.CompareMode = 0
Out "same mode when not empty: " & Err.Number & " " & d.CompareMode : Err.Clear
d.RemoveAll
d.CompareMode = 1033
Out "after RemoveAll: " & Err.Number & " " & d.CompareMode : Err.Clear
