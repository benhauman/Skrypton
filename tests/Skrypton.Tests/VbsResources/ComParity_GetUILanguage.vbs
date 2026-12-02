' Parity script: the expected output (ComParity_GetUILanguage.expected.txt) was captured with Windows cscript.exe.
' The test runs this script through Skrypton (Out writes a line) and compares the output line by line.
' GetUILanguage returns the language identifier of the user interface (an Integer) (issue #381)
Dim lang : lang = GetUILanguage
Out (lang > 0) & " " & TypeName(GetUILanguage) & " " & TypeName(GetUILanguage()) & " " & VarType(lang) & " " & (lang = GetUILanguage())
