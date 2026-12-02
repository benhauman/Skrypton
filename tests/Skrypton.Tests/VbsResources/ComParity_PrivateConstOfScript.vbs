' Parity script: the expected output (ComParity_PrivateConstOfScript.expected.txt) was captured with Windows cscript.exe.
' The test runs this script through Skrypton (Out writes a line) and compares the output line by line.
' Private Const / Public Const in the code of the script (issue #379)
Private Const A = 1
Public Const B = "b", C = 2.5
Private Const D = #1/2/2000#
Out A & " " & B & " " & C & " " & TypeName(D)
Sub UseThem() : Out A + C : End Sub
UseThem
