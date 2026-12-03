' StrComp, InStr and InStrRev with vbTextCompare compare with the rules of Windows (CompareString), as VBScript: the test runs this script with
' cscript and the command line tool and compares the output - on .NET the tool uses NLS (System.Globalization.UseNls), not ICU (issue #399)
WScript.Echo StrComp("O'Brien", "Obama", 1) & " " & StrComp("co-op", "coop", 1) & " " & StrComp("a.txt", "a_b.txt", 1) & " " & StrComp("!", "_", 1)
WScript.Echo InStr(1, "Stra" & ChrW(223) & "e", "SS", 1) & " " & InStrRev("Stra" & ChrW(223) & "e", "SS", -1, 1) & " " & StrComp(ChrW(223), "ss", 1) & " " & InStr(1, "AE", ChrW(198), 1) & " " & StrComp("co-op", "coop", 0)
Dim i, j, s
For i = 32 To 126
    s = ""
    For j = 32 To 126
        s = s & (StrComp(Chr(i), Chr(j), 1) + 1) & (StrComp(Chr(i) & "a", "a" & Chr(j), 1) + 1) & InStr(1, "x" & Chr(i) & "y", Chr(j), 1)
    Next
    WScript.Echo i & " " & s
Next
