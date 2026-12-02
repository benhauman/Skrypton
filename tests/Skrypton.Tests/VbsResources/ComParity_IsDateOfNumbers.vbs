' Parity script: the expected output (ComParity_IsDateOfNumbers.expected.txt) was captured with Windows cscript.exe.
' The test runs this script through Skrypton (Out writes a line) and compares the output line by line.
' IsDate of a number is False, of a string that is a date True (issue #376)
Out "numbers " & IsDate(1.5) & " " & IsDate(0.5) & " " & IsDate(CCur(1.5)) & " " & IsDate(CSng(2.5)) & " " & IsDate(36526.5) & " " & IsDate(2) & " " & IsDate(CByte(1)) & " " & IsDate(True)
Out "strings " & IsDate("1.5") & " " & IsDate("2") & " " & IsDate("1/2/2000") & " " & IsDate("")
Out "others " & IsDate(#1/2/2000#) & " " & IsDate(Empty) & " " & IsDate(Null) & " " & IsDate(CDate(1.5))
