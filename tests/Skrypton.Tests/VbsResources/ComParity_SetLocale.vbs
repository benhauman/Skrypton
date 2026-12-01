' Parity script: the expected output (ComParity_SetLocale.expected.txt) was captured with Windows cscript.exe.
' The test runs this script through Skrypton (Out writes a line) and compares the output line by line.
' SetLocale: only the locale of the script engine (Response.LCID: https://learn.microsoft.com/en-us/previous-versions/iis/6.0-sdk/ms524330(v=vs.90)); example: https://learn.microsoft.com/en-us/previous-versions/iis/6.0-sdk/ms524741(v=vs.90)
' SetLocale / GetLocale: the locale of the run - numbers, currency, month / weekday names, dates, CDate, CDbl (localized text through Escape)
Sub Show(label)
  Out label & ": " & GetLocale() & " | " & Escape(FormatNumber(1234567.891, 2)) & " | " & Escape(FormatCurrency(1234.5)) & " | " & CStr(1.5) & " | " & Escape(MonthName(3)) & " | " & Escape(WeekdayName(2)) & " | " & FormatDateTime(DateSerial(2003, 1, 2), 2) & " | " & CDate("1/2/2003") & " | " & IsNumeric("1,5") & " | " & CDbl("1,5")
End Sub
Dim old
old = SetLocale(1033) : Show "1033"
old = SetLocale("de-de") : Show "de-de (old " & old & ")"
old = SetLocale("fr-FR") : Show "fr-FR (old " & old & ")"
old = SetLocale(2057) : Show "en-gb (old " & old & ")"
old = SetLocale("1031") : Show "string 1031 (old " & old & ")"
On Error Resume Next
old = SetLocale(99999) : Out "invalid LCID: " & Err.Number & " " & Err.Description & " locale=" & GetLocale() : Err.Clear
old = SetLocale(Null) : Out "Null: " & Err.Number & " " & Err.Description : Err.Clear
Out "TypeName=" & TypeName(SetLocale(1033)) & " " & TypeName(GetLocale())
