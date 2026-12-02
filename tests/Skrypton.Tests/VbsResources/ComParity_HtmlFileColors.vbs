' Parity script: the expected output (ComParity_HtmlFileColors.expected.txt) was captured with Windows cscript.exe.
' The test runs this script through Skrypton (Out writes a line) and compares the output line by line.
' htmlfile: the colors of a document (names of CSS, rgb(), numbers, the legacy color values of HTML), offscreenBuffering, expando, charset, defaultCharset (issue: coverage of htmlfile)
On Error Resume Next
Set h = CreateObject("htmlfile") : Set w = h.parentWindow
For Each c In Array("red", "RED", "cornflowerblue", "rebeccapurple", "lightgoldenrodyellow", "transparent", "nonsensecolor", "chucknorris", "#abc", "#ABCDEF", "abcdef", "#12345", "#1234567", "fff", "", "  ", "#", "rgb(1,2,3)", "123", 255, 65535, 16777215, 16777216, -1, 1.5, "0x10", "zz", "#zzzzzz", "currentColor")
 Err.Clear : h.bgColor = c : Out "[" & c & "] " & h.bgColor & " " & TypeName(h.bgColor) & " " & Hex(Err.Number)
Next
For Each o In Array("auto", "AUTO", "true", "false", "x", True, False, 1, 0, "")
 Err.Clear : w.offscreenBuffering = o : Out "ob [" & o & "] " & w.offscreenBuffering & " " & TypeName(w.offscreenBuffering) & " " & Hex(Err.Number)
Next
For Each x In Array(True, False, 0, 1, "x", "false", "")
 Err.Clear : h.expando = x : Out "expando [" & x & "] " & h.expando & " " & TypeName(h.expando) & " " & Hex(Err.Number)
Next
For Each x In Array("utf-8", "x", "")
 Err.Clear : h.charset = x : Out "charset [" & x & "] " & h.charset & " " & Hex(Err.Number)
 Err.Clear : h.defaultCharset = x : Out "defaultCharset [" & x & "] " & h.defaultCharset & " " & Hex(Err.Number)
Next
