' Parity script: the expected output (ComParity_RegExpPatterns.expected.txt) was captured with Windows cscript.exe.
' The test runs this script through Skrypton (Out writes a line) and compares the output line by line.
' RegExp patterns as VBScript: ASCII classes, $ and ^, escapes, replacement, errors 5017-5021 (issue #245)
Dim re : Set re = New RegExp
Sub M(p, s)
  On Error Resume Next
  re.Pattern = p
  Dim r : r = re.Test(s)
  If Err.Number <> 0 Then Out p & " ERR " & Err.Number Else Out p & " " & r
End Sub
Sub R(p, s, rep)
  On Error Resume Next
  re.Pattern = p
  Dim r : r = re.Replace(s, rep)
  If Err.Number <> 0 Then Out p & " ERR " & Err.Number Else Out p & " -> [" & r & "]"
End Sub
M "^\d$", ChrW(1633)
M "^\w$", ChrW(233)
M "^\s$", ChrW(160)
M "^\W$", ChrW(233)
M "^\D$", ChrW(1633)
M "^\S$", ChrW(160)
M "^[\d]$", ChrW(1633)
M "^\b", "x"
re.IgnoreCase = True
re.IgnoreCase = False
R "b", "abc", "[$0]"
R "b", "abc", "[$&]"
R "(b)", "abc", "[$1]"
R "(b)", "abc", "[$2]"
R "b", "abc", "[$$]"
R "b", "abc", "[$`|$']"
R "(?:b)", "abc", "x"
R "b", "abc", "$"
re.Global = True
re.Multiline = True
M "a$", "a" & vbCrLf & "b"
M "a$", "a" & vbCr & "b"
M "a$", "a" & vbLf & "b"
M "^b", "a" & vbCr & "b"
re.Pattern = "$" : Out "$ -> [" & Replace(Replace(re.Replace("a" & vbCrLf & "b", "!"), vbCr, "<CR>"), vbLf, "<LF>") & "]"
re.Multiline = False
M "a$", "a" & vbLf
M "a$", "a" & vbCrLf
re.Global = False : re.Multiline = False : re.IgnoreCase = False
M "[", "x"
M "(", "x"
M "a{2,1}", "x"
M "(?<n>a)", "a"
M "(?=a)a", "a"
M "(?<=a)b", "ab"
M "\p{L}", "a"
M "a++", "a"
M "\Z", "a"
M "\A", "a"
M "\cA", Chr(1)
M "\x41", "A"
M "A", "A"
M "\101", "A"
M "[[:alpha:]]", "a"
M ".", vbLf
M ".", vbCr
M "a\zb", "a"
M "(a)\12", "a" & Chr(10)
M "(a)\12", "aa2"
M "\11", Chr(9)
M "\011", Chr(9)
M "\400", Chr(32) & "0"
M "\8", "8"
M "(a)(b)(c)(d)(e)(f)(g)(h)(i)(j)\10", "abcdefghijj"
M "[\x41-\x43]", "B"
M "[a-]", "-"
M "[-a]", "-"
M "[\w-z]", "-"
M "a{1,}", "aa"
M "x{2}?", "xx"

On Error Resume Next
re.Pattern = "q"
Dim mc : Set mc = re.Execute("abc")
Dim x : Set x = mc(0)
Out "Execute(0) ERR " & Err.Number
Err.Clear
Out mc.Item(0).Value
Out "Item(0) ERR " & Err.Number
Err.Clear
re.Pattern = "(a)(x)?"
Set mc = re.Execute("abc")
Out mc(0).SubMatches.Count & " [" & mc(0).SubMatches(1) & "] " & TypeName(mc(0).SubMatches(1))
M "[", "x"
M ")", "x"
M "*a", "x"
M "a**", "x"
M "a*?", "x"
M "a{2,1}", "x"
M "a{2", "a{2"
M "a{,2}", "a{,2}"
M "{2}", "{2}"
M "[b-a]", "x"
M "[a-\d]", "x"
M "\", "x"
M "a|*", "x"
M "(?<n>a)", "x"
M "(?#c)", "x"
M "(?i)a", "x"
M "(?>a)", "a"
M "(?=a)*", "a"
M "a{1}{2}", "a"
M "^*", "a"
M "$+", "a"
M "\b+", "a"
M "x{65536}", "a"
M "]", "]"
M "}", "}"
M "\cA", Chr(1)
M "\c1", "c1"
M "\x4", "x4"
M "\u41", "u41"
M "A", "A"
M "(a)\1", "aa"
M "\1(a)", "a"
M "(a)\2", "a" & Chr(2)
M "[\b]", Chr(8)
M "\B", "ab"
M "[^]", "x"
M "[]", "x"
M "a{0}", "b"
M "\/", "/"
M "\-", "-"
