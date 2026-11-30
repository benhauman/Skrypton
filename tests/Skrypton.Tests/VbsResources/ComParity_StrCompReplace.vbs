' Parity script: the expected output (ComParity_StrCompReplace.expected.txt) was captured with Windows cscript.exe.
' The test runs this script through Skrypton (Out writes a line) and compares the output line by line.
' StrComp and Replace as VBScript (issues #222, #223) (issue #222)
Dim c : c = 1
On Error Resume Next
Out StrComp("a","B") & " " & StrComp("abc","abcd") & " " & TypeName(StrComp("a","a")) & " " & StrComp("a","A",c) & " " & StrComp("a","A") & " " & StrComp("B","a",1) & " " & StrComp("b","a",vbTextCompare)
Out IsNull(StrComp("a",Null)) & " " & IsNull(StrComp(Null,Null)) & " " & StrComp(Empty,"") & " " & StrComp(1, "1") & " " & StrComp("a", "a", True) & " " & StrComp("x", "y", "1")
Dim r : r = StrComp("a","b",2) : Out "cmp2 " & Err.Number : Err.Clear
r = StrComp("a","b",-1) : Out "cmp-1 " & Err.Number : Err.Clear
Out StrComp("x","b") & " " & StrComp("_","a") & " " & StrComp("Z","a",1) & " " & StrComp("a","B",0)
Out Replace("aaa","a","b",2) & "|" & Replace("abcdef","c","X",3) & "|" & Replace("abc","b","x",4) & "|" & Replace("abcabc","b","x",2,1) & "|" & Replace("ABab","a","x",1,-1,1) & "|" & Replace("abc","","x") & "|" & Replace("abc","b","")
r = Replace("abc","b","x",0) : Out "start0 " & Err.Number : Err.Clear
r = Replace("abc","b","x",5) : Out "start5 [" & r & "] " & Err.Number : Err.Clear
r = Replace("abc","b","x",1,-2) : Out "count-2 " & Err.Number : Err.Clear
Out IsNull(Replace(Null,"a","b")) & " " & TypeName(Replace(123,2,9)) & Replace(123,2,9)
r = IsNull(StrComp("a",Null)) : Out "1 " & Err.Number & " " & r : Err.Clear
r = IsNull(StrComp(Null,Null)) : Out "2 " & Err.Number & " " & r : Err.Clear
r = StrComp(Empty,"") : Out "3 " & Err.Number & " " & r : Err.Clear
r = StrComp(1, "1") : Out "4 " & Err.Number & " " & r : Err.Clear
r = StrComp("a", "a", True) : Out "5 " & Err.Number & " " & r : Err.Clear
r = StrComp("x", "y", "1") : Out "6 " & Err.Number & " " & r : Err.Clear
r = IsNull(Replace(Null,"a","b")) : Out "7 " & Err.Number & " " & r : Err.Clear
r = Replace(123,2,9) : Out "8 " & Err.Number & " " & TypeName(r) & r : Err.Clear
r = Replace("abc",Null,"x") : Out "9 " & Err.Number & " " & IsNull(r) : Err.Clear
r = Replace("abc","b",Null) : Out "10 " & Err.Number & " " & IsNull(r) : Err.Clear
r = StrComp("a","b",Null) : Out "11 " & Err.Number : Err.Clear
