' WshShell.RegWrite / RegDelete: the test runs this script with cscript and with the command line tool (the same registry, the key
' HKCU\Software\SkryptonParity that the script creates and removes; the test replaces RUNID with a name of the run) and compares the output
On Error Resume Next
Set sh = CreateObject("WScript.Shell")
k = "HKCU\Software\SkryptonParity_RUNID\"
Sub Show(label)
  WScript.Echo label & ": " & Err.Number & " " & Hex(Err.Number) & " [" & Err.Description & "] [" & Err.Source & "]" : Err.Clear
End Sub
Sub ShowValue(name)
  Dim v : v = sh.RegRead(name)
  If Err.Number <> 0 Then Show "read " & name : Exit Sub
  If IsArray(v) Then
    WScript.Echo "read " & name & ": " & TypeName(v) & " " & UBound(v) & " " & Join(v, ",")
  Else
    WScript.Echo "read " & name & ": " & TypeName(v) & " [" & v & "]"
  End If
End Sub
CleanUp
sh.RegWrite k & "s", "text" : Show "write sz"
ShowValue k & "s"
sh.RegWrite k & "x", "%TEMP%x", "REG_EXPAND_SZ" : Show "write expand"
ShowValue k & "x"
sh.RegWrite k & "d", 42, "REG_DWORD" : Show "write dword"
ShowValue k & "d"
sh.RegWrite k & "d2", "17", "REG_DWORD" : Show "write dword string"
ShowValue k & "d2"
sh.RegWrite k & "d3", -1, "REG_DWORD" : Show "write dword -1"
ShowValue k & "d3"
sh.RegWrite k & "d4", 3000000000, "REG_DWORD" : Show "write dword big"
ShowValue k & "d4"
sh.RegWrite k & "d5", "abc", "REG_DWORD" : Show "write dword abc"
sh.RegWrite k & "b", 5, "REG_BINARY" : Show "write binary"
ShowValue k & "b"
sh.RegWrite k & "b2", 300, "REG_BINARY" : Show "write binary 300"
ShowValue k & "b2"
sh.RegWrite k & "b3", Array(1, 2), "REG_BINARY" : Show "write binary array"
sh.RegWrite k & "m", "a", "REG_MULTI_SZ" : Show "write multi"
sh.RegWrite k & "q", 1, "REG_QWORD" : Show "write qword"
sh.RegWrite k & "t", "a", "reg_sz" : Show "write lowercase type"
sh.RegWrite k & "n", 12 : Show "write number default type"
ShowValue k & "n"
sh.RegWrite k & "e", Empty : Show "write empty"
ShowValue k & "e"
sh.RegWrite k & "nl", Null : Show "write null"
sh.RegWrite k & "bool", True : Show "write bool"
ShowValue k & "bool"
sh.RegWrite k & "dt", 3.5 : Show "write double"
ShowValue k & "dt"
sh.RegWrite k & "sub\deeper\", "default" : Show "write key default"
ShowValue k & "sub\deeper\"
sh.RegWrite k & "emptykey\", "" : Show "write key empty"
ShowValue k & "emptykey\"
sh.RegWrite "hkcu\Software\SkryptonParity_RUNID\lc", "x" : Show "write lowercase root"
sh.RegWrite "HKXX\Software\SkryptonParity_RUNID\lc", "x" : Show "write bad root"
sh.RegWrite "HKCU", "x" : Show "write root only"
sh.RegWrite "HKEY_CURRENT_USER\Software\SkryptonParity_RUNID\long", "y" : Show "write long root"
ShowValue k & "long"
sh.RegDelete k & "s" : Show "delete value"
ShowValue k & "s"
sh.RegDelete k & "s" : Show "delete missing value"
sh.RegDelete k & "nokey\" : Show "delete missing key"
sh.RegDelete k & "nokey\v" : Show "delete value of missing key"
sh.RegDelete k & "sub\" : Show "delete key with subkeys"
sh.RegDelete k & "sub\deeper\" : Show "delete leaf key"
sh.RegDelete k & "sub\" : Show "delete key now"
sh.RegDelete "HKXX\Software\x\" : Show "delete bad root"
sh.RegDelete k : Show "delete all"
CleanUp
ShowValue k & "emptykey\"
ShowValue k & "d"
Sub CleanUp
  On Error Resume Next
  Dim v
  For Each v In Array("s", "x", "d", "d2", "d3", "b", "b2", "n", "e", "bool", "dt", "long", "sub\deeper\", "sub\", "emptykey\", "")
    sh.RegDelete k & v
  Next
  Err.Clear
End Sub
