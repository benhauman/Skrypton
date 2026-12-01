' Parity script: the expected output (ComParity_WmiMonikerServerNamespace.expected.txt) was captured with Windows cscript.exe.
' The test runs this script through Skrypton (Out writes a line) and compares the output line by line.
' GetObject("winmgmts:...") - the server and the namespace of the moniker (as SWbemLocator.ConnectServer)
On Error Resume Next
Set a = GetObject("winmgmts:\\.\root\cimv2")
Out "dot: " & Err.Number & " " & TypeName(a) : Err.Clear
Set b = GetObject("winmgmts:\\localhost\root\cimv2")
Out "localhost: " & Err.Number & " " & TypeName(b) : Err.Clear
Set c = GetObject("winmgmts:root\cimv2")
Out "namespace only: " & Err.Number & " " & TypeName(c) : Err.Clear
Set d = GetObject("winmgmts:\\no-such-server-skrypton\root\cimv2")
Out "unknown server: " & Err.Number & " " & Hex(Err.Number) & " [" & Err.Description & "]" : Err.Clear
Set e = GetObject("winmgmts:\\.\root\nosuchnamespace")
Out "unknown namespace: " & Err.Number & " " & Hex(Err.Number) & " [" & Err.Description & "]" : Err.Clear
Set f = GetObject("winmgmts:{impersonationLevel=impersonate}!\\.\root\cimv2")
Out "impersonate: " & Err.Number & " " & TypeName(f) : Err.Clear
Set g = GetObject("winmgmts:")
Out "bare: " & Err.Number & " " & TypeName(g) : Err.Clear
Set h = CreateObject("WbemScripting.SWbemLocator").ConnectServer("no-such-server-skrypton", "root\cimv2")
Out "ConnectServer unknown server: " & Err.Number & " " & Hex(Err.Number) & " [" & Err.Description & "] [" & Err.Source & "]" : Err.Clear
Set i = CreateObject("WbemScripting.SWbemLocator").ConnectServer(".", "root\nosuchnamespace")
Out "ConnectServer unknown namespace: " & Err.Number & " " & Hex(Err.Number) & " [" & Err.Description & "] [" & Err.Source & "]" : Err.Clear
Set j = CreateObject("WbemScripting.SWbemLocator").ConnectServer("localhost", "\root\cimv2")
Out "ConnectServer localhost: " & Err.Number & " " & TypeName(j) : Err.Clear
