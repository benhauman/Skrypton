' Scriptlet.TypeLib: the test runs this script with cscript and with the command line tool (files of its own in the temporary folder, which it
' removes; the test replaces RUNID with a name of the run) and compares the output - the properties, GUID, AddURL / Write / Reset (the type
' library of a script component, written by the system's Scriptlet.TypeLib)
On Error Resume Next
Set fso = CreateObject("Scripting.FileSystemObject")
Sub Show(l) : WScript.Echo l & ": " & Err.Number & " " & Hex(Err.Number) & " [" & Err.Description & "]" : Err.Clear : End Sub
tmp = fso.GetSpecialFolder(2).Path
Set t = CreateObject("Scriptlet.TypeLib")
WScript.Echo "TypeName " & TypeName(t) & " VarType " & VarType(t)
WScript.Echo "Doc [" & t.Doc & "] " & TypeName(t.Doc) & " Name [" & t.Name & "] " & TypeName(t.Name) & " Path [" & t.Path & "] " & TypeName(t.Path)
WScript.Echo t.MajorVersion
WScript.Echo t.MinorVersion
g = t.GUID
WScript.Echo "GUID len " & Len(g) & " same " & (Left(g, 38) = Left(t.GUID, 38)) & " format " & (Left(g, 1) = "{" And Mid(g, 38, 1) = "}" And Mid(g, 10, 1) = "-" And UCase(Mid(g, 2, 36)) = Mid(g, 2, 36)) & " NUL " & Asc(Mid(g, 39, 1))
Set t2 = CreateObject("Scriptlet.TypeLib")
WScript.Echo "two objects differ " & (t.GUID <> t2.GUID)
t.GUID = "{abcdefab-2222-3333-4444-555555555555}" : Show "set GUID"
WScript.Echo Left(t.GUID, 38) & " " & Len(t.GUID)
t.GUID = "abcdefab-2222-3333-4444-555555555556" : Show "set GUID without braces"
t.GUID = "nonsense" : Show "set GUID nonsense"
WScript.Echo Left(t.GUID, 38)
t.Doc = 5 : t.Name = "SkrLib" : Show "set Doc Name"
WScript.Echo t.Doc & " " & TypeName(t.Doc) & " " & t.Name
t.MajorVersion = 2 : t.MinorVersion = "3" : Show "set versions"
WScript.Echo t.MajorVersion
WScript.Echo t.MinorVersion
t.MajorVersion = "x" : Show "MajorVersion x"
t.MajorVersion = 70000 : Show "MajorVersion 70000"
t.MinorVersion = -1 : Show "MinorVersion -1"
WScript.Echo t.MinorVersion
t.MinorVersion = -2.6 : Show "MinorVersion -2.6"
t.MinorVersion = 65535.4 : Show "MinorVersion 65535.4"
WScript.Echo t.MinorVersion
t.MinorVersion = 65536 : Show "MinorVersion 65536"
WScript.Echo t.MajorVersion
wsc = fso.BuildPath(tmp, "skrypton_tl_RUNID.wsc")
tlb = fso.BuildPath(tmp, "skrypton_tl_RUNID.tlb")
Set f = fso.CreateTextFile(wsc, True)
f.WriteLine "<?xml version=""1.0""?><component><registration progid=""Skrypton.TL"" classid=""{11111111-2222-3333-4444-555555555555}"" version=""1.00""/>"
f.WriteLine "<public><property name=""P""/><method name=""M""/></public><script language=""VBScript""><![CDATA[" & vbCrLf & "Dim P" & vbCrLf & "Function M() : End Function" & vbCrLf & "]]></script></component>"
f.Close
t.Path = tlb
WScript.Echo "Path " & (t.Path = tlb)
t.AddURL wsc : Show "AddURL"
t.Write
WScript.Echo "Write " & (Err.Number = 0 Or Err.Number = &H8002801C) : Err.Clear
WScript.Echo "type library written " & fso.FileExists(tlb)
t.AddURL fso.BuildPath(tmp, "skrypton_tl_RUNID_nosuch.wsc") : Show "AddURL missing"
t.Write : Show "Write missing"
t.Reset : Show "Reset"
WScript.Echo "after Reset " & t.Doc & " " & t.Name & " " & (t.Path = tlb) & " " & Left(t.GUID, 38)
WScript.Echo t.MajorVersion
fso.DeleteFile tlb
t.Write
WScript.Echo "Write after Reset " & (Err.Number = 0 Or Err.Number = &H8002801C) & " " & fso.FileExists(tlb) : Err.Clear
fso.DeleteFile wsc : fso.DeleteFile tlb
