' Parity script: the expected output (ComParity_WScriptShellFoldersAndDirectory.expected.txt) was captured with Windows cscript.exe.
' The test runs this script through Skrypton (Out writes a line) and compares the output line by line.
' WshShell.CurrentDirectory and WshShell.SpecialFolders - VBScript in a Nutshell 2nd ed. (O'Reilly), 7.4 The WSH Object Model (WshShell, WshSpecialFolders)
On Error Resume Next
Set sh = CreateObject("WScript.Shell")
Set fso = CreateObject("Scripting.FileSystemObject")
Out "CurrentDirectory: " & TypeName(sh.CurrentDirectory) & " " & (sh.CurrentDirectory = fso.GetAbsolutePathName("."))
old = sh.CurrentDirectory
dir = fso.BuildPath(fso.GetSpecialFolder(2).Path, "skrypton_cd_parity")
If Not fso.FolderExists(dir) Then fso.CreateFolder dir
sub1 = fso.BuildPath(dir, "sub")
If Not fso.FolderExists(sub1) Then fso.CreateFolder sub1
sh.CurrentDirectory = sub1
Out "set: " & Err.Number & " " & fso.GetFileName(sh.CurrentDirectory) & " " & fso.GetFileName(fso.GetParentFolderName(sh.CurrentDirectory)) : Err.Clear
Out "FSO follows: " & fso.GetFileName(fso.GetParentFolderName(fso.GetAbsolutePathName("x.txt"))) & " " & fso.FolderExists(".")
sh.CurrentDirectory = ".."
Out "relative: " & Err.Number & " " & fso.GetFileName(sh.CurrentDirectory) : Err.Clear
sh.CurrentDirectory = "sub"
Out "relative sub: " & Err.Number & " " & fso.GetFileName(sh.CurrentDirectory) : Err.Clear
sh.CurrentDirectory = fso.BuildPath(dir, "no_such_folder")
Out "missing: " & Err.Number & " " & Hex(Err.Number) & " [" & Err.Description & "] [" & Err.Source & "] " & fso.GetFileName(sh.CurrentDirectory) : Err.Clear
sh.CurrentDirectory = ""
Out "empty: " & Err.Number & " " & Hex(Err.Number) & " [" & Err.Description & "] " & fso.GetFileName(sh.CurrentDirectory) : Err.Clear
sh.CurrentDirectory = old
fso.DeleteFolder dir, True
Out "restored: " & (sh.CurrentDirectory = old) & " " & fso.FolderExists(dir)

Set sf = sh.SpecialFolders
Out "SpecialFolders: " & TypeName(sf) & " " & sf.Count & " " & sf.Count() & " " & sf.length
n = 0
For Each f In sf
  If TypeName(f) = "String" Then n = n + 1
Next
Out "For Each: " & n
Out "items: " & TypeName(sf(0)) & " " & TypeName(sf.Item(17)) & " " & (sf(4) = sf(10)) & " " & (sf(4) = sf("Desktop")) & " " & (sf(5) = sf("AppData"))
names = Array("AllUsersDesktop", "AllUsersStartMenu", "AllUsersPrograms", "AllUsersStartup", "Desktop", "AppData", "PrintHood", "Templates", "Fonts", "NetHood", "", "StartMenu", "SendTo", "Recent", "Startup", "Favorites", "MyDocuments", "Programs")
s = ""
For i = 0 To 17
  If names(i) <> "" Then s = s & (sf(i) = sh.SpecialFolders(names(i))) & " "
Next
Out "by name = by index: " & s
Out "case: " & (sf("desktop") = sf("Desktop")) & " " & (sf("FONTS") = sf("Fonts")) & " " & (sh.SpecialFolders("mydocuments") = sf(16))
v = sf("NoSuchFolder")
Out "unknown: " & Err.Number & " " & TypeName(v) & " [" & v & "]" : Err.Clear
v = sf("")
Out "empty name: " & Err.Number & " " & TypeName(v) & " [" & v & "]" : Err.Clear
v = sf("4")
Out "numeric name: " & Err.Number & " " & TypeName(v) & " [" & v & "]" : Err.Clear
Out "rounding: " & (sf(1.6) = sf(2)) & " " & (sf(2.5) = sf(2)) & " " & (sf(0.5) = sf(0))
Out "Null, Empty, Nothing: " & (sf(Null) = sf(0)) & " " & (sf(Empty) = sf(0)) & " " & (sf(Nothing) = sf(0)) & " " & Err.Number : Err.Clear
For Each i In Array(18, 99, -1, True)
  v = "-"
  v = sf(i)
  Out "index " & i & ": " & Err.Number & " " & Hex(Err.Number) & " [" & Err.Description & "] " & v : Err.Clear
Next
v = "-"
v = sh.SpecialFolders(18)
Out "SpecialFolders(18): " & Err.Number & " [" & Err.Description & "] " & v : Err.Clear
sf(0) = "x"
Out "assign: " & Err.Number & " " & Err.Description : Err.Clear
