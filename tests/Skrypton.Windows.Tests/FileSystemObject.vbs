' FileSystemObject: the test runs this script with cscript and with the command line tool (a folder of its own in the temporary folder, which it
' removes; the test replaces RUNID with a name of the run) and compares the output - also File.Type / Folder.Type as the shell names them,
' GetSpecialFolder 0 / 1 and the root folder of C:
On Error Resume Next
Set fso = CreateObject("Scripting.FileSystemObject")
Sub Show(label)
  WScript.Echo label & ": " & Err.Number & " [" & Err.Description & "]" : Err.Clear
End Sub
base = fso.BuildPath(fso.GetSpecialFolder(2).Path, "skrypton_fso7_RUNID")
If fso.FolderExists(base) Then fso.DeleteFolder base, True
fso.CreateFolder base
Function P(rel)
  P = fso.BuildPath(base, rel)
End Function
Function R(path)
  R = Replace(path, base, "<b>")
End Function
fso.CreateFolder P("src")
fso.CreateFolder P("src\sub")
fso.CreateTextFile(P("src\a.txt")).Write "aaa"
fso.CreateTextFile(P("src\b.txt")).Write "bb"
fso.CreateTextFile(P("src\c.log")).Write "c"
fso.CreateTextFile(P("src\sub\d.txt")).Write "dddd"
fso.CreateFolder P("src")
Show "CreateFolder existing"
fso.CreateFolder P("x\y")
Show "CreateFolder missing parent"
' wildcards
fso.CreateFolder P("dst")
fso.CopyFile P("src\*.txt"), P("dst\")
Show "CopyFile *.txt"
WScript.Echo "  " & fso.FileExists(P("dst\a.txt")) & fso.FileExists(P("dst\b.txt")) & fso.FileExists(P("dst\c.log"))
fso.CopyFile P("src\*.xyz"), P("dst\")
Show "CopyFile no match"
fso.CopyFile P("src\?.txt"), P("dst"), False
Show "CopyFile ? overwrite False"
fso.DeleteFile P("dst\*.txt")
Show "DeleteFile *.txt"
WScript.Echo "  " & fso.FileExists(P("dst\a.txt"))
fso.DeleteFile P("dst\*.txt")
Show "DeleteFile no match"
fso.MoveFile P("src\*.log"), P("dst\")
Show "MoveFile *.log"
WScript.Echo "  " & fso.FileExists(P("dst\c.log")) & fso.FileExists(P("src\c.log"))
fso.CopyFolder P("src"), P("copy")
Show "CopyFolder"
WScript.Echo "  " & fso.FileExists(P("copy\a.txt")) & fso.FileExists(P("copy\sub\d.txt"))
fso.CopyFolder P("src"), P("copy"), False
Show "CopyFolder overwrite False"
fso.CopyFolder P("s*"), P("dst\")
Show "CopyFolder wildcard"
WScript.Echo "  " & fso.FolderExists(P("dst\src")) & fso.FolderExists(P("dst\src\sub"))
fso.DeleteFolder P("dst\s*")
Show "DeleteFolder wildcard"
WScript.Echo "  " & fso.FolderExists(P("dst\src"))
fso.MoveFolder P("co*"), P("dst\")
Show "MoveFolder wildcard"
WScript.Echo "  " & fso.FolderExists(P("dst\copy")) & fso.FolderExists(P("copy"))
' File
Set f = fso.GetFile(P("src\a.txt"))
WScript.Echo "File.Type [" & f.Type & "] ParentFolder " & TypeName(f.ParentFolder) & " " & R(f.ParentFolder)
WScript.Echo "ShortName " & TypeName(f.ShortName) & " [" & f.ShortName & "] ShortPath " & (LCase(f.ShortPath) = LCase(fso.GetFile(f.ShortPath).ShortPath))
f.Copy P("dst\")
Show "File.Copy to folder\"
f.Copy P("dst\a2.txt")
Show "File.Copy no overwrite argument"
f.Copy P("dst\a2.txt")
Show "File.Copy again"
f.Name = "renamed.txt"
Show "File.Name ="
WScript.Echo "  " & f.Name & " " & fso.FileExists(P("src\renamed.txt")) & " " & R(f.Path)
f.Name = "b.txt"
Show "File.Name = existing"
f.Move P("dst\")
Show "File.Move to folder\"
WScript.Echo "  " & R(f.Path)
' Folder
Set g = fso.GetFolder(P("src"))
WScript.Echo "Folder.Type [" & g.Type & "] Size " & TypeName(g.Size) & " " & g.Size & " ParentFolder " & TypeName(g.ParentFolder) & " " & (g.ParentFolder.Path = base)
WScript.Echo "Dates " & TypeName(g.DateCreated) & " " & TypeName(g.DateLastModified) & " " & TypeName(g.DateLastAccessed)
WScript.Echo "Root ParentFolder " & TypeName(fso.GetFolder("C:\").ParentFolder)
WScript.Echo "Folder ShortName " & TypeName(g.ShortName) & " [" & g.ShortName & "]"
Set t = g.CreateTextFile("new.txt")
Show "Folder.CreateTextFile"
t.Close
WScript.Echo "  " & fso.FileExists(P("src\new.txt"))
Set t = g.CreateTextFile("new.txt", False)
Show "Folder.CreateTextFile existing, False"
Set n = g.SubFolders.Add("added")
Show "SubFolders.Add"
WScript.Echo "  " & TypeName(n) & " " & R(n.Path)
Set n = g.SubFolders.Add("added")
Show "SubFolders.Add existing"
g.Name = "src2"
Show "Folder.Name ="
WScript.Echo "  " & R(g.Path)
g.Copy P("gcopy")
Show "Folder.Copy no overwrite argument"
WScript.Echo "  " & fso.FileExists(P("gcopy\sub\d.txt"))
' TextStream Line / Column
Set t = fso.CreateTextFile(P("lc.txt"), True)
WScript.Echo "write " & t.Line & "/" & t.Column
t.Write "ab"
WScript.Echo "after ab " & t.Line & "/" & t.Column
t.WriteLine "cd"
WScript.Echo "after WriteLine " & t.Line & "/" & t.Column
t.WriteBlankLines 2
WScript.Echo "after 2 blank " & t.Line & "/" & t.Column
t.Write "x" & vbCrLf & "yz"
WScript.Echo "after x crlf yz " & t.Line & "/" & t.Column
t.Close
Set t = fso.OpenTextFile(P("lc.txt"))
WScript.Echo "read " & t.Line & "/" & t.Column
s = t.Read(1)
WScript.Echo "after Read 1 " & t.Line & "/" & t.Column
s = t.ReadLine
WScript.Echo "after ReadLine " & t.Line & "/" & t.Column
t.SkipLine
WScript.Echo "after SkipLine " & t.Line & "/" & t.Column
s = t.ReadAll
WScript.Echo "after ReadAll " & t.Line & "/" & t.Column
t.Close
WScript.Echo "GetSpecialFolder 0 " & TypeName(fso.GetSpecialFolder(0)) & " " & (LCase(fso.GetSpecialFolder(0).Path) = LCase(CreateObject("WScript.Shell").ExpandEnvironmentStrings("%WINDIR%")))
WScript.Echo "GetSpecialFolder 1 " & (LCase(fso.GetSpecialFolder(1).Path) = LCase(CreateObject("WScript.Shell").ExpandEnvironmentStrings("%WINDIR%\System32")))
x = fso.GetSpecialFolder(3)
Show "GetSpecialFolder 3"
fso.DeleteFolder base, True
