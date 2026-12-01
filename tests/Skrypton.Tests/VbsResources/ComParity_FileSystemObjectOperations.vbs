' Parity script: the expected output (ComParity_FileSystemObjectOperations.expected.txt) was captured with Windows cscript.exe.
' The test runs this script through Skrypton (Out writes a line) and compares the output line by line.
' FileSystemObject wildcards, CopyFolder, CreateFolder, File / Folder Copy, Move, Name, ParentFolder, Size, CreateTextFile, SubFolders.Add, TextStream Line / Column
On Error Resume Next
Set fso = CreateObject("Scripting.FileSystemObject")
Sub Show(label)
  Out label & ": " & Err.Number & " [" & Err.Description & "]" : Err.Clear
End Sub
base = fso.BuildPath(fso.GetSpecialFolder(2).Path, "skrypton_fso7")
If fso.FolderExists(base) Then fso.DeleteFolder base, True
fso.CreateFolder base
sep = "\"
If (InStr(base, "/") > 0) And (InStr(base, "\") = 0) Then sep = "/"
Function P(rel)
  P = fso.BuildPath(base, Replace(rel, "\", sep)) ' the separator of the temporary folder ("/" on Linux)
End Function
Function R(path)
  R = Replace(Replace(path, base, "<b>"), "/", "\")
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
Out "  " & fso.FileExists(P("dst\a.txt")) & fso.FileExists(P("dst\b.txt")) & fso.FileExists(P("dst\c.log"))
fso.CopyFile P("src\*.xyz"), P("dst\")
Show "CopyFile no match"
fso.CopyFile P("src\?.txt"), P("dst"), False
Show "CopyFile ? overwrite False"
fso.DeleteFile P("dst\*.txt")
Show "DeleteFile *.txt"
Out "  " & fso.FileExists(P("dst\a.txt"))
fso.DeleteFile P("dst\*.txt")
Show "DeleteFile no match"
fso.MoveFile P("src\*.log"), P("dst\")
Show "MoveFile *.log"
Out "  " & fso.FileExists(P("dst\c.log")) & fso.FileExists(P("src\c.log"))
fso.CopyFolder P("src"), P("copy")
Show "CopyFolder"
Out "  " & fso.FileExists(P("copy\a.txt")) & fso.FileExists(P("copy\sub\d.txt"))
fso.CopyFolder P("src"), P("copy"), False
Show "CopyFolder overwrite False"
fso.CopyFolder P("s*"), P("dst\")
Show "CopyFolder wildcard"
Out "  " & fso.FolderExists(P("dst\src")) & fso.FolderExists(P("dst\src\sub"))
fso.DeleteFolder P("dst\s*")
Show "DeleteFolder wildcard"
Out "  " & fso.FolderExists(P("dst\src"))
fso.MoveFolder P("co*"), P("dst\")
Show "MoveFolder wildcard"
Out "  " & fso.FolderExists(P("dst\copy")) & fso.FolderExists(P("copy"))
' File
Set f = fso.GetFile(P("src\a.txt"))
Out "File ParentFolder " & TypeName(f.ParentFolder) & " " & R(f.ParentFolder)
Out "ShortName " & TypeName(f.ShortName) & " [" & f.ShortName & "] ShortPath " & (LCase(f.ShortPath) = LCase(fso.GetFile(f.ShortPath).ShortPath))
f.Copy P("dst\")
Show "File.Copy to folder\"
f.Copy P("dst\a2.txt")
Show "File.Copy no overwrite argument"
f.Copy P("dst\a2.txt")
Show "File.Copy again"
f.Name = "renamed.txt"
Show "File.Name ="
Out "  " & f.Name & " " & fso.FileExists(P("src\renamed.txt")) & " " & R(f.Path)
f.Name = "b.txt"
Show "File.Name = existing"
f.Move P("dst\")
Show "File.Move to folder\"
Out "  " & R(f.Path)
' Folder
Set g = fso.GetFolder(P("src"))
Out "Folder Size " & TypeName(g.Size) & " " & g.Size & " ParentFolder " & TypeName(g.ParentFolder) & " " & (g.ParentFolder.Path = base)
Out "Dates " & TypeName(g.DateCreated) & " " & TypeName(g.DateLastModified) & " " & TypeName(g.DateLastAccessed)
Out "Folder ShortName " & TypeName(g.ShortName) & " [" & g.ShortName & "]"
Set t = g.CreateTextFile("new.txt")
Show "Folder.CreateTextFile"
t.Close
Out "  " & fso.FileExists(P("src\new.txt"))
Set t = g.CreateTextFile("new.txt", False)
Show "Folder.CreateTextFile existing, False"
Set n = g.SubFolders.Add("added")
Show "SubFolders.Add"
Out "  " & TypeName(n) & " " & R(n.Path)
Set n = g.SubFolders.Add("added")
Show "SubFolders.Add existing"
g.Name = "src2"
Show "Folder.Name ="
Out "  " & R(g.Path)
g.Copy P("gcopy")
Show "Folder.Copy no overwrite argument"
Out "  " & fso.FileExists(P("gcopy\sub\d.txt"))
' TextStream Line / Column
Set t = fso.CreateTextFile(P("lc.txt"), True)
Out "write " & t.Line & "/" & t.Column
t.Write "ab"
Out "after ab " & t.Line & "/" & t.Column
t.WriteLine "cd"
Out "after WriteLine " & t.Line & "/" & t.Column
t.WriteBlankLines 2
Out "after 2 blank " & t.Line & "/" & t.Column
t.Write "x" & vbCrLf & "yz"
Out "after x crlf yz " & t.Line & "/" & t.Column
t.Close
Set t = fso.OpenTextFile(P("lc.txt"))
Out "read " & t.Line & "/" & t.Column
s = t.Read(1)
Out "after Read 1 " & t.Line & "/" & t.Column
s = t.ReadLine
Out "after ReadLine " & t.Line & "/" & t.Column
t.SkipLine
Out "after SkipLine " & t.Line & "/" & t.Column
s = t.ReadAll
Out "after ReadAll " & t.Line & "/" & t.Column
t.Close
x = fso.GetSpecialFolder(3)
Show "GetSpecialFolder 3"
fso.DeleteFolder base, True
