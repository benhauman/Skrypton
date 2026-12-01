' Parity script: the expected output (ComParity_FileSystemObjectDeleteForce.expected.txt) was captured with Windows cscript.exe.
' The test runs this script through Skrypton (Out writes a line) and compares the output line by line.
' FileSystemObject: DeleteFile / DeleteFolder / File.Delete / Folder.Delete with and without Force (a folder always with what it has; a read-only one: 70 Permission denied without Force), Attributes (ReadOnly, Directory)
Set fso = CreateObject("Scripting.FileSystemObject")
base = fso.GetSpecialFolder(2) & "\skrypton_fd_" & fso.GetTempName()
Sub MakeTree(path)
  fso.CreateFolder path
  fso.CreateFolder path & "\sub"
  fso.CreateTextFile(path & "\a.txt").Close
  fso.CreateTextFile(path & "\sub\b.txt").Close
End Sub
On Error Resume Next
MakeTree base & "1"
fso.GetFolder(base & "1").Delete False
Out "Folder.Delete False non-empty: " & Err.Number & " exists=" & fso.FolderExists(base & "1") : Err.Clear
MakeTree base & "2"
fso.GetFolder(base & "2").Delete
Out "Folder.Delete (no arg): " & Err.Number & " exists=" & fso.FolderExists(base & "2") : Err.Clear
MakeTree base & "3"
fso.GetFile(base & "3\a.txt").Attributes = 1
fso.GetFolder(base & "3").Delete False
Out "read-only file, Force False: " & Err.Number & " " & Err.Description & " exists=" & fso.FolderExists(base & "3") : Err.Clear
fso.GetFolder(base & "3").Delete True
Out "read-only file, Force True: " & Err.Number & " exists=" & fso.FolderExists(base & "3") : Err.Clear
MakeTree base & "4"
fso.DeleteFolder base & "4", False
Out "DeleteFolder False non-empty: " & Err.Number & " exists=" & fso.FolderExists(base & "4") : Err.Clear
MakeTree base & "5"
fso.GetFile(base & "5\sub\b.txt").Attributes = 1
fso.DeleteFolder base & "5"
Out "DeleteFolder read-only, no Force: " & Err.Number & " " & Err.Description & " exists=" & fso.FolderExists(base & "5") : Err.Clear
fso.DeleteFolder base & "5", True
Out "DeleteFolder read-only, Force: " & Err.Number & " exists=" & fso.FolderExists(base & "5") : Err.Clear
base2 = fso.GetSpecialFolder(2) & "\skrypton_ff_" & fso.GetTempName()
Sub MakeReadOnly(p) : fso.CreateTextFile(p).Close : fso.GetFile(p).Attributes = 1 : End Sub
On Error Resume Next
MakeReadOnly base2 & "1"
fso.DeleteFile base2 & "1"
Out "DeleteFile read-only: " & Err.Number & " " & Err.Description & " exists=" & fso.FileExists(base2 & "1") : Err.Clear
fso.DeleteFile base2 & "1", True
Out "DeleteFile read-only Force: " & Err.Number & " exists=" & fso.FileExists(base2 & "1") : Err.Clear
MakeReadOnly base2 & "2"
fso.GetFile(base2 & "2").Delete
Out "File.Delete read-only: " & Err.Number & " " & Err.Description & " exists=" & fso.FileExists(base2 & "2") : Err.Clear
fso.GetFile(base2 & "2").Delete True
Out "File.Delete read-only Force: " & Err.Number & " exists=" & fso.FileExists(base2 & "2") : Err.Clear
p = base & "attr"
fso.CreateTextFile(p).Close
Set f = fso.GetFile(p)
Out "read-only before: " & (f.Attributes And 1)
f.Attributes = f.Attributes Or 1
Out "read-only after: " & (fso.GetFile(p).Attributes And 1)
f.Attributes = f.Attributes And Not 1
Out "read-only cleared: " & (fso.GetFile(p).Attributes And 1)
fso.DeleteFile p
Out "folder: " & ((fso.GetFolder(fso.GetSpecialFolder(2)).Attributes And 16) = 16)
