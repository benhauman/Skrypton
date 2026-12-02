' Shell.Application: the test runs this script with cscript and with the command line tool (a folder of its own in the temporary folder, which
' it removes; the test replaces RUNID with a name of the run) and compares the output - NameSpace, Folder, FolderItems, FolderItem over the file
' system, the members of the shell of Windows (the virtual folders, Windows, Verbs, GetLink, IsRestricted, ...) that do not show anything.
' No CopyHere / MoveHere that fails: Windows shows a dialog for it.
On Error Resume Next
Set fso = CreateObject("Scripting.FileSystemObject")
Set sh = CreateObject("Shell.Application")
' the temporary folder as the shell has it (its long path; TEMP may have short names)
base = fso.BuildPath(sh.NameSpace(fso.GetSpecialFolder(2).Path).Self.Path, "skrypton_shell_parity_RUNID")
Sub Show(label)
  WScript.Echo label & ": " & Err.Number & " " & Hex(Err.Number) & " [" & Err.Description & "]" : Err.Clear
End Sub
Function R(p)
  R = Replace(p, base, "<b>")
End Function
If fso.FolderExists(base) Then fso.DeleteFolder base, True
fso.CreateFolder base
fso.CreateFolder fso.BuildPath(base, "sub")
fso.CreateFolder fso.BuildPath(base, "Aaa")
fso.CreateTextFile(fso.BuildPath(base, "a.txt")).Write "hello"
fso.CreateTextFile(fso.BuildPath(base, "b.log")).Write "x"
fso.CreateTextFile(fso.BuildPath(base, "C.txt")).Write String(2000, "x")
fso.CreateTextFile(fso.BuildPath(base, "d.txt")).Write String(2000000, "x")
fso.CreateTextFile(fso.BuildPath(base, "h.txt")).Write "h"
fso.GetFile(fso.BuildPath(base, "h.txt")).Attributes = 2
CreateObject("WScript.Shell").CreateShortcut(fso.BuildPath(base, "l.lnk")).Save

WScript.Echo "TypeName " & TypeName(sh) & " Application " & TypeName(sh.Application) & " Parent " & TypeName(sh.Parent)
Set f = sh.NameSpace(base)
WScript.Echo "NameSpace " & TypeName(f) & " Title [" & f.Title & "] " & TypeName(f.Self) & " " & R(f.Self.Path) & " default [" & f & "]"
WScript.Echo "ParentFolder " & TypeName(f.ParentFolder) & " " & f.ParentFolder.Title & " Application " & TypeName(f.Application)
WScript.Echo "trailing separator " & R(sh.NameSpace(base & "\").Self.Path)
Set items = f.Items
WScript.Echo "Items " & TypeName(items) & " Count " & items.Count & " " & TypeName(items.Count) & " Application " & TypeName(items.Application)
For Each it In items
  WScript.Echo "  " & TypeName(it) & " " & it.Name & " " & R(it.Path) & " IsFolder " & it.IsFolder & " IsFileSystem " & it.IsFileSystem & " IsLink " & it.IsLink & " IsBrowsable " & it.IsBrowsable & " Size " & it.Size & " " & TypeName(it.Size) & " Type [" & it.Type & "] ModifyDate " & TypeName(it.ModifyDate) & " | " & f.GetDetailsOf(it, 0) & " | " & f.GetDetailsOf(it, 1) & " | " & f.GetDetailsOf(it, 2) & " | " & TypeName(f.GetDetailsOf(it, 3))
Next
WScript.Echo "Item(0) " & items.Item(0).Name & " Item(""a.txt"") " & items.Item("a.txt").Name & " Item() " & R(items.Item().Path)
WScript.Echo "Item(99) " & TypeName(items.Item(99)) & " Item(-1) " & TypeName(items.Item(-1)) & " Item(""1"") " & TypeName(items.Item("1"))
Show "Item"
x = items.Item(99).Name
Show "Item(99).Name"
Set p = f.ParseName("a.txt")
WScript.Echo "ParseName " & TypeName(p) & " " & p.Name & " default [" & p & "] Parent " & TypeName(p.Parent) & " " & p.Parent.Title & " Application " & TypeName(p.Application)
WScript.Echo "ParseName case " & f.ParseName("A.TXT").Name & " hidden " & TypeName(f.ParseName("h.txt")) & " missing " & TypeName(f.ParseName("nosuch.txt"))
Show "ParseName"
Set g = f.ParseName("sub").GetFolder
WScript.Echo "GetFolder " & TypeName(g) & " " & g.Title & " " & R(g.Self.Path)
x = p.GetFolder
Show "GetFolder of a file"
WScript.Echo "GetDetailsOf header " & f.GetDetailsOf(Nothing, 0) & "," & f.GetDetailsOf(Empty, 1) & "," & f.GetDetailsOf(Empty, 2) & "," & f.GetDetailsOf(Nothing, 3) & "," & f.GetDetailsOf(Nothing, 4)
WScript.Echo "NameSpace(Self) " & TypeName(sh.NameSpace(f.Self)) & " missing " & TypeName(sh.NameSpace(base & "\no\such"))
Show "NameSpace"
x = sh.NameSpace(fso.BuildPath(base, "a.txt")).Title
Show "NameSpace(file)"

f.NewFolder "made"
Show "NewFolder"
WScript.Echo "made " & fso.FolderExists(fso.BuildPath(base, "made"))
f.NewFolder "made"
Show "NewFolder again"
Set dst = sh.NameSpace(fso.BuildPath(base, "made"))
dst.CopyHere fso.BuildPath(base, "a.txt"), 4 + 16
Show "CopyHere"
WScript.Echo "copied " & fso.FileExists(fso.BuildPath(base, "made\a.txt")) & " " & dst.Items.Count
dst.MoveHere fso.BuildPath(base, "b.log"), 4 + 16
Show "MoveHere"
WScript.Echo "moved " & fso.FileExists(fso.BuildPath(base, "made\b.log")) & " " & fso.FileExists(fso.BuildPath(base, "b.log"))
dst.CopyHere p, 4 + 16
Show "CopyHere FolderItem"
dst.CopyHere fso.BuildPath(base, "sub"), 4 + 16
Show "CopyHere folder"
WScript.Echo "made items " & dst.Items.Count
Set dst2 = sh.NameSpace(fso.BuildPath(base, "sub"))
dst2.CopyHere dst.Items, 4 + 16
Show "CopyHere FolderItems"
WScript.Echo "sub items " & dst2.Items.Count
dst2.MoveHere fso.BuildPath(base, "Aaa"), 4 + 16
Show "MoveHere folder"
WScript.Echo "moved folder " & fso.FolderExists(fso.BuildPath(base, "sub\Aaa")) & " " & fso.FolderExists(fso.BuildPath(base, "Aaa"))

Set c = f.ParseName("C.txt")
c.ModifyDate = #1/2/2020 3:04:05 AM#
Show "ModifyDate ="
WScript.Echo "ModifyDate " & fso.GetFile(fso.BuildPath(base, "C.txt")).DateLastModified
c.Name = "E.txt"
Show "Name ="
WScript.Echo "renamed " & fso.FileExists(fso.BuildPath(base, "E.txt")) & " " & fso.FileExists(fso.BuildPath(base, "C.txt")) & " " & fso.FileExists(fso.BuildPath(base, "E.txt.txt"))

' the shell of Windows
Set lnk = f.ParseName("l.lnk")
WScript.Echo "shortcut " & lnk.Name & " " & lnk.IsLink & " GetLink " & TypeName(lnk.GetLink)
Show "GetLink"
WScript.Echo "Verbs " & TypeName(p.Verbs) & " " & (p.Verbs.Count > 0)
Show "Verbs"
WScript.Echo "NameSpace(17) " & TypeName(sh.NameSpace(17)) & " " & sh.NameSpace(17).Title & " " & TypeName(sh.NameSpace(17).Items.Count)
WScript.Echo "NameSpace(5) " & (sh.NameSpace(5).Self.Path = CreateObject("WScript.Shell").SpecialFolders("MyDocuments")) & " NameSpace(36) " & sh.NameSpace(36).Self.Path
WScript.Echo "root " & sh.NameSpace("C:\").Title & " | " & sh.NameSpace("C:\").Self.Name & " | " & sh.NameSpace("C:\").Self.Path & " | " & sh.NameSpace("C:\").ParentFolder.Title
Show "virtual folders"
WScript.Echo "Windows " & TypeName(sh.Windows.Count)
WScript.Echo "IsRestricted " & sh.IsRestricted("Explorer", "NoRun") & " " & TypeName(sh.IsRestricted("Explorer", "NoRun"))
WScript.Echo "GetSystemInformation " & (sh.GetSystemInformation("PhysicalMemoryInstalled") > 0) & " " & TypeName(sh.GetSystemInformation("ProcessorArchitecture"))
WScript.Echo "IsServiceRunning " & TypeName(sh.IsServiceRunning("Spooler")) & " CanStartStopService " & TypeName(sh.CanStartStopService("Spooler"))
WScript.Echo "ExplorerPolicy " & TypeName(sh.ExplorerPolicy("ValueName")) & " GetSetting " & TypeName(sh.GetSetting(1))
Show "shell"
fso.DeleteFolder base, True
