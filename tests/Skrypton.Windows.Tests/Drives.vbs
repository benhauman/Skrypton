' FileSystemObject Drives / GetDrive / Drive / File.Drive / Folder.Drive: the test runs this script with cscript and with the command line tool
' (the drives of the machine; the values that differ between machines are not printed, only their type) and compares the output
On Error Resume Next
Set fso = CreateObject("Scripting.FileSystemObject")
Sub Show(label)
  WScript.Echo label & ": " & Err.Number & " " & Hex(Err.Number) & " [" & Err.Description & "]" : Err.Clear
End Sub
Set ds = fso.Drives
WScript.Echo "Drives: " & TypeName(ds) & " " & TypeName(ds.Count) & " " & (ds.Count > 0)
n = 0
For Each d In ds
  n = n + 1
  If d.DriveLetter = "C" Then WScript.Echo "  For Each C: " & TypeName(d) & " " & d.Path
Next
WScript.Echo "For Each = Count: " & (n = ds.Count)
Set c = ds("C")
Show "Drives(C) " & TypeName(c)
Set c = ds("c:")
Show "Drives(c:) " & TypeName(c)
Set c = ds("C:\")
Show "Drives(C:) " & TypeName(c)
Set c = ds(0)
Show "Drives(0)"
Set c = ds("Q")
Show "Drives(Q)"
ds.Remove "C"
Show "Drives.Remove"
Set d = fso.GetDrive("C:")
Show "GetDrive C:"
WScript.Echo "TypeName " & TypeName(d) & " default [" & d & "]"
WScript.Echo "DriveLetter " & TypeName(d.DriveLetter) & " [" & d.DriveLetter & "]"
WScript.Echo "Path " & TypeName(d.Path) & " [" & d.Path & "]"
WScript.Echo "DriveType " & TypeName(d.DriveType) & " " & d.DriveType
WScript.Echo "IsReady " & TypeName(d.IsReady) & " " & d.IsReady
WScript.Echo "FileSystem " & TypeName(d.FileSystem) & " " & d.FileSystem
WScript.Echo "VolumeName " & TypeName(d.VolumeName) & " " & (d.VolumeName = fso.GetDrive("c").VolumeName)
WScript.Echo "SerialNumber " & TypeName(d.SerialNumber) & " " & (d.SerialNumber <> 0) & " " & d.SerialNumber & " [" & d.VolumeName & "]" & " " & (d.SerialNumber = fso.GetDrive("c:").SerialNumber)
d.VolumeName = d.VolumeName
Show "set VolumeName (same name)"
WScript.Echo "ShareName " & TypeName(d.ShareName) & " [" & d.ShareName & "]"
WScript.Echo "TotalSize " & TypeName(d.TotalSize) & " " & (d.TotalSize > 0)
WScript.Echo "FreeSpace " & TypeName(d.FreeSpace) & " " & (d.FreeSpace > 0) & " " & (d.FreeSpace <= d.TotalSize)
WScript.Echo "AvailableSpace " & TypeName(d.AvailableSpace) & " " & (d.AvailableSpace <= d.FreeSpace)
WScript.Echo "RootFolder " & TypeName(d.RootFolder) & " [" & d.RootFolder.Path & "] " & d.RootFolder.IsRootFolder
WScript.Echo "IsRootFolder of C:\Windows " & fso.GetFolder("C:\Windows").IsRootFolder
For Each p In Array("c", "C:\", "C:/", "c:\windows", "C:\Windows\notepad.exe", "Q:", "Q", "", "x:y", "CC", "1")
  Set d = Nothing
  Set d = fso.GetDrive(p)
  e = Err.Number : de = Err.Description : Err.Clear
  If d Is Nothing Then WScript.Echo "GetDrive [" & p & "] -> " & e & " [" & de & "]" Else WScript.Echo "GetDrive [" & p & "] -> " & e & " " & d.Path & " " & d.DriveType
Next
Set f = fso.GetFile("C:\Windows\notepad.exe")
WScript.Echo "File.Drive " & TypeName(f.Drive) & " [" & f.Drive & "] " & f.Drive.Path
Set g = fso.GetFolder("C:\Windows")
WScript.Echo "Folder.Drive " & TypeName(g.Drive) & " [" & g.Drive & "]"
WScript.Echo "GetDriveName " & fso.GetDriveName("\\server\share\x") & "|" & fso.GetDriveName("c:x") & "|" & fso.GetDriveName("x") & "|" & fso.GetDriveName("\\server") & "|" & fso.GetDriveName("//server/share/y") & "|" & fso.GetDriveName("\\server\share")
