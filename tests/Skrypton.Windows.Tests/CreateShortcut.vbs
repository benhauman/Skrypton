' WshShell.CreateShortcut: the test runs this script with cscript and with the command line tool (a folder of its own in the temporary folder,
' which it removes; the test replaces RUNID with a name of the run) and compares the output - the shortcuts are the shell's (.lnk ShellLink, .url InternetShortcut), as WSH writes and reads them
On Error Resume Next
Set sh = CreateObject("WScript.Shell")
Set fso = CreateObject("Scripting.FileSystemObject")
dir = fso.BuildPath(fso.GetSpecialFolder(2).Path, "skrypton_shortcut_parity_RUNID")
If fso.FolderExists(dir) Then fso.DeleteFolder dir, True
fso.CreateFolder dir
Sub Show(label)
  WScript.Echo label & ": " & Err.Number & " " & Hex(Err.Number) & " [" & Replace(Err.Description, dir, "<dir>") & "] [" & Err.Source & "]" : Err.Clear
End Sub
Sub Dump(s)
  WScript.Echo "  FullName=" & Replace(s.FullName, dir, "<dir>") & " Arguments=[" & s.Arguments & "] Description=[" & s.Description & "] Hotkey=[" & s.Hotkey & "] IconLocation=[" & s.IconLocation & "] TargetPath=[" & s.TargetPath & "] WindowStyle=" & s.WindowStyle & " WorkingDirectory=[" & s.WorkingDirectory & "]"
  If Err.Number <> 0 Then Show "  dump"
End Sub
lnk = fso.BuildPath(dir, "a.lnk")
Set s = sh.CreateShortcut(lnk)
Show "create"
WScript.Echo TypeName(s) & " exists " & fso.FileExists(lnk)
Dump s
s.TargetPath = "C:\Windows\notepad.exe"
s.Arguments = "x.txt"
s.Description = "Notepad"
s.Hotkey = "ctrl+alt+n"
s.IconLocation = "C:\Windows\notepad.exe, 0"
s.WindowStyle = 3
s.WorkingDirectory = "C:\Windows"
Show "set"
Dump s
s.Save
Show "save"
WScript.Echo "exists " & fso.FileExists(lnk)
Set t = sh.CreateShortcut(lnk)
Show "reload"
Dump t
s.RelativePath = "x"
Show "set RelativePath"
v = s.RelativePath
Show "get RelativePath"
s.Hotkey = "nonsense"
Show "bad hotkey"
s.WindowStyle = 99
WScript.Echo "WindowStyle " & s.WindowStyle & " " & TypeName(s.WindowStyle)
s.WindowStyle = "7"
WScript.Echo "WindowStyle " & s.WindowStyle & " " & TypeName(s.WindowStyle)
s.TargetPath = "%WINDIR%\notepad.exe"
WScript.Echo "env target " & s.TargetPath
s.TargetPath = "C:\No\Such\File.exe"
WScript.Echo "missing target " & s.TargetPath
s.WorkingDirectory = "rel"
WScript.Echo "relative working directory " & s.WorkingDirectory
s.Arguments = 5
WScript.Echo "Arguments " & TypeName(s.Arguments) & " " & s.Arguments
For Each h In Array("Ctrl+Shift+F5", "ALT+SHIFT+1", "a", "", "Shift+a", "Ctrl+Alt+Shift+Z", "Ext+Ctrl+A", "CTRL+ALT+DEL", "Ctrl+Alt+Delete", "Ctrl + Alt + B", "Ctrl+Alt+F24", "Ctrl+Alt+F25", "Ctrl+Alt+Esc", "Ctrl+Alt+Escape", "Ctrl+Alt+Enter", "Ctrl+Alt+Return", "Ctrl+Alt+NumPad5", "Ctrl+Alt+Multiply", "Ctrl+Alt+lwin", "Ctrl+Alt+PageUp", "Ctrl+Alt+Prior", "Ctrl+Alt+Backspace", "Ctrl+Alt+Back", "Ctrl+", "Shift", "Control+A", "A+Ctrl", "Ctrl+Alt", "+A", "Ctrl+Ctrl+A", "Ctrl+Alt+NumLock", "Ctrl+Alt+oem_clear", "Ctrl+Alt+Capital")
  s.Hotkey = "Alt+Ctrl+Q"
  s.Hotkey = h
  e = Err.Number : Err.Clear
  WScript.Echo "hotkey [" & h & "] -> " & e & " [" & s.Hotkey & "]"
Next
For Each i In Array("notepad.exe", "a.ico,  5", "a.ico,x", "a,b.ico,-3", "")
  s.IconLocation = i
  e = Err.Number : Err.Clear
  WScript.Echo "icon [" & i & "] -> " & e & " [" & s.IconLocation & "]"
Next
Set u = sh.CreateShortcut(fso.BuildPath(dir, "b.txt"))
Show "create txt"
Set u = sh.CreateShortcut("")
Show "create empty"
url = fso.BuildPath(dir, "c.url")
Set u = sh.CreateShortcut(url)
Show "create url"
WScript.Echo TypeName(u) & " [" & u.TargetPath & "] " & Replace(u.FullName, dir, "<dir>")
u.TargetPath = "https://example.com/"
u.Save
Show "save url"
u.Description = "x"
Show "url description"
Set f = fso.OpenTextFile(url)
WScript.Echo Replace(f.ReadAll, vbCrLf, "|")
f.Close
Set u = sh.CreateShortcut(url)
WScript.Echo "reloaded url: " & u.TargetPath
u.TargetPath = "www.example.com"
WScript.Echo "guessed protocol: " & u.TargetPath
u.TargetPath = "not a url"
Show "bad url"
WScript.Echo "after bad url: " & u.TargetPath
Set u = sh.CreateShortcut(fso.BuildPath(dir, "C.LNK"))
Show "uppercase LNK"
WScript.Echo TypeName(u)
Set u = sh.CreateShortcut(fso.BuildPath(dir, "nosuch\e.lnk"))
u.TargetPath = "C:\Windows"
u.Save
Show "save in missing folder"
Set u = sh.CreateShortcut(fso.BuildPath(dir, "e.lnk"))
u.Save
Show "save without target"
Set u = sh.CreateShortcut(fso.BuildPath(dir, "e.lnk"))
Dump u
fso.DeleteFolder dir, True
