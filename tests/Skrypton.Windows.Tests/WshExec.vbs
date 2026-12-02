' WshShell.Exec of an application that runs while the script goes on: the test runs this script with cscript and the command line tool and
' compares the output - Status 0 / 1, StdIn, StdOut / StdErr read while it runs (Read, ReadLine, Skip, AtEndOfLine, Line, Column), ExitCode,
' Terminate, the errors of the streams (54 Bad file mode, 91 after Close; writing to an application that has ended is not compared: WSH reports
' 0x800700E8 on one machine and nothing on another), AppActivate of a
' title that no window has
On Error Resume Next
Sub R(l) : WScript.Echo l & " " & Hex(Err.Number) & " [" & Replace(Err.Description, vbCrLf, "") & "]" : Err.Clear : End Sub
Dim sh : Set sh = CreateObject("WScript.Shell")
Dim e : Set e = sh.Exec("cmd /c more")
WScript.Echo "running " & e.Status & " " & e.ExitCode & " pid " & (e.ProcessID > 0) & " " & TypeName(e.StdIn) & " " & TypeName(e.StdOut) & " " & TypeName(e.StdErr)
e.StdIn.WriteLine "hello"
e.StdIn.Write "world" & vbCrLf
WScript.Echo "stdin line " & e.StdIn.Line & " col " & e.StdIn.Column
e.StdIn.Close
Do While (e.Status = 0) And (Err.Number = 0) : WScript.Sleep 20 : Loop
WScript.Echo "finished " & e.Status & " " & e.ExitCode & " [" & Replace(e.StdOut.ReadAll, vbCrLf, "|") & "]"
Set e = sh.Exec("cmd /c exit 3")
Do While (e.Status = 0) And (Err.Number = 0) : WScript.Sleep 20 : Loop
WScript.Echo "exit code " & e.ExitCode
Set e = sh.Exec("ping -n 30 127.0.0.1")
WScript.Echo "long " & e.Status & " " & e.ExitCode
e.Terminate : R "terminate"
Do While (e.Status = 0) And (Err.Number = 0) : WScript.Sleep 20 : Loop
WScript.Echo "terminated " & e.Status & " " & e.ExitCode
e.Terminate : R "terminate again"
Set e = sh.Exec("cmd /c echo abc& echo def& echo ghi& echo err 1>&2")
Dim o : Set o = e.StdOut
WScript.Echo "line " & o.Line & " col " & o.Column
WScript.Echo "read [" & o.Read(2) & "] col " & o.Column & " eol " & o.AtEndOfLine
o.Skip 1 : WScript.Echo "eol " & o.AtEndOfLine
o.SkipLine : WScript.Echo "line " & o.Line & " [" & o.ReadLine & "] line " & o.Line
WScript.Echo "rest [" & Replace(o.ReadAll, vbCrLf, "|") & "] end " & o.AtEndOfStream & " line " & o.Line
WScript.Echo "stderr [" & Replace(e.StdErr.ReadAll, vbCrLf, "|") & "]"
Do While (e.Status = 0) And (Err.Number = 0) : WScript.Sleep 20 : Loop
Dim x : x = o.ReadLine : R "readline at end"
o.Write "x" : R "write stdout"
Dim i : Set i = e.StdIn
x = i.ReadLine : R "read stdin"
i.Close : R "close"
i.Write "b" : R "write after close"
WScript.Echo "AppActivate " & sh.AppActivate("No window has this title (skrypton)")
