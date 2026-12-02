' Parity script: the expected output (ComParity_InternetExplorerMembers.expected.txt) was captured with Windows cscript.exe.
' The test runs this script through Skrypton (Out writes a line) and compares the output line by line.
' InternetExplorer.Application: Application / Parent / Container, the members that need a page, history, PutProperty / GetProperty, ClientToWindow (issue: coverage of InternetExplorer.Application)
On Error Resume Next
Sub R(l) : Out l & " " & Hex(Err.Number) & " [" & Err.Description & "]" : Err.Clear : End Sub
Dim ie : Set ie = CreateObject("InternetExplorer.Application")
Out TypeName(ie.Application) & "|" & (ie.Application Is ie) & "|" & TypeName(ie.Parent) & "|" & (ie.Parent Is ie) & "|" & TypeName(ie.Container) & "|" & ie.TopLevelContainer
Dim t : t = ie.Type : R "Type before Navigate"
Dim d : Set d = ie.Document : R "Document before Navigate"
ie.Refresh : R "Refresh before Navigate"
ie.Refresh2 1 : R "Refresh2 before Navigate"
ie.GoBack : R "GoBack without history"
ie.GoForward : R "GoForward without history"
ie.PutProperty "answer", 42 : R "PutProperty"
Out ie.GetProperty("answer") & "|" & TypeName(ie.GetProperty("answer")) & "|" & TypeName(ie.GetProperty("missing"))
Dim x, y : x = 100 : y = 100 : ie.ClientToWindow x, y : R "ClientToWindow"
ie.ShowBrowserBar "{30D02401-6A81-11d0-8274-00C04FD5AE38}", False : R "ShowBrowserBar"
ie.Stop : R "Stop before Navigate"
ie.Navigate "about:blank"
Do While ie.Busy Or ie.ReadyState <> 4 : WaitALittle : Loop
Out ie.Type & "|" & TypeName(ie.Document) & "|" & ie.LocationName
ie.Refresh : R "Refresh"
ie.Quit
Sub WaitALittle()
  Dim t0 : t0 = Timer
  Do While Timer - t0 < 0.1 : Loop
End Sub
