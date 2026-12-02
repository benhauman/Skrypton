' Parity script: the expected output (ComParity_CdoMessageMime.expected.txt) was captured with Windows cscript.exe.
' The test runs this script through Skrypton (Out writes a line) and compares the output line by line.
' CDO.Message: the MIME text of GetStream as CDOSYS writes it (multipart/mixed / alternative, the quoted original of Reply / Forward, a text message) (as Windows, verified with cscript)
Set fso = CreateObject("Scripting.FileSystemObject")
Function Dump(t)
  Dim re : Set re = New RegExp : re.Global = True
  re.Pattern = "----=_NextPart_[0-9A-F_.]+" : t = re.Replace(t, "<B>")
  re.Pattern = "thread-index: [^\r]+" : t = re.Replace(t, "thread-index: <T>")
  re.Pattern = "Message-ID: [^\r]+" : t = re.Replace(t, "Message-ID: <M>")
  re.Pattern = "Date: [^\r]+" : t = re.Replace(t, "Date: <D>")
  re.Pattern = "Sent:(</B>)?\s[^\r]+" : t = re.Replace(t, "Sent: <S>")
  Dump = t
End Function
Set m = CreateObject("CDO.Message")
m.From = "Ann <a@example.com>" : m.To = "b@example.com; c@example.com" : m.CC = "d@example.com" : m.Subject = "Hi there"
m.HTMLBody = "<html><body><p>Hello <b>World</b> x</p></body></html>"
p = fso.BuildPath(fso.GetSpecialFolder(2).Path, "skr_a.bin")
Set tf = fso.CreateTextFile(p, True) : tf.Write "AB" : tf.Close
m.AddAttachment p
Out Dump(m.GetStream.ReadText)
Out "=== REPLY"
Set r = m.Reply
Out Dump(r.GetStream.ReadText)
Out "=== FORWARD"
Set fw = m.Forward
Out Dump(fw.GetStream.ReadText)
fso.DeleteFile p
Out "=== TEXT ONLY"
Set t = CreateObject("CDO.Message")
t.From = "a@example.com" : t.To = "b@example.com" : t.Subject = "S" : t.TextBody = "plain = text   " & vbCrLf & String(100, "x")
Out Dump(t.GetStream.ReadText)
On Error Resume Next
Set tp = t.TextBodyPart : Out "TextBodyPart on text-only: " & Hex(Err.Number) & " " & Err.Description : Err.Clear
t.HTMLBody = "<p>h</p>"
Set tp = t.TextBodyPart : Out "TextBodyPart " & tp.ContentMediaType & " [" & tp.Charset & "] " & tp.ContentTransferEncoding & " parent " & tp.Parent.ContentMediaType
Set hp = t.HTMLBodyPart : Out "HTMLBodyPart " & hp.ContentMediaType & " [" & hp.Charset & "] " & hp.ContentTransferEncoding
Out "TextBody [" & Replace(t.TextBody, vbCrLf, "\n") & "]"
Set e = CreateObject("CDO.Message")
Out "empty: " & e.BodyPart.ContentMediaType & " [" & Replace(Dump(e.GetStream.ReadText), vbCrLf, "\n") & "]"
