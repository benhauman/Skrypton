' Parity script: the expected output (ComParity_CdoMessageModel.expected.txt) was captured with Windows cscript.exe.
' The test runs this script through Skrypton (Out writes a line) and compares the output line by line.
' CDO.Message: the properties, Fields, BodyPart / TextBodyPart / HTMLBodyPart, GetStream, Reply / ReplyAll / Forward, attachments, DataSource, the pickup directory, CDO.Configuration Load / Fields (as Windows, verified with cscript)
On Error Resume Next
Sub Show(l) : Out l & ": " & Hex(Err.Number) & " [" & Replace(Err.Description, vbCrLf, "\n") & "]" : Err.Clear : End Sub
Function V(x)
  If IsObject(x) Then
    If x Is Nothing Then V = "Nothing" Else V = TypeName(x)
  ElseIf IsNull(x) Then
    V = "Null"
  Else
    V = TypeName(x) & "[" & x & "]"
  End If
End Function
Set fso = CreateObject("Scripting.FileSystemObject")
Set m = CreateObject("CDO.Message")
m.From = "a@example.com"
m.To = "b@example.com"
m.Subject = "Hello"
m.TextBody = "Line 1" & vbCrLf & "Line 2"
Out "defaults AutoGenerateTextBody " & V(m.AutoGenerateTextBody) & " MDNRequested " & V(m.MDNRequested) & " MIMEFormatted " & V(m.MIMEFormatted) & " DSNOptions " & V(m.DSNOptions) & " Keywords " & V(m.Keywords)
Out "Organization " & V(m.Organization) & " ReplyTo " & V(m.ReplyTo) & " Sender " & V(m.Sender) & " SentOn " & V(m.SentOn) & " ReceivedTime " & V(m.ReceivedTime) & " FollowUpTo " & V(m.FollowUpTo) & " Newsgroups " & V(m.Newsgroups)
Show "properties"
Set f = m.Fields
Out "Fields " & TypeName(f) & " " & f.Count
Out "subject field " & V(f("urn:schemas:mailheader:subject").Value) & " " & V(f("urn:schemas:httpmail:subject").Value)
Out "to field " & V(f("urn:schemas:mailheader:to").Value) & " from " & V(f("urn:schemas:httpmail:from").Value)
For Each x In f
  If x.Name = "urn:schemas:mailheader:thread-index" Then
    Out "  field " & x.Name & " type " & x.Type & " length " & Len(x.Value)
  Else
    Out "  field " & x.Name & " = " & V(x.Value) & " type " & x.Type
  End If
Next
f("urn:schemas:mailheader:x-custom") = "custom"
f("urn:schemas:httpmail:importance") = 2
f.Update
Show "fields update"
Set bp = m.BodyPart
Out "BodyPart " & TypeName(bp) & " " & bp.ContentMediaType & " parts " & bp.BodyParts.Count & " charset " & bp.Charset & " cte " & bp.ContentTransferEncoding
Set tp = m.TextBodyPart
Out "TextBodyPart " & TypeName(tp) & " " & tp.ContentMediaType & " " & tp.Charset & " " & tp.ContentTransferEncoding & " parent " & TypeName(tp.Parent)
Set hp = m.HTMLBodyPart
Out "HTMLBodyPart " & V(hp)
Show "parts"
Set s = m.GetStream
Out "GetStream " & TypeName(s) & " type " & s.Type & " charset " & s.Charset
txt = s.ReadText
lines = Split(txt, vbCrLf)
For Each l In lines
  If Left(l, 11) <> "Message-ID:" And Left(l, 5) <> "Date:" And Left(l, 13) <> "thread-index:" And InStr(l, "boundary") = 0 And Left(l, 7) <> "------=" Then Out "  | " & l
Next
Show "GetStream"
m.HTMLBody = "<html><body><b>Bold</b> text</body></html>"
Out "after HTMLBody: TextBody [" & Replace(m.TextBody, vbCrLf, "\n") & "] parts " & m.BodyPart.BodyParts.Count & " " & m.BodyPart.ContentMediaType & " HTMLBodyPart " & m.HTMLBodyPart.ContentMediaType
m.AutoGenerateTextBody = False
m.HTMLBody = "<p>Second</p>"
Out "AutoGenerateTextBody False: TextBody [" & Replace(m.TextBody, vbCrLf, "\n") & "]"
Set r = m.Reply
Out "Reply " & TypeName(r) & " To [" & r.To & "] Subject [" & r.Subject & "] From [" & r.From & "]"
Set r2 = m.ReplyAll
Out "ReplyAll To [" & r2.To & "] CC [" & r2.CC & "]"
Set fw = m.Forward
Out "Forward Subject [" & fw.Subject & "] To [" & fw.To & "] parts " & fw.BodyPart.BodyParts.Count & " " & fw.BodyPart.ContentMediaType
Show "reply forward"
p = fso.BuildPath(fso.GetSpecialFolder(2).Path, "skr_cdo_att.txt")
Set tf = fso.CreateTextFile(p, True) : tf.Write "attachment" : tf.Close
Set a = m.AddAttachment(p)
Out "attachment " & a.FileName & " " & a.ContentMediaType & " cte " & a.ContentTransferEncoding & " parent " & TypeName(a.Parent) & " fields " & a.Fields.Count & " disposition " & V(a.Fields("urn:schemas:mailheader:content-disposition").Value)
Out "after attachment " & m.BodyPart.ContentMediaType & " " & m.BodyPart.BodyParts.Count
q = fso.BuildPath(fso.GetSpecialFolder(2).Path, "skr_cdo_saved.txt")
a.SaveToFile q : Show "SaveToFile"
Out "saved " & fso.GetFile(q).Size
Set ds = a.GetDecodedContentStream : Out "decoded " & TypeName(ds) & " " & ds.ReadText
Set es = a.GetEncodedContentStream : Out "encoded " & TypeName(es) & " [" & Replace(es.ReadText, vbCrLf, "\n") & "]"
Show "content streams"
Out "GetFieldParameter " & a.GetFieldParameter("urn:schemas:mailheader:content-type", "name")
Show "GetFieldParameter"
Set nb = m.BodyPart.AddBodyPart : Out "AddBodyPart " & TypeName(nb) & " " & m.BodyPart.BodyParts.Count
Show "AddBodyPart"
Set dsrc = m.DataSource : Out "DataSource " & TypeName(dsrc)
Set st = m.GetStream
Set m2 = CreateObject("CDO.Message")
m2.DataSource.OpenObject st, "_Stream"
Show "OpenObject"
Out "reloaded Subject [" & m2.Subject & "] From [" & m2.From & "] To [" & m2.To & "] attachments " & m2.Attachments.Count & " custom " & V(m2.Fields("urn:schemas:mailheader:x-custom").Value)
Set gi = m.GetInterface("IDataSource") : Out "GetInterface " & TypeName(gi)
Show "GetInterface"
x = m.CreateMHTMLBody("file:///" & Replace(p, "\", "/")) : Show "CreateMHTMLBody"
Set rp = m.AddRelatedBodyPart(p, "img1", 1) : Out "AddRelatedBodyPart " & TypeName(rp) : Show "AddRelatedBodyPart"
' pickup directory
pd = fso.BuildPath(fso.GetSpecialFolder(2).Path, "skr_pickup")
If fso.FolderExists(pd) Then fso.DeleteFolder pd, True
fso.CreateFolder pd
Set c = CreateObject("CDO.Configuration")
c.Fields("http://schemas.microsoft.com/cdo/configuration/sendusing") = 1
c.Fields("http://schemas.microsoft.com/cdo/configuration/smtpserverpickupdirectory") = pd
c.Fields.Update
Out "config sendusing " & V(c.Fields("http://schemas.microsoft.com/cdo/configuration/sendusing").Value)
Set m3 = CreateObject("CDO.Message")
Set m3.Configuration = c
m3.From = "a@example.com" : m3.To = "b@example.com" : m3.Subject = "Pickup" : m3.TextBody = "Body"
m3.Send : Show "Send pickup"
Out "pickup files " & fso.GetFolder(pd).Files.Count
For Each pf In fso.GetFolder(pd).Files
  Out "  " & fso.GetExtensionName(pf.Name)
  t = fso.OpenTextFile(pf.Path).ReadAll
  For Each l In Split(t, vbCrLf)
    If Left(l, 11) <> "Message-ID:" And Left(l, 5) <> "Date:" And Left(l, 13) <> "thread-index:" Then Out "  | " & l
  Next
Next
m3.Post : Show "Post"
x = m3.PostReply : Show "PostReply"
Set c2 = CreateObject("CDO.Configuration")
c2.Load 0 : Show "Load cdoDefaults"
Out "loaded sendusing " & V(c2.Fields("http://schemas.microsoft.com/cdo/configuration/sendusing").Value)
c2.Load 3 : Show "Load cdoOutlookExpress"
Set ci = c.GetInterface("IDataSource") : Show "Config GetInterface"
Set fl = c.Fields
fl.Append "urn:x:test", 8, 0, 0, "v" : Show "Fields.Append"
fl.Delete "urn:x:test" : Show "Fields.Delete"
fl.Resync : Show "Fields.Resync"
fl.Refresh : Show "Fields.Refresh"
fl.CancelUpdate : Show "Fields.CancelUpdate"
Set fd = fl("http://schemas.microsoft.com/cdo/configuration/sendusing")
Out "Field Type " & fd.Type & " ActualSize " & fd.ActualSize & " Attributes " & fd.Attributes & " Precision " & fd.Precision & " NumericScale " & fd.NumericScale & " Status " & fd.Status
Out "OriginalValue " & V(fd.OriginalValue) & " UnderlyingValue " & V(fd.UnderlyingValue) & " Properties " & fd.Properties.Count
Show "Field props"
fso.DeleteFolder pd, True : fso.DeleteFile p : fso.DeleteFile q
