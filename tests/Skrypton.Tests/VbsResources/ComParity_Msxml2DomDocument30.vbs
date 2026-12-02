' Parity script: the expected output (ComParity_Msxml2DomDocument30.expected.txt) was captured with Windows cscript.exe.
' The test runs this script through Skrypton (Out writes a line) and compares the output line by line.
' Msxml2.DOMDocument.3.0: onreadystatechange, namespaces, validate, url, implementation, character data, splitText (as Windows, verified with cscript)
On Error Resume Next
progId = "Msxml2.DOMDocument.3.0"
Sub Show(l) : Out l & ": " & Hex(Err.Number) & " [" & Replace(Err.Description, vbCrLf, "\n") & "]" : Err.Clear : End Sub
Dim d, states
Sub Changed() : states = states & d.readyState & " " : End Sub
Set d = CreateObject(progId)
d.onreadystatechange = GetRef("Changed")
d.async = False
d.loadXML "<r xmlns:a=""urn:a"" xmlns=""urn:d""><a:x/></r>"
Out "states loadXML [" & states & "]"
Set ns = d.namespaces
Out "namespaces " & ns.length & " [" & ns.namespaceURI(0) & "] [" & ns.namespaceURI(1) & "]"
Show "namespaces"
Set e = d.validate
Out "validate " & Hex(e.errorCode) & " [" & Replace(e.reason, vbCrLf, "\n") & "]"
Show "validate"
Set fso = CreateObject("Scripting.FileSystemObject")
p = fso.BuildPath(fso.GetSpecialFolder(2).Path, "skr_dom30.xml")
Set tf = fso.CreateTextFile(p, True) : tf.Write "<f/>" : tf.Close
states = ""
d.load p
Out "states load [" & states & "] url " & (d.url = p) & " " & Left(d.url, 7)
fso.DeleteFile p
Set i = d.implementation
Out "hasFeature " & i.hasFeature("XML", "2.0") & " " & i.hasFeature("xml", "") & " " & i.hasFeature("Core", "1.0")
Set c = d.createComment("hello")
Out "comment data " & c.data & " length " & c.length & " " & c.substringData(1, 2)
c.appendData "!" : c.insertData 0, "<" : c.deleteData 1, 1 : c.replaceData 0, 1, "[" : Out c.data
Show "chardata"
Set t = d.createTextNode("abcdef") : Set t2 = t.splitText(2) : Out "splitText " & t.data & " " & t2.data
Show "splitText"
x = d.validate.errorCode : Show "validate after load"
Out "parseError " & d.parseError.errorCode & " line " & d.parseError.line & " linepos " & d.parseError.linepos & " filepos " & d.parseError.filepos & " [" & d.parseError.srcText & "] url [" & d.parseError.url & "]"
