' Parity script: the expected output (ComParity_Msxml2DomValidation.expected.txt) was captured with Windows cscript.exe.
' The test runs this script through Skrypton (Out writes a line) and compares the output line by line.
' Msxml2.DOMDocument 3.0 / 6.0: DTD and XSD validation (validateOnParse, validate, validateNode, XMLSchemaCache), ProhibitDTD, the events of load, save to a DOMDocument / Stream (issue: coverage of Msxml2.DOMDocument)
On Error Resume Next
Dim fso : Set fso = CreateObject("Scripting.FileSystemObject")
Dim folder : folder = fso.GetSpecialFolder(2).Path
Dim d, log, v, body, x, c, e, s, o
Sub PE(l, doc)
  Out l & " | " & doc.parseError.errorCode & " | " & Replace(doc.parseError.reason, vbCrLf, "\n")
End Sub
Sub RS() : log = log & "rs" & d.readyState & " " : End Sub
Sub DA() : log = log & "da" & d.readyState & " " : End Sub
Sub WriteFile(name, text)
  Dim t : Set t = fso.CreateTextFile(fso.BuildPath(folder, name), True)
  t.Write text : t.Close
End Sub
WriteFile "skr_val_plain.xml", "<?xml version=""1.0""?>" & vbLf & "<r><a>1</a></r>" & vbLf
WriteFile "skr_val_dtd.xml", "<?xml version=""1.0""?>" & vbLf & "<!DOCTYPE r [" & vbLf & "<!ELEMENT r (a+)>" & vbLf & "<!ELEMENT a (#PCDATA)>" & vbLf & "]>" & vbLf & "<r><b/></r>" & vbLf
Dim dtd : dtd = "<!DOCTYPE r [<!ELEMENT r (a, b?)><!ELEMENT a (#PCDATA)><!ELEMENT b EMPTY><!ATTLIST a id ID #REQUIRED k (x|y) 'x'>]>"
Dim dtd2 : dtd2 = "<!DOCTYPE r [<!ELEMENT r (a, (b|c))><!ELEMENT a (#PCDATA)><!ELEMENT b EMPTY><!ELEMENT c EMPTY>]>"
For Each v In Array("3.0", "6.0")
  Out "== MSXML " & v
  Set d = CreateObject("Msxml2.DOMDocument." & v) : d.async = False
  Out "ProhibitDTD " & d.getProperty("ProhibitDTD") & " validateOnParse " & d.validateOnParse
  Out "dtd load " & d.load(fso.BuildPath(folder, "skr_val_dtd.xml"))
  Out "  " & d.parseError.errorCode & " " & d.parseError.line & "/" & d.parseError.linepos & "/" & d.parseError.filepos & " [" & d.parseError.srcText & "] " & Replace(d.parseError.reason, vbCrLf, "\n")
  Out "  emptied [" & d.xml & "] " & TypeName(d.documentElement)
  d.setProperty "ProhibitDTD", False
  For Each body In Array("<r><a id='i'>t</a></r>", "<r></r>", "<r><a id='i'>t</a><a id='j'/></r>", "<r><a>t</a></r>", "<r><a id='i' z='1'>t</a></r>", "<r><a id='i' k='q'>t</a></r>", "<r><a id='i'>t</a><b>x</b></r>", "<r><a id='i'>t</a><c/></r>", "<r><a id='i'>t</a>text</r>", "<r><a id='1'>t</a></r>")
    d.loadXML dtd & body : PE body, d
  Next
  For Each body In Array("<r><a/></r>", "<r><a/><d/></r>", "<q/>")
    d.loadXML dtd2 & body : PE body, d
  Next
  d.loadXML "<!DOCTYPE r [<!ENTITY e 'x'>]><r>&e;</r>" : PE "no element declarations", d
  d.validateOnParse = False
  Out "not validated " & d.loadXML(dtd & "<r></r>")
  Set e = d.validate() : Out "validate " & TypeName(e) & " " & e.errorCode & " " & Replace(e.reason, vbCrLf, "\n")
  d.loadXML dtd & "<r><a id='i'>t</a></r>"
  Set e = d.validate() : Out "validate valid " & e.errorCode & " [" & e.reason & "]"
  Out "xml " & Replace(d.xml, vbCrLf, "\n")
  d.validateOnParse = True
  Set c = CreateObject("Msxml2.XMLSchemaCache." & v)
  Set s = CreateObject("Msxml2.DOMDocument." & v) : s.async = False
  s.loadXML "<xs:schema xmlns:xs='http://www.w3.org/2001/XMLSchema' targetNamespace='urn:t' xmlns='urn:t' elementFormDefault='qualified'>" & _
    "<xs:element name='r'><xs:complexType><xs:sequence><xs:element name='n' type='xs:int'/><xs:choice><xs:element name='x'/><xs:element name='y'/></xs:choice></xs:sequence>" & _
    "<xs:attribute name='req' type='xs:string' use='required'/><xs:attribute name='d' type='xs:date'/></xs:complexType></xs:element></xs:schema>"
  c.add "urn:t", s : Out "cache add " & Hex(Err.Number) & " " & Replace(Err.Description, vbCrLf, "\n") & " | " & TypeName(c) & " " & c.length : Err.Clear
  If v = "6.0" Then
    Out "namespaceURI [" & c.namespaceURI(0) & "] validateOnLoad " & c.validateOnLoad
    c.add "urn:other", s : Out "add wrong ns " & Hex(Err.Number) & " " & Replace(Err.Description, vbCrLf, "\n") : Err.Clear
    Set x = c.get("urn:t") : Out "get " & Hex(Err.Number) & " " & Replace(Err.Description, vbCrLf, "\n") : Err.Clear
    Set o = CreateObject("Msxml2.XMLSchemaCache.6.0") : o.addCollection c : Out "addCollection " & o.length
    Set x = CreateObject("Msxml2.DOMDocument.6.0") : x.async = False : Set x.schemas = c
    For Each body In Array("<r xmlns='urn:t' req='1'><n>5</n><x/></r>", "<r xmlns='urn:t'><n>5</n><x/></r>", "<r xmlns='urn:t' req='1'><n>abc</n><x/></r>", "<r xmlns='urn:t' req='1'></r>", _
        "<r xmlns='urn:t' req='1'><n>5</n></r>", "<r xmlns='urn:t' req='1'><n>5</n><z/></r>", "<r xmlns='urn:t' req='1' d='x'><n>5</n><x/></r>", "<r xmlns='urn:t' req='1' z='1'><n>5</n><x/></r>", _
        "<q xmlns='urn:t'/>", "<r xmlns='urn:other'/>", "<r xmlns='urn:t' req='1'>t<n>5</n><x/></r>")
      x.loadXML body : PE body, x
    Next
    x.validateOnParse = False
    Out "not validated " & x.loadXML("<r xmlns='urn:t' req='1'><n>abc</n><x/></r>")
    Set e = x.validate() : Out "validate " & TypeName(e) & " " & e.errorCode & " " & Replace(e.reason, vbCrLf, "\n")
    Set e = x.validateNode(x.documentElement) : Out "validateNode " & e.errorCode
  End If
  Set d = CreateObject("Msxml2.DOMDocument." & v)
  d.onreadystatechange = GetRef("RS") : d.ondataavailable = GetRef("DA")
  For Each x In Array(False, True)
    d.async = x
    log = "" : Out "async=" & x & " load " & d.load(fso.BuildPath(folder, "skr_val_plain.xml")) & " [" & log & "] " & d.readyState
    log = "" : Out "  missing " & d.load(fso.BuildPath(folder, "skr_val_none.xml")) & " " & d.parseError.errorCode & " " & Replace(d.parseError.reason, vbCrLf, "\n") & " [" & log & "]"
    log = "" : Out "  missing folder " & d.load(fso.BuildPath(fso.BuildPath(folder, "skr_val_none"), "x.xml")) & " " & d.parseError.errorCode & " [" & log & "]"
    log = "" : Out "  invalid " & d.load(fso.BuildPath(folder, "skr_val_dtd.xml")) & " [" & log & "]"
    log = "" : Out "  loadXML " & d.loadXML("<x/>") & " [" & log & "]"
  Next
  d.async = False : d.load fso.BuildPath(folder, "skr_val_plain.xml")
  Set o = CreateObject("Msxml2.DOMDocument." & v)
  d.save o : Out "save to document " & Hex(Err.Number) & " " & Replace(o.xml, vbCrLf, "\n") : Err.Clear
  Set s = CreateObject("ADODB.Stream") : s.Type = 1 : s.Open
  d.save s : Out "save to stream " & Hex(Err.Number) & " " & s.Size : Err.Clear
  s.Position = 0 : s.Type = 2 : s.Charset = "utf-8" : Out "  " & Replace(s.ReadText, vbCrLf, "\n") : s.Close
Next
fso.DeleteFile fso.BuildPath(folder, "skr_val_plain.xml")
fso.DeleteFile fso.BuildPath(folder, "skr_val_dtd.xml")
