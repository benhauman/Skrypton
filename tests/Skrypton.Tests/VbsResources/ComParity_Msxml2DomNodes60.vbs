' Parity script: the expected output (ComParity_Msxml2DomNodes60.expected.txt) was captured with Windows cscript.exe.
' The test runs this script through Skrypton (Out writes a line) and compares the output line by line.
' IXMLDOMNode / IXMLDOMElement / list / map / document members of Msxml2.DOMDocument.6.0: node types, siblings, create*, clone, remove / replace, XSLT, events (as Windows, verified with cscript)
On Error Resume Next
progId = "Msxml2.DOMDocument.6.0"
Sub Show(l) : Out l & ": " & Hex(Err.Number) & " [" & Replace(Err.Description, vbCrLf, "\n") & "]" : Err.Clear : End Sub
Function N(o)
  If o Is Nothing Then N = "Nothing" Else N = TypeName(o) & ":" & o.nodeName
End Function
Function V(x)
  If IsNull(x) Then V = "Null" Else V = TypeName(x) & "[" & x & "]"
End Function
Set d = CreateObject(progId)
d.async = False
ok = d.loadXML("<?xml version=""1.0""?><root xmlns:a=""urn:a"" id=""r""><!--c--><a:item n=""1"">x</a:item><item n=""2"" m=""3""/>text<![CDATA[cd]]><?pi data?></root>")
Out "load " & ok & " " & d.parseError.reason
Out "doc nodeName " & d.nodeName & " nodeType " & d.nodeType & " " & d.nodeTypeString & " " & V(d.nodeValue) & " parent " & N(d.parentNode) & " owner " & TypeName(d.ownerDocument) & " children " & d.childNodes.length & " has " & d.hasChildNodes
Out "doc text [" & d.text & "] baseName [" & d.baseName & "] prefix [" & d.prefix & "] ns [" & d.namespaceURI & "] parsed " & d.parsed & " readyState " & d.readyState & " url [" & d.url & "]"
Out "doc first " & N(d.firstChild) & " last " & N(d.lastChild) & " doctype " & N(d.doctype)
Set dt = CreateObject(progId) : dt.async = False : dt.validateOnParse = False
If InStr(progId, "6.0") > 0 Then dt.setProperty "ProhibitDTD", False
Out "dtd load " & dt.loadXML("<!DOCTYPE root [<!ATTLIST root id ID #IMPLIED><!ENTITY e ""ent"">]><root id=""r"">&e;<x/></root>") & " " & dt.parseError.reason
Out "doctype " & N(dt.doctype) & " name " & dt.doctype.name & " type " & dt.doctype.nodeType & " entities " & dt.doctype.entities.length & " nodeFromID " & N(dt.nodeFromID("r")) & " " & N(dt.nodeFromID("nope"))
Out "entity ref " & N(dt.documentElement.firstChild) & " type " & dt.documentElement.firstChild.nodeType & " text [" & dt.documentElement.text & "]"
Show "dtd"
Out "implementation " & TypeName(d.implementation) & " " & d.implementation.hasFeature("XML", "1.0") & " " & d.implementation.hasFeature("DOM", "1.0") & " " & d.implementation.hasFeature("MS-DOM", "1.0")
Out "namespaces " & TypeName(d.namespaces) & " " & d.namespaces.length
Show "namespaces"
Out "schemas " & TypeName(d.schemas)
Show "schemas"
Set r = d.documentElement
For Each c In r.childNodes
  Out "  " & N(c) & " type " & c.nodeType & " " & c.nodeTypeString & " base [" & c.baseName & "] prefix [" & c.prefix & "] ns [" & c.namespaceURI & "] value " & V(c.nodeValue) & " parent " & N(c.parentNode) & " owner " & TypeName(c.ownerDocument) & " prev " & N(c.previousSibling) & " next " & N(c.nextSibling) & " has " & c.hasChildNodes & " specified " & c.specified & " parsed " & c.parsed & " dataType " & V(c.dataType) & " definition " & TypeName(c.definition) & " attributes " & TypeName(c.attributes)
Next
Set a = r.getAttributeNode("id")
Out "attr " & N(a) & " type " & a.nodeType & " " & a.nodeTypeString & " value " & V(a.nodeValue) & " parent " & N(a.parentNode) & " specified " & a.specified & " " & TypeName(r.getAttributeNode("nope"))
Out "getElementsByTagName " & TypeName(d.getElementsByTagName("item")) & " " & d.getElementsByTagName("item").length & " " & d.getElementsByTagName("*").length & " " & r.getElementsByTagName("a:item").length
Set cm = d.createComment("hello") : Out "createComment " & N(cm) & " " & cm.data & " " & cm.xml & " " & cm.length
Set fr = d.createDocumentFragment : Out "createDocumentFragment " & N(fr) & " " & fr.nodeType
fr.appendChild d.createElement("f1") : fr.appendChild d.createElement("f2")
r.appendChild fr : Out "fragment appended " & r.childNodes.length & " " & fr.childNodes.length
Set er = d.createEntityReference("e") : Out "createEntityReference " & N(er) & " " & er.nodeType & " [" & er.text & "]"
Show "createEntityReference"
Set n1 = d.createNode(1, "x:el", "urn:x") : Out "createNode 1 " & N(n1) & " " & n1.namespaceURI & " " & n1.prefix & " " & n1.baseName & " " & n1.xml
Set n2 = d.createNode("element", "y", "") : Out "createNode element " & N(n2)
Set n3 = d.createNode(2, "at", "") : Out "createNode 2 " & N(n3)
Set n4 = d.createNode(8, "", "") : Out "createNode 8 " & N(n4)
Set n5 = d.createNode(99, "z", "") : Show "createNode 99"
Set cl = r.cloneNode(False) : Out "cloneNode False " & cl.xml & " parent " & N(cl.parentNode)
Set cl2 = r.firstChild.nextSibling.cloneNode(True) : Out "cloneNode True " & cl2.xml
Set rm = r.removeChild(r.firstChild) : Out "removeChild " & N(rm) & " " & r.firstChild.nodeName
x = r.removeChild(d.createElement("q")) : Show "removeChild not a child"
Set rp = r.replaceChild(d.createElement("new"), r.firstChild) : Out "replaceChild " & N(rp) & " " & r.firstChild.nodeName
r.appendChild d.createTextNode("a") : r.appendChild d.createTextNode("b")
c1 = r.childNodes.length : r.normalize : Out "normalize " & c1 & " -> " & r.childNodes.length
r.removeAttribute "id" : Out "removeAttribute " & V(r.getAttribute("id"))
r.removeAttribute "nope" : Show "removeAttribute nope"
Set na = d.createAttribute("na") : na.value = "v"
Set old = r.setAttributeNode(na) : Out "setAttributeNode " & TypeName(old) & " " & r.getAttribute("na")
Set ra = r.removeAttributeNode(na) : Out "removeAttributeNode " & N(ra) & " " & V(r.getAttribute("na"))
Set l = d.getElementsByTagName("item")
Out "nextNode " & N(l.nextNode) & " " & N(l.nextNode) & " " & N(l.nextNode)
l.reset : Out "reset " & N(l.nextNode)
Set it = d.selectSingleNode("//item")
Set m = it.attributes
Out "getQualifiedItem " & N(m.getQualifiedItem("n", "")) & " " & TypeName(m.getQualifiedItem("n", "urn:x"))
Out "map nextNode " & N(m.nextNode) & " " & N(m.nextNode) & " " & N(m.nextNode)
m.reset : Out "map reset " & N(m.nextNode)
Set rq = m.removeQualifiedItem("m", "") : Out "removeQualifiedItem " & N(rq) & " " & m.length
x = d.firstChild.nodeValue : Out "pi nodeValue " & V(x)
it.firstChild.nodeValue = "changed" : Show "nodeValue on element child"
Set t = d.createTextNode("t") : t.nodeValue = "tv" : Out "text nodeValue " & t.nodeValue
r.nodeValue = "x" : Show "nodeValue on element"
Set d2 = CreateObject(progId)
Set imN = d2.importNode(r, False) : Out "importNode " & N(imN) & " " & TypeName(imN.ownerDocument)
Show "importNode"
Set xsl = CreateObject(progId)
xsl.loadXML "<xsl:stylesheet version=""1.0"" xmlns:xsl=""http://www.w3.org/1999/XSL/Transform""><xsl:output method=""text""/><xsl:template match=""/"">count=<xsl:value-of select=""count(//item)""/></xsl:template></xsl:stylesheet>"
Out "transformNode [" & d.transformNode(xsl) & "]"
Show "transformNode"
Set outDoc = CreateObject(progId)
d.transformNodeToObject xsl, outDoc : Show "transformNodeToObject"
Out "out [" & outDoc.xml & "]"
Set nd = CreateObject(progId) : nd.loadXML "<a/>"
Set nd.documentElement = nd.createElement("b") : Show "set documentElement"
Out nd.xml
nd.abort : Show "abort"
Set e = nd.validate : Show "validate"
Out TypeName(e)
Set e2 = nd.validateNode(nd.documentElement) : Show "validateNode"
Sub Nop() : End Sub
nd.ondataavailable = GetRef("Nop") : Show "ondataavailable"
nd.onreadystatechange = GetRef("Nop") : Show "onreadystatechange"
nd.ontransformnode = GetRef("Nop") : Show "ontransformnode"
Out "readyState " & nd.readyState
nd.text = "x" : Show "doc text set"
