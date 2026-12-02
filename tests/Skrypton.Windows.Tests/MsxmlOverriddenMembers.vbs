' Msxml2.DOMDocument members that an element overrides (attributes, dataType, nodeTypedValue): the test runs this script with cscript and the
' command line tool and compares the output - on .NET Framework reading them was "Subscript out of range" (issue #388)
On Error Resume Next
Dim xmldoc : Set xmldoc = CreateObject("MSXML2.DOMDocument")
Dim root : Set root = xmldoc.appendChild(xmldoc.createElement("Data"))
Dim att : Set att = xmldoc.createAttribute("aliasname")
att.Text = "NewCIAsset"
root.Attributes.setNamedItem att
WScript.Echo "setNamedItem " & Err.Number & " " & xmldoc.xml : Err.Clear
Dim a : Set a = root.Attributes
WScript.Echo "attributes " & Err.Number & " " & TypeName(a) & " " & a.length & " " & root.Attributes.getNamedItem("aliasname").Text : Err.Clear
root.setAttribute "second", "2"
WScript.Echo "length " & root.Attributes.length & " " & root.Attributes(1).nodeName : Err.Clear
root.Attributes.removeNamedItem "aliasname"
WScript.Echo "removeNamedItem " & Err.Number & " " & xmldoc.xml : Err.Clear
WScript.Echo "dataType " & Err.Number & " " & IsNull(root.dataType) & " " & TypeName(root.nodeTypedValue) & " [" & root.nodeTypedValue & "]" : Err.Clear
Dim n : Set n = root.appendChild(xmldoc.createElement("n"))
n.dataType = "int" : n.nodeTypedValue = 5
WScript.Echo "typed " & Err.Number & " " & n.dataType & " " & n.nodeTypedValue & " " & n.xml : Err.Clear
