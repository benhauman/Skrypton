' Parity script: the expected output (ComParity_MicrosoftXMLDOM.expected.txt) was captured with Windows cscript.exe.
' The test runs this script through Skrypton (Out writes a line) and compares the output line by line.
' Microsoft.XMLDOM and the other ProgIDs of the MSXML 3 DOM document
For Each p In Array("Microsoft.XMLDOM", "Microsoft.XMLDOM.1.0", "Microsoft.FreeThreadedXMLDOM", "Microsoft.FreeThreadedXMLDOM.1.0", "MSXML.DOMDocument", "MSXML2.DOMDocument")
  Set d = CreateObject(p)
  d.async = False
  d.loadXML "<a><b x=""1"">t</b></a>"
  Out p & ": " & TypeName(d) & " " & d.documentElement.firstChild.text & " " & d.selectSingleNode("//b").getAttribute("x") & " " & TypeName(d.selectNodes("//b")) & " " & d.parseError.errorCode
Next
