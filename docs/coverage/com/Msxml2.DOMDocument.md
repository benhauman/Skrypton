# Msxml2.DOMDocument - coverage

**Microsoft documentation:** [IXMLDOMDocument-DOMDocument](https://learn.microsoft.com/en-us/previous-versions/windows/desktop/ms756987(v=vs.85)), [XML DOM Methods](https://learn.microsoft.com/en-us/previous-versions/windows/desktop/ms757828(v=vs.85)) (MSXML 6.0 DOM reference)
**Implementation:** `src/Skrypton/RuntimeSupport/Components/Msxml2DOMDocument` (`ScriptonMsxml2DOMDocument.cs`, `ScriptonMsxml2DOMDocument60.cs`, `ScriptonXmlParseError.cs`, `MsxmlSelection.cs`)
**Parity tests:** `ComParity_Msxml2DOMDocument.vbs`, `ComParity_Msxml2DomValidation.vbs` (DTD / XSD validation, XMLSchemaCache, ProhibitDTD, the events of load, save to a DOMDocument / Stream), `ComParity_Msxml2DomNodes30.vbs`, `ComParity_Msxml2DomNodes60.vbs` (the IXMLDOMNode / element / list / map / document members of MSXML 3 and 6), `ComParity_Msxml2DomDocument30.vbs`, `ComParity_Msxml2DomDocument60.vbs` (onreadystatechange, namespaces, validate, url, implementation, character data), `ComParity_Msxml2DocumentProperties.vbs`, `ComParity_Msxml2BinaryData.vbs`, `ComParity_Msxml2ParseError.vbs`, `ComParity_Msxml2SelectNothing.vbs`, `ComParity_BooleanArguments.vbs`, `ComParity_WScriptShellScriptletWmiAdodbTypeNames.vbs` (expected output captured with cscript and the real COM component)

ProgIDs:
- MSXML 3 document (`DOMDocument`, XSLPattern selection): `Msxml2.DOMDocument`, `Msxml2.DOMDocument.3.0`, `Msxml2.FreeThreadedDOMDocument`, `Msxml2.FreeThreadedDOMDocument.3.0`, `Microsoft.XMLDOM`, `Microsoft.XMLDOM.1.0`, `Microsoft.FreeThreadedXMLDOM`, `Microsoft.FreeThreadedXMLDOM.1.0`, `MSXML.DOMDocument` (ComParity_MicrosoftXMLDOM).
- MSXML 6 document (`DOMDocument60`, XPath selection, resolveExternals False): `Msxml2.DOMDocument.6.0`, `Msxml2.FreeThreadedDOMDocument.6.0`.
- `responseXML` of Msxml2.ServerXMLHTTP is the same document class.

## Summary

| Members (MSDN) | Implemented | Partial | Not implemented | Not applicable | Coverage |
|---|---|---|---|---|---|
| 100 | 94 | 6 | 0 | 0 | 97% |

Coverage = (implemented + partial / 2) / (members - not applicable). Basis: the members of IXMLDOMDocument / IXMLDOMDocument2 / IXMLDOMDocument3 (document-specific members), IXMLDOMNode, IXMLDOMElement, IXMLDOMNodeList, IXMLDOMNamedNodeMap, IXMLDOMAttribute and IXMLDOMParseError. The node members are counted once (IXMLDOMNode section), not again per node type. IXMLDOMText, IXMLDOMCDATASection, IXMLDOMProcessingInstruction and the extra members of IXMLDOMSelection are not counted.

## DOMDocument object (IXMLDOMDocument / IXMLDOMDocument2 / IXMLDOMDocument3)

| Member | Kind | Status | Parity test | Notes |
|---|---|---|---|---|
| async | Property | Implemented | yes | True by default; as MSXML in cscript (no message loop) a load of a file completes before load returns - readyState 4, ondataavailable at readyState 3 |
| doctype | Property | Implemented | yes | IXMLDOMDocumentType (name, entities, notations); Nothing without a DOCTYPE. |
| documentElement | Property | Implemented | yes | Read and write (a new root element replaces the old one). |
| implementation | Property | Implemented | yes | IXMLDOMImplementation: hasFeature is True for "XML", "DOM", "MS-DOM" version "1.0", as MSXML. |
| namespaces | Property | Implemented | yes | The namespace URIs that the document declares (length, namespaceURI(i)); TypeName IXMLDOMSchemaCollection (MSXML 3) / IXMLDOMSchemaCollection2 (MSXML 6). |
| ondataavailable | Event | Implemented | yes | Called at readyState 3 of an asynchronous load (not for loadXML, a synchronous load or a source that failed), as MSXML |
| onreadystatechange | Event | Implemented | yes | doc.onreadystatechange = GetRef(..): called with readyState 1, 2, 3, 4 during load / loadXML, as MSXML. |
| ontransformnode | Event | Partial | yes | Accepted; not called (the transformation is the XSLT of .NET). |
| parseError | Property | Implemented | yes | See IXMLDOMParseError |
| preserveWhiteSpace | Property | Implemented | yes | Applied at load / loadXML |
| readyState | Property | Implemented | yes | 4 (loads are synchronous); 1 - 3 while load / loadXML run (for onreadystatechange). |
| resolveExternals | Property | Implemented | yes | MSXML 3 default True, MSXML 6 False: an external DTD is read for the validation (one that cannot be read: 0x80004005 "Error processing resource"); MSXML 6 also through getProperty / setProperty("ResolveExternals") |
| schemas | Property | Implemented | yes | Null until the script sets one; an Msxml2.XMLSchemaCache.6.0 (IXMLDOMSchemaCollection2: add of a file / DOMDocument, length, namespaceURI, addCollection, validate, validateOnLoad; get / remove E_NOTIMPL as MSXML 6) validates loadXML / load / validate with its XSD schemas |
| url | Property | Implemented | yes | The URL of the last load (a path as "file:///C:/.."); "" after loadXML. |
| validateOnParse | Property | Implemented | yes | True by default: a document with a DTD (or, MSXML 6, with schemas) is validated while it is loaded - the first error with the errorCode and reason of MSXML 3 / MSXML 6 (C00CE00D, C00CE011 - C00CE020, C00CE201, ..), the document is then empty |
| abort | Method | Implemented | yes | Nothing is loading (loads are synchronous). |
| createAttribute | Method | Implemented | yes | |
| createCDATASection | Method | Implemented | yes | Appending a CDATA with "]]>" raises E_INVALIDARG as MSXML 3 |
| createComment | Method | Implemented | yes | IXMLDOMComment (data, length, substringData, appendData, insertData, deleteData, replaceData). |
| createDocumentFragment | Method | Implemented | yes | Appending a fragment appends its children. |
| createElement | Method | Implemented | yes | |
| createEntityReference | Method | Implemented | yes | |
| createNode | Method | Implemented | yes | The type as a number or its name ("element"); an element with a namespace declares it in xml, as MSXML; another type is error 5. |
| createProcessingInstruction | Method | Implemented | yes | Target "xml" becomes an XML declaration |
| createTextNode | Method | Implemented | yes | |
| getElementsByTagName | Method | Implemented | yes | IXMLDOMSelection in document order; "*" all elements. |
| getProperty | Method | Partial | yes | SelectionLanguage, SelectionNamespaces, ProhibitDTD (MSXML 6 True), MSXML 6 ValidateOnParse / ResolveExternals; other known names return the stored value |
| importNode | Method | Implemented | yes | MSXML 6; MSXML 3 returns Nothing (as Windows). |
| load | Method | Implemented | yes | File path / URL, Byte(), Stream or DOMDocument; readyState 1, 2, 3, 4 (3 not for a source that cannot be read); a missing file 0x800C0006 (MSXML 3 asynchronously 0x800C0005), a missing folder 0x80070003, as MSXML |
| loadXML | Method | Implemented | yes | |
| nodeFromID | Method | Implemented | yes | The IDs that the internal DTD subset declares (&lt;!ATTLIST e a ID ..&gt;); MSXML 3 only with validateOnParse True (as Windows). |
| save | Method | Implemented | yes | A file path, another DOMDocument (which loads the copy) or a Stream (ADODB.Stream); encoding from the XML declaration (ASP Response: not applicable) |
| setProperty | Method | Partial | yes | SelectionLanguage, SelectionNamespaces and ProhibitDTD take effect (MSXML 6 also ValidateOnParse, ResolveExternals); NewParser, ServerHTTPRequest etc. are only stored; unknown names raise "Property name is invalid." |
| validate | Method | Implemented | yes | Against the DTD / the schemas: the first error (errorCode, reason; no position), 0 if valid; without one 0xC00CE224 with the text of MSXML 3 / MSXML 6 (TypeName IXMLDOMParseError / IXMLDOMParseError2) |
| validateNode | Method | Partial | yes | MSXML 6 only (MSXML 3: 438, as Windows); validates the document of the node (not only the node) |

## IXMLDOMNode object

Implemented by the element, attribute, text, CDATA, processing instruction and generic node wrappers. The DOMDocument itself exposes only firstChild, xml, appendChild, insertBefore, selectNodes and selectSingleNode of these.

| Member | Kind | Status | Parity test | Notes |
|---|---|---|---|---|
| attributes | Property | Implemented | yes | IXMLDOMNamedNodeMap of an element; Nothing for other nodes and the document. Fixed: on .NET Framework it was "Subscript out of range" (also dataType, nodeTypedValue - members that the element overrides; #388, CliParityTests.MsxmlOverriddenMembersAsCscript). |
| baseName | Property | Implemented | yes | The local name of an element, attribute, processing instruction, entity reference; "" for other nodes. |
| childNodes | Property | Implemented | yes | Also on the DOMDocument. |
| dataType | Property | Implemented | yes | Element: the dt:dt attribute (read / write); Null for other nodes. |
| definition | Property | Implemented | yes | Nothing (as Windows for nodes without a schema definition). |
| firstChild | Property | Implemented | yes | Nothing if there is no child |
| lastChild | Property | Implemented | yes | |
| namespaceURI | Property | Implemented | yes | |
| nextSibling | Property | Implemented | yes | |
| nodeName | Property | Implemented | yes | Also "#document", "#comment", "#text", "#cdata-section", "#document-fragment". |
| nodeType | Property | Implemented | yes | The XML declaration is 7, white space 3, as MSXML. |
| nodeTypedValue | Property | Implemented | yes | bin.hex / bin.base64 elements give Byte(); other nodes their value. |
| nodeTypeString | Property | Implemented | yes | |
| nodeValue | Property | Implemented | yes | Read and write; Null for elements and the document - setting it there is 0x80004005 (MSXML 3) / 0x80070057 (MSXML 6), as Windows. |
| ownerDocument | Property | Implemented | yes | The DOMDocument object; Nothing for the document. |
| parentNode | Property | Implemented | yes | The DOMDocument for the root element; Nothing for attributes and the document. |
| parsed | Property | Implemented | yes | True. |
| prefix | Property | Implemented | yes | |
| previousSibling | Property | Implemented | yes | |
| specified | Property | Implemented | yes | |
| text | Property | Implemented | yes | Read / write on nodes; on the DOMDocument read only (setting it is the error of MSXML). |
| xml | Property | Implemented | yes | MSXML serialization (CRLF after top-level nodes, escaping as MSXML) |
| appendChild | Method | Implemented | yes | |
| cloneNode | Method | Implemented | yes | Deep or not; a copy declares the namespace of its element in xml, as MSXML. |
| hasChildNodes | Method | Implemented | yes | |
| insertBefore | Method | Implemented | yes | |
| removeChild | Method | Implemented | yes | A node that is not a child is 0x80070057 (the texts of MSXML 3 / 6). |
| replaceChild | Method | Implemented | yes | |
| selectNodes | Method | Implemented | yes | XSLPattern (MSXML 3 default) and XPath with SelectionNamespaces |
| selectSingleNode | Method | Implemented | yes | Nothing if no node matches |
| transformNode | Method | Implemented | yes | XSLT 1.0 with .NET XslCompiledTransform; a DOMDocument or a node as the stylesheet. |
| transformNodeToObject | Method | Implemented | yes | Into a DOMDocument (loaded from the result; a result that is not XML leaves it empty, as Windows). |

## IXMLDOMElement object

| Member | Kind | Status | Parity test | Notes |
|---|---|---|---|---|
| tagName | Property | Implemented | yes | |
| getAttribute | Method | Implemented | yes | Null if the attribute is missing |
| getAttributeNode | Method | Implemented | yes | Nothing if there is none. |
| getElementsByTagName | Method | Implemented | yes | The descendant elements. |
| normalize | Method | Implemented | yes | |
| removeAttribute | Method | Implemented | yes | No error for a missing attribute. |
| removeAttributeNode | Method | Implemented | yes | |
| setAttribute | Method | Implemented | yes | |
| setAttributeNode | Method | Implemented | yes | Returns the attribute it replaced (Nothing if none). |

## IXMLDOMNodeList object

| Member | Kind | Status | Parity test | Notes |
|---|---|---|---|---|
| length | Property | Implemented | yes | |
| item | Method | Implemented | yes | Default member; Nothing for an index out of range |
| nextNode | Method | Implemented | yes | Nothing after the last node. |
| reset | Method | Implemented | yes | |
| _newEnum | Method | Implemented | no | For Each |

## IXMLDOMNamedNodeMap object

| Member | Kind | Status | Parity test | Notes |
|---|---|---|---|---|
| length | Property | Implemented | yes | |
| item | Method | Implemented | yes | Default member; Nothing out of range |
| getNamedItem | Method | Implemented | yes | |
| getQualifiedItem | Method | Implemented | yes | Nothing if there is none. |
| nextNode | Method | Implemented | yes | |
| removeNamedItem | Method | Implemented | yes | |
| removeQualifiedItem | Method | Implemented | yes | |
| reset | Method | Implemented | yes | |
| setNamedItem | Method | Implemented | yes | |
| _newEnum | Method | Implemented | yes | For Each over the attributes |

## IXMLDOMAttribute object

| Member | Kind | Status | Parity test | Notes |
|---|---|---|---|---|
| name | Property | Implemented | no | |
| value | Property | Implemented | yes | |

## IXMLDOMParseError object

| Member | Kind | Status | Parity test | Notes |
|---|---|---|---|---|
| errorCode | Property | Partial | yes | MSXML codes for common errors; others 0x80004005 |
| filepos | Property | Implemented | yes | |
| line | Property | Implemented | yes | |
| linepos | Property | Implemented | yes | |
| reason | Property | Partial | yes | MSXML text for common errors (unclosed tags, no/several roots, end tag mismatch, duplicate attribute, undefined entity, unquoted value, file not found); others the .NET message |
| srcText | Property | Implemented | yes | |
| url | Property | Implemented | yes | |

## Known differences

- Loading completes before load returns, also with async True - as MSXML in cscript, which has no message loop (in a browser MSXML would load in the background).
- The validation (DTD, XSD) is the one of .NET with the errorCode and reason of MSXML; the line and position of a validation error are those of .NET (MSXML reports the end of the tag; most are the same). MSXML 3 knows only XDR schemas: its XMLSchemaCache cannot add an XSD, as Windows. XSLT is the XslCompiledTransform of .NET (ontransformnode is not called).
- Assigning Nothing to an event property with Let (`doc.onreadystatechange = Nothing`) is error 91 (Windows takes it); assign a GetRef.
- TypeName of selectNodes is IXMLDOMSelection, but only the IXMLDOMNodeList members are there.
