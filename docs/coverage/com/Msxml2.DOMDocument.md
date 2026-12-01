# Msxml2.DOMDocument - coverage

**Microsoft documentation:** [IXMLDOMDocument-DOMDocument](https://learn.microsoft.com/en-us/previous-versions/windows/desktop/ms756987(v=vs.85)), [XML DOM Methods](https://learn.microsoft.com/en-us/previous-versions/windows/desktop/ms757828(v=vs.85)) (MSXML 6.0 DOM reference)
**Implementation:** `src/Skrypton/RuntimeSupport/Components/Msxml2DOMDocument` (`ScriptonMsxml2DOMDocument.cs`, `ScriptonMsxml2DOMDocument60.cs`, `ScriptonXmlParseError.cs`, `MsxmlSelection.cs`)
**Parity tests:** `ComParity_Msxml2DOMDocument.vbs`, `ComParity_Msxml2DocumentProperties.vbs`, `ComParity_Msxml2BinaryData.vbs`, `ComParity_Msxml2ParseError.vbs`, `ComParity_Msxml2SelectNothing.vbs`, `ComParity_BooleanArguments.vbs`, `ComParity_WScriptShellScriptletWmiAdodbTypeNames.vbs` (expected output captured with cscript and the real COM component)

ProgIDs:
- MSXML 3 document (`DOMDocument`, XSLPattern selection): `Msxml2.DOMDocument`, `Msxml2.DOMDocument.3.0`, `Msxml2.FreeThreadedDOMDocument`, `Msxml2.FreeThreadedDOMDocument.3.0`, `Microsoft.XMLDOM`, `Microsoft.XMLDOM.1.0`, `Microsoft.FreeThreadedXMLDOM`, `Microsoft.FreeThreadedXMLDOM.1.0`, `MSXML.DOMDocument` (ComParity_MicrosoftXMLDOM).
- MSXML 6 document (`DOMDocument60`, XPath selection, resolveExternals False): `Msxml2.DOMDocument.6.0`, `Msxml2.FreeThreadedDOMDocument.6.0`.
- `responseXML` of Msxml2.ServerXMLHTTP is the same document class.

## Summary

| Members (MSDN) | Implemented | Partial | Not implemented | Not applicable | Coverage |
|---|---|---|---|---|---|
| 100 | 33 | 17 | 50 | 0 | 41.5% |

Coverage = (implemented + partial / 2) / (members - not applicable). Basis: the members of IXMLDOMDocument / IXMLDOMDocument2 / IXMLDOMDocument3 (document-specific members), IXMLDOMNode, IXMLDOMElement, IXMLDOMNodeList, IXMLDOMNamedNodeMap, IXMLDOMAttribute and IXMLDOMParseError. The node members are counted once (IXMLDOMNode section), not again per node type. IXMLDOMText, IXMLDOMCDATASection, IXMLDOMProcessingInstruction and the extra members of IXMLDOMSelection are not counted.

## DOMDocument object (IXMLDOMDocument / IXMLDOMDocument2 / IXMLDOMDocument3)

| Member | Kind | Status | Parity test | Notes |
|---|---|---|---|---|
| async | Property | Partial | yes | Stored (default True); loading is always synchronous |
| doctype | Property | Not implemented | no | |
| documentElement | Property | Partial | yes | Read-only; assigning a new root is not supported |
| implementation | Property | Not implemented | no | |
| namespaces | Property | Not implemented | no | IXMLDOMDocument2 |
| ondataavailable | Event | Not implemented | no | |
| onreadystatechange | Event | Not implemented | no | |
| ontransformnode | Event | Not implemented | no | |
| parseError | Property | Implemented | yes | See IXMLDOMParseError |
| preserveWhiteSpace | Property | Implemented | yes | Applied at load / loadXML |
| readyState | Property | Not implemented | no | |
| resolveExternals | Property | Partial | yes | Stored (MSXML 3 default True, MSXML 6 False); no effect on parsing |
| schemas | Property | Not implemented | no | IXMLDOMDocument2 |
| url | Property | Not implemented | no | |
| validateOnParse | Property | Partial | yes | Stored (default True); no DTD/schema validation |
| abort | Method | Not implemented | no | |
| createAttribute | Method | Implemented | yes | |
| createCDATASection | Method | Implemented | yes | Appending a CDATA with "]]>" raises E_INVALIDARG as MSXML 3 |
| createComment | Method | Not implemented | no | |
| createDocumentFragment | Method | Not implemented | no | |
| createElement | Method | Implemented | yes | |
| createEntityReference | Method | Not implemented | no | |
| createNode | Method | Not implemented | no | |
| createProcessingInstruction | Method | Implemented | yes | Target "xml" becomes an XML declaration |
| createTextNode | Method | Implemented | yes | |
| getElementsByTagName | Method | Not implemented | no | |
| getProperty | Method | Partial | yes | SelectionLanguage, SelectionNamespaces; other known names return the stored value |
| importNode | Method | Not implemented | no | IXMLDOMDocument3 |
| load | Method | Partial | no | File path / URL, Byte(), Stream or DOMDocument; synchronous only |
| loadXML | Method | Implemented | yes | |
| nodeFromID | Method | Not implemented | no | |
| save | Method | Partial | yes | File path only (not to another DOMDocument, a Stream or ASP Response); encoding from the XML declaration |
| setProperty | Method | Partial | yes | SelectionLanguage and SelectionNamespaces take effect; ProhibitDTD, NewParser, ServerHTTPRequest etc. are only stored; unknown names raise "Property name is invalid." |
| validate | Method | Not implemented | no | IXMLDOMDocument2 |
| validateNode | Method | Not implemented | no | IXMLDOMDocument3 |

## IXMLDOMNode object

Implemented by the element, attribute, text, CDATA, processing instruction and generic node wrappers. The DOMDocument itself exposes only firstChild, xml, appendChild, insertBefore, selectNodes and selectSingleNode of these.

| Member | Kind | Status | Parity test | Notes |
|---|---|---|---|---|
| attributes | Property | Partial | yes | Element only (IXMLDOMNamedNodeMap); missing on other nodes |
| baseName | Property | Not implemented | no | |
| childNodes | Property | Partial | yes | Not on the DOMDocument |
| dataType | Property | Partial | yes | Element only; writes the dt:dt attribute |
| definition | Property | Not implemented | no | |
| firstChild | Property | Implemented | yes | Nothing if there is no child |
| lastChild | Property | Not implemented | no | |
| namespaceURI | Property | Not implemented | no | |
| nextSibling | Property | Not implemented | no | |
| nodeName | Property | Partial | yes | Not on the DOMDocument |
| nodeType | Property | Not implemented | no | |
| nodeTypedValue | Property | Partial | yes | Element only; bin.hex and bin.base64 give Byte(), other types give text |
| nodeTypeString | Property | Not implemented | no | |
| nodeValue | Property | Partial | yes | Read-only; Null for elements; not on the DOMDocument |
| ownerDocument | Property | Not implemented | no | |
| parentNode | Property | Not implemented | no | |
| parsed | Property | Not implemented | no | |
| prefix | Property | Not implemented | no | |
| previousSibling | Property | Not implemented | no | |
| specified | Property | Not implemented | no | |
| text | Property | Partial | yes | Read/write on nodes; not on the DOMDocument |
| xml | Property | Implemented | yes | MSXML serialization (CRLF after top-level nodes, escaping as MSXML) |
| appendChild | Method | Implemented | yes | |
| cloneNode | Method | Not implemented | no | |
| hasChildNodes | Method | Not implemented | no | |
| insertBefore | Method | Implemented | yes | |
| removeChild | Method | Not implemented | no | |
| replaceChild | Method | Not implemented | no | |
| selectNodes | Method | Implemented | yes | XSLPattern (MSXML 3 default) and XPath with SelectionNamespaces |
| selectSingleNode | Method | Implemented | yes | Nothing if no node matches |
| transformNode | Method | Not implemented | no | No XSLT |
| transformNodeToObject | Method | Not implemented | no | No XSLT |

## IXMLDOMElement object

| Member | Kind | Status | Parity test | Notes |
|---|---|---|---|---|
| tagName | Property | Implemented | yes | |
| getAttribute | Method | Implemented | yes | Null if the attribute is missing |
| getAttributeNode | Method | Not implemented | no | |
| getElementsByTagName | Method | Not implemented | no | |
| normalize | Method | Not implemented | no | |
| removeAttribute | Method | Not implemented | no | |
| removeAttributeNode | Method | Not implemented | no | |
| setAttribute | Method | Implemented | yes | |
| setAttributeNode | Method | Not implemented | no | Use attributes.setNamedItem |

## IXMLDOMNodeList object

| Member | Kind | Status | Parity test | Notes |
|---|---|---|---|---|
| length | Property | Implemented | yes | |
| item | Method | Implemented | yes | Default member; Nothing for an index out of range |
| nextNode | Method | Not implemented | no | |
| reset | Method | Not implemented | no | |
| _newEnum | Method | Implemented | no | For Each |

## IXMLDOMNamedNodeMap object

| Member | Kind | Status | Parity test | Notes |
|---|---|---|---|---|
| length | Property | Implemented | yes | |
| item | Method | Implemented | yes | Default member; Nothing out of range |
| getNamedItem | Method | Implemented | yes | |
| getQualifiedItem | Method | Not implemented | no | |
| nextNode | Method | Not implemented | no | |
| removeNamedItem | Method | Implemented | yes | |
| removeQualifiedItem | Method | Not implemented | no | |
| reset | Method | Not implemented | no | |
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

- Loading is always synchronous; async, readyState and the events have no effect.
- No DTD / XSD validation and no XSLT (validateOnParse, resolveExternals, schemas, transformNode).
- The DOMDocument object does not expose most IXMLDOMNode members (nodeName, childNodes, text ...).
- No navigation members (parentNode, nextSibling, lastChild ...) and no node removal (removeChild, removeAttribute ...).
- TypeName of selectNodes is IXMLDOMSelection, but only the IXMLDOMNodeList members are there.
