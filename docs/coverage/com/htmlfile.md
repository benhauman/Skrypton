# htmlfile - coverage

**Microsoft documentation:** [IHTMLDocument2 interface](https://learn.microsoft.com/en-us/previous-versions/windows/internet-explorer/ie-developer/platform-apis/aa752574(v=vs.85)), [IHTMLWindow2 interface](https://learn.microsoft.com/en-us/previous-versions/windows/internet-explorer/ie-developer/platform-apis/aa741505(v=vs.85))
**Implementation:** `src/Skrypton/RuntimeSupport/Components/HtmlFile/ScriptonHtmlFile.cs` (clipboard through `IHostClipboardHostService`, Windows host: `src/Skrypton.Windows/WindowsHostClipboardHostService.cs`)
**Parity tests:** `ComParity_InternetExplorerHtmlFile.vbs` (expected output captured with cscript and the real COM component)

ProgID: `htmlfile`. TypeName is `HTMLDocument`; the document is an MSHTML document without a page. Scripts create it for `parentWindow.clipboardData`.

## Summary

| Members (MSDN) | Implemented | Partial | Not implemented | Not applicable | Coverage |
|---|---|---|---|---|---|
| 120 | 6 | 0 | 114 | 0 | 5.0% |

Coverage = (implemented + partial / 2) / (members - not applicable). Basis: the MSHTML object model is very large; the basis is the members that the documentation lists for IHTMLDocument2 (76) and IHTMLWindow2 (38), plus window.clipboardData (IHTMLWindow3, 1) and the IHTMLDataTransfer object (5) because scripts use them. Members of IHTMLDocument3..8, IHTMLWindow3..8 and the element objects (body, all, forms ...) are not counted.

## Document object (IHTMLDocument2)

| Member | Kind | Status | Parity test | Notes |
|---|---|---|---|---|
| toString | Method | Implemented | yes | Default member: "[object]" |
| parentWindow | Property | Implemented | yes | Window object with clipboardData only |
| execCommand | Method | Not implemented | no | |
| execCommandShowHelp | Method | Not implemented | no | |
| queryCommandEnabled | Method | Not implemented | no | |
| queryCommandIndeterm | Method | Not implemented | no | |
| queryCommandState | Method | Not implemented | no | |
| queryCommandSupported | Method | Not implemented | no | |
| queryCommandValue | Method | Not implemented | no | |
| queryCommandText | Method | Not implemented | no | |
| clear | Method | Not implemented | no | |
| close | Method | Not implemented | no | |
| createElement | Method | Not implemented | no | |
| createStyleSheet | Method | Not implemented | no | |
| elementFromPoint | Method | Not implemented | no | |
| open | Method | Not implemented | no | |
| write | Method | Not implemented | no | No HTML document content |
| writeln | Method | Not implemented | no | |
| mimeType | Property | Not implemented | no | |
| protocol | Property | Not implemented | no | |
| activeElement | Property | Not implemented | no | |
| alinkColor | Property | Not implemented | no | |
| all | Property | Not implemented | no | |
| anchors | Property | Not implemented | no | |
| applets | Property | Not implemented | no | |
| bgColor | Property | Not implemented | no | |
| body | Property | Not implemented | no | No element tree |
| charset | Property | Not implemented | no | |
| cookie | Property | Not implemented | no | |
| defaultCharset | Property | Not implemented | no | |
| designMode | Property | Not implemented | no | |
| domain | Property | Not implemented | no | |
| embeds | Property | Not implemented | no | |
| expando | Property | Not implemented | no | |
| fgColor | Property | Not implemented | no | |
| fileCreatedDate | Property | Not implemented | no | |
| fileModifiedDate | Property | Not implemented | no | |
| fileSize | Property | Not implemented | no | |
| fileUpdatedDate | Property | Not implemented | no | |
| forms | Property | Not implemented | no | |
| frames | Property | Not implemented | no | |
| images | Property | Not implemented | no | |
| lastModified | Property | Not implemented | no | |
| linkColor | Property | Not implemented | no | |
| links | Property | Not implemented | no | |
| location | Property | Not implemented | no | |
| nameProp | Property | Not implemented | no | |
| plugins | Property | Not implemented | no | |
| readyState | Property | Not implemented | no | |
| referrer | Property | Not implemented | no | |
| scripts | Property | Not implemented | no | |
| security | Property | Not implemented | no | |
| selection | Property | Not implemented | no | |
| styleSheets | Property | Not implemented | no | |
| title | Property | Not implemented | no | |
| URL | Property | Not implemented | no | |
| vlinkColor | Property | Not implemented | no | |
| onreadystatechange | Event | Not implemented | no | |
| onafterupdate | Event | Not implemented | no | |
| onbeforeupdate | Event | Not implemented | no | |
| onclick | Event | Not implemented | no | |
| ondblclick | Event | Not implemented | no | |
| ondragstart | Event | Not implemented | no | |
| onerrorupdate | Event | Not implemented | no | |
| onhelp | Event | Not implemented | no | |
| onkeydown | Event | Not implemented | no | |
| onkeypress | Event | Not implemented | no | |
| onkeyup | Event | Not implemented | no | |
| onmousedown | Event | Not implemented | no | |
| onmousemove | Event | Not implemented | no | |
| onmouseout | Event | Not implemented | no | |
| onmouseover | Event | Not implemented | no | |
| onmouseup | Event | Not implemented | no | |
| onrowenter | Event | Not implemented | no | |
| onrowexit | Event | Not implemented | no | |
| onselectstart | Event | Not implemented | no | |

## Window object (IHTMLWindow2, parentWindow)

| Member | Kind | Status | Parity test | Notes |
|---|---|---|---|---|
| clipboardData | Property | Implemented | yes | IHTMLWindow3 member; IHTMLDataTransfer object |
| alert | Method | Not implemented | no | |
| blur | Method | Not implemented | no | |
| clearInterval | Method | Not implemented | no | |
| clearTimeout | Method | Not implemented | no | |
| close | Method | Not implemented | no | |
| confirm | Method | Not implemented | no | |
| execScript | Method | Not implemented | no | |
| focus | Method | Not implemented | no | |
| item | Method | Not implemented | no | |
| moveBy | Method | Not implemented | no | |
| moveTo | Method | Not implemented | no | |
| navigate | Method | Not implemented | no | |
| open | Method | Not implemented | no | |
| prompt | Method | Not implemented | no | |
| resizeBy | Method | Not implemented | no | |
| resizeTo | Method | Not implemented | no | |
| scroll | Method | Not implemented | no | |
| scrollBy | Method | Not implemented | no | |
| scrollTo | Method | Not implemented | no | |
| setInterval | Method | Not implemented | no | |
| setTimeout | Method | Not implemented | no | |
| showHelp | Method | Not implemented | no | |
| showModalDialog | Method | Not implemented | no | |
| closed | Property | Not implemented | no | |
| defaultStatus | Property | Not implemented | no | |
| length | Property | Not implemented | no | |
| name | Property | Not implemented | no | |
| offscreenBuffering | Property | Not implemented | no | |
| opener | Property | Not implemented | no | |
| parent | Property | Not implemented | no | |
| self | Property | Not implemented | no | |
| status | Property | Not implemented | no | |
| top | Property | Not implemented | no | |
| onblur | Event | Not implemented | no | |
| onfocus | Event | Not implemented | no | |
| onload | Event | Not implemented | no | |
| onresize | Event | Not implemented | no | |
| onscroll | Event | Not implemented | no | |

## IHTMLDataTransfer object (window.clipboardData)

| Member | Kind | Status | Parity test | Notes |
|---|---|---|---|---|
| clearData | Method | Implemented | yes | All formats if none given |
| getData | Method | Implemented | yes | "" if there is no text |
| setData | Method | Implemented | yes | Formats "Text" and "URL" (as MSHTML) |
| dropEffect | Property | Not implemented | no | Drag and drop only |
| effectAllowed | Property | Not implemented | no | Drag and drop only |

## Known differences

- The clipboard members need a host that registers IHostClipboardHostService (the Windows host does); without one they raise an error.
- The real htmlfile created by cscript accepts setData without changing the user's clipboard; Skrypton writes to the host clipboard.
- No HTML parsing, no document.write / body / all; only the clipboard path is supported.
