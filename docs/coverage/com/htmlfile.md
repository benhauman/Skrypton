# htmlfile - coverage

**Microsoft documentation:** [IHTMLDocument2 interface](https://learn.microsoft.com/en-us/previous-versions/windows/internet-explorer/ie-developer/platform-apis/aa752574(v=vs.85)), [IHTMLWindow2 interface](https://learn.microsoft.com/en-us/previous-versions/windows/internet-explorer/ie-developer/platform-apis/aa741505(v=vs.85))
**Implementation:** `src/Skrypton/RuntimeSupport/Components/HtmlFile/ScriptonHtmlFile.cs` (clipboard through `IHostClipboardHostService`, Windows host: `src/Skrypton.Windows/WindowsHostClipboardHostService.cs`)
**Parity tests:** `ComParity_InternetExplorerHtmlFile.vbs`, `ComParity_HtmlFileDocument.vbs` (expected output captured with cscript and the real COM component)

ProgID: `htmlfile`. TypeName is `HTMLDocument`; the document is an MSHTML document without a page. Scripts create it for `parentWindow.clipboardData`.

## Summary

| Members (MSDN) | Implemented | Partial | Not implemented | Not applicable | Coverage |
|---|---|---|---|---|---|
| 120 | 103 | 17 | 0 | 0 | 92.9% |

Coverage = (implemented + partial / 2) / (members - not applicable). Basis: the MSHTML object model is very large; the basis is the members that the documentation lists for IHTMLDocument2 (76) and IHTMLWindow2 (38), plus window.clipboardData (IHTMLWindow3, 1) and the IHTMLDataTransfer object (5) because scripts use them. Members of IHTMLDocument3..8, IHTMLWindow3..8 and the element objects (body, all, forms ...) are not counted.

## Document object (IHTMLDocument2)

| Member | Kind | Status | Parity test | Notes |
|---|---|---|---|---|
| toString | Method | Implemented | yes | Default member: "[object]" |
| parentWindow | Property | Implemented | yes | Window object with clipboardData only |
| execCommand | Method | Partial | no | False: a document without a page executes no command |
| execCommandShowHelp | Method | Implemented | yes |  |
| queryCommandEnabled | Method | Implemented | yes | False; an unknown command is 0x80040100 |
| queryCommandIndeterm | Method | Implemented | yes | As queryCommandEnabled |
| queryCommandState | Method | Implemented | yes | As queryCommandEnabled |
| queryCommandSupported | Method | Implemented | yes | True for the commands of MSHTML (Bold, Copy, ..), False for others |
| queryCommandValue | Method | Implemented | yes | As queryCommandEnabled |
| queryCommandText | Method | Implemented | yes | ""; an unknown command is 0x80040100 |
| clear | Method | Implemented | yes |  |
| close | Method | Implemented | yes | Nothing to close (no stream was opened) |
| createElement | Method | Partial | yes | An element of the tag with the TypeName of MSHTML (HTMLDivElement, HTMLParaElement, HTMLPhraseElement, HTMLTable, HTMLGenericElement ..): tagName, id, className, innerText, innerHTML (escaped text; setting it is ignored, as MSHTML without a page), outerHTML; no other element members |
| createStyleSheet | Method | Implemented | yes | 0x80004005 |
| elementFromPoint | Method | Implemented | yes |  |
| open | Method | Implemented | yes | 0x80040100 "This command is not supported." (as write) |
| write | Method | Implemented | yes | 0x80040100 "This command is not supported." (an htmlfile of a script has no markup services, as MSHTML) |
| writeln | Method | Implemented | yes | As write |
| mimeType | Property | Implemented | yes |  |
| protocol | Property | Implemented | yes |  |
| activeElement | Property | Implemented | yes |  |
| alinkColor | Property | Partial | yes | "#rrggbb"; a number, "#rgb" (#0a0b0c) and the basic color names are converted; other names keep the color (MSHTML guesses one) |
| all | Property | Implemented | yes | An empty DispHTMLElementCollection (length 0, item: Nothing, tags) |
| anchors | Property | Implemented | yes |  |
| applets | Property | Implemented | yes |  |
| bgColor | Property | Partial | yes | "#rrggbb"; a number, "#rgb" (#0a0b0c) and the basic color names are converted; other names keep the color (MSHTML guesses one) |
| body | Property | Implemented | yes |  |
| charset | Property | Implemented | yes |  |
| cookie | Property | Implemented | yes | ""; a value set is not kept |
| defaultCharset | Property | Implemented | yes |  |
| designMode | Property | Implemented | yes | Inherit / On / Off; another value 0x80070057 |
| domain | Property | Implemented | yes | 0x80004005 "Unspecified error." |
| embeds | Property | Implemented | yes |  |
| expando | Property | Implemented | yes |  |
| fgColor | Property | Partial | yes | "#rrggbb"; a number, "#rgb" (#0a0b0c) and the basic color names are converted; other names keep the color (MSHTML guesses one) |
| fileCreatedDate | Property | Implemented | yes | As domain |
| fileModifiedDate | Property | Implemented | yes | As domain |
| fileSize | Property | Implemented | yes | As domain |
| fileUpdatedDate | Property | Implemented | yes |  |
| forms | Property | Implemented | yes |  |
| frames | Property | Implemented | yes |  |
| images | Property | Implemented | yes |  |
| lastModified | Property | Implemented | no | The time the document was created (MM/dd/yyyy HH:mm:ss); not in the parity test |
| linkColor | Property | Partial | yes | "#rrggbb"; a number, "#rgb" (#0a0b0c) and the basic color names are converted; other names keep the color (MSHTML guesses one) |
| links | Property | Implemented | yes |  |
| location | Property | Implemented | yes | DispHTMLLocation of about:blank |
| nameProp | Property | Implemented | yes |  |
| plugins | Property | Implemented | yes |  |
| readyState | Property | Implemented | yes |  |
| referrer | Property | Implemented | yes |  |
| scripts | Property | Implemented | yes |  |
| security | Property | Implemented | yes |  |
| selection | Property | Implemented | yes | IHTMLSelectionObject, type "None" |
| styleSheets | Property | Implemented | yes |  |
| title | Property | Implemented | yes | ""; setting it is 0x80004005 |
| URL | Property | Implemented | yes |  |
| vlinkColor | Property | Partial | yes | "#rrggbb"; a number, "#rgb" (#0a0b0c) and the basic color names are converted; other names keep the color (MSHTML guesses one) |
| onreadystatechange | Event | Implemented | yes |  |
| onafterupdate | Event | Implemented | yes |  |
| onbeforeupdate | Event | Implemented | yes |  |
| onclick | Event | Implemented | yes |  |
| ondblclick | Event | Implemented | yes |  |
| ondragstart | Event | Implemented | yes |  |
| onerrorupdate | Event | Implemented | yes |  |
| onhelp | Event | Implemented | yes |  |
| onkeydown | Event | Implemented | yes |  |
| onkeypress | Event | Implemented | yes |  |
| onkeyup | Event | Implemented | yes |  |
| onmousedown | Event | Implemented | yes |  |
| onmousemove | Event | Implemented | yes |  |
| onmouseout | Event | Implemented | yes |  |
| onmouseover | Event | Implemented | yes |  |
| onmouseup | Event | Implemented | yes |  |
| onrowenter | Event | Implemented | yes |  |
| onrowexit | Event | Implemented | yes |  |
| onselectstart | Event | Implemented | yes |  |

## Window object (IHTMLWindow2, parentWindow)

| Member | Kind | Status | Parity test | Notes |
|---|---|---|---|---|
| clipboardData | Property | Implemented | yes | IHTMLWindow3 member; IHTMLDataTransfer object |
| alert | Method | Partial | no | The message box of the host (IHostMessageBoxHostService) |
| blur | Method | Implemented | yes |  |
| clearInterval | Method | Implemented | yes |  |
| clearTimeout | Method | Implemented | yes |  |
| close | Method | Partial | no | Nothing to close: closed is True already (Internet Explorer asks the user) |
| confirm | Method | Partial | no | The message box of the host with OK / Cancel: True for OK |
| execScript | Method | Partial | no | 0x80004004 Operation aborted (MSHTML: 0x80004004 or 0x80070005 Access is denied); no script runs |
| focus | Method | Implemented | yes |  |
| item | Method | Implemented | yes | 0x80020003 Member not found (no frames) |
| moveBy | Method | Implemented | yes |  |
| moveTo | Method | Implemented | yes |  |
| navigate | Method | Implemented | yes | 0x80040100 |
| open | Method | Partial | no | No window: Nothing |
| prompt | Method | Partial | no | The input box of the host (IHostInputBoxHostService) |
| resizeBy | Method | Implemented | yes |  |
| resizeTo | Method | Implemented | yes |  |
| scroll | Method | Implemented | yes |  |
| scrollBy | Method | Implemented | yes |  |
| scrollTo | Method | Implemented | yes |  |
| setInterval | Method | Partial | no | As setTimeout |
| setTimeout | Method | Partial | no | Returns the id of the timer (1, 2, ..); the code does not run (no page) |
| showHelp | Method | Implemented | yes |  |
| showModalDialog | Method | Partial | no | No dialog: Empty |
| closed | Property | Implemented | yes |  |
| defaultStatus | Property | Implemented | yes | As status |
| length | Property | Implemented | yes |  |
| name | Property | Implemented | yes |  |
| offscreenBuffering | Property | Partial | yes | "auto", stored (MSHTML converts some values) |
| opener | Property | Implemented | yes |  |
| parent | Property | Implemented | yes |  |
| self | Property | Implemented | yes |  |
| status | Property | Implemented | yes | ""; a value set is not kept (no status bar) |
| top | Property | Implemented | yes |  |
| onblur | Event | Implemented | yes |  |
| onfocus | Event | Implemented | yes |  |
| onload | Event | Implemented | yes |  |
| onresize | Event | Implemented | yes |  |
| onscroll | Event | Implemented | yes |  |

## IHTMLDataTransfer object (window.clipboardData)

| Member | Kind | Status | Parity test | Notes |
|---|---|---|---|---|
| clearData | Method | Implemented | yes | All formats if none given |
| getData | Method | Implemented | yes | "" if there is no text |
| setData | Method | Implemented | yes | Formats "Text" and "URL" (as MSHTML) |
| dropEffect | Property | Implemented | yes | ""; a value set is not kept |
| effectAllowed | Property | Implemented | yes | As dropEffect |

## Known differences

- The clipboard members need a host that registers IHostClipboardHostService (the Windows host does); without one they raise an error.
- The real htmlfile created by cscript accepts setData without changing the user's clipboard; Skrypton writes to the host clipboard.
- The document has no page, as an htmlfile created by a script: no HTML parsing (write / open are 0x80040100 "This command is not supported.", as MSHTML), body is Nothing, the collections are empty. createElement gives elements with a few members only (tagName, id, className, innerText, innerHTML, outerHTML).
- The timers of setTimeout / setInterval do not run; alert / confirm / prompt use the message box and input box of the host.
