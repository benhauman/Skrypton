# Msxml2.ServerXMLHTTP.6.0 - coverage

**Microsoft documentation:** [IServerXMLHTTPRequest-ServerXMLHTTP Members](https://learn.microsoft.com/en-us/previous-versions/windows/desktop/ms754586(v=vs.85)), [IServerXMLHTTPRequest-ServerXMLHTTP](https://learn.microsoft.com/en-us/previous-versions/windows/desktop/ms762278(v=vs.85))
**Implementation:** `src/Skrypton/RuntimeSupport/Components/ServerXMLHTTP60/ScriptonServerXMLHTTP60.cs` (transport: `IHostHttpClientHostService`, default `DefaultHostHttpClientHostService` with HttpClient)
**Parity tests:** `ComParity_WScriptShellScriptletWmiAdodbTypeNames.vbs` (TypeName and readyState only; expected output captured with cscript and the real COM component)

ProgIDs mapped to this class: `Msxml2.ServerXMLHTTP.6.0`, `Msxml2.ServerXMLHTTP`, `Msxml2.ServerXMLHTTP.3.0`, `Msxml2.XMLHTTP`, `Msxml2.XMLHTTP.3.0`, `Msxml2.XMLHTTP.6.0`, `Microsoft.XMLHTTP`. TypeName is `IServerXMLHTTPRequest2` for all of them.

## Summary

| Members (MSDN) | Implemented | Partial | Not implemented | Not applicable | Coverage |
|---|---|---|---|---|---|
| 20 | 9 | 7 | 4 | 0 | 62.5% |

Coverage = (implemented + partial / 2) / (members - not applicable). Basis: all members of IServerXMLHTTPRequest (including the inherited IXMLHTTPRequest members) as listed on the members page.

## ServerXMLHTTP object

| Member | Kind | Status | Parity test | Notes |
|---|---|---|---|---|
| onreadystatechange | Property | Not implemented | no | No event handler support |
| readyState | Property | Partial | yes | Only 0 (unsent), 1 (opened), 4 (completed) |
| responseBody | Property | Implemented | no | Byte() |
| responseStream | Property | Not implemented | no | |
| responseText | Property | Implemented | no | Decoded with the Content-Type charset, UTF-8 otherwise |
| responseXML | Property | Implemented | no | MSXML 6 style DOMDocument (XPath); empty document if not XML |
| status | Property | Implemented | no | |
| statusText | Property | Implemented | no | |
| abort | Method | Partial | no | Nothing is in flight (synchronous); resets to readyState 0 |
| getAllResponseHeaders | Method | Implemented | no | |
| getOption | Method | Partial | no | Returns stored values |
| getResponseHeader | Method | Implemented | no | Repeated headers joined with ", " |
| open | Method | Partial | no | async = True is accepted, but send completes synchronously; user/password passed to the host |
| send | Method | Implemented | no | Body: String (UTF-8), Byte(), DOMDocument |
| setOption | Method | Partial | no | Options stored; SSL certificate handling is up to the host service |
| setProxy | Method | Not implemented | no | |
| setProxyCredentials | Method | Not implemented | no | |
| setRequestHeader | Method | Implemented | no | Only between open and send |
| setTimeouts | Method | Partial | no | The largest of the four values is used as one overall timeout |
| waitForResponse | Method | Partial | no | Always True (requests are synchronous) |

## Known differences

- All requests are synchronous; async mode and onreadystatechange are not supported.
- Errors (no open, header after send, response before send) raise .NET exceptions with Skrypton messages, not the MSXML HRESULTs.
- No proxy configuration from the script.
