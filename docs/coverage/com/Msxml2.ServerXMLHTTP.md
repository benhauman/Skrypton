# Msxml2.ServerXMLHTTP.6.0 - coverage

**Microsoft documentation:** [IServerXMLHTTPRequest-ServerXMLHTTP Members](https://learn.microsoft.com/en-us/previous-versions/windows/desktop/ms754586(v=vs.85)), [IServerXMLHTTPRequest-ServerXMLHTTP](https://learn.microsoft.com/en-us/previous-versions/windows/desktop/ms762278(v=vs.85))
**Implementation:** `src/Skrypton/RuntimeSupport/Components/ServerXMLHTTP60/ScriptonServerXMLHTTP60.cs` (transport: `IHostHttpClientHostService`, default `DefaultHostHttpClientHostService` with HttpClient)
**Parity tests:** `tests/Skrypton.Windows.Tests/ServerXMLHTTP.vbs` (CliParityTests.ServerXMLHTTPAsWindows: run live with cscript and the command line tool against the same loopback HTTP server, `TestHttpServer`, Windows only); `ScriptonServerXMLHTTP60Tests` (every platform); `ComParity_WScriptShellScriptletWmiAdodbTypeNames.vbs` (TypeName and readyState)

ProgIDs mapped to this class: `Msxml2.ServerXMLHTTP.6.0`, `Msxml2.ServerXMLHTTP`, `Msxml2.ServerXMLHTTP.3.0`, `Msxml2.XMLHTTP`, `Msxml2.XMLHTTP.3.0`, `Msxml2.XMLHTTP.6.0`, `Microsoft.XMLHTTP`. TypeName is `IServerXMLHTTPRequest2` for all of them.

## Summary

| Members (MSDN) | Implemented | Partial | Not implemented | Not applicable | Coverage |
|---|---|---|---|---|---|
| 20 | 20 | 0 | 0 | 0 | 100% |

Coverage = (implemented + partial / 2) / (members - not applicable). Basis: all members of IServerXMLHTTPRequest (including the inherited IXMLHTTPRequest members) as listed on the members page.

## ServerXMLHTTP object

| Member | Kind | Status | Parity test | Notes |
|---|---|---|---|---|
| onreadystatechange | Property | Implemented | yes | `h.onreadystatechange = GetRef("Handler")` (Let, as with Windows - Set is 438 there): the procedure is called with each change of readyState - 1 at open, 2, 3, 4 when the response is there (on the thread of the script: for an asynchronous request in waitForResponse or a response member that finds it complete). |
| readyState | Property | Implemented | yes | 0 before open and after abort, 1 opened (also while an asynchronous request runs or after it failed), 2, 3 and 4 when the response is there. |
| responseBody | Property | Implemented | yes | Byte(); before send 0xC00C023F. |
| responseStream | Property | Implemented | yes | An object with the TypeName "Unknown" (an IStream in Windows); before send 0xC00C023F. |
| responseText | Property | Implemented | yes | Decoded with the charset of Content-Type, UTF-8 without one; before send 0xC00C023F, while an asynchronous request runs 0x8000000A. |
| responseXML | Property | Implemented | yes | DOMDocument60 (XPath); an empty document if the body is not XML or before send; before open 0xC00C023E. |
| status | Property | Implemented | yes | A Long; before open 0xC00C023E, before send 0x80072F45, while an asynchronous request runs (or after it failed) 0x8000000A. |
| statusText | Property | Implemented | yes | As status. |
| abort | Method | Implemented | yes | Forgets the request (an asynchronous one is left to complete in the background) and the response: readyState 0. |
| getAllResponseHeaders | Method | Implemented | yes | Sorted by name, each line with CR LF, and an empty line, as Windows. |
| getOption | Method | Implemented | yes | -1 SXH_OPTION_URL (the URL after redirects), 0 URL_CODEPAGE 65001, 1 ESCAPE_PERCENT_IN_URL False, 2 IGNORE_SERVER_SSL_CERT_ERROR_FLAGS 13056, 3 SELECT_CLIENT_SSL_CERT ""; another option 0x80070057. |
| getResponseHeader | Method | Implemented | yes | Repeated headers joined with ", "; a missing header is "" (no error, as MSXML). |
| open | Method | Implemented | yes | Async True: send returns at once, waitForResponse waits. User and password go to the transport. An empty method or URL is 0x80070057, a URL that is not http / https 0x80072EE6. |
| send | Method | Implemented | yes | Body: String (UTF-8), Byte(), DOMDocument. Accept "*/*", WinHTTP's User-Agent, then the headers of the script (no Content-Type for a text body, as Windows). Before open 0xC00C023E, twice 0xC00C0240; the server cannot be reached 0x80072EFD, its name not resolved 0x80072EE7, the time is over 0x80072EE2. |
| setOption | Method | Implemented | yes | 0 - 3 (another option 0x80070057); 2 not 0 accepts server certificates with errors, 3 is the client certificate - both go to the transport. |
| setProxy | Method | Implemented | yes | 0 the proxy of the system, 1 none, 2 the proxy server with the bypass list; the loopback is never sent through the proxy; another setting 0x80070057. |
| setProxyCredentials | Method | Implemented | yes | The credentials for the proxy; before open 0x80072F44. |
| setRequestHeader | Method | Implemented | yes | Before open 0xC00C023E, after send 0xC00C0240. |
| setTimeouts | Method | Implemented | yes | Less than -1 is 0x80070057; the request takes at most connect + send + receive (0 / -1 infinite) - not each phase on its own. The timeout itself is compared in the live test of WinHttpRequest (cscript's ServerXMLHTTP did not time out on the CI agent). |
| waitForResponse | Method | Implemented | yes | Timeout in seconds; False if an asynchronous request has not completed in time; its error (eg. 0x80072EFD) is raised here; True for a completed request; before open 0xC00C023E, before send 0x80072F45. |

## Known differences

- The errors have the source "msxml6.dll" and the message of Windows (also for the ProgIDs of MSXML 3 and Microsoft.XMLHTTP, which share this built-in).
- Requests do not send Accept-Language (MSXML sends the languages of the user, eg. "en-DE").
- `Set h.onreadystatechange = GetRef(..)` works (Windows: 438); the procedure is called on the thread of the script, not while the response arrives.
- The timeout covers the whole request, not each phase on its own.
