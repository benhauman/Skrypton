# WinHttp.WinHttpRequest.5.1 - coverage

**Microsoft documentation:** [WinHttpRequest object](https://learn.microsoft.com/en-us/windows/win32/winhttp/winhttprequest)
**Implementation:** `src/Skrypton/RuntimeSupport/Components/ServerXMLHTTP60/ScriptonWinHttpRequest.cs` (transport: `IHostHttpClientHostService`; without one `DefaultHostHttpClientHostService`, HttpClient)
**Parity tests:** `tests/Skrypton.Windows.Tests/WinHttpRequest.vbs` (CliParityTests.WinHttpRequestAsWindows: run live with cscript and the command line tool against the same loopback HTTP server, `TestHttpServer`, Windows only); `ScriptonServerXMLHTTP60Tests` (WinHttpRequest, WinHttpRequestEvents, WinHttpRequestSettingsGoToTheTransport: every platform)

ProgID: `WinHttp.WinHttpRequest.5.1`. TypeName is `WinHttpRequest`.

## Summary

| Members (MSDN) | Implemented | Partial | Not implemented | Not applicable | Coverage |
|---|---|---|---|---|---|
| 22 | 22 | 0 | 0 | 0 | 100% |

Coverage = (implemented + partial / 2) / (members - not applicable). Basis: all events, methods and properties of the WinHttpRequest object. Implemented = the member is present and its tested paths behave as Windows (not every server, proxy or certificate setup is compared).

## WinHttpRequest object

| Member | Kind | Status | Parity test | Notes |
|---|---|---|---|---|
| OnError | Event | Implemented | no | OnError(ErrorNumber, ErrorDescription) before the error of Send / WaitForResponse. The events need WScript.CreateObject(.., Prefix) (or ConnectObject); they are raised on the thread of the script: at the end of a synchronous Send, for an asynchronous request when WaitForResponse finds it complete. cscript crashes when the events of WinHttpRequest are connected, so they are tested in ScriptonServerXMLHTTP60Tests only. |
| OnResponseDataAvailable | Event | Implemented | no | OnResponseDataAvailable(Data) - the body as one Byte() (not in parts). |
| OnResponseFinished | Event | Implemented | no | |
| OnResponseStart | Event | Implemented | no | OnResponseStart(Status, ContentType). |
| Abort | Method | Implemented | yes | Forgets the request and the response (an asynchronous request is left to complete in the background); then Status is 0x80072F45. |
| GetAllResponseHeaders | Method | Implemented | yes | "Name: value" lines sorted by name, each with CR LF, and an empty line, as Windows. |
| GetResponseHeader | Method | Implemented | yes | A missing header is 0x80072F76. |
| Open | Method | Implemented | yes | Async True: Send returns at once, WaitForResponse waits. A method with spaces or an empty URL is error 5; a URL that is not http / https 0x80072EE6. |
| Send | Method | Implemented | yes | Content-Type "text/plain; Charset=UTF-8" for a text body, Accept "*/*", WinHttp's User-Agent, then the headers of the script. Before Open 0x80072F44; the server cannot be reached 0x80072EFD, its name not resolved 0x80072EE7, the time is over 0x80072EE2 (the messages of Windows). |
| SetAutoLogonPolicy | Method | Implemented | yes | 0 sends the credentials of the user that runs the host (HostHttpRequest.UseDefaultCredentials); another value than 0 - 2 is error 5. |
| SetClientCertificate | Method | Implemented | yes | "[CURRENT_USER \| LOCAL_MACHINE\\]store\\subject" - the default transport takes the certificate from the store ("Personal" is "My"); no error for one that is not there, as Windows. |
| SetCredentials | Method | Implemented | yes | Flags 0 the server, 1 the proxy; before Open 0x80072F44. |
| SetProxy | Method | Implemented | yes | 0 the proxy of the system, 1 none, 2 ProxyServer with BypassList ("&lt;local&gt;", "*.domain"); the loopback is never sent through the proxy, as Windows. Another setting is error 5. |
| SetRequestHeader | Method | Implemented | yes | A name with spaces is error 5; after Send 0x80072F46. |
| SetTimeouts | Method | Implemented | yes | Less than -1 is error 5; the request takes at most connect + send + receive (0 / -1 infinite) - not each phase on its own. The timeout error (0x80072EE2) is tested in ScriptonServerXMLHTTP60Tests.WinHttpRequestTransportErrors (how long a slow server takes on the CI agent cannot be compared live). |
| WaitForResponse | Method | Implemented | yes | Timeout in seconds (missing / -1 infinite); False if the request has not completed in time; the error of the request (eg. 0x80072EFD) is raised here; True for a synchronous request. |
| Option | Property | Implemented | yes | WinHttpRequestOption 0 - 19 with the defaults of Windows (0 User-Agent, 2 65001, 6 True, 14 10, 15 65536, 16 1024000, ...); 1 the URL after redirects (read only; before Open 0x80072F44); 4 SslErrorIgnoreFlags not 0 accepts server certificates with errors; 6 EnableRedirects; 5 and 9 can only be set (9: protocol flags, another value error 5); another index error 5. |
| ResponseBody | Property | Implemented | yes | Byte(). |
| ResponseStream | Property | Implemented | yes | An object with the TypeName "Unknown" (an IStream in Windows); ADODB.Stream.Write does not take it (3001), as Windows. |
| ResponseText | Property | Implemented | yes | Decoded with the charset of Content-Type (UTF-8 without one). |
| Status | Property | Implemented | yes | A Long; before Send 0x80072F45, while an asynchronous request runs 0x8000000A. |
| StatusText | Property | Implemented | yes | |

## Known differences

- The errors of an object that was never opened have no description and no source, as Windows; afterwards the description is the message of the system with its line end.
- The events arrive on the thread of the script, the body in one OnResponseDataAvailable; Windows raises them while the response arrives.
- The options that WinHTTP uses inside its own stack (3, 7, 8, 10 - 19: escaping, tracing, the redirect limit, header sizes, HTTP/1.1, revocation checks) are kept and returned, but the default transport (HttpClient) does not use them.
- SetAutoLogonPolicy 1 (only if the proxy is bypassed) is treated as 2 (never): the default transport does not know which hosts are in the intranet.
