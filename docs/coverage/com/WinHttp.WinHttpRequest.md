# WinHttp.WinHttpRequest.5.1 - coverage

**Microsoft documentation:** [WinHttpRequest object](https://learn.microsoft.com/en-us/windows/win32/winhttp/winhttprequest)
**Implementation:** `src/Skrypton/RuntimeSupport/Components/ServerXMLHTTP60/ScriptonWinHttpRequest.cs` (wraps `ScriptonServerXMLHTTP60`; transport: `IHostHttpClientHostService`)
**Parity tests:** none

ProgID: `WinHttp.WinHttpRequest.5.1`. TypeName is `WinHttpRequest`.

## Summary

| Members (MSDN) | Implemented | Partial | Not implemented | Not applicable | Coverage |
|---|---|---|---|---|---|
| 22 | 8 | 7 | 7 | 0 | 52.3% |

Coverage = (implemented + partial / 2) / (members - not applicable). Basis: all events, methods and properties of the WinHttpRequest object.

## WinHttpRequest object

| Member | Kind | Status | Parity test | Notes |
|---|---|---|---|---|
| OnError | Event | Not implemented | no | No event sink support |
| OnResponseDataAvailable | Event | Not implemented | no | |
| OnResponseFinished | Event | Not implemented | no | |
| OnResponseStart | Event | Not implemented | no | |
| Abort | Method | Partial | no | Resets the request (nothing in flight) |
| GetAllResponseHeaders | Method | Implemented | no | |
| GetResponseHeader | Method | Implemented | no | |
| Open | Method | Partial | no | Async accepted but Send is synchronous |
| Send | Method | Implemented | no | Adds WinHttp's default User-Agent and "text/plain; Charset=UTF-8" for a text body |
| SetAutoLogonPolicy | Method | Not implemented | no | |
| SetClientCertificate | Method | Not implemented | no | |
| SetCredentials | Method | Partial | no | Used as server credentials; Flags ignored (proxy credentials not separated) |
| SetProxy | Method | Partial | no | Accepted and ignored; proxy is up to the host service |
| SetRequestHeader | Method | Implemented | no | |
| SetTimeouts | Method | Partial | no | Largest value used as one overall timeout |
| WaitForResponse | Method | Partial | no | Always True |
| Option | Property | Partial | no | Values stored; Option(0) User-Agent and Option(1) URL after redirects are meaningful, others have no effect |
| ResponseBody | Property | Implemented | no | |
| ResponseStream | Property | Not implemented | no | |
| ResponseText | Property | Implemented | no | |
| Status | Property | Implemented | no | |
| StatusText | Property | Implemented | no | |

## Known differences

- Requests are synchronous; events are never raised.
- Errors are .NET exceptions with Skrypton messages, not WinHTTP error numbers.
- No parity test against the real component yet.
