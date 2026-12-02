# InternetExplorer.Application - coverage

**Microsoft documentation:** [IWebBrowser2 interface](https://learn.microsoft.com/en-us/previous-versions/windows/internet-explorer/ie-developer/platform-apis/aa752127(v=vs.85))
**Implementation:** `src/Skrypton/RuntimeSupport/Components/InternetExplorer/ScriptonInternetExplorerApplication.cs` (pages opened through `IHostProcessControlHostService.ShellExecute`, Windows host: `src/Skrypton.Windows/WindowsHostProcessControlHostService.cs`)
**Parity tests:** `ComParity_InternetExplorerHtmlFile.vbs`, `ComParity_InternetExplorerMembers.vbs` (expected output captured with cscript and the real COM component)

ProgID: `InternetExplorer.Application`. TypeName is `IWebBrowser2`. There is no browser window: a navigated page is opened in the default browser once the object is visible.

## Summary

| Members (MSDN) | Implemented | Partial | Not implemented | Not applicable | Coverage |
|---|---|---|---|---|---|
| 47 | 15 | 32 | 0 | 0 | 66.0% |

Coverage = (implemented + partial / 2) / (members - not applicable). Basis: all methods and properties of IWebBrowser2 as listed in the documentation (the DWebBrowserEvents2 events are not counted).

## InternetExplorer object (IWebBrowser2)

| Member | Kind | Status | Parity test | Notes |
|---|---|---|---|---|
| ClientToWindow | Method | Implemented | yes | Type mismatch: its parameters are pointers to Long, which VBScript cannot pass (as Internet Explorer) |
| ExecWB | Method | Partial | no | Accepted; no page to print, save, zoom |
| GetProperty | Method | Implemented | yes | The value of PutProperty; Empty for a name without one |
| GoBack | Method | Implemented | yes | The history of the navigations; E_FAIL (0x80004005, no description) at its start |
| GoForward | Method | Implemented | yes | As GoBack; E_FAIL at the end of the history |
| GoHome | Method | Partial | no | Navigates to about:blank (no start page of Internet Explorer) |
| GoSearch | Method | Partial | no | As GoHome |
| Navigate | Method | Partial | yes | Records the URL; opens it in the default browser when Visible; PostData / Headers raise NotSupported |
| Navigate2 | Method | Partial | no | As Navigate |
| PutProperty | Method | Implemented | yes | Keeps a value under a name |
| QueryStatusWB | Method | Partial | no | 0 before a page, then 3 (supported, enabled) for every command |
| Quit | Method | Implemented | yes | Later calls raise "disconnected" as a quit browser |
| Refresh | Method | Partial | yes | E_FAIL before a page was navigated to (as Internet Explorer); then nothing to reload |
| Refresh2 | Method | Partial | yes | As Refresh |
| ShowBrowserBar | Method | Partial | yes | Accepted; no bars |
| Stop | Method | Partial | no | No-op |
| AddressBar | Property | Partial | yes | Stored (default True); no window |
| Application | Property | Implemented | yes | The browser itself |
| Busy | Property | Partial | yes | Always False |
| Container | Property | Implemented | yes | Nothing (a top-level browser) |
| Document | Property | Partial | yes | E_FAIL before a page; then an HTMLDocument (the htmlfile object) without the content of the page |
| FullName | Property | Implemented | no | Path + "IEXPLORE.EXE" |
| FullScreen | Property | Partial | yes | Stored; no window |
| Height | Property | Partial | yes | Stored (default 768); no window |
| HWND | Property | Partial | yes | Always 0 |
| Left | Property | Partial | yes | Stored; no window |
| LocationName | Property | Partial | yes | The URL, not the page title |
| LocationURL | Property | Implemented | yes | |
| MenuBar | Property | Partial | yes | Stored (default True); no window |
| Name | Property | Implemented | yes | Default member: "Internet Explorer" |
| Offline | Property | Partial | yes | Stored; no effect |
| Parent | Property | Implemented | yes | The browser itself |
| Path | Property | Implemented | no | The Internet Explorer folder of Program Files (x86), with a trailing backslash; "" where there is none |
| ReadyState | Property | Partial | yes | 0 before Navigate, 4 after |
| RegisterAsBrowser | Property | Partial | no | Stored; no effect |
| RegisterAsDropTarget | Property | Partial | no | Stored (default True); no effect |
| Resizable | Property | Partial | yes | Stored (default True); no window |
| Silent | Property | Partial | yes | Stored; no effect |
| StatusBar | Property | Partial | yes | Stored; no window |
| StatusText | Property | Partial | no | Stored; no window |
| TheaterMode | Property | Partial | no | Stored; no window |
| ToolBar | Property | Partial | yes | Stored (default 1); no window |
| Top | Property | Partial | yes | Stored; no window |
| TopLevelContainer | Property | Implemented | yes | True |
| Type | Property | Implemented | yes | "HTML Document" once a page was navigated to; E_FAIL before |
| Visible | Property | Partial | yes | True opens the navigated URL in the default browser (needs IHostProcessControlHostService) |
| Width | Property | Partial | yes | Stored (default 1024); no window |

## Known differences

- Internet Explorer is not started; the default browser shows the page and the script cannot reach it (Document is an empty HTMLDocument, no events).
- Navigation is immediate: Busy is always False and ReadyState is 4 after Navigate.
- The history (GoBack / GoForward) is the one of the navigations of the script; GoHome and GoSearch go to about:blank.
- Window properties are kept with Internet Explorer's defaults but change nothing.
