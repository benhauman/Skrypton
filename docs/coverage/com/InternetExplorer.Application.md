# InternetExplorer.Application - coverage

**Microsoft documentation:** [IWebBrowser2 interface](https://learn.microsoft.com/en-us/previous-versions/windows/internet-explorer/ie-developer/platform-apis/aa752127(v=vs.85))
**Implementation:** `src/Skrypton/RuntimeSupport/Components/InternetExplorer/ScriptonInternetExplorerApplication.cs` (pages opened through `IHostProcessControlHostService.ShellExecute`, Windows host: `src/Skrypton.Windows/WindowsHostProcessControlHostService.cs`)
**Parity tests:** `ComParity_InternetExplorerHtmlFile.vbs` (expected output captured with cscript and the real COM component)

ProgID: `InternetExplorer.Application`. TypeName is `IWebBrowser2`. There is no browser window: a navigated page is opened in the default browser once the object is visible.

## Summary

| Members (MSDN) | Implemented | Partial | Not implemented | Not applicable | Coverage |
|---|---|---|---|---|---|
| 47 | 3 | 26 | 18 | 0 | 34.0% |

Coverage = (implemented + partial / 2) / (members - not applicable). Basis: all methods and properties of IWebBrowser2 as listed in the documentation (the DWebBrowserEvents2 events are not counted).

## InternetExplorer object (IWebBrowser2)

| Member | Kind | Status | Parity test | Notes |
|---|---|---|---|---|
| ClientToWindow | Method | Not implemented | no | |
| ExecWB | Method | Not implemented | no | |
| GetProperty | Method | Not implemented | no | |
| GoBack | Method | Not implemented | no | |
| GoForward | Method | Not implemented | no | |
| GoHome | Method | Not implemented | no | |
| GoSearch | Method | Not implemented | no | |
| Navigate | Method | Partial | yes | Records the URL; opens it in the default browser when Visible; PostData / Headers raise NotSupported |
| Navigate2 | Method | Partial | no | As Navigate |
| PutProperty | Method | Not implemented | no | |
| QueryStatusWB | Method | Not implemented | no | |
| Quit | Method | Implemented | yes | Later calls raise "disconnected" as a quit browser |
| Refresh | Method | Partial | no | No-op (no page to reload) |
| Refresh2 | Method | Not implemented | no | |
| ShowBrowserBar | Method | Not implemented | no | |
| Stop | Method | Partial | no | No-op |
| AddressBar | Property | Partial | yes | Stored (default True); no window |
| Application | Property | Not implemented | no | |
| Busy | Property | Partial | yes | Always False |
| Container | Property | Not implemented | no | |
| Document | Property | Not implemented | no | No HTML document of the page |
| FullName | Property | Partial | no | "IEXPLORE.EXE", not the full path |
| FullScreen | Property | Partial | yes | Stored; no window |
| Height | Property | Partial | yes | Stored (default 768); no window |
| HWND | Property | Partial | yes | Always 0 |
| Left | Property | Partial | yes | Stored; no window |
| LocationName | Property | Partial | yes | The URL, not the page title |
| LocationURL | Property | Implemented | yes | |
| MenuBar | Property | Partial | yes | Stored (default True); no window |
| Name | Property | Implemented | yes | Default member: "Internet Explorer" |
| Offline | Property | Partial | yes | Stored; no effect |
| Parent | Property | Not implemented | no | |
| Path | Property | Not implemented | no | |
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
| TopLevelContainer | Property | Not implemented | no | |
| Type | Property | Not implemented | no | |
| Visible | Property | Partial | yes | True opens the navigated URL in the default browser (needs IHostProcessControlHostService) |
| Width | Property | Partial | yes | Stored (default 1024); no window |

## Known differences

- Internet Explorer is not started; the default browser shows the page and the script cannot reach it (no Document, no events).
- Navigation is immediate: Busy is always False and ReadyState is 4 after Navigate.
- Window properties are kept with Internet Explorer's defaults but change nothing.
