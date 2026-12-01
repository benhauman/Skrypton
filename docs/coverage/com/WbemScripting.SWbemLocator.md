# WbemScripting.SWbemLocator - coverage

**Microsoft documentation:** [SWbemLocator](https://learn.microsoft.com/en-us/windows/win32/wmisdk/swbemlocator), [SWbemServices](https://learn.microsoft.com/en-us/windows/win32/wmisdk/swbemservices), [SWbemObjectSet](https://learn.microsoft.com/en-us/windows/win32/wmisdk/swbemobjectset), [SWbemObject](https://learn.microsoft.com/en-us/windows/win32/wmisdk/swbemobject)
**Implementation:** `src/Skrypton/RuntimeSupport/Components/WbemScripting` (`ScriptonSWbem.cs`, `ScriptonWin32TimeZone.cs`); the `winmgmts:` moniker in `GETOBJECT` of `src/Skrypton/RuntimeSupport/Implementations/DefaultRuntimeFunctionalityProvider.cs`; processes through `IHostProcessControlHostService` (Windows host: `src/Skrypton.Windows/WindowsHostProcessControlHostService.cs`)
**Parity tests:** `ComParity_WScriptShellScriptletWmiAdodbTypeNames.vbs` (GetObject("winmgmts:"), InstancesOf("Win32_Process"), Count, For Each, Name, ProcessId), `ComParity_WmiMonikerServerNamespace.vbs` (the server and the namespace of the moniker and of ConnectServer, their errors); expected output captured with cscript and the real COM component

ProgID: `WbemScripting.SWbemLocator` (TypeName `SWbemLocator`). `GetObject("winmgmts:...")` returns the services object (TypeName `SWbemServicesEx`). Only the WMI classes `Win32_Process` (Name, Caption, ProcessId, Handle) and `Win32_TimeZone` (Bias, Caption, Description, StandardName/Daylight* fields) are supported; other classes raise NotSupportedException.

## Summary

| Members (MSDN) | Implemented | Partial | Not implemented | Not applicable | Coverage |
|---|---|---|---|---|---|
| 51 | 1 | 5 | 45 | 0 | 6.9% |

Coverage = (implemented + partial / 2) / (members - not applicable). Basis: all methods and properties of SWbemLocator, SWbemServices, SWbemObjectSet and the generic members of SWbemObject, plus the winmgmts: moniker. The class-specific (dynamic) properties of SWbemObject are not counted.

## winmgmts: moniker

| Member | Kind | Status | Parity test | Notes |
|---|---|---|---|---|
| GetObject("winmgmts:...") | Method | Partial | yes | Binds to the local root\cimv2 services (`\\.`, `\\localhost`, `\\` + the computer name or no server; see [Constructing a Moniker String](https://learn.microsoft.com/en-us/windows/win32/wmisdk/constructing-a-moniker-string)); the security settings (`{...}!`) are ignored. As Windows: another server raises 462 The remote server machine does not exist or is unavailable (a remote server is not reached), another namespace raises 0x8004100E (WBEM_E_INVALID_NAMESPACE) without a description; an object path ("winmgmts:...:Win32_Process...") still returns the services object |

## SWbemLocator object

| Member | Kind | Status | Parity test | Notes |
|---|---|---|---|---|
| ConnectServer | Method | Partial | yes | Local computer ("", ".", "localhost", the computer name) and root\cimv2 only; user, password, locale, authority, flags ignored. As Windows: another server raises 0x800706BA The RPC server is unavailable (a remote server is not reached), another namespace raises 0x8004100E Invalid namespace (source SWbemLocator) |
| Security_ | Property | Not implemented | no | |

## SWbemServices object

| Member | Kind | Status | Parity test | Notes |
|---|---|---|---|---|
| AssociatorsOf | Method | Not implemented | no | |
| AssociatorsOfAsync | Method | Not implemented | no | |
| Delete | Method | Not implemented | no | |
| DeleteAsync | Method | Not implemented | no | |
| ExecMethod | Method | Not implemented | no | |
| ExecMethodAsync | Method | Not implemented | no | |
| ExecNotificationQuery | Method | Not implemented | no | |
| ExecNotificationQueryAsync | Method | Not implemented | no | |
| ExecQuery | Method | Partial | no | WQL "SELECT ... FROM Win32_Process [WHERE Name/Caption/ProcessId/Handle = '...']" and "SELECT ... FROM Win32_TimeZone"; the selected columns are not applied |
| ExecQueryAsync | Method | Not implemented | no | |
| Get | Method | Not implemented | no | |
| GetAsync | Method | Not implemented | no | |
| InstancesOf | Method | Partial | yes | Win32_Process and Win32_TimeZone only |
| InstancesOfAsync | Method | Not implemented | no | |
| ReferencesTo | Method | Not implemented | no | |
| ReferencesToAsync | Method | Not implemented | no | |
| SubclassesOf | Method | Not implemented | no | |
| SubclassesOfAsync | Method | Not implemented | no | |
| Security_ | Property | Not implemented | no | |

## SWbemObjectSet object

| Member | Kind | Status | Parity test | Notes |
|---|---|---|---|---|
| Item | Method | Partial | no | Win32_Process paths (Handle= / ProcessId=) or a plain process id only |
| ItemIndex | Method | Not implemented | no | |
| Count | Property | Implemented | yes | |
| Security_ | Property | Not implemented | no | |

## SWbemObject object

The instances expose the class properties listed above as plain properties; none of the generic members exist.

| Member | Kind | Status | Parity test | Notes |
|---|---|---|---|---|
| Associators_ | Method | Not implemented | no | |
| AssociatorsAsync_ | Method | Not implemented | no | |
| Clone_ | Method | Not implemented | no | |
| CompareTo_ | Method | Not implemented | no | |
| Delete_ | Method | Not implemented | no | |
| DeleteAsync_ | Method | Not implemented | no | |
| ExecMethod_ | Method | Not implemented | no | |
| ExecMethodAsync_ | Method | Not implemented | no | |
| GetObjectText_ | Method | Not implemented | no | |
| Instances_ | Method | Not implemented | no | |
| InstancesAsync_ | Method | Not implemented | no | |
| Put_ | Method | Not implemented | no | |
| PutAsync_ | Method | Not implemented | no | |
| References_ | Method | Not implemented | no | |
| ReferencesAsync_ | Method | Not implemented | no | |
| SpawnDerivedClass_ | Method | Not implemented | no | |
| SpawnInstance_ | Method | Not implemented | no | |
| Subclasses_ | Method | Not implemented | no | |
| SubclassesAsync_ | Method | Not implemented | no | |
| Derivation_ | Property | Not implemented | no | |
| Methods_ | Property | Not implemented | no | |
| Path_ | Property | Not implemented | no | |
| Properties_ | Property | Not implemented | no | |
| Qualifiers_ | Property | Not implemented | no | |
| Security_ | Property | Not implemented | no | |

## Known differences

- Only the local computer and the classes Win32_Process and Win32_TimeZone; anything else raises NotSupportedException.
- Querying processes needs a host that registers IHostProcessControlHostService; without one it raises an error.
- Win32_Process instances have only Name, Caption, ProcessId and Handle (no CommandLine, ExecutablePath, Terminate ...).
- A remote server in a winmgmts: path is silently ignored (the local computer is queried), while ConnectServer rejects it.
- No asynchronous calls, events (ExecNotificationQuery) or writes (Put_, Delete).
