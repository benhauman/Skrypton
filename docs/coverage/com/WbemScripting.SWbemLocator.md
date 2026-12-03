# WbemScripting.SWbemLocator - coverage

**Microsoft documentation:** [SWbemLocator](https://learn.microsoft.com/en-us/windows/win32/wmisdk/swbemlocator), [SWbemServices](https://learn.microsoft.com/en-us/windows/win32/wmisdk/swbemservices), [SWbemObjectSet](https://learn.microsoft.com/en-us/windows/win32/wmisdk/swbemobjectset), [SWbemObject](https://learn.microsoft.com/en-us/windows/win32/wmisdk/swbemobject)
**Implementation:** `src/Skrypton/RuntimeSupport/Components/WbemScripting` (`ScriptonSWbem.cs` the object model, `ScriptonSWbemDateTime.cs`, `IHostWmiHostService.cs`, `DefaultHostWmiHostService.cs` the emulation, `ScriptonWin32TimeZone.cs`); Windows: `src/Skrypton.Windows/WindowsHostWmiHostService.cs` (the WMI of Windows); the `winmgmts:` moniker in `GETOBJECT` of `src/Skrypton/RuntimeSupport/Implementations/DefaultRuntimeFunctionalityProvider.cs`; processes through `IHostProcessControlHostService` (Windows host: `src/Skrypton.Windows/WindowsHostProcessControlHostService.cs`)
**Parity tests:** `tests/Skrypton.Windows.Tests/WbemScripting.vbs` (CliParityTests.WbemScriptingAsWindows: run live with cscript and the command line tool on the WMI of the machine, Windows only), `ScriptonSWbemTests` (the emulation on every platform), `ComParity_WScriptShellScriptletWmiAdodbTypeNames.vbs` (GetObject("winmgmts:"), InstancesOf("Win32_Process"), Count, For Each, Name, ProcessId), `ComParity_WmiMonikerServerNamespace.vbs` (the server and the namespace of the moniker and of ConnectServer, their errors); expected output captured with cscript and the real COM component

ProgID: `WbemScripting.SWbemLocator` (TypeName `SWbemLocator`); also `WbemScripting.SWbemSink`, `SWbemNamedValueSet`, `SWbemObjectPath`, `SWbemDateTime`. `GetObject("winmgmts:...")` returns the services object (TypeName `SWbemServicesEx`) or the object of the path (`SWbemObjectEx`).

## Summary

| Members (MSDN) | Implemented | Partial | Not implemented | Not applicable | Coverage |
|---|---|---|---|---|---|
| 51 | 49 | 2 | 0 | 0 | 98% |

Coverage = (implemented + partial / 2) / (members - not applicable). Basis: all methods and properties of SWbemLocator, SWbemServices, SWbemObjectSet and the generic members of SWbemObject, plus the winmgmts: moniker. The class-specific (dynamic) properties of SWbemObject are not counted.

## winmgmts: moniker

| Member | Kind | Status | Parity test | Notes |
|---|---|---|---|---|
| GetObject("winmgmts:...") | Method | Implemented | yes | [{security}!][\\server\][namespace][:path]: the services, or the class / instance of the path (winmgmts:Win32_Process, ..\root\cimv2:Win32_Process.Handle="4"); an unknown server is 462, an unknown namespace 0x8004100E without a description, as Windows. |

## SWbemLocator object

| Member | Kind | Status | Parity test | Notes |
|---|---|---|---|---|
| ConnectServer | Method | Implemented | yes | Server, namespace (root\cimv2 by default), user, password, locale, authority go to the WMI of the host; an unknown server 0x800706BA, an unknown namespace 0x8004100E (source SWbemLocator). |
| Security_ | Property | Implemented | yes | SWbemSecurity: ImpersonationLevel (3), AuthenticationLevel (6; of a locator not set until the script sets it: 0x80041001, as Windows), Privileges (SWbemPrivilegeSet, kept). |

## SWbemServices object

| Member | Kind | Status | Parity test | Notes |
|---|---|---|---|---|
| AssociatorsOf | Method | Implemented | yes | The associated objects; a filter (assoc class, result class, roles, qualifiers, ClassesOnly, SchemaOnly) is the query `ASSOCIATORS OF {path} WHERE ...` ([ASSOCIATORS OF](https://learn.microsoft.com/en-us/windows/win32/wmisdk/associators-of-statement)) - fixed: the filters were ignored (#395). |
| AssociatorsOfAsync | Method | Implemented | no | As AssociatorsOf; runs at once and calls the SWbemSink (OnObjectReady for each object, OnCompleted); not in the live test (cscript would need the events of the sink). |
| Delete | Method | Implemented | yes | A missing instance is 0x80041002. |
| DeleteAsync | Method | Implemented | no | As Delete; runs at once and calls the SWbemSink (OnObjectReady for each object, OnCompleted); not in the live test (cscript would need the events of the sink). |
| ExecMethod | Method | Implemented | yes | The out-parameters (SWbemObjectEx with ReturnValue and the others). |
| ExecMethodAsync | Method | Implemented | no | As ExecMethod; runs at once and calls the SWbemSink (OnObjectReady for each object, OnCompleted); not in the live test (cscript would need the events of the sink). |
| ExecNotificationQuery | Method | Partial | yes | An SWbemEventSource; NextEvent delivers no events (after its timeout 0x80043001): the WMI of the host has no event subscriptions. |
| ExecNotificationQueryAsync | Method | Partial | no | Accepted; the sink gets no events. |
| ExecQuery | Method | Implemented | yes | WQL; the query runs when the set is used (its errors with the source SWbemObjectSet: 0x80041010 invalid class, 0x80041017 invalid query); an instance has only the selected properties (and its keys), as WMI. |
| ExecQueryAsync | Method | Implemented | no | As ExecQuery; runs at once and calls the SWbemSink (OnObjectReady for each object, OnCompleted); not in the live test (cscript would need the events of the sink). |
| Get | Method | Implemented | yes | A class (Win32_Process) or an instance path (Win32_Process.Handle="4"); no path: an empty class; not found 0x80041002. |
| GetAsync | Method | Implemented | no | As Get; runs at once and calls the SWbemSink (OnObjectReady for each object, OnCompleted); not in the live test (cscript would need the events of the sink). |
| InstancesOf | Method | Implemented | yes | |
| InstancesOfAsync | Method | Implemented | no | As InstancesOf; runs at once and calls the SWbemSink (OnObjectReady for each object, OnCompleted); not in the live test (cscript would need the events of the sink). |
| ReferencesTo | Method | Implemented | yes | A filter (result class, role, qualifier, ClassesOnly, SchemaOnly) is the query `REFERENCES OF {path} WHERE ...` - fixed: the filters were ignored (#395). |
| ReferencesToAsync | Method | Implemented | no | As ReferencesTo; runs at once and calls the SWbemSink (OnObjectReady for each object, OnCompleted); not in the live test (cscript would need the events of the sink). |
| SubclassesOf | Method | Implemented | yes | |
| SubclassesOfAsync | Method | Implemented | no | As SubclassesOf; runs at once and calls the SWbemSink (OnObjectReady for each object, OnCompleted); not in the live test (cscript would need the events of the sink). |
| Security_ | Property | Implemented | yes | SWbemSecurity: ImpersonationLevel (3), AuthenticationLevel (6; of a locator not set until the script sets it: 0x80041001, as Windows), Privileges (SWbemPrivilegeSet, kept). |

## SWbemObjectSet object

| Member | Kind | Status | Parity test | Notes |
|---|---|---|---|---|
| Item | Method | Implemented | yes | The object of a relative path (Handle=4 and Handle="4" are the same); 0x80041002 if there is none. |
| ItemIndex | Method | Implemented | yes | From 0. |
| Count | Property | Implemented | yes | |
| Security_ | Property | Implemented | yes | SWbemSecurity: ImpersonationLevel (3), AuthenticationLevel (6; of a locator not set until the script sets it: 0x80041001, as Windows), Privileges (SWbemPrivilegeSet, kept). |

## SWbemObject object

The instances expose the class properties listed above as plain properties; none of the generic members exist.

| Member | Kind | Status | Parity test | Notes |
|---|---|---|---|---|
| Associators_ | Method | Implemented | yes | As SWbemServices.AssociatorsOf of the object (with the filters). |
| AssociatorsAsync_ | Method | Implemented | no | runs at once and calls the SWbemSink (OnObjectReady for each object, OnCompleted); not in the live test (cscript would need the events of the sink). |
| Clone_ | Method | Implemented | yes | |
| CompareTo_ | Method | Implemented | yes | Same class and the same property values. |
| Delete_ | Method | Implemented | yes | |
| DeleteAsync_ | Method | Implemented | no | runs at once and calls the SWbemSink (OnObjectReady for each object, OnCompleted); not in the live test (cscript would need the events of the sink). |
| ExecMethod_ | Method | Implemented | yes | Also the methods by name (p.GetOwner(user, domain): the out-parameters are written back ByRef, ReturnValue is the result). |
| ExecMethodAsync_ | Method | Implemented | no | runs at once and calls the SWbemSink (OnObjectReady for each object, OnCompleted); not in the live test (cscript would need the events of the sink). |
| GetObjectText_ | Method | Implemented | yes | The MOF text of WMI (the emulation writes its own). |
| Instances_ | Method | Implemented | yes | |
| InstancesAsync_ | Method | Implemented | no | runs at once and calls the SWbemSink (OnObjectReady for each object, OnCompleted); not in the live test (cscript would need the events of the sink). |
| Put_ | Method | Implemented | yes | Writes the changed properties (a provider that cannot write: 0x80041024, as WMI). |
| PutAsync_ | Method | Implemented | no | runs at once and calls the SWbemSink (OnObjectReady for each object, OnCompleted); not in the live test (cscript would need the events of the sink). |
| References_ | Method | Implemented | yes | As SWbemServices.ReferencesTo of the object (with the filters). |
| ReferencesAsync_ | Method | Implemented | no | runs at once and calls the SWbemSink (OnObjectReady for each object, OnCompleted); not in the live test (cscript would need the events of the sink). |
| SpawnDerivedClass_ | Method | Implemented | no | A new class with the derivation of this one (written by Put_). |
| SpawnInstance_ | Method | Implemented | yes | Properties Null, no path until Put_. |
| Subclasses_ | Method | Implemented | yes | |
| SubclassesAsync_ | Method | Implemented | no | runs at once and calls the SWbemSink (OnObjectReady for each object, OnCompleted); not in the live test (cscript would need the events of the sink). |
| Derivation_ | Property | Implemented | yes | Variant() of the superclasses, the nearest first. |
| Methods_ | Property | Implemented | yes | SWbemMethodSet: Name, Origin, InParameters / OutParameters (Nothing if none), Qualifiers_. |
| Path_ | Property | Implemented | yes | SWbemObjectPath: Path, RelPath, Class, Server, Namespace, IsClass, IsSingleton, Keys, DisplayName, ParentNamespace (also WbemScripting.SWbemObjectPath). |
| Properties_ | Property | Implemented | yes | SWbemPropertySet / SWbemProperty: Name, Value, CIMType, IsArray, IsLocal, Origin, Qualifiers_; Add, Remove. |
| Qualifiers_ | Property | Implemented | yes | SWbemQualifierSet (the qualifiers of the properties of an instance are not read: Count 0). |
| Security_ | Property | Implemented | yes | SWbemSecurity: ImpersonationLevel (3), AuthenticationLevel (6; of a locator not set until the script sets it: 0x80041001, as Windows), Privileges (SWbemPrivilegeSet, kept). |

## Known differences

- The WMI of the host answers (IHostWmiHostService; Skrypton.Windows: the WMI of Windows through its WbemScripting). Without one (other platforms, a host without it) the built-in emulation answers for the local root\cimv2: Win32_Process (Name, Caption, Description, Handle, ProcessId of the host's IHostProcessControlHostService - an error without one) and Win32_TimeZone; other classes are 0x80041010 / 0x80041002, methods, Put_ and Delete 0x80041024.
- The asynchronous calls run at once and call the sink (SWbemSink) on the thread of the script; ExecNotificationQuery delivers no events.
- The qualifiers of the properties of an instance are not read (performance).
- SWbemNamedValueSet, SWbemObjectPath, SWbemDateTime and SWbemSink can be created with CreateObject; SWbemLastError and SWbemRefresher cannot.
