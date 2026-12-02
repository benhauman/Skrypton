# LDAP://RootDSE (ADSI) - coverage

**Microsoft documentation:** [IADs interface](https://learn.microsoft.com/en-us/windows/win32/api/iads/nn-iads-iads), [Serverless Binding and RootDSE](https://learn.microsoft.com/en-us/windows/win32/ad/serverless-binding-and-rootdse)
**Implementation:** `src/Skrypton/RuntimeSupport/Components/Adsi/ScriptonADsObject.cs` (through `IHostDirectoryHostService`; Windows host: `src/Skrypton.Windows/WindowsHostDirectoryHostService.cs` on the ADSI of Windows)
**Parity tests:** `tests/Skrypton.Windows.Tests/LdapRootDse.vbs` (live: cscript and the command line tool on the directory of the machine, same output); `ScriptonADsObjectTests` (a test directory, every platform)

Moniker: `GetObject("LDAP:")` (the namespace object: OpenDSObject), Moniker: `GetObject("LDAP://RootDSE")`, also `LDAP://server/RootDSE`, `LDAP://CN=..,DC=..` (any object of the directory) and `GC://..`. TypeName is `Object`, as with ADSI.

## Summary

| Members (MSDN) | Implemented | Partial | Not implemented | Not applicable | Coverage |
|---|---|---|---|---|---|
| 14 | 14 | 0 | 0 | 0 | 100% |

Coverage = (implemented + partial / 2) / (members - not applicable). Basis: the members of IADs and OpenDSObject of IADsOpenDSObject (the attributes of RootDSE are read with Get / GetEx or by name and are listed below, not counted). IADsContainer (enumerating the children of a container), IADsUser and the other interfaces of ADSI are not counted.

## IADs (RootDSE, any object of the directory)

| Member | Kind | Status | Parity test | Notes |
|---|---|---|---|---|
| Name | Property | Implemented | yes | "RootDSE" |
| Class | Property | Implemented | yes | "" for RootDSE, the schema class of an object ("domainDNS") |
| GUID | Property | Implemented | yes | |
| ADsPath | Property | Implemented | yes | |
| Parent | Property | Implemented | yes | "LDAP:" for RootDSE |
| Schema | Property | Implemented | yes | RootDSE has none: 0x80005006 "The specified directory property is not supported" (source Active Directory) |
| Get | Method | Implemented | yes | One value, or a Variant() for an attribute with several; an attribute that is not there: 0x8000500D "The directory property cannot be found in the cache." |
| GetEx | Method | Implemented | yes | Always a Variant() |
| GetInfo | Method | Implemented | yes | Reads the attributes again (the Put that was not written is lost) |
| GetInfoEx | Method | Implemented | yes | As GetInfo (all attributes are read again) |
| Put | Method | Implemented | yes | Into the cache (Get returns it), written by SetInfo |
| PutEx | Method | Implemented | no | ADS_PROPERTY_CLEAR (1), UPDATE (2), APPEND (3), DELETE (4) |
| SetInfo | Method | Implemented | yes | Writes Put / PutEx; RootDSE: 0x80072035 "The server is unwilling to process the request." from the server |
| OpenDSObject | Method | Implemented | yes | Of GetObject("LDAP:") (IADsOpenDSObject): the object bound with the user name, password and flags (1 ADS_SECURE_AUTHENTICATION ..) - a script validates a user with it; the errors of ADSI with their HRESULT: 0x8007052E (-2147023570) the user name or password is incorrect, 0x80070005 access denied, 0x80072020 for an empty user name |

## Attributes of RootDSE (Get / GetEx / by name)

| Member | Kind | Status | Parity test | Notes |
|---|---|---|---|---|
| Get("defaultNamingContext") | Attribute | Implemented | yes | The domain of the machine ("DC=example,DC=com"); also rd.defaultNamingContext |
| Get("dnsHostName") | Attribute | Implemented | yes | The domain controller that answered |
| rootDomainNamingContext, configurationNamingContext, schemaNamingContext, serverName, subschemaSubentry, dsServiceName, domainFunctionality, isGlobalCatalogReady | Attribute | Implemented | yes | Strings, as ADSI |
| namingContexts, supportedLDAPVersion | Attribute | Implemented | yes | Several values: Variant() |
| any other attribute | Attribute | Implemented | no | As the directory has it; by name an attribute that is not there is 438 (Get: 0x8000500D) |

## Known differences

- The descriptions of the errors of ADSI end with a line break (vbCrLf), as ADSI; those of a binding (GetObject of an object that is not there: 0x80072030) are empty, as ADSI.
- vbNullString is "" in Skrypton: OpenDSObject(path, vbNullString, vbNullString, 1) is the error of an empty user name (0x80072020), not the bind with the credentials of the process that ADSI makes for a null string - an empty user name never validates (a Function that takes the user name gets "" with ADSI as well).
- The directory is the one of the host (IHostDirectoryHostService; Skrypton.Windows: the ADSI of Windows). Without one (other platforms, a host without it) GetObject("LDAP://..") is 0x8007203A, as ADSI where no server is operational.
- By name, an attribute that the object does not have is 438 (ADSI: 438 for a name that its schema does not know, 0x8000500D for an attribute of its schema without a value).
- The children of a container (For Each, IADsContainer) and WinNT:// are not supported.
