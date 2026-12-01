# CDO.Configuration - coverage

**Microsoft documentation:** https://learn.microsoft.com/en-us/previous-versions/office/developer/exchange-server-2007/aa565400(v=exchg.80) (IConfiguration; field names: https://learn.microsoft.com/en-us/previous-versions/exchange-server/exchange-10/ms526288(v=exchg.10))
**Implementation:** `src/Skrypton/RuntimeSupport/Components/CDO/ScriptonCdo.cs` (`ScriptonCdoConfiguration`, `ScriptonCdoFields`, `ScriptonCdoField`)
**Parity tests:** `ComParity_CdoMessage.vbs` (expected output captured with cscript and the real COM component)

## Summary

| Members (MSDN) | Implemented | Partial | Not implemented | Not applicable | Coverage |
|---|---|---|---|---|---|
| 26 | 5 | 0 | 20 | 1 | 20% |

Coverage = (implemented + partial / 2) / (members - not applicable). Basis: all members of the IConfiguration interface, plus the ADO Fields collection and Field object that Configuration.Fields returns (MSDN ADO Fields / Field pages).

## Configuration object (IConfiguration)

| Member | Kind | Status | Parity test | Notes |
|---|---|---|---|---|
| Fields | Collection | Implemented | yes | Defaults as CDOSYS: languagecode "en-us", postusing 0, sendusing 0, usemessageresponsetext True. |
| GetInterface | Method | Not implemented | no | |
| Load | Method | Not implemented | no | No IIS / Outlook Express defaults. |

## Fields collection

| Member | Kind | Status | Parity test | Notes |
|---|---|---|---|---|
| Count | Property | Not implemented | no | |
| Item | Property | Implemented | yes | Default member. Names are not case-sensitive. A new name gives a Field with Empty. `Fields(name) = value` sets the value (issue #147). |
| Append | Method | Not implemented | no | |
| CancelUpdate | Method | Not implemented | no | |
| Delete | Method | Not implemented | no | |
| Refresh | Method | Not implemented | no | |
| Resync | Method | Not implemented | no | |
| Update | Method | Implemented | yes | Accepted; values are used directly. |

## Field object

| Member | Kind | Status | Parity test | Notes |
|---|---|---|---|---|
| ActualSize | Property | Not implemented | no | |
| Attributes | Property | Not implemented | no | |
| DataFormat | Property | Not applicable | no | Needs a StdDataFormat object (VB data binding). |
| DefinedSize | Property | Not implemented | no | |
| Name | Property | Implemented | yes | |
| NumericScale | Property | Not implemented | no | |
| OriginalValue | Property | Not implemented | no | |
| Precision | Property | Not implemented | no | |
| Properties | Collection | Not implemented | no | |
| Status | Property | Not implemented | no | |
| Type | Property | Not implemented | no | |
| UnderlyingValue | Property | Not implemented | no | |
| Value | Property | Implemented | yes | Default member, read/write. |
| AppendChunk | Method | Not implemented | no | |
| GetChunk | Method | Not implemented | no | |

## Known differences

- TypeName is "IConfiguration", as with Windows VBScript.
- Only the SMTP settings used by Message.Send are read (sendusing, smtpserver, smtpserverport, smtpauthenticate, sendusername, sendpassword, smtpusessl, smtpconnectiontimeout, sendemailaddress); other fields are stored but have no effect.
