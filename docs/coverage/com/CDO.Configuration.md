# CDO.Configuration - coverage

**Microsoft documentation:** https://learn.microsoft.com/en-us/previous-versions/office/developer/exchange-server-2007/aa565400(v=exchg.80) (IConfiguration; field names: https://learn.microsoft.com/en-us/previous-versions/exchange-server/exchange-10/ms526288(v=exchg.10))
**Implementation:** `src/Skrypton/RuntimeSupport/Components/CDO/ScriptonCdo.cs` (`ScriptonCdoConfiguration`, `ScriptonCdoFields`, `ScriptonCdoField`)
**Parity tests:** `ComParity_CdoMessage.vbs`, `ComParity_CdoMessageModel.vbs` (Load, GetInterface, the Fields and Field members) (expected output captured with cscript and the real COM component)

## Summary

| Members (MSDN) | Implemented | Partial | Not implemented | Not applicable | Coverage |
|---|---|---|---|---|---|
| 26 | 25 | 0 | 0 | 1 | 100% |

Coverage = (implemented + partial / 2) / (members - not applicable). Basis: all members of the IConfiguration interface, plus the ADO Fields collection and Field object that Configuration.Fields returns (MSDN ADO Fields / Field pages).

## Configuration object (IConfiguration)

| Member | Kind | Status | Parity test | Notes |
|---|---|---|---|---|
| Fields | Collection | Implemented | yes | Defaults as CDOSYS: languagecode "en-us", postusing 0, sendusing 0, usemessageresponsetext True. |
| GetInterface | Method | Implemented | yes | "IConfiguration" is the object; another interface (eg. IDataSource) is 0x80004002, as Windows. |
| Load | Method | Implemented | yes | cdoIIS (1), cdoOutlookExpress (2), both (3) or cdoDefaults (-1): Skrypton has no such sources, the fields stay; another value is 0x80070057, as Windows. |

## Fields collection

| Member | Kind | Status | Parity test | Notes |
|---|---|---|---|---|
| Count | Property | Implemented | yes | Windows adds urn:schemas:calendar:timezoneid (machine-dependent), Skrypton does not. |
| Item | Property | Implemented | yes | Default member. Names are not case-sensitive. A new name gives a Field with Empty. `Fields(name) = value` sets the value (issue #147). |
| Append | Method | Implemented | yes | |
| CancelUpdate | Method | Implemented | yes | Accepted (the values are used as they are set). |
| Delete | Method | Implemented | yes | |
| Refresh | Method | Implemented | yes | Accepted. |
| Resync | Method | Implemented | yes | Accepted. |
| Update | Method | Implemented | yes | Accepted; values are used directly. |

## Field object

| Member | Kind | Status | Parity test | Notes |
|---|---|---|---|---|
| ActualSize | Property | Implemented | yes | 4 for a Long, 2 for an Integer / Boolean, the length of a text. |
| Attributes | Property | Implemented | yes | 4 (adFldUpdatable). |
| DataFormat | Property | Not applicable | no | Needs a StdDataFormat object (VB data binding). |
| DefinedSize | Property | Implemented | no | The size of a VARIANT: 16 in a 32-bit process, 24 in a 64-bit one, as CDOSYS. |
| Name | Property | Implemented | yes | |
| NumericScale | Property | Implemented | yes | 0. |
| OriginalValue | Property | Implemented | yes | The value (a number set by the script is a Long once a message has used the configuration, as CDOSYS). |
| Precision | Property | Implemented | yes | 0. |
| Properties | Collection | Implemented | yes | Empty (Count 0). |
| Status | Property | Implemented | yes | 0 (adFieldOK). |
| Type | Property | Implemented | yes | 12 (adVariant); the header fields of a message 8 (adBSTR), Empty 0. |
| UnderlyingValue | Property | Implemented | yes | The value. |
| Value | Property | Implemented | yes | Default member, read/write. |
| AppendChunk | Method | Implemented | no | Appends to the text of the value. |
| GetChunk | Method | Implemented | no | The first characters of the value. |

## Known differences

- TypeName is "IConfiguration", as with Windows VBScript.
- Only the SMTP settings used by Message.Send are read (sendusing, smtpserver, smtpserverport, smtpauthenticate, sendusername, sendpassword, smtpusessl, smtpconnectiontimeout, sendemailaddress); other fields are stored but have no effect.
