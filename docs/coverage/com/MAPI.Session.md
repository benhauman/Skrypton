# MAPI.Session - coverage

**Microsoft documentation:** https://learn.microsoft.com/en-us/previous-versions/exchange-server/exchange-10/ms526377(v=exchg.10) (CDO 1.2.1 Session object, Logon method; Outbox: https://learn.microsoft.com/en-us/previous-versions/exchange-server/exchange-10/ms527182(v=exchg.10))
**Implementation:** `src/Skrypton/RuntimeSupport/Components/CDO/ScriptonMapiSession.cs` (`ScriptonMapiSession`, `ScriptonMapiFolder`, `ScriptonMapiMessages`, `ScriptonMapiMessage`, `ScriptonMapiRecipients`, `ScriptonMapiRecipient`), `src/Skrypton/RuntimeSupport/Components/CDO/IHostMailHostService.cs`
**Parity tests:** none (CDO 1.2.1 is not installed on current Windows)

## Summary

| Members (MSDN) | Implemented | Partial | Not implemented | Not applicable | Coverage |
|---|---|---|---|---|---|
| 39 | 9 | 6 | 24 | 0 | 31% |

Coverage = (implemented + partial / 2) / (members - not applicable). Basis: all properties and methods of the CDO 1.2.1 Session object, plus the send-path members of the objects below (Folder.Messages, Messages.Add, Message.Subject/Text/Recipients/Send, Recipients.Count/Add/Resolve, Recipient.Name/Address/Type). The other members of Folder, Messages, Message, Recipients and Recipient are not listed and not implemented. **Unverified:** the overview page of the Session object could not be fetched - its member list is not checked against the documentation yet (the pages of Logon, Outbox, DeliverNow, CurrentUser, GetDefaultFolder and CompareIDs were).

## Session object

| Member | Kind | Status | Parity test | Notes |
|---|---|---|---|---|
| AddressLists | Property | Not implemented | no | |
| Application | Property | Not implemented | no | |
| Class | Property | Not implemented | no | |
| CurrentUser | Property | Not implemented | no | |
| Inbox | Property | Not implemented | no | No receive side. |
| InfoStores | Property | Not implemented | no | |
| Name | Property | Not implemented | no | |
| OperatingSystem | Property | Not implemented | no | |
| Outbox | Property | Partial | no | Folder with only Messages. Before Logon: MAPI_E_NOT_INITIALIZED (80040605). |
| Parent | Property | Not implemented | no | |
| Session | Property | Not implemented | no | |
| Version | Property | Not implemented | no | |
| AddressBook | Method | Not implemented | no | |
| CompareIDs | Method | Not implemented | no | |
| CreateConversationIndex | Method | Not implemented | no | |
| DeliverNow | Method | Not implemented | no | |
| GetAddressEntry | Method | Not implemented | no | |
| GetAddressList | Method | Not implemented | no | |
| GetDefaultFolder | Method | Not implemented | no | |
| GetFolder | Method | Not implemented | no | |
| GetInfoStore | Method | Not implemented | no | |
| GetMessage | Method | Not implemented | no | |
| GetOption | Method | Not implemented | no | |
| Logoff | Method | Implemented | no | |
| Logon | Method | Partial | no | No MAPI profile: the mailbox of ProfileInfo ("server" & vbLf & "mailbox", else ProfileName) is the sender. Needs a host `IHostMailHostService`, else MAPI_E_LOGON_FAILED (80040111). ShowDialog, NewSession, ParentWindow, NoMail ignored. |
| SetLocaleIDs | Method | Not implemented | no | |
| SetOption | Method | Not implemented | no | |

## Folder object (send path)

| Member | Kind | Status | Parity test | Notes |
|---|---|---|---|---|
| Messages | Collection | Implemented | no | Only Add. |

## Messages collection (send path)

| Member | Kind | Status | Parity test | Notes |
|---|---|---|---|---|
| Add | Method | Partial | no | Subject and Text used; Type and Importance ignored. |

## Message object (send path)

| Member | Kind | Status | Parity test | Notes |
|---|---|---|---|---|
| Subject | Property | Implemented | no | |
| Text | Property | Implemented | no | Plain text body. |
| Recipients | Collection | Implemented | no | |
| Send | Method | Partial | no | Hands the message to the host mail service (no SMTP or MAPI fallback). SaveCopy, ShowDialog, ParentWindow ignored. No recipients: MAPI_E_NO_RECIPIENTS (80040607). |

## Recipients collection (send path)

| Member | Kind | Status | Parity test | Notes |
|---|---|---|---|---|
| Count | Property | Implemented | no | |
| Add | Method | Partial | no | Name, Address (an "SMTP:" prefix is removed), Type (1 To, 2 CC, 3 BCC). EntryID ignored. |
| Resolve | Method | Partial | no | Accepted, does nothing: there is no address book; Address or Name is used as the e-mail address. |

## Recipient object (send path)

| Member | Kind | Status | Parity test | Notes |
|---|---|---|---|---|
| Name | Property | Implemented | no | |
| Address | Property | Implemented | no | |
| Type | Property | Implemented | no | |

## Known differences

- No MAPI: there is no profile, no message store and no address book; the session only sends mail through the host `IHostMailHostService` (issue #150).
- Errors use the CDO 1.21 format "[Collaboration Data Objects - [MAPI_E_...(hresult)]]" with a Skrypton detail text.
