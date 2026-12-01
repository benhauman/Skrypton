# CDO.Message - coverage

**Microsoft documentation:** https://learn.microsoft.com/en-us/previous-versions/exchange-server/exchange-10/ms526453(v=exchg.10) (IMessage, CDO for Windows 2000)
**Implementation:** `src/Skrypton/RuntimeSupport/Components/CDO/ScriptonCdo.cs` (`ScriptonCdoMessage`, `ScriptonCdoBodyParts`, `ScriptonCdoBodyPart`), `src/Skrypton/RuntimeSupport/Components/CDO/IHostMailHostService.cs`, `src/Skrypton/RuntimeSupport/Components/CDO/DefaultHostMailHostService.cs`
**Parity tests:** `ComParity_CdoMessage.vbs`, `ComParity_CdoAttachments.vbs` (expected output captured with cscript and the real COM component)

## Summary

| Members (MSDN) | Implemented | Partial | Not implemented | Not applicable | Coverage |
|---|---|---|---|---|---|
| 60 | 15 | 3 | 41 | 1 | 28% |

Coverage = (implemented + partial / 2) / (members - not applicable). Basis: all properties and methods of the IMessage interface, plus the IBodyParts collection (Attachments) and the IBodyPart interface (an attachment).

## Message object (IMessage)

| Member | Kind | Status | Parity test | Notes |
|---|---|---|---|---|
| Attachments | Collection | Implemented | yes | IBodyParts, see below (issue #175). |
| AutoGenerateTextBody | Property | Not implemented | no | Setting HTMLBody always regenerates TextBody. |
| BCC | Property | Implemented | no | Addresses separated by "," or ";". |
| BodyPart | Property | Not implemented | no | |
| CC | Property | Implemented | no | Addresses separated by "," or ";". |
| Configuration | Property | Implemented | yes | Own configuration until `Set m.Configuration = c`; a non-Configuration value is Type mismatch. |
| DataSource | Property | Not implemented | no | |
| DSNOptions | Property | Not implemented | no | |
| EnvelopeFields | Property | Not applicable | no | Only available in SMTP/NNTP transport event sinks. |
| Fields | Collection | Not implemented | no | |
| FollowUpTo | Property | Not implemented | no | |
| From | Property | Implemented | yes | Empty From takes sendemailaddress of the configuration, as CDO. |
| HTMLBody | Property | Implemented | yes | Sets TextBody to the text of the HTML (MimeOLE rules). |
| HTMLBodyPart | Property | Not implemented | no | |
| Keywords | Property | Not implemented | no | |
| MDNRequested | Property | Not implemented | no | |
| MIMEFormatted | Property | Not implemented | no | |
| Newsgroups | Property | Not implemented | no | |
| Organization | Property | Not implemented | no | |
| ReceivedTime | Property | Not implemented | no | |
| ReplyTo | Property | Not implemented | no | |
| Sender | Property | Not implemented | no | |
| SentOn | Property | Not implemented | no | |
| Subject | Property | Implemented | yes | |
| TextBody | Property | Implemented | yes | |
| TextBodyPart | Property | Not implemented | no | |
| To | Property | Implemented | yes | Addresses separated by "," or ";". |
| AddAttachment | Method | Partial | yes | Local path or file: URL. http: URLs, UserName and Password are not supported. Missing file is error 80070002, as CDOSYS. |
| AddRelatedBodyPart | Method | Not implemented | no | |
| CreateMHTMLBody | Method | Not implemented | no | |
| Forward | Method | Not implemented | no | |
| GetInterface | Method | Not implemented | no | |
| GetStream | Method | Not implemented | no | |
| Post | Method | Not implemented | no | |
| PostReply | Method | Not implemented | no | |
| Reply | Method | Not implemented | no | |
| ReplyAll | Method | Not implemented | no | |
| Send | Method | Partial | yes | Only sendusing = 2 (cdoSendUsingPort): host `IHostMailHostService` or SmtpClient with smtpserver, smtpserverport, smtpauthenticate, sendusername, sendpassword, smtpusessl, smtpconnectiontimeout. Pickup directory (1) is not supported. CDOSYS errors 80040220, 8004020A, 8004020D, 8004020C, 80040213. |

## BodyParts collection (IBodyParts, Message.Attachments)

| Member | Kind | Status | Parity test | Notes |
|---|---|---|---|---|
| Count | Property | Implemented | yes | |
| Item | Property | Implemented | yes | Default member, 1-based. Invalid index is error 8002000B. For Each works. |
| Add | Method | Not implemented | no | Use Message.AddAttachment. |
| Delete | Method | Implemented | yes | By index or by body part. |
| DeleteAll | Method | Implemented | yes | |

## BodyPart object (IBodyPart, an attachment)

| Member | Kind | Status | Parity test | Notes |
|---|---|---|---|---|
| BodyParts | Collection | Not implemented | no | |
| Charset | Property | Not implemented | no | |
| ContentClass | Property | Not implemented | no | |
| ContentClassName | Property | Not implemented | no | |
| ContentMediaType | Property | Implemented | yes | From the file extension (Windows registry values for common types, else application/octet-stream); can be set. |
| ContentTransferEncoding | Property | Partial | yes | Reports "7bit" as CDOSYS before sending; a set value is not used (the default mail service sends base64). |
| DataSource | Property | Not implemented | no | |
| Fields | Collection | Not implemented | no | |
| FileName | Property | Implemented | yes | Read-only. |
| Parent | Property | Not implemented | no | |
| AddBodyPart | Method | Not implemented | no | |
| GetDecodedContentStream | Method | Not implemented | no | |
| GetEncodedContentStream | Method | Not implemented | no | |
| GetFieldParameter | Method | Not implemented | no | |
| GetInterface | Method | Not implemented | no | |
| GetStream | Method | Not implemented | no | |
| SaveToFile | Method | Not implemented | no | |

## Known differences

- TypeName is "IMessage", as with Windows VBScript.
- Sending goes through the host mail service or .NET SmtpClient, not the CDOSYS SMTP stack; connection failures map to 80040213.
