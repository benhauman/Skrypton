# CDO.Message - coverage

**Microsoft documentation:** https://learn.microsoft.com/en-us/previous-versions/exchange-server/exchange-10/ms526453(v=exchg.10) (IMessage, CDO for Windows 2000)
**Implementation:** `src/Skrypton/RuntimeSupport/Components/CDO/ScriptonCdo.cs` (`ScriptonCdoMessage`, `ScriptonCdoBodyParts`, `ScriptonCdoBodyPart`, `ScriptonCdoDataSource`), `CdoMime.cs` (the MIME text), `src/Skrypton/RuntimeSupport/Components/CDO/IHostMailHostService.cs`, `src/Skrypton/RuntimeSupport/Components/CDO/DefaultHostMailHostService.cs`
**Parity tests:** `ComParity_CdoMessage.vbs`, `ComParity_CdoAttachments.vbs`, `ComParity_CdoMessageModel.vbs` (the properties, Fields, body parts, Reply / Forward, DataSource, the pickup directory), `ComParity_CdoMessageMime.vbs` (the MIME text of GetStream; boundaries, thread-index and dates masked) (expected output captured with cscript and the real COM component)

## Summary

| Members (MSDN) | Implemented | Partial | Not implemented | Not applicable | Coverage |
|---|---|---|---|---|---|
| 60 | 56 | 2 | 0 | 2 | 98% |

Coverage = (implemented + partial / 2) / (members - not applicable). Basis: all properties and methods of the IMessage interface, plus the IBodyParts collection (Attachments) and the IBodyPart interface (an attachment).

## Message object (IMessage)

| Member | Kind | Status | Parity test | Notes |
|---|---|---|---|---|
| Attachments | Collection | Implemented | yes | IBodyParts, see below (issue #175). |
| AutoGenerateTextBody | Property | Implemented | yes | False by default: setting HTMLBody keeps TextBody unless it is empty (True: TextBody is always the text of the HTML), as CDOSYS. |
| BCC | Property | Implemented | yes | Addresses separated by "," or ";"; not written into the MIME text. |
| BodyPart | Property | Implemented | yes | The root IBodyPart: text/plain, multipart/alternative (text and HTML; the HTML with its related parts in multipart/related), multipart/mixed with the attachments, as CDOSYS builds it. |
| CC | Property | Implemented | yes | Addresses separated by "," or ";". |
| Configuration | Property | Implemented | yes | Own configuration until `Set m.Configuration = c`; a non-Configuration value is Type mismatch. |
| DataSource | Property | Implemented | yes | IDataSource: OpenObject / SaveToObject with an ADODB.Stream ("_Stream") or another message; Open / Save / SaveTo of a URL need the Exchange store (0x80004001). |
| DSNOptions | Property | Implemented | yes | 0 by default; kept (the delivery status notifications are the SMTP server's). |
| EnvelopeFields | Property | Not applicable | no | Only available in SMTP/NNTP transport event sinks. |
| Fields | Collection | Implemented | yes | The headers as CDOSYS lists them (sorted: DAV:contentclass, urn:schemas:httpmail:*, urn:schemas:mailheader:*); setting from / to / subject / importance .. sets the message, other mailheader fields are written as headers. |
| FollowUpTo | Property | Implemented | yes | Followup-To header. |
| From | Property | Implemented | yes | Empty From takes sendemailaddress of the configuration, as CDO. |
| HTMLBody | Property | Implemented | yes | Sets TextBody to the text of the HTML (MimeOLE rules). |
| HTMLBodyPart | Property | Implemented | yes | The text/html part; a message without HTML is 0x800CCE05. |
| Keywords | Property | Implemented | yes | Keywords header. |
| MDNRequested | Property | Implemented | yes | Disposition-Notification-To: the sender. |
| MIMEFormatted | Property | Implemented | yes | True by default; kept (the message is always written as MIME). |
| Newsgroups | Property | Implemented | yes | Newsgroups header. |
| Organization | Property | Implemented | yes | Organization header. |
| ReceivedTime | Property | Implemented | yes | 12:00:00 AM for a new message; the Date of a read message. |
| ReplyTo | Property | Implemented | yes | Reply-To header. |
| Sender | Property | Implemented | yes | Sender header. |
| SentOn | Property | Implemented | yes | As ReceivedTime. |
| Subject | Property | Implemented | yes | |
| TextBody | Property | Implemented | yes | |
| TextBodyPart | Property | Implemented | yes | The text/plain part (the root of a text message). |
| To | Property | Implemented | yes | Addresses separated by "," or ";". |
| AddAttachment | Method | Implemented | yes | Local path or file: URL (http: URLs are not fetched; UserName / Password are for them). A missing file is error 80070002, as CDOSYS. |
| AddRelatedBodyPart | Method | Implemented | yes | A resource of the HTML body in multipart/related with Content-ID: &lt;Reference&gt; (cdoRefTypeId) or Content-Location (cdoRefTypeLocation). |
| CreateMHTMLBody | Method | Partial | yes | The HTML of a local file becomes HTMLBody (a file that is not HTML is 0x80040216, as Windows); the images of the page are not embedded and http: URLs are not fetched. |
| Forward | Method | Implemented | yes | Subject "FW: ..", the quoted original (text and HTML, as CDOSYS writes them) and the attachments. |
| GetInterface | Method | Implemented | yes | IDataSource, IMessage, IBodyPart; another is 0x80004002. |
| GetStream | Method | Implemented | yes | The MIME text as CDOSYS writes it (header order, folding, boundaries, 7bit / quoted-printable / base64) in an ADODB.Stream. |
| Post | Method | Partial | yes | Without postusing 1 / 2: 0x80040221, as Windows; Skrypton posts to no news server. |
| PostReply | Method | Not applicable | yes | Windows' CDO.Message has no PostReply (438), and neither has Skrypton. |
| Reply | Method | Implemented | yes | To the sender, Subject "RE: ..", the quoted original (text and HTML). |
| ReplyAll | Method | Implemented | yes | To the recipients and the sender, CC the copies. |
| Send | Method | Implemented | yes | sendusing 2 (cdoSendUsingPort): the host's `IHostMailHostService` or SmtpClient with smtpserver, smtpserverport, smtpauthenticate, sendusername, sendpassword, smtpusessl, smtpconnectiontimeout; sendusing 1 (cdoSendUsingPickup): a .eml file in smtpserverpickupdirectory with X-Receiver / X-Sender, as CDOSYS. |

## BodyParts collection (IBodyParts, Message.Attachments)

| Member | Kind | Status | Parity test | Notes |
|---|---|---|---|---|
| Count | Property | Implemented | yes | |
| Item | Property | Implemented | yes | Default member, 1-based. Invalid index is error 8002000B. For Each works. |
| Add | Method | Implemented | yes | A new empty body part (as AddBodyPart). |
| Delete | Method | Implemented | yes | By index or by body part. |
| DeleteAll | Method | Implemented | yes | |

## BodyPart object (IBodyPart, an attachment)

| Member | Kind | Status | Parity test | Notes |
|---|---|---|---|---|
| BodyParts | Collection | Implemented | yes | The parts of a multipart part. |
| Charset | Property | Implemented | yes | The charset the script set ("" otherwise; the text parts are written with iso-8859-1, as CDOSYS). |
| ContentClass | Property | Implemented | yes | Kept. |
| ContentClassName | Property | Implemented | yes | Kept. |
| ContentMediaType | Property | Implemented | yes | From the file extension (Windows registry values for common types, else application/octet-stream); can be set. |
| ContentTransferEncoding | Property | Implemented | yes | 7bit for ASCII content as CDOSYS (attachments with other bytes base64, text quoted-printable); a value the script sets is used to write the part. |
| DataSource | Property | Implemented | yes | As the message's: OpenObject / SaveToObject. |
| Fields | Collection | Implemented | yes | The Content-* headers of the part (urn:schemas:mailheader:*) and urn:schemas:httpmail:content-media-type. |
| FileName | Property | Implemented | yes | Read-only. |
| Parent | Property | Implemented | yes | The containing part; the root part is 0x800CCE05, as CDOSYS. |
| AddBodyPart | Method | Implemented | yes | A new empty part. |
| GetDecodedContentStream | Method | Implemented | yes | An ADODB.Stream of the content (text for text/*, else binary). |
| GetEncodedContentStream | Method | Implemented | yes | An ADODB.Stream of the encoded content. |
| GetFieldParameter | Method | Implemented | yes | A parameter of a header (eg. name of content-type). |
| GetInterface | Method | Implemented | yes | IDataSource, IBodyPart. |
| GetStream | Method | Implemented | yes | The MIME text of the part. |
| SaveToFile | Method | Implemented | yes | The decoded content. |

## Known differences

- TypeName is "IMessage", as with Windows VBScript.
- Sending goes through the host mail service or .NET SmtpClient, not the CDOSYS SMTP stack; connection failures map to 80040213.
- The MIME text is the one of CDOSYS for ASCII content (verified line by line); for other text the bytes are UTF-8 with the charset iso-8859-1 as CDOSYS writes them, but the choice of encodings may differ. Message-ID and Date are not written by GetStream (CDOSYS adds them when it sends).
- The order of Thread-Topic and thread-index follows CDOSYS for a new message, a multipart message, a reply and the pickup directory; thread-index is random (as CDOSYS).
