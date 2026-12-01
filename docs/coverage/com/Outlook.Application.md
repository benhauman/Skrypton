# Outlook.Application - coverage

**Microsoft documentation:** [Outlook object model reference](https://learn.microsoft.com/en-us/office/vba/api/overview/outlook/object-model)
**Implementation:** `src/Skrypton/RuntimeSupport/Components/OutlookApplication` (ScriptonOutlookApplication.cs, IHostOutlookHostService.cs) and `src/Skrypton.Windows/WindowsHostOutlookHostService.cs` (the Windows host service: saves, sends, displays, reads folder items and resolves recipients with the installed Outlook)
**Parity tests:** `tests/Skrypton.Tests/VbsResources/ComParity_OutlookApplication.vbs` (expected output captured with cscript and the real COM component; nothing is saved, sent or displayed)

## Summary

| Members (MSDN) | Implemented | Partial | Not implemented | Not applicable | Coverage |
|---|---|---|---|---|---|
| 676 | 85 | 8 | 583 | 0 | 13.2% |

Coverage = (implemented + partial / 2) / (members - not applicable). Basis: the objects that the implementation provides (Application, NameSpace, Folder (MAPIFolder), Items, MailItem, ContactItem, AppointmentItem, Recipients, Recipient, Attachments, Attachment) with all members (properties, methods, events) that the learn.microsoft.com Outlook VBA page of each object lists (the Attachment page has no member list: the members of the documentation table of contents are used), plus one row per commonly used object that is not provided at all.

## Application object

| Member | Kind | Status | Parity test | Notes |
|---|---|---|---|---|
| Name | Property | Implemented | yes | Default member, "Outlook". |
| Version | Property | Implemented | no | "16.0.0.0". |
| Session | Property | Implemented | yes | The MAPI NameSpace. |
| CreateItem | Method | Partial | yes | Only olMailItem (0), olAppointmentItem (1), olContactItem (2); other types raise error 5. |
| GetNamespace | Method | Implemented | yes | Only "MAPI" (error 5 otherwise, as with Outlook). |
| Quit | Method | Implemented | no | Does nothing. |
| Other properties (14) | Property | Not implemented | no | Application, Assistance, Class, COMAddIns, DefaultProfileName, Explorers, Inspectors, IsTrusted, LanguageSettings, Parent, PickerDialog, ProductCode, Reminders, TimeZones |
| Other methods (10) | Method | Not implemented | no | ActiveExplorer, ActiveInspector, ActiveWindow, AdvancedSearch, CopyFile, CreateItemFromTemplate, CreateObject, GetObjectReference, IsSearchSynchronous, RefreshFormRegionDefinition |
| Other events (12) | Event | Not implemented | no | AdvancedSearchComplete, AdvancedSearchStopped, BeforeFolderSharingDialog, ItemLoad, ItemSend, MAPILogonComplete, NewMail, NewMailEx, OptionsPagesAdd, Quit, Reminder, Startup |

## NameSpace object

| Member | Kind | Status | Parity test | Notes |
|---|---|---|---|---|
| Type | Property | Implemented | yes | Default member, "Mapi". |
| GetDefaultFolder | Method | Partial | yes | Only Deleted Items (3), Outbox (4), Sent Items (5), Inbox (6), Calendar (9), Contacts (10), Drafts (16), Junk (23); others (Tasks 13, Notes ...) raise error 5. |
| GetSharedDefaultFolder | Method | Partial | no | Same folder types as GetDefaultFolder. |
| CreateRecipient | Method | Implemented | yes |  |
| Logon | Method | Implemented | no | Does nothing (no profiles). |
| Logoff | Method | Implemented | no | Does nothing. |
| Other properties (19) | Property | Not implemented | no | Accounts, AddressLists, Application, AutoDiscoverConnectionMode, AutoDiscoverXml, Categories, Class, CurrentProfileName, CurrentUser, DefaultStore, ExchangeConnectionMode, ExchangeMailboxServerName, ExchangeMailboxServerVersion, Folders, Offline, Parent, Session, Stores, SyncObjects |
| Other methods (18) | Method | Not implemented | no | AddStore, AddStoreEx, CompareEntryIDs, CreateContactCard, CreateSharingItem, Dial, GetAddressEntryFromID, GetFolderFromID, GetGlobalAddressList, GetItemFromID, GetRecipientFromID, GetSelectNamesDialog, GetStoreFromID, OpenSharedFolder, OpenSharedItem, PickFolder, RemoveStore, SendAndReceive |
| Other events (2) | Event | Not implemented | no | AutoDiscoverComplete, OptionsPagesAdd |

## Folder (MAPIFolder) object

| Member | Kind | Status | Parity test | Notes |
|---|---|---|---|---|
| Name | Property | Partial | no | Default member; read-only English name (Outlook shows the mailbox language). |
| DefaultItemType | Property | Implemented | yes |  |
| Items | Property | Implemented | yes |  |
| Other properties (24) | Property | Not implemented | no | AddressBookName, Application, Class, CurrentView, CustomViewsOnly, DefaultMessageClass, Description, EntryID, FolderPath, Folders, InAppFolderSyncObject, IsSharePointFolder, Parent, PropertyAccessor, Session, ShowAsOutlookAB, ShowItemCount, Store, StoreID, UnReadItemCount, UserDefinedProperties, Views, WebViewOn, WebViewURL |
| Other methods (12) | Method | Not implemented | no | AddToPFFavorites, CopyTo, Delete, Display, GetCalendarExporter, GetCustomIcon, GetExplorer, GetOwner, GetStorage, GetTable, MoveTo, SetCustomIcon |
| Other events (2) | Event | Not implemented | no | BeforeFolderMove, BeforeItemMove |

## Items object

| Member | Kind | Status | Parity test | Notes |
|---|---|---|---|---|
| Count | Property | Implemented | no | Through the host IHostOutlookHostService (error if none is registered). |
| Item | Method | Partial | no | Index only (no lookup by the default property value). Through the host IHostOutlookHostService (error if none is registered). |
| Find | Method | Partial | yes | Only "[Property] = 'value'" conditions joined with And (case-insensitive compare); other filters raise NotSupportedException. Through the host IHostOutlookHostService (error if none is registered). |
| Add | Method | Implemented | yes | A new unsaved item of the folder type or the given type (mail, appointment, contact). |
| Other properties (5) | Property | Not implemented | no | Application, Class, IncludeRecurrences, Parent, Session |
| Other methods (10) | Method | Not implemented | no | FindNext, GetFirst, GetLast, GetNext, GetPrevious, Remove, ResetColumns, Restrict, SetColumns, Sort |
| Other events (3) | Event | Not implemented | no | ItemAdd, ItemChange, ItemRemove |

## MailItem object

| Member | Kind | Status | Parity test | Notes |
|---|---|---|---|---|
| Class | Property | Implemented | yes | olMail (43). |
| Subject | Property | Implemented | yes | Default member. |
| Body | Property | Implemented | yes |  |
| HTMLBody | Property | Implemented | yes | Setting it sets BodyFormat to olFormatHTML (2). |
| BodyFormat | Property | Implemented | yes |  |
| Importance | Property | Implemented | yes |  |
| SentOnBehalfOfName | Property | Implemented | no |  |
| To | Property | Implemented | yes | Names separated with ";" become Recipients. |
| CC | Property | Implemented | yes |  |
| BCC | Property | Implemented | no |  |
| Recipients | Property | Implemented | yes |  |
| Sent | Property | Implemented | yes |  |
| Send | Method | Implemented | no | Error if there are no recipients. Through the host IHostOutlookHostService (error if none is registered). |
| Saved | Property | Implemented | yes | True until a property is changed. |
| EntryID | Property | Implemented | no | Empty until saved; set by the host. |
| Attachments | Property | Implemented | yes |  |
| Save | Method | Implemented | no | Through the host IHostOutlookHostService (error if none is registered). |
| Display | Method | Implemented | no | Through the host IHostOutlookHostService (error if none is registered). Modal is passed on. |
| Close | Method | Implemented | no | olSave (0) saves; olDiscard and olPromptForSave discard (no prompt). |
| Other properties (75) | Property | Not implemented | no | Actions, AlternateRecipientAllowed, Application, AutoForwarded, AutoResolvedWinner, BillingInformation, Categories, Companies, Conflicts, ConversationID, ConversationIndex, ConversationTopic, CreationTime, DeferredDeliveryTime, DeleteAfterSubmit, DownloadState, ExpiryTime, FlagRequest, FormDescription, GetInspector, InternetCodepage, IsConflict, IsMarkedAsTask, ItemProperties, LastModificationTime, MarkForDownload, MessageClass, Mileage, NoAging, OriginatorDeliveryReportRequested, OutlookInternalVersion, OutlookVersion, Parent, Permission, PermissionService, PermissionTemplateGuid, PropertyAccessor, ReadReceiptRequested, ReceivedByEntryID, ReceivedByName, ReceivedOnBehalfOfEntryID, ReceivedOnBehalfOfName, ReceivedTime, RecipientReassignmentProhibited, ReminderOverrideDefault, ReminderPlaySound, ReminderSet, ReminderSoundFile, ReminderTime, RemoteStatus, ReplyRecipientNames, ReplyRecipients, RetentionExpirationDate, RetentionPolicyName, RTFBody, SaveSentMessageFolder, Sender, SenderEmailAddress, SenderEmailType, SenderName, SendUsingAccount, Sensitivity, SentOn, Session, Size, Submitted, TaskCompletedDate, TaskDueDate, TaskStartDate, TaskSubject, ToDoTaskOrdinal, UnRead, UserProperties, VotingOptions, VotingResponse |
| Other methods (14) | Method | Not implemented | no | AddBusinessCard, ClearConversationIndex, ClearTaskFlag, Copy, Delete, Forward, GetConversation, MarkAsTask, Move, PrintOut, Reply, ReplyAll, SaveAs, ShowCategoriesDialog |
| Other events (26) | Event | Not implemented | no | AfterWrite, AttachmentAdd, AttachmentRead, AttachmentRemove, BeforeAttachmentAdd, BeforeAttachmentPreview, BeforeAttachmentRead, BeforeAttachmentSave, BeforeAttachmentWriteToTempFile, BeforeAutoSave, BeforeCheckNames, BeforeDelete, BeforeRead, Close, CustomAction, CustomPropertyChange, Forward, Open, PropertyChange, Read, ReadComplete, Reply, ReplyAll, Send, Unload, Write |

## ContactItem object

| Member | Kind | Status | Parity test | Notes |
|---|---|---|---|---|
| Class | Property | Implemented | yes | olContact (40). |
| FileAs | Property | Implemented | yes | Default member; "LastName, FirstName" unless set. |
| FullName | Property | Partial | yes | Read-only "FirstName LastName"; setting it is not supported. |
| FirstName | Property | Implemented | yes |  |
| LastName | Property | Implemented | yes |  |
| CompanyName | Property | Implemented | yes |  |
| JobTitle | Property | Implemented | no |  |
| BusinessAddressStreet | Property | Implemented | no |  |
| BusinessAddressCity | Property | Implemented | no |  |
| BusinessAddressState | Property | Implemented | no |  |
| BusinessAddressPostalCode | Property | Implemented | no |  |
| BusinessAddressCountry | Property | Implemented | no |  |
| BusinessTelephoneNumber | Property | Implemented | no |  |
| BusinessFaxNumber | Property | Implemented | no |  |
| MobileTelephoneNumber | Property | Implemented | no |  |
| Email1Address | Property | Implemented | yes |  |
| Email2Address | Property | Implemented | no |  |
| Birthday | Property | Implemented | yes | "None" is 1/1/4501, as with Outlook. |
| Saved | Property | Implemented | no | True until a property is changed. |
| EntryID | Property | Implemented | no | Empty until saved; set by the host. |
| Attachments | Property | Implemented | no |  |
| Save | Method | Implemented | no | Through the host IHostOutlookHostService (error if none is registered). |
| Display | Method | Implemented | no | Through the host IHostOutlookHostService (error if none is registered). Modal is passed on. |
| Close | Method | Implemented | no | olSave (0) saves; olDiscard and olPromptForSave discard (no prompt). |
| Other properties (147) | Property | Not implemented | no | Account, Actions, Anniversary, Application, AssistantName, AssistantTelephoneNumber, AutoResolvedWinner, BillingInformation, Body, Business2TelephoneNumber, BusinessAddress, BusinessAddressPostOfficeBox, BusinessCardLayoutXml, BusinessCardType, BusinessHomePage, CallbackTelephoneNumber, CarTelephoneNumber, Categories, Children, Companies, CompanyAndFullName, CompanyLastFirstNoSpace, CompanyLastFirstSpaceOnly, CompanyMainTelephoneNumber, ComputerNetworkName, Conflicts, ConversationID, ConversationIndex, ConversationTopic, CreationTime, CustomerID, Department, DownloadState, Email1AddressType, Email1DisplayName, Email1EntryID, Email2AddressType, Email2DisplayName, Email2EntryID, Email3Address, Email3AddressType, Email3DisplayName, Email3EntryID, FormDescription, FTPSite, FullNameAndCompany, Gender, GetInspector, GovernmentIDNumber, HasPicture, Hobby, Home2TelephoneNumber, HomeAddress, HomeAddressCity, HomeAddressCountry, HomeAddressPostalCode, HomeAddressPostOfficeBox, HomeAddressState, HomeAddressStreet, HomeFaxNumber, HomeTelephoneNumber, IMAddress, Importance, Initials, InternetFreeBusyAddress, IsConflict, ISDNNumber, IsMarkedAsTask, ItemProperties, Journal, Language, LastFirstAndSuffix, LastFirstNoSpace, LastFirstNoSpaceAndSuffix, LastFirstNoSpaceCompany, LastFirstSpaceOnly, LastFirstSpaceOnlyCompany, LastModificationTime, LastNameAndFirstName, MailingAddress, MailingAddressCity, MailingAddressCountry, MailingAddressPostalCode, MailingAddressPostOfficeBox, MailingAddressState, MailingAddressStreet, ManagerName, MarkForDownload, MessageClass, MiddleName, Mileage, NetMeetingAlias, NetMeetingServer, NickName, NoAging, OfficeLocation, OrganizationalIDNumber, OtherAddress, OtherAddressCity, OtherAddressCountry, OtherAddressPostalCode, OtherAddressPostOfficeBox, OtherAddressState, OtherAddressStreet, OtherFaxNumber, OtherTelephoneNumber, OutlookInternalVersion, OutlookVersion, PagerNumber, Parent, PersonalHomePage, PrimaryTelephoneNumber, Profession, PropertyAccessor, RadioTelephoneNumber, ReferredBy, ReminderOverrideDefault, ReminderPlaySound, ReminderSet, ReminderSoundFile, ReminderTime, RTFBody, SelectedMailingAddress, Sensitivity, Session, Size, Spouse, Subject, Suffix, TaskCompletedDate, TaskDueDate, TaskStartDate, TaskSubject, TelexNumber, Title, ToDoTaskOrdinal, TTYTDDTelephoneNumber, UnRead, User1, User2, User3, User4, UserProperties, WebPage, YomiCompanyName, YomiFirstName, YomiLastName |
| Other methods (20) | Method | Not implemented | no | AddBusinessCardLogoPicture, AddPicture, ClearTaskFlag, Copy, Delete, ForwardAsBusinessCard, ForwardAsVcard, GetConversation, MarkAsTask, Move, PrintOut, RemovePicture, ResetBusinessCard, SaveAs, SaveBusinessCardImage, ShowBusinessCardEditor, ShowCategoriesDialog, ShowCheckAddressDialog, ShowCheckFullNameDialog, ShowCheckPhoneDialog |
| Other events (26) | Event | Not implemented | no | AfterWrite, AttachmentAdd, AttachmentRead, AttachmentRemove, BeforeAttachmentAdd, BeforeAttachmentPreview, BeforeAttachmentRead, BeforeAttachmentSave, BeforeAttachmentWriteToTempFile, BeforeAutoSave, BeforeCheckNames, BeforeDelete, BeforeRead, Close, CustomAction, CustomPropertyChange, Forward, Open, PropertyChange, Read, ReadComplete, Reply, ReplyAll, Send, Unload, Write |

## AppointmentItem object

| Member | Kind | Status | Parity test | Notes |
|---|---|---|---|---|
| Class | Property | Implemented | yes | olAppointment (26). |
| Subject | Property | Implemented | yes |  |
| Body | Property | Implemented | no |  |
| Location | Property | Implemented | yes |  |
| Start | Property | Implemented | yes | A new appointment starts at the next half hour. |
| End | Property | Implemented | yes | Setting it changes Duration. |
| Duration | Property | Implemented | yes | Default 30. |
| AllDayEvent | Property | Implemented | yes |  |
| BusyStatus | Property | Implemented | yes |  |
| ReminderMinutesBeforeStart | Property | Implemented | yes | Default 15. |
| ReminderSet | Property | Implemented | yes |  |
| ReminderPlaySound | Property | Implemented | no |  |
| Saved | Property | Implemented | no | True until a property is changed. |
| EntryID | Property | Implemented | no | Empty until saved; set by the host. |
| Attachments | Property | Implemented | no |  |
| Save | Method | Implemented | no | Through the host IHostOutlookHostService (error if none is registered). |
| Display | Method | Implemented | no | Through the host IHostOutlookHostService (error if none is registered). Modal is passed on. |
| Close | Method | Implemented | no | olSave (0) saves; olDiscard and olPromptForSave discard (no prompt). |
| Other properties (56) | Property | Not implemented | no | Actions, Application, AutoResolvedWinner, BillingInformation, Categories, Companies, Conflicts, ConversationID, ConversationIndex, ConversationTopic, CreationTime, DownloadState, EndInEndTimeZone, EndTimeZone, EndUTC, ForceUpdateToAllAttendees, FormDescription, GetInspector, GlobalAppointmentID, Importance, InternetCodepage, IsConflict, IsRecurring, ItemProperties, LastModificationTime, MarkForDownload, MeetingStatus, MeetingWorkspaceURL, MessageClass, Mileage, NoAging, OptionalAttendees, Organizer, OutlookInternalVersion, OutlookVersion, Parent, PropertyAccessor, Recipients, RecurrenceState, ReminderOverrideDefault, ReminderSoundFile, ReplyTime, RequiredAttendees, Resources, ResponseRequested, ResponseStatus, RTFBody, SendUsingAccount, Sensitivity, Session, Size, StartInStartTimeZone, StartTimeZone, StartUTC, UnRead, UserProperties |
| Other methods (14) | Method | Not implemented | no | ClearRecurrencePattern, Copy, CopyTo, Delete, ForwardAsVcal, GetConversation, GetOrganizer, GetRecurrencePattern, Move, PrintOut, Respond, SaveAs, Send, ShowCategoriesDialog |
| Other events (26) | Event | Not implemented | no | AfterWrite, AttachmentAdd, AttachmentRead, AttachmentRemove, BeforeAttachmentAdd, BeforeAttachmentPreview, BeforeAttachmentRead, BeforeAttachmentSave, BeforeAttachmentWriteToTempFile, BeforeAutoSave, BeforeCheckNames, BeforeDelete, BeforeRead, Close, CustomAction, CustomPropertyChange, Forward, Open, PropertyChange, Read, ReadComplete, Reply, ReplyAll, Send, Unload, Write |

## Recipients object

| Member | Kind | Status | Parity test | Notes |
|---|---|---|---|---|
| Count | Property | Implemented | yes |  |
| Item | Method | Implemented | yes | Default member; index only. |
| Add | Method | Implemented | yes | Adds a To recipient. |
| Other properties (4) | Property | Not implemented | no | Application, Class, Parent, Session |
| Other methods (2) | Method | Not implemented | no | Remove, ResolveAll |

## Recipient object

| Member | Kind | Status | Parity test | Notes |
|---|---|---|---|---|
| Name | Property | Implemented | yes | Default member. |
| Type | Property | Implemented | yes | olTo / olCC / olBCC. |
| Resolved | Property | Implemented | yes |  |
| Resolve | Method | Implemented | no | Through the host IHostOutlookHostService (error if none is registered). |
| Other properties (15) | Property | Not implemented | no | Address, AddressEntry, Application, AutoResponse, Class, DisplayType, EntryID, Index, MeetingResponseStatus, Parent, PropertyAccessor, Sendable, Session, TrackingStatus, TrackingStatusTime |
| Other methods (2) | Method | Not implemented | no | Delete, FreeBusy |

## Attachments object

| Member | Kind | Status | Parity test | Notes |
|---|---|---|---|---|
| Count | Property | Implemented | yes |  |
| Item | Method | Implemented | no | Default member; index only. |
| Add | Method | Partial | yes | Source must be an existing file (not an Outlook item); Type and Position ignored; DisplayName is only on the returned object. |
| Other properties (4) | Property | Not implemented | no | Application, Class, Parent, Session |
| Other methods (1) | Method | Not implemented | no | Remove |

## Attachment object

| Member | Kind | Status | Parity test | Notes |
|---|---|---|---|---|
| DisplayName | Property | Implemented | no | Default member. |
| FileName | Property | Implemented | yes |  |
| PathName | Property | Implemented | no | The source file path. |
| Other properties (10) | Property | Not implemented | no | Application, BlockLevel, Class, Index, Parent, Position, PropertyAccessor, Session, Size, Type |
| Other methods (3) | Method | Not implemented | no | Delete, GetTemporaryFilePath, SaveAsFile |

## Objects not provided

| Member | Kind | Status | Parity test | Notes |
|---|---|---|---|---|
| TaskItem | Object | Not implemented | no | CreateItem(olTaskItem) raises error 5. |
| Folders / Folder.Folders | Object | Not implemented | no | Only default folders; no folder tree. |
| Explorer / Explorers | Object | Not implemented | no | No UI. |
| Inspector / Inspectors | Object | Not implemented | no | No UI (GetInspector, WordEditor). |
| Accounts / Account | Object | Not implemented | no | SendUsingAccount is not available. |
| AddressLists / AddressEntry | Object | Not implemented | no | Recipient.AddressEntry, GetExchangeUser. |
| Stores / Store | Object | Not implemented | no | No stores. |

## Known differences

- Items are kept in memory; saving, sending, displaying, Items (Count, Item, Find, For Each) and Recipient.Resolve go through the host IHostOutlookHostService. There is no default: without a registered host service these members raise an error. WindowsHostOutlookHostService (Skrypton.Windows) uses the installed Outlook.
- Items read back from folders carry only a fixed set of properties (mail: Subject, To, CC, BCC, Body, HTMLBody, SentOnBehalfOfName; appointment and contact: the properties listed above).
- Folder names are English, not the mailbox language.
- Close with olPromptForSave discards: there is nobody to ask.
- Application and item events are not raised.
