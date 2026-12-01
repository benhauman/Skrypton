# Word.Application - coverage

**Microsoft documentation:** [Word object model reference](https://learn.microsoft.com/en-us/office/vba/api/overview/word/object-model)
**Implementation:** `src/Skrypton/RuntimeSupport/Components/WordApplication` (ScriptonWordApplication.cs, ScriptonWordprocessingDocument.cs - WordprocessingML read and written with ScriptonOpenXmlPackage (zip) and XLinq, no Word and no OfficeOpenXml)
**Parity tests:** `tests/Skrypton.Tests/VbsResources/ComParity_WordApplication.vbs` (expected output captured with cscript and the real COM component)

## Summary

| Members (MSDN) | Implemented | Partial | Not implemented | Not applicable | Coverage |
|---|---|---|---|---|---|
| 903 | 38 | 5 | 860 | 0 | 4.5% |

Coverage = (implemented + partial / 2) / (members - not applicable). Basis: the objects that the implementation provides (Application, Documents, Document, Tables, Table, Rows, Row, Cells, Cell, Bookmarks, Bookmark, Range) with all members (properties, methods, events) that the learn.microsoft.com Word VBA page of each object lists (for Documents, Tables, Row, Cell the pages have no member list: the members of the documentation table of contents are used), plus one row per commonly used object that is not provided at all.

## Application object

| Member | Kind | Status | Parity test | Notes |
|---|---|---|---|---|
| Name | Property | Implemented | yes | Default member, "Microsoft Word". |
| Caption | Property | Implemented | yes | Kept; there is no window. |
| Visible | Property | Implemented | yes | Kept (False); nothing is shown. |
| Documents | Property | Implemented | yes |  |
| ActiveDocument | Property | Implemented | yes | The last opened / added document still open; error 4248 if none. |
| Quit | Method | Implemented | yes | Closes all documents; saves only if SaveChanges is wdSaveChanges (-1), there is no prompt. OriginalFormat, RouteDocument ignored. |
| Other properties (116) | Property | Not implemented | no | ActiveEncryptionSession, ActivePrinter, ActiveProtectedViewWindow, ActiveWindow, AddIns, Application, ArbitraryXMLSupportAvailable, Assistance, AutoCaptions, AutoCorrect, AutoCorrectEmail, AutomationSecurity, BackgroundPrintingStatus, BackgroundSavingStatus, Bibliography, BrowseExtraFileTypes, Browser, Build, CapsLock, CaptionLabels, ChartDataPointTrack, CheckLanguage, COMAddIns, CommandBars, Creator, CustomDictionaries, CustomizationContext, DefaultLegalBlackline, DefaultSaveFormat, DefaultTableSeparator, Dialogs, DisplayAlerts, DisplayAutoCompleteTips, DisplayDocumentInformationPanel, DisplayRecentFiles, DisplayScreenTips, DisplayScrollBars, DontResetInsertionPointProperties, EmailOptions, EmailTemplate, EnableCancelKey, FeatureInstall, FileConverters, FileDialog, FileValidation, FindKey, FocusInMailHeader, FontNames, HangulHanjaDictionaries, Height, International, IsObjectValid, IsSandboxed, KeyBindings, KeysBoundTo, LandscapeFontNames, Language, Languages, LanguageSettings, Left, ListGalleries, MacroContainer, MailingLabel, MailMessage, MailSystem, MAPIAvailable, MathCoprocessorAvailable, MouseAvailable, NewDocument, NormalTemplate, NumLock, OMathAutoCorrect, OpenAttachmentsInFullScreen, Options, Parent, Path, PathSeparator, PickerDialog, PortraitFontNames, PrintPreview, ProtectedViewWindows, RecentFiles, RestrictLinkedStyles, ScreenUpdating, Selection, SensitivityLabelPolicy, ShowAnimation, ShowStartupDialog, ShowStylePreviews, ShowVisualBasicEditor, SmartArtColors, SmartArtLayouts, SmartArtQuickStyles, SpecialMode, StartupPath, StatusBar, SynonymInfo, System, TaskPanes, Tasks, Templates, Top, UndoRecord, UsableHeight, UsableWidth, UserAddress, UserControl, UserInitials, UserName, VBE, Version, Width, Windows, WindowState, WordBasic, XMLNamespaces |
| Other methods (63) | Method | Not implemented | no | Activate, AddAddress, AutomaticChange, BuildKeyCode, CentimetersToPoints, ChangeFileOpenDirectory, CheckGrammar, CheckSpelling, CleanString, CompareDocuments, DDEExecute, DDEInitiate, DDEPoke, DDERequest, DDETerminate, DDETerminateAll, DefaultWebOptions, GetAddress, GetDefaultTheme, GetSpellingSuggestions, GoBack, GoForward, Help, HelpTool, InchesToPoints, Keyboard, KeyboardBidi, KeyboardLatin, KeyString, LinesToPoints, ListCommands, LoadMasterList, LookupNameProperties, MergeDocuments, MillimetersToPoints, Move, NewWindow, NextLetter, OnTime, OrganizerCopy, OrganizerDelete, OrganizerRename, PicasToPoints, PixelsToPoints, PointsToCentimeters, PointsToInches, PointsToLines, PointsToMillimeters, PointsToPicas, PointsToPixels, PrintOut, ProductCode, PutFocusInMailHeader, Repeat, ResetIgnoreAll, Resize, Run, ScreenRefresh, SetDefaultTheme, ShowClipboard, ShowMe, SubstituteFont, ToggleKeyboard |
| Other events (34) | Event | Not implemented | no | DocumentBeforeClose, DocumentBeforePrint, DocumentBeforeSave, DocumentChange, DocumentOpen, DocumentSync, EPostageInsert, EPostageInsertEx, EPostagePropertyDialog, MailMergeAfterMerge, MailMergeAfterRecordMerge, MailMergeBeforeMerge, MailMergeBeforeRecordMerge, MailMergeDataSourceLoad, MailMergeDataSourceValidate, MailMergeDataSourceValidate2, MailMergeWizardSendToCustom, MailMergeWizardStateChange, NewDocument, ProtectedViewWindowActivate, ProtectedViewWindowBeforeClose, ProtectedViewWindowBeforeEdit, ProtectedViewWindowDeactivate, ProtectedViewWindowOpen, ProtectedViewWindowSize, Quit, WindowActivate, WindowBeforeDoubleClick, WindowBeforeRightClick, WindowDeactivate, WindowSelectionChange, WindowSize, XMLSelectionChange, XMLValidationError |

## Documents object

| Member | Kind | Status | Parity test | Notes |
|---|---|---|---|---|
| Count | Property | Implemented | yes |  |
| Item | Method | Implemented | yes | Default member; index or name / full name. Error 5941 if missing. |
| Add | Method | Partial | yes | Empty document or a copy of Template; NewTemplate, DocumentType, Visible ignored. |
| Open | Method | Partial | yes | Only .docx (WordprocessingML); ReadOnly, passwords, Format, Encoding, Revert ignored. A document already open is returned. |
| Other properties (3) | Property | Not implemented | no | Application, Creator, Parent |
| Other methods (6) | Method | Not implemented | no | AddBlogDocument, CanCheckOut, CheckOut, Close, OpenNoRepairDialog, Save |

## Document object

| Member | Kind | Status | Parity test | Notes |
|---|---|---|---|---|
| Name | Property | Implemented | yes | Default member; "DocumentN" for a new document. |
| FullName | Property | Implemented | yes |  |
| Path | Property | Implemented | yes |  |
| Saved | Property | Implemented | yes |  |
| Tables | Property | Implemented | yes |  |
| Bookmarks | Property | Implemented | yes |  |
| Content | Property | Implemented | yes | Range of the whole document (text only). |
| Save | Method | Implemented | no | A never saved document raises an error instead of the Save As dialog. |
| SaveAs2 | Method | Partial | no | Always saved as .docx; FileFormat, LockComments, Password and later parameters ignored. SaveAs (hidden, same behaviour) is also provided and used by the parity test. |
| Close | Method | Implemented | yes | Saves only if SaveChanges is wdSaveChanges (-1); no prompt. |
| Other properties (182) | Property | Not implemented | no | ActiveTheme, ActiveThemeDisplayName, ActiveWindow, ActiveWritingStyle, Application, AttachedTemplate, AutoFormatOverride, AutoHyphenation, Background, Bibliography, Broadcast, BuiltInDocumentProperties, Characters, ChartDataPointTrack, ClickAndTypeParagraphStyle, CoAuthoring, CodeName, CommandBars, Comments, Compatibility, CompatibilityMode, ConsecutiveHyphensLimit, Container, ContentControls, ContentTypeProperties, Creator, CurrentRsid, CustomDocumentProperties, CustomXMLParts, DefaultTableStyle, DefaultTabStop, DefaultTargetFrame, DisableFeatures, DisableFeaturesIntroducedAfter, DocumentInspectors, DocumentLibraryVersions, DocumentTheme, DoNotEmbedSystemFonts, Email, EmbedLinguisticData, EmbedTrueTypeFonts, EncryptionProvider, Endnotes, EnforceStyle, Envelope, FarEastLineBreakLanguage, FarEastLineBreakLevel, Fields, Final, Footnotes, FormattingShowClear, FormattingShowFilter, FormattingShowFont, FormattingShowNextLevel, FormattingShowNumbering, FormattingShowParagraph, FormattingShowUserStyleName, FormFields, FormsDesign, Frames, Frameset, GrammarChecked, GrammaticalErrors, GridDistanceHorizontal, GridDistanceVertical, GridOriginFromMargin, GridOriginHorizontal, GridOriginVertical, GridSpaceBetweenHorizontalLines, GridSpaceBetweenVerticalLines, HasPassword, HasVBProject, HTMLDivisions, Hyperlinks, HyphenateCaps, HyphenationZone, Indexes, InlineShapes, IsInAutosave, IsMasterDocument, IsSubdocument, JustificationMode, KerningByAlgorithm, Kind, LanguageDetected, ListParagraphs, Lists, ListTemplates, LockQuickStyleSet, LockTheme, MailEnvelope, MailMerge, NoLineBreakAfter, NoLineBreakBefore, OMathBreakBin, OMathBreakSub, OMathFontName, OMathIntSubSupLim, OMathJc, OMathLeftMargin, OMathNarySupSubLim, OMathRightMargin, OMaths, OMathSmallFrac, OMathWrap, OpenEncoding, OptimizeForWord97, OriginalDocumentTitle, PageSetup, Paragraphs, Parent, Password, PasswordEncryptionAlgorithm, PasswordEncryptionFileProperties, PasswordEncryptionKeyLength, PasswordEncryptionProvider, Permission, PrintFormsData, PrintPostScriptOverText, PrintRevisions, ProtectionType, ReadabilityStatistics, ReadingLayoutSizeX, ReadingLayoutSizeY, ReadingModeLayoutFrozen, ReadOnly, ReadOnlyRecommended, RemoveDateAndTime, RemovePersonalInformation, Research, RevisedDocumentTitle, Revisions, SaveEncoding, SaveFormat, SaveFormsData, SaveSubsetFonts, Scripts, Sections, SensitivityLabel, Sentences, ServerPolicy, Shapes, ShowGrammaticalErrors, ShowSpellingErrors, Signatures, SmartDocument, SnapToGrid, SnapToShapes, SpellingChecked, SpellingErrors, StoryRanges, Styles, StyleSheets, StyleSortMethod, Subdocuments, Sync, TablesOfAuthorities, TablesOfAuthoritiesCategories, TablesOfContents, TablesOfFigures, TextEncoding, TextLineEnding, TrackFormatting, TrackMoves, TrackRevisions, Type, UpdateStylesOnOpen, UseMathDefaults, UserControl, Variables, VBASigned, VBProject, WebOptions, Windows, WordOpenXML, Words, WritePassword, WriteReserved, XMLSaveThroughXSLT, XMLSchemaReferences, XMLShowAdvancedErrors, XMLUseXSLTWhenSaving |
| Other methods (94) | Method | Not implemented | no | AcceptAllRevisions, AcceptAllRevisionsShown, Activate, AddToFavorites, ApplyDocumentTheme, ApplyQuickStyleSet2, ApplyTheme, AutoFormat, CanCheckin, CheckConsistency, CheckGrammar, CheckIn, CheckInWithVersion, CheckSpelling, ClosePrintPreview, Compare, ComputeStatistics, Convert, ConvertAutoHyphens, ConvertNumbersToText, ConvertVietDoc, CopyStylesFromTemplate, CountNumberedItems, CreateLetterContent, DataForm, DeleteAllComments, DeleteAllCommentsShown, DeleteAllEditableRanges, DeleteAllInkAnnotations, DetectLanguage, DowngradeDocument, EndReview, ExportAsFixedFormat, ExportAsFixedFormat2, ExportAsFixedFormat3, FitToPages, FollowHyperlink, FreezeLayout, GetCrossReferenceItems, GetLetterContent, GetWorkflowTasks, GetWorkflowTemplates, GoTo, LockServerFile, MakeCompatibilityDefault, ManualHyphenation, Merge, Post, PresentIt, PrintOut, PrintPreview, Protect, Range, Redo, RejectAllRevisions, RejectAllRevisionsShown, Reload, ReloadAs, RemoveDocumentInformation, RemoveLockedStyles, RemoveNumbers, RemoveTheme, Repaginate, ReplyWithChanges, ResetFormFields, ReturnToLastReadPosition, RunAutoMacro, RunLetterWizard, SaveAsQuickStyleSet, Select, SelectAllEditableRanges, SelectContentControlsByTag, SelectContentControlsByTitle, SelectLinkedControls, SelectNodes, SelectSingleNode, SelectUnlinkedControls, SendFax, SendFaxOverInternet, SendForReview, SendMail, SetCompatibilityMode, SetDefaultTableStyle, SetLetterContent, SetPasswordEncryptionOptions, ToggleFormsDesign, TransformDocument, Undo, UndoClear, Unprotect, UpdateStyles, ViewCode, ViewPropertyBrowser, WebPagePreview |
| Other events (13) | Event | Not implemented | no | BuildingBlockInsert, Close, ContentControlAfterAdd, ContentControlBeforeContentUpdate, ContentControlBeforeDelete, ContentControlBeforeStoreUpdate, ContentControlOnEnter, ContentControlOnExit, New, Open, Sync, XMLAfterInsert, XMLBeforeDelete |

## Tables object

| Member | Kind | Status | Parity test | Notes |
|---|---|---|---|---|
| Count | Property | Implemented | yes |  |
| Item | Method | Implemented | yes | Default member; index only. |
| Add | Method | Partial | yes | Range must be Document.Content and the table replaces the whole content; DefaultTableBehavior, AutoFitBehavior ignored. |
| Other properties (4) | Property | Not implemented | no | Application, Creator, NestingLevel, Parent |

## Table object

| Member | Kind | Status | Parity test | Notes |
|---|---|---|---|---|
| Rows | Property | Implemented | yes |  |
| Cell | Method | Implemented | yes | 1-based; error 5941 if missing. |
| Other properties (30) | Property | Not implemented | no | AllowAutoFit, Application, ApplyStyleColumnBands, ApplyStyleFirstColumn, ApplyStyleHeadingRows, ApplyStyleLastColumn, ApplyStyleLastRow, ApplyStyleRowBands, AutoFormatType, Borders, BottomPadding, Columns, Creator, Descr, ID, LeftPadding, NestingLevel, Parent, PreferredWidth, PreferredWidthType, Range, RightPadding, Shading, Spacing, Style, TableDirection, Tables, Title, TopPadding, Uniform |
| Other methods (11) | Method | Not implemented | no | ApplyStyleDirectFormatting, AutoFitBehavior, AutoFormat, ConvertToText, Delete, Select, Sort, SortAscending, SortDescending, Split, UpdateAutoFormat |

## Rows object

| Member | Kind | Status | Parity test | Notes |
|---|---|---|---|---|
| Count | Property | Implemented | yes |  |
| Item | Method | Implemented | yes | Default member. |
| Add | Method | Implemented | yes | Copies the format of the row it is added before (or the last row), without text. |
| Other properties (26) | Property | Not implemented | no | Alignment, AllowBreakAcrossPages, AllowOverlap, Application, Borders, Creator, DistanceBottom, DistanceLeft, DistanceRight, DistanceTop, First, HeadingFormat, Height, HeightRule, HorizontalPosition, Last, LeftIndent, NestingLevel, Parent, RelativeHorizontalPosition, RelativeVerticalPosition, Shading, SpaceBetweenColumns, TableDirection, VerticalPosition, WrapAroundText |
| Other methods (6) | Method | Not implemented | no | ConvertToText, Delete, DistributeHeight, Select, SetHeight, SetLeftIndent |

## Row object

| Member | Kind | Status | Parity test | Notes |
|---|---|---|---|---|
| Cells | Property | Implemented | yes |  |
| Index | Property | Implemented | yes |  |
| Other properties (19) | Property | Not implemented | no | Alignment, AllowBreakAcrossPages, Application, Borders, Creator, HeadingFormat, Height, HeightRule, ID, IsFirst, IsLast, LeftIndent, NestingLevel, Next, Parent, Previous, Range, Shading, SpaceBetweenColumns |
| Other methods (5) | Method | Not implemented | no | ConvertToText, Delete, Select, SetHeight, SetLeftIndent |

## Cells object

| Member | Kind | Status | Parity test | Notes |
|---|---|---|---|---|
| Count | Property | Implemented | yes |  |
| Item | Method | Implemented | yes | Default member. |
| Other properties (12) | Property | Not implemented | no | Application, Borders, Creator, Height, HeightRule, NestingLevel, Parent, PreferredWidth, PreferredWidthType, Shading, VerticalAlignment, Width |
| Other methods (9) | Method | Not implemented | no | Add, AutoFit, Delete, DistributeHeight, DistributeWidth, Merge, SetHeight, SetWidth, Split |

## Cell object

| Member | Kind | Status | Parity test | Notes |
|---|---|---|---|---|
| Range | Property | Implemented | yes | cell.Range = "text" sets the text (as with Word). |
| RowIndex | Property | Implemented | yes |  |
| ColumnIndex | Property | Implemented | yes |  |
| Other properties (24) | Property | Not implemented | no | Application, Borders, BottomPadding, Column, Creator, FitText, Height, HeightRule, ID, LeftPadding, NestingLevel, Next, Parent, PreferredWidth, PreferredWidthType, Previous, RightPadding, Row, Shading, Tables, TopPadding, VerticalAlignment, Width, WordWrap |
| Other methods (8) | Method | Not implemented | no | AutoSum, Delete, Formula, Merge, Select, SetHeight, SetWidth, Split |

## Bookmarks object

| Member | Kind | Status | Parity test | Notes |
|---|---|---|---|---|
| Count | Property | Implemented | yes |  |
| Item | Method | Implemented | yes | Default member; index (name order) or name, case-insensitive. |
| Exists | Method | Implemented | yes |  |
| Add | Method | Partial | yes | Range can only be a cell, a bookmark or the whole document. |
| Other properties (5) | Property | Not implemented | no | Application, Creator, DefaultSorting, Parent, ShowHidden |

## Bookmark object

| Member | Kind | Status | Parity test | Notes |
|---|---|---|---|---|
| Name | Property | Implemented | yes | Default member. |
| Range | Property | Implemented | yes |  |
| Delete | Method | Implemented | no |  |
| Other properties (8) | Property | Not implemented | no | Application, Column, Creator, Empty, End, Parent, Start, StoryType |
| Other methods (2) | Method | Not implemented | no | Copy, Select |

## Range object

| Member | Kind | Status | Parity test | Notes |
|---|---|---|---|---|
| Text | Property | Implemented | yes | Default member; the range is the whole document, a cell or a bookmark. Null raises Type mismatch (13). |
| Other properties (95) | Property | Not implemented | no | Application, Bold, BoldBi, BookmarkID, Bookmarks, Borders, Case, Cells, Characters, CharacterStyle, CharacterWidth, Columns, CombineCharacters, Comments, Conflicts, ContentControls, Creator, DisableCharacterSpaceGrid, Document, Duplicate, Editors, EmphasisMark, End, EndnoteOptions, Endnotes, EnhMetaFileBits, Fields, Find, FitTextWidth, Font, FootnoteOptions, Footnotes, FormattedText, FormFields, Frames, GrammarChecked, GrammaticalErrors, HighlightColorIndex, HorizontalInVertical, HTMLDivisions, Hyperlinks, ID, Information, InlineShapes, IsEndOfRowMark, Italic, ItalicBi, Kana, LanguageDetected, LanguageID, LanguageIDFarEast, LanguageIDOther, ListFormat, ListParagraphs, ListStyle, Locks, NextStoryRange, NoProofing, OMaths, Orientation, PageSetup, ParagraphFormat, Paragraphs, ParagraphStyle, Parent, ParentContentControl, PreviousBookmarkID, ReadabilityStatistics, Revisions, Rows, Scripts, Sections, Sentences, Shading, ShapeRange, ShowAll, SpellingChecked, SpellingErrors, Start, StoryLength, StoryType, Style, Subdocuments, SynonymInfo, Tables, TableStyle, TextRetrievalMode, TextVisibleOnScreen, TopLevelTables, TwoLinesInOne, Underline, Updates, WordOpenXML, Words, XML |
| Other methods (77) | Method | Not implemented | no | AutoFormat, Calculate, CheckGrammar, CheckSpelling, CheckSynonyms, Collapse, ComputeStatistics, ConvertHangulAndHanja, ConvertToTable, Copy, CopyAsPicture, Cut, Delete, DetectLanguage, EndOf, Expand, ExportAsFixedFormat, ExportAsFixedFormat2, ExportAsFixedFormat3, ExportFragment, GetSpellingSuggestions, GoTo, GoToEditableRange, GoToNext, GoToPrevious, ImportFragment, InRange, InsertAfter, InsertAlignmentTab, InsertAutoText, InsertBefore, InsertBreak, InsertCaption, InsertCrossReference, InsertDatabase, InsertDateTime, InsertFile, InsertParagraph, InsertParagraphAfter, InsertParagraphBefore, InsertSymbol, InsertXML, InStory, IsEqual, LookupNameProperties, ModifyEnclosure, Move, MoveEnd, MoveEndUntil, MoveEndWhile, MoveStart, MoveStartUntil, MoveStartWhile, MoveUntil, MoveWhile, Next, NextSubdocument, Paste, PasteAndFormat, PasteAppendTable, PasteAsNestedTable, PasteExcelTable, PasteSpecial, PhoneticGuide, Previous, PreviousSubdocument, Relocate, Select, SetListLevel, SetRange, Sort, SortAscending, SortByHeadings, SortDescending, StartOf, TCSCConverter, WholeStory |

## Objects not provided

| Member | Kind | Status | Parity test | Notes |
|---|---|---|---|---|
| Selection | Object | Not implemented | no | Application.Selection, TypeText, MoveDown etc. |
| Paragraphs / Paragraph | Object | Not implemented | no | Document.Paragraphs is not provided. |
| InlineShapes / Shapes | Object | Not implemented | no | Pictures and shapes. |
| Fields / Field | Object | Not implemented | no | Field codes, Update. |
| Sections / HeadersFooters | Object | Not implemented | no | Headers and footers. |
| Find / Replacement | Object | Not implemented | no | Range.Find and Selection.Find (find and replace). |
| MailMerge | Object | Not implemented | no | Document.MailMerge. |
| Windows / Window | Object | Not implemented | no | No windows. |

## Known differences

- No Word process: documents are read and written as WordprocessingML (.docx); other formats (.doc, .rtf, .pdf) are not supported, SaveAs always writes .docx.
- There is no UI: Visible and Caption are only kept, no prompts are shown (Close / Quit save only with wdSaveChanges), Save of a never saved document raises an error.
- A Range is only the whole document (Content), a table cell or a bookmark; it has only Text. Tables.Add replaces the whole document content.
- Files go through the host IHostFileSystemHostService (the process file system if none is registered).
- Application events (WScript.CreateObject with a prefix) are not raised.
