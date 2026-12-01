# Excel.Application - coverage

**Microsoft documentation:** [Excel object model reference](https://learn.microsoft.com/en-us/office/vba/api/overview/excel/object-model)
**Implementation:** `src/Skrypton/RuntimeSupport/Components/ExcelApplication` (ScriptonExcelApplication.cs, ScriptonSpreadsheetDocument.cs - SpreadsheetML read and written with ScriptonOpenXmlPackage (zip) and XLinq, no Excel and no OfficeOpenXml)
**Parity tests:** `tests/Skrypton.Tests/VbsResources/ComParity_ExcelApplication.vbs` (expected output captured with cscript and the real COM component)

## Summary

| Members (MSDN) | Implemented | Partial | Not implemented | Not applicable | Coverage |
|---|---|---|---|---|---|
| 890 | 53 | 11 | 826 | 0 | 6.6% |

Coverage = (implemented + partial / 2) / (members - not applicable). Basis: the objects that the implementation provides (Application, Workbooks, Workbook, Sheets, Worksheets, Worksheet, Range, Font) with all members (properties, methods, events) that the learn.microsoft.com Excel VBA page of each object lists, plus one row per commonly used object that is not provided at all. Workbook.Worksheets and Workbook.Sheets return the same collection, so Sheets and Worksheets have the same status.

## Application object

| Member | Kind | Status | Parity test | Notes |
|---|---|---|---|---|
| Name | Property | Implemented | yes | Default member, "Microsoft Excel". |
| Version | Property | Implemented | no | "16.0". |
| Visible | Property | Implemented | yes | Kept; there is no window. |
| DisplayAlerts | Property | Implemented | yes | Kept; no alerts are ever shown. |
| ScreenUpdating | Property | Implemented | no | Kept; no effect. |
| Workbooks | Property | Implemented | yes |  |
| ActiveWorkbook | Property | Implemented | yes | Nothing if no workbook is open. |
| ActiveSheet | Property | Implemented | yes | Nothing if no workbook is open. |
| Cells | Property | Implemented | yes | Of the active sheet; error 91 if none. |
| Range | Property | Implemented | yes | Of the active sheet. |
| Columns | Property | Implemented | yes | Of the active sheet. |
| Rows | Property | Implemented | no | Of the active sheet. |
| Quit | Method | Implemented | yes | Closes all workbooks without saving (no prompt). |
| Other properties (198) | Property | Not implemented | no | ActiveCell, ActiveChart, ActiveEncryptionSession, ActivePrinter, ActiveProtectedViewWindow, ActiveWindow, AddIns, AddIns2, AlertBeforeOverwriting, AltStartupPath, AlwaysUseClearType, Application, ArbitraryXMLSupportAvailable, AskToUpdateLinks, Assistance, AutoCorrect, AutoFormatAsYouTypeReplaceHyperlinks, AutomationSecurity, AutoPercentEntry, AutoRecover, Build, CalculateBeforeSave, Calculation, CalculationInterruptKey, CalculationState, CalculationVersion, Caller, CanPlaySounds, CanRecordSounds, Caption, CellDragAndDrop, ChartDataPointTrack, Charts, ClipboardFormats, ClusterConnector, COMAddIns, CommandBars, CommandUnderlines, ConstrainNumeric, ControlCharacters, CopyObjectsWithCells, Creator, Cursor, CursorMovement, CustomListCount, CutCopyMode, DataEntryMode, DDEAppReturnCode, DecimalSeparator, DefaultFilePath, DefaultSaveFormat, DefaultSheetDirection, DefaultWebOptions, DeferAsyncQueries, Dialogs, DisplayClipboardWindow, DisplayCommentIndicator, DisplayDocumentActionTaskPane, DisplayDocumentInformationPanel, DisplayExcel4Menus, DisplayFormulaAutoComplete, DisplayFormulaBar, DisplayFullScreen, DisplayFunctionToolTips, DisplayInsertOptions, DisplayNoteIndicator, DisplayPasteOptions, DisplayRecentFiles, DisplayScrollBars, DisplayStatusBar, EditDirectlyInCell, EnableAnimations, EnableAutoComplete, EnableCancelKey, EnableCheckFileExtensions, EnableEvents, EnableLargeOperationAlert, EnableLivePreview, EnableMacroAnimations, EnableSound, ErrorCheckingOptions, Excel4IntlMacroSheets, Excel4MacroSheets, ExtendList, FeatureInstall, FileConverters, FileDialog, FileExportConverters, FileValidation, FileValidationPivot, FindFormat, FixedDecimal, FixedDecimalPlaces, FlashFill, FlashFillMode, FormulaBarHeight, GenerateGetPivotData, GenerateTableRefs, Height, HighQualityModeForGraphics, Hinstance, HinstancePtr, Hwnd, IgnoreRemoteRequests, Interactive, International, IsSandboxed, Iteration, LanguageSettings, LargeOperationCellThousandCount, Left, LibraryPath, MailSession, MailSystem, MapPaperSize, MathCoprocessorAvailable, MaxChange, MaxIterations, MeasurementUnit, MergeInstances, MouseAvailable, MoveAfterReturn, MoveAfterReturnDirection, MultiThreadedCalculation, Names, NetworkTemplatesPath, NewWorkbook, ODBCErrors, ODBCTimeout, OLEDBErrors, OnWindow, OperatingSystem, OrganizationName, Parent, Path, PathSeparator, PivotTableSelection, PreviousSelections, PrintCommunication, ProductCode, PromptForSummaryInfo, ProtectedViewWindows, QuickAnalysis, Ready, RecentFiles, RecordRelative, ReferenceStyle, RegisteredFunctions, ReplaceFormat, RollZoom, RTD, Selection, SensitivityLabelPolicy, Sheets, SheetsInNewWorkbook, ShowChartTipNames, ShowChartTipValues, ShowDevTools, ShowMenuFloaties, ShowQuickAnalysis, ShowSelectionFloaties, ShowStartupDialog, ShowToolTips, SmartArtColors, SmartArtLayouts, SmartArtQuickStyles, Speech, SpellingOptions, StandardFont, StandardFontSize, StartupPath, StatusBar, TemplatesPath, ThisCell, ThisWorkbook, ThousandsSeparator, Top, TransitionMenuKey, TransitionMenuKeyAction, TransitionNavigKeys, UsableHeight, UsableWidth, UseClusterConnector, UsedObjects, UserControl, UserLibraryPath, UserName, UseSystemSeparators, Value, VBE, WarnOnFunctionNameConflict, Watches, Width, Windows, WindowsForPens, WindowState, WorksheetFunction, Worksheets |
| Other methods (49) | Method | Not implemented | no | ActivateMicrosoftApp, AddCustomList, Calculate, CalculateFull, CalculateFullRebuild, CalculateUntilAsyncQueriesDone, CentimetersToPoints, CheckAbort, CheckSpelling, ConvertFormula, DDEExecute, DDEInitiate, DDEPoke, DDERequest, DDETerminate, DeleteCustomList, DisplayXMLSourcePane, DoubleClick, Evaluate, ExecuteExcel4Macro, FindFile, GetCustomListContents, GetCustomListNum, GetOpenFilename, GetPhonetic, GetSaveAsFilename, Goto, Help, InchesToPoints, InputBox, Intersect, MacroOptions, MailLogoff, MailLogon, NextLetter, OnKey, OnRepeat, OnTime, OnUndo, RecordMacro, RegisterXLL, Repeat, Run, SendKeys, SharePointVersion, Undo, Union, Volatile, Wait |
| Other events (47) | Event | Not implemented | no | AfterCalculate, NewWorkbook, ProtectedViewWindowActivate, ProtectedViewWindowBeforeClose, ProtectedViewWindowBeforeEdit, ProtectedViewWindowDeactivate, ProtectedViewWindowOpen, ProtectedViewWindowResize, SheetActivate, SheetBeforeDelete, SheetBeforeDoubleClick, SheetBeforeRightClick, SheetCalculate, SheetChange, SheetDeactivate, SheetFollowHyperlink, SheetLensGalleryRenderComplete, SheetPivotTableAfterValueChange, SheetPivotTableBeforeAllocateChanges, SheetPivotTableBeforeCommitChanges, SheetPivotTableBeforeDiscardChanges, SheetPivotTableUpdate, SheetSelectionChange, SheetTableUpdate, WindowActivate, WindowDeactivate, WindowResize, WorkbookActivate, WorkbookAddinInstall, WorkbookAddinUninstall, WorkbookAfterSave, WorkbookAfterXmlExport, WorkbookAfterXmlImport, WorkbookBeforeClose, WorkbookBeforePrint, WorkbookBeforeSave, WorkbookBeforeXmlExport, WorkbookBeforeXmlImport, WorkbookDeactivate, WorkbookModelChange, WorkbookNewChart, WorkbookNewSheet, WorkbookOpen, WorkbookPivotTableCloseConnection, WorkbookPivotTableOpenConnection, WorkbookRowsetComplete, WorkbookSync |

## Workbooks object

| Member | Kind | Status | Parity test | Notes |
|---|---|---|---|---|
| Count | Property | Implemented | yes |  |
| Item | Property | Implemented | yes | Default member; index or name. Error 9 if missing. |
| Add | Method | Partial | yes | New workbook with one sheet or a copy of the template file; XlWBATemplate constants (chart sheet etc.) give a plain workbook. |
| Open | Method | Partial | yes | Only .xlsx (SpreadsheetML); UpdateLinks, ReadOnly, Format, passwords, Delimiter and the other parameters ignored. A workbook already open is returned. |
| Other properties (3) | Property | Not implemented | no | Application, Creator, Parent |
| Other methods (6) | Method | Not implemented | no | CanCheckOut, CheckOut, Close, OpenDatabase, OpenText, OpenXML |

## Workbook object

| Member | Kind | Status | Parity test | Notes |
|---|---|---|---|---|
| Name | Property | Implemented | yes | "BookN" for a new workbook. |
| FullName | Property | Implemented | yes |  |
| Path | Property | Implemented | yes |  |
| Saved | Property | Implemented | yes |  |
| Worksheets | Property | Implemented | yes | TypeName "Sheets" (as with Excel). |
| Sheets | Property | Implemented | yes | Worksheets only (no chart sheets). |
| ActiveSheet | Property | Implemented | no |  |
| Activate | Method | Implemented | no |  |
| Save | Method | Implemented | no | A never saved workbook raises an error instead of the Save As dialog. |
| SaveAs | Method | Partial | yes | Always saved as .xlsx; FileFormat, Password, WriteResPassword, ReadOnlyRecommended, CreateBackup and later parameters ignored. |
| Close | Method | Implemented | yes | Saves only if SaveChanges is True (to Filename if given); no prompt. RouteWorkbook ignored. |
| Other properties (110) | Property | Not implemented | no | AccuracyVersion, ActiveChart, ActiveSlicer, Application, AutoSaveOn, AutoUpdateFrequency, AutoUpdateSaveChanges, BuiltinDocumentProperties, CalculationVersion, CaseSensitive, ChangeHistoryDuration, ChartDataPointTrack, Charts, CheckCompatibility, CodeName, Colors, CommandBars, ConflictResolution, Connections, ConnectionsDisabled, Container, ContentTypeProperties, CreateBackup, Creator, CustomDocumentProperties, CustomViews, CustomXMLParts, Date1904, DefaultPivotTableStyle, DefaultSlicerStyle, DefaultTableStyle, DefaultTimelineStyle, DisplayDrawingObjects, DisplayInkComments, DocumentInspectors, DocumentLibraryVersions, DoNotPromptForConvert, EnableAutoRecover, EncryptionProvider, EnvelopeVisible, Excel4IntlMacroSheets, Excel4MacroSheets, Excel8CompatibilityMode, FileFormat, Final, ForceFullCalculation, FullNameURLEncoded, HasPassword, HasVBProject, HighlightChangesOnScreen, IconSets, InactiveListBorderVisible, IsAddin, IsInplace, KeepChangeHistory, ListChangesOnNewSheet, Mailer, Model, MultiUserEditing, Names, Parent, Password, PasswordEncryptionAlgorithm, PasswordEncryptionFileProperties, PasswordEncryptionKeyLength, PasswordEncryptionProvider, Permission, PersonalViewListSettings, PersonalViewPrintSettings, PivotTables, PrecisionAsDisplayed, ProtectStructure, ProtectWindows, PublishObjects, Queries, ReadOnly, ReadOnlyRecommended, RemovePersonalInformation, Research, RevisionNumber, SaveLinkValues, SensitivityLabel, ServerPolicy, ServerViewableItems, SharedWorkspace, ShowConflictHistory, ShowPivotChartActiveFields, ShowPivotTableFieldList, Signatures, SlicerCaches, SmartDocument, Styles, Sync, TableStyles, TemplateRemoveExtData, Theme, UpdateLinks, UpdateRemoteReferences, UserStatus, UseWholeCellCriteria, UseWildcards, VBASigned, VBProject, WebOptions, Windows, WritePassword, WriteReserved, WriteReservedBy, XmlMaps, XmlNamespaces |
| Other methods (61) | Method | Not implemented | no | AcceptAllChanges, AddToFavorites, ApplyTheme, BreakLink, CanCheckIn, ChangeFileAccess, ChangeLink, CheckIn, CheckInWithVersion, ConvertComments, CreateForecastSheet, DeleteNumberFormat, EnableConnections, EndReview, ExclusiveAccess, ExportAsFixedFormat, FollowHyperlink, ForwardMailer, GetWorkflowTasks, GetWorkflowTemplates, HighlightChangesOptions, LinkInfo, LinkSources, LockServerFile, MergeWorkbook, NewWindow, OpenLinks, PivotCaches, Post, PrintOut, PrintPreview, Protect, ProtectSharing, PublishToDocs, PurgeChangeHistoryNow, RefreshAll, RejectAllChanges, ReloadAs, RemoveDocumentInformation, RemoveUser, Reply, ReplyAll, ReplyWithChanges, ResetColors, RunAutoMacros, SaveAsXMLData, SaveCopyAs, SendFaxOverInternet, SendForReview, SendMail, SendMailer, SetLinkOnData, SetPasswordEncryptionOptions, ToggleFormsDesign, Unprotect, UnprotectSharing, UpdateFromFile, UpdateLink, WebPagePreview, XmlImport, XmlImportXml |
| Other events (42) | Event | Not implemented | no | Activate, AddinInstall, AddinUninstall, AfterRemoteChange, AfterSave, AfterXmlExport, AfterXmlImport, BeforeClose, BeforePrint, BeforeRemoteChange, BeforeSave, BeforeXmlExport, BeforeXmlImport, Deactivate, ModelChange, NewChart, NewSheet, Open, PivotTableCloseConnection, PivotTableOpenConnection, RowsetComplete, SheetActivate, SheetBeforeDelete, SheetBeforeDoubleClick, SheetBeforeRightClick, SheetCalculate, SheetChange, SheetDeactivate, SheetFollowHyperlink, SheetLensGalleryRenderComplete, SheetPivotTableAfterValueChange, SheetPivotTableBeforeAllocateChanges, SheetPivotTableBeforeCommitChanges, SheetPivotTableBeforeDiscardChanges, SheetPivotTableChangeSync, SheetPivotTableUpdate, SheetSelectionChange, SheetTableUpdate, Sync, WindowActivate, WindowDeactivate, WindowResize |

## Sheets object

| Member | Kind | Status | Parity test | Notes |
|---|---|---|---|---|
| Count | Property | Implemented | yes |  |
| Item | Property | Implemented | yes | Default member; index or name (case-insensitive). Error 9 if missing. |
| Add | Method | Partial | yes | One worksheet before the active sheet or Before / After; Count and Type ignored. The new sheet becomes active. |
| Other properties (6) | Property | Not implemented | no | Application, Creator, HPageBreaks, Parent, Visible, VPageBreaks |
| Other methods (8) | Method | Not implemented | no | Add2, Copy, Delete, FillAcrossSheets, Move, PrintOut, PrintPreview, Select |

## Worksheets object

| Member | Kind | Status | Parity test | Notes |
|---|---|---|---|---|
| Count | Property | Implemented | yes |  |
| Item | Property | Implemented | yes | Default member; index or name (case-insensitive). Error 9 if missing. |
| Add | Method | Partial | yes | One worksheet before the active sheet or Before / After; Count and Type ignored. The new sheet becomes active. |
| Other properties (6) | Property | Not implemented | no | Application, Creator, HPageBreaks, Parent, Visible, VPageBreaks |
| Other methods (8) | Method | Not implemented | no | Add2, Copy, Delete, FillAcrossSheets, Move, PrintOut, PrintPreview, Select |

## Worksheet object

| Member | Kind | Status | Parity test | Notes |
|---|---|---|---|---|
| Name | Property | Implemented | yes | Checks invalid characters, length 31 and duplicate names (error 1004). |
| Index | Property | Implemented | yes |  |
| Cells | Property | Implemented | yes | Column as number or letters; without arguments all cells. |
| Range | Property | Partial | yes | Address "A1" / "A1:C3" or two ranges; no named ranges, R1C1, unions ("A1,B2") or whole columns / rows ("A:A"). |
| Columns | Property | Implemented | no | Number, letters or "A:C". |
| Rows | Property | Implemented | no | Number or "1:3". |
| UsedRange | Property | Implemented | yes |  |
| Activate | Method | Implemented | no |  |
| Select | Method | Implemented | no | Same as Activate; Replace ignored. |
| Other properties (49) | Property | Not implemented | no | Application, AutoFilter, AutoFilterMode, CircularReference, CodeName, Comments, CommentsThreaded, ConsolidationFunction, ConsolidationOptions, ConsolidationSources, Creator, CustomProperties, DisplayPageBreaks, DisplayRightToLeft, EnableAutoFilter, EnableCalculation, EnableFormatConditionsCalculation, EnableOutlining, EnablePivotTable, EnableSelection, FilterMode, HPageBreaks, Hyperlinks, ListObjects, MailEnvelope, Names, Next, Outline, PageSetup, Parent, Previous, PrintedCommentPages, ProtectContents, ProtectDrawingObjects, Protection, ProtectionMode, ProtectScenarios, QueryTables, ScrollArea, Shapes, Sort, StandardHeight, StandardWidth, Tab, TransitionExpEval, TransitionFormEntry, Type, Visible, VPageBreaks |
| Other methods (28) | Method | Not implemented | no | Calculate, ChartObjects, CheckSpelling, CircleInvalid, ClearArrows, ClearCircles, Copy, Delete, Evaluate, ExportAsFixedFormat, Move, OLEObjects, Paste, PasteSpecial, PivotTables, PivotTableWizard, PrintOut, PrintPreview, Protect, ResetAllPageBreaks, SaveAs, Scenarios, SetBackgroundPicture, ShowAllData, ShowDataForm, Unprotect, XmlDataQuery, XmlMapQuery |
| Other events (17) | Event | Not implemented | no | Activate, BeforeDelete, BeforeDoubleClick, BeforeRightClick, Calculate, Change, Deactivate, FollowHyperlink, LensGalleryRenderComplete, PivotTableAfterValueChange, PivotTableBeforeAllocateChanges, PivotTableBeforeCommitChanges, PivotTableBeforeDiscardChanges, PivotTableChangeSync, PivotTableUpdate, SelectionChange, TableUpdate |

## Range object

| Member | Kind | Status | Parity test | Notes |
|---|---|---|---|---|
| Value | Property | Implemented | yes | Default member; one cell or a 1-based 2-D array; text that looks like a number / TRUE / FALSE is converted as Excel does. RangeValueDataType ignored. |
| Value2 | Property | Implemented | no | Dates as Double. |
| Text | Property | Partial | yes | Number formats are not applied and there is no column width ("####"); dates use the short date / time format. |
| Formula | Property | Partial | yes | Read and written, but formulas are never calculated: Value returns the value cached in the file. |
| NumberFormat | Property | Implemented | yes |  |
| Font | Property | Partial | yes | Only Bold and Italic (see Font). |
| Row | Property | Implemented | yes |  |
| Column | Property | Implemented | yes |  |
| Count | Property | Implemented | yes | Cells, rows (Rows) or columns (Columns). |
| Rows | Property | Implemented | yes |  |
| Columns | Property | Implemented | yes |  |
| EntireColumn | Property | Implemented | no |  |
| EntireRow | Property | Implemented | no |  |
| Cells | Property | Implemented | no | Relative to the range. |
| Address | Property | Partial | yes | RowAbsolute, ColumnAbsolute only; ReferenceStyle (R1C1), External, RelativeTo ignored. |
| AutoFit | Method | Partial | yes | Returns True, column widths are not changed (no font measurement). |
| ClearContents | Method | Implemented | no |  |
| Select | Method | Implemented | no | Activates the sheet; there is no selection. |
| Activate | Method | Implemented | no | Same as Select. |
| Other properties (84) | Property | Not implemented | no | AddIndent, AddressLocal, AllowEdit, Application, Areas, Borders, Characters, ColumnWidth, Comment, CommentThreaded, CountLarge, Creator, CurrentArray, CurrentRegion, Dependents, DirectDependents, DirectPrecedents, DisplayFormat, End, Errors, FormatConditions, FormulaArray, FormulaHidden, FormulaLocal, FormulaR1C1, FormulaR1C1Local, HasArray, HasFormula, HasRichDataType, Height, Hidden, HorizontalAlignment, Hyperlinks, ID, IndentLevel, Interior, Item, Left, LinkedDataTypeState, ListHeaderRows, ListObject, LocationInTable, Locked, MDX, MergeArea, MergeCells, Name, Next, NumberFormatLocal, Offset, Orientation, OutlineLevel, PageBreak, Parent, Phonetic, Phonetics, PivotCell, PivotField, PivotItem, PivotTable, Precedents, PrefixCharacter, Previous, QueryTable, Range, ReadingOrder, Resize, RowHeight, ServerActions, ShowDetail, ShrinkToFit, SoundNote, SparklineGroups, Style, Summary, Top, UseStandardHeight, UseStandardWidth, Validation, VerticalAlignment, Width, Worksheet, WrapText, XPath |
| Other methods (79) | Method | Not implemented | no | AddComment, AddCommentThreaded, AdvancedFilter, AllocateChanges, ApplyNames, ApplyOutlineStyles, AutoComplete, AutoFill, AutoFilter, AutoOutline, BorderAround, Calculate, CalculateRowMajorOrder, CheckSpelling, Clear, ClearComments, ClearFormats, ClearHyperlinks, ClearNotes, ClearOutline, ColumnDifferences, Consolidate, ConvertToLinkedDataType, Copy, CopyFromRecordset, CopyPicture, CreateNames, Cut, DataTypeToText, DataSeries, Delete, DialogBox, Dirty, DiscardChanges, EditionOptions, ExportAsFixedFormat, FillDown, FillLeft, FillRight, FillUp, Find, FindNext, FindPrevious, FlashFill, FunctionWizard, Group, Insert, InsertIndent, Justify, ListNames, Merge, NavigateArrow, NoteText, Parse, PasteSpecial, PrintOut, PrintPreview, RemoveDuplicates, RemoveSubtotal, Replace, RowDifferences, Run, SetCellDataTypeFromCell, SetPhonetic, Show, ShowCard, ShowDependents, ShowErrors, ShowPrecedents, Sort, SortSpecial, Speak, SpecialCells, SubscribeTo, Subtotal, Table, TextToColumns, Ungroup, UnMerge |

## Font object

| Member | Kind | Status | Parity test | Notes |
|---|---|---|---|---|
| Bold | Property | Implemented | yes |  |
| Italic | Property | Implemented | no |  |
| Other properties (16) | Property | Not implemented | no | Application, Background, Color, ColorIndex, Creator, FontStyle, Name, Parent, Size, Strikethrough, Subscript, Superscript, ThemeColor, ThemeFont, TintAndShade, Underline |

## Objects not provided

| Member | Kind | Status | Parity test | Notes |
|---|---|---|---|---|
| Interior | Object | Not implemented | no | Range.Interior (cell colors). |
| Borders / Border | Object | Not implemented | no | Range.Borders. |
| Charts / ChartObjects / Chart | Object | Not implemented | no | No charts. |
| Names / Name | Object | Not implemented | no | Named ranges. |
| PivotTables / PivotTable | Object | Not implemented | no | No pivot tables. |
| ListObjects / ListObject | Object | Not implemented | no | Excel tables. |
| Comments / Comment | Object | Not implemented | no | Cell comments. |
| Windows / Window | Object | Not implemented | no | No windows (ActiveWindow, FreezePanes). |
| WorksheetFunction | Object | Not implemented | no | Application.WorksheetFunction (Sum, VLookup ...). |

## Known differences

- No Excel process: workbooks are read and written as SpreadsheetML (.xlsx); .xls, .csv and other formats are not supported, SaveAs always writes .xlsx.
- Formulas are stored but never calculated; Value of a formula cell is the value cached in the file (Empty for a formula written by the script); Excel calculates the formulas when the saved file is opened.
- Range.Text does not apply number formats; AutoFit does nothing.
- There is no UI: Visible / DisplayAlerts / ScreenUpdating are only kept, Close / Quit never prompt.
- Changing more than 1,000,000 cells at once raises NotSupportedException.
- Files go through the host IHostFileSystemHostService (the process file system if none is registered).
- Application / Workbook / Worksheet events are not raised.
