Attribute VB_Name = "M_DEMO_BUILDER"

Option Explicit
Option Private Module

'
'-------------------------------------------------------------------------------
' MODULE: M_DEMO_BUILDER
'-------------------------------------------------------------------------------
' PURPOSE
'   Builds and resets the demo sheets and draws their title / subtitle
'   template.
'
' WHY THIS EXISTS
'   M_DP_DEMO composes the demo from the builder modules so that every
'   demo sheet starts from the same baseline and a rebuild is repeatable.
'   This module owns the sheet itself; the other builder modules draw on
'   it.
'
' INPUTS
'   None at module level
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   - worksheet build / reset: DEMO_Sheet_*
'   - private helpers: column letters, sheet protection capture and
'     restore
'
'   The other builder modules:
'     - M_DEMO_FASTMODE: fast-mode transaction (#52)
'     - M_DEMO_FORMAT: formatting and range helpers
'     - M_DEMO_TABLE: demo tables
'     - M_DEMO_BUTTONS: shape buttons
'
' ERROR POLICY
'   Public helpers validate their arguments and raise vbObjectError-based
'   errors with "M_DEMO_BUILDER.<procedure>" as the source. Only steps marked
'   best-effort suppress errors.
'
' DEPENDENCIES
'   Excel object model.
'   M_DEMO_FORMAT: DEMO_Write_BandHeader.
'   Consumers: demo/M_DP_DEMO.bas and demo/test/M_DEMO_TEST.bas.
'
' NOTES
'   Option Private Module: the Public procedures are project-internal and do
'   not appear in the Macros dialog. None of them is supported DatePicker API;
'   src/public-surface.json covers only the production modules.
'
'   Build operations default to ThisWorkbook unless the caller passes another
'   target workbook. Range / worksheet ownership is checked at the public
'   entry points.
'
'   Versioned with the project. See the VERSION file at the repository root.
'
' UPDATED
'   2026-12-12
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' PRIVATE TYPES
'-------------------------------------------------------------------------------
    Private Type tSheetProtectionState
        WasProtected                As Boolean       'TRUE when the sheet was protected on entry

        ProtectDrawingObjects       As Boolean       'Original DrawingObjects protection flag
        ProtectContents             As Boolean       'Original Contents protection flag
        ProtectScenarios            As Boolean       'Original Scenarios protection flag

        AllowFormattingCells        As Boolean       'Original AllowFormattingCells flag
        AllowFormattingColumns      As Boolean       'Original AllowFormattingColumns flag
        AllowFormattingRows         As Boolean       'Original AllowFormattingRows flag

        AllowInsertingColumns       As Boolean       'Original AllowInsertingColumns flag
        AllowInsertingRows          As Boolean       'Original AllowInsertingRows flag
        AllowInsertingHyperlinks    As Boolean       'Original AllowInsertingHyperlinks flag

        AllowDeletingColumns        As Boolean       'Original AllowDeletingColumns flag
        AllowDeletingRows           As Boolean       'Original AllowDeletingRows flag

        AllowSorting                As Boolean       'Original AllowSorting flag
        AllowFiltering              As Boolean       'Original AllowFiltering flag
        AllowUsingPivotTables       As Boolean       'Original AllowUsingPivotTables flag
    End Type

'-------------------------------------------------------------------------------
' PRIVATE CONSTANTS
'-------------------------------------------------------------------------------
    'Template bands and sheet tab
    Private Const DEMO_COLOR_TITLE_FILL             As Long = 0         'Black - title band
    Private Const DEMO_COLOR_TITLE_FONT             As Long = &HC0FF&   'Amber, RGB(255, 192, 0) - title text
    Private Const DEMO_COLOR_ACCENT                 As Long = 6568980   'Dark blue - subtitle band and sheet tab
    Private Const DEMO_COLOR_SUBTITLE_FONT          As Long = &HFFFFFF  'White - subtitle text

'-------------------------------------------------------------------------------
'
'                            WORKSHEET BUILD / RESET
'
'-------------------------------------------------------------------------------

Private Function DEMO_Sheet_GetOrCreate( _
    ByVal Wb As Workbook, _
    ByVal SheetName As String) _
    As Worksheet
'
'-------------------------------------------------------------------------------
'                              GET OR CREATE SHEET
'-------------------------------------------------------------------------------
' PURPOSE
'   Returns an existing worksheet by name, or creates it if missing.
'
' WHY THIS EXISTS
'   The DEMO builder needs repeatable access to a known set of sheets while
'   remaining safe to run on a fresh workbook or a partially prepared workbook.
'
' INPUTS
'   WB
'     Target workbook.
'
'   SheetName
'     Required worksheet name.
'
' RETURNS
'   Worksheet
'     Existing or newly created worksheet.
'
' BEHAVIOR
'   - Searches the workbook for the requested sheet name
'   - Creates a new worksheet if the name is not found
'   - Renames the new sheet to the requested name
'
' ERROR POLICY
'   Raises errors normally
'
' DEPENDENCIES
'   Excel Workbook / Worksheets object model
'
' NOTES
'   The name match is case-insensitive, like Excel sheet names
'
'   Private: DEMO_Sheet_BuildTemplate is its only caller
'
' Author: Daniele Penza
' Updated: 2026-12-05
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME As String = "M_DEMO_BUILDER.DEMO_Sheet_GetOrCreate"

    Dim WS As Worksheet     'Worksheet iterator / result

'-------------------------------------------------------------------------------
' VALIDATE
'-------------------------------------------------------------------------------
    'Reject a missing workbook reference
        If Wb Is Nothing Then
            Err.Raise vbObjectError + 2001, PROC_NAME, _
                "Workbook reference cannot be Nothing."
        End If

    'Reject a blank worksheet name
        If VBA.Len(VBA.Trim$(SheetName)) = 0 Then
            Err.Raise vbObjectError + 2002, PROC_NAME, _
                "Worksheet name cannot be blank."
        End If

'-------------------------------------------------------------------------------
' SEARCH EXISTING SHEETS
'-------------------------------------------------------------------------------
    'Search for an existing worksheet with the requested name
        For Each WS In Wb.Worksheets
            If VBA.StrComp(WS.Name, SheetName, vbTextCompare) = 0 Then
                Set DEMO_Sheet_GetOrCreate = WS
                Exit Function
            End If
        Next WS

'-------------------------------------------------------------------------------
' CREATE SHEET
'-------------------------------------------------------------------------------
    'Create a new worksheet because the requested one does not yet exist
        Set WS = Wb.Worksheets.Add(After:=Wb.Worksheets(Wb.Worksheets.Count))

    'Assign the requested name to the new worksheet
        WS.Name = SheetName

'-------------------------------------------------------------------------------
' ASSIGN RESULT
'-------------------------------------------------------------------------------
    'Return the existing or newly created worksheet
        Set DEMO_Sheet_GetOrCreate = WS
    'Release the local worksheet reference
        Set WS = Nothing

End Function

Private Sub DEMO_Sheet_Reset( _
    ByVal WS As Worksheet, _
    Optional ByVal DeleteShapes As Boolean = True, _
    Optional ByVal DeleteTables As Boolean = True, _
    Optional ByVal UnmergeCells As Boolean = True, _
    Optional ByVal ClearValidation As Boolean = True, _
    Optional ByVal ClearCells As Boolean = True, _
    Optional ByVal ClearCommentsAndNotes As Boolean = True, _
    Optional ByVal ResetWrapText As Boolean = True, _
    Optional ByVal ResetColumnWidths As Boolean = True, _
    Optional ByVal ResetRowHeights As Boolean = True, _
    Optional ByVal UnhideRows As Boolean = True, _
    Optional ByVal UnhideColumns As Boolean = True, _
    Optional ByVal ResetTabColor As Boolean = True, _
    Optional ByVal RemovePageBreaks As Boolean = True, _
    Optional ByVal ProtectPassword As String = vbNullString, _
    Optional ByVal ReProtectAtEnd As Boolean = False)
'
'-------------------------------------------------------------------------------
'                                  RESET SHEET
'-------------------------------------------------------------------------------
' PURPOSE
'   Clears a worksheet to a clean, reusable state for DEMO-sheet rebuilding.
'
' WHY THIS EXISTS
'   Re-running the DEMO builder should rebuild the layout predictably without
'   requiring manual deletion of old shapes, formatting, content, tables, or
'   merged cells.
'
'   This version supports:
'     - selective reset steps
'     - safer collection deletion
'     - optional protected-sheet handling
'     - optional row / column unhiding
'     - more faithful restoration of the main protection flags and the
'       Allow* permissions exposed by Excel
'
' INPUTS
'   WS
'     Worksheet to reset.
'
'   DeleteShapes (optional)
'     TRUE  => delete all worksheet shapes
'     FALSE => leave shapes unchanged
'
'   DeleteTables (optional)
'     TRUE  => delete all worksheet ListObjects
'     FALSE => leave tables unchanged
'
'   UnmergeCells (optional)
'     TRUE  => unmerge all cells
'     FALSE => leave merged ranges unchanged
'
'   ClearValidation (optional)
'     TRUE  => delete all data-validation rules
'     FALSE => leave validation unchanged
'
'   ClearCells (optional)
'     TRUE  => clear cell values, formulas, and formatting
'     FALSE => leave cell content / format unchanged
'
'   ClearCommentsAndNotes (optional)
'     TRUE  => explicitly clear comments and notes on a best-effort basis
'     FALSE => leave them unchanged
'
'   ResetWrapText (optional)
'     TRUE  => set WrapText = False for all cells
'     FALSE => leave wrapping unchanged
'
'   ResetColumnWidths (optional)
'     TRUE  => reset all column widths to Excel's neutral default
'     FALSE => leave column widths unchanged
'
'   ResetRowHeights (optional)
'     TRUE  => reset all row heights to Excel's neutral default
'     FALSE => leave row heights unchanged
'
'   UnhideRows (optional)
'     TRUE  => unhide all worksheet rows
'     FALSE => preserve row hidden state
'
'   UnhideColumns (optional)
'     TRUE  => unhide all worksheet columns
'     FALSE => preserve column hidden state
'
'   ResetTabColor (optional)
'     TRUE  => clear the worksheet tab color
'     FALSE => leave tab color unchanged
'
'   RemovePageBreaks (optional)
'     TRUE  => remove manual page breaks and hide indicators on a best-effort
'              basis
'     FALSE => leave page-break settings unchanged
'
'   ProtectPassword (optional)
'     Password used to temporarily unprotect and optionally re-protect the
'     sheet.
'
'   ReProtectAtEnd (optional)
'     TRUE  => re-protect the sheet at the end when it was successfully
'              unprotected
'     FALSE => leave the sheet unprotected after reset
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   - Requires an explicit Worksheet reference
'   - Optionally unprotects the sheet
'   - Removes shapes, tables, merges, validation, comments, notes, and content
'     according to the requested reset options
'   - Re-protects using the captured main protection flags and Allow*
'     permissions exposed by Excel when requested
'
' ERROR POLICY
'   Raises errors normally except for explicitly marked best-effort cleanup
'   steps guarded with On Error Resume Next
'
' DEPENDENCIES
'   Excel Worksheet object model
'   DEMO_Sheet_CaptureProtectionState
'   DEMO_Sheet_ReProtectFromState
'
' NOTES
'   Excel does not expose the prior UserInterfaceOnly state of an already
'   protected worksheet. Therefore that specific flag cannot be reconstructed
'   faithfully during re-protection.
'
'   RemovePageBreaks makes Excel query the default printer's driver to lay out
'   pages. A slow or sleeping printer can then block or prompt (#204), so
'   DEMO_Sheet_BuildTemplate passes FALSE.
'
'   Private: DEMO_Sheet_BuildTemplate is its only caller. The options it
'   leaves at their defaults are kept as a tested reset contract.
'
' Author: Daniele Penza
' Updated: 2026-12-05
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME As String = "M_DEMO_BUILDER.DEMO_Sheet_Reset"

    Dim ItemIndex               As Long                    'Reverse loop index
    Dim ProtectState            As tSheetProtectionState   'Captured worksheet protection state
    Dim UnprotectedForReset     As Boolean                 'TRUE when the sheet was successfully unprotected here

    Dim SavedErrNumber          As Long                    'Captured error number
    Dim SavedErrSource          As String                  'Captured error source
    Dim SavedErrDescription     As String                  'Captured error description

'-------------------------------------------------------------------------------
' VALIDATE
'-------------------------------------------------------------------------------
    'Reject a missing worksheet reference
        If WS Is Nothing Then
            Err.Raise vbObjectError + 2101, PROC_NAME, _
                "Worksheet reference cannot be Nothing."
        End If

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
    'Enable structured cleanup on failure
        On Error GoTo CleanFail

'-------------------------------------------------------------------------------
' CAPTURE PROTECTION STATE
'-------------------------------------------------------------------------------
    'Capture the worksheet protection state on entry
        ProtectState = DEMO_Sheet_CaptureProtectionState(WS)

'-------------------------------------------------------------------------------
' OPTIONAL UNPROTECT
'-------------------------------------------------------------------------------
    'Temporarily unprotect the sheet when protection is active
        If ProtectState.WasProtected Then
            If VBA.Len(ProtectPassword) > 0 Then
                WS.Unprotect Password:=ProtectPassword
                UnprotectedForReset = True
            Else
                Err.Raise vbObjectError + 2100, PROC_NAME, _
                    "Worksheet is protected and no password was supplied."
            End If
        End If

'-------------------------------------------------------------------------------
' REMOVE SHAPES
'-------------------------------------------------------------------------------
    'Delete all shapes currently present on the worksheet when requested
        If DeleteShapes Then
            For ItemIndex = WS.Shapes.Count To 1 Step -1
                WS.Shapes(ItemIndex).Delete
            Next ItemIndex
        End If

'-------------------------------------------------------------------------------
' REMOVE TABLES
'-------------------------------------------------------------------------------
    'Delete all ListObjects currently present on the worksheet when requested
        If DeleteTables Then
            For ItemIndex = WS.ListObjects.Count To 1 Step -1
                WS.ListObjects(ItemIndex).Delete
            Next ItemIndex
        End If

'-------------------------------------------------------------------------------
' UNMERGE CELLS
'-------------------------------------------------------------------------------
    'Remove any existing merges when requested
        If UnmergeCells Then
            WS.Cells.UnMerge
        End If

'-------------------------------------------------------------------------------
' CLEAR VALIDATION
'-------------------------------------------------------------------------------
    'Delete any data-validation rules from the sheet when requested
        If ClearValidation Then
            On Error Resume Next
            WS.Cells.Validation.Delete
            On Error GoTo CleanFail
        End If

'-------------------------------------------------------------------------------
' CLEAR CELLS
'-------------------------------------------------------------------------------
    'Clear values, formulas, formats, and general cell state when requested
        If ClearCells Then
            WS.Cells.Clear
        End If

'-------------------------------------------------------------------------------
' CLEAR COMMENTS / NOTES
'-------------------------------------------------------------------------------
    'Explicitly clear comments and notes when requested
        If ClearCommentsAndNotes Then
            On Error Resume Next
            WS.Cells.ClearComments
            WS.Cells.ClearNotes
            On Error GoTo CleanFail
        End If

'-------------------------------------------------------------------------------
' RESET CELL TEXT LAYOUT
'-------------------------------------------------------------------------------
    'Remove word wrap from all cells when requested
        If ResetWrapText Then
            WS.Cells.WrapText = False
        End If

'-------------------------------------------------------------------------------
' UNHIDE ROWS / COLUMNS
'-------------------------------------------------------------------------------
    'Unhide all worksheet rows when requested
        If UnhideRows Then
            WS.Rows.Hidden = False
        End If

    'Unhide all worksheet columns when requested
        If UnhideColumns Then
            WS.Columns.Hidden = False
        End If

'-------------------------------------------------------------------------------
' RESET VIEW-LIKE SHEET PROPERTIES
'-------------------------------------------------------------------------------
    'Reset column widths to a neutral default when requested
        If ResetColumnWidths Then
            WS.Cells.ColumnWidth = 8.43
        End If

    'Reset row heights to a neutral default when requested
        If ResetRowHeights Then
            WS.Cells.RowHeight = 15
        End If

    'Reset the worksheet tab color when requested
        If ResetTabColor Then
            WS.Tab.ColorIndex = xlColorIndexNone
        End If

'-------------------------------------------------------------------------------
' REMOVE PAGE BREAKS
'-------------------------------------------------------------------------------
    'Remove manual page breaks and hide their indicators on a best-effort basis
        If RemovePageBreaks Then
            On Error Resume Next
            WS.ResetAllPageBreaks
            WS.DisplayPageBreaks = False
            On Error GoTo CleanFail
        End If

'-------------------------------------------------------------------------------
' EXIT PROCEDURE
'-------------------------------------------------------------------------------
CleanExit:
    'Re-protect the sheet when requested and when it was successfully unprotected here
        If UnprotectedForReset And ReProtectAtEnd Then
            DEMO_Sheet_ReProtectFromState WS, ProtectPassword, ProtectState
        End If
    'Re-raise the captured error after cleanup when needed
        If SavedErrNumber <> 0 Then
            Err.Raise SavedErrNumber, SavedErrSource, SavedErrDescription
        End If
    'Leave before the error handler
        Exit Sub

'-------------------------------------------------------------------------------
' ERROR HANDLER
'-------------------------------------------------------------------------------
CleanFail:
    'Capture the original error details before cleanup
        SavedErrNumber = Err.Number
        SavedErrSource = Err.Source
        SavedErrDescription = Err.Description
    'Continue through the centralized cleanup path
        Resume CleanExit

End Sub

Public Sub DEMO_Sheet_BuildTemplate( _
    ByVal WS_Name As String, Optional ByVal Title As String = "Title", _
    Optional ByVal SubTitle As String = "SubTitle", Optional ByVal IsFrozenPane As Boolean = True, _
    Optional ByVal FreezeAtRow As Long = 3, Optional ByVal TargetWorkbook As Variant, _
    Optional ByVal LeftMarginColumns As String = "A:B", Optional ByVal LeftMarginColumnWidth As Double = 2, _
    Optional ByVal ContentColumns As String = "C:M", Optional ByVal ContentColumnWidth As Double = 20, _
    Optional ByVal SeparatorColumns As String = "N:N", Optional ByVal SeparatorColumnWidth As Double = 2, _
    Optional ByVal TitleRowHeight As Double = 24, Optional ByVal SubTitleRowHeight As Double = 28, _
    Optional ByVal BodyRowFrom As Long = 3, Optional ByVal BodyRowTo As Long = 1000, _
    Optional ByVal BodyRowHeight As Double = 20, Optional ByVal HideColumnsFrom As String = "XFD", _
    Optional ByVal HideRowsFrom As Long = 1048576, Optional ByVal RestrictScrollAreaToVisible As Boolean = False, _
    Optional ByVal HideGridlines As Boolean = True, Optional ByVal ShowHeadings As Boolean = True, _
    Optional ByVal ShowFormulaBar As Boolean = True, Optional ByVal ShowHorizontalScrollBar As Boolean = True, _
    Optional ByVal ShowVerticalScrollBar As Boolean = True, Optional ByVal ZoomPercent As Long = 0)
'
'-------------------------------------------------------------------------------
'                              BUILD DEMO TEMPLATE
'-------------------------------------------------------------------------------
' PURPOSE
'   Creates or rebuilds a DEMO worksheet with a standard title / subtitle
'   layout and configurable base formatting.
'
' WHY THIS EXISTS
'   DEMO sheets should start from a consistent visual and structural baseline.
'   This routine centralizes worksheet retrieval, reset, title / subtitle band
'   creation, base formatting, configurable sizing, hidden trailing area setup,
'   and view normalization.
'
' INPUTS
'   WS_Name
'     Name of the worksheet to create or rebuild.
'
'   Title / SubTitle (optional)
'     Main title and subtitle for the header bands.
'
'   IsFrozenPane / FreezeAtRow (optional)
'     Freeze-pane behavior.
'
'   TargetWorkbook (optional)
'     Workbook to build into.
'     When omitted, defaults to ThisWorkbook.
'
'   LeftMarginColumns / LeftMarginColumnWidth (optional)
'     Left-margin column block and width.
'
'   ContentColumns / ContentColumnWidth (optional)
'     Main content block and width.
'
'   SeparatorColumns (optional)
'     Retained for backward compatibility.
'     The effective separator column is derived automatically as the next
'     column after ContentColumns.
'
'   SeparatorColumnWidth (optional)
'     Width applied to the derived separator column.
'
'   TitleRowHeight / SubTitleRowHeight (optional)
'     Heights for rows 1 and 2.
'
'   BodyRowFrom / BodyRowTo / BodyRowHeight (optional)
'     Body-row range and applied height.
'
'   HideColumnsFrom (optional)
'     Retained for backward compatibility.
'     The effective first hidden column is derived automatically as the column
'     after the derived separator column.
'
'   HideRowsFrom (optional)
'     First row to hide through the final worksheet row.
'
'   RestrictScrollAreaToVisible (optional)
'     TRUE  => restrict worksheet scroll area to the visible block
'     FALSE => leave worksheet scroll area unrestricted
'
'   HideGridlines / ShowHeadings / ShowFormulaBar / ShowHorizontalScrollBar /
'   ShowVerticalScrollBar / ZoomPercent (optional)
'     View settings applied only when the target workbook is active.
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   - Uses the requested workbook or defaults to ThisWorkbook
'   - Gets or creates the requested worksheet
'   - Resets the sheet before rebuilding it, leaving page breaks unchanged
'     so that no step depends on the default printer
'   - Derives the separator column from ContentColumns
'   - Derives the first hidden column from the separator column
'   - Writes title / subtitle bands from column B to the last content column
'   - Applies configurable row / column sizing and view normalization
'   - Validates hard boundaries such as BodyRowTo and safe scroll-area logic
'   - Preserves and restores the prior active sheet / selection / scroll
'     context on a best-effort basis after temporary target-sheet activation
'
' ERROR POLICY
'   Raises errors normally
'
' DEPENDENCIES
'   - DEMO_Sheet_GetOrCreate
'   - DEMO_Sheet_Reset
'   - DEMO_Write_BandHeader
'   - DEMO_Sheet_ColumnLetter
'
' NOTES
'   - Window-level settings can only be applied safely through the active
'     window.
'   - SeparatorColumns and HideColumnsFrom are retained in the signature only
'     for backward compatibility.
'   - The signature keeps two parameters per line: one per line would exceed
'     VBA's limit of 24 line continuations in one statement.
'
' Author: Daniele Penza
' Updated: 2026-12-05
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME As String = "M_DEMO_BUILDER.DEMO_Sheet_BuildTemplate"

    Dim Wb                          As Workbook       'Target workbook
    Dim WS                          As Worksheet      'Target worksheet

    Dim MaxRow                      As Long           'Last worksheet row
    Dim MaxCol                      As Long           'Last worksheet column

    Dim ContentParts                As Variant        'Split ContentColumns parts
    Dim ContentText                 As String         'Trimmed ContentColumns text
    Dim ContentFirstColIndex        As Long           'Resolved first content-column index
    Dim ContentLastColIndex         As Long           'Resolved last content-column index
    Dim EffectiveContentColumns     As String         'Normalized content-column address

    Dim EffectiveSeparatorColIndex  As Long           'Derived separator-column index
    Dim EffectiveHideFromColIndex   As Long           'Derived first hidden-column index
    Dim EffectiveSeparatorColumns   As String         'Derived separator-column address
    Dim EffectiveHideColumnsFrom    As String         'Derived first hidden-column text

    Dim LastVisibleRow              As Long           'Last visible worksheet row
    Dim LastVisibleCol              As Long           'Last visible worksheet column
    Dim ScrollAreaAddress           As String         'Resolved worksheet ScrollArea text

    Dim TitleBandRange              As Range          'Resolved title-band range
    Dim SubTitleBandRange           As Range          'Resolved subtitle-band range

    Dim TmpColIndex                 As Long           'Temporary column index for normalization

    Dim PriorActiveSheet            As Object         'Previously active sheet or chart sheet
    Dim PriorSelection              As Object         'Previously selected object
    Dim PriorScrollRow              As Long           'Prior active-window scroll row
    Dim PriorScrollColumn           As Long           'Prior active-window scroll column
    Dim HasPriorContext             As Boolean        'TRUE when prior active context was captured

    Dim SavedErrNum                 As Long           'Captured error number
    Dim SavedErrSrc                 As String         'Captured error source
    Dim SavedErrDesc                As String         'Captured error description

'-------------------------------------------------------------------------------
' VALIDATE
'-------------------------------------------------------------------------------
    'Reject an empty worksheet name
        If VBA.Len(VBA.Trim$(WS_Name)) = 0 Then
            Err.Raise vbObjectError + 2000, PROC_NAME, _
                "Worksheet name cannot be blank."
        End If

    'Reject invalid freeze-row requests when pane freezing is enabled
        If IsFrozenPane Then
            If FreezeAtRow < 2 Then
                Err.Raise vbObjectError + 2013, PROC_NAME, _
                    "FreezeAtRow must be >= 2 when IsFrozenPane = True."
            End If
        End If

    'Reject invalid body-row ranges
        If BodyRowFrom < 1 Or BodyRowTo < BodyRowFrom Then
            Err.Raise vbObjectError + 2014, PROC_NAME, _
                "Invalid body-row range."
        End If

    'Reject invalid width settings
        If LeftMarginColumnWidth <= 0# Or _
            ContentColumnWidth <= 0# Or _
            SeparatorColumnWidth <= 0# Then
            Err.Raise vbObjectError + 2015, PROC_NAME, _
                "Column widths must be positive."
        End If

    'Reject invalid row-height settings
        If TitleRowHeight <= 0# Or _
            SubTitleRowHeight <= 0# Or _
            BodyRowHeight <= 0# Then
            Err.Raise vbObjectError + 2016, PROC_NAME, _
                "Row heights must be positive."
        End If

    'Reject invalid zoom values when explicitly provided
        If ZoomPercent <> 0 Then
            If ZoomPercent < 10 Or ZoomPercent > 400 Then
                Err.Raise vbObjectError + 2017, PROC_NAME, _
                    "ZoomPercent must be 0 or between 10 and 400."
            End If
        End If

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
    'Enable structured cleanup on failure
        On Error GoTo CleanFail

    'Use the requested workbook when supplied; otherwise default to ThisWorkbook
        If VBA.IsMissing(TargetWorkbook) Or VBA.IsEmpty(TargetWorkbook) Then
            Set Wb = ThisWorkbook

        ElseIf VBA.IsObject(TargetWorkbook) Then
            If TypeOf TargetWorkbook Is Workbook Then
                Set Wb = TargetWorkbook
            Else
                Err.Raise vbObjectError + 2018, PROC_NAME, _
                    "TargetWorkbook must be a Workbook object when supplied."
            End If

            If Wb Is Nothing Then
                Set Wb = ThisWorkbook
            End If

        Else
            Err.Raise vbObjectError + 2018, PROC_NAME, _
                "TargetWorkbook must be a Workbook object when supplied."
        End If

'-------------------------------------------------------------------------------
' RESET SHEET
'-------------------------------------------------------------------------------
    'Get or create the target worksheet
        Set WS = DEMO_Sheet_GetOrCreate(Wb, WS_Name)

    'Reset the worksheet to a clean reusable state before rebuilding it
    'Leave page breaks alone: removing them makes Excel query the default
    'printer's driver, which can block or prompt when that printer is slow or
    'asleep (#204). A rebuilt template sheet carries no manual page breaks
        DEMO_Sheet_Reset WS, RemovePageBreaks:=False

'-------------------------------------------------------------------------------
' INITIALIZE WORKSHEET LIMITS
'-------------------------------------------------------------------------------
    'Capture the last available worksheet row
        MaxRow = WS.Rows.Count
    'Capture the last available worksheet column
        MaxCol = WS.Columns.Count

'-------------------------------------------------------------------------------
' VALIDATE HARD ROW BOUNDARIES
'-------------------------------------------------------------------------------
    'Reject freeze-row requests beyond the worksheet last row
        If IsFrozenPane Then
            If FreezeAtRow > MaxRow Then
                Err.Raise vbObjectError + 2026, PROC_NAME, _
                    "FreezeAtRow cannot exceed the worksheet last row."
            End If
        End If
    'Reject body-row requests beyond the worksheet last row
        If BodyRowTo > MaxRow Then
            Err.Raise vbObjectError + 2027, PROC_NAME, _
                "BodyRowTo cannot exceed the worksheet last row."
        End If

'-------------------------------------------------------------------------------
' RESOLVE CONTENT COLUMN BLOCK
'-------------------------------------------------------------------------------
    'Resolve the trimmed content-column specification
        ContentText = VBA.Trim$(ContentColumns)
    'Reject a blank content-column specification
        If VBA.Len(ContentText) = 0 Then
            Err.Raise vbObjectError + 2021, PROC_NAME, _
                "ContentColumns cannot be blank."
        End If
    'Split the content-column specification
        ContentParts = VBA.Split(ContentText, ":")
    'Resolve the content-column range when a single column was supplied
        If UBound(ContentParts) = 0 Then
            ContentFirstColIndex = WS.Range(VBA.Trim$(ContentParts(0)) & "1").Column
            ContentLastColIndex = ContentFirstColIndex
    'Resolve the content-column range when a standard two-part range was supplied
        ElseIf UBound(ContentParts) = 1 Then
            ContentFirstColIndex = WS.Range(VBA.Trim$(ContentParts(0)) & "1").Column
            ContentLastColIndex = WS.Range(VBA.Trim$(ContentParts(1)) & "1").Column
    'Reject invalid multi-part content-column specifications
        Else
            Err.Raise vbObjectError + 2022, PROC_NAME, _
                "ContentColumns must resolve to one column or one contiguous column range."
        End If
    'Normalize reversed content-column specifications
        If ContentLastColIndex < ContentFirstColIndex Then
            TmpColIndex = ContentFirstColIndex
            ContentFirstColIndex = ContentLastColIndex
            ContentLastColIndex = TmpColIndex
        End If
    'Reject content-column blocks that do not leave room for separator + hidden block
        If ContentLastColIndex > MaxCol - 2 Then
            Err.Raise vbObjectError + 2023, PROC_NAME, _
                "ContentColumns must leave room for a separator column and at least one hidden trailing column."
        End If
    'Reject content-column blocks that end before column B
        If ContentLastColIndex < 2 Then
            Err.Raise vbObjectError + 2024, PROC_NAME, _
                "ContentColumns must extend at least through column B."
        End If
    'Resolve the normalized content-column address
        EffectiveContentColumns = DEMO_Sheet_ColumnLetter(ContentFirstColIndex) & ":" & _
            DEMO_Sheet_ColumnLetter(ContentLastColIndex)

'-------------------------------------------------------------------------------
' DERIVE SEPARATOR / HIDDEN COLUMN LOGIC
'-------------------------------------------------------------------------------
    'Derive the separator column as the next column after the content block
        EffectiveSeparatorColIndex = ContentLastColIndex + 1
    'Derive the first hidden column as the column after the separator
        EffectiveHideFromColIndex = EffectiveSeparatorColIndex + 1
    'Resolve the effective separator-column address
        EffectiveSeparatorColumns = DEMO_Sheet_ColumnLetter(EffectiveSeparatorColIndex) & ":" & _
            DEMO_Sheet_ColumnLetter(EffectiveSeparatorColIndex)
    'Resolve the effective first hidden-column text
        EffectiveHideColumnsFrom = DEMO_Sheet_ColumnLetter(EffectiveHideFromColIndex)

'-------------------------------------------------------------------------------
' VALIDATE ROW-HIDE REQUEST
'-------------------------------------------------------------------------------
    'Reject invalid row-hide requests
        If HideRowsFrom < 1 Or HideRowsFrom > MaxRow Then
            Err.Raise vbObjectError + 2019, PROC_NAME, _
                "HideRowsFrom must be between 1 and the worksheet last row."
        End If
    'Reject scroll-area restriction requests that would leave no visible rows
        If RestrictScrollAreaToVisible Then
            If HideRowsFrom = 1 Then
                Err.Raise vbObjectError + 2020, PROC_NAME, _
                    "RestrictScrollAreaToVisible requires at least one visible worksheet row."
            End If
        End If

'-------------------------------------------------------------------------------
' APPLY GLOBAL SHEET FORMATTING
'-------------------------------------------------------------------------------
    'Apply the standard tab color
        WS.Tab.Color = DEMO_COLOR_ACCENT
    'Apply base cell formatting
        With WS.Cells
            .Interior.Pattern = xlNone
            .Font.Name = "Aptos"
            .Font.Size = 9
            .HorizontalAlignment = xlLeft
            .VerticalAlignment = xlCenter
            .WrapText = False
        End With

'-------------------------------------------------------------------------------
' APPLY COLUMN / ROW LAYOUT
'-------------------------------------------------------------------------------
    'Apply the configured left-margin column widths
        If VBA.Len(VBA.Trim$(LeftMarginColumns)) > 0 Then
            WS.Columns(LeftMarginColumns).ColumnWidth = LeftMarginColumnWidth
        End If
    'Apply the configured main content-block widths
        WS.Columns(EffectiveContentColumns).ColumnWidth = ContentColumnWidth
    'Apply the derived separator-column width
        WS.Columns(EffectiveSeparatorColumns).ColumnWidth = SeparatorColumnWidth
    'Apply the configured title-row height
        WS.Rows(1).RowHeight = TitleRowHeight
    'Apply the configured subtitle-row height
        WS.Rows(2).RowHeight = SubTitleRowHeight
    'Apply the configured body-row height range
        WS.Rows(VBA.CStr(BodyRowFrom) & ":" & VBA.CStr(BodyRowTo)).RowHeight = BodyRowHeight

'-------------------------------------------------------------------------------
' RESOLVE TITLE / SUBTITLE BANDS
'-------------------------------------------------------------------------------
    'Resolve the title-band range from column B to the last content column
        Set TitleBandRange = WS.Range("B1:" & DEMO_Sheet_ColumnLetter(ContentLastColIndex) & "1")
    'Resolve the subtitle-band range from column B to the last content column
        Set SubTitleBandRange = WS.Range("B2:" & DEMO_Sheet_ColumnLetter(ContentLastColIndex) & "2")

'-------------------------------------------------------------------------------
' FORMAT TITLE / SUBTITLE BANDS
'-------------------------------------------------------------------------------
    'Write and format the title band
        DEMO_Write_BandHeader _
            TargetRange:=TitleBandRange, _
            HeaderText:=Title, _
            FillColor:=DEMO_COLOR_TITLE_FILL, _
            FontColor:=DEMO_COLOR_TITLE_FONT, _
            FontSize:=14, _
            IsBold:=True, _
            IsBorder:=True, _
            IsCentered:=False

    'Write and format the subtitle band
        DEMO_Write_BandHeader _
            TargetRange:=SubTitleBandRange, _
            HeaderText:=SubTitle, _
            FillColor:=DEMO_COLOR_ACCENT, _
            FontColor:=DEMO_COLOR_SUBTITLE_FONT, _
            FontSize:=16, _
            IsBold:=True, _
            IsBorder:=True, _
            IsCentered:=False

'-------------------------------------------------------------------------------
' HIDE TRAILING ROWS / COLUMNS
'-------------------------------------------------------------------------------
    'Hide all rows from HideRowsFrom to the final worksheet row when requested
        If HideRowsFrom < MaxRow Then
            WS.Rows(VBA.CStr(HideRowsFrom) & ":" & VBA.CStr(MaxRow)).Hidden = True
        End If
    'Hide all columns from the derived first hidden column to the final worksheet column
        If EffectiveHideFromColIndex <= MaxCol Then
            WS.Range(WS.Columns(EffectiveHideFromColIndex), WS.Columns(MaxCol)).EntireColumn.Hidden = True
        End If

'-------------------------------------------------------------------------------
' APPLY SCROLL AREA
'-------------------------------------------------------------------------------
    'Compute the last visible worksheet row
        If HideRowsFrom < MaxRow Then
            LastVisibleRow = HideRowsFrom - 1
        Else
            LastVisibleRow = MaxRow
        End If
    'Compute the last visible worksheet column
        LastVisibleCol = EffectiveHideFromColIndex - 1
    'Apply or clear the worksheet scroll area
        If RestrictScrollAreaToVisible Then
            ScrollAreaAddress = WS.Range(WS.Cells(1, 1), WS.Cells(LastVisibleRow, LastVisibleCol)).Address
            WS.ScrollArea = ScrollAreaAddress
        Else
            WS.ScrollArea = vbNullString
        End If

'-------------------------------------------------------------------------------
' APPLY VIEW SETTINGS
'-------------------------------------------------------------------------------
    'Apply window-level view settings only when the target workbook is active
        If Wb Is ActiveWorkbook Then
            'Capture the prior active-sheet / selection / scroll context on a best-effort basis
            On Error Resume Next
            Set PriorActiveSheet = ActiveSheet
            Set PriorSelection = Selection
            PriorScrollRow = ActiveWindow.ScrollRow
            PriorScrollColumn = ActiveWindow.ScrollColumn
            HasPriorContext = Not PriorActiveSheet Is Nothing
            On Error GoTo CleanFail
            'Activate the target sheet in the current window
            WS.Activate
            'Apply active-window and application-level view settings
            With ActiveWindow
                .DisplayGridlines = Not HideGridlines
                .DisplayHeadings = ShowHeadings
                .DisplayHorizontalScrollBar = ShowHorizontalScrollBar
                .DisplayVerticalScrollBar = ShowVerticalScrollBar

                If ZoomPercent <> 0 Then .Zoom = ZoomPercent

                .FreezePanes = False
                .SplitColumn = 0

                If IsFrozenPane Then
                    WS.Range("A" & VBA.CStr(FreezeAtRow)).Select
                    .FreezePanes = True
                Else
                    .SplitRow = 0
                End If
            End With

            'Apply formula-bar visibility
            Application.DisplayFormulaBar = ShowFormulaBar

            'Restore the prior active-sheet / selection / scroll context on a best-effort basis
            If HasPriorContext Then
                On Error Resume Next
                If Not PriorActiveSheet Is Nothing Then PriorActiveSheet.Activate
                If Not PriorSelection Is Nothing Then PriorSelection.Select
                ActiveWindow.ScrollRow = PriorScrollRow
                ActiveWindow.ScrollColumn = PriorScrollColumn
                On Error GoTo CleanFail
            End If

        End If

'-------------------------------------------------------------------------------
' EXIT PROCEDURE
'-------------------------------------------------------------------------------
CleanExit:
    'Release the local object references
        Set PriorSelection = Nothing
        Set PriorActiveSheet = Nothing
        Set SubTitleBandRange = Nothing
        Set TitleBandRange = Nothing
        Set WS = Nothing
        Set Wb = Nothing
    'Re-raise the captured error after cleanup when needed
        If SavedErrNum <> 0 Then
            Err.Raise SavedErrNum, SavedErrSrc, SavedErrDesc
        End If
    'Leave before the error handler
        Exit Sub

'-------------------------------------------------------------------------------
' ERROR HANDLER
'-------------------------------------------------------------------------------
CleanFail:
    'Capture the original error before cleanup
        SavedErrNum = Err.Number
        SavedErrSrc = Err.Source
        SavedErrDesc = Err.Description
    'Continue through the centralized cleanup path
        Resume CleanExit

End Sub

'-------------------------------------------------------------------------------
'
'                                PRIVATE HELPERS
'
'-------------------------------------------------------------------------------

Private Function DEMO_Sheet_ColumnLetter( _
    ByVal ColIndex As Long) _
    As String
'
'-------------------------------------------------------------------------------
'                                 COLUMN LETTER
'-------------------------------------------------------------------------------
' PURPOSE
'   Returns the Excel column letter for a 1-based column index.
'
' WHY THIS EXISTS
'   Some layout logic derives column positions numerically and then needs a
'   stable A1-style column label.
'
' INPUTS
'   ColIndex
'     1-based worksheet column index.
'
' RETURNS
'   String
'     Excel column letter text.
'
' BEHAVIOR
'   Converts the index to base-26 letters, most significant letter first
'
' ERROR POLICY
'   Raises when ColIndex is less than 1.
'
' DEPENDENCIES
'   None
'
' NOTES
'   None
'
' Author: Daniele Penza
' Updated: 2026-04-24
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME As String = "M_DEMO_BUILDER.DEMO_Sheet_ColumnLetter"

    Dim WorkingIndex        As Long          'Working column index
    Dim Remainder           As Long          'Current base-26 remainder
    Dim LetterText          As String        'Accumulated column text

'-------------------------------------------------------------------------------
' VALIDATE
'-------------------------------------------------------------------------------
    'Reject invalid column indices
        If ColIndex < 1 Then
            Err.Raise vbObjectError + 2025, PROC_NAME, _
                "Column index must be >= 1."
        End If

'-------------------------------------------------------------------------------
' CONVERT INDEX TO LETTER
'-------------------------------------------------------------------------------
    'Initialize the working index
        WorkingIndex = ColIndex

    'Convert the numeric column index to Excel letter notation
        Do While WorkingIndex > 0
            Remainder = (WorkingIndex - 1) Mod 26
            LetterText = VBA.Chr$(65 + Remainder) & LetterText
            WorkingIndex = (WorkingIndex - 1) \ 26
        Loop

'-------------------------------------------------------------------------------
' ASSIGN RESULT
'-------------------------------------------------------------------------------
    'Return the resolved column letter
        DEMO_Sheet_ColumnLetter = LetterText

End Function

Private Function DEMO_Sheet_CaptureProtectionState( _
    ByVal WS As Worksheet) _
    As tSheetProtectionState
'
'-------------------------------------------------------------------------------
'                        CAPTURE SHEET PROTECTION STATE
'-------------------------------------------------------------------------------
' PURPOSE
'   Captures the main worksheet protection flags and Allow* permissions exposed
'   by Excel.
'
' WHY THIS EXISTS
'   DEMO_Sheet_Reset can temporarily unprotect a worksheet and later re-protect
'   it. Capturing the accessible protection state first allows a more faithful
'   restoration afterward.
'
' INPUTS
'   WS
'     Worksheet whose protection state should be captured.
'
' RETURNS
'   tSheetProtectionState
'     Snapshot of the accessible worksheet protection state.
'
' BEHAVIOR
'   Returns a zero state for a missing or unprotected sheet, otherwise the
'   protection flags and the Allow* permissions
'
' ERROR POLICY
'   Raises errors normally
'
' DEPENDENCIES
'   tSheetProtectionState
'
' NOTES
'   Excel does not expose UserInterfaceOnly, so it is not captured
'
' Author: Daniele Penza
' Updated: 2026-04-24
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME As String = "M_DEMO_BUILDER.DEMO_Sheet_CaptureProtectionState"

    Dim StateOut            As tSheetProtectionState   'Captured protection state

'-------------------------------------------------------------------------------
' VALIDATE
'-------------------------------------------------------------------------------
    'Return the default zero state when no worksheet was supplied
        If WS Is Nothing Then
            DEMO_Sheet_CaptureProtectionState = StateOut
            Exit Function
        End If

'-------------------------------------------------------------------------------
' CAPTURE CORE STATE
'-------------------------------------------------------------------------------
    'Capture whether the worksheet is protected on entry
        StateOut.WasProtected = WS.ProtectContents Or _
            WS.ProtectDrawingObjects Or _
            WS.ProtectScenarios

    'Leave after the core flag when the sheet is not protected
        If Not StateOut.WasProtected Then
            DEMO_Sheet_CaptureProtectionState = StateOut
            Exit Function
        End If

'-------------------------------------------------------------------------------
' CAPTURE EXPOSED PROTECTION FLAGS
'-------------------------------------------------------------------------------
    'Capture the main protection flags exposed by Excel
        StateOut.ProtectDrawingObjects = WS.ProtectDrawingObjects
        StateOut.ProtectContents = WS.ProtectContents
        StateOut.ProtectScenarios = WS.ProtectScenarios

    'Capture the Allow* permission flags exposed by Excel
        With WS.Protection
            StateOut.AllowFormattingCells = .AllowFormattingCells
            StateOut.AllowFormattingColumns = .AllowFormattingColumns
            StateOut.AllowFormattingRows = .AllowFormattingRows

            StateOut.AllowInsertingColumns = .AllowInsertingColumns
            StateOut.AllowInsertingRows = .AllowInsertingRows
            StateOut.AllowInsertingHyperlinks = .AllowInsertingHyperlinks

            StateOut.AllowDeletingColumns = .AllowDeletingColumns
            StateOut.AllowDeletingRows = .AllowDeletingRows

            StateOut.AllowSorting = .AllowSorting
            StateOut.AllowFiltering = .AllowFiltering
            StateOut.AllowUsingPivotTables = .AllowUsingPivotTables
        End With

'-------------------------------------------------------------------------------
' ASSIGN RESULT
'-------------------------------------------------------------------------------
    'Return the captured worksheet protection state
        DEMO_Sheet_CaptureProtectionState = StateOut

End Function

Private Sub DEMO_Sheet_ReProtectFromState( _
    ByVal WS As Worksheet, _
    ByVal ProtectPassword As String, _
    ByRef StateIn As tSheetProtectionState)
'
'-------------------------------------------------------------------------------
'                          RE-PROTECT SHEET FROM STATE
'-------------------------------------------------------------------------------
' PURPOSE
'   Re-protects a worksheet using a previously captured protection snapshot.
'
' WHY THIS EXISTS
'   DEMO_Sheet_Reset should restore the main protection flags and Allow*
'   permissions it can observe, instead of re-protecting with a minimal default
'   call only.
'
' INPUTS
'   WS
'     Worksheet to re-protect.
'
'   ProtectPassword
'     Password to pass back into Worksheet.Protect.
'
'   StateIn
'     Previously captured protection state.
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Does nothing for a missing sheet or a state that was not protected,
'   otherwise calls Worksheet.Protect with every captured flag
'
' ERROR POLICY
'   Raises errors normally, including a wrong password
'
' DEPENDENCIES
'   tSheetProtectionState
'
' NOTES
'   Excel does not expose the prior UserInterfaceOnly state for an already
'   protected worksheet, so this helper cannot restore that flag.
'
' Author: Daniele Penza
' Updated: 2026-04-24
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' VALIDATE
'-------------------------------------------------------------------------------
    'Leave when no worksheet was supplied
        If WS Is Nothing Then
            Exit Sub
        End If

    'Leave when the captured state says the sheet was not protected
        If Not StateIn.WasProtected Then
            Exit Sub
        End If

'-------------------------------------------------------------------------------
' APPLY PROTECTION
'-------------------------------------------------------------------------------
    'Re-protect the worksheet using the captured accessible protection flags
        WS.Protect Password:=ProtectPassword, _
            DrawingObjects:=StateIn.ProtectDrawingObjects, _
            Contents:=StateIn.ProtectContents, _
            Scenarios:=StateIn.ProtectScenarios, _
            AllowFormattingCells:=StateIn.AllowFormattingCells, _
            AllowFormattingColumns:=StateIn.AllowFormattingColumns, _
            AllowFormattingRows:=StateIn.AllowFormattingRows, _
            AllowInsertingColumns:=StateIn.AllowInsertingColumns, _
            AllowInsertingRows:=StateIn.AllowInsertingRows, _
            AllowInsertingHyperlinks:=StateIn.AllowInsertingHyperlinks, _
            AllowDeletingColumns:=StateIn.AllowDeletingColumns, _
            AllowDeletingRows:=StateIn.AllowDeletingRows, _
            AllowSorting:=StateIn.AllowSorting, _
            AllowFiltering:=StateIn.AllowFiltering, _
            AllowUsingPivotTables:=StateIn.AllowUsingPivotTables

End Sub
