Attribute VB_Name = "M_DP_DEMO"
Option Explicit

'
'-------------------------------------------------------------------------------
' MODULE: M_DP_DEMO
'-------------------------------------------------------------------------------
' PURPOSE
'   Builds the DatePicker demo worksheet from code, so the demo surface can be
'   recreated on demand in any workbook rather than existing only as content
'   inside a tracked binary
'
' WHY THIS EXISTS
'   The demo sheet was previously hand-built and lived only inside
'   demo/DATEPICKER.xlsm. That had two consequences:
'
'     - Ribbon_Demo resolved the sheet from ThisWorkbook, so the Ribbon demo
'       button worked when the code was embedded in the demo workbook and
'       failed in the .xlam, which has no worksheets at all
'
'     - the demo had no reviewable source. A change to it appeared in a pull
'       request as a binary diff and nothing else
'
'   This module removes both. The demo is now composed from the demo builder
'   modules (M_DEMO_*) into a caller-supplied workbook, which means the add-in
'   can build it into whatever the user has open
'
' INPUTS
'   None at module level
'
' RETURNS
'   Nothing at module level
'
' BEHAVIOR
'   Builds the demo worksheet, and in the release demo workbook a Start sheet,
'   from the demo builder primitives into the target workbook. An existing
'   sheet is rebuilt in place rather than duplicated
'
'   The Start sheet is a cover (#312): version label, title, build block,
'   links, lines on how to start, a macro notice in the release workbook, and a
'   mosaic of cell fills generated from a fixed seed. The add-in's Demo command
'   gets the same cover, without the notice, in the workbook it creates. The
'   mosaic runs past the edges of the window, so no grey area shows beside it
'   (#368), and the text block is zoomed to the window when macros run
'
' ERROR POLICY
'   The builders raise a descriptive runtime error to the caller.
'   DP_Demo_PrepareReleaseWorkbook returns errors as text instead, and
'   DP_Demo_FillTableColumn reports them in a message box because a worksheet
'   button reaches it
'
' DEPENDENCIES
'   M_DEMO_FASTMODE
'     DEMO_FastMode_Begin / DEMO_FastMode_End / DEMO_FastMode_ResolveFailure
'   M_DEMO_BUILDER
'     DEMO_Sheet_BuildTemplate
'   M_DEMO_FORMAT
'     DEMO_Write_BandHeader
'     DEMO_Format_Labels
'     DEMO_Format_InputCell
'     DEMO_Format_OutputCell
'     DEMO_SetRangeBorder
'     DEMO_COLOR_INPUT_FILL
'   M_DEMO_TABLE
'     DEMO_Create_TableSection
'     DEMO_Table_AppendRow
'   M_DEMO_BUTTONS
'     DEMO_Btn_Add
'
' NOTES
'   Sample dates are literal rather than derived from the current date. The
'   Format Showcase section demonstrates how specific number formats render, and
'   a shifting sample would make the rendered values inconsistent with the format
'   strings beside them
'
'   The locale-dependent long-date sample renders in the user's Excel language.
'   That is intentional: it demonstrates the UseLocalNames setting
'
' PUBLIC SURFACE
'   - DP_Demo_CreateDemoSheet
'   - DP_Demo_EnsureDemoSheet (run by name from M_DP_Core, #86)
'   - DP_Demo_IsInstalled (run by name from M_DP_Core, #86)
'   - DP_Demo_FillTableColumn
'   - DP_Demo_CreateStartSheet
'   - DP_Demo_PrepareReleaseWorkbook (release demo build, #222)
'
' EXPECTED DEMO SHEET
'   - Worksheet name: DATE PICKER DEMO
'   - Release demo workbook, and a workbook created by the add-in's Demo
'     command: a visible Start sheet, the cover, before it
'
' DEMO SEMANTICS
'   Green cells qualify for the in-grid icon and yellow cells do not; a legend
'   at the top of the sheet says so. Each section states what the picker
'   should do when one of its cells is selected, so the sheet doubles as a
'   manual acceptance checklist
'
' DEMO SHEET LAYOUT
'   Top to bottom, since #92:
'   - Row 4: a one-line introduction
'   - C5:F9: the try-it-first steps; H5:K9: the colour legend
'   - Rows 11 to 30: the four scenario sections, the Fill Table Column button
'     and its caption
'   - C32:K34: the technical notes, including the protected-sheet caveat
'
' TARGET WORKBOOK
'   Every routine takes an optional target workbook and defaults to
'   ActiveWorkbook, never ThisWorkbook. In the .xlam, ThisWorkbook is the
'   add-in, which cannot hold a demo sheet
'
' UPDATED
'   2026-12-24
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' PRIVATE CONSTANTS
'-------------------------------------------------------------------------------
    '-------------------------------SHEET--------------------------------------
    Private Const DEMO_SHEET_NAME               As String = "DATE PICKER DEMO"                                  'Demo worksheet name
    Private Const DEMO_TITLE                    As String = "Date / Time Picker"                                'Title band caption (#88)
    Private Const DEMO_SUBTITLE                 As String = "Demo"                                              'Subtitle band caption
    Private Const START_SHEET_NAME              As String = "Start"                                             'Release demo start worksheet name
    Private Const START_SUBTITLE                As String = "Start here"                                        'Start sheet subtitle band caption
    Private Const START_PROJECT_URL             As String = "https://github.com/danielep71/VBA-DATETIMEPICKER"  'Project home

    '-------------------------------COVER--------------------------------------
    'Start sheet cover (#312). The mosaic constants fix its pattern: change one
    'and the expected fills of the DemoBuilder suite change with it
    Private Const START_RELEASES_URL            As String = START_PROJECT_URL & "/releases"                         'Releases page
    Private Const START_MANUAL_URL              As String = START_PROJECT_URL & "/blob/main/docs/USER_MANUAL.md"    'User manual
    Private Const START_NOTICE_NAME             As String = "StartMacroNotice"                                      'Name of the notice cell; shared with M_DP_Core
    Private Const START_COVER_AREA_NAME         As String = "StartCoverArea"                                        'Name of the cover area; shared with M_DP_Core
    Private Const START_DEVELOPMENT_BUILD       As String = "Development build"                                     'Shown when no build identity is known
    Private Const START_STAMP_VERSION           As String = "DateTimePicker.Version"                                'Build stamp property: version (#16)
    Private Const START_STAMP_COMMIT            As String = "DateTimePicker.SourceCommit"                           'Build stamp property: source commit (#16)
    Private Const START_COMMIT_LENGTH           As Long = 12                                                        'Characters of the commit shown
    Private Const START_NOTICE_TEXT             As String = _
        "Macros are disabled: this sheet and its links work, but the picker, its Ribbon group and the demo need macros."   'Macro notice

    Private Const COVER_CONTENT_COLUMNS         As String = "C:DZ"              'Square columns: text block and mosaic
    Private Const COVER_CELL_WIDTH              As Double = 2.71                'Column width giving square cells
    Private Const COVER_ROW_HEIGHT              As Double = 18                  'Body row height
    Private Const COVER_BAND_HEIGHT             As Double = 6                   'Height of the two rows at the top
    Private Const COVER_PRINT_AREA              As String = "$A$1:$AO$26"       'Area printed and fitted to the window
    Private Const COVER_ZOOM_PERCENT            As Long = 115                   'Zoom saved in the file, used without macros
    Private Const COVER_NOTICE_RANGE            As String = "C4:DZ4"            'Macro notice row
    Private Const COVER_TITLE_RANGE             As String = "C7:V8"             'Title, merged

    Private Const COVER_MOSAIC_LAST_ROW         As Long = 72                    'Mosaic bottom row, past a 4K window
    Private Const COVER_MOSAIC_FIRST_COLUMN     As Long = 23                    'Mosaic left column (W)
    Private Const COVER_MOSAIC_LAST_COLUMN      As Long = 130                   'Mosaic right column (DZ), past a 4K window
    Private Const COVER_MOSAIC_LAST_BAND        As Long = 34                    'Last band of tiles; 0 is rows 1 to 4, then two rows each
    Private Const COVER_MOSAIC_TILE_COLUMNS     As Long = 3                     'Columns of one tile
    Private Const COVER_MOSAIC_DARK_COLUMNS     As Double = 34                  'Columns over which the mosaic darkens
    Private Const COVER_MOSAIC_FADE_LEFT        As Double = 14                  'Columns of the fade beside the text block
    Private Const COVER_MOSAIC_FADE_RIGHT       As Double = 9                   'Columns of the fade at the far right
    Private Const COVER_MOSAIC_FADE_BOTTOM      As Double = 5                   'Bands of the fade at the far bottom
    Private Const COVER_MOSAIC_LAST_STEP        As Long = 30                    'Darkest step; 0 is white
    Private Const COVER_MOSAIC_SEED             As Double = 312                 'Fixed seed of the pattern
    Private Const COVER_HASH_MODULUS            As Double = 2147483647#         'Prime modulus, 2^31 - 1

    Private Const COVER_COLOR_TEXT              As Long = 3415564               'Navy, RGB(12, 30, 52) - text
    Private Const COVER_COLOR_ACCENT            As Long = 6568980               'Dark blue, RGB(20, 60, 100) - label
    Private Const COVER_COLOR_MUTED             As Long = 5921370               'Grey, RGB(90, 90, 90) - headings and notes
    Private Const COVER_COLOR_NOTICE            As Long = 49407                 'Amber, RGB(255, 192, 0) - macro notice
    Private Const COVER_COLOR_TONE_0            As Long = 16116190              'RGB(222, 233, 245) - lightest tile
    Private Const COVER_COLOR_TONE_1            As Long = 14993066              'RGB(170, 198, 228)
    Private Const COVER_COLOR_TONE_2            As Long = 13079142              'RGB(102, 146, 199)
    Private Const COVER_COLOR_TONE_3            As Long = 9855028               'RGB(52, 96, 150)
    Private Const COVER_COLOR_TONE_4            As Long = 6568980               'RGB(20, 60, 100), the demo accent
    Private Const COVER_COLOR_TONE_5            As Long = 3415564               'RGB(12, 30, 52) - darkest tile

    '-------------------------------LAYOUT-------------------------------------
    Private Const DEMO_CONTENT_COLUMNS          As String = "C:K"               'Content columns
    Private Const DEMO_CONTENT_WIDTH            As Double = 22                  'Content column width
    Private Const DEMO_SEPARATOR_COLUMNS        As String = "L:L"               'Right separator column
    Private Const DEMO_BODY_ROW_HEIGHT          As Double = 18                  'Standard body row height
    Private Const DEMO_ZOOM_PERCENT             As Long = 100                   'Demo sheet zoom

    '------------------------------SECTIONS------------------------------------
    Private Const DEMO_INTRO_CELL               As String = "C4"                'One-line introduction
    Private Const DEMO_START_HEADER             As String = "C5:F5"             'Try-it-first heading
    Private Const DEMO_START_BODY               As String = "C6:F9"             'Try-it-first steps
    Private Const DEMO_LEGEND_HEADER            As String = "H5:K5"             'Colour legend heading
    Private Const DEMO_LEGEND_BODY              As String = "H6:K9"             'Colour legend rows
    Private Const DEMO_TOP_ROWS                 As String = "4:9"               'Rows of the top block
    Private Const DEMO_TOP_TALL_ROWS            As String = "6:7"               'Top rows holding two lines
    Private Const DEMO_TOP_ROW_HEIGHT           As Double = 18                  'Height of a one-line top row
    Private Const DEMO_TALL_ROW_HEIGHT          As Double = 30                  'Height of a two-line row
    Private Const DEMO_SINGLE_HEADER            As String = "C11:F11"           'Single-cell section band
    Private Const DEMO_SINGLE_COLUMNS           As String = "C12:F12"           'Single-cell column headers
    Private Const DEMO_SINGLE_BODY              As String = "C13:F19"           'Single-cell body
    Private Const DEMO_SINGLE_INPUTS            As String = "D13:D19"           'Single-cell input column

    Private Const DEMO_FORMAT_HEADER            As String = "H11:K11"           'Format showcase band
    Private Const DEMO_FORMAT_COLUMNS           As String = "H12:K12"           'Format showcase column headers
    Private Const DEMO_FORMAT_BODY              As String = "H13:K19"           'Format showcase body
    Private Const DEMO_FORMAT_SAMPLES           As String = "I13:I19"           'Format showcase sample column

    Private Const DEMO_MULTI_HEADER             As String = "C21:F21"           'Multi-cell section band
    Private Const DEMO_MULTI_COLUMNS            As String = "C22:F22"           'Multi-cell column headers
    Private Const DEMO_MULTI_BODY               As String = "C23:F27"           'Multi-cell body
    Private Const DEMO_MULTI_INPUTS             As String = "D23:D27"           'Multi-cell input column

    Private Const DEMO_TABLE_HEADER             As String = "H21:K21"           'Table section band
    Private Const DEMO_TABLE_TOPLEFT            As String = "H22"               'Table header top-left cell
    Private Const DEMO_TABLE_NAME               As String = "tblDatePickerDemo" 'ListObject name
    Private Const DEMO_TABLE_STYLE              As String = "TableStyleMedium2" 'ListObject style
    Private Const DEMO_TABLE_ROWS               As Long = 5                     'Sample rows appended
    Private Const DEMO_TABLE_CAPTION            As String = "I29:K30"           'Write-scope caption beside the button
    Private Const DEMO_TABLE_CAPTION_ROWS       As String = "29:30"             'Rows of the button and its caption
    Private Const DEMO_TABLE_CAPTION_HEIGHT     As Double = 24                  'Height of each caption row

    Private Const DEMO_NOTES_HEADER             As String = "C32:K32"           'Technical notes band
    Private Const DEMO_NOTES_PROTECTION         As String = "C33:K33"           'Protected-sheet caveat
    Private Const DEMO_NOTES_ACCEPTANCE         As String = "C34:K34"           'Acceptance-use note
    Private Const DEMO_NOTES_BODY_ROWS          As String = "33:34"             'Rows of the two notes

    '-------------------------------COLOURS------------------------------------
    'The builder has no green. DEMO_COLOR_INPUT_FILL is pale yellow and is kept
    'for cells that must NOT qualify, so the two states are distinguishable at
    'a glance
    Private Const DEMO_COLOR_QUALIFY            As Long = 14806246              'Pale green - cell should qualify
    Private Const DEMO_COLOR_NOTES              As Long = 15921906              'Light grey - legend and notes
    Private Const DEMO_COLOR_INFO               As Long = 16777215              'White - information cell
    Private Const DEMO_COLOR_SECONDARY_BAND     As Long = 5921370               'Grey, RGB(90, 90, 90) - secondary band
    Private Const DEMO_COLOR_INTRO_TEXT         As Long = 6568980               'Dark blue, RGB(20, 60, 100) - intro
    Private Const DEMO_COLOR_HINT_TEXT          As Long = 5921370               'Grey, RGB(90, 90, 90) - pointer line

    '------------------------------COLUMN WIDTHS-------------------------------
    Private Const DEMO_WIDTH_SCENARIO           As Double = 26                  'Scenario caption columns
    Private Const DEMO_WIDTH_VALUE              As Double = 16                  'Input and sample columns
    Private Const DEMO_WIDTH_EXPECTED           As Double = 17                  'Expected verdict columns
    Private Const DEMO_WIDTH_NOTES              As Double = 40                  'Notes column
    Private Const DEMO_WIDTH_FORMAT             As Double = 22                  'Format string column

    '-------------------------------FORMATS------------------------------------
    Private Const DEMO_FORMAT_DATE              As String = "dd/mm/yyyy"            'Standard demo date format
    Private Const DEMO_FORMAT_DATETIME          As String = "dd/mm/yyyy hh:mm:ss"   'Standard demo datetime format


'
'-------------------------------------------------------------------------------
'
'                              PUBLIC ENTRY POINTS
'
'-------------------------------------------------------------------------------
'

Public Sub DP_Demo_CreateDemoSheet( _
    Optional ByVal TargetWorkbook As Workbook = Nothing)
'
'-------------------------------------------------------------------------------
'                               CREATE DEMO SHEET
'-------------------------------------------------------------------------------
' PURPOSE
'   Builds or rebuilds the DatePicker demo worksheet in the target workbook
'
' WHY THIS EXISTS
'   The demo surface needs a single repeatable builder so it can be recreated
'   from the add-in, from an embedded copy, or from a fresh workbook, without
'   depending on a tracked binary that has no reviewable diff
'
' INPUTS
'   TargetWorkbook
'     Workbook to build into. Defaults to ActiveWorkbook when omitted
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Enters a fast-mode scope, rebuilds the demo template, writes the top block
'   (introduction, try-it-first steps and colour legend), the four demo sections
'   and the technical notes below them, activates the sheet, and restores
'   Application state through a single cleanup path
'
'   An existing demo sheet is rebuilt in place rather than duplicated
'
' ERROR POLICY
'   Raises a descriptive runtime error to the caller
'
'   Cleanup is best-effort and must not overwrite the original error
'
'   Cursor positioning is cosmetic and is suppressed. A build that produced the
'   sheet correctly must not fail because the sheet could not be activated
'
' DEPENDENCIES
'   DP_Demo_ResolveTargetWorkbook
'   DEMO_FastMode_Begin / DEMO_FastMode_End
'   DEMO_Sheet_BuildTemplate
'   DP_Demo_WriteInstructions
'   DP_Demo_WriteLegend
'   DP_Demo_BuildSingleCellSection
'   DP_Demo_BuildFormatShowcaseSection
'   DP_Demo_BuildMultiCellSection
'   DP_Demo_BuildTableSection
'   DP_Demo_WriteTechnicalNotes
'
' NOTES
'   The target workbook is resolved from ActiveWorkbook, never ThisWorkbook, so
'   the routine behaves identically whether the code is embedded or loaded as an
'   add-in
'
'   The sheet reads top to bottom as what this is, how to try it, what the
'   colours mean, the scenarios, then the technical notes (#92)
'
' Author: Daniele Penza
' Updated: 2026-12-24
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME         As String = "M_DP_DEMO.DP_Demo_CreateDemoSheet"

    Dim Wb                      As Workbook             'Resolved target workbook
    Dim WS                      As Worksheet            'Demo worksheet
    Dim FastModeState           As tDEMOFastModeState   'Saved Application-state snapshot
    Dim ResolvedErrNumber       As Long                 'Number the operation must report
    Dim ResolvedErrDescription  As String               'Description the operation must report
    Dim SavedErrNumber          As Long                 'Captured error number
    Dim SavedErrDescription     As String               'Captured error description
    Dim HandlerStep             As String               'Current handler step for diagnostics

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
        On Error GoTo CleanFail
        HandlerStep = "Resolve target workbook"

    'Resolve the workbook that will receive the demo sheet
        Set Wb = DP_Demo_ResolveTargetWorkbook(TargetWorkbook)

    'Capture and apply fast-mode Application settings. The record tracks whether
    'fast mode is active, so no separate local flag is kept: two places holding
    'the same fact is how they come to disagree
        HandlerStep = "Enter fast mode"
        DEMO_FastMode_Begin FastModeState

    'Show the wait cursor while the sheet is rebuilt
        Application.Cursor = xlWait

'-------------------------------------------------------------------------------
' BUILD TEMPLATE
'-------------------------------------------------------------------------------
    'Build or rebuild the standard demo template
        HandlerStep = "Build sheet template"
    'Named arguments are used so only the values that differ from the builder
    'defaults appear here. Passing all twenty-six positionally, one per line,
    'exceeds the VBA limit of twenty-five line continuations in one statement
        DEMO_Sheet_BuildTemplate _
            WS_Name:=DEMO_SHEET_NAME, Title:=DEMO_TITLE, SubTitle:=DEMO_SUBTITLE, _
            TargetWorkbook:=Wb, _
            ContentColumns:=DEMO_CONTENT_COLUMNS, ContentColumnWidth:=DEMO_CONTENT_WIDTH, _
            SeparatorColumns:=DEMO_SEPARATOR_COLUMNS, _
            BodyRowHeight:=DEMO_BODY_ROW_HEIGHT, ZoomPercent:=DEMO_ZOOM_PERCENT

    'Resolve the demo sheet after template preparation
        HandlerStep = "Resolve demo sheet"
        Set WS = Wb.Worksheets(DEMO_SHEET_NAME)

    'Apply per-column widths. The template applies one width across the content
    'block, which leaves the Notes column too narrow to read
        HandlerStep = "Apply column widths"
        WS.Columns("C").ColumnWidth = DEMO_WIDTH_SCENARIO
        WS.Columns("D").ColumnWidth = DEMO_WIDTH_VALUE
        WS.Columns("E").ColumnWidth = DEMO_WIDTH_EXPECTED
        WS.Columns("F").ColumnWidth = DEMO_WIDTH_NOTES
        WS.Columns("H").ColumnWidth = DEMO_WIDTH_SCENARIO
        WS.Columns("I").ColumnWidth = DEMO_WIDTH_VALUE
        WS.Columns("J").ColumnWidth = DEMO_WIDTH_FORMAT
        WS.Columns("K").ColumnWidth = DEMO_WIDTH_EXPECTED

'-------------------------------------------------------------------------------
' BUILD SECTIONS
'-------------------------------------------------------------------------------
    'Write the introduction and the try-it-first steps
        HandlerStep = "Write instructions"
        DP_Demo_WriteInstructions WS

    'Write the colour legend beside the steps
        HandlerStep = "Write legend"
        DP_Demo_WriteLegend WS

    'Build the basic single-cell scenario section
        HandlerStep = "Build single-cell section"
        DP_Demo_BuildSingleCellSection WS

    'Build the number-format showcase section
        HandlerStep = "Build format showcase section"
        DP_Demo_BuildFormatShowcaseSection WS

    'Build the multi-cell selection section
        HandlerStep = "Build multi-cell section"
        DP_Demo_BuildMultiCellSection WS

    'Build the Excel Table section
        HandlerStep = "Build table section"
        DP_Demo_BuildTableSection WS

    'Write the technical notes below the sections
        HandlerStep = "Write technical notes"
        DP_Demo_WriteTechnicalNotes WS

'-------------------------------------------------------------------------------
' FINALIZE
'-------------------------------------------------------------------------------
    'Position the cursor on the first demo input cell. A Range cannot be selected
    'unless its sheet is active, and the sheet cannot be activated unless the
    'workbook has a window, so both are checked before selecting
        HandlerStep = "Finalize"
        If Wb.Windows.Count > 0 Then
            'Suppress selection failures because cursor position is cosmetic and
            'must not fail a build that has already completed
            On Error Resume Next
            Wb.Activate
            WS.Activate
            WS.Range("D13").Select
            Err.Clear
            On Error GoTo CleanFail
        End If

'-------------------------------------------------------------------------------
' EXIT PROCEDURE
'-------------------------------------------------------------------------------
CleanExit:
    'Suppress cleanup failures so they cannot mask a real error
        On Error Resume Next
    'Restore the default cursor
        Application.Cursor = xlDefault
    'Restore the captured Application state. End is inert on a record that never
    'captured anything, so it is safe after a Begin that failed and rolled itself
    'back, and safe if it somehow runs twice
        DEMO_FastMode_End FastModeState
    'Release object references
        Set WS = Nothing
        Set Wb = Nothing
    'Clear any suppressed cleanup error
        Err.Clear
        On Error GoTo 0

    'Resolve the outcome from the build failure, if any, and from whatever the
    'fast-mode transaction could not roll back or restore. A build that
    'succeeded while Excel was left with events off, calculation manual or
    'alerts suppressed is not a successful operation: the sheet may be visible
    'and correct, and the session is still damaged
        If DEMO_FastMode_ResolveFailure(SavedErrNumber, _
            "Demo sheet creation failed: " & SavedErrDescription, _
            FastModeState, ResolvedErrNumber, ResolvedErrDescription) Then
            Err.Raise ResolvedErrNumber, _
                PROC_NAME & " | Step=" & HandlerStep, _
                ResolvedErrDescription
        End If

    'Exit after a successful build
        Exit Sub

'-------------------------------------------------------------------------------
' ERROR HANDLER
'-------------------------------------------------------------------------------
CleanFail:
    'Capture the escaping error before any On Error statement resets Err
        SavedErrNumber = Err.Number
        SavedErrDescription = Err.Description
    'Route through the single cleanup path
        Resume CleanExit

End Sub

Public Function DP_Demo_EnsureDemoSheet( _
    Optional ByVal TargetWorkbook As Workbook = Nothing) As Worksheet
'
'-------------------------------------------------------------------------------
'                               ENSURE DEMO SHEET
'-------------------------------------------------------------------------------
' PURPOSE
'   Returns the demo worksheet, building it first when it does not exist
'
' WHY THIS EXISTS
'   The Ribbon demo button should work in the add-in, where no demo sheet exists
'   until one is created. Callers need a single routine that resolves the sheet
'   without having to decide whether a build is required
'
' INPUTS
'   TargetWorkbook
'     Workbook to search and, if necessary, build into. Defaults to
'     ActiveWorkbook when omitted
'
' RETURNS
'   The demo worksheet
'
' BEHAVIOR
'   Returns an existing demo sheet unchanged. Builds one when it is missing, then
'   returns it
'
'   When this code runs in the add-in and has just built the demo sheet, the
'   workbook is the one the Ribbon Demo command created. Its first sheet, Start,
'   is then rebuilt as the cover, without the macro notice, and zoomed to fill
'   the window (#312)
'
' ERROR POLICY
'   Raises a descriptive runtime error when no workbook is available or the sheet
'   cannot be built
'
' DEPENDENCIES
'   DP_Demo_ResolveTargetWorkbook
'   DP_Demo_TryGetDemoSheet
'   DP_Demo_CreateDemoSheet
'   DP_Demo_CreateStartSheet
'   M_DemoSheet_FitStartSheet of M_DP_Core
'
' NOTES
'   An existing sheet is never rebuilt. A user who has entered values into the
'   demo would lose them, and this routine is reached from a Ribbon button where
'   that would be unexpected
'
'   Call DP_Demo_CreateDemoSheet directly to force a rebuild
'
'   M_DP_Core creates that workbook with a plain Start sheet, because production
'   code must compile without the demo package (#86). The cover comes from here
'
' Author: Daniele Penza
' Updated: 2026-12-19
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME     As String = "M_DP_DEMO.DP_Demo_EnsureDemoSheet"

    Dim Wb              As Workbook     'Resolved target workbook
    Dim WS              As Worksheet    'Resolved demo worksheet

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
    'Route failures to the error handler
        On Error GoTo ErrorHandler
    'Resolve the workbook that should hold the demo sheet
        Set Wb = DP_Demo_ResolveTargetWorkbook(TargetWorkbook)

'-------------------------------------------------------------------------------
' RETURN EXISTING SHEET
'-------------------------------------------------------------------------------
    'Return the existing demo sheet unchanged when it is present
        Set WS = DP_Demo_TryGetDemoSheet(Wb)
        If Not WS Is Nothing Then
            Set DP_Demo_EnsureDemoSheet = WS
            Exit Function
        End If

'-------------------------------------------------------------------------------
' BUILD MISSING SHEET
'-------------------------------------------------------------------------------
    'Build the demo sheet into the resolved workbook
        DP_Demo_CreateDemoSheet Wb
    'Resolve the newly built demo sheet
        Set WS = DP_Demo_TryGetDemoSheet(Wb)
    'Reject a build that did not produce the expected sheet
        If WS Is Nothing Then
            Err.Raise vbObjectError + 513, PROC_NAME, _
                "Demo sheet '" & DEMO_SHEET_NAME & "' was not created"
        End If

'-------------------------------------------------------------------------------
' TURN THE ADD-IN START SHEET INTO THE COVER
'-------------------------------------------------------------------------------
    'In the add-in, rebuild the Start sheet of the workbook Demo created, then
    'zoom the cover so it fills that workbook's window
        If ThisWorkbook.IsAddin Then
            If VBA.StrComp(Wb.Worksheets(1).Name, START_SHEET_NAME, vbTextCompare) = 0 Then
                DP_Demo_CreateStartSheet Wb
                M_DemoSheet_FitStartSheet Wb
            End If
        End If

'-------------------------------------------------------------------------------
' RETURN SHEET
'-------------------------------------------------------------------------------
    'Return the demo worksheet
        Set DP_Demo_EnsureDemoSheet = WS

'-------------------------------------------------------------------------------
' EXIT PROCEDURE
'-------------------------------------------------------------------------------
    'Release object references
        Set WS = Nothing
        Set Wb = Nothing
        Exit Function

'-------------------------------------------------------------------------------
' ERROR HANDLER
'-------------------------------------------------------------------------------
ErrorHandler:
    'Raise a descriptive error to the caller
        Err.Raise Err.Number, PROC_NAME, _
            "Demo sheet resolution failed: " & Err.Description

End Function

Public Function DP_Demo_IsInstalled() As Boolean

'
'-------------------------------------------------------------------------------
'                     TELL PRODUCTION THE DEMO IS INSTALLED
'-------------------------------------------------------------------------------
' PURPOSE
'   Answers True, so production code can tell that the demo modules are part
'   of the VBA project
'
' WHY THIS EXISTS
'   Production source reaches the demo only by name through Application.Run,
'   so that it compiles without the demo/ modules (#86). Running this function
'   first lets M_DP_Core.M_DemoSheet_RequireDemoPackage tell a missing demo
'   from a demo that fails while it builds
'
' INPUTS
'   None
'
' RETURNS
'   True
'
' BEHAVIOR
'   Returns True and does nothing else
'
' ERROR POLICY
'   None
'
' DEPENDENCIES
'   None
'
' NOTES
'   Must stay Public, with this name and no arguments: M_DP_Core runs it by
'   name (DP_DEMO_PROBE_MACRO), and check_source verifies that the name exists
'   here
'
' Author: Daniele Penza
' Updated: 2026-12-05
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' RETURN VALUE
'-------------------------------------------------------------------------------
    'Confirm that the demo package is installed
        DP_Demo_IsInstalled = True

End Function

Public Sub DP_Demo_CreateStartSheet( _
    Optional ByVal TargetWorkbook As Workbook = Nothing, _
    Optional ByVal BuildCaption As String = vbNullString, _
    Optional ByVal Version As String = vbNullString, _
    Optional ByVal SourceCommit As String = vbNullString, _
    Optional ByVal IsReleaseWorkbook As Boolean = False)
'
'-------------------------------------------------------------------------------
'                              CREATE START SHEET
'-------------------------------------------------------------------------------
' PURPOSE
'   Builds or rebuilds the Start worksheet as a cover and moves it to the first
'   position
'
' WHY THIS EXISTS
'   Workbook_Open hides the demo sheet, and Excel requires at least one visible
'   worksheet. The published demo workbook therefore needs a visible sheet of
'   its own (#222). Until #312 that sheet was a grey panel of instructions, and
'   a first-time reader could not tell at a glance which version the file is,
'   where to check it, or that nothing responds with macros disabled
'
' INPUTS
'   TargetWorkbook
'     Workbook to build into. Defaults to ActiveWorkbook when omitted
'
'   BuildCaption
'     Optional line identifying the build, written at the foot of the cover.
'     Omitted when empty
'
'   Version
'     Version shown on the cover. When empty, the DateTimePicker.Version custom
'     property of the workbook that holds this code, else "Development build"
'
'   SourceCommit
'     Source commit shown on the cover, cut to 12 characters. When empty, the
'     DateTimePicker.SourceCommit custom property of the workbook that holds
'     this code, else "Development build"
'
'   IsReleaseWorkbook
'     True for the release demo workbook: adds the macro notice and the lines
'     on how to open the demo. False for a workbook that the add-in's Demo
'     command created: no notice, and lines about that workbook instead
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   - Builds the Start sheet on the demo template with square cells, no
'     gridlines and no headings, clears the template's two title bands and
'     shows every row and column
'   - Writes the text block: version label, title, subtitle, scope line, build
'     block, three links, three lines on how to start and the build caption
'   - Paints the mosaic
'   - In the release workbook, writes the macro notice over it and names its
'     cell StartMacroNotice; otherwise removes that name
'   - Names the cover area StartCoverArea and sets the print layout
'   - Moves the sheet before every other worksheet
'   An existing Start sheet is rebuilt in place rather than duplicated
'
' ERROR POLICY
'   Raises a descriptive runtime error to the caller. The print layout is
'   best-effort, because page setup needs a printer driver
'
' DEPENDENCIES
'   DP_Demo_ResolveTargetWorkbook
'   DP_Demo_ResolveBuildValue
'   DEMO_Sheet_BuildTemplate
'   DP_Demo_WriteCoverText
'   DP_Demo_WriteCoverNotice
'   DP_Demo_PaintCoverMosaic
'   DP_Demo_SetCoverPrintLayout
'
' NOTES
'   The sheet is saved at COVER_ZOOM_PERCENT, which applies when macros are
'   disabled. With macros, M_DemoSheet_FitStartSheet of M_DP_Core zooms the
'   cover area to the window
'
'   Workbook_Open hides the notice row through M_DemoSheet_SetMacroNotice of
'   M_DP_Core, which shares the StartMacroNotice name with this module, so the
'   notice is seen only when macros do not run
'
'   The cover and the window rarely have the same proportions, so no zoom fills
'   both directions. Until #368 the rows and columns outside the cover were
'   hidden, and Excel showed its grey background there. Now they are shown and
'   the mosaic runs past the cover area, down to row 72 and right to column DZ,
'   which is past the edge of a 4K window at the saved zoom
'
'   #312 only added optional parameters, so a call with a workbook and a
'   caption still works
'
' Author: Daniele Penza
' Updated: 2027-01-02
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME         As String = "M_DP_DEMO.DP_Demo_CreateStartSheet"

    Dim Wb                  As Workbook     'Resolved target workbook
    Dim WS                  As Worksheet    'Start worksheet
    Dim ShownVersion        As String       'Version written on the cover
    Dim ShownCommit         As String       'Source commit written on the cover
    Dim QuotedSheet         As String       'Sheet name quoted for a reference

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
    'Route failures to the error handler
        On Error GoTo ErrorHandler
    'Resolve the workbook that will receive the Start sheet
        Set Wb = DP_Demo_ResolveTargetWorkbook(TargetWorkbook)

'-------------------------------------------------------------------------------
' RESOLVE BUILD IDENTITY
'-------------------------------------------------------------------------------
    'Resolve the version from the argument, the build stamp or the fallback
        ShownVersion = DP_Demo_ResolveBuildValue(Version, START_STAMP_VERSION)
    'Resolve the source commit the same way and keep its short form
        ShownCommit = DP_Demo_ResolveBuildValue(SourceCommit, START_STAMP_COMMIT)
        If ShownCommit <> START_DEVELOPMENT_BUILD Then
            ShownCommit = VBA.Left$(ShownCommit, START_COMMIT_LENGTH)
        End If

'-------------------------------------------------------------------------------
' BUILD TEMPLATE
'-------------------------------------------------------------------------------
    'Build or rebuild the Start sheet with square cells over the whole mosaic
        DEMO_Sheet_BuildTemplate _
            WS_Name:=START_SHEET_NAME, Title:=vbNullString, SubTitle:=vbNullString, _
            IsFrozenPane:=False, TargetWorkbook:=Wb, _
            ContentColumns:=COVER_CONTENT_COLUMNS, ContentColumnWidth:=COVER_CELL_WIDTH, _
            TitleRowHeight:=COVER_BAND_HEIGHT, SubTitleRowHeight:=COVER_BAND_HEIGHT, _
            BodyRowTo:=COVER_MOSAIC_LAST_ROW, BodyRowHeight:=COVER_ROW_HEIGHT, _
            HideRowsFrom:=COVER_MOSAIC_LAST_ROW + 1, ShowHeadings:=False, _
            ZoomPercent:=COVER_ZOOM_PERCENT
    'Resolve the Start sheet after template preparation
        Set WS = Wb.Worksheets(START_SHEET_NAME)
    'Remove the links of a previous build before writing new ones
        WS.Hyperlinks.Delete
    'Clear the template's title bands; the mosaic reaches the top edge instead
        WS.Rows("1:2").Clear
    'Show the rows and columns the template hid, which would appear grey
        WS.Rows.Hidden = False
        WS.Columns.Hidden = False

'-------------------------------------------------------------------------------
' WRITE COVER
'-------------------------------------------------------------------------------
    'Write the text block, the build block, the links and the start lines
        DP_Demo_WriteCoverText WS, ShownVersion, ShownCommit, BuildCaption, _
            IsReleaseWorkbook
    'Paint the mosaic beside the text block and past the window edges
        DP_Demo_PaintCoverMosaic WS
    'Write the macro notice over it in the release workbook, or remove its name
        DP_Demo_WriteCoverNotice WS, IsReleaseWorkbook
    'Name the cover area at sheet level, so the zoom can be fitted to it
        QuotedSheet = "'" & VBA.Replace(WS.Name, "'", "''") & "'"
        Wb.Names.Add Name:=QuotedSheet & "!" & START_COVER_AREA_NAME, _
            RefersTo:="=" & QuotedSheet & "!" & COVER_PRINT_AREA
    'Print the cover on one landscape page
        DP_Demo_SetCoverPrintLayout WS

'-------------------------------------------------------------------------------
' POSITION SHEET
'-------------------------------------------------------------------------------
    'Move the Start sheet before every other worksheet
        If Not WS Is Wb.Worksheets(1) Then
            WS.Move Before:=Wb.Worksheets(1)
        End If

'-------------------------------------------------------------------------------
' EXIT PROCEDURE
'-------------------------------------------------------------------------------
    'Release object references
        Set WS = Nothing
        Set Wb = Nothing
        Exit Sub

'-------------------------------------------------------------------------------
' ERROR HANDLER
'-------------------------------------------------------------------------------
ErrorHandler:
    'Raise a descriptive error to the caller
        Err.Raise Err.Number, PROC_NAME, _
            "Start sheet creation failed: " & Err.Description

End Sub

Public Function DP_Demo_PrepareReleaseWorkbook( _
    Optional ByVal BuildCaption As String = vbNullString, _
    Optional ByVal Version As String = vbNullString, _
    Optional ByVal SourceCommit As String = vbNullString) _
    As String
'
'-------------------------------------------------------------------------------
'                           PREPARE RELEASE WORKBOOK
'-------------------------------------------------------------------------------
' PURPOSE
'   Builds the content of the release demo workbook in ActiveWorkbook: the demo
'   sheet, very hidden, and the Start sheet, active
'
' WHY THIS EXISTS
'   tools/Build-Addin.ps1 -Demo builds the published DATETIMEPICKER-demo-vX.Y.Z
'   workbook from source (#222). It calls this one entry point through
'   Application.Run, so the content is defined by reviewable VBA, and an error
'   comes back as text instead of opening Visual Basic's modal error window
'
' INPUTS
'   BuildCaption
'     Line identifying the build, written on the Start sheet. Optional
'
'   Version
'     Version shown in the cover's build block. Optional (#312)
'
'   SourceCommit
'     Source commit shown in the cover's build block. Optional (#312)
'
' RETURNS
'   "OK" when both sheets were built, the demo sheet is very hidden and the
'   Start sheet is active
'
'   "ERROR <number>: <description>" otherwise
'
' BEHAVIOR
'   Builds the demo sheet, builds the Start sheet as the release cover with its
'   macro notice visible, activates the Start sheet and sets the demo sheet to
'   xlSheetVeryHidden, as Workbook_Open leaves it. Other worksheets are not
'   touched
'
' ERROR POLICY
'   Never raises. Every error is returned as text
'
' DEPENDENCIES
'   DP_Demo_CreateDemoSheet
'   DP_Demo_CreateStartSheet
'
' NOTES
'   None
'
' Author: Daniele Penza
' Updated: 2026-12-19
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME         As String = "M_DP_DEMO.DP_Demo_PrepareReleaseWorkbook"

    Dim Wb                  As Workbook                 'Workbook being prepared
    Dim StartSheet          As Worksheet                'Start worksheet

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
    'Return any failure as text instead of raising
        On Error GoTo Failed
    'Resolve the workbook being prepared
        Set Wb = DP_Demo_ResolveTargetWorkbook(Nothing)

'-------------------------------------------------------------------------------
' BUILD SHEETS
'-------------------------------------------------------------------------------
    'Build the demo sheet
        DP_Demo_CreateDemoSheet Wb
    'Build the Start sheet in the first position, as the release cover
        DP_Demo_CreateStartSheet Wb, BuildCaption, Version, SourceCommit, True

'-------------------------------------------------------------------------------
' LEAVE THE OPENING STATE
'-------------------------------------------------------------------------------
    'Activate the Start sheet, so the demo sheet can be hidden
        Set StartSheet = Wb.Worksheets(START_SHEET_NAME)
        If Wb.Windows.Count > 0 Then
            Wb.Activate
            StartSheet.Activate
            StartSheet.Range("A1").Select
        End If
    'Hide the demo sheet as Workbook_Open does; Ribbon > Demo shows it again
        Wb.Worksheets(DEMO_SHEET_NAME).Visible = xlSheetVeryHidden
    'Report success
        DP_Demo_PrepareReleaseWorkbook = "OK"

'-------------------------------------------------------------------------------
' EXIT PROCEDURE
'-------------------------------------------------------------------------------
    'Release object references and exit before the error handler
        Set StartSheet = Nothing
        Set Wb = Nothing
        Exit Function

'-------------------------------------------------------------------------------
' ERROR HANDLER
'-------------------------------------------------------------------------------
Failed:
    'Return the error as text; never raise into the caller
        DP_Demo_PrepareReleaseWorkbook = "ERROR " & VBA.CStr(Err.Number) & ": " & Err.Description
    'Clear the reported error
        Err.Clear

End Function

'
'-------------------------------------------------------------------------------
'
'                               START SHEET COVER
'
'-------------------------------------------------------------------------------
'

Private Sub DP_Demo_WriteCoverText( _
    ByVal WS As Worksheet, _
    ByVal ShownVersion As String, _
    ByVal ShownCommit As String, _
    ByVal BuildCaption As String, _
    ByVal IsReleaseWorkbook As Boolean)
'
'-------------------------------------------------------------------------------
'                            WRITE COVER TEXT BLOCK
'-------------------------------------------------------------------------------
' PURPOSE
'   Writes the left-hand text block of the Start sheet cover
'
' WHY THIS EXISTS
'   The cover tells a first-time reader what the file is, which build it is and
'   where to go next (#312). Keeping the text in one routine keeps the layout
'   of rows 6 to 26 in one place
'
' INPUTS
'   WS
'     Start worksheet, freshly built on the cover template
'
'   ShownVersion
'     Version to show, or "Development build"
'
'   ShownCommit
'     Short source commit to show, or "Development build"
'
'   BuildCaption
'     Line identifying the build, written in row 26. Omitted when empty
'
'   IsReleaseWorkbook
'     True for the lines on how to open the demo; False for the lines about a
'     workbook the add-in's Demo command created
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Writes, from row 6 down: the version label, the title merged over C7:V8,
'   the subtitle, the scope line, the build block (version and commit as text),
'   three links, three lines on how to start and the build caption
'
' ERROR POLICY
'   Raises errors to the caller
'
' DEPENDENCIES
'   DP_Demo_WriteCoverHeading
'   DP_Demo_WriteCoverLink
'
' NOTES
'   Version and commit cells are formatted as text first, so that a commit made
'   of digits and one "e", such as 1234e56, is not read as a number
'
'   Text in column C overflows into the empty cells to its right. The lines are
'   short enough to end before the mosaic in column W
'
' Author: Daniele Penza
' Updated: 2026-12-19
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME     As String = "M_DP_DEMO.DP_Demo_WriteCoverText"

    Dim LabelText       As String       'Text of the version label
    Dim StartLines      As Variant      'Three lines on how to start
    Dim LineIndex       As Long         'Start line loop index

'-------------------------------------------------------------------------------
' WRITE HEADLINE
'-------------------------------------------------------------------------------
    'Compose the small label above the title
        If ShownVersion = START_DEVELOPMENT_BUILD Then
            LabelText = "DEVELOPMENT BUILD"
        Else
            LabelText = "VERSION " & ShownVersion
        End If
    'Write the label in the accent colour
        With WS.Range("C6")
            .Value = "DATE / TIME PICKER  " & VBA.ChrW$(183) & "  " & LabelText
            .Font.Bold = True
            .Font.Color = COVER_COLOR_ACCENT
        End With
    'Write the title across two rows
        With WS.Range(COVER_TITLE_RANGE)
            .Merge
            .Cells(1, 1).Value = DEMO_TITLE
            .Font.Size = 24
            .Font.Bold = True
            .Font.Color = COVER_COLOR_TEXT
            .VerticalAlignment = xlCenter
        End With
    'Write the subtitle
        With WS.Range("C9")
            .Value = "A modern, source-first date and time picker for Excel VBA"
            .Font.Size = 12
            .Font.Color = COVER_COLOR_TEXT
        End With
    'Write the scope line
        With WS.Range("C10")
            .Value = "Excel for Windows desktop, 32- and 64-bit  " & VBA.ChrW$(183) & _
                "  open source under the Apache License 2.0"
            .Font.Color = COVER_COLOR_MUTED
        End With

'-------------------------------------------------------------------------------
' WRITE BUILD BLOCK
'-------------------------------------------------------------------------------
    'Head the build block
        DP_Demo_WriteCoverHeading WS.Range("C12"), "BUILD"
    'Write the labels
        WS.Range("C13").Value = "Version"
        WS.Range("C14").Value = "Source commit"
    'Write the values as text, so no version or commit is read as a number
        With WS.Range("H13:H14")
            .NumberFormat = "@"
            .Font.Bold = True
        End With
        WS.Range("H13").Value = ShownVersion
        WS.Range("H14").Value = ShownCommit
    'Colour the block as body text
        WS.Range("C13:H14").Font.Color = COVER_COLOR_TEXT

'-------------------------------------------------------------------------------
' WRITE LINKS
'-------------------------------------------------------------------------------
    'Head the links
        DP_Demo_WriteCoverHeading WS.Range("C16"), "LINKS"
    'Write the three links, which work with macros disabled
        DP_Demo_WriteCoverLink WS.Range("C17"), START_PROJECT_URL, "Project page"
        DP_Demo_WriteCoverLink WS.Range("C18"), START_RELEASES_URL, _
            "Releases: download, and check the SHA-256 there"
        DP_Demo_WriteCoverLink WS.Range("C19"), START_MANUAL_URL, "User manual"

'-------------------------------------------------------------------------------
' WRITE START LINES
'-------------------------------------------------------------------------------
    'Choose the lines for the release workbook or for a Demo workbook
        If IsReleaseWorkbook Then
            StartLines = VBA.Array( _
                "Open the demo: Home tab, Date / Time Picker group, Show Picker arrow, Demo.", _
                "Open the picker: in-grid icon, right-click entry, Ctrl + Shift + D or Show Picker.", _
                "Reset, in the same menu, restarts the picker if it stops responding.")
        Else
            StartLines = VBA.Array( _
                "Demo on the Date / Time Picker menu created this workbook for the demo sheet.", _
                "Click Demo again to hide the demo sheet, and once more to show it.", _
                "You can close this workbook without saving it.")
        End If
    'Head the lines and write them
        DP_Demo_WriteCoverHeading WS.Range("C21"), "GET STARTED"
        For LineIndex = 0 To 2
            WS.Cells(22 + LineIndex, 3).Value = StartLines(LineIndex)
        Next LineIndex
        WS.Range("C22:C24").Font.Color = COVER_COLOR_TEXT

'-------------------------------------------------------------------------------
' WRITE BUILD CAPTION
'-------------------------------------------------------------------------------
    'Write the build caption when one was supplied
        If VBA.LenB(BuildCaption) > 0 Then
            With WS.Range("C26")
                .Value = BuildCaption
                .Font.Size = 8
                .Font.Color = COVER_COLOR_MUTED
            End With
        End If

End Sub

Private Sub DP_Demo_WriteCoverHeading( _
    ByVal Target As Range, _
    ByVal HeadingText As String)
'
'-------------------------------------------------------------------------------
'                              WRITE COVER HEADING
'-------------------------------------------------------------------------------
' PURPOSE
'   Writes a small uppercase heading of the cover text block
'
' WHY THIS EXISTS
'   The build block, the links and the start lines share one heading format
'
' INPUTS
'   Target
'     Cell that receives the heading
'
'   HeadingText
'     Heading to write
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Writes the text in bold, 8 points, in the muted colour
'
' ERROR POLICY
'   Raises errors to the caller
'
' DEPENDENCIES
'   None
'
' NOTES
'   None
'
' Author: Daniele Penza
' Updated: 2026-12-19
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' WRITE HEADING
'-------------------------------------------------------------------------------
    'Write the heading in bold, small and muted
        With Target
            .Value = HeadingText
            .Font.Bold = True
            .Font.Size = 8
            .Font.Color = COVER_COLOR_MUTED
        End With

End Sub

Private Sub DP_Demo_WriteCoverLink( _
    ByVal Anchor As Range, _
    ByVal Address As String, _
    ByVal Caption As String)
'
'-------------------------------------------------------------------------------
'                               WRITE COVER LINK
'-------------------------------------------------------------------------------
' PURPOSE
'   Writes one web link of the cover
'
' WHY THIS EXISTS
'   The links must work with macros disabled, so they are worksheet hyperlinks
'   rather than buttons or macros (#312)
'
' INPUTS
'   Anchor
'     Cell that receives the link
'
'   Address
'     Web address the link opens
'
'   Caption
'     Text shown in the cell
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Adds the hyperlink, then sets the cover font, because adding a hyperlink
'   applies Excel's Hyperlink style with its own font
'
' ERROR POLICY
'   Raises errors to the caller
'
' DEPENDENCIES
'   Excel.Hyperlinks
'
' NOTES
'   None
'
' Author: Daniele Penza
' Updated: 2026-12-19
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' WRITE LINK
'-------------------------------------------------------------------------------
    'Add the hyperlink with its caption
        Anchor.Worksheet.Hyperlinks.Add Anchor:=Anchor, Address:=Address, _
            TextToDisplay:=Caption
    'Restore the cover font that the Hyperlink style replaced
        With Anchor.Font
            .Name = "Aptos"
            .Size = 9
        End With

End Sub

Private Sub DP_Demo_WriteCoverNotice( _
    ByVal WS As Worksheet, _
    ByVal IsReleaseWorkbook As Boolean)
'
'-------------------------------------------------------------------------------
'                              WRITE MACRO NOTICE
'-------------------------------------------------------------------------------
' PURPOSE
'   Writes the amber macro notice of the release cover and names its cell, or
'   removes that name from a cover without a notice
'
' WHY THIS EXISTS
'   With macros disabled nothing on the Ribbon or in the grid responds, and the
'   old Start panel said so in one line among eight (#312). The notice row is
'   shown in the saved file and hidden by Workbook_Open, so only a reader
'   without macros sees it
'
' INPUTS
'   WS
'     Start worksheet
'
'   IsReleaseWorkbook
'     True to write the notice; False to leave row 4 as it is
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Deletes every worksheet-level StartMacroNotice name of WS. For the release
'   workbook, fills C4:DZ4 in amber, over the mosaic, writes the notice in C4
'   and defines StartMacroNotice as a worksheet-level name for C4
'
' ERROR POLICY
'   Raises errors to the caller
'
' DEPENDENCIES
'   START_NOTICE_NAME
'   M_DemoSheet_SetMacroNotice of M_DP_Core reads the name
'
' NOTES
'   The name is defined through the workbook as 'Start'!StartMacroNotice, which
'   makes it local to the sheet, so another workbook name cannot collide
'
'   A worksheet-level name is listed with its sheet, as Start!StartMacroNotice,
'   so names are matched on the part after the "!"
'
' Author: Daniele Penza
' Updated: 2027-01-02
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME     As String = "M_DP_DEMO.DP_Demo_WriteCoverNotice"

    Dim NameIndex       As Long         'Reverse loop index over the sheet names
    Dim NameText        As String       'Name being checked
    Dim QuotedSheet     As String       'Sheet name quoted for a reference

'-------------------------------------------------------------------------------
' REMOVE EARLIER NAME
'-------------------------------------------------------------------------------
    'Delete a notice name that a previous build left on the sheet
        For NameIndex = WS.Names.Count To 1 Step -1
            NameText = WS.Names(NameIndex).Name
            If VBA.StrComp(VBA.Mid$(NameText, VBA.InStrRev(NameText, "!") + 1), _
                START_NOTICE_NAME, vbTextCompare) = 0 Then
                WS.Names(NameIndex).Delete
            End If
        Next NameIndex

'-------------------------------------------------------------------------------
' WRITE NOTICE
'-------------------------------------------------------------------------------
    'Leave row 4 as it is when the workbook needs no notice
        If Not IsReleaseWorkbook Then Exit Sub
    'Fill the notice row in amber
        WS.Range(COVER_NOTICE_RANGE).Interior.Color = COVER_COLOR_NOTICE
    'Write the notice
        With WS.Range(COVER_NOTICE_RANGE).Cells(1, 1)
            .Value = START_NOTICE_TEXT
            .Font.Bold = True
            .Font.Color = COVER_COLOR_TEXT
        End With

'-------------------------------------------------------------------------------
' NAME NOTICE CELL
'-------------------------------------------------------------------------------
    'Name the notice cell at sheet level, so Workbook_Open can find its row
        QuotedSheet = "'" & VBA.Replace(WS.Name, "'", "''") & "'"
        WS.Parent.Names.Add Name:=QuotedSheet & "!" & START_NOTICE_NAME, _
            RefersTo:="=" & QuotedSheet & "!" & _
            WS.Range(COVER_NOTICE_RANGE).Cells(1, 1).Address

End Sub

Private Sub DP_Demo_PaintCoverMosaic(ByVal WS As Worksheet)

'
'-------------------------------------------------------------------------------
'                              PAINT COVER MOSAIC
'-------------------------------------------------------------------------------
' PURPOSE
'   Paints the decorative mosaic beside the cover's text block and past the
'   right and bottom edges of the window
'
' WHY THIS EXISTS
'   The cover pairs its text block with a mosaic in the demo palette (#312). It
'   is made of cell fills only, so the workbook carries no picture, shape or
'   external asset. It is larger than the window, so the cover fills a window of
'   any proportions (#368)
'
' INPUTS
'   WS
'     Start worksheet
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Walks the bands of tiles from row 1 to row 72. Band 0 is rows 1 to 4, which
'   hold the two thin rows at the top and the macro notice; every later band is
'   two rows. In each band, asks DP_Demo_CoverStep for the step of every column
'   from W to DZ and fills the rows of the band in that column with the colour
'   of the step. Cells of step 0 keep no fill
'
' ERROR POLICY
'   Raises errors to the caller
'
' DEPENDENCIES
'   DP_Demo_CoverStep
'   DP_Demo_CoverColor
'
' NOTES
'   The pattern depends only on the mosaic constants, so every build paints the
'   same cells
'
' Author: Daniele Penza
' Updated: 2027-01-02
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Dim BandIndex       As Long         'Band of tiles, from 0 at the top
    Dim FirstRow        As Long         'First row of the band
    Dim LastRow         As Long         'Last row of the band
    Dim ColumnIndex     As Long         'Mosaic column
    Dim StepIndex       As Long         'Darkness step of the column, 0 for white

'-------------------------------------------------------------------------------
' PAINT BANDS
'-------------------------------------------------------------------------------
    'Fill each band column by column
        For BandIndex = 0 To COVER_MOSAIC_LAST_BAND
            'Locate the rows of the band
            If BandIndex = 0 Then
                FirstRow = 1
                LastRow = 4
            Else
                FirstRow = BandIndex * 2 + 3
                LastRow = FirstRow + 1
            End If
            'Fill the columns that are not white
            For ColumnIndex = COVER_MOSAIC_FIRST_COLUMN To COVER_MOSAIC_LAST_COLUMN
                StepIndex = DP_Demo_CoverStep(BandIndex, ColumnIndex)
                If StepIndex > 0 Then
                    WS.Range(WS.Cells(FirstRow, ColumnIndex), _
                        WS.Cells(LastRow, ColumnIndex)).Interior.Color = _
                        DP_Demo_CoverColor(StepIndex)
                End If
            Next ColumnIndex
        Next BandIndex

End Sub

Private Function DP_Demo_CoverStep( _
    ByVal BandIndex As Long, _
    ByVal ColumnIndex As Long) _
    As Long
'
'-------------------------------------------------------------------------------
'                             RESOLVE A MOSAIC STEP
'-------------------------------------------------------------------------------
' PURPOSE
'   Returns how dark the mosaic is in one column of one band, as a step
'
' WHY THIS EXISTS
'   The mosaic darkens from left to right in tiles and fades into the white of
'   the text block. This routine is the whole rule
'
' INPUTS
'   BandIndex
'     Band of tiles, from 0 at the top to COVER_MOSAIC_LAST_BAND
'
'   ColumnIndex
'     Worksheet column, from COVER_MOSAIC_FIRST_COLUMN to
'     COVER_MOSAIC_LAST_COLUMN
'
' RETURNS
'   0 for white, otherwise a step up to COVER_MOSAIC_LAST_STEP, the darkest
'
' BEHAVIOR
'   - A tile is three columns wide. Its darkness rises with its distance from
'     the left column over COVER_MOSAIC_DARK_COLUMNS columns, then stays
'   - A jitter of up to a quarter of the scale either way is added: half of it
'     belongs to the tile, half to the whole band. It is smaller near the text
'     block
'   - The result is multiplied by three fades: column by column from the left,
'     column by column at the far right, and band by band at the far bottom
'   - The product is rounded to a whole step
'
' ERROR POLICY
'   None
'
' DEPENDENCIES
'   DP_Demo_CoverHash
'   DP_Demo_CoverRamp
'
' NOTES
'   Plain arithmetic on Doubles. No result is closer than 0.0002 to the point
'   where it would round to another step, so the pattern cannot drift between
'   Excel versions or bitness
'
' Author: Daniele Penza
' Updated: 2027-01-02
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Dim TileIndex       As Long         'Tile of the column, from 0 at the left
    Dim Progress        As Double       'Position on the dark ramp, 0 to 1
    Dim Jitter          As Double       'Shift of the tile, -0.25 to 0.25
    Dim JitterScale     As Double       'Share of the jitter applied
    Dim Level           As Double       'Darkness, 0 to about 1
    Dim StepIndex       As Long         'Darkness rounded to a step

'-------------------------------------------------------------------------------
' LOCATE TILE
'-------------------------------------------------------------------------------
    'Find the tile that holds the column
        TileIndex = (ColumnIndex - COVER_MOSAIC_FIRST_COLUMN) \ COVER_MOSAIC_TILE_COLUMNS
    'Place the middle of the tile on the dark ramp
        Progress = (TileIndex * COVER_MOSAIC_TILE_COLUMNS + 1) / COVER_MOSAIC_DARK_COLUMNS
        If Progress > 1# Then Progress = 1#

'-------------------------------------------------------------------------------
' DECIDE DARKNESS
'-------------------------------------------------------------------------------
    'Shift the tile by its own hash and by the hash of its band
        Jitter = (DP_Demo_CoverHash(BandIndex, TileIndex, 1) - 0.5) * 0.5 + _
            (DP_Demo_CoverHash(BandIndex, 0, 2) - 0.5) * 0.5
    'Keep the shift small near the text block
        JitterScale = 0.3 + 1.5 * Progress
        If JitterScale > 1# Then JitterScale = 1#
    'Darken from left to right
        Level = 0.08 + 0.86 * Progress + Jitter * 0.5 * JitterScale
    'Fade in beside the text block, and out at the far right and far bottom
        Level = Level * _
            DP_Demo_CoverRamp(ColumnIndex - COVER_MOSAIC_FIRST_COLUMN + 1, COVER_MOSAIC_FADE_LEFT) * _
            DP_Demo_CoverRamp(COVER_MOSAIC_LAST_COLUMN + 1 - ColumnIndex, COVER_MOSAIC_FADE_RIGHT) * _
            DP_Demo_CoverRamp(COVER_MOSAIC_LAST_BAND + 1 - BandIndex, COVER_MOSAIC_FADE_BOTTOM)

'-------------------------------------------------------------------------------
' RETURN VALUE
'-------------------------------------------------------------------------------
    'Round the darkness to a step within the palette
        StepIndex = VBA.Int(Level * COVER_MOSAIC_LAST_STEP + 0.5)
        If StepIndex < 0 Then StepIndex = 0
        If StepIndex > COVER_MOSAIC_LAST_STEP Then StepIndex = COVER_MOSAIC_LAST_STEP
    'Return the step
        DP_Demo_CoverStep = StepIndex

End Function

Private Function DP_Demo_CoverHash( _
    ByVal BandIndex As Long, _
    ByVal TileIndex As Long, _
    ByVal Salt As Long) _
    As Double
'
'-------------------------------------------------------------------------------
'                              HASH A MOSAIC TILE
'-------------------------------------------------------------------------------
' PURPOSE
'   Returns a fixed pseudo-random number in [0, 1) for one tile and salt
'
' WHY THIS EXISTS
'   VBA's Rnd sequence is not specified across versions and depends on call
'   order. The mosaic must be identical in every build, so it uses its own
'   integer hash
'
' INPUTS
'   BandIndex
'     Band of tiles
'
'   TileIndex
'     Tile in the band, 0 for a value that the whole band shares
'
'   Salt
'     1 for the jitter of a tile, 2 for the jitter of a band
'
' RETURNS
'   A Double from 0 up to, but not including, 1
'
' BEHAVIOR
'   Combines band, tile, COVER_MOSAIC_SEED and salt into one integer modulo
'   2^31 - 1, then runs four rounds of a multiplication by 48271 modulo 2^31 - 1
'   followed by an exclusive or with the value shifted right by 13 bits
'
' ERROR POLICY
'   None
'
' DEPENDENCIES
'   None
'
' NOTES
'   Every intermediate value is an integer below 2^53, so Double arithmetic is
'   exact. Before each exclusive or the value is below 2^31 - 1 and fits a Long
'
'   The exclusive or breaks the linear pattern a plain multiplication leaves:
'   without it, the mosaic showed diagonal stripes
'
' Author: Daniele Penza
' Updated: 2027-01-02
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Dim HashValue       As Double       'Running hash, an integer
    Dim RoundIndex      As Long         'Mixing round
    Dim HashBits        As Long         'Hash as a Long for the exclusive or

'-------------------------------------------------------------------------------
' COMBINE INPUTS
'-------------------------------------------------------------------------------
    'Combine band, tile, seed and salt, then reduce modulo 2^31 - 1
        HashValue = BandIndex * 7919# + TileIndex * 104729# + _
            COVER_MOSAIC_SEED * 15485863# + Salt * 49979687#
        HashValue = HashValue - VBA.Int(HashValue / COVER_HASH_MODULUS) * COVER_HASH_MODULUS

'-------------------------------------------------------------------------------
' MIX
'-------------------------------------------------------------------------------
    'Multiply modulo 2^31 - 1, then fold the high bits into the low bits
        For RoundIndex = 1 To 4
            HashValue = HashValue * 48271#
            HashValue = HashValue - VBA.Int(HashValue / COVER_HASH_MODULUS) * COVER_HASH_MODULUS
            HashBits = VBA.CLng(HashValue)
            HashValue = VBA.CDbl(HashBits Xor (HashBits \ 8192))
        Next RoundIndex

'-------------------------------------------------------------------------------
' RETURN VALUE
'-------------------------------------------------------------------------------
    'Scale the hash to [0, 1)
        DP_Demo_CoverHash = HashValue / COVER_HASH_MODULUS

End Function

Private Function DP_Demo_CoverRamp( _
    ByVal Distance As Double, _
    ByVal RampWidth As Double) _
    As Double
'
'-------------------------------------------------------------------------------
'                                 SMOOTH A FADE
'-------------------------------------------------------------------------------
' PURPOSE
'   Returns 0 at a mosaic edge, rising smoothly to 1 at RampWidth from it
'
' WHY THIS EXISTS
'   A linear fade leaves a visible line where it ends; the smooth step does not
'
' INPUTS
'   Distance
'     Distance from the edge, in columns or bands
'
'   RampWidth
'     Distance at which the fade is complete, in the same unit
'
' RETURNS
'   0 at or before the edge, 1 at or beyond RampWidth, and
'   t * t * (3 - 2 * t) in between, where t = Distance / RampWidth
'
' BEHAVIOR
'   Scales Distance by RampWidth, clamps below 0 and above 1, and smooths the
'   values in between
'
' ERROR POLICY
'   None. RampWidth is a positive constant of the caller
'
' DEPENDENCIES
'   None
'
' NOTES
'   None
'
' Author: Daniele Penza
' Updated: 2027-01-02
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Dim Ratio           As Double       'Distance as a fraction of the ramp

'-------------------------------------------------------------------------------
' RETURN VALUE
'-------------------------------------------------------------------------------
    'Scale the distance to the ramp
        Ratio = Distance / RampWidth
    'Clamp outside the ramp and smooth inside it
        If Ratio <= 0# Then
            DP_Demo_CoverRamp = 0#
        ElseIf Ratio >= 1# Then
            DP_Demo_CoverRamp = 1#
        Else
            DP_Demo_CoverRamp = Ratio * Ratio * (3# - 2# * Ratio)
        End If

End Function

Private Function DP_Demo_CoverColor(ByVal StepIndex As Long) As Long

'
'-------------------------------------------------------------------------------
'                             RESOLVE A STEP COLOUR
'-------------------------------------------------------------------------------
' PURPOSE
'   Returns the fill colour of a mosaic step
'
' WHY THIS EXISTS
'   The mosaic runs from white through a pale blue and the demo accent to near
'   black. Six palette colours alone leave visible jumps in the fade beside the
'   text block, so the steps between them are blended (#368)
'
' INPUTS
'   StepIndex
'     Step from 0 (white) to COVER_MOSAIC_LAST_STEP (darkest)
'
' RETURNS
'   The colour as an Excel colour value
'
' BEHAVIOR
'   Every fifth step is white or a palette colour. A step in between blends the
'   two colours around it, channel by channel, in fifths
'
' ERROR POLICY
'   None
'
' DEPENDENCIES
'   DP_Demo_CoverPaletteColor
'
' NOTES
'   Whole-number arithmetic, so the colours are exact on every Excel version
'
' Author: Daniele Penza
' Updated: 2027-01-02
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Dim LightColor      As Long         'Palette colour at or below the step
    Dim DarkColor       As Long         'Next palette colour
    Dim Share           As Long         'Fifths of the darker colour, 0 to 4
    Dim RedPart         As Long         'Blended red channel
    Dim GreenPart       As Long         'Blended green channel
    Dim BluePart        As Long         'Blended blue channel

'-------------------------------------------------------------------------------
' LOCATE STEP
'-------------------------------------------------------------------------------
    'Find the palette colours around the step
        LightColor = DP_Demo_CoverPaletteColor(StepIndex \ 5)
        DarkColor = DP_Demo_CoverPaletteColor(StepIndex \ 5 + 1)
    'Find the share of the darker one
        Share = StepIndex Mod 5

'-------------------------------------------------------------------------------
' RETURN VALUE
'-------------------------------------------------------------------------------
    'Blend each channel in fifths, rounded to the nearest whole value
        RedPart = ((LightColor And 255) * (5 - Share) + _
            (DarkColor And 255) * Share + 2) \ 5
        GreenPart = ((LightColor \ 256 And 255) * (5 - Share) + _
            (DarkColor \ 256 And 255) * Share + 2) \ 5
        BluePart = ((LightColor \ 65536 And 255) * (5 - Share) + _
            (DarkColor \ 65536 And 255) * Share + 2) \ 5
    'Return the colour
        DP_Demo_CoverColor = VBA.RGB(RedPart, GreenPart, BluePart)

End Function

Private Function DP_Demo_CoverPaletteColor(ByVal PaletteIndex As Long) As Long

'
'-------------------------------------------------------------------------------
'                           RESOLVE A PALETTE COLOUR
'-------------------------------------------------------------------------------
' PURPOSE
'   Returns one of the seven colours the mosaic is blended from
'
' WHY THIS EXISTS
'   DP_Demo_CoverColor needs the palette in order, from white to darkest
'
' INPUTS
'   PaletteIndex
'     0 for white, 1 to 6 for the palette from lightest to darkest
'
' RETURNS
'   The colour as an Excel colour value. An index above 6 returns the darkest
'   colour
'
' BEHAVIOR
'   Looks the index up in the six palette constants
'
' ERROR POLICY
'   None
'
' DEPENDENCIES
'   COVER_COLOR_TONE_0 to COVER_COLOR_TONE_5
'
' NOTES
'   DP_Demo_CoverColor asks for index 7 with the darkest step and gives it no
'   share of the blend
'
' Author: Daniele Penza
' Updated: 2027-01-02
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' RETURN VALUE
'-------------------------------------------------------------------------------
    'Map the index to its colour
        Select Case PaletteIndex
            Case 0
                DP_Demo_CoverPaletteColor = vbWhite
            Case 1
                DP_Demo_CoverPaletteColor = COVER_COLOR_TONE_0
            Case 2
                DP_Demo_CoverPaletteColor = COVER_COLOR_TONE_1
            Case 3
                DP_Demo_CoverPaletteColor = COVER_COLOR_TONE_2
            Case 4
                DP_Demo_CoverPaletteColor = COVER_COLOR_TONE_3
            Case 5
                DP_Demo_CoverPaletteColor = COVER_COLOR_TONE_4
            Case Else
                DP_Demo_CoverPaletteColor = COVER_COLOR_TONE_5
        End Select

End Function

Private Function DP_Demo_ResolveBuildValue( _
    ByVal ExplicitValue As String, _
    ByVal PropertyName As String) _
    As String
'
'-------------------------------------------------------------------------------
'                             RESOLVE A BUILD VALUE
'-------------------------------------------------------------------------------
' PURPOSE
'   Returns the version or source commit to show on the cover
'
' WHY THIS EXISTS
'   The release build passes both values. A workbook made by the add-in's Demo
'   command has no caller that knows them, but the add-in itself carries the
'   build stamp of #16. A development workbook has neither
'
' INPUTS
'   ExplicitValue
'     Value passed by the caller, or empty
'
'   PropertyName
'     Custom document property of the build stamp to read when ExplicitValue
'     is empty
'
' RETURNS
'   ExplicitValue when it is not blank, else the property of the workbook that
'   holds this code, else "Development build"
'
' BEHAVIOR
'   Trims the value it returns
'
' ERROR POLICY
'   Never raises. A missing property reads as empty
'
' DEPENDENCIES
'   ThisWorkbook.CustomDocumentProperties
'
' NOTES
'   ThisWorkbook is the add-in when the demo is built from the Ribbon, and the
'   demo workbook itself when the code is embedded there
'
' Author: Daniele Penza
' Updated: 2026-12-19
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Dim Resolved        As String       'Value found so far

'-------------------------------------------------------------------------------
' USE EXPLICIT VALUE
'-------------------------------------------------------------------------------
    'Return the caller's value when there is one
        Resolved = VBA.Trim$(ExplicitValue)
        If VBA.LenB(Resolved) > 0 Then
            DP_Demo_ResolveBuildValue = Resolved
            Exit Function
        End If

'-------------------------------------------------------------------------------
' READ BUILD STAMP
'-------------------------------------------------------------------------------
    'Read the stamp property; a workbook without it leaves the value empty
        On Error Resume Next
        Resolved = VBA.Trim$(VBA.CStr(ThisWorkbook.CustomDocumentProperties(PropertyName).Value))
        Err.Clear
        On Error GoTo 0

'-------------------------------------------------------------------------------
' RETURN VALUE
'-------------------------------------------------------------------------------
    'Fall back when no build identity is known
        If VBA.LenB(Resolved) = 0 Then Resolved = START_DEVELOPMENT_BUILD
    'Return the value
        DP_Demo_ResolveBuildValue = Resolved

End Function

Private Sub DP_Demo_SetCoverPrintLayout(ByVal WS As Worksheet)

'
'-------------------------------------------------------------------------------
'                            SET COVER PRINT LAYOUT
'-------------------------------------------------------------------------------
' PURPOSE
'   Prints the cover on one landscape page, centred
'
' WHY THIS EXISTS
'   A reviewer may print the cover as the first page of the file (#312)
'
' INPUTS
'   WS
'     Start worksheet
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Sets the print area to the cover and its margins, landscape orientation,
'   fit to one page wide and one tall, centred both ways. Page settings are
'   sent to the printer driver once, at the end
'
' ERROR POLICY
'   Best-effort. Suppresses every error, because page setup fails on a machine
'   without a printer driver and the cover is complete without it
'
' DEPENDENCIES
'   Excel.PageSetup
'
' NOTES
'   #205 keeps the demo build free of page breaks for the same reason. Print
'   communication is restored on every path
'
' Author: Daniele Penza
' Updated: 2026-12-19
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
    'Suppress page-setup errors; the layout is optional
        On Error Resume Next

'-------------------------------------------------------------------------------
' SET PAGE
'-------------------------------------------------------------------------------
    'Batch the page settings
        Application.PrintCommunication = False
    'Print the cover on one landscape page, centred
        With WS.PageSetup
            .PrintArea = COVER_PRINT_AREA
            .Orientation = xlLandscape
            .Zoom = False
            .FitToPagesWide = 1
            .FitToPagesTall = 1
            .CenterHorizontally = True
            .CenterVertically = True
        End With
    'Send the settings to the printer driver
        Application.PrintCommunication = True

'-------------------------------------------------------------------------------
' EXIT PROCEDURE
'-------------------------------------------------------------------------------
    'Clear any suppressed page-setup error
        Err.Clear
    'Restore normal error handling
        On Error GoTo 0

End Sub

'
'-------------------------------------------------------------------------------
'
'                               SECTION BUILDERS
'
'-------------------------------------------------------------------------------
'

Public Sub DP_Demo_FillTableColumn()

'
'-------------------------------------------------------------------------------
'                            DEMO FILL TABLE COLUMN
'-------------------------------------------------------------------------------
' PURPOSE
'   Demo-sheet entry point for the explicit table-column fill
'
' WHY THIS EXISTS
'   DP_FillTableColumn takes the date to write, so a worksheet button cannot call
'   it directly. This wrapper supplies today's date and leaves confirmation on,
'   which is the behaviour the demo exists to show
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Fills the table column containing the current selection with today's date,
'   after the confirmation prompt has described the resolved scope
'
' ERROR POLICY
'   Best effort. Reports failures through a message box rather than raising,
'   because this is reached from a worksheet button
'
' DEPENDENCIES
'   DP_FillTableColumn
'   DP_MSGBOX_TITLE
'
' NOTES
'   A selection outside a table data body is handled by DP_FillTableColumn
'   itself, which reports what is required and exits cleanly
'
'   The demo deliberately uses today's date rather than opening the picker. The
'   point being demonstrated is write scope, not date selection
'
' Author: Daniele Penza
' Updated: 2026-11-09
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
        On Error GoTo ErrorHandler

'-------------------------------------------------------------------------------
' FILL COLUMN
'-------------------------------------------------------------------------------
    'Fill the column containing the selection, with confirmation left on
        DP_FillTableColumn VBA.Date

'-------------------------------------------------------------------------------
' EXIT PROCEDURE
'-------------------------------------------------------------------------------
        Exit Sub

'-------------------------------------------------------------------------------
' ERROR HANDLER
'-------------------------------------------------------------------------------
ErrorHandler:
    'Report the failure without raising out of a worksheet button
        VBA.MsgBox _
            "The table column could not be filled." & VBA.vbCrLf & VBA.vbCrLf & _
            "Error " & VBA.CStr(Err.Number) & " - " & Err.Description, _
            vbExclamation, _
            DP_MSGBOX_TITLE

End Sub

Private Sub DP_Demo_WriteInstructions(ByVal WS As Worksheet)

'
'-------------------------------------------------------------------------------
'                              WRITE INSTRUCTIONS
'-------------------------------------------------------------------------------
' PURPOSE
'   Writes the one-line introduction and the try-it-first steps at the top of
'   the demo sheet
'
' WHY THIS EXISTS
'   A first-time reader needs to know at a glance what the sheet is and how to
'   try the picker. The steps are kept apart from the technical notes, which
'   are written at the bottom of the sheet, so the caveats do not dominate the
'   first look (#92)
'
' INPUTS
'   WS
'     Demo worksheet
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   - Writes the introduction in row 4
'   - Writes the try-it-first heading as a band in C5:F5
'   - Writes three numbered steps and a pointer to the technical notes in
'     C6:F9, one merged, wrapped row each
'   - Sets the row heights of the top block and outlines the steps panel
'
' ERROR POLICY
'   Raises a descriptive runtime error to the caller
'
' DEPENDENCIES
'   DEMO_Write_BandHeader
'   DEMO_SetRangeBorder
'
' NOTES
'   The steps name all four ways to open the picker (#213) and use the product
'   name, Date / Time Picker, as every other caption does
'
'   Step 1 names D13, the cell the builder selects when it finishes
'
' Author: Daniele Penza
' Updated: 2026-12-24
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME     As String = "M_DP_DEMO.DP_Demo_WriteInstructions"

    Dim StepsBlock      As Range        'Try-it-first steps
    Dim StepRow         As Range        'One row of the steps

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
        On Error GoTo ErrorHandler
        Set StepsBlock = WS.Range(DEMO_START_BODY)

'-------------------------------------------------------------------------------
' WRITE INTRODUCTION
'-------------------------------------------------------------------------------
    'Say what the sheet is, in one line
        With WS.Range(DEMO_INTRO_CELL)
            .Value = "Try the Date / Time Picker on prepared cells. Each section " & _
                "says what should happen, so the sheet also works as a checklist."
            .Font.Italic = True
            .Font.Color = DEMO_COLOR_INTRO_TEXT
            .HorizontalAlignment = xlLeft
            .VerticalAlignment = xlCenter
        End With

'-------------------------------------------------------------------------------
' WRITE STEPS
'-------------------------------------------------------------------------------
    'Write the heading as a left-aligned band, larger than the section bands
        DEMO_Write_BandHeader WS.Range(DEMO_START_HEADER), "Try it first", _
            FontSize:=12, IsCentered:=False
    'Write the three steps
        WS.Range("C6").Value = _
            "1.  Select a green cell, for example D13. The calendar icon appears beside it."
        WS.Range("C7").Value = _
            "2.  Open the picker: click the icon, right-click and choose Date / Time " & _
            "Picker, press Ctrl + Shift + D, or click Show Picker on the Ribbon."
        WS.Range("C8").Value = _
            "3.  Click a day. The date goes into the selected cell, or into every selected cell."
    'Point to the technical notes without repeating them
        With WS.Range("C9")
            .Value = "Technical notes, including protected sheets, are at the bottom of the sheet."
            .Font.Italic = True
            .Font.Color = DEMO_COLOR_HINT_TEXT
        End With

'-------------------------------------------------------------------------------
' FORMAT STEPS
'-------------------------------------------------------------------------------
    'Merge each step across the panel so a long step wraps instead of being cut
        For Each StepRow In StepsBlock.Rows
            StepRow.Merge
        Next StepRow
    'Keep the steps left-aligned and wrapped on a white panel
        With StepsBlock
            .HorizontalAlignment = xlLeft
            .VerticalAlignment = xlCenter
            .WrapText = True
            .Interior.Color = DEMO_COLOR_INFO
        End With
    'Give one line to most rows and two to the rows that need them
        WS.Rows(DEMO_TOP_ROWS).RowHeight = DEMO_TOP_ROW_HEIGHT
        WS.Rows(DEMO_TOP_TALL_ROWS).RowHeight = DEMO_TALL_ROW_HEIGHT
    'Outline the steps panel with a medium line, so it stands out from the legend
        DEMO_SetRangeBorder StepsBlock, DEMO_COLOR_INTRO_TEXT, xlMedium, False

'-------------------------------------------------------------------------------
' EXIT PROCEDURE
'-------------------------------------------------------------------------------
    'Release object references
        Set StepRow = Nothing
        Set StepsBlock = Nothing
        Exit Sub

'-------------------------------------------------------------------------------
' ERROR HANDLER
'-------------------------------------------------------------------------------
ErrorHandler:
    'Raise a descriptive error to the caller
        Err.Raise Err.Number, PROC_NAME, _
            "Instruction block creation failed: " & Err.Description

End Sub

Private Sub DP_Demo_WriteLegend(ByVal WS As Worksheet)

'
'-------------------------------------------------------------------------------
'                              WRITE COLOUR LEGEND
'-------------------------------------------------------------------------------
' PURPOSE
'   Writes the legend that explains the cell colours and the Expected verdicts
'
' WHY THIS EXISTS
'   The sections mark qualifying cells in green and non-qualifying ones in
'   yellow. Without a legend the reader has to infer this from the rows (#92)
'
' INPUTS
'   WS
'     Demo worksheet
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   - Writes the legend heading as a grey band in H5:K5
'   - Writes four rows in H6:K9: a key cell in column H, styled as the cells it
'     explains, and a merged, wrapped description in I:K
'   - Outlines the legend
'
' ERROR POLICY
'   Raises a descriptive runtime error to the caller
'
' DEPENDENCIES
'   DEMO_Write_BandHeader
'   DEMO_SetRangeBorder
'   DEMO_COLOR_INPUT_FILL
'
' NOTES
'   The key cells use the same constants as the sections, so the legend and the
'   cell styling cannot drift apart
'
'   A cell that does not qualify gets no in-grid icon, yet the right-click entry
'   and Ctrl + Shift + D still open the picker on it. The legend says so, so
'   that "does not qualify" is not read as "cannot be used"
'
' Author: Daniele Penza
' Updated: 2026-12-24
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME     As String = "M_DP_DEMO.DP_Demo_WriteLegend"

    Dim LegendBlock     As Range        'Legend rows
    Dim LegendRow       As Range        'One row of the legend

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
        On Error GoTo ErrorHandler
        Set LegendBlock = WS.Range(DEMO_LEGEND_BODY)

'-------------------------------------------------------------------------------
' WRITE LEGEND
'-------------------------------------------------------------------------------
    'Write the heading as a left-aligned grey band, secondary to the steps
        DEMO_Write_BandHeader WS.Range(DEMO_LEGEND_HEADER), "What the colours mean", _
            FillColor:=DEMO_COLOR_SECONDARY_BAND, IsCentered:=False
    'Explain the green cells
        WS.Range("H6").Value = "Green"
        WS.Range("I6").Value = "Qualifies: select it and the calendar icon appears. " & _
            "The date cells of the Excel Table qualify too."
    'Explain the yellow cells
        WS.Range("H7").Value = "Yellow"
        WS.Range("I7").Value = "Does not qualify: no icon. The right-click entry " & _
            "and Ctrl + Shift + D still open the picker."
    'Explain the information cells
        WS.Range("H8").Value = "Expected, Notes"
        WS.Range("I8").Value = "What should happen; compare it with what you see."
    'Explain the verdicts of the Expected column
        WS.Range("H9").Value = "Positive / Negative"
        WS.Range("I9").Value = "Positive: the cell qualifies. Negative: it does not."

'-------------------------------------------------------------------------------
' FORMAT LEGEND
'-------------------------------------------------------------------------------
    'Merge each description so it wraps inside the legend
        For Each LegendRow In LegendBlock.Rows
            LegendRow.Offset(0, 1).Resize(1, LegendBlock.Columns.Count - 1).Merge
        Next LegendRow
    'Lay the legend out on the light grey panel
        With LegendBlock
            .HorizontalAlignment = xlLeft
            .VerticalAlignment = xlCenter
            .WrapText = True
            .Interior.Color = DEMO_COLOR_NOTES
        End With
    'Style each key cell as the cells it explains
        WS.Range("H6").Interior.Color = DEMO_COLOR_QUALIFY
        WS.Range("H7").Interior.Color = DEMO_COLOR_INPUT_FILL
        WS.Range("H8").Interior.Color = DEMO_COLOR_INFO
    'Centre the key captions and set them in bold
        With LegendBlock.Columns(1)
            .HorizontalAlignment = xlCenter
            .Font.Bold = True
        End With
    'Outline the legend and give each key cell its own border
        DEMO_SetRangeBorder LegendBlock, 0, xlThin, False
        DEMO_SetRangeBorder WS.Range("H6:H8"), 0, xlThin, True, 0

'-------------------------------------------------------------------------------
' EXIT PROCEDURE
'-------------------------------------------------------------------------------
    'Release object references
        Set LegendRow = Nothing
        Set LegendBlock = Nothing
        Exit Sub

'-------------------------------------------------------------------------------
' ERROR HANDLER
'-------------------------------------------------------------------------------
ErrorHandler:
    'Raise a descriptive error to the caller
        Err.Raise Err.Number, PROC_NAME, _
            "Legend creation failed: " & Err.Description

End Sub

Private Sub DP_Demo_BuildSingleCellSection(ByVal WS As Worksheet)

'
'-------------------------------------------------------------------------------
'                           BUILD SINGLE-CELL SECTION
'-------------------------------------------------------------------------------
' PURPOSE
'   Builds the basic single-cell scenario section
'
' WHY THIS EXISTS
'   Single-cell eligibility is the core behaviour of the in-grid icon. The
'   section enumerates the cases that should qualify and the cases that should
'   not, so a tester can confirm both without reading the source
'
' INPUTS
'   WS
'     Demo worksheet
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Writes the section band, column headers and scenario rows, formats the input
'   column as demo input cells, applies the required number formats, and outlines
'   the section
'
' ERROR POLICY
'   Raises a descriptive runtime error to the caller
'
' DEPENDENCIES
'   DEMO_Write_BandHeader
'   DEMO_Format_Labels
'   DEMO_Format_InputCell
'   DEMO_SetRangeBorder
'   Excel.Application.Union
'
' NOTES
'   The formula row uses a live formula rather than a literal so that the
'   date-like detection path is exercised against a formula result
'
'   The notes say "Icon appears" or "No icon", the observable result of the
'   Positive and Negative verdicts, in the words of the legend (#92)
'
'   The error message names the step that failed, so a failure seen only in
'   the regression run can be located without a debugger (#92)
'
'   Separate cells are joined with Application.Union, never with a comma in an
'   address string. In the regression run, which reaches the builder through
'   Application.Run on an Excel whose list separator is a semicolon, the
'   address "D13,D14,D18" was refused with error 1004 (#92)
'
' Author: Daniele Penza
' Updated: 2026-12-25
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME     As String = "M_DP_DEMO.DP_Demo_BuildSingleCellSection"

    Dim StepText        As String       'Step running when an error is raised

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
        On Error GoTo ErrorHandler

'-------------------------------------------------------------------------------
' WRITE SECTION HEADER
'-------------------------------------------------------------------------------
    'Write the section band
        StepText = "Write the section band"
        DEMO_Write_BandHeader WS.Range(DEMO_SINGLE_HEADER), "Basic Single-Cell Scenarios"
    'Write the column headers
        StepText = "Write the column headers"
        WS.Range("C12").Value = "Scenario"
        WS.Range("D12").Value = "Input Cell"
        WS.Range("E12").Value = "Expected"
        WS.Range("F12").Value = "Notes"
    'Format the column header row
        StepText = "Format the column header row"
        DEMO_Format_Labels WS.Range(DEMO_SINGLE_COLUMNS)
    'Centre the header captions over their columns
        StepText = "Centre the column headers"
        WS.Range(DEMO_SINGLE_COLUMNS).HorizontalAlignment = xlCenter

'-------------------------------------------------------------------------------
' WRITE SCENARIO ROWS
'-------------------------------------------------------------------------------
    'Empty date-formatted cell
        StepText = "Write the empty date row"
        WS.Range("C13").Value = "Empty date-formatted cell"
        WS.Range("E13").Value = "Positive"
        WS.Range("F13").Value = "Icon appears; the cell takes the picked date."
    'Pre-filled date
        StepText = "Write the pre-filled date row"
        WS.Range("C14").Value = "Pre-filled date"
        WS.Range("D14").Value = VBA.DateSerial(2026, 4, 5)
        WS.Range("E14").Value = "Positive"
        WS.Range("F14").Value = "Icon appears; the cell holds a date value."
    'Pre-filled datetime
        StepText = "Write the pre-filled datetime row"
        WS.Range("C15").Value = "Pre-filled datetime"
        WS.Range("D15").Value = VBA.DateSerial(2026, 4, 6) + VBA.TimeSerial(20, 21, 13)
        WS.Range("E15").Value = "Positive"
        WS.Range("F15").Value = "Icon appears; the cell holds a date and time."
    'Empty general-format cell
        StepText = "Write the General row"
        WS.Range("C16").Value = "Empty general-format cell"
        WS.Range("E16").Value = "Usually negative"
        WS.Range("F16").Value = "No icon while it is empty and General."
    'Text cell
        StepText = "Write the text row"
        WS.Range("C17").Value = "Text cell"
        WS.Range("D17").Value = "ABC123"
        WS.Range("E17").Value = "Negative"
        WS.Range("F17").Value = "No icon; plain text does not qualify."
    'Formula returning a date
        StepText = "Write the formula row"
        WS.Range("C18").Value = "Formula returning date"
        WS.Range("D18").Formula = "=TODAY()"
        WS.Range("E18").Value = "Positive"
        WS.Range("F18").Value = "Icon appears; the formula is never overwritten."
    'Empty datetime-formatted cell
        StepText = "Write the empty datetime row"
        WS.Range("C19").Value = "Empty datetime-formatted cell"
        WS.Range("E19").Value = "Positive"
        WS.Range("F19").Value = "Icon appears; formatted for a date and time."

'-------------------------------------------------------------------------------
' APPLY NUMBER FORMATS
'-------------------------------------------------------------------------------
    'Apply the date format to the date-formatted rows
        StepText = "Apply the date format to D13, D14, D18"
        Application.Union(WS.Range("D13"), WS.Range("D14"), WS.Range("D18")).NumberFormat = _
            DEMO_FORMAT_DATE
    'Apply the datetime format to the datetime rows
        StepText = "Apply the datetime format to D15, D19"
        Application.Union(WS.Range("D15"), WS.Range("D19")).NumberFormat = DEMO_FORMAT_DATETIME
    'Leave the general-format row deliberately unformatted
        StepText = "Apply the General format to D16"
        WS.Range("D16").NumberFormat = "General"
    'Force the text row to text so it cannot be coerced to a date
        StepText = "Apply the text format to D17"
        WS.Range("D17").NumberFormat = "@"

'-------------------------------------------------------------------------------
' FORMAT SECTION
'-------------------------------------------------------------------------------
    'Format the whole input column as demo input cells
        StepText = "Format the input column"
        DEMO_Format_InputCell WS.Range(DEMO_SINGLE_INPUTS)
    'Mark the cells that should qualify for the picker in green
        StepText = "Colour the qualifying cells"
        Application.Union(WS.Range("D13:D15"), WS.Range("D18:D19")).Interior.Color = _
            DEMO_COLOR_QUALIFY
    'Leave the two non-qualifying cells in the builder's input colour, so the
    'positive and negative cases are distinguishable without reading the row
        StepText = "Colour the non-qualifying cells"
        WS.Range("D16:D17").Interior.Color = DEMO_COLOR_INPUT_FILL
    'Outline the section body
        StepText = "Outline the section"
        DEMO_SetRangeBorder WS.Range(DEMO_SINGLE_COLUMNS & ":" & "F19")

'-------------------------------------------------------------------------------
' EXIT PROCEDURE
'-------------------------------------------------------------------------------
        Exit Sub

'-------------------------------------------------------------------------------
' ERROR HANDLER
'-------------------------------------------------------------------------------
ErrorHandler:
    'Raise a descriptive error to the caller
        Err.Raise Err.Number, PROC_NAME, _
            "Single-cell section creation failed at step '" & StepText & "': " & Err.Description

End Sub

Private Sub DP_Demo_BuildFormatShowcaseSection(ByVal WS As Worksheet)

'
'-------------------------------------------------------------------------------
'                         BUILD FORMAT SHOWCASE SECTION
'-------------------------------------------------------------------------------
' PURPOSE
'   Builds the number-format showcase section
'
' WHY THIS EXISTS
'   Date-cell detection depends on the cell number format, not only on the value.
'   The section renders the same underlying date through several formats so a
'   tester can confirm each one is recognised
'
' INPUTS
'   WS
'     Demo worksheet
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Writes the section band, column headers and one row per format, applies each
'   format to its sample cell, and outlines the section
'
' ERROR POLICY
'   Raises a descriptive runtime error to the caller
'
' DEPENDENCIES
'   DEMO_Write_BandHeader
'   DEMO_Format_Labels
'   DEMO_Format_OutputCell
'   DEMO_SetRangeBorder
'
' NOTES
'   Sample cells are formatted as output rather than input. They demonstrate
'   rendering and are not the surfaces the picker is meant to write into
'
'   The long-date sample renders in the user's Excel language, which is what
'   makes it useful for exercising the UseLocalNames setting
'
' Author: Daniele Penza
' Updated: 2026-08-22
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME     As String = "M_DP_DEMO.DP_Demo_BuildFormatShowcaseSection"

    Dim SampleDate      As Date         'Shared sample date
    Dim SampleTime      As Date         'Shared sample time

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
        On Error GoTo ErrorHandler
    'Use one underlying value so every row differs only by format
        SampleDate = VBA.DateSerial(2026, 4, 5)
        SampleTime = VBA.TimeSerial(14, 35, 20)

'-------------------------------------------------------------------------------
' WRITE SECTION HEADER
'-------------------------------------------------------------------------------
    'Write the section band
        DEMO_Write_BandHeader WS.Range(DEMO_FORMAT_HEADER), "Format Showcase"
    'Write the column headers
        WS.Range("H12").Value = "Scenario"
        WS.Range("I12").Value = "Sample Cell"
        WS.Range("J12").Value = "Format"
        WS.Range("K12").Value = "Expected"
    'Format the column header row
        DEMO_Format_Labels WS.Range(DEMO_FORMAT_COLUMNS)
    'Centre the header captions over their columns
        WS.Range(DEMO_FORMAT_COLUMNS).HorizontalAlignment = xlCenter

'-------------------------------------------------------------------------------
' WRITE FORMAT ROWS
'-------------------------------------------------------------------------------
    'Standard short date
        DP_Demo_WriteFormatRow WS, 13, "dd/mm/yyyy", SampleDate, "dd/mm/yyyy"
    'Abbreviated month name
        DP_Demo_WriteFormatRow WS, 14, "dd-mmm-yyyy", SampleDate, "dd-mmm-yyyy"
    'Locale-dependent long date
        DP_Demo_WriteFormatRow WS, 15, "dddd, dd mmmm yyyy", SampleDate, "dddd, dd mmmm yyyy"
    'Date with time
        DP_Demo_WriteFormatRow WS, 16, "dd/mm/yyyy hh:mm", SampleDate + SampleTime, "dd/mm/yyyy hh:mm"
    'Time only
        DP_Demo_WriteFormatRow WS, 17, "hh:mm:ss", SampleTime, "hh:mm:ss"
    'US-ordered date
        DP_Demo_WriteFormatRow WS, 18, "mm/dd/yyyy", SampleDate, "mm/dd/yyyy"
    'ISO-ordered date
        DP_Demo_WriteFormatRow WS, 19, "yyyy-mm-dd", SampleDate, "yyyy-mm-dd"

'-------------------------------------------------------------------------------
' FORMAT SECTION
'-------------------------------------------------------------------------------
    'Format the sample column as demo output cells
        DEMO_Format_OutputCell WS.Range(DEMO_FORMAT_SAMPLES)
    'Every sample is a genuine date value and should qualify
        With WS.Range(DEMO_FORMAT_SAMPLES)
            .Interior.Color = DEMO_COLOR_QUALIFY
            .HorizontalAlignment = xlCenter
        End With
    'Outline the section body
        DEMO_SetRangeBorder WS.Range(DEMO_FORMAT_COLUMNS & ":" & "K19")

'-------------------------------------------------------------------------------
' EXIT PROCEDURE
'-------------------------------------------------------------------------------
        Exit Sub

'-------------------------------------------------------------------------------
' ERROR HANDLER
'-------------------------------------------------------------------------------
ErrorHandler:
    'Raise a descriptive error to the caller
        Err.Raise Err.Number, PROC_NAME, _
            "Format showcase section creation failed: " & Err.Description

End Sub

Private Sub DP_Demo_BuildMultiCellSection(ByVal WS As Worksheet)

'
'-------------------------------------------------------------------------------
'                           BUILD MULTI-CELL SECTION
'-------------------------------------------------------------------------------
' PURPOSE
'   Builds the multi-cell selection section
'
' WHY THIS EXISTS
'   Write-back scope is the highest-risk behaviour in the component. The section
'   gives a tester a contiguous and a discontiguous selection, so the written
'   scope can be observed directly. Write-back writes every area of a
'   discontiguous selection, so both scenarios are positive
'
' INPUTS
'   WS
'     Demo worksheet
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Writes the section band, column headers and scenario rows, formats the input
'   column, and outlines the section
'
' ERROR POLICY
'   Raises a descriptive runtime error to the caller
'
' DEPENDENCIES
'   DEMO_Write_BandHeader
'   DEMO_Format_Labels
'   DEMO_Format_InputCell
'   DEMO_SetRangeBorder
'
' NOTES
'   Three rows are left empty deliberately. A tester needs spare adjacent cells
'   to build a multi-cell selection with
'
'   The scenario captions name the cells to select and the notes name the
'   right-click entry, because the in-grid icon is for single cells (#92)
'
' Author: Daniele Penza
' Updated: 2026-12-24
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME     As String = "M_DP_DEMO.DP_Demo_BuildMultiCellSection"

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
        On Error GoTo ErrorHandler

'-------------------------------------------------------------------------------
' WRITE SECTION HEADER
'-------------------------------------------------------------------------------
    'Write the section band
        DEMO_Write_BandHeader WS.Range(DEMO_MULTI_HEADER), "Multi-Cell Selection"
    'Write the column headers
        WS.Range("C22").Value = "Scenario"
        WS.Range("D22").Value = "Input Range"
        WS.Range("E22").Value = "Expected"
        WS.Range("F22").Value = "Notes"
    'Format the column header row
        DEMO_Format_Labels WS.Range(DEMO_MULTI_COLUMNS)
    'Centre the header captions over their columns
        WS.Range(DEMO_MULTI_COLUMNS).HorizontalAlignment = xlCenter

'-------------------------------------------------------------------------------
' WRITE SCENARIO ROWS
'-------------------------------------------------------------------------------
    'Contiguous multi-cell write-back. The in-grid icon is for single cells, so
    'the note names the right-click entry
        WS.Range("C23").Value = "Contiguous: D23:D24"
        WS.Range("E23").Value = "Positive"
        WS.Range("F23").Value = "Select both, right-click: both get the date."
    'Discontiguous multi-area write-back. D26 between the two areas must stay
    'untouched (#182)
        WS.Range("C24").Value = "Discontiguous: D25, D27"
        WS.Range("E24").Value = "Positive"
        WS.Range("F24").Value = "Ctrl+click to select both; D26 does not change."

'-------------------------------------------------------------------------------
' APPLY NUMBER FORMATS
'-------------------------------------------------------------------------------
    'Format the whole input column for date entry
        WS.Range(DEMO_MULTI_INPUTS).NumberFormat = DEMO_FORMAT_DATE

'-------------------------------------------------------------------------------
' FORMAT SECTION
'-------------------------------------------------------------------------------
    'Format the input column as demo input cells
        DEMO_Format_InputCell WS.Range(DEMO_MULTI_INPUTS)
    'Every cell in this column is a valid write-back target
        WS.Range(DEMO_MULTI_INPUTS).Interior.Color = DEMO_COLOR_QUALIFY
    'Outline the section body
        DEMO_SetRangeBorder WS.Range(DEMO_MULTI_COLUMNS & ":" & "F27")

'-------------------------------------------------------------------------------
' EXIT PROCEDURE
'-------------------------------------------------------------------------------
        Exit Sub

'-------------------------------------------------------------------------------
' ERROR HANDLER
'-------------------------------------------------------------------------------
ErrorHandler:
    'Raise a descriptive error to the caller
        Err.Raise Err.Number, PROC_NAME, _
            "Multi-cell section creation failed: " & Err.Description

End Sub

Private Sub DP_Demo_BuildTableSection(ByVal WS As Worksheet)

'
'-------------------------------------------------------------------------------
'                           BUILD EXCEL TABLE SECTION
'-------------------------------------------------------------------------------
' PURPOSE
'   Builds the Excel Table demo section as a real ListObject
'
' WHY THIS EXISTS
'   Write-back into a structured table is the scenario behind the former
'   table-column write-scope defect, where picking a date in one table cell
'   wrote the whole column (#13). The section must be a genuine ListObject, not
'   a formatted range, or it does not exercise that path at all
'
' INPUTS
'   WS
'     Demo worksheet
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Creates the section band and ListObject, appends sample rows, applies date
'   and datetime formats to the table columns, removes the filter buttons and
'   the stray empty first row, then adds the Fill Table Column button and
'   writes the caption beside it that states the two write scopes
'
' ERROR POLICY
'   Raises a descriptive runtime error to the caller
'
' DEPENDENCIES
'   DEMO_Create_TableSection
'   DEMO_Table_AppendRow
'   DEMO_Btn_Add
'
' NOTES
'   The Expiry Date column is left empty on purpose. It is the shortest route to
'   comparing the two write scopes: picking a date in one of its cells writes
'   that cell only, while the Fill Table Column button fills the column after
'   reporting how many cells it would affect
'
'   The caption beside the button keeps the two write scopes side by side; it
'   replaces the third instruction line the sheet had before #92
'
'   The button and the caption are placed after the table is tidied. Deleting
'   the stray first row shifts the cells below the table up one row, so
'   anything placed earlier ends a row higher than its address says (#92)
'
' Author: Daniele Penza
' Updated: 2026-12-25
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME     As String = "M_DP_DEMO.DP_Demo_BuildTableSection"

    Dim DemoTable       As ListObject   'Created demo table
    Dim RowIndex        As Long         'Sample row index
    Dim TradeDate       As Date         'Sample trade date
    Dim SettlementDate  As Date         'Sample settlement date

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
    'Route failures to the error handler
        On Error GoTo ErrorHandler
    'Use fixed sample dates so the demo renders identically on every build
        TradeDate = VBA.DateSerial(2026, 4, 14)
        SettlementDate = VBA.DateSerial(2026, 5, 16)

'-------------------------------------------------------------------------------
' CREATE TABLE
'-------------------------------------------------------------------------------
    'Create the section band and the demo ListObject
        Set DemoTable = DEMO_Create_TableSection( _
            WS, _
            WS.Range(DEMO_TABLE_HEADER), _
            "Excel Table Demo", _
            WS.Range(DEMO_TABLE_TOPLEFT), _
            Array("Trade Date", "Settlement Date", "Expiry Date", "Timestamp"), _
            DEMO_TABLE_NAME, _
            DEMO_TABLE_STYLE)

    'Reject a section that did not produce a table
        If DemoTable Is Nothing Then
            Err.Raise vbObjectError + 513, PROC_NAME, _
                "Demo table '" & DEMO_TABLE_NAME & "' was not created"
        End If

'-------------------------------------------------------------------------------
' APPEND SAMPLE ROWS
'-------------------------------------------------------------------------------
    'Append the sample rows, leaving the expiry column empty
        For RowIndex = 1 To DEMO_TABLE_ROWS
            DEMO_Table_AppendRow DemoTable, _
                Array(TradeDate, SettlementDate, VBA.vbNullString, VBA.DateSerial(2026, 5, 13))
        Next RowIndex

'-------------------------------------------------------------------------------
' APPLY COLUMN FORMATS
'-------------------------------------------------------------------------------
    'Format the three date columns
        DemoTable.ListColumns("Trade Date").DataBodyRange.NumberFormat = DEMO_FORMAT_DATE
        DemoTable.ListColumns("Settlement Date").DataBodyRange.NumberFormat = DEMO_FORMAT_DATE
        DemoTable.ListColumns("Expiry Date").DataBodyRange.NumberFormat = DEMO_FORMAT_DATE
    'Format the timestamp column for date and time
        DemoTable.ListColumns("Timestamp").DataBodyRange.NumberFormat = DEMO_FORMAT_DATETIME

'-------------------------------------------------------------------------------
' TIDY TABLE
'-------------------------------------------------------------------------------
    'Remove the filter buttons. They add no value to a five-row demo and they
    'obscure the header captions at this column width
        DemoTable.ShowAutoFilter = False
    'A newly created ListObject carries one empty data row. Appending leaves it
    'stranded above the sample rows, so it is removed once the rows exist
        If DemoTable.ListRows.Count > DEMO_TABLE_ROWS Then
            If VBA.Len(VBA.CStr(DemoTable.ListRows(1).Range.Cells(1, 1).Value)) = 0 Then
                DemoTable.ListRows(1).Delete
            End If
        End If
    'Centre the table body
        DemoTable.DataBodyRange.HorizontalAlignment = xlCenter

'-------------------------------------------------------------------------------
' ADD EXPLICIT FILL BUTTON
'-------------------------------------------------------------------------------
    'Give the deliberate bulk operation a visible control, so the two write
    'scopes can be compared without leaving the sheet. It sits a few points
    'below row 29's top so it clears the table's last row
        DEMO_Btn_Add WS, "Btn_FillTableColumn", "Fill Table Column", _
            WS.Range("H29").Left, WS.Range("H29").Top + 8, 110, 24, _
            "DP_Demo_FillTableColumn"
    'State the two write scopes beside the button that performs the bulk one
        With WS.Range(DEMO_TABLE_CAPTION)
            .Merge
            .Value = "Pick a date in one Expiry Date cell: only that cell changes. " & _
                "Fill Table Column fills the whole column after you confirm."
            .HorizontalAlignment = xlLeft
            .VerticalAlignment = xlCenter
            .WrapText = True
        End With
    'Give the button and its caption room for three lines of text
        WS.Rows(DEMO_TABLE_CAPTION_ROWS).RowHeight = DEMO_TABLE_CAPTION_HEIGHT

'-------------------------------------------------------------------------------
' EXIT PROCEDURE
'-------------------------------------------------------------------------------
    'Release object references
        Set DemoTable = Nothing
        Exit Sub

'-------------------------------------------------------------------------------
' ERROR HANDLER
'-------------------------------------------------------------------------------
ErrorHandler:
    'Raise a descriptive error to the caller
        Err.Raise Err.Number, PROC_NAME, _
            "Table section creation failed: " & Err.Description

End Sub

Private Sub DP_Demo_WriteTechnicalNotes(ByVal WS As Worksheet)

'
'-------------------------------------------------------------------------------
'                             WRITE TECHNICAL NOTES
'-------------------------------------------------------------------------------
' PURPOSE
'   Writes the technical notes below the demo sections
'
' WHY THIS EXISTS
'   The protected-sheet behaviour of the in-grid icon surprises people and must
'   stay documented, but it is not what a first-time reader needs. Before #92
'   it filled the last line of the instruction block at the top of the sheet;
'   it now sits at the bottom, with the note on using the sheet as a checklist
'
' INPUTS
'   WS
'     Demo worksheet
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   - Writes a grey band in C32:K32
'   - Writes the protected-sheet caveat in C33:K33 and the acceptance note in
'     C34:K34, each merged, wrapped and two lines high
'   - Fills and outlines the two notes
'
' ERROR POLICY
'   Raises a descriptive runtime error to the caller
'
' DEPENDENCIES
'   DEMO_Write_BandHeader
'   DEMO_SetRangeBorder
'   Excel.Application.Union
'
' NOTES
'   The in-grid icon is a worksheet Shape, so sheet protection can suppress it
'   even when the target cell is unlocked, and the workaround is not obvious
'
'   The band starts below the Fill Table Column button and its caption, which
'   end in row 30
'
'   The two note rows are joined with Application.Union, not with a comma in
'   an address string, so the result does not depend on the locale's list
'   separator
'
' Author: Daniele Penza
' Updated: 2026-12-25
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME     As String = "M_DP_DEMO.DP_Demo_WriteTechnicalNotes"

    Dim NotesBlock      As Range        'The two note rows

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
        On Error GoTo ErrorHandler
        Set NotesBlock = Application.Union(WS.Range(DEMO_NOTES_PROTECTION), _
            WS.Range(DEMO_NOTES_ACCEPTANCE))

'-------------------------------------------------------------------------------
' WRITE NOTES
'-------------------------------------------------------------------------------
    'Write the band, grey so it reads as secondary to the four sections
        DEMO_Write_BandHeader WS.Range(DEMO_NOTES_HEADER), "Technical Notes", _
            FillColor:=DEMO_COLOR_SECONDARY_BAND
    'Record the protected-sheet behaviour
        With WS.Range(DEMO_NOTES_PROTECTION)
            .Merge
            .Value = "Protected sheets: the in-grid Date / Time Picker icon is a " & _
                "worksheet Shape, so on a protected sheet it may not appear even when " & _
                "the cell is unlocked. To keep it, the sheet must allow drawing objects " & _
                "(for example DrawingObjects:=False, optionally UserInterfaceOnly:=True " & _
                "for VBA operations)."
        End With
    'Explain the acceptance use of the sheet
        With WS.Range(DEMO_NOTES_ACCEPTANCE)
            .Merge
            .Value = "Checklist use: the Expected column of each section is the result " & _
                "to confirm. In the Excel Table, picking a date never fills the whole " & _
                "column on its own; only Fill Table Column does, after asking."
        End With

'-------------------------------------------------------------------------------
' FORMAT NOTES
'-------------------------------------------------------------------------------
    'Lay the notes out as wrapped text on the light grey panel
        With NotesBlock
            .HorizontalAlignment = xlLeft
            .VerticalAlignment = xlCenter
            .WrapText = True
            .Interior.Color = DEMO_COLOR_NOTES
        End With
    'Give each note two lines
        WS.Rows(DEMO_NOTES_BODY_ROWS).RowHeight = DEMO_TALL_ROW_HEIGHT
    'Outline each note without inner gridlines
        DEMO_SetRangeBorder WS.Range(DEMO_NOTES_PROTECTION), 0, xlThin, False
        DEMO_SetRangeBorder WS.Range(DEMO_NOTES_ACCEPTANCE), 0, xlThin, False

'-------------------------------------------------------------------------------
' EXIT PROCEDURE
'-------------------------------------------------------------------------------
    'Release object references
        Set NotesBlock = Nothing
        Exit Sub

'-------------------------------------------------------------------------------
' ERROR HANDLER
'-------------------------------------------------------------------------------
ErrorHandler:
    'Raise a descriptive error to the caller
        Err.Raise Err.Number, PROC_NAME, _
            "Technical notes creation failed: " & Err.Description

End Sub

'
'-------------------------------------------------------------------------------
'
'                                PRIVATE HELPERS
'
'-------------------------------------------------------------------------------
'

Private Sub DP_Demo_WriteFormatRow( _
    ByVal WS As Worksheet, _
    ByVal RowNumber As Long, _
    ByVal ScenarioText As String, _
    ByVal SampleValue As Date, _
    ByVal FormatText As String)
'
'-------------------------------------------------------------------------------
'                               WRITE FORMAT ROW
'-------------------------------------------------------------------------------
' PURPOSE
'   Writes one row of the number-format showcase
'
' WHY THIS EXISTS
'   Seven rows differ only by format string and sample value. A helper keeps the
'   section builder readable and makes the rows structurally identical
'
' INPUTS
'   WS
'     Demo worksheet
'   RowNumber
'     Worksheet row to write
'   ScenarioText
'     Scenario caption
'   SampleValue
'     Underlying date or time value
'   FormatText
'     Number format applied to the sample cell
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Writes the scenario, sample value, format string and expected verdict, then
'   applies the format to the sample cell
'
' ERROR POLICY
'   Raises errors normally
'
' DEPENDENCIES
'   None
'
' NOTES
'   The format string is written twice: once as the applied number format, once
'   as visible text, so the reader can compare the rendering against the format
'
' Author: Daniele Penza
' Updated: 2026-08-22
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' WRITE ROW
'-------------------------------------------------------------------------------
    'Write the scenario caption
        WS.Cells(RowNumber, "H").Value = ScenarioText
    'Write the sample value
        WS.Cells(RowNumber, "I").Value = SampleValue
    'Write the format string as visible text
        WS.Cells(RowNumber, "J").Value = FormatText
    'Write the expected verdict
        WS.Cells(RowNumber, "K").Value = "Positive"

'-------------------------------------------------------------------------------
' APPLY FORMAT
'-------------------------------------------------------------------------------
    'Apply the demonstrated format to the sample cell
        WS.Cells(RowNumber, "I").NumberFormat = FormatText

End Sub

Private Function DP_Demo_ResolveTargetWorkbook( _
    ByVal TargetWorkbook As Workbook) As Workbook
'
'-------------------------------------------------------------------------------
'                            RESOLVE TARGET WORKBOOK
'-------------------------------------------------------------------------------
' PURPOSE
'   Resolves the workbook that should receive the demo sheet
'
' WHY THIS EXISTS
'   The demo builder must work identically whether the code is embedded in a
'   workbook or loaded as an add-in. ThisWorkbook resolves to the add-in, which
'   cannot hold a demo sheet, so it must never be used as the fallback
'
' INPUTS
'   TargetWorkbook
'     Explicit target, or Nothing to use ActiveWorkbook
'
' RETURNS
'   Resolved workbook
'
' BEHAVIOR
'   Returns the supplied workbook when present. Otherwise returns ActiveWorkbook
'
' ERROR POLICY
'   Raises a descriptive runtime error when no workbook is available or the
'   resolved workbook cannot accept a new worksheet
'
' DEPENDENCIES
'   None
'
' NOTES
'   An add-in has no worksheets and reports ThisWorkbook.IsAddin as True. That
'   case is rejected explicitly rather than allowed to fail later with an opaque
'   subscript error
'
' Author: Daniele Penza
' Updated: 2026-08-22
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME     As String = "M_DP_DEMO.DP_Demo_ResolveTargetWorkbook"

    Dim ResolvedBook    As Workbook     'Resolved target workbook

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
        On Error GoTo ErrorHandler

'-------------------------------------------------------------------------------
' RESOLVE WORKBOOK
'-------------------------------------------------------------------------------
    'Use the supplied workbook when one was provided
        If Not TargetWorkbook Is Nothing Then
            Set ResolvedBook = TargetWorkbook
        Else
            Set ResolvedBook = Excel.Application.ActiveWorkbook
        End If

'-------------------------------------------------------------------------------
' VALIDATE WORKBOOK
'-------------------------------------------------------------------------------
    'Reject the case where no workbook is open
        If ResolvedBook Is Nothing Then
            Err.Raise vbObjectError + 513, PROC_NAME, _
                "No workbook is open. Open or create a workbook before building the demo sheet."
        End If
    'Reject an add-in, which cannot hold a demo worksheet
        If ResolvedBook.IsAddin Then
            Err.Raise vbObjectError + 514, PROC_NAME, _
                "'" & ResolvedBook.Name & "' is an add-in and cannot hold the demo sheet."
        End If
    'Reject a workbook whose structure is protected
        If ResolvedBook.ProtectStructure Then
            Err.Raise vbObjectError + 515, PROC_NAME, _
                "Workbook structure of '" & ResolvedBook.Name & "' is protected."
        End If

'-------------------------------------------------------------------------------
' RETURN WORKBOOK
'-------------------------------------------------------------------------------
    'Return the validated workbook
        Set DP_Demo_ResolveTargetWorkbook = ResolvedBook

'-------------------------------------------------------------------------------
' EXIT PROCEDURE
'-------------------------------------------------------------------------------
        Exit Function

'-------------------------------------------------------------------------------
' ERROR HANDLER
'-------------------------------------------------------------------------------
ErrorHandler:
    'Raise a descriptive error to the caller
        Err.Raise Err.Number, PROC_NAME, Err.Description

End Function

Private Function DP_Demo_TryGetDemoSheet( _
    ByVal Wb As Workbook) As Worksheet
'
'-------------------------------------------------------------------------------
'                              TRY GET DEMO SHEET
'-------------------------------------------------------------------------------
' PURPOSE
'   Returns the demo worksheet when it exists in the supplied workbook
'
' WHY THIS EXISTS
'   Callers need to distinguish a missing demo sheet from a failed lookup without
'   treating absence as an error
'
' INPUTS
'   Wb
'     Workbook to search
'
' RETURNS
'   The demo worksheet, or Nothing when it is not present
'
' BEHAVIOR
'   Probes the Worksheets collection by name and suppresses the lookup error
'
' ERROR POLICY
'   Does not raise. Absence is a normal outcome
'
' DEPENDENCIES
'   None
'
' NOTES
'   The lookup is by name, so a demo sheet renamed by the user is not found and
'   a new one is built alongside it
'
' Author: Daniele Penza
' Updated: 2026-08-22
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Dim FoundSheet      As Worksheet    'Demo worksheet when present

'-------------------------------------------------------------------------------
' PROBE FOR SHEET
'-------------------------------------------------------------------------------
    'Suppress the lookup error raised when the sheet does not exist
        On Error Resume Next
        Set FoundSheet = Wb.Worksheets(DEMO_SHEET_NAME)
        Err.Clear
        On Error GoTo 0

'-------------------------------------------------------------------------------
' RETURN RESULT
'-------------------------------------------------------------------------------
    'Return the demo worksheet, or Nothing when it was not found
        Set DP_Demo_TryGetDemoSheet = FoundSheet

End Function
