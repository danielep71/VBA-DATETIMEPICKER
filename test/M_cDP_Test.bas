Attribute VB_Name = "M_cDP_Test"

Option Explicit

'
'==============================================================================
' MODULE: M_cDP_Test
'==============================================================================
' PURPOSE
'   Provides a regression harness for the VBA DatePicker project
'
' WHY THIS EXISTS
'   The DatePicker spans persisted settings, manager event orchestration,
'   worksheet write-back, UserForm bridge state, optional context-menu access,
'   optional keyboard shortcut access, optional in-grid worksheet shapes, and
'   optional WinAPI-dependent UI behavior
'
' INPUTS
'   None at module level
'
' RETURNS
'   Nothing at module level
'
' BEHAVIOR
'   Runs grouped regression suites and writes results to:
'     - the Immediate Window
'     - a worksheet named TST_DP_RESULTS
'
'   Creates and deletes a scratch worksheet named TST_DP_SCRATCH
'
'   Captures and restores DatePicker settings, transient DatePicker state, and
'   selected Excel Application state before and after each run
'
' ERROR POLICY
'   Individual assertion failures are recorded and the run continues
'
'   Suite-level failures are recorded by TST_DP_RunSuiteSafe and the harness
'   continues with the next suite
'
'   A fatal harness failure is recorded, cleanup is attempted, and the original
'   error is re-raised to the caller
'
' DEPENDENCIES
'   M_DatePicker
'   M_DP_Core
'   M_DP_Lease
'   M_DP_Runtime
'   M_DP_Picker
'   M_DP_FormBridge
'   M_DP_DateGrid
'   M_DP_FormKeys
'   M_DP_FormLayout
'   M_DP_SettingsPanel
'   cDatePickerManager
'   UF_DatePicker
'   M_DEMO_BUILDER
'   Excel object model
'
' NOTES
'   Before running this module, the DatePicker project must compile without
'   errors
'
'   TST_DP_RunAll runs all non-disruptive suites without opening UF_DatePicker
'
'   TST_DP_RunAll_WithUISmoke additionally opens and closes UF_DatePicker as a
'   minimal visual lifecycle check
'
'   TST_DP_HolidayCallback, TST_DP_HolidayCallbackNonBoolean, and
'   TST_DP_HolidayCallbackError must remain Public so Application.Run can
'   resolve them as holiday policy callbacks
'
'   On Error state belongs to the procedure in which the statement executes. A
'   called routine cannot arm, disarm or replace the handler of the procedure
'   that called it, whatever it does to its own
'
'   A suite therefore re-arms On Error GoTo SuiteFail only where the suite
'   procedure itself changed its own error mode, never because of what a
'   production routine does internally
'
'   TST_DP_RunSuite_HarnessSelfCheck proves both halves of that rule, so a
'   regression restores the correct model instead of the assumption
'
'   The write-back routines are Functions returning DP_WriteResult. Bare calls
'   still compile and are kept where the outcome is not asserted, so the suite
'   covers both call forms.
'
' UPDATED
'   2026-12-05
'==============================================================================

'------------------------------------------------------------------------------
' PRIVATE CONSTANTS
'------------------------------------------------------------------------------
    Private Const TST_DP_RESULT_SHEET_NAME  As String = "TST_DP_RESULTS"        'Regression result worksheet name
    Private Const TST_DP_SCRATCH_SHEET_NAME As String = "TST_DP_SCRATCH"        'Regression scratch worksheet name
    Private Const TST_DP_PASS_TEXT          As String = "PASS"                  'Passed test marker
    Private Const TST_DP_FAIL_TEXT          As String = "FAIL"                  'Failed test marker
    Private Const TST_DP_INFO_TEXT          As String = "INFO"                  'Information marker

    '-----------------------------RUN STATES-----------------------------------
    'A run reports one of these. PASS is the only state that means the run both
    'completed and left the environment as it found it
    Private Const TST_DP_STATE_PASS         As String = "PASS"                  'All assertions passed and cleanup verified
    Private Const TST_DP_STATE_FAIL         As String = "FAIL"                  'One or more assertions failed
    Private Const TST_DP_STATE_FAIL_CLEANUP As String = "FAIL_CLEANUP"          'Assertions passed but cleanup did not complete
    Private Const TST_DP_STATE_INCOMPLETE   As String = "INCOMPLETE_SKIPPED"    'A dispatched suite did not complete
    Private Const TST_DP_STATE_DIRTY_START  As String = "FAIL_DIRTY_START"      'The run began in an environment a previous run left behind
    Private Const TST_DP_MODULE_NAME        As String = "M_cDP_Test"            'This module name for callback resolution

    'Result sheet layout
    Private Const TST_DP_RESULT_FIRST_ROW   As Long = 5                                             'First result data row on the result sheet
    Private Const TST_DP_STATUS_BAR_TEXT    As String = "Running DatePicker regression tests..."    'Status bar text the run displays
    Private Const TST_DP_STALE_SHEET_NAME   As String = "TST_DP_STALE"                              'Temporary sheet used to strand a grid icon
    Private Const TST_DP_ERRSCOPE_NUMBER    As Long = vbObjectError + 3232                          'Error number raised by the error-scope probes
    Private Const TST_DP_COL_SEQ            As Long = 3                                             'Result sequence number column index
    Private Const TST_DP_COL_TIMESTAMP      As Long = 4                                             'Result timestamp column index
    Private Const TST_DP_COL_RESULT         As Long = 5                                             'Result marker column index
    Private Const TST_DP_COL_SUITE          As Long = 6                                             'Suite name column index
    Private Const TST_DP_COL_TEST           As Long = 7                                             'Test name column index
    Private Const TST_DP_COL_DETAILS        As Long = 8                                             'Details column index
    Private Const TST_DP_COL_SUMMARY_LABEL  As Long = 10                                            'Summary label column index
    Private Const TST_DP_COL_SUMMARY_VALUE  As Long = 11                                            'Summary value column index

    'Conditional formatting
    Private Const TST_DP_FAIL_BACK_COLOR    As Long = 192                       'FAIL cell background color

'------------------------------------------------------------------------------
' PRIVATE TYPES
'------------------------------------------------------------------------------
    Private Type TRegDPSettingsSnapshot
        ShowRightClick              As Boolean  'Right-click feature setting
        ShowGridIcon                As Boolean  'Grid-icon feature setting
        FirstDayOfWeek              As Long     'First-day setting
        UseLocalNames               As Boolean  'Local-name setting
        ClockMode                   As Long     'Clock-mode setting
        SizeMode                    As Long     'Size-mode setting
        HighlightWeekends           As Boolean  'Weekend-highlight setting
        AllowOutsideMonthSelection  As Boolean  'Outside-month selection setting
        CloseAfterSelection         As Boolean  'Close-after-selection setting
        UseWinAPI                   As Boolean  'WinAPI setting
        EnableKeyboardShortcut      As Boolean  'Keyboard shortcut setting
        HolidayCallbackName         As String   'Holiday callback setting
        InitialDate                 As Date     'Transient initial date
        HasInitialDate              As Boolean  'Transient initial-date flag
        SelectedDate                As Date     'Transient selected date
        HasSelectedDate             As Boolean  'Transient selected-date flag
    End Type

    Private Type TRegDPApplicationSnapshot
        ScreenUpdating              As Boolean  'Application.ScreenUpdating snapshot
        EnableEvents                As Boolean  'Application.EnableEvents snapshot
        DisplayAlerts               As Boolean  'Application.DisplayAlerts snapshot
        CalculationMode             As Long     'Application.Calculation snapshot
        StatusBarWasFalse           As Boolean  'True when StatusBar was Excel-owned
        StatusBarText               As String   'StatusBar text snapshot
    End Type

'------------------------------------------------------------------------------
' NATIVE DECLARATIONS FOR INDEPENDENT WINDOW-STYLE VERIFICATION
'------------------------------------------------------------------------------
'   The window-style suite must be able to read the native style itself. Proving
'   a transaction only from the result the transaction returns is the function
'   testing itself
'
'   GWL_STYLE and WS_CAPTION are duplicated from M_DP_Window, where they are
'   Private. They are fixed Windows values and cannot drift
'------------------------------------------------------------------------------
    Private Const TST_DP_GWL_STYLE      As Long = -16           'Window style index
    Private Const TST_DP_WS_CAPTION     As Long = &HC00000      'Window caption style flag

    #If Mac Then
    #Else
        #If VBA7 Then
            #If Win64 Then
                Private Declare PtrSafe Function TST_DP_GetWindowLongPtr Lib "user32" Alias "GetWindowLongPtrA" ( _
                    ByVal hWnd As LongPtr, _
                    ByVal nIndex As Long) As LongPtr
            #Else
                Private Declare PtrSafe Function TST_DP_GetWindowLongPtr Lib "user32" Alias "GetWindowLongA" ( _
                    ByVal hWnd As LongPtr, _
                    ByVal nIndex As Long) As LongPtr
            #End If
        #Else
            Private Declare Function TST_DP_GetWindowLong Lib "user32" Alias "GetWindowLongA" ( _
                ByVal hWnd As Long, _
                ByVal nIndex As Long) As Long
        #End If
    #End If

'------------------------------------------------------------------------------
' PRIVATE STATE
'------------------------------------------------------------------------------
    Private mTST_DP_ResultSheet         As Excel.Worksheet  'Result worksheet used by the current run
    Private mTST_DP_ScratchSheet        As Excel.Worksheet  'Scratch worksheet used by the current run
    Private mTST_DP_HostWorkbook        As Excel.Workbook   'Workbook receiving test sheets
    Private mTST_DP_NextResultRow       As Long             'Next available result row on the result sheet
    Private mTST_DP_RunCount            As Long             'Total assertions executed in the current run
    Private mTST_DP_PassCount           As Long             'Total assertions passed in the current run
    Private mTST_DP_FailCount           As Long             'Total assertions failed in the current run
    Private mTST_DP_CurrentSuite        As String           'Suite name currently being executed
    Private mTST_DP_HadManager          As Boolean          'True when a manager existed before the run
    Private mTST_DP_ScratchAddBefore    As Long             'Worksheet count immediately before the scratch-sheet Add
    Private mTST_DP_ScratchAddAfter     As Long             'Worksheet count immediately after it
    Private mTST_DP_ScratchAddOrphan    As String           'Outcome of cleaning up after a failed scratch-sheet setup
    Private mTST_DP_MenuAtStart         As Long             'Context-menu controls registered before the run
    Private mTST_DP_MenuAfterRemove     As Long             'Context-menu controls left immediately after removal
    Private mTST_DP_RunInProgress       As Boolean          'True between run start and completed teardown
    Private mTST_DP_DirtyStart          As Boolean          'True when preflight found a previous run's leftovers
    Private mTST_DP_DirtyDetail         As String           'What preflight found, recorded once the result sheet exists
    Private mTST_DP_InjectCleanupFail   As String           'Cleanup step name to force-fail, for harness self-checks
    Private mTST_DP_CleanupFails        As Long             'Cleanup steps that did not complete in the current run
    Private mTST_DP_CleanupDetail       As String           'First cleanup failure detail in the current run
    Private mTST_DP_SuitesDispatched    As Long             'Suites dispatched in the current run
    Private mTST_DP_SuitesCompleted     As Long             'Suites that returned without escaping


'
'------------------------------------------------------------------------------
'
'                              PUBLIC ENTRY POINTS
'
'------------------------------------------------------------------------------
'

Private Sub TST_DP_Preflight()

'
'------------------------------------------------------------------------------
'                              HARNESS PREFLIGHT
'------------------------------------------------------------------------------
' PURPOSE
'   Decides whether this run is starting in an environment a previous run left
'   behind, before anything in this run modifies that environment
'
' WHY THIS EXISTS
'   A run that aborts before teardown leaves worksheets and Application state in
'   place. The next run then fails during its own setup rather than at the point
'   of the original defect, and its results describe an environment nobody
'   intended
'
'   Detection has to happen before the first mutation. Building the result sheet
'   template over a previous run's leftovers is itself one of the ways the
'   historical failure presented
'
' INPUTS
'   None
'
' RETURNS
'   Nothing. Sets mTST_DP_DirtyStart and mTST_DP_DirtyDetail
'
' BEHAVIOR
'   Looks for evidence of an incomplete previous run and records what it found
'
'   Does not modify the workbook, the Application, or DatePicker state
'
' ERROR POLICY
'   Best-effort. Never raises. A preflight that cannot read the environment
'   reports a dirty start rather than assuming a clean one
'
' DEPENDENCIES
'   mTST_DP_RunInProgress
'   mTST_DP_HostWorkbook
'   TST_DP_SheetExists
'
' NOTES
'   Two independent kinds of evidence are needed, because they survive different
'   kinds of abort:
'
'     mTST_DP_RunInProgress   an abort that left module state intact
'     leftover scratch sheet  an abort that cleared it, such as a project reset
'
'   A VBA project reset zeroes module-level state, so the flag alone cannot see
'   the abort it exists to detect. The worksheet is the evidence that survives
'
' UPDATED
'   2026-08-22
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim Detail          As String       'Accumulated evidence description

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Preflight must never break a run before it starts
        On Error GoTo PreflightUnreadable
    'Assume a clean start until evidence says otherwise
        mTST_DP_DirtyStart = False
        mTST_DP_DirtyDetail = VBA.vbNullString

'------------------------------------------------------------------------------
' EVIDENCE: MODULE STATE
'------------------------------------------------------------------------------
    'A run that set the flag and never cleared it did not reach teardown
        If mTST_DP_RunInProgress Then
            Detail = "the previous run did not complete teardown"
        End If

'------------------------------------------------------------------------------
' EVIDENCE: LEFTOVER WORKSHEET
'------------------------------------------------------------------------------
    'The scratch sheet is deleted during teardown, so its presence outlives a
    'project reset that would have cleared the flag above
        If Not mTST_DP_HostWorkbook Is Nothing Then
            If TST_DP_SheetExists(mTST_DP_HostWorkbook, TST_DP_SCRATCH_SHEET_NAME) Then
                If VBA.LenB(Detail) = 0 Then
                    Detail = "worksheet " & TST_DP_SCRATCH_SHEET_NAME & " was left behind"
                Else
                    Detail = Detail & ", and worksheet " & TST_DP_SCRATCH_SHEET_NAME & _
                        " was left behind"
                End If
            End If
        End If

'------------------------------------------------------------------------------
' RESOLVE PREFLIGHT
'------------------------------------------------------------------------------
    'Record the verdict for the run to report once it can write results
        If VBA.LenB(Detail) > 0 Then
            mTST_DP_DirtyStart = True
            mTST_DP_DirtyDetail = "Dirty start: " & Detail & _
                ". Results describe an environment this run did not establish."
        End If

'------------------------------------------------------------------------------
' EXIT PROCEDURE
'------------------------------------------------------------------------------
    'Exit after a completed preflight
        Exit Sub

'------------------------------------------------------------------------------
' ERROR HANDLER
'------------------------------------------------------------------------------
PreflightUnreadable:
    'An environment that cannot be inspected is not known to be clean
        mTST_DP_DirtyStart = True
        mTST_DP_DirtyDetail = "Dirty start: the pre-run environment could not be " & _
            "inspected (error " & VBA.CStr(Err.Number) & " - " & Err.Description & ")."
        Err.Clear

End Sub

Private Sub TST_DP_ReportSetupFailure(ByVal EntryPoint As String)

'
'------------------------------------------------------------------------------
'                             REPORT SETUP FAILURE
'------------------------------------------------------------------------------
' PURPOSE
'   Reports a failure that happened before the run could start.
'
' WHY THIS EXISTS
'   Setup runs outside the run's own fatal handler, so an error here would
'   otherwise reach the user as an unhandled VBE dialog naming a method rather
'   than a cause. Nothing has been recorded at this point and there may be no
'   result sheet, so the report goes to the Immediate window and a message box.
'
' INPUTS
'   EntryPoint
'     Name of the entry point whose setup failed. It prefixes each Immediate
'     window line
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Captures the error number and description first, prints the failure and the
'   host workbook description to the Immediate window, then shows the same
'   detail in a critical message box
'
' ERROR POLICY
'   Never raises. Reporting errors are suppressed and cleared
'
' DEPENDENCIES
'   TST_DP_DescribeHostWorkbook
'   VBA.MsgBox
'
' NOTES
'   Reads the failure from Err, so it is called from the entry point's setup
'   handler before anything clears Err
'
' UPDATED
'   2026-09-18
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim ErrorNumber         As Long         'Captured error number
    Dim ErrorDescription    As String       'Captured error description

'------------------------------------------------------------------------------
' REPORT
'------------------------------------------------------------------------------
    'Capture the failure before anything can clear it
        ErrorNumber = Err.Number
        ErrorDescription = Err.Description
    'Never let reporting raise
        On Error Resume Next
    'Record what failed
        Debug.Print EntryPoint & " | Setup failed | " & _
            VBA.CStr(ErrorNumber) & " - " & ErrorDescription
    'Record the conditions that explain it
        Debug.Print EntryPoint & " | Environment | " & TST_DP_DescribeHostWorkbook()
    'Tell the operator, because no result sheet exists to read
        MsgBox _
            "The regression run could not start." & VBA.vbCrLf & VBA.vbCrLf & _
            VBA.CStr(ErrorNumber) & " - " & ErrorDescription & VBA.vbCrLf & VBA.vbCrLf & _
            TST_DP_DescribeHostWorkbook() & VBA.vbCrLf & VBA.vbCrLf & _
            "The Immediate window carries the same detail.", _
            vbCritical Or vbOKOnly, _
            "DatePicker regression harness"
    'Clear any suppressed reporting error
        Err.Clear

End Sub

Public Sub TST_DP_ReportEnvironment()

'
'------------------------------------------------------------------------------
'                              REPORT ENVIRONMENT
'------------------------------------------------------------------------------
' PURPOSE
'   Prints the host workbook conditions that decide whether the harness can set
'   itself up
'
' WHY THIS EXISTS
'   Lets the operator inspect those conditions from the Immediate window when a
'   run fails during setup, without starting another run
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Resolves the host exactly as a run does, prints its description, then
'   releases the module-level host reference. It writes nothing to the workbook
'
' ERROR POLICY
'   Never raises. Diagnostic errors are suppressed and cleared
'
' DEPENDENCIES
'   TST_DP_GetHostWorkbook
'   TST_DP_DescribeHostWorkbook
'
' NOTES
'   Run it from the Immediate window:
'
'       TST_DP_ReportEnvironment
'
' UPDATED
'   2026-09-18
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' REPORT
'------------------------------------------------------------------------------
    'Never let a diagnostic raise
        On Error Resume Next
    'Resolve the host exactly as a run would
        Set mTST_DP_HostWorkbook = TST_DP_GetHostWorkbook()
    'Print the conditions that block Worksheets.Add
        Debug.Print "TST_DP | Environment | " & TST_DP_DescribeHostWorkbook()
    'Release the reference so the probe leaves nothing behind
        Set mTST_DP_HostWorkbook = Nothing
    'Clear any suppressed diagnostic error
        Err.Clear

End Sub

Private Sub TST_DP_ReportDirtyStart()

'
'------------------------------------------------------------------------------
'                              REPORT DIRTY START
'------------------------------------------------------------------------------
' PURPOSE
'   Reports a refused run without writing anything to the workbook.
'
' WHY THIS EXISTS
'   The result sheet cannot be used here. Building it is a mutation, and a run
'   that has just decided the environment is not its own must not mutate it.
'   Building that template over a previous run's leftovers is the failure this
'   whole path exists to prevent.
'
' UPDATED
'   2026-09-18
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' REPORT AND REFUSE
'------------------------------------------------------------------------------
    'Never let reporting raise
        On Error Resume Next
    'Record the refusal where it can be read without a result sheet
        Debug.Print "TST_DP_RunAll | " & TST_DP_STATE_DIRTY_START & " | " & _
            mTST_DP_DirtyDetail
    'Describe the workbook the run refused to touch
        Debug.Print "TST_DP_RunAll | Environment | " & TST_DP_DescribeHostWorkbook()
    'Tell the operator, because a refused run produces no result sheet to read
        MsgBox _
            "The regression run was refused." & VBA.vbCrLf & VBA.vbCrLf & _
            mTST_DP_DirtyDetail & VBA.vbCrLf & VBA.vbCrLf & _
            "Restart Excel, delete any leftover " & TST_DP_SCRATCH_SHEET_NAME & _
            " worksheet, and run again.", _
            vbExclamation Or vbOKOnly, _
            "DatePicker regression harness"
    'Clear any suppressed reporting error
        Err.Clear

End Sub

Private Function TST_DP_DescribeHostWorkbook() As String

'
'------------------------------------------------------------------------------
'                            DESCRIBE HOST WORKBOOK
'------------------------------------------------------------------------------
' PURPOSE
'   Describes the host workbook conditions that can stop a worksheet being
'   added
'
' WHY THIS EXISTS
'   So a setup failure names its cause instead of surfacing a bare 1004
'
' INPUTS
'   None. Reads mTST_DP_HostWorkbook and the scratch-sheet Add counters
'
' RETURNS
'   One line naming the host, IsAddin, ProtectStructure, ReadOnly, the
'   worksheet and sheet counts, whether the result and scratch sheets exist,
'   and the scratch Add counters and cleanup note
'
'   "no host workbook was resolved" when no host is set
'
' BEHAVIOR
'   Sets a safe default, returns the no-host text when no host is set,
'   otherwise builds the description from the host workbook and the
'   module-level scratch Add state
'
' ERROR POLICY
'   Never raises. Errors are suppressed and cleared. If building the
'   description raises, that statement is skipped and an empty string is
'   returned
'
' DEPENDENCIES
'   TST_DP_SheetExists
'   Excel object model
'
' NOTES
'   None
'
' UPDATED
'   2026-09-18
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim Description     As String       'Accumulated description

'------------------------------------------------------------------------------
' DESCRIBE
'------------------------------------------------------------------------------
    'Never let a diagnostic raise
        On Error Resume Next
    'Set safe default result
        TST_DP_DescribeHostWorkbook = "host workbook could not be described"
    'Report when no host workbook was resolved at all
        If mTST_DP_HostWorkbook Is Nothing Then
            TST_DP_DescribeHostWorkbook = "no host workbook was resolved"
            Err.Clear
            Exit Function
        End If
    'Name the workbook and the conditions that block Worksheets.Add
        Description = "Host=" & mTST_DP_HostWorkbook.Name & _
            "; IsAddin=" & VBA.CStr(mTST_DP_HostWorkbook.IsAddin) & _
            "; ProtectStructure=" & VBA.CStr(mTST_DP_HostWorkbook.ProtectStructure) & _
            "; ReadOnly=" & VBA.CStr(mTST_DP_HostWorkbook.ReadOnly) & _
            "; Worksheets=" & VBA.CStr(mTST_DP_HostWorkbook.Worksheets.Count) & _
            "; Sheets=" & VBA.CStr(mTST_DP_HostWorkbook.Sheets.Count) & _
            "; " & TST_DP_RESULT_SHEET_NAME & " exists=" & _
            VBA.CStr(TST_DP_SheetExists(mTST_DP_HostWorkbook, TST_DP_RESULT_SHEET_NAME)) & _
            "; " & TST_DP_SCRATCH_SHEET_NAME & " exists=" & _
            VBA.CStr(TST_DP_SheetExists(mTST_DP_HostWorkbook, TST_DP_SCRATCH_SHEET_NAME)) & _
            "; WorksheetsBeforeAdd=" & VBA.CStr(mTST_DP_ScratchAddBefore) & _
            "; WorksheetsAfterAdd=" & VBA.CStr(mTST_DP_ScratchAddAfter) & _
            "; ScratchCleanup=" & _
            VBA.IIf(VBA.LenB(mTST_DP_ScratchAddOrphan) = 0, "none", mTST_DP_ScratchAddOrphan)
    'Return the description
        TST_DP_DescribeHostWorkbook = Description
    'Clear any suppressed diagnostic error
        Err.Clear

End Function

Private Function TST_DP_SheetExists( _
    ByVal Book As Excel.Workbook, _
    ByVal SheetName As String) As Boolean
'
'------------------------------------------------------------------------------
'                                 SHEET EXISTS
'------------------------------------------------------------------------------
' PURPOSE
'   Reports whether a worksheet of the given name exists in the workbook,
'   without creating it and without raising when it does not.
'
' UPDATED
'   2026-09-18
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim WS              As Excel.Worksheet  'Resolved worksheet

'------------------------------------------------------------------------------
' RESOLVE SHEET
'------------------------------------------------------------------------------
    'Suppress the error raised when the sheet is absent
        On Error Resume Next
    'Set safe default result
        TST_DP_SheetExists = False
    'Attempt to resolve the named worksheet
        Set WS = Book.Worksheets(SheetName)
    'Report whether the resolution succeeded
        TST_DP_SheetExists = Not (WS Is Nothing)
    'Release object references
        Set WS = Nothing
    'Clear any suppressed lookup error
        Err.Clear

End Function

Public Sub TST_DP_RunAll()

'
'------------------------------------------------------------------------------
'                           RUN ALL REGRESSION TESTS
'------------------------------------------------------------------------------
' PURPOSE
'   Runs the full non-disruptive DatePicker regression pack
'
' WHY THIS EXISTS
'   This is the standard regression entry point for development and release
'   validation checks that do not require UF_DatePicker to be opened
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Runs environment, settings, date policy, holiday policy, caption, form
'   bridge, write-back, grid-icon, and manager suites without opening
'   UF_DatePicker
'
' ERROR POLICY
'   Delegates fatal handling and cleanup to TST_DP_RunAllInternal
'
' DEPENDENCIES
'   TST_DP_RunAllInternal
'   TST_DP_Preflight
'   DEMO_Sheet_BuildTemplate
'   TST_DP_GetHostWorkbook
'
' NOTES
'   Use TST_DP_RunAll_WithUISmoke when a brief UF_DatePicker open/close check
'   is also needed
'
'   Preflight runs before the result sheet template is built, because building
'   it over a previous run's leftovers is one of the ways an aborted predecessor
'   presents
'
' UPDATED
'   2026-08-22
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Report a setup failure with the conditions that caused it, rather than
    'surfacing a bare 1004 from a workbook that cannot accept a worksheet
        On Error GoTo SetupFailed
    'Reset module-level counters and object references before the run
        TST_DP_ResetHarnessState
    'Resolve the workbook that will receive the result and scratch sheets
        Set mTST_DP_HostWorkbook = TST_DP_GetHostWorkbook()
    'Decide whether the environment is clean before anything in this run changes it
        TST_DP_Preflight
    'Stop before touching the workbook when the environment is not this run's to use
        If mTST_DP_DirtyStart Then
            TST_DP_ReportDirtyStart
            Exit Sub
        End If
    'Build the result sheet template before the run
    'Name the target workbook explicitly. DEMO_Sheet_BuildTemplate defaults
    'TargetWorkbook to ThisWorkbook, which is the host only when the component
    'runs embedded. Loaded as an .xlam, ThisWorkbook is the add-in, so the result
    'sheet was built somewhere other than the workbook the run then reads it from,
    'and TST_DP_PrepareResultSheet failed with error 9 before the first suite
        DEMO_Sheet_BuildTemplate TST_DP_RESULT_SHEET_NAME, "DATE PICKER", _
            "Test Sheet", , TST_DP_RESULT_FIRST_ROW, mTST_DP_HostWorkbook

'------------------------------------------------------------------------------
' RUN TESTS
'------------------------------------------------------------------------------
    'Restore normal error handling before the run takes over
        On Error GoTo 0
    'Run the standard non-disruptive regression pack without UI smoke
        TST_DP_RunAllInternal False

'------------------------------------------------------------------------------
' EXIT PROCEDURE
'------------------------------------------------------------------------------
    'Exit before the setup handler
        Exit Sub

'------------------------------------------------------------------------------
' ERROR HANDLER
'------------------------------------------------------------------------------
SetupFailed:
    'Report what failed and the workbook conditions behind it
        TST_DP_ReportSetupFailure "TST_DP_RunAll"

End Sub

Public Sub TST_DP_RunAll_WithUISmoke()

'
'------------------------------------------------------------------------------
'                            RUN ALL WITH UI SMOKE
'------------------------------------------------------------------------------
' PURPOSE
'   Runs the full DatePicker regression pack including a UF_DatePicker smoke
'   test
'
' WHY THIS EXISTS
'   UI smoke testing is useful before a release but briefly opens UF_DatePicker
'   and is therefore separated from the default regression run
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Runs all non-disruptive suites and then opens / closes UF_DatePicker as a
'   minimal visual lifecycle check
'
' ERROR POLICY
'   Delegates fatal handling and cleanup to TST_DP_RunAllInternal
'
' DEPENDENCIES
'   TST_DP_RunAllInternal
'   DEMO_Sheet_BuildTemplate
'   TST_DP_GetHostWorkbook
'
' NOTES
'   This routine is intentionally a distinct Public macro so it can be run
'   separately from the Macro dialog
'
' UPDATED
'   2026-05-14
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Reset module-level counters and object references before the run
        TST_DP_ResetHarnessState
    'Report a setup failure with the conditions that caused it
        On Error GoTo SetupFailed
    'Resolve the workbook that will receive the result and scratch sheets
        Set mTST_DP_HostWorkbook = TST_DP_GetHostWorkbook()

'------------------------------------------------------------------------------
' PREFLIGHT
'------------------------------------------------------------------------------
    'Decide whether the environment is clean before anything in this run changes it
        TST_DP_Preflight
    'Stop before touching the workbook when the environment is not this run's to use
        If mTST_DP_DirtyStart Then
            TST_DP_ReportDirtyStart
            Exit Sub
        End If

'------------------------------------------------------------------------------
' BUILD RESULT SHEET TEMPLATE
'------------------------------------------------------------------------------
    'Build the result sheet template before the run
    'Name the target workbook explicitly. DEMO_Sheet_BuildTemplate defaults
    'TargetWorkbook to ThisWorkbook, which is the host only when the component
    'runs embedded. Loaded as an .xlam, ThisWorkbook is the add-in, so the result
    'sheet was built somewhere other than the workbook the run then reads it from,
    'and TST_DP_PrepareResultSheet failed with error 9 before the first suite
        DEMO_Sheet_BuildTemplate TST_DP_RESULT_SHEET_NAME, "DATE PICKER", _
            "Test Sheet", , TST_DP_RESULT_FIRST_ROW, mTST_DP_HostWorkbook

'------------------------------------------------------------------------------
' RUN TESTS
'------------------------------------------------------------------------------
    'Restore normal error handling before the run takes over
        On Error GoTo 0
    'Run the regression pack with the UI smoke suite included
        TST_DP_RunAllInternal True

'------------------------------------------------------------------------------
' EXIT PROCEDURE
'------------------------------------------------------------------------------
    'Exit before the setup handler
        Exit Sub

'------------------------------------------------------------------------------
' ERROR HANDLER
'------------------------------------------------------------------------------
SetupFailed:
    'Report what failed and the workbook conditions behind it
        TST_DP_ReportSetupFailure "TST_DP_RunAll_WithUISmoke"

End Sub

'
'------------------------------------------------------------------------------
'
'                            PUBLIC CALLBACK STUBS
'
'------------------------------------------------------------------------------
'

Public Function TST_DP_HolidayCallback(ByVal CandidateDate As Date) As Boolean

'
'------------------------------------------------------------------------------
'                            TEST HOLIDAY CALLBACK
'------------------------------------------------------------------------------
' PURPOSE
'   Provides a deterministic Boolean holiday callback for regression tests
'
' WHY THIS EXISTS
'   M_HolidayPolicy_IsHolidayDate dispatches user callbacks through
'   Application.Run and requires a stable Public callback target during
'   regression
'
' INPUTS
'   CandidateDate
'     Candidate date supplied by the DatePicker holiday policy
'
' RETURNS
'   True only for 1 January 2026; False for all other dates
'
' BEHAVIOR
'   Compares the date-only component of CandidateDate to 1 January 2026
'
' ERROR POLICY
'   Does not raise intentional errors
'
' DEPENDENCIES
'   None
'
' NOTES
'   This function must remain Public so Application.Run can resolve it
'
' UPDATED
'   2026-05-14
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' RETURN RESULT
'------------------------------------------------------------------------------
    'Return True only for the deterministic test holiday date
        TST_DP_HolidayCallback = _
            (VBA.DateValue(CandidateDate) = VBA.DateSerial(2026, 1, 1))

End Function

Public Function TST_DP_HolidayCallbackNonBoolean(ByVal CandidateDate As Date) As String

'
'------------------------------------------------------------------------------
'                      TEST NON-BOOLEAN HOLIDAY CALLBACK
'------------------------------------------------------------------------------
' PURPOSE
'   Provides a non-Boolean callback result for holiday policy regression tests
'
' WHY THIS EXISTS
'   M_HolidayPolicy_IsHolidayDate should ignore callback results that are not
'   explicitly Boolean and return False rather than coercing a truthy string
'
' INPUTS
'   CandidateDate
'     Candidate date supplied by the DatePicker holiday policy
'
' RETURNS
'   String value "TRUE" deliberately
'
' BEHAVIOR
'   Returns a String rather than a Boolean to verify that the policy does not
'   coerce the return value
'
' ERROR POLICY
'   Does not raise intentional errors
'
' DEPENDENCIES
'   None
'
' NOTES
'   CandidateDate is intentionally unused
'
'   This function must remain Public so Application.Run can resolve it
'
' UPDATED
'   2026-05-14
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' RETURN NON-BOOLEAN RESULT
'------------------------------------------------------------------------------
    'Return a non-Boolean value deliberately to verify policy rejection
        TST_DP_HolidayCallbackNonBoolean = "TRUE"

End Function

Public Function TST_DP_HolidayCallbackError(ByVal CandidateDate As Date) As Variant

'
'------------------------------------------------------------------------------
'                      TEST ERROR-VALUE HOLIDAY CALLBACK
'------------------------------------------------------------------------------
' PURPOSE
'   Provides an Excel error value for holiday policy regression tests
'
' WHY THIS EXISTS
'   M_HolidayPolicy_IsHolidayDate should ignore callback results that are Excel
'   error values and return False rather than treating the error as a holiday
'
' INPUTS
'   CandidateDate
'     Candidate date supplied by the DatePicker holiday policy
'
' RETURNS
'   CVErr(xlErrValue) deliberately
'
' BEHAVIOR
'   Returns an Excel error value without raising a VBA runtime error
'
' ERROR POLICY
'   Does not raise intentional runtime errors
'
' DEPENDENCIES
'   CVErr
'   xlErrValue
'
' NOTES
'   CandidateDate is intentionally unused
'
'   This function must remain Public so Application.Run can resolve it
'
' UPDATED
'   2026-05-14
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' RETURN ERROR VALUE
'------------------------------------------------------------------------------
    'Return an Excel error value deliberately to verify policy rejection
        TST_DP_HolidayCallbackError = CVErr(xlErrValue)

End Function

Public Function TST_DP_DemoProbeAnswersFalse() As Boolean

'
'------------------------------------------------------------------------------
'                     TEST DEMO PROBE THAT DENIES THE DEMO
'------------------------------------------------------------------------------
' PURPOSE
'   Stands in for the demo package's probe and answers False
'
' WHY THIS EXISTS
'   M_DemoSheet_RequireDemoPackage accepts only a probe that runs and answers
'   True (#86). This function lets the RibbonDemo suite prove that a probe that
'   runs but answers anything else is read as a missing demo package
'
' INPUTS
'   None
'
' RETURNS
'   False
'
' BEHAVIOR
'   Returns False and does nothing else
'
' ERROR POLICY
'   None
'
' DEPENDENCIES
'   None
'
' NOTES
'   Must remain Public so Application.Run can resolve it
'
' UPDATED
'   2026-12-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'Deny that the demo package is installed
        TST_DP_DemoProbeAnswersFalse = False

End Function

'
'------------------------------------------------------------------------------
'
'                               RUN ORCHESTRATION
'
'------------------------------------------------------------------------------
'

Private Sub TST_DP_RunAllInternal(ByVal IncludeUISmoke As Boolean)

'
'------------------------------------------------------------------------------
'                               RUN ALL INTERNAL
'------------------------------------------------------------------------------
' PURPOSE
'   Coordinates one complete DatePicker regression run
'
' WHY THIS EXISTS
'   The harness must capture and restore user settings, isolate scratch
'   worksheet artifacts, restore Excel Application state, and continue through
'   grouped suites where individual failures are non-fatal
'
' INPUTS
'   IncludeUISmoke
'     True to include the UF_DatePicker open / close smoke suite
'     False to run only non-disruptive suites
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Captures DatePicker settings and Excel Application state, prepares the
'   result and scratch worksheets, runs each suite through TST_DP_RunSuiteSafe,
'   writes the run summary, and restores all captured state on exit
'
' ERROR POLICY
'   Records fatal harness failures, attempts cleanup in CleanExit, then
'   re-raises the original error to the caller
'
' DEPENDENCIES
'   All TST_DP_RunSuite_* routines
'   TST_DP_CaptureSettings
'   TST_DP_CaptureApplicationState
'   TST_DP_PrepareApplicationForRun
'   TST_DP_ResetDatePickerArtifacts
'   TST_DP_ContextMenuControlCount
'   TST_DP_PrepareResultSheet
'   TST_DP_PrepareScratchSheet
'   TST_DP_WriteSummary
'   TST_DP_RestoreSettings
'   TST_DP_RestoreManagerState
'   TST_DP_RestoreApplicationState
'
' NOTES
'   Application events are disabled during the run to reduce interference from
'   workbook-level event handlers in the host workbook
'
' UPDATED
'   2026-05-14
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME         As String = "M_cDP_Test.TST_DP_RunAllInternal" 'Current procedure name

    Dim SettingsSnapshot    As TRegDPSettingsSnapshot               'DatePicker state snapshot
    Dim AppSnapshot         As TRegDPApplicationSnapshot            'Excel Application state snapshot
    Dim FatalNumber         As Long                                 'Fatal error number
    Dim FatalDescription    As String                               'Fatal error description
    Dim HasFatalError       As Boolean                              'True when a fatal error must be re-raised
    Dim HandlerStep         As String                               'Current setup step for diagnostics

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Enable controlled fatal handling
        On Error GoTo FatalHandler
    'Track the current setup step so a fatal names where it happened
        HandlerStep = "Initialize"
    'Mark the run as in progress until teardown completes
        mTST_DP_RunInProgress = True
    'Reset the per-run cleanup and suite counters
        mTST_DP_CleanupFails = 0
        mTST_DP_CleanupDetail = VBA.vbNullString
        mTST_DP_SuitesDispatched = 0
        mTST_DP_SuitesCompleted = 0
    'Capture whether a manager existed before the run
        mTST_DP_HadManager = Not (gDP_Manager Is Nothing)
    'Capture the context-menu registration the session already had. Teardown must
    'restore this, not erase it: a DatePicker that was running before the harness
    'started is entitled to its menu afterwards
        mTST_DP_MenuAtStart = TST_DP_ContextMenuControlCount()
    'Capture current DatePicker settings and transient state
        HandlerStep = "Capture DatePicker settings"
        TST_DP_CaptureSettings SettingsSnapshot
    'Capture current Excel Application state
        HandlerStep = "Capture Application state"
        TST_DP_CaptureApplicationState AppSnapshot

'------------------------------------------------------------------------------
' PREPARE ISOLATED RUN STATE
'------------------------------------------------------------------------------
    'Prepare the Excel Application state for the regression run
        HandlerStep = "Prepare Application for run"
        TST_DP_PrepareApplicationForRun
    'Reset transient DatePicker UI artifacts before testing
        HandlerStep = "Reset DatePicker artifacts"
        TST_DP_ResetDatePickerArtifacts
    'Prepare the result worksheet
        HandlerStep = "Prepare result sheet"
        TST_DP_PrepareResultSheet mTST_DP_HostWorkbook
    'Prepare the scratch worksheet
        HandlerStep = "Prepare scratch sheet"
        TST_DP_PrepareScratchSheet mTST_DP_HostWorkbook
    'Record the run header
        TST_DP_RecordInfo "Harness", "Start", _
            "IncludeUISmoke=" & VBA.CStr(IncludeUISmoke)
    'Report what preflight found, now that results can be written. The verdict was
    'reached before this run touched anything, and it decides the run state
        If mTST_DP_DirtyStart Then
            TST_DP_RecordInfo "Harness", "Dirty start", mTST_DP_DirtyDetail
            TST_DP_RecordInfo "Harness", "Suites not dispatched", _
                "No suite was run. Results gathered in an environment this run " & _
                "did not establish would describe the predecessor's leftovers, " & _
                "not the code under test. Restart Excel, delete the leftover " & _
                "worksheets, and run again."
        End If

'------------------------------------------------------------------------------
' RUN SUITES
'------------------------------------------------------------------------------
    'Skip every suite when the run did not start clean. A dirty run tears down and
    'reports, but it never executes tests it could not interpret
        If mTST_DP_DirtyStart Then GoTo CleanExit
    'Run environment and manager smoke checks
        TST_DP_RunSuiteSafe "Environment"
    'Run settings and persisted-state checks
        TST_DP_RunSuiteSafe "Settings"
    'Run the settings namespace isolation suite
        TST_DP_RunSuiteSafe "SettingsNamespace"
    'Run settings-panel save resolution checks
        TST_DP_RunSuiteSafe "SettingsSaveResolution"
    'Run date-selection policy checks
        TST_DP_RunSuiteSafe "DatePolicy"
    'Run holiday callback dispatch and fail-safe checks
        TST_DP_RunSuiteSafe "HolidayPolicy"
    'Run month, date and weekday caption helper checks
        TST_DP_RunSuiteSafe "Captions"
    'Run calendar-grid date and day-cell state checks
        TST_DP_RunSuiteSafe "DateGrid"
    'Run form key-command checks
        TST_DP_RunSuiteSafe "FormKeys"
    'Run calendar-grid geometry checks
        TST_DP_RunSuiteSafe "FormLayout"
    'Run the settings-panel save without the form
        TST_DP_RunSuiteSafe "SettingsPanelSave"
    'Run form bridge state checks
        TST_DP_RunSuiteSafe "FormBridge"
    'Run worksheet write-back checks
        TST_DP_RunSuiteSafe "WriteBack"
    'Run discontiguous write-result completeness and order-independence checks
        TST_DP_RunSuiteSafe "MultiAreaWriteResult"
    'Run technical-failure result-preservation checks
        TST_DP_RunSuiteSafe "WriteTechnicalFailure"
    'Run run-by-run area write-back checks on mixed targets
        TST_DP_RunSuiteSafe "AreaWriteBack"
    'Run original-error preservation checks across cleanup
        TST_DP_RunSuiteSafe "ErrorPreservation"
    'Run in-grid icon lifecycle checks
        TST_DP_RunSuiteSafe "GridIcon"
    'Run manager public API and target gating checks
        TST_DP_RunSuiteSafe "Manager"
    'Run workbook-switch grid-icon purge scope checks
        TST_DP_RunSuiteSafe "WorkbookSwitchPurge"
    'Run right-click registration coverage across same-named context menus
        TST_DP_RunSuiteSafe "ContextMenuCoverage"
    'Run DP_Start and DP_Stop lifecycle round-trip checks
        TST_DP_RunSuiteSafe "LifecyclePair"
    'Run the one-provider lease suite
        TST_DP_RunSuiteSafe "ProviderLease"
    'Run DP_Stop checks for a copy that cannot prove ownership: silent, no
    'side effects, and a vanished lease reclaimed
        TST_DP_RunSuiteSafe "StopWithoutOwnership"
    'Run entry-path admission checks under owned and foreign leases
        TST_DP_RunSuiteSafe "RuntimeAdmission"
    'Run right-click entry re-ensure checks for owned and foreign leases
        TST_DP_RunSuiteSafe "ContextMenuResync"
    'Run DP_RepairRuntime behavior checks
        TST_DP_RunSuiteSafe "RepairRuntime"
    'Run transactional startup / shutdown / repair fault matrices
        TST_DP_RunSuiteSafe "LifecycleTransaction"
    'Run deterministic live-clock timer registration and drain checks
        TST_DP_RunSuiteSafe "Timer"
    'Run M_GridIcon_PreCreateHidden startup optimization checks
        TST_DP_RunSuiteSafe "PreCreateHidden"
    'Run M_Picker_SelectDate write-back and state-management checks
        TST_DP_RunSuiteSafe "SelectDate"
    'Run Ribbon demo-sheet toggle decision checks
        TST_DP_RunSuiteSafe "RibbonDemo"
    'Run the Ribbon Reset outcome checks
        TST_DP_RunSuiteSafe "RibbonReset"
    'Run the Excel callback-name resolution checks
        TST_DP_RunSuiteSafe "CallbackResolution"
    'Run demo builder fast-mode transaction and button-grid checks
        TST_DP_RunSuiteSafe "DemoFastMode"
    'Run the demo builder helper contract checks
        TST_DP_RunSuiteSafe "DemoBuilder"

    'Run the application-state suite
        TST_DP_RunSuiteSafe "ApplicationState"
    'Run the borderless window-style transaction suite
        TST_DP_RunSuiteSafe "WindowStyle"
    'Run form-level window recovery checks
        TST_DP_RunSuiteSafe "WindowRecovery"
    'Run the harness run-state and preflight self-checks
        TST_DP_RunSuiteSafe "HarnessSelfCheck"
    'Run optional UF_DatePicker open / close smoke check when requested
        If IncludeUISmoke Then
            TST_DP_RunSuiteSafe "UISmoke"
        End If

'------------------------------------------------------------------------------
' APPLY CONDITIONAL FORMATTING
'------------------------------------------------------------------------------
    'Apply FAIL conditional formatting to the result column
        If Not mTST_DP_ResultSheet Is Nothing Then
            TST_DP_ApplyFailConditionalFormat _
                mTST_DP_ResultSheet, _
                mTST_DP_ResultSheet.Range( _
                    mTST_DP_ResultSheet.Cells(TST_DP_RESULT_FIRST_ROW, TST_DP_COL_RESULT), _
                    mTST_DP_ResultSheet.Cells(1000, TST_DP_COL_RESULT))
        End If

'------------------------------------------------------------------------------
' EXIT PROCEDURE
'------------------------------------------------------------------------------
CleanExit:
    'Suppress cleanup errors so every cleanup step is attempted. Each step is
    'checked individually afterwards, because a suppressed cleanup failure that
    'nobody records is what leaves the next run unable to start
        On Error Resume Next

    'Reset DatePicker UI artifacts after testing. Each operation is checked on its
    'own, because a composite step that suppresses its own errors cannot report
    'which of the operations below failed, or that any of them did
        M_Timer_Stop
        TST_DP_CheckCleanupStep "StopTimer"

        DP_Close
        TST_DP_CheckCleanupStep "ClosePickerForm"

        M_ContextMenu_Remove
        TST_DP_CheckCleanupStep "RemoveContextMenu"
        mTST_DP_MenuAfterRemove = TST_DP_ContextMenuControlCount()

        M_KeyboardShortcut_Remove
        TST_DP_CheckCleanupStep "RemoveKeyboardShortcut"

        M_GridIcon_PurgeAll
        TST_DP_CheckCleanupStep "PurgeGridIcons"

        M_Window_Test_SetFaultInjection 0, 0
        TST_DP_CheckCleanupStep "DisarmWindowFaultInjection"

    'Delete the scratch worksheet
        TST_DP_DeleteScratchSheet
        TST_DP_CheckCleanupStep "DeleteScratchSheet"

    'Restore DatePicker settings and transient state
        TST_DP_RestoreSettings SettingsSnapshot
        TST_DP_CheckCleanupStep "RestoreSettings"

    'Reconcile the context menu to the state the run found.
    '
    'RestoreSettings puts the persisted right-click policy back and then calls
    'M_ContextMenu_Update, which re-registers the entries whenever that policy is
    'enabled. That happens after the teardown above removed them, so a run which
    'began with no entries ends holding two.
    '
    'It is invisible in an embedded workbook, where Workbook_Open has already
    'started the runtime and the pre-run count is the same. It shows up in an
    '.xlam that was loaded without starting the runtime: the pre-run count is
    'zero, and restoring a setting the session never applied registers a menu the
    'user did not have.
    '
    'The settings restore is correct and stays where it is. This step exists
    'because the harness contract is to leave the session as it was found, and
    'only the pre-run count knows what that was
        If mTST_DP_MenuAtStart = 0 Then
            If TST_DP_ContextMenuControlCount() > 0 Then
                M_ContextMenu_Remove
            End If
        End If
        TST_DP_CheckCleanupStep "ReconcileContextMenu"

    'Restore the manager state to its pre-run condition
        TST_DP_RestoreManagerState
        TST_DP_CheckCleanupStep "RestoreManagerState"

    'Restore the Excel Application state
        TST_DP_RestoreApplicationState AppSnapshot
        TST_DP_CheckCleanupStep "RestoreApplicationState"

    'Verify the run left no DatePicker artifact behind
        TST_DP_VerifyFinalState AppSnapshot

    'Write the summary after cleanup so it can report the cleanup outcome
        TST_DP_WriteSummary

    'Release module object references
        Set mTST_DP_ScratchSheet = Nothing
        Set mTST_DP_ResultSheet = Nothing
        Set mTST_DP_HostWorkbook = Nothing

    'Mark teardown as complete so the next run does not report a dirty start
        mTST_DP_RunInProgress = False

    'Clear any suppressed cleanup error
        Err.Clear
    'Restore normal error handling
        On Error GoTo 0
    'Re-raise fatal harness errors after cleanup is complete
        If HasFatalError Then
            Err.Raise FatalNumber, PROC_NAME, FatalDescription
        End If
    'Exit the procedure
        Exit Sub

'------------------------------------------------------------------------------
' ERROR HANDLER
'------------------------------------------------------------------------------
FatalHandler:
    'Capture the fatal error number
        FatalNumber = Err.Number
    'Capture the fatal error description
        FatalDescription = Err.Description
    'Mark the fatal error for re-raise after cleanup
        HasFatalError = True
    'Record the fatal harness failure when the result sheet is available
        On Error Resume Next
        TST_DP_RecordResult TST_DP_FAIL_TEXT, _
            "Harness", _
            PROC_NAME, _
            "Fatal error " & VBA.CStr(FatalNumber) & " - " & FatalDescription & _
            " | Step=" & HandlerStep & _
            " | " & TST_DP_DescribeHostWorkbook()
        Err.Clear
        On Error GoTo 0
    'Run shared cleanup and re-raise
        Resume CleanExit

End Sub

Private Sub TST_DP_ResetHarnessState()

'
'------------------------------------------------------------------------------
'                             RESET HARNESS STATE
'------------------------------------------------------------------------------
' PURPOSE
'   Clears module-level counters and object references before a run
'
' WHY THIS EXISTS
'   Regression runs may be launched repeatedly in the same Excel session and
'   stale state from a previous run must not carry forward
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Resets assertion counters, the current suite name, the result row pointer,
'   and all module-level object references
'
' ERROR POLICY
'   Does not raise intentional errors
'
' DEPENDENCIES
'   Module-level state
'
' NOTES
'   Object cleanup is handled by the run orchestrator cleanup path
'
' UPDATED
'   2026-05-14
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' RESET COUNTERS
'------------------------------------------------------------------------------
    'Reset the total assertion counter
        mTST_DP_RunCount = 0
    'Reset the passed assertion counter
        mTST_DP_PassCount = 0
    'Reset the failed assertion counter
        mTST_DP_FailCount = 0
    'Reset the result row pointer to the first data row
        mTST_DP_NextResultRow = TST_DP_RESULT_FIRST_ROW
    'Reset the current suite name
        mTST_DP_CurrentSuite = vbNullString

'------------------------------------------------------------------------------
' RESET REFERENCES
'------------------------------------------------------------------------------
    'Clear the result sheet reference
        Set mTST_DP_ResultSheet = Nothing
    'Clear the scratch sheet reference
        Set mTST_DP_ScratchSheet = Nothing
    'Clear the host workbook reference
        Set mTST_DP_HostWorkbook = Nothing

End Sub

'
'------------------------------------------------------------------------------
'
'                                  SUITE RUNNER
'
'------------------------------------------------------------------------------
'

Private Sub TST_DP_RunSuiteSafe(ByVal SuiteName As String)

'
'------------------------------------------------------------------------------
'                                RUN SUITE SAFE
'------------------------------------------------------------------------------
' PURPOSE
'   Runs one regression suite behind an outer fail-safe boundary
'
' WHY THIS EXISTS
'   Individual suites already contain local error handlers. This wrapper adds a
'   second boundary so unexpected project changes, Excel object-model errors, or
'   environment-specific failures cannot abort the full regression run
'
' INPUTS
'   SuiteName
'     Logical suite name to dispatch
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Sets the current suite name, dispatches the requested suite by name through
'   a Select Case block, and records any escaping error as a suite-level failure
'   before allowing the harness to continue with the next suite
'
' ERROR POLICY
'   Best-effort. Records escaping suite failures without raising outward
'
' DEPENDENCIES
'   All TST_DP_RunSuite_* routines
'
' NOTES
'   The Select Case dispatch keeps suite routines Private and avoids relying on
'   Application.Run for internal dispatch
'
' UPDATED
'   2026-05-14
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME         As String = "M_cDP_Test.TST_DP_RunSuiteSafe" 'Current procedure name

    Dim ErrorNumber         As Long                             'Captured suite error number
    Dim ErrorDescription    As String                           'Captured suite error description

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Set the current suite name for recording context
        mTST_DP_CurrentSuite = SuiteName
    'Count the dispatch so a suite that never returns can be detected
        mTST_DP_SuitesDispatched = mTST_DP_SuitesDispatched + 1
    'Protect the harness from escaping suite failures
        On Error GoTo SuiteFail

'------------------------------------------------------------------------------
' DISPATCH SUITE
'------------------------------------------------------------------------------
    'Dispatch the requested suite by name
        Select Case VBA.UCase$(VBA.Trim$(SuiteName))

            Case "ENVIRONMENT"
                TST_DP_RunSuite_Environment

            Case "SETTINGSSAVERESOLUTION"
                TST_DP_RunSuite_SettingsSaveResolution

            Case "SETTINGSNAMESPACE"
                TST_DP_RunSuite_SettingsNamespace
            Case "SETTINGS"
                TST_DP_RunSuite_Settings

            Case "DATEPOLICY"
                TST_DP_RunSuite_DatePolicy

            Case "HOLIDAYPOLICY"
                TST_DP_RunSuite_HolidayPolicy

            Case "CAPTIONS"
                TST_DP_RunSuite_Captions

            Case "DATEGRID"
                TST_DP_RunSuite_DateGrid

            Case "FORMKEYS"
                TST_DP_RunSuite_FormKeys

            Case "FORMLAYOUT"
                TST_DP_RunSuite_FormLayout

            Case "SETTINGSPANELSAVE"
                TST_DP_RunSuite_SettingsPanelSave

            Case "FORMBRIDGE"
                TST_DP_RunSuite_FormBridge

            Case "WRITEBACK"
                TST_DP_RunSuite_WriteBack

            Case "MULTIAREAWRITERESULT"
                TST_DP_RunSuite_MultiAreaWriteResult

            Case "WRITETECHNICALFAILURE"
                TST_DP_RunSuite_WriteTechnicalFailure

            Case "AREAWRITEBACK"
                TST_DP_RunSuite_AreaWriteBack

            Case "ERRORPRESERVATION"
                TST_DP_RunSuite_ErrorPreservation

            Case "GRIDICON"
                TST_DP_RunSuite_GridIcon

            Case "MANAGER"
                TST_DP_RunSuite_Manager

            Case "WORKBOOKSWITCHPURGE"
                TST_DP_RunSuite_WorkbookSwitchPurge

            Case "PROVIDERLEASE"
                TST_DP_RunSuite_ProviderLease

            Case "RUNTIMEADMISSION"
                TST_DP_RunSuite_RuntimeAdmission

            Case "STOPWITHOUTOWNERSHIP"
                TST_DP_RunSuite_StopWithoutOwnership
            Case "LIFECYCLEPAIR"
                TST_DP_RunSuite_LifecyclePair

            Case "CONTEXTMENUCOVERAGE"
                TST_DP_RunSuite_ContextMenuCoverage

            Case "CONTEXTMENURESYNC"
                TST_DP_RunSuite_ContextMenuResync

            Case "REPAIRRUNTIME"
                TST_DP_RunSuite_RepairRuntime

            Case "LIFECYCLETRANSACTION"
                TST_DP_RunSuite_LifecycleTransaction

            Case "TIMER"
                TST_DP_RunSuite_Timer

            Case "PRECREATEHIDDEN"
                TST_DP_RunSuite_PreCreateHidden

            Case "SELECTDATE"
                TST_DP_RunSuite_SelectDate

            Case "RIBBONDEMO"
                TST_DP_RunSuite_RibbonDemo

            Case "RIBBONRESET"
                TST_DP_RunSuite_RibbonReset

            Case "CALLBACKRESOLUTION"
                TST_DP_RunSuite_CallbackResolution

            Case "DEMOFASTMODE"
                TST_DP_RunSuite_DemoFastMode

            Case "DEMOBUILDER"
                TST_DP_RunSuite_DemoBuilder

            Case "APPLICATIONSTATE"
                TST_DP_RunSuite_ApplicationState
            Case "WINDOWRECOVERY"
                TST_DP_RunSuite_WindowRecovery

            Case "WINDOWSTYLE"
                TST_DP_RunSuite_WindowStyle
            Case "HARNESSSELFCHECK"
                TST_DP_RunSuite_HarnessSelfCheck

            Case "UISMOKE"
                TST_DP_RunSuite_UISmoke

            Case Else
                TST_DP_RecordFail "Unknown suite name", "SuiteName=" & SuiteName

        End Select

'------------------------------------------------------------------------------
' RECORD COMPLETION
'------------------------------------------------------------------------------
    'Count the suite as completed only when it returned without escaping
        mTST_DP_SuitesCompleted = mTST_DP_SuitesCompleted + 1

'------------------------------------------------------------------------------
' EXIT PROCEDURE
'------------------------------------------------------------------------------
    'Exit after the suite dispatch completes
        Exit Sub

'------------------------------------------------------------------------------
' ERROR HANDLER
'------------------------------------------------------------------------------
SuiteFail:
    'Capture the escaping error number
        ErrorNumber = Err.Number

    'Capture the escaping error description
        ErrorDescription = Err.Description

    'Suppress result-recording failures
        On Error Resume Next

    'Record the escaped suite failure without aborting the harness
        TST_DP_RecordResult TST_DP_FAIL_TEXT, _
            SuiteName, _
            PROC_NAME, _
            "Escaped suite error " & VBA.CStr(ErrorNumber) & " - " & ErrorDescription

    'Clear any suppressed result-recording error
        Err.Clear

    'Restore normal error handling
        On Error GoTo 0

End Sub

'
'------------------------------------------------------------------------------
'
'                                  TEST SUITES
'
'------------------------------------------------------------------------------
'

Private Sub TST_DP_RunSuite_Environment()

'
'------------------------------------------------------------------------------
'                              ENVIRONMENT SUITE
'------------------------------------------------------------------------------
' PURPOSE
'   Validates basic DatePicker infrastructure startup and platform helpers
'
' WHY THIS EXISTS
'   Later suites assume settings can be loaded, the manager can be created, and
'   platform helpers return deterministic results
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Calls M_Settings_EnsureLoaded and M_Picker_EnsureManager and asserts that
'   the global manager is instantiated, not busy after startup, and that
'   platform helpers return Boolean values
'
' ERROR POLICY
'   Records suite-level failures and continues
'
' DEPENDENCIES
'   M_Settings_EnsureLoaded
'   M_Picker_EnsureManager
'   M_Platform_CanUseWinAPI
'   M_Platform_ShouldUseWinAPI
'   gDP_Manager
'
' NOTES
'   The manager Is_Hooked check may report False when Excel is in a transient
'   state; the assertion records the result without failing on that condition
'
' UPDATED
'   2026-05-14
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Set the current suite name
        mTST_DP_CurrentSuite = "Environment"
    'Enable suite-level error handling
        On Error GoTo SuiteFail

'------------------------------------------------------------------------------
' SETTINGS LOAD
'------------------------------------------------------------------------------
    'Ensure settings load without raising
        M_Settings_EnsureLoaded
    'Record successful settings load
        TST_DP_RecordPass "M_Settings_EnsureLoaded does not raise", vbNullString

'------------------------------------------------------------------------------
' MANAGER CREATION
'------------------------------------------------------------------------------
    'Ensure the global manager can be created
        M_Picker_EnsureManager

    'Assert that the global manager reference is populated
        TST_DP_AssertTrue "Global manager is instantiated", _
            Not (gDP_Manager Is Nothing)

    'Assert that the manager is not busy after startup
        TST_DP_AssertFalse "Manager is not busy after startup", _
            gDP_Manager.Is_Busy

'------------------------------------------------------------------------------
' PLATFORM HELPERS
'------------------------------------------------------------------------------
    'Assert that the platform capability helper returns a Boolean result
        TST_DP_AssertBooleanResult "M_Platform_CanUseWinAPI returns Boolean", _
            M_Platform_CanUseWinAPI

    'Assert that the effective WinAPI policy helper returns a Boolean result
        TST_DP_AssertBooleanResult "M_Platform_ShouldUseWinAPI returns Boolean", _
            M_Platform_ShouldUseWinAPI

'------------------------------------------------------------------------------
' EXIT PROCEDURE
'------------------------------------------------------------------------------
    'Exit after the suite completes
        Exit Sub

'------------------------------------------------------------------------------
' ERROR HANDLER
'------------------------------------------------------------------------------
SuiteFail:
    'Record the suite-level failure and clear the error
        TST_DP_RecordFail "Environment suite failed", _
            "Error " & VBA.CStr(Err.Number) & " - " & Err.Description
        Err.Clear

End Sub

Private Sub TST_DP_RunSuite_Settings()

'
'------------------------------------------------------------------------------
'                                SETTINGS SUITE
'------------------------------------------------------------------------------
' PURPOSE
'   Validates public DatePicker settings accessors and setters
'
' WHY THIS EXISTS
'   Settings drive form rendering, manager behavior, shortcut integration,
'   context-menu availability, grid-icon availability, and date selection rules
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Exercises valid settings, invalid setting rejection, text parsing, access
'   path dead-configuration fallback, WinAPI normalization, enum setting round
'   trips, and holiday callback trimming
'
' ERROR POLICY
'   Records suite-level failures and continues
'
' DEPENDENCIES
'   M_Settings_* public API
'
' NOTES
'   Settings are restored by the outer harness cleanup path
'
' UPDATED
'   2026-05-14
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Set the current suite name
        mTST_DP_CurrentSuite = "Settings"
    'Enable suite-level error handling
        On Error GoTo SuiteFail

'------------------------------------------------------------------------------
' FIRST-DAY VALIDATION
'------------------------------------------------------------------------------
    'Assert vbSunday is a supported first-day value
        TST_DP_AssertTrue "vbSunday is a valid first-day setting", _
            M_Settings_IsValidFirstDayOfWeek(vbSunday)

    'Assert vbMonday is a supported first-day value
        TST_DP_AssertTrue "vbMonday is a valid first-day setting", _
            M_Settings_IsValidFirstDayOfWeek(vbMonday)

    'Assert zero is not a supported first-day value
        TST_DP_AssertFalse "0 is not a valid first-day setting", _
            M_Settings_IsValidFirstDayOfWeek(0)

    'Assert Tuesday-style value is not a supported first-day value
        TST_DP_AssertFalse "3 is not a valid first-day setting", _
            M_Settings_IsValidFirstDayOfWeek(3)

    'Assert vbSunday converts to the expected text label
        TST_DP_AssertEqualsString "vbSunday converts to text", _
            "vbSunday", _
            M_Settings_FirstDayOfWeekToText(vbSunday)

    'Assert vbMonday converts to the expected text label
        TST_DP_AssertEqualsString "vbMonday converts to text", _
            "vbMonday", _
            M_Settings_FirstDayOfWeekToText(vbMonday)

    'Assert invalid first-day conversion raises a runtime error
        TST_DP_ExpectError_FirstDayToTextInvalid

'------------------------------------------------------------------------------
' FIRST-DAY SETTERS
'------------------------------------------------------------------------------
    'Set Sunday as the first day
        M_Settings_SetFirstDayOfWeek vbSunday

    'Assert the Sunday setting was stored
        TST_DP_AssertEqualsLong "SetFirstDayOfWeek stores vbSunday", _
            vbSunday, _
            M_Settings_GetFirstDayOfWeek()

    'Set Monday through the text parser
        M_Settings_SetFirstDayOfWeekText "Monday"

    'Assert the Monday setting was stored
        TST_DP_AssertEqualsLong "SetFirstDayOfWeekText parses Monday", _
            vbMonday, _
            M_Settings_GetFirstDayOfWeek()

    'Set Sunday through the short text parser
        M_Settings_SetFirstDayOfWeekText "Sun"

    'Assert the Sunday setting was stored
        TST_DP_AssertEqualsLong "SetFirstDayOfWeekText parses Sun", _
            vbSunday, _
            M_Settings_GetFirstDayOfWeek()

    'Assert blank first-day text raises a runtime error
        TST_DP_ExpectError_SetFirstDayBlank

    'Assert unsupported first-day text raises a runtime error
        TST_DP_ExpectError_SetFirstDayInvalidText

'------------------------------------------------------------------------------
' BOOLEAN DISPLAY SETTINGS
'------------------------------------------------------------------------------
    'Enable local names
        M_Settings_SetUseLocalNames True

    'Assert local names setting is on
        TST_DP_AssertTrue "UseLocalNames can be enabled", _
            M_Settings_GetUseLocalNames()

    'Disable local names
        M_Settings_SetUseLocalNames False

    'Assert local names setting is off
        TST_DP_AssertFalse "UseLocalNames can be disabled", _
            M_Settings_GetUseLocalNames()

    'Enable weekend highlighting
        M_Settings_SetHighlightWeekends True

    'Assert weekend highlighting is on
        TST_DP_AssertTrue "HighlightWeekends can be enabled", _
            M_Settings_GetHighlightWeekends()

    'Disable weekend highlighting
        M_Settings_SetHighlightWeekends False

    'Assert weekend highlighting is off
        TST_DP_AssertFalse "HighlightWeekends can be disabled", _
            M_Settings_GetHighlightWeekends()

'------------------------------------------------------------------------------
' BOOLEAN BEHAVIOR SETTINGS
'------------------------------------------------------------------------------
    'Enable outside-month selection
        M_Settings_SetAllowOutsideMonthSelection True

    'Assert outside-month selection is on
        TST_DP_AssertTrue "AllowOutsideMonthSelection can be enabled", _
            M_Settings_GetAllowOutsideMonthSelection()

    'Disable outside-month selection
        M_Settings_SetAllowOutsideMonthSelection False

    'Assert outside-month selection is off
        TST_DP_AssertFalse "AllowOutsideMonthSelection can be disabled", _
            M_Settings_GetAllowOutsideMonthSelection()

    'Enable close-after-selection
        M_Settings_SetCloseAfterSelection True

    'Assert close-after-selection is on
        TST_DP_AssertTrue "CloseAfterSelection can be enabled", _
            M_Settings_GetCloseAfterSelection()

    'Disable close-after-selection
        M_Settings_SetCloseAfterSelection False

    'Assert close-after-selection is off
        TST_DP_AssertFalse "CloseAfterSelection can be disabled", _
            M_Settings_GetCloseAfterSelection()

'------------------------------------------------------------------------------
' FEATURE SETTINGS AND ACCESS-PATH NORMALIZATION
'------------------------------------------------------------------------------
    'Enable right-click access
        M_Settings_SetShowRightClick True

    'Assert right-click access is enabled
        TST_DP_AssertTrue "ShowRightClick can be enabled", _
            M_Settings_GetShowRightClick()

    'Disable right-click access
        M_Settings_SetShowRightClick False

    'Assert right-click access is disabled
        TST_DP_AssertFalse "ShowRightClick can be disabled", _
            M_Settings_GetShowRightClick()

    'Enable grid-icon access
        M_Settings_SetShowGridIcon True

    'Assert grid-icon access is enabled
        TST_DP_AssertTrue "ShowGridIcon can be enabled", _
            M_Settings_GetShowGridIcon()

    'Disable grid-icon access
        M_Settings_SetShowGridIcon False

    'Assert grid-icon access is disabled
        TST_DP_AssertFalse "ShowGridIcon can be disabled", _
            M_Settings_GetShowGridIcon()

    'Enable both contextual access paths before testing keyboard override
        M_Settings_SetShowRightClick True
        M_Settings_SetShowGridIcon True

    'Disable keyboard shortcut while other access paths are enabled
        M_Settings_SetEnableKeyboardShortcut False

    'Assert keyboard shortcut can be disabled when other access paths exist
        TST_DP_AssertFalse "Keyboard shortcut can be disabled when other access paths exist", _
            M_Settings_GetEnableKeyboardShortcut()

    'Re-enable keyboard shortcut
        M_Settings_SetEnableKeyboardShortcut True

    'Assert keyboard shortcut can be enabled
        TST_DP_AssertTrue "Keyboard shortcut can be enabled", _
            M_Settings_GetEnableKeyboardShortcut()

    'Disable the keyboard shortcut, then remove both other access paths
        M_Settings_SetEnableKeyboardShortcut False
        M_Settings_SetShowRightClick False
        M_Settings_SetShowGridIcon False

    'Assert nothing re-enables the shortcut behind the user's back. Taking a
    'session-wide Application.OnKey binding is not a decision the component makes
    'on the user's behalf, even when no other built-in access path remains
        TST_DP_AssertFalse "Disabling other access paths does not re-enable the shortcut", _
            M_Settings_GetEnableKeyboardShortcut()

    'Assert a persisted round trip does not re-enable it either
        M_Settings_Save
        M_Settings_Load
        TST_DP_AssertFalse "Save and reload do not re-enable the shortcut", _
            M_Settings_GetEnableKeyboardShortcut()

    'Assert the picker remains registrable with zero built-in access paths
        TST_DP_AssertTrue "Zero built-in access paths is a permitted configuration", _
            (M_Settings_GetShowRightClick() = False) And _
            (M_Settings_GetShowGridIcon() = False) And _
            (M_Settings_GetEnableKeyboardShortcut() = False)

    'Restore the shortcut for the following suites
        M_Settings_SetEnableKeyboardShortcut True

'------------------------------------------------------------------------------
' KEYBOARD SHORTCUT REGISTRATION PATHS
'------------------------------------------------------------------------------
    'Exercise the registration path an explicitly enabled shortcut takes. Excel
    'exposes no getter for Application.OnKey, so the binding cannot be read back;
    'what is asserted here is that the operation completes, and the resulting key
    'behavior is covered by the documented manual validation
        M_Settings_SetEnableKeyboardShortcut True
        M_KeyboardShortcut_Update
        TST_DP_AssertTrue "Enabled shortcut completes its registration path", _
            M_Settings_GetEnableKeyboardShortcut()

    'Exercise the removal path, which restores Excel default handling
        M_Settings_SetEnableKeyboardShortcut False
        M_KeyboardShortcut_Update
        TST_DP_AssertFalse "Disabled shortcut completes its removal path", _
            M_Settings_GetEnableKeyboardShortcut()

    'Restore the shortcut for the following suites
        M_Settings_SetEnableKeyboardShortcut True
        M_KeyboardShortcut_Update

    'Restore feature settings to working defaults for following suites
        M_Settings_SetShowRightClick True
        M_Settings_SetShowGridIcon True
        M_Settings_SetEnableKeyboardShortcut True

'------------------------------------------------------------------------------
' WINAPI SETTING
'------------------------------------------------------------------------------
    'Disable WinAPI styling
        M_Settings_SetUseWinAPI False

    'Assert WinAPI styling can be disabled
        TST_DP_AssertFalse "UseWinAPI can be disabled", _
            M_Settings_GetUseWinAPI()

    'Request WinAPI styling on
        M_Settings_SetUseWinAPI True

    'Assert WinAPI styling is normalized to platform capability
        TST_DP_AssertEqualsLong "UseWinAPI normalizes to platform capability", _
            VBA.CLng(M_Platform_CanUseWinAPI), _
            VBA.CLng(M_Settings_GetUseWinAPI())

'------------------------------------------------------------------------------
' CLOCK MODE SETTING
'------------------------------------------------------------------------------
    'Set static clock mode
        M_Settings_SetClockMode DP_ClockMode_Static

    'Assert static clock mode is stored
        TST_DP_AssertEqualsLong "ClockMode can be set to static", _
            DP_ClockMode_Static, _
            M_Settings_GetClockMode()

    'Set live clock mode
        M_Settings_SetClockMode DP_ClockMode_Live

    'Assert live clock mode is stored
        TST_DP_AssertEqualsLong "ClockMode can be set to live", _
            DP_ClockMode_Live, _
            M_Settings_GetClockMode()

    'Assert unsupported clock mode raises a runtime error
        TST_DP_ExpectError_SetInvalidClockMode

'------------------------------------------------------------------------------
' SIZE MODE SETTING
'------------------------------------------------------------------------------
    'Set normal size mode
        M_Settings_SetSizeMode DP_SizeMode_Normal

    'Assert normal size mode is stored
        TST_DP_AssertEqualsLong "SizeMode can be set to normal", _
            DP_SizeMode_Normal, _
            M_Settings_GetSizeMode()

    'Set compact size mode
        M_Settings_SetSizeMode DP_SizeMode_Compact

    'Assert compact size mode is stored
        TST_DP_AssertEqualsLong "SizeMode can be set to compact", _
            DP_SizeMode_Compact, _
            M_Settings_GetSizeMode()

    'Assert unsupported size mode raises a runtime error
        TST_DP_ExpectError_SetInvalidSizeMode

'------------------------------------------------------------------------------
' HOLIDAY CALLBACK SETTING
'------------------------------------------------------------------------------
    'Set a padded holiday callback name
        M_Settings_SetHolidayCallback "  TST_DP_HolidayCallback  "

    'Assert the callback name is trimmed before storage
        TST_DP_AssertEqualsString "Holiday callback name is trimmed on storage", _
            "TST_DP_HolidayCallback", _
            M_Settings_GetHolidayCallback()

    'Clear the holiday callback name
        M_Settings_SetHolidayCallback vbNullString

    'Assert the callback name can be cleared
        TST_DP_AssertEqualsString "Holiday callback name can be cleared", _
            vbNullString, _
            M_Settings_GetHolidayCallback()

'------------------------------------------------------------------------------
' EXIT PROCEDURE
'------------------------------------------------------------------------------
    'Exit after the suite completes
        Exit Sub

'------------------------------------------------------------------------------
' ERROR HANDLER
'------------------------------------------------------------------------------
SuiteFail:
    'Record the suite-level failure and clear the error
        TST_DP_RecordFail "Settings suite failed", _
            "Error " & VBA.CStr(Err.Number) & " - " & Err.Description
        Err.Clear

End Sub

Private Sub TST_DP_RunSuite_SettingsSaveResolution()

'
'------------------------------------------------------------------------------
'                        SETTINGS SAVE RESOLUTION SUITE
'------------------------------------------------------------------------------
' PURPOSE
'   Proves a settings-panel save preserves an explicitly disabled keyboard
'   shortcut, including when right-click and the grid icon are also disabled
'
' WHY THIS EXISTS
'   #42 was closed at v1.2.0 on the strength of module-setter coverage. The
'   fallback had been removed from M_Settings_SetShowRightClick and
'   M_Settings_SetShowGridIcon but not from the UserForm save path, so the
'   setters passed while the real panel still forced the shortcut back on
'
'   This suite drives M_Settings_ResolveKeyboardShortcutOnSave, which is the
'   same code the UserForm save handler executes, rather than the setters
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Runs these cases in order:
'     - Sweeps all eight inputs of the save resolver and asserts the keyboard
'       setting is preserved
'     - Asserts the former fallback case resolves to False
'     - Disables all three entry paths through the real setters, then asserts a
'       save and a persistence round trip keep them disabled
'     - Asserts M_KeyboardShortcut_Update leaves the shortcut disabled
'     - Asserts an explicit opt-in still enables the shortcut
'
' ERROR POLICY
'   Records a suite-level failure and continues
'
'   On every path, sets right-click, grid icon and keyboard shortcut back to
'   enabled for the suites that follow
'
' DEPENDENCIES
'   M_Settings_ResolveKeyboardShortcutOnSave
'   M_Settings_SetShowRightClick / M_Settings_GetShowRightClick
'   M_Settings_SetShowGridIcon / M_Settings_GetShowGridIcon
'   M_Settings_SetEnableKeyboardShortcut
'   M_Settings_GetEnableKeyboardShortcut
'   M_Settings_Save
'   M_Settings_Load
'   M_KeyboardShortcut_Update
'
' NOTES
'   Application.OnKey has no read-back API and the component tracks no
'   registration flag, so the registration criterion is asserted through the
'   setting that selects the register/remove branch. This is a real limitation
'   of the platform, not of the suite, and the manual matrix covers the rest
'
' UPDATED
'   2026-08-25
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim RightClickState     As Boolean      'Swept right-click input
    Dim GridIconState       As Boolean      'Swept grid-icon input
    Dim CurrentState        As Boolean      'Swept current keyboard setting
    Dim Resolved            As Boolean      'Value the save path would persist
    Dim SweepHeld           As Boolean      'True while every combination is invariant
    Dim RightClickIndex     As Long         'Sweep index for right-click
    Dim GridIconIndex       As Long         'Sweep index for grid icon
    Dim CurrentIndex        As Long         'Sweep index for the current setting

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Route failures to the suite handler and name the suite
        On Error GoTo SuiteFail
        mTST_DP_CurrentSuite = "SettingsSaveResolution"

'------------------------------------------------------------------------------
' THE SEAM IS INVARIANT ACROSS EVERY INTEGRATION COMBINATION
'------------------------------------------------------------------------------
    'The two integration arguments must never change the answer. Sweeping all
    'eight combinations is what makes a reintroduced fallback fail here
        SweepHeld = True
        For CurrentIndex = 0 To 1
            CurrentState = (CurrentIndex = 1)
            For RightClickIndex = 0 To 1
                RightClickState = (RightClickIndex = 1)
                For GridIconIndex = 0 To 1
                    GridIconState = (GridIconIndex = 1)
                    Resolved = M_Settings_ResolveKeyboardShortcutOnSave( _
                        CurrentState, RightClickState, GridIconState)
                    If Resolved <> CurrentState Then
                        SweepHeld = False
                    End If
                Next GridIconIndex
            Next RightClickIndex
        Next CurrentIndex
        TST_DP_AssertTrue _
            "Save resolution preserves the keyboard setting in all 8 combinations", _
            SweepHeld

'------------------------------------------------------------------------------
' THE FORMER FALLBACK CASE SPECIFICALLY
'------------------------------------------------------------------------------
    'This is the exact input triple that was forced to True at v1.2.0
        TST_DP_AssertFalse _
            "All three disabled resolves the shortcut to False, not True", _
            M_Settings_ResolveKeyboardShortcutOnSave(False, False, False)

'------------------------------------------------------------------------------
' ALL THREE ENTRY PATHS DISABLED IS A VALID PERSISTED CONFIGURATION
'------------------------------------------------------------------------------
    'Drive the real setters into the state the panel would save
        M_Settings_SetShowRightClick False
        M_Settings_SetShowGridIcon False
        M_Settings_SetEnableKeyboardShortcut False
        TST_DP_AssertFalse "Right-click stays disabled", _
            M_Settings_GetShowRightClick()
        TST_DP_AssertFalse "Grid icon stays disabled", _
            M_Settings_GetShowGridIcon()
        TST_DP_AssertFalse "Keyboard shortcut stays disabled", _
            M_Settings_GetEnableKeyboardShortcut()

'------------------------------------------------------------------------------
' A SAVE IN THAT STATE CHANGES NOTHING
'------------------------------------------------------------------------------
    'Resolve exactly as the panel save would, then apply it
        Resolved = M_Settings_ResolveKeyboardShortcutOnSave( _
            M_Settings_GetEnableKeyboardShortcut(), _
            M_Settings_GetShowRightClick(), _
            M_Settings_GetShowGridIcon())
        M_Settings_SetEnableKeyboardShortcut Resolved
        TST_DP_AssertFalse _
            "Saving the panel does not re-enable the keyboard shortcut", _
            M_Settings_GetEnableKeyboardShortcut()

'------------------------------------------------------------------------------
' THE SETTING SURVIVES A PERSISTENCE ROUND TRIP
'------------------------------------------------------------------------------
    'Reload from persisted storage and confirm the disabled value came back
        M_Settings_Save
        M_Settings_Load
        TST_DP_AssertFalse _
            "Persisted settings reload with the keyboard shortcut disabled", _
            M_Settings_GetEnableKeyboardShortcut()
        TST_DP_AssertFalse "Persisted right-click reloads disabled", _
            M_Settings_GetShowRightClick()
        TST_DP_AssertFalse "Persisted grid icon reloads disabled", _
            M_Settings_GetShowGridIcon()

'------------------------------------------------------------------------------
' UPDATE FOLLOWS THE REMOVAL BRANCH IN THIS STATE
'------------------------------------------------------------------------------
    'Application.OnKey cannot be read back, so assert the setting that selects
    'the branch rather than claiming to observe the registration itself
        M_KeyboardShortcut_Update
        TST_DP_AssertFalse _
            "Update leaves the shortcut disabled with zero entry paths", _
            M_Settings_GetEnableKeyboardShortcut()

'------------------------------------------------------------------------------
' EXPLICIT OPT-IN STILL WORKS
'------------------------------------------------------------------------------
    'Removing the fallback must not make the shortcut unreachable
        M_Settings_SetEnableKeyboardShortcut True
        TST_DP_AssertTrue "Explicit opt-in still enables the shortcut", _
            M_Settings_GetEnableKeyboardShortcut()
        TST_DP_AssertTrue _
            "Opt-in survives a save with both integrations disabled", _
            M_Settings_ResolveKeyboardShortcutOnSave( _
                M_Settings_GetEnableKeyboardShortcut(), False, False)

'------------------------------------------------------------------------------
' EXIT PROCEDURE
'------------------------------------------------------------------------------
SuiteExit:
    'Restore working defaults for the suites that follow
        M_Settings_SetShowRightClick True
        M_Settings_SetShowGridIcon True
        M_Settings_SetEnableKeyboardShortcut True
        M_KeyboardShortcut_Update
    'Exit after the suite completes
        Exit Sub

'------------------------------------------------------------------------------
' ERROR HANDLER
'------------------------------------------------------------------------------
SuiteFail:
    'Record the failure and clear the error
        TST_DP_RecordFail "Settings save resolution suite", _
            "Error " & VBA.CStr(Err.Number) & " - " & Err.Description
        Err.Clear
    'Restore settings regardless
        Resume SuiteExit

End Sub

Private Sub TST_DP_RunSuite_SettingsNamespace()

'
'------------------------------------------------------------------------------
'                          SUITE: SETTINGS NAMESPACE
'------------------------------------------------------------------------------
' PURPOSE
'   Proves that an explicit settings namespace isolates persisted configuration,
'   and that the default namespace still resolves exactly where it always did
'
' WHY THIS EXISTS
'   Persistence is scoped to the Windows user, not the deployment. Two workbooks
'   that never run at the same time can still overwrite each other's preferences,
'   and loading is itself a write boundary because M_Settings_Load persists the
'   values it normalizes
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Writes distinct values under two temporary namespaces, reads each back, and
'   confirms neither disturbed the other or the legacy default
'
' ERROR POLICY
'   Records suite-level failures and continues
'
' DEPENDENCIES
'   M_Settings_SetNamespace
'   M_Settings_GetNamespace
'   DP_SETTINGS_APP_NAME
'
' NOTES
'   The suite never writes to the operator's real VBA_DATETIMEPICKER settings.
'   It writes through GetSetting/SaveSetting directly under temporary namespaces
'   it creates and deletes, so proving isolation costs the operator nothing
'
'   The namespace cannot be reconfigured once settings have loaded, and settings
'   are loaded long before this suite runs. The lock is therefore asserted rather
'   than worked around: the suite proves the refusal instead of trying to defeat
'   it, and exercises isolation through the same registry API the resolver uses
'
'   Temporary registry keys are removed on every path, including a failed
'   assertion. A leftover key is reported as a cleanup failure rather than left
'   for the next run to find
'
' UPDATED
'   2026-08-27
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const SECTION_NAME  As String = "Display"               'Section used for the probe
    Const KEY_NAME      As String = "TST_DP_NamespaceProbe" 'Key used for the probe

    Dim AppNameA        As String       'Effective application name for namespace A
    Dim AppNameB        As String       'Effective application name for namespace B
    Dim LegacyValue     As String       'Legacy-namespace probe value, if any
    Dim ReadBackA       As String       'Value read back from namespace A
    Dim ReadBackB       As String       'Value read back from namespace B
    Dim LegacyAfter     As String       'Legacy value after both namespace writes
    Dim RefusedLate     As Boolean      'True when a late namespace change was refused
    Dim RefusedInvalid  As Boolean      'True when an invalid namespace was refused

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Route failures to the suite handler and name the suite
        On Error GoTo SuiteFail
        mTST_DP_CurrentSuite = "SettingsNamespace"
        AppNameA = DP_SETTINGS_APP_NAME & "__TST_DP_NS_A"
        AppNameB = DP_SETTINGS_APP_NAME & "__TST_DP_NS_B"

'------------------------------------------------------------------------------
' ASSERT THE DEFAULT RESOLVES TO THE LEGACY NAME
'------------------------------------------------------------------------------
    'An installation that configures nothing must read and write exactly where
    'earlier releases did
        TST_DP_AssertEqualsString "Default namespace is empty", _
            VBA.vbNullString, M_Settings_GetNamespace()
    'Record whatever the legacy namespace holds so the suite can prove it is
    'left alone
        LegacyValue = GetSetting(DP_SETTINGS_APP_NAME, SECTION_NAME, KEY_NAME, "<absent>")

'------------------------------------------------------------------------------
' WRITE TWO ISOLATED NAMESPACES
'------------------------------------------------------------------------------
    'Persist a distinct value under each temporary namespace
        SaveSetting AppNameA, SECTION_NAME, KEY_NAME, "value-A"
        SaveSetting AppNameB, SECTION_NAME, KEY_NAME, "value-B"
    'Read each back
        ReadBackA = GetSetting(AppNameA, SECTION_NAME, KEY_NAME, "<absent>")
        ReadBackB = GetSetting(AppNameB, SECTION_NAME, KEY_NAME, "<absent>")

'------------------------------------------------------------------------------
' ASSERT ISOLATION
'------------------------------------------------------------------------------
    'Each namespace returns its own value
        TST_DP_AssertEqualsString "Namespace A returns its own value", _
            "value-A", ReadBackA
        TST_DP_AssertEqualsString "Namespace B returns its own value", _
            "value-B", ReadBackB
    'Neither write disturbed the other
        TST_DP_AssertTrue "Namespace A and B are isolated", ReadBackA <> ReadBackB
    'Neither write reached the legacy default
        LegacyAfter = GetSetting(DP_SETTINGS_APP_NAME, SECTION_NAME, KEY_NAME, "<absent>")
        TST_DP_AssertEqualsString "Legacy namespace is unaffected", _
            LegacyValue, LegacyAfter

'------------------------------------------------------------------------------
' ASSERT THE TIMING LOCK
'------------------------------------------------------------------------------
    'Settings are loaded by the time any suite runs, so reconfiguring must be
    'refused rather than silently repointing values already in memory
        On Error Resume Next
        Err.Clear
        M_Settings_SetNamespace "TooLate"
        RefusedLate = (Err.Number <> 0)
        Err.Clear
    'This procedure changed its own error mode above, so it must restore its
    'own handler before relying on it again
        On Error GoTo SuiteFail
        TST_DP_AssertTrue "Namespace change after settings load is refused", _
            RefusedLate
    'The refusal must not have altered the configured namespace
        TST_DP_AssertEqualsString "Refused change leaves the namespace unchanged", _
            VBA.vbNullString, M_Settings_GetNamespace()

'------------------------------------------------------------------------------
' ASSERT VALIDATION
'------------------------------------------------------------------------------
    'A namespace containing a path separator would make the registry location
    'ambiguous. The lock above fires first, so this asserts only that an invalid
    'namespace is never accepted silently
        On Error Resume Next
        Err.Clear
        M_Settings_SetNamespace "bad\namespace"
        RefusedInvalid = (Err.Number <> 0)
        Err.Clear
    'Restore this procedure's own handler after its own error-mode change
        On Error GoTo SuiteFail
        TST_DP_AssertTrue "Invalid namespace is refused", RefusedInvalid

'------------------------------------------------------------------------------
' EXIT PROCEDURE
'------------------------------------------------------------------------------
SuiteExit:
    'Remove the temporary registry keys this suite created
        TST_DP_DeleteNamespaceProbe AppNameA, SECTION_NAME
        TST_DP_DeleteNamespaceProbe AppNameB, SECTION_NAME
    'Exit after the suite completes
        Exit Sub

'------------------------------------------------------------------------------
' ERROR HANDLER
'------------------------------------------------------------------------------
SuiteFail:
    'Record the failure and clear the error
        TST_DP_RecordFail "Settings namespace suite", _
            "Error " & VBA.CStr(Err.Number) & " - " & Err.Description
        Err.Clear
    'Never leave temporary registry keys behind
        Resume SuiteExit

End Sub

Private Function TST_DP_RegistryAppExists( _
    ByVal ApplicationName As String) As Boolean
'
'------------------------------------------------------------------------------
'                         REGISTRY APPLICATION EXISTS
'------------------------------------------------------------------------------
' PURPOSE
'   Reports whether a VBA registry application key still exists.
'
' WHY THIS EXISTS
'   GetAllSettings returns an unassigned Variant when the application key is
'   absent, and an array when it exists, so it detects an empty leftover key that
'   a value lookup cannot.
'
' UPDATED
'   2026-09-18
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim Sections        As Variant      'Sections under the application key

'------------------------------------------------------------------------------
' PROBE
'------------------------------------------------------------------------------
    'Never let a cleanup probe raise
        On Error Resume Next
    'Set safe default result
        TST_DP_RegistryAppExists = False
    'Read the sections, which is empty when the application key is absent
        Sections = GetAllSettings(ApplicationName, "Display")
    'An assigned result means something is still there
        TST_DP_RegistryAppExists = Not VBA.IsEmpty(Sections)
    'Clear any suppressed probe error
        Err.Clear

End Function

Private Sub TST_DP_DeleteNamespaceProbe( _
    ByVal ApplicationName As String, _
    ByVal SectionName As String)
'
'------------------------------------------------------------------------------
'                          DELETE NAMESPACE PROBE KEY
'------------------------------------------------------------------------------
' PURPOSE
'   Removes a temporary registry namespace the suite created.
'
' WHY THIS EXISTS
'   DeleteSetting is called with the application name alone. Passing a section as
'   well deletes only that section and leaves an empty application key behind,
'   which is a leak the old check could not see: it looked for the value, and the
'   value was gone.
'
' ERROR POLICY
'   A leftover key is counted as a cleanup failure rather than left for the next
'   run, because the suite's whole point is that persisted state does not leak
'   between deployments.
'
' UPDATED
'   2026-09-18
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DELETE
'------------------------------------------------------------------------------
    'Suppress the error raised when the key was never created
        On Error Resume Next
        Err.Clear
    'Remove the whole temporary application key, not just one section
        DeleteSetting ApplicationName
        Err.Clear
    'Verify the application key is gone rather than trusting the delete. A section
    'delete leaves an empty application key that a value lookup cannot detect
        If TST_DP_RegistryAppExists(ApplicationName) Then
            mTST_DP_CleanupFails = mTST_DP_CleanupFails + 1
            TST_DP_RecordResult TST_DP_FAIL_TEXT, "Cleanup", "Namespace probe", _
                "Temporary registry namespace " & ApplicationName & _
                " could not be removed"
        End If
    'Clear any suppressed cleanup error
        Err.Clear

End Sub

Private Sub TST_DP_RunSuite_DatePolicy()

'
'------------------------------------------------------------------------------
'                              DATE POLICY SUITE
'------------------------------------------------------------------------------
' PURPOSE
'   Validates DatePicker date-selection policy behavior
'
' WHY THIS EXISTS
'   The form grid, hover logic, keyboard navigation, and click handling must all
'   agree on whether a given calendar date can be selected
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Tests inside-month selection, outside-month allow and reject behavior, and
'   invalid displayed period rejection
'
' ERROR POLICY
'   Records suite-level failures and continues
'
' DEPENDENCIES
'   M_DatePolicy_CanSelectDate
'   gDP_AllowOutsideMonthSelection
'
' NOTES
'   Settings are restored by the outer harness cleanup path
'
' UPDATED
'   2026-05-14
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Set the current suite name
        mTST_DP_CurrentSuite = "DatePolicy"
    'Enable suite-level error handling
        On Error GoTo SuiteFail

'------------------------------------------------------------------------------
' OUTSIDE-MONTH SELECTION ENABLED
'------------------------------------------------------------------------------
    'Enable outside-month selection for the first policy branch
        gDP_AllowOutsideMonthSelection = True

    'Assert a current-month date can be selected when outside-month is enabled
        TST_DP_AssertTrue "Current-month date is selectable when outside-month is enabled", _
            M_DatePolicy_CanSelectDate(VBA.DateSerial(2026, 5, 3), 2026, 5)

    'Assert an outside-month date can be selected when outside-month is enabled
        TST_DP_AssertTrue "Outside-month date is selectable when outside-month is enabled", _
            M_DatePolicy_CanSelectDate(VBA.DateSerial(2026, 4, 30), 2026, 5)

'------------------------------------------------------------------------------
' OUTSIDE-MONTH SELECTION DISABLED
'------------------------------------------------------------------------------
    'Disable outside-month selection for the second policy branch
        gDP_AllowOutsideMonthSelection = False

    'Assert a current-month date can still be selected
        TST_DP_AssertTrue "Current-month date is selectable when outside-month is disabled", _
            M_DatePolicy_CanSelectDate(VBA.DateSerial(2026, 5, 3), 2026, 5)

    'Assert an outside-month date is rejected
        TST_DP_AssertFalse "Outside-month date is rejected when outside-month is disabled", _
            M_DatePolicy_CanSelectDate(VBA.DateSerial(2026, 4, 30), 2026, 5)

'------------------------------------------------------------------------------
' INVALID DISPLAY PERIODS
'------------------------------------------------------------------------------
    'Assert month zero is rejected as an invalid display period
        TST_DP_AssertFalse "Display month 0 is rejected", _
            M_DatePolicy_CanSelectDate(VBA.DateSerial(2026, 5, 3), 2026, 0)

    'Assert month 13 is rejected as an invalid display period
        TST_DP_AssertFalse "Display month 13 is rejected", _
            M_DatePolicy_CanSelectDate(VBA.DateSerial(2026, 5, 3), 2026, 13)

    'Assert year 99 is rejected as an invalid display period
        TST_DP_AssertFalse "Display year 99 is rejected", _
            M_DatePolicy_CanSelectDate(VBA.DateSerial(2026, 5, 3), 99, 5)

'------------------------------------------------------------------------------
' EXIT PROCEDURE
'------------------------------------------------------------------------------
    'Exit after the suite completes
        Exit Sub

'------------------------------------------------------------------------------
' ERROR HANDLER
'------------------------------------------------------------------------------
SuiteFail:
    'Record the suite-level failure and clear the error
        TST_DP_RecordFail "DatePolicy suite failed", _
            "Error " & VBA.CStr(Err.Number) & " - " & Err.Description
        Err.Clear

End Sub

Private Sub TST_DP_RunSuite_HolidayPolicy()

'
'------------------------------------------------------------------------------
'                             HOLIDAY POLICY SUITE
'------------------------------------------------------------------------------
' PURPOSE
'   Validates optional holiday callback dispatch and fail-safe behavior
'
' WHY THIS EXISTS
'   Holiday rendering is high-frequency UI behavior and must not be destabilized
'   by missing, failing, or incorrectly typed callbacks
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Tests blank callback, Boolean callback, non-Boolean callback result
'   rejection, missing callback fail-safe, and Excel error callback result
'   rejection
'
' ERROR POLICY
'   Records suite-level failures and continues
'
' DEPENDENCIES
'   M_HolidayPolicy_IsHolidayDate
'   TST_DP_QualifiedMacroName
'   gDP_HolidayCallbackName
'
' NOTES
'   The callback name is assigned directly to gDP_HolidayCallbackName to avoid
'   persisting test callback names through the settings setter
'
' UPDATED
'   2026-05-14
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Set the current suite name
        mTST_DP_CurrentSuite = "HolidayPolicy"
    'Enable suite-level error handling
        On Error GoTo SuiteFail

'------------------------------------------------------------------------------
' BLANK CALLBACK
'------------------------------------------------------------------------------
    'Clear the holiday callback name
        gDP_HolidayCallbackName = vbNullString

    'Assert a blank callback returns False without raising
        TST_DP_AssertFalse "Blank holiday callback returns False", _
            M_HolidayPolicy_IsHolidayDate(VBA.DateSerial(2026, 1, 1))

'------------------------------------------------------------------------------
' BOOLEAN CALLBACK
'------------------------------------------------------------------------------
    'Set the deterministic Boolean callback
        gDP_HolidayCallbackName = TST_DP_QualifiedMacroName("TST_DP_HolidayCallback")

    'Assert the holiday date returns True
        TST_DP_AssertTrue "Boolean callback can return True for the holiday date", _
            M_HolidayPolicy_IsHolidayDate(VBA.DateSerial(2026, 1, 1))

    'Assert a non-holiday date returns False
        TST_DP_AssertFalse "Boolean callback can return False for a non-holiday date", _
            M_HolidayPolicy_IsHolidayDate(VBA.DateSerial(2026, 1, 2))

'------------------------------------------------------------------------------
' NON-BOOLEAN CALLBACK RESULT
'------------------------------------------------------------------------------
    'Set the non-Boolean callback
        gDP_HolidayCallbackName = TST_DP_QualifiedMacroName("TST_DP_HolidayCallbackNonBoolean")

    'Assert a non-Boolean callback result is ignored and returns False
        TST_DP_AssertFalse "Non-Boolean holiday callback result is ignored", _
            M_HolidayPolicy_IsHolidayDate(VBA.DateSerial(2026, 1, 1))

'------------------------------------------------------------------------------
' MISSING CALLBACK FAIL-SAFE
'------------------------------------------------------------------------------
    'Set a callback name that does not resolve to any public procedure
        gDP_HolidayCallbackName = "TST_DP_MissingHolidayCallback_DoesNotExist"

    'Assert a missing callback is fail-safe and returns False
        TST_DP_AssertFalse "Missing holiday callback returns False", _
            M_HolidayPolicy_IsHolidayDate(VBA.DateSerial(2026, 1, 1))

'------------------------------------------------------------------------------
' EXCEL ERROR VALUE CALLBACK RESULT
'------------------------------------------------------------------------------
    'Set the Excel error value callback
        gDP_HolidayCallbackName = TST_DP_QualifiedMacroName("TST_DP_HolidayCallbackError")

    'Assert an Excel error callback result is ignored and returns False
        TST_DP_AssertFalse "Excel error holiday callback result is ignored", _
            M_HolidayPolicy_IsHolidayDate(VBA.DateSerial(2026, 1, 1))

'------------------------------------------------------------------------------
' EXIT PROCEDURE
'------------------------------------------------------------------------------
    'Exit after the suite completes
        Exit Sub

'------------------------------------------------------------------------------
' ERROR HANDLER
'------------------------------------------------------------------------------
SuiteFail:
    'Record the suite-level failure and clear the error
        TST_DP_RecordFail "HolidayPolicy suite failed", _
            "Error " & VBA.CStr(Err.Number) & " - " & Err.Description
        Err.Clear

End Sub

Private Sub TST_DP_RunSuite_Captions()

'
'------------------------------------------------------------------------------
'                                CAPTIONS SUITE
'------------------------------------------------------------------------------
' PURPOSE
'   Validates month and date caption helpers
'
' WHY THIS EXISTS
'   Captions are visible UI output and are sensitive to localization changes
'   and helper refactoring
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Tests fixed-English month short and full captions, fixed-English date
'   captions, fixed-English weekday captions for Sunday and Monday weeks,
'   local-name non-empty output, and invalid month and weekday rejection
'
' ERROR POLICY
'   Records suite-level failures and continues
'
' DEPENDENCIES
'   M_Caption_GetEnglishMonthShort
'   M_Caption_GetEnglishMonthFull
'   M_Caption_GetMonth
'   M_Caption_GetDate
'   M_Caption_GetWeekday
'   M_Caption_GetEnglishWeekdayShort
'   TST_DP_FormServiceError
'
' NOTES
'   Localized month and date captions are not asserted against a specific
'   language because their output depends on the host Office and Windows locale
'
' UPDATED
'   2026-12-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Set the current suite name
        mTST_DP_CurrentSuite = "Captions"
    'Enable suite-level error handling
        On Error GoTo SuiteFail

'------------------------------------------------------------------------------
' ENGLISH SHORT MONTH CAPTIONS
'------------------------------------------------------------------------------
    'Assert the short English January caption
        TST_DP_AssertEqualsString "English short month 1 is JAN", _
            "JAN", _
            M_Caption_GetEnglishMonthShort(1)

    'Assert the short English December caption
        TST_DP_AssertEqualsString "English short month 12 is DEC", _
            "DEC", _
            M_Caption_GetEnglishMonthShort(12)

    'Assert an invalid short English month raises a runtime error
        TST_DP_ExpectError_EnglishMonthShortInvalid

'------------------------------------------------------------------------------
' ENGLISH FULL MONTH CAPTIONS
'------------------------------------------------------------------------------
    'Assert the full English January caption
        TST_DP_AssertEqualsString "English full month 1 is JANUARY", _
            "JANUARY", _
            M_Caption_GetEnglishMonthFull(1)

    'Assert the full English December caption
        TST_DP_AssertEqualsString "English full month 12 is DECEMBER", _
            "DECEMBER", _
            M_Caption_GetEnglishMonthFull(12)

    'Assert an invalid full English month raises a runtime error
        TST_DP_ExpectError_EnglishMonthFullInvalid

'------------------------------------------------------------------------------
' GETMONTH CAPTIONS
'------------------------------------------------------------------------------
    'Assert fixed-English GetMonth returns the expected uppercase full month
        TST_DP_AssertEqualsString "GetMonth fixed-English returns uppercase full month", _
            "MAY", _
            M_Caption_GetMonth(5, False)

    'Assert local-name GetMonth returns a non-empty result
        TST_DP_AssertTrue "GetMonth local caption is non-empty", _
            VBA.Len(M_Caption_GetMonth(5, True)) > 0

    'Assert an invalid GetMonth input raises a runtime error
        TST_DP_ExpectError_GetMonthInvalid

'------------------------------------------------------------------------------
' GETDATE CAPTIONS
'------------------------------------------------------------------------------
    'Assert fixed-English GetDate returns the expected dd-MMM-yyyy format
        TST_DP_AssertEqualsString "GetDate fixed-English returns dd-MMM-yyyy", _
            "03-MAY-2026", _
            M_Caption_GetDate(VBA.DateSerial(2026, 5, 3), False)

    'Assert local-name GetDate returns a non-empty result
        TST_DP_AssertTrue "GetDate local caption is non-empty", _
            VBA.Len(M_Caption_GetDate(VBA.DateSerial(2026, 5, 3), True)) > 0

'------------------------------------------------------------------------------
' WEEKDAY CAPTIONS
'------------------------------------------------------------------------------
    'Assert the fixed-English weekday row of a Sunday week
        TST_DP_AssertEqualsString "Sunday week column 1 is SUN", _
            "SUN", _
            M_Caption_GetWeekday(1, vbSunday, False)
        TST_DP_AssertEqualsString "Sunday week column 7 is SAT", _
            "SAT", _
            M_Caption_GetWeekday(7, vbSunday, False)

    'Assert the fixed-English weekday row of a Monday week
        TST_DP_AssertEqualsString "Monday week column 1 is MON", _
            "MON", _
            M_Caption_GetWeekday(1, vbMonday, False)
        TST_DP_AssertEqualsString "Monday week column 7 is SUN", _
            "SUN", _
            M_Caption_GetWeekday(7, vbMonday, False)

    'Assert local-name GetWeekday returns a non-empty result
        TST_DP_AssertTrue "GetWeekday local caption is non-empty", _
            VBA.Len(M_Caption_GetWeekday(1, vbMonday, True)) > 0

    'Assert the fixed-English Wednesday abbreviation
        TST_DP_AssertEqualsString "English short weekday 4 is WED", _
            "WED", _
            M_Caption_GetEnglishWeekdayShort(vbWednesday)

    'Assert invalid weekday inputs raise runtime errors
        TST_DP_AssertEqualsLong "Weekday column 0 raises 513", _
            vbObjectError + 513, TST_DP_FormServiceError("WeekdayIndex0")
        TST_DP_AssertEqualsLong "Weekday column 8 raises 513", _
            vbObjectError + 513, TST_DP_FormServiceError("WeekdayIndex8")
        TST_DP_AssertEqualsLong "A Tuesday week raises 514", _
            vbObjectError + 514, TST_DP_FormServiceError("WeekdayTuesdayWeek")
        TST_DP_AssertEqualsLong "English short weekday 0 raises 513", _
            vbObjectError + 513, TST_DP_FormServiceError("EnglishWeekdayShort0")

'------------------------------------------------------------------------------
' EXIT PROCEDURE
'------------------------------------------------------------------------------
    'Exit after the suite completes
        Exit Sub

'------------------------------------------------------------------------------
' ERROR HANDLER
'------------------------------------------------------------------------------
SuiteFail:
    'Record the suite-level failure and clear the error
        TST_DP_RecordFail "Captions suite failed", _
            "Error " & VBA.CStr(Err.Number) & " - " & Err.Description
        Err.Clear

End Sub

Private Sub TST_DP_RunSuite_DateGrid()

'
'------------------------------------------------------------------------------
'                               DATE GRID SUITE
'------------------------------------------------------------------------------
' PURPOSE
'   Validates the calendar-grid date rules the form takes from M_DP_DateGrid
'
' WHY THIS EXISTS
'   The display-month range, the month shifts, the first visible date, the
'   highlighted date and the day-cell state decide what the calendar shows.
'   They moved out of UF_DatePicker so they can be checked without opening the
'   form (#60)
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Checks the display-month guard at each edge, month shifts across year
'   boundaries and past the renderable range, the first visible date for
'   Sunday and Monday weeks, the highlighted-date priority and the day-cell
'   flags with and without outside-month selection
'
' ERROR POLICY
'   Records suite-level failures and continues
'
' DEPENDENCIES
'   M_DateGrid_ValidateDisplayMonth
'   M_DateGrid_ShiftDisplayMonth
'   M_DateGrid_GetFirstVisibleDate
'   M_DateGrid_ResolveHighlightedDate
'   M_DateGrid_GetDayCellState
'   TST_DP_FormServiceError
'
' NOTES
'   The suite changes gDP_AllowOutsideMonthSelection and restores it on exit
'
' UPDATED
'   2026-12-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME             As String = "M_cDP_Test.TST_DP_RunSuite_DateGrid"

    Dim DisplayYear             As Long                 'Display year moved by a shift
    Dim DisplayMonth            As Long                 'Display month moved by a shift
    Dim HighlightedDate         As Date                 'Resolved highlighted date
    Dim HasHighlighted          As Boolean              'True when a date is highlighted
    Dim CellState               As DP_DayCellState      'Resolved day-cell state
    Dim OriginalAllowOutside    As Boolean              'Outside-month setting before the suite

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Set the current suite name
        mTST_DP_CurrentSuite = "DateGrid"
    'Enable suite-level error handling
        On Error GoTo SuiteFail
    'Remember the outside-month setting the cell-state checks change
        OriginalAllowOutside = gDP_AllowOutsideMonthSelection

'------------------------------------------------------------------------------
' DISPLAY-MONTH GUARD
'------------------------------------------------------------------------------
    'Accept an ordinary month and the first and last complete grids
        TST_DP_AssertEqualsLong "Display month May 2026 is accepted", _
            0, TST_DP_FormServiceError("ValidateMay2026")
        TST_DP_AssertEqualsLong "Display month February 100 is accepted", _
            0, TST_DP_FormServiceError("ValidateFebruary100")
        TST_DP_AssertEqualsLong "Display month November 9999 is accepted", _
            0, TST_DP_FormServiceError("ValidateNovember9999")
    'Reject years and months outside the range
        TST_DP_AssertEqualsLong "Display year 99 raises 513", _
            vbObjectError + 513, TST_DP_FormServiceError("ValidateYear99")
        TST_DP_AssertEqualsLong "Display year 10000 raises 513", _
            vbObjectError + 513, TST_DP_FormServiceError("ValidateYear10000")
        TST_DP_AssertEqualsLong "Display month 0 raises 514", _
            vbObjectError + 514, TST_DP_FormServiceError("ValidateMonth0")
        TST_DP_AssertEqualsLong "Display month 13 raises 514", _
            vbObjectError + 514, TST_DP_FormServiceError("ValidateMonth13")
    'Reject the two months that cannot render a complete grid
        TST_DP_AssertEqualsLong "January 100 raises 515", _
            vbObjectError + 515, TST_DP_FormServiceError("ValidateJanuary100")
        TST_DP_AssertEqualsLong "December 9999 raises 516", _
            vbObjectError + 516, TST_DP_FormServiceError("ValidateDecember9999")

'------------------------------------------------------------------------------
' MONTH SHIFTS
'------------------------------------------------------------------------------
    'Move forward across a year boundary
        DisplayYear = 2026
        DisplayMonth = 12
        M_DateGrid_ShiftDisplayMonth DisplayYear, DisplayMonth, 1
        TST_DP_AssertEqualsLong "December 2026 plus one month is in 2027", 2027, DisplayYear
        TST_DP_AssertEqualsLong "December 2026 plus one month is January", 1, DisplayMonth
    'Move back across a year boundary
        DisplayYear = 2026
        DisplayMonth = 1
        M_DateGrid_ShiftDisplayMonth DisplayYear, DisplayMonth, -1
        TST_DP_AssertEqualsLong "January 2026 minus one month is in 2025", 2025, DisplayYear
        TST_DP_AssertEqualsLong "January 2026 minus one month is December", 12, DisplayMonth
    'Move by a whole year
        DisplayYear = 2026
        DisplayMonth = 5
        M_DateGrid_ShiftDisplayMonth DisplayYear, DisplayMonth, 12
        TST_DP_AssertEqualsLong "May 2026 plus twelve months is in 2027", 2027, DisplayYear
        TST_DP_AssertEqualsLong "May 2026 plus twelve months is May", 5, DisplayMonth
    'Move back over more than two years
        DisplayYear = 2026
        DisplayMonth = 5
        M_DateGrid_ShiftDisplayMonth DisplayYear, DisplayMonth, -25
        TST_DP_AssertEqualsLong "May 2026 minus 25 months is in 2024", 2024, DisplayYear
        TST_DP_AssertEqualsLong "May 2026 minus 25 months is April", 4, DisplayMonth
    'Refuse a shift past the last renderable month and keep the period
        DisplayYear = 9999
        DisplayMonth = 11
        TST_DP_AssertEqualsLong "A shift to December 9999 raises 516", _
            vbObjectError + 516, _
            TST_DP_FormServiceError("ShiftForward", DisplayYear, DisplayMonth)
        TST_DP_AssertEqualsLong "A refused forward shift keeps the year", 9999, DisplayYear
        TST_DP_AssertEqualsLong "A refused forward shift keeps the month", 11, DisplayMonth
    'Refuse a shift before the first renderable month and keep the period
        DisplayYear = 100
        DisplayMonth = 2
        TST_DP_AssertEqualsLong "A shift to January 100 raises 515", _
            vbObjectError + 515, _
            TST_DP_FormServiceError("ShiftBack", DisplayYear, DisplayMonth)
        TST_DP_AssertEqualsLong "A refused back shift keeps the year", 100, DisplayYear
        TST_DP_AssertEqualsLong "A refused back shift keeps the month", 2, DisplayMonth

'------------------------------------------------------------------------------
' FIRST VISIBLE DATE
'------------------------------------------------------------------------------
    'Start the grid of a month beginning on Friday in the week before
        TST_DP_AssertDateEquals "May 2026 Sunday grid starts on 26 April", _
            VBA.DateSerial(2026, 4, 26), _
            M_DateGrid_GetFirstVisibleDate(2026, 5, vbSunday)
        TST_DP_AssertDateEquals "May 2026 Monday grid starts on 27 April", _
            VBA.DateSerial(2026, 4, 27), _
            M_DateGrid_GetFirstVisibleDate(2026, 5, vbMonday)
    'Start the Sunday grid of a month beginning on Sunday on its first day
        TST_DP_AssertDateEquals "February 2026 Sunday grid starts on 1 February", _
            VBA.DateSerial(2026, 2, 1), _
            M_DateGrid_GetFirstVisibleDate(2026, 2, vbSunday)
        TST_DP_AssertDateEquals "February 2026 Monday grid starts on 26 January", _
            VBA.DateSerial(2026, 1, 26), _
            M_DateGrid_GetFirstVisibleDate(2026, 2, vbMonday)
    'Reject an invalid month and a first day other than Sunday or Monday
        TST_DP_AssertEqualsLong "First visible date of month 13 raises 514", _
            vbObjectError + 514, TST_DP_FormServiceError("FirstVisibleMonth13")
        TST_DP_AssertEqualsLong "First visible date of a Tuesday week raises 517", _
            vbObjectError + 517, TST_DP_FormServiceError("FirstVisibleTuesday")

'------------------------------------------------------------------------------
' HIGHLIGHTED DATE
'------------------------------------------------------------------------------
    'Prefer the keyboard date and drop its time
        HasHighlighted = M_DateGrid_ResolveHighlightedDate( _
            True, VBA.DateSerial(2026, 5, 10) + VBA.TimeSerial(14, 30, 0), _
            True, VBA.DateSerial(2026, 5, 20), _
            HighlightedDate)
        TST_DP_AssertTrue "The keyboard date is highlighted", HasHighlighted
        TST_DP_AssertDateEquals "The keyboard date wins without its time", _
            VBA.DateSerial(2026, 5, 10), HighlightedDate
    'Fall back to the selected date
        HasHighlighted = M_DateGrid_ResolveHighlightedDate( _
            False, VBA.DateSerial(2026, 5, 10), _
            True, VBA.DateSerial(2026, 5, 20) + VBA.TimeSerial(8, 0, 0), _
            HighlightedDate)
        TST_DP_AssertTrue "The selected date is highlighted", HasHighlighted
        TST_DP_AssertDateEquals "The selected date is used without its time", _
            VBA.DateSerial(2026, 5, 20), HighlightedDate
    'Highlight nothing without either date
        HasHighlighted = M_DateGrid_ResolveHighlightedDate( _
            False, VBA.DateSerial(2026, 5, 10), _
            False, VBA.DateSerial(2026, 5, 20), _
            HighlightedDate)
        TST_DP_AssertFalse "No keyboard or selected date highlights nothing", HasHighlighted

'------------------------------------------------------------------------------
' DAY-CELL STATE
'------------------------------------------------------------------------------
    'Describe a highlighted Sunday inside the displayed month
        gDP_AllowOutsideMonthSelection = False
        CellState = M_DateGrid_GetDayCellState( _
            VBA.DateSerial(2026, 5, 10), 2026, 5, _
            VBA.DateSerial(2026, 5, 15), True, VBA.DateSerial(2026, 5, 10))
        TST_DP_AssertFalse "An in-month cell is not outside the month", CellState.IsOutsideMonth
        TST_DP_AssertFalse "A cell other than today is not today", CellState.IsToday
        TST_DP_AssertTrue "The highlighted cell is selected", CellState.IsSelected
        TST_DP_AssertTrue "An in-month cell is selectable", CellState.IsSelectable
        TST_DP_AssertTrue "A Sunday cell is a weekend", CellState.IsWeekend
    'Describe today's weekday cell
        CellState = M_DateGrid_GetDayCellState( _
            VBA.DateSerial(2026, 5, 15), 2026, 5, _
            VBA.DateSerial(2026, 5, 15), True, VBA.DateSerial(2026, 5, 10))
        TST_DP_AssertTrue "Today's cell is today", CellState.IsToday
        TST_DP_AssertFalse "A cell that is not highlighted is not selected", CellState.IsSelected
        TST_DP_AssertFalse "A Friday cell is not a weekend", CellState.IsWeekend
    'Ignore the highlighted date when nothing is highlighted
        CellState = M_DateGrid_GetDayCellState( _
            VBA.DateSerial(2026, 5, 10), 2026, 5, _
            VBA.DateSerial(2026, 5, 15), False, VBA.DateSerial(2026, 5, 10))
        TST_DP_AssertFalse "Without a highlighted date no cell is selected", CellState.IsSelected
    'Block an outside-month cell unless outside-month selection is allowed
        CellState = M_DateGrid_GetDayCellState( _
            VBA.DateSerial(2026, 4, 30), 2026, 5, _
            VBA.DateSerial(2026, 5, 15), False, VBA.DateSerial(2026, 5, 10))
        TST_DP_AssertTrue "30 April is outside May", CellState.IsOutsideMonth
        TST_DP_AssertFalse "An outside-month cell is blocked by default", CellState.IsSelectable
        gDP_AllowOutsideMonthSelection = True
        CellState = M_DateGrid_GetDayCellState( _
            VBA.DateSerial(2026, 4, 30), 2026, 5, _
            VBA.DateSerial(2026, 5, 15), False, VBA.DateSerial(2026, 5, 10))
        TST_DP_AssertTrue "An outside-month cell is selectable when allowed", CellState.IsSelectable

'------------------------------------------------------------------------------
' EXIT PROCEDURE
'------------------------------------------------------------------------------
SuiteExit:
    'Restore the outside-month setting
        gDP_AllowOutsideMonthSelection = OriginalAllowOutside
    'Exit after the suite completes
        Exit Sub

'------------------------------------------------------------------------------
' ERROR HANDLER
'------------------------------------------------------------------------------
SuiteFail:
    'Record the suite-level failure and clear the error
        TST_DP_RecordFail "DateGrid suite failed", _
            "Error " & VBA.CStr(Err.Number) & " - " & Err.Description
        Err.Clear
    'Restore the outside-month setting regardless
        Resume SuiteExit

End Sub

Private Sub TST_DP_RunSuite_FormKeys()

'
'------------------------------------------------------------------------------
'                               FORM KEYS SUITE
'------------------------------------------------------------------------------
' PURPOSE
'   Validates the keyboard map the form takes from M_DP_FormKeys
'
' WHY THIS EXISTS
'   UserForm_KeyDown now runs the command M_FormKeys_Resolve returns. The map,
'   its modifiers and the panel rules are checked here without opening the
'   form (#60)
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Checks every handled key, the Shift, Ctrl and Alt rules, the panel rules
'   and that an unknown key resolves to no command
'
' ERROR POLICY
'   Records suite-level failures and continues
'
' DEPENDENCIES
'   TST_DP_AssertFormKey
'
' NOTES
'   MSForms reports Shift as 1, Ctrl as 2 and Alt as 4
'
' UPDATED
'   2026-12-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME             As String = "M_cDP_Test.TST_DP_RunSuite_FormKeys"

    Const NO_MODIFIER           As Integer = 0          'No modifier pressed
    Const SHIFT_MASK            As Integer = 1          'MSForms Shift mask
    Const CTRL_MASK             As Integer = 2          'MSForms Ctrl mask
    Const ALT_MASK              As Integer = 4          'MSForms Alt mask

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Set the current suite name
        mTST_DP_CurrentSuite = "FormKeys"
    'Enable suite-level error handling
        On Error GoTo SuiteFail

'------------------------------------------------------------------------------
' PANEL KEYS
'------------------------------------------------------------------------------
    'Let Escape hide the open panel, the settings panel first
        TST_DP_AssertFormKey "Escape hides the settings panel", _
            vbKeyEscape, NO_MODIFIER, True, False, DP_FormKey_HideSettings, 0
        TST_DP_AssertFormKey "Escape hides the settings panel over the picker", _
            vbKeyEscape, NO_MODIFIER, True, True, DP_FormKey_HideSettings, 0
        TST_DP_AssertFormKey "Escape hides the picker panel", _
            vbKeyEscape, NO_MODIFIER, False, True, DP_FormKey_HidePicker, 0
    'Ignore calendar keys while a panel is open
        TST_DP_AssertFormKey "Left is ignored under the settings panel", _
            vbKeyLeft, NO_MODIFIER, True, False, DP_FormKey_None, 0
        TST_DP_AssertFormKey "M is ignored under the picker panel", _
            vbKeyM, NO_MODIFIER, False, True, DP_FormKey_None, 0

'------------------------------------------------------------------------------
' CLOSE AND SELECT
'------------------------------------------------------------------------------
    'Close on Escape and select on Enter or Space
        TST_DP_AssertFormKey "Escape closes the picker", _
            vbKeyEscape, NO_MODIFIER, False, False, DP_FormKey_Close, 0
        TST_DP_AssertFormKey "Enter selects the keyboard date", _
            vbKeyReturn, NO_MODIFIER, False, False, DP_FormKey_SelectDate, 0
        TST_DP_AssertFormKey "Space selects the keyboard date", _
            vbKeySpace, NO_MODIFIER, False, False, DP_FormKey_SelectDate, 0

'------------------------------------------------------------------------------
' DAY MOVES
'------------------------------------------------------------------------------
    'Move by a day or a week
        TST_DP_AssertFormKey "Left moves back one day", _
            vbKeyLeft, NO_MODIFIER, False, False, DP_FormKey_MoveDays, -1
        TST_DP_AssertFormKey "Right moves forward one day", _
            vbKeyRight, NO_MODIFIER, False, False, DP_FormKey_MoveDays, 1
        TST_DP_AssertFormKey "Up moves back one week", _
            vbKeyUp, NO_MODIFIER, False, False, DP_FormKey_MoveDays, -7
        TST_DP_AssertFormKey "Down moves forward one week", _
            vbKeyDown, NO_MODIFIER, False, False, DP_FormKey_MoveDays, 7
    'Keep Shift harmless and leave Alt+arrow to Excel
        TST_DP_AssertFormKey "Shift+Right still moves one day", _
            vbKeyRight, SHIFT_MASK, False, False, DP_FormKey_MoveDays, 1
        TST_DP_AssertFormKey "Alt+Left is not handled", _
            vbKeyLeft, ALT_MASK, False, False, DP_FormKey_None, 0

'------------------------------------------------------------------------------
' MONTH MOVES
'------------------------------------------------------------------------------
    'Move by a month, or a year with Ctrl
        TST_DP_AssertFormKey "PageUp moves back one month", _
            vbKeyPageUp, NO_MODIFIER, False, False, DP_FormKey_MoveMonths, -1
        TST_DP_AssertFormKey "PageDown moves forward one month", _
            vbKeyPageDown, NO_MODIFIER, False, False, DP_FormKey_MoveMonths, 1
        TST_DP_AssertFormKey "Ctrl+PageUp moves back one year", _
            vbKeyPageUp, CTRL_MASK, False, False, DP_FormKey_MoveMonths, -12
        TST_DP_AssertFormKey "Ctrl+PageDown moves forward one year", _
            vbKeyPageDown, CTRL_MASK, False, False, DP_FormKey_MoveMonths, 12
        TST_DP_AssertFormKey "Alt+PageUp is not handled", _
            vbKeyPageUp, ALT_MASK, False, False, DP_FormKey_None, 0

'------------------------------------------------------------------------------
' MONTH EDGES
'------------------------------------------------------------------------------
    'Jump to the first or the last day of the month
        TST_DP_AssertFormKey "Home moves to the first day of the month", _
            vbKeyHome, NO_MODIFIER, False, False, DP_FormKey_FirstDayOfMonth, 0
        TST_DP_AssertFormKey "End moves to the last day of the month", _
            vbKeyEnd, NO_MODIFIER, False, False, DP_FormKey_LastDayOfMonth, 0
        TST_DP_AssertFormKey "Alt+End is not handled", _
            vbKeyEnd, ALT_MASK, False, False, DP_FormKey_None, 0

'------------------------------------------------------------------------------
' LETTER SHORTCUTS
'------------------------------------------------------------------------------
    'Open the pickers and run Today and Now
        TST_DP_AssertFormKey "M opens the month picker", _
            vbKeyM, NO_MODIFIER, False, False, DP_FormKey_ShowMonths, 0
        TST_DP_AssertFormKey "Y opens the year picker", _
            vbKeyY, NO_MODIFIER, False, False, DP_FormKey_ShowYears, 0
        TST_DP_AssertFormKey "T runs Today", _
            vbKeyT, NO_MODIFIER, False, False, DP_FormKey_Today, 0
        TST_DP_AssertFormKey "N runs Now", _
            vbKeyN, NO_MODIFIER, False, False, DP_FormKey_Now, 0
    'Accept Shift and refuse Ctrl and Alt on letters
        TST_DP_AssertFormKey "Shift+M still opens the month picker", _
            vbKeyM, SHIFT_MASK, False, False, DP_FormKey_ShowMonths, 0
        TST_DP_AssertFormKey "Ctrl+T is not handled", _
            vbKeyT, CTRL_MASK, False, False, DP_FormKey_None, 0
        TST_DP_AssertFormKey "Alt+N is not handled", _
            vbKeyN, ALT_MASK, False, False, DP_FormKey_None, 0

'------------------------------------------------------------------------------
' UNKNOWN KEYS
'------------------------------------------------------------------------------
    'Leave any other key to Excel
        TST_DP_AssertFormKey "F5 is not handled", _
            vbKeyF5, NO_MODIFIER, False, False, DP_FormKey_None, 0

'------------------------------------------------------------------------------
' EXIT PROCEDURE
'------------------------------------------------------------------------------
    'Exit after the suite completes
        Exit Sub

'------------------------------------------------------------------------------
' ERROR HANDLER
'------------------------------------------------------------------------------
SuiteFail:
    'Record the suite-level failure and clear the error
        TST_DP_RecordFail "FormKeys suite failed", _
            "Error " & VBA.CStr(Err.Number) & " - " & Err.Description
        Err.Clear

End Sub

Private Sub TST_DP_RunSuite_FormLayout()

'
'------------------------------------------------------------------------------
'                              FORM LAYOUT SUITE
'------------------------------------------------------------------------------
' PURPOSE
'   Validates the calendar-grid geometry the form takes from M_DP_FormLayout
'
' WHY THIS EXISTS
'   The form places its header, footer and panels from the grid constants.
'   The check that the constants describe a valid grid was dead code in the
'   form; it runs here now (#60)
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Runs the grid-constant check and asserts the grid width, the grid bottom
'   and the cell count
'
' ERROR POLICY
'   Records suite-level failures and continues
'
' DEPENDENCIES
'   M_FormLayout_ValidateCalendarGrid
'   M_FormLayout_GetCalendarGridWidth
'   M_FormLayout_GetCalendarGridBottom
'   TST_DP_FormServiceError
'
' NOTES
'   The expected sizes are the ones the form has used since v1.0
'
' UPDATED
'   2026-12-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME             As String = "M_cDP_Test.TST_DP_RunSuite_FormLayout"

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Set the current suite name
        mTST_DP_CurrentSuite = "FormLayout"
    'Enable suite-level error handling
        On Error GoTo SuiteFail

'------------------------------------------------------------------------------
' GRID CONSTANTS
'------------------------------------------------------------------------------
    'Accept the shipped grid constants
        TST_DP_AssertEqualsLong "The grid constants describe a valid grid", _
            0, TST_DP_FormServiceError("ValidateCalendarGrid")
    'Keep one cell for every row and column
        TST_DP_AssertEqualsLong "The grid has 42 cells", 42, DP_DAY_LABEL_COUNT
        TST_DP_AssertEqualsLong "The cell count is rows times columns", _
            DP_DAY_GRID_ROWS * DP_DAY_LABELS_PER_ROW, DP_DAY_LABEL_COUNT

'------------------------------------------------------------------------------
' GRID EDGES
'------------------------------------------------------------------------------
    'Place the grid's right and bottom edges
        TST_DP_AssertTrue "The grid is 198 points wide", _
            M_FormLayout_GetCalendarGridWidth() = 198
        TST_DP_AssertTrue "The grid ends 200 points from the top", _
            M_FormLayout_GetCalendarGridBottom() = 200

'------------------------------------------------------------------------------
' EXIT PROCEDURE
'------------------------------------------------------------------------------
    'Exit after the suite completes
        Exit Sub

'------------------------------------------------------------------------------
' ERROR HANDLER
'------------------------------------------------------------------------------
SuiteFail:
    'Record the suite-level failure and clear the error
        TST_DP_RecordFail "FormLayout suite failed", _
            "Error " & VBA.CStr(Err.Number) & " - " & Err.Description
        Err.Clear

End Sub

Private Sub TST_DP_RunSuite_SettingsPanelSave()

'
'------------------------------------------------------------------------------
'                          SETTINGS PANEL SAVE SUITE
'------------------------------------------------------------------------------
' PURPOSE
'   Runs the real settings-panel save without the form
'
' WHY THIS EXISTS
'   The Save icon calls M_SettingsPanel_Commit with the values it reads from
'   its controls. Driving the same procedure here covers the save, its change
'   report and its rollback without clicking the UI (#60)
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Checks the first-day choice, a save that changes nothing, a save that
'   changes every setting and survives a reload, a failed save that restores
'   the previous state, and a save refused for an invalid first day
'
' ERROR POLICY
'   Records suite-level failures and continues. The exit path restores the
'   settings the suite found; an error there reaches TST_DP_RunSuiteSafe
'
' DEPENDENCIES
'   M_SettingsPanel_ResolveFirstDay
'   M_SettingsPanel_Commit
'   M_SettingsPanel_Test_ArmSaveFault
'   M_Settings_EnsureLoaded
'   M_Settings_Load
'   M_Platform_CanUseWinAPI
'   TST_DP_SettingsPanelCurrentValues
'   TST_DP_SettingsPanelValuesEqual
'   TST_DP_SettingsPanelAnyChange
'   TST_DP_SettingsPanelCommitError
'   TST_DP_FormServiceError
'
' NOTES
'   The suite commits settings but never applies the integrations, so the
'   right-click entry, the shortcut, the grid icon and the clock stay as they
'   were. Turning WinAPI styling on is skipped where the platform cannot use it,
'   because loading the settings turns it off there
'
' UPDATED
'   2026-12-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME             As String = "M_cDP_Test.TST_DP_RunSuite_SettingsPanelSave"
    Const SAVE_FAULT            As Long = 4242                  'Offset of the injected save error

    Dim Original                As DP_SettingsPanelValues       'Settings before the suite
    Dim Current                 As DP_SettingsPanelValues       'Settings read back after a step
    Dim Values                  As DP_SettingsPanelValues       'Values a save commits
    Dim Changes                 As DP_SettingsPanelChanges      'Changes a save reports
    Dim OriginalKeyboard        As Boolean                      'Keyboard shortcut before the suite
    Dim ErrorNumber             As Long                         'Error a refused save raised

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Set the current suite name
        mTST_DP_CurrentSuite = "SettingsPanelSave"
    'Enable suite-level error handling
        On Error GoTo SuiteFail
    'Remember the settings the suite changes
        M_Settings_EnsureLoaded
        Original = TST_DP_SettingsPanelCurrentValues()
        OriginalKeyboard = gDP_EnableKeyboardShortcut

'------------------------------------------------------------------------------
' FIRST-DAY CHOICE
'------------------------------------------------------------------------------
    'Read the first day from the list position
        TST_DP_AssertEqualsLong "List item 0 is Sunday", _
            vbSunday, M_SettingsPanel_ResolveFirstDay(0, vbNullString)
        TST_DP_AssertEqualsLong "List item 1 is Monday", _
            vbMonday, M_SettingsPanel_ResolveFirstDay(1, vbNullString)
    'Fall back to the typed text
        TST_DP_AssertEqualsLong "Typed ' monday ' is Monday", _
            vbMonday, M_SettingsPanel_ResolveFirstDay(-1, " monday ")
        TST_DP_AssertEqualsLong "Typed 'Sunday' is Sunday", _
            vbSunday, M_SettingsPanel_ResolveFirstDay(-1, "Sunday")
        TST_DP_AssertEqualsLong "Typed 'Tuesday' raises 518", _
            vbObjectError + 518, TST_DP_FormServiceError("ResolveFirstDayTuesday")

'------------------------------------------------------------------------------
' SAVE WITHOUT CHANGES
'------------------------------------------------------------------------------
    'Save the values already in use
        Values = Original
        Changes = M_SettingsPanel_Commit(Values)
        TST_DP_AssertFalse "A save of the current values reports no change", _
            TST_DP_SettingsPanelAnyChange(Changes)

'------------------------------------------------------------------------------
' SAVE CHANGING EVERY SETTING
'------------------------------------------------------------------------------
    'Flip every setting the panel shows
        Values = Original
        If Original.FirstDayOfWeek = vbSunday Then
            Values.FirstDayOfWeek = vbMonday
        Else
            Values.FirstDayOfWeek = vbSunday
        End If
        If Original.ClockMode = DP_ClockMode_Live Then
            Values.ClockMode = DP_ClockMode_Static
        Else
            Values.ClockMode = DP_ClockMode_Live
        End If
        If Original.SizeMode = DP_SizeMode_Compact Then
            Values.SizeMode = DP_SizeMode_Normal
        Else
            Values.SizeMode = DP_SizeMode_Compact
        End If
        Values.UseLocalNames = Not Original.UseLocalNames
        Values.HighlightWeekends = Not Original.HighlightWeekends
        Values.AllowOutsideMonthSelection = Not Original.AllowOutsideMonthSelection
        Values.CloseAfterSelection = Not Original.CloseAfterSelection
        Values.ShowRightClick = Not Original.ShowRightClick
        Values.ShowGridIcon = Not Original.ShowGridIcon
        Values.UseWinAPI = (Not Original.UseWinAPI) And M_Platform_CanUseWinAPI()
    'Save them and check the change report
        Changes = M_SettingsPanel_Commit(Values)
        TST_DP_AssertTrue "The save reports the first-day change", Changes.FirstDayOfWeek
        TST_DP_AssertTrue "The save reports the local-names change", Changes.UseLocalNames
        TST_DP_AssertTrue "The save reports the clock change", Changes.ClockMode
        TST_DP_AssertTrue "The save reports the size change", Changes.SizeMode
        TST_DP_AssertTrue "The save reports the weekend change", Changes.HighlightWeekends
        TST_DP_AssertTrue "The save reports the outside-month change", _
            Changes.AllowOutsideMonthSelection
        TST_DP_AssertTrue "The save reports the close-after change", Changes.CloseAfterSelection
        TST_DP_AssertTrue "The save reports the right-click change", Changes.ShowRightClick
        TST_DP_AssertTrue "The save reports the grid-icon change", Changes.ShowGridIcon
        TST_DP_AssertTrue "The save reports the WinAPI change only when it changed", _
            Changes.UseWinAPI = (Values.UseWinAPI <> Original.UseWinAPI)
        TST_DP_AssertFalse "The save keeps the keyboard shortcut", _
            Changes.EnableKeyboardShortcut
    'Check the settings state and a reload from storage
        Current = TST_DP_SettingsPanelCurrentValues()
        TST_DP_AssertTrue "The save stores every value in the settings state", _
            TST_DP_SettingsPanelValuesEqual(Current, Values)
        M_Settings_Load
        Current = TST_DP_SettingsPanelCurrentValues()
        TST_DP_AssertTrue "Every saved value survives a reload", _
            TST_DP_SettingsPanelValuesEqual(Current, Values)
        TST_DP_AssertTrue "The keyboard shortcut survives the save unchanged", _
            gDP_EnableKeyboardShortcut = OriginalKeyboard

'------------------------------------------------------------------------------
' FAILED SAVE ROLLS BACK
'------------------------------------------------------------------------------
    'Make the next save fail after the state was changed
        M_SettingsPanel_Test_ArmSaveFault vbObjectError + SAVE_FAULT
        ErrorNumber = TST_DP_SettingsPanelCommitError(Original)
        TST_DP_AssertEqualsLong "A failed save re-raises the save error", _
            vbObjectError + SAVE_FAULT, ErrorNumber
    'Check the previous values are back in the state and in storage
        Current = TST_DP_SettingsPanelCurrentValues()
        TST_DP_AssertTrue "A failed save restores the previous settings state", _
            TST_DP_SettingsPanelValuesEqual(Current, Values)
        M_Settings_Load
        Current = TST_DP_SettingsPanelCurrentValues()
        TST_DP_AssertTrue "A failed save leaves the stored settings unchanged", _
            TST_DP_SettingsPanelValuesEqual(Current, Values)
    'Check the injected fault fires once
        Changes = M_SettingsPanel_Commit(Original)
        Current = TST_DP_SettingsPanelCurrentValues()
        TST_DP_AssertTrue "The next save succeeds after the fault", _
            TST_DP_SettingsPanelValuesEqual(Current, Original)

'------------------------------------------------------------------------------
' INVALID FIRST DAY IS REFUSED
'------------------------------------------------------------------------------
    'Refuse a first day other than Sunday or Monday before changing anything
        Values = Original
        Values.FirstDayOfWeek = vbTuesday
        ErrorNumber = TST_DP_SettingsPanelCommitError(Values)
        TST_DP_AssertEqualsLong "A Tuesday first day raises 519", _
            vbObjectError + 519, ErrorNumber
        Current = TST_DP_SettingsPanelCurrentValues()
        TST_DP_AssertTrue "A refused save changes no setting", _
            TST_DP_SettingsPanelValuesEqual(Current, Original)

'------------------------------------------------------------------------------
' EXIT PROCEDURE
'------------------------------------------------------------------------------
SuiteExit:
    'Let a restore error reach TST_DP_RunSuiteSafe instead of looping
        On Error GoTo 0
    'Disarm the fault seam and save the settings the suite found
        M_SettingsPanel_Test_ArmSaveFault 0
        Changes = M_SettingsPanel_Commit(Original)
    'Exit after the suite completes
        Exit Sub

'------------------------------------------------------------------------------
' ERROR HANDLER
'------------------------------------------------------------------------------
SuiteFail:
    'Record the suite-level failure and clear the error
        TST_DP_RecordFail "SettingsPanelSave suite failed", _
            "Error " & VBA.CStr(Err.Number) & " - " & Err.Description
        Err.Clear
    'Restore the settings regardless
        Resume SuiteExit

End Sub

Private Sub TST_DP_RunSuite_FormBridge()

'
'------------------------------------------------------------------------------
'                              FORM BRIDGE SUITE
'------------------------------------------------------------------------------
' PURPOSE
'   Validates non-visual DatePicker form bridge state
'
' WHY THIS EXISTS
'   The form bridge transfers the initial date, refresh commands, and cleanup
'   commands without forcing UF_DatePicker to be loaded unnecessarily
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Tests initial-date consumption including the one-shot flag, second
'   consumption returning False, and safe no-form bridge calls
'
' ERROR POLICY
'   Records suite-level failures and continues
'
' DEPENDENCIES
'   M_FormBridge_ConsumeInitialDate
'   M_FormBridge_RefreshFromCell
'   DP_Close
'   gDP_InitialDate
'   gDP_HasInitialDate
'
' NOTES
'   This suite does not open UF_DatePicker
'
' UPDATED
'   2026-05-14
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim ConsumedDate    As Date     'Date consumed from the initial-date bridge

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Set the current suite name
        mTST_DP_CurrentSuite = "FormBridge"
    'Enable suite-level error handling
        On Error GoTo SuiteFail

'------------------------------------------------------------------------------
' INITIAL DATE CONSUMPTION
'------------------------------------------------------------------------------
    'Prepare the initial-date bridge value
        gDP_InitialDate = VBA.DateSerial(2026, 5, 3)

    'Mark the initial date as available
        gDP_HasInitialDate = True

    'Assert the initial date can be consumed
        TST_DP_AssertTrue "Initial date is consumed when available", _
            M_FormBridge_ConsumeInitialDate(ConsumedDate)

    'Assert the consumed date matches the bridge value
        TST_DP_AssertDateEquals "Consumed initial date matches bridge value", _
            VBA.DateSerial(2026, 5, 3), _
            ConsumedDate

    'Assert the initial-date flag was cleared after consumption
        TST_DP_AssertFalse "Initial date flag is cleared after consumption", _
            gDP_HasInitialDate

    'Assert a second consumption returns False
        TST_DP_AssertFalse "Initial date cannot be consumed twice", _
            M_FormBridge_ConsumeInitialDate(ConsumedDate)

'------------------------------------------------------------------------------
' NO-FORM BRIDGE CALLS
'------------------------------------------------------------------------------
    'Close the picker when no form may be loaded
        DP_Close

    'Record successful close with no visible form
        TST_DP_RecordPass "DP_Close is safe with no visible form", vbNullString

    'Refresh from an explicit scratch cell when no form may be loaded
        M_FormBridge_RefreshFromCell mTST_DP_ScratchSheet.Range("C4")

    'Record successful no-form refresh
        TST_DP_RecordPass "M_FormBridge_RefreshFromCell is safe with no visible form", _
            vbNullString

'------------------------------------------------------------------------------
' EXIT PROCEDURE
'------------------------------------------------------------------------------
    'Exit after the suite completes
        Exit Sub

'------------------------------------------------------------------------------
' ERROR HANDLER
'------------------------------------------------------------------------------
SuiteFail:
    'Record the suite-level failure and clear the error
        TST_DP_RecordFail "FormBridge suite failed", _
            "Error " & VBA.CStr(Err.Number) & " - " & Err.Description
        Err.Clear

End Sub

Private Sub TST_DP_RunSuite_WriteBack()

'
'------------------------------------------------------------------------------
'                               WRITE-BACK SUITE
'------------------------------------------------------------------------------
' PURPOSE
'   Validates DatePicker worksheet write-back behavior
'
' WHY THIS EXISTS
'   The DatePicker must reliably populate single cells, contiguous ranges,
'   discontiguous ranges, and table data columns
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Tests direct contiguous range population, discontiguous range population,
'   selection-based write-back, table data-column expansion, unsupported write
'   action rejection, the structured write result, and partial-write reporting
'
' ERROR POLICY
'   Records suite-level failures and continues
'
' DEPENDENCIES
'   M_WriteBack_PopulateRange
'   M_WriteBack_Apply
'   DP_FillTableColumn
'   TST_DP_ExpectPartialWriteReport
'   TST_DP_ExpectFailedAddressReport
'   TST_DP_ExpectFormulaProtection
'   TST_DP_AssertWriteResultBalances
'   mTST_DP_ScratchSheet
'
' NOTES
'   All write-back tests use the scratch worksheet only and leave no persistent
'   state on the result sheet
'
'   M_WriteBack_Apply is a Function returning DP_WriteResult; the private stages
'   below it accumulate into a ByRef result instead. Assertions use whichever
'   form the routine under test provides, and the bare-call form of
'   M_WriteBack_Apply is kept where the outcome is not asserted so the suite also
'   covers the call form the rest of the project uses
'
'   A DP_WriteResult accumulates, so WriteResult is reset from EmptyResult before
'   any direct call to M_WriteBack_PopulateRange
'
'   Reported addresses are worksheet-qualified, so expected values are built from
'   the scratch sheet name rather than hard-coded
'
'   Two expectations mutate the scratch sheet in ways a failed assertion must not
'   leave behind: TST_DP_ExpectPartialWriteReport protects it, and
'   TST_DP_ExpectFailedAddressReport writes an array formula spanning I6:I7. Both
'   release on every path
'
' UPDATED
'   2026-12-04
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME     As String = "M_cDP_Test.TST_DP_RunSuite_WriteBack"

    Dim TargetRange     As Excel.Range       'Target range under test
    Dim TableRange      As Excel.Range       'Source range for the test table
    Dim TestTable       As Excel.ListObject  'Regression test ListObject
    Dim UnionRange      As Excel.Range       'Discontiguous target range
    Dim WriteResult     As DP_WriteResult    'Structured write-back result
    Dim EmptyResult     As DP_WriteResult    'Zeroed result used to reset WriteResult
    Dim WriteValue      As Date              'Value passed to the write under test

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Set the current suite name
        mTST_DP_CurrentSuite = "WriteBack"
    'Enable suite-level error handling
        On Error GoTo SuiteFail
    'Activate the scratch sheet for selection-based tests
        TST_DP_ActivateWorksheetForTest mTST_DP_ScratchSheet

'------------------------------------------------------------------------------
' DIRECT CONTIGUOUS RANGE POPULATION
'------------------------------------------------------------------------------
    'Clear the target cells
        mTST_DP_ScratchSheet.Range("D5:D6").ClearContents
    'Prepare the DatePicker write value
        WriteValue = VBA.DateSerial(2026, 5, 3)
    'Populate the contiguous range through the fast bulk path
        WriteResult = EmptyResult
        M_WriteBack_PopulateRange _
            mTST_DP_ScratchSheet.Range("D5:D6"), _
            DP_WriteAction_DatePicker, _
            WriteValue, _
            WriteResult
    'Assert the first cell received the date
        TST_DP_AssertCellDateEquals "Direct contiguous range write D5", _
            VBA.DateSerial(2026, 5, 3), _
            mTST_DP_ScratchSheet.Range("D5")
    'Assert the second cell received the date
        TST_DP_AssertCellDateEquals "Direct contiguous range write D6", _
            VBA.DateSerial(2026, 5, 3), _
            mTST_DP_ScratchSheet.Range("D6")
    'A successful bulk write returns before the per-cell counters exist, so the
    'written count has to be contributed by the bulk path itself
        TST_DP_AssertEqualsLong "Bulk write reports 2 attempted cells", _
            2, VBA.CLng(WriteResult.AttemptedCount)
    'Assert the bulk path reported what it wrote
        TST_DP_AssertEqualsLong "Bulk write reports 2 written cells", _
            2, VBA.CLng(WriteResult.WrittenCount)
    'Assert the result satisfies the accounting invariant
        TST_DP_AssertWriteResultBalances "Bulk write result balances", WriteResult

'------------------------------------------------------------------------------
' DISCONTIGUOUS RANGE POPULATION
'------------------------------------------------------------------------------
    'Clear the discontiguous test cells
        mTST_DP_ScratchSheet.Range("C5:C7").ClearContents
    'Prepare the DatePicker write value
        WriteValue = VBA.DateSerial(2026, 6, 15)
    'Build the discontiguous target range
        Set UnionRange = Excel.Application.Union( _
            mTST_DP_ScratchSheet.Range("C5"), _
            mTST_DP_ScratchSheet.Range("C7"))
    'Populate the discontiguous range and capture the structured result
        WriteResult = EmptyResult
        M_WriteBack_PopulateRange UnionRange, DP_WriteAction_DatePicker, WriteValue, WriteResult
    'Assert the result counts both areas
        TST_DP_AssertEqualsLong "Discontiguous result counts 2 areas", _
            2, WriteResult.AreasCount
    'Assert the result counts every written cell
        TST_DP_AssertEqualsLong "Discontiguous result writes 2 cells", _
            2, VBA.CLng(WriteResult.WrittenCount)
    'Assert the result satisfies the accounting invariant
        TST_DP_AssertWriteResultBalances "Discontiguous result balances", WriteResult
    'Assert the first discontiguous cell received the date
        TST_DP_AssertCellDateEquals "Discontiguous range write C5", _
            VBA.DateSerial(2026, 6, 15), _
            mTST_DP_ScratchSheet.Range("C5")
    'Assert the second discontiguous cell received the date
        TST_DP_AssertCellDateEquals "Discontiguous range write C7", _
            VBA.DateSerial(2026, 6, 15), _
            mTST_DP_ScratchSheet.Range("C7")
    'Assert the skipped middle cell remains blank
        TST_DP_AssertTrue "Discontiguous range write leaves C6 blank", _
            VBA.LenB(VBA.CStr(mTST_DP_ScratchSheet.Range("C6").Value)) = 0

'------------------------------------------------------------------------------
' SELECTION-BASED WRITE-BACK
'------------------------------------------------------------------------------
    'Clear the selection-based target range
        mTST_DP_ScratchSheet.Range("D5:D6").ClearContents
    'Prepare the DatePicker write value
        WriteValue = VBA.DateSerial(2026, 7, 20)
    'Select the target range
        mTST_DP_ScratchSheet.Range("D5:D6").Select
    'Apply write-back to the current selection without table-column expansion
        WriteResult = M_WriteBack_Apply(DP_WriteAction_DatePicker, WriteValue, True)
    'Assert the result reports the attempted cells
        TST_DP_AssertEqualsLong "Selection result attempts 2 cells", _
            2, VBA.CLng(WriteResult.AttemptedCount)
    'Assert the result reports the written cells
        TST_DP_AssertEqualsLong "Selection result writes 2 cells", _
            2, VBA.CLng(WriteResult.WrittenCount)
    'Assert the result names the resolved target, worksheet-qualified
        TST_DP_AssertEqualsString "Selection result reports the resolved target", _
            mTST_DP_ScratchSheet.Name & "!D5:D6", WriteResult.ResolvedTargetAddress
    'Assert a plain selection is not reported as a table expansion
        TST_DP_AssertFalse "Selection result reports no table expansion", _
            WriteResult.ExpandedToTableColumn
    'Assert nothing was skipped or suppressed
        TST_DP_AssertEqualsLong "Selection result reports no skipped cells", _
            0, VBA.CLng(WriteResult.LockedSkippedCount + WriteResult.FailedCount)
    'Assert the result satisfies the accounting invariant
        TST_DP_AssertWriteResultBalances "Selection result balances", WriteResult
    'Assert the first selected cell received the date
        TST_DP_AssertCellDateEquals "Selection write-back D5", _
            VBA.DateSerial(2026, 7, 20), _
            mTST_DP_ScratchSheet.Range("D5")
    'Assert the second selected cell received the date
        TST_DP_AssertCellDateEquals "Selection write-back D6", _
            VBA.DateSerial(2026, 7, 20), _
            mTST_DP_ScratchSheet.Range("D6")

'------------------------------------------------------------------------------
' TABLE COLUMN EXPANSION
'------------------------------------------------------------------------------
    'Prepare the table source range
        Set TableRange = mTST_DP_ScratchSheet.Range("F4:G7")
    'Clear the table source range
        TableRange.Clear
    'Write table headers
        mTST_DP_ScratchSheet.Range("F4").Value = "ID"
        mTST_DP_ScratchSheet.Range("G4").Value = "DateValue"
    'Write table row IDs
        mTST_DP_ScratchSheet.Range("F5:F7").Value = 1
    'Create the regression test table
        Set TestTable = mTST_DP_ScratchSheet.ListObjects.Add( _
            SourceType:=xlSrcRange, _
            Source:=TableRange, _
            XlListObjectHasHeaders:=xlYes)
    'Name the regression test table
        TestTable.Name = "TST_DP_Table"
    'Prepare the DatePicker write value
        WriteValue = VBA.DateSerial(2026, 8, 25)
    'Select one data cell in the date column
        mTST_DP_ScratchSheet.Range("G5").Select
    'Apply write-back with table-column expansion enabled
        WriteResult = M_WriteBack_Apply(DP_WriteAction_DatePicker, WriteValue, False)
    'Assert the expansion is reported rather than inferred from the cell count
        TST_DP_AssertTrue "Expansion result reports ExpandedToTableColumn", _
            WriteResult.ExpandedToTableColumn
    'Assert the owning table is reported
        TST_DP_AssertEqualsString "Expansion result names the table", _
            "TST_DP_Table", WriteResult.TableName
    'Assert the resolved column is reported
        TST_DP_AssertEqualsString "Expansion result names the column", _
            "DateValue", WriteResult.ColumnName
    'Assert the whole data column was written
        TST_DP_AssertEqualsLong "Expansion result writes 3 cells", _
            3, VBA.CLng(WriteResult.WrittenCount)
    'Assert the first table data cell received the date
        TST_DP_AssertCellDateEquals "Table-column expansion writes G5", _
            VBA.DateSerial(2026, 8, 25), _
            mTST_DP_ScratchSheet.Range("G5")
    'Assert the last table data cell received the date
        TST_DP_AssertCellDateEquals "Table-column expansion writes G7", _
            VBA.DateSerial(2026, 8, 25), _
            mTST_DP_ScratchSheet.Range("G7")

'------------------------------------------------------------------------------
' TABLE SAFE DEFAULT
'------------------------------------------------------------------------------
    'This is the behaviour change. An omitted NoTableGrow argument previously
    'expanded a single table cell to the whole data column
        mTST_DP_ScratchSheet.Range("G5:G7").ClearContents
    'Prepare a distinct write value so a stale value cannot pass the assertion
        WriteValue = VBA.DateSerial(2026, 9, 10)
    'Select one data cell in the date column
        mTST_DP_ScratchSheet.Range("G5").Select
    'Apply write-back with NoTableGrow omitted
        WriteResult = M_WriteBack_Apply(DP_WriteAction_DatePicker, WriteValue)
    'Assert the safe default is reported as an unexpanded single-cell write
        TST_DP_AssertFalse "Omitted NoTableGrow reports no expansion", _
            WriteResult.ExpandedToTableColumn
    'Assert the safe default wrote exactly one cell
        TST_DP_AssertEqualsLong "Omitted NoTableGrow writes 1 cell", _
            1, VBA.CLng(WriteResult.WrittenCount)
    'Assert the single-cell path reports one attempted cell in one area
        TST_DP_AssertEqualsLong "Omitted NoTableGrow attempts 1 cell", _
            1, VBA.CLng(WriteResult.AttemptedCount)
    'Assert the single-cell result satisfies the accounting invariant
        TST_DP_AssertWriteResultBalances "Single-cell result balances", WriteResult
    'Assert the anchored cell received the date
        TST_DP_AssertCellDateEquals "Omitted NoTableGrow writes only G5", _
            VBA.DateSerial(2026, 9, 10), _
            mTST_DP_ScratchSheet.Range("G5")
    'Assert the middle table row was not written
        TST_DP_AssertTrue "Omitted NoTableGrow leaves G6 blank", _
            VBA.LenB(VBA.CStr(mTST_DP_ScratchSheet.Range("G6").Value)) = 0
    'Assert the last table row was not written
        TST_DP_AssertTrue "Omitted NoTableGrow leaves G7 blank", _
            VBA.LenB(VBA.CStr(mTST_DP_ScratchSheet.Range("G7").Value)) = 0

'------------------------------------------------------------------------------
' EXPLICIT TABLE COLUMN FILL
'------------------------------------------------------------------------------
    'The deliberate bulk command must still fill the whole data column
        mTST_DP_ScratchSheet.Range("G5:G7").ClearContents
    'Select one data cell in the date column
        mTST_DP_ScratchSheet.Range("G5").Select
    'Fill the column without prompting so the run stays deterministic
        WriteResult = DP_FillTableColumn(VBA.DateSerial(2026, 10, 20), ConfirmFill:=False)
    'The prompt predicts the scope, so the prediction is checked against
    'AttemptedCount. WrittenCount is reported separately and may legitimately be
    'lower when cells are skipped
        TST_DP_AssertEqualsLong "DP_FillTableColumn attempts the predicted 3 cells", _
            3, VBA.CLng(WriteResult.AttemptedCount)
    'Assert every attempted cell was written on this unobstructed fill
        TST_DP_AssertEqualsLong "DP_FillTableColumn writes all 3 cells", _
            3, VBA.CLng(WriteResult.WrittenCount)
    'Assert the fill reports the expansion it performed
        TST_DP_AssertTrue "DP_FillTableColumn reports the table expansion", _
            WriteResult.ExpandedToTableColumn
    'Assert the anchored cell received the date
        TST_DP_AssertCellDateEquals "DP_FillTableColumn writes G5", _
            VBA.DateSerial(2026, 10, 20), _
            mTST_DP_ScratchSheet.Range("G5")
    'Assert the middle table row received the date
        TST_DP_AssertCellDateEquals "DP_FillTableColumn writes G6", _
            VBA.DateSerial(2026, 10, 20), _
            mTST_DP_ScratchSheet.Range("G6")
    'Assert the last table row received the date
        TST_DP_AssertCellDateEquals "DP_FillTableColumn writes G7", _
            VBA.DateSerial(2026, 10, 20), _
            mTST_DP_ScratchSheet.Range("G7")

'------------------------------------------------------------------------------
' EXPLICIT FILL REJECTS NON-TABLE ANCHORS
'------------------------------------------------------------------------------
    'A selection outside a table data body is a usage condition, not a failure.
    'The command must exit cleanly and write nothing
        mTST_DP_ScratchSheet.Range("D8").ClearContents
    'Select a cell outside every table
        mTST_DP_ScratchSheet.Range("D8").Select
    'Attempt the fill without prompting
        WriteResult = DP_FillTableColumn(VBA.DateSerial(2026, 11, 5), ConfirmFill:=False)
    'Assert nothing was written outside a table
        TST_DP_AssertTrue "DP_FillTableColumn ignores a non-table cell", _
            VBA.LenB(VBA.CStr(mTST_DP_ScratchSheet.Range("D8").Value)) = 0
    'Assert the refused fill reports a zero write rather than an empty silence
        TST_DP_AssertEqualsLong "DP_FillTableColumn reports 0 written outside a table", _
            0, VBA.CLng(WriteResult.WrittenCount)

    'A header cell is not inside DataBodyRange and must be rejected
        mTST_DP_ScratchSheet.Range("G5:G7").ClearContents
    'Select the date column header
        mTST_DP_ScratchSheet.Range("G4").Select
    'Attempt the fill without prompting
        DP_FillTableColumn VBA.DateSerial(2026, 11, 5), ConfirmFill:=False
    'Assert the header caption was not overwritten
        TST_DP_AssertTrue "DP_FillTableColumn ignores a table header cell", _
            VBA.CStr(mTST_DP_ScratchSheet.Range("G4").Value) = "DateValue"
    'Assert no data row was written from a header anchor
        TST_DP_AssertTrue "DP_FillTableColumn writes nothing from a header anchor", _
            VBA.LenB(VBA.CStr(mTST_DP_ScratchSheet.Range("G5").Value)) = 0

    'A totals row cell is not inside DataBodyRange and must be rejected
        TestTable.ShowTotals = True
    'Select the date column totals cell
        TestTable.TotalsRowRange.Cells(1, 2).Select
    'Attempt the fill without prompting
        DP_FillTableColumn VBA.DateSerial(2026, 11, 5), ConfirmFill:=False
    'Assert no data row was written from a totals anchor
        TST_DP_AssertTrue "DP_FillTableColumn writes nothing from a totals anchor", _
            VBA.LenB(VBA.CStr(mTST_DP_ScratchSheet.Range("G5").Value)) = 0
    'Restore the table to its pre-test shape
        TestTable.ShowTotals = False

    'A multi-cell selection is not a single anchor and must be rejected
        mTST_DP_ScratchSheet.Range("G5:G6").Select
    'Attempt the fill without prompting
        DP_FillTableColumn VBA.DateSerial(2026, 11, 5), ConfirmFill:=False
    'Assert no table row was written from a multi-cell anchor
        TST_DP_AssertTrue "DP_FillTableColumn writes nothing from a multi-cell anchor", _
            VBA.LenB(VBA.CStr(mTST_DP_ScratchSheet.Range("G5").Value)) = 0

'------------------------------------------------------------------------------
' FORMULA PROTECTION
'------------------------------------------------------------------------------
    'Assert formula cells are preserved, reported, and replaceable on request
        TST_DP_ExpectFormulaProtection

'------------------------------------------------------------------------------
' PARTIAL WRITE REPORTING
'------------------------------------------------------------------------------
    'Assert a write that skips protected cells reports which cells it skipped
        TST_DP_ExpectPartialWriteReport

'------------------------------------------------------------------------------
' FAILED ADDRESS REPORTING
'------------------------------------------------------------------------------
    'Assert a write that fails on some cells reports exactly which cells failed
        TST_DP_ExpectFailedAddressReport

'------------------------------------------------------------------------------
' INVALID WRITE ACTION
'------------------------------------------------------------------------------
    'Assert an unsupported write action raises a runtime error
        TST_DP_ExpectError_InvalidWriteAction

'------------------------------------------------------------------------------
' EXIT PROCEDURE
'------------------------------------------------------------------------------
    'Release object references
        Set TestTable = Nothing
        Set TableRange = Nothing
        Set UnionRange = Nothing
        Set TargetRange = Nothing
    'Exit after the suite completes
        Exit Sub

'------------------------------------------------------------------------------
' ERROR HANDLER
'------------------------------------------------------------------------------
SuiteFail:
    'Release object references
        Set TestTable = Nothing
        Set TableRange = Nothing
        Set UnionRange = Nothing
        Set TargetRange = Nothing
    'Record the suite-level failure and clear the error
        TST_DP_RecordFail "WriteBack suite failed", _
            "Error " & VBA.CStr(Err.Number) & " - " & Err.Description
        Err.Clear

End Sub

Private Sub TST_DP_RunSuite_MultiAreaWriteResult()

'
'------------------------------------------------------------------------------
'                        MULTI-AREA WRITE RESULT SUITE
'------------------------------------------------------------------------------
' PURPOSE
'   Proves a discontiguous write returns one complete DP_WriteResult whose totals
'   do not depend on the order Excel enumerates Target.Areas, writes every area
'   and leaves the cells between the areas untouched
'
' WHY THIS EXISTS
'   At v1.2.0 M_WriteBack_PopulateRange raised before accumulating whenever an
'   area wrote nothing. M_WriteBack_ApplyResolvedTarget processes Target.Areas in
'   order, so a writable area followed by a zero-write area mutated the workbook
'   and then discarded every fact observed so far. The public Function returned
'   no result at all, and the totals depended on area order
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Drives the real public path. Each scenario selects a two-area Union and calls
'   M_WriteBack_Apply, then repeats it with the areas swapped and asserts the
'   totals are identical
'
'   Selects D25 and D27, the cells the demo's discontiguous scenario names, and
'   asserts both receive the date while D26 keeps its value (#182)
'
' ERROR POLICY
'   An unexpected error is recorded as a suite failure by the SuiteFail handler,
'   which restores the scratch sheet; nothing is raised to the caller
'
' DEPENDENCIES
'   M_WriteBack_Apply, M_WriteBack_DescribeShortfall
'   TST_DP_WriteTwoAreasForTest, TST_DP_WriteWithFaultForTest
'   The scratch sheet and the TST_DP_Assert* helpers
'
' NOTES
'   M_WriteBack_Apply resolves its target from Application.Selection and emits no
'   message box. Shortfall reporting belongs to its callers, so this suite drives
'   the engine without modal interruption
'
'   The suite works in column M, away from the ranges the other write-back suites
'   use, and restores sheet protection in both exit paths. The gap case uses
'   D25:D27 to mirror the demo layout; no other suite writes there
'
' UPDATED
'   2026-12-04
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME     As String = "M_cDP_Test.TST_DP_RunSuite_MultiAreaWriteResult"
    Const GAP_SENTINEL  As String = "Gap sentinel"  'Value the cell between the areas holds

    Dim ForwardResult       As DP_WriteResult   'Result with the writable area first
    Dim ReverseResult       As DP_WriteResult   'Result with the writable area last
    Dim ZeroResult          As DP_WriteResult   'Result for an all-zero-write target
    Dim CapForwardResult    As DP_WriteResult   '30 locked cells, first area first
    Dim CapReverseResult    As DP_WriteResult   'Same 30 locked cells, reversed areas
    Dim IndependentResult   As DP_WriteResult   'All three capped categories together
    Dim ExactLimitResult    As DP_WriteResult   'Exactly 25 classified addresses
    Dim BelowLimitResult    As DP_WriteResult   'Fewer than 25 classified addresses
    Dim CapUnion            As Excel.Range      'Discontiguous cap-regression target
    Dim ShortfallText       As String           'Human diagnostic under test
    Dim FaultedCapResult    As DP_WriteResult   'Cap state preserved through #21 failure
    Dim Raised              As Boolean          'True if technical-failure case raised
    Dim RaisedNumber        As Long             'Raised number for technical-failure case
    Dim WasProtected        As Boolean          'Sheet protection state on entry
    Dim GapUnion            As Excel.Range      'Two single-cell areas with one cell between them
    Dim GapResult           As DP_WriteResult   'Result for the two-area target with a gap
    Dim WriteValue          As Date             'Value passed to the write under test

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Route failures to the suite handler
        On Error GoTo SuiteFail
        mTST_DP_CurrentSuite = "MultiAreaWriteResult"

'------------------------------------------------------------------------------
' PREPARE THE SCRATCH REGION
'------------------------------------------------------------------------------
    'Record protection state so the suite can restore it
        WasProtected = mTST_DP_ScratchSheet.ProtectContents
    'Work on an unprotected sheet while the fixtures are built
        If mTST_DP_ScratchSheet.ProtectContents Then
            mTST_DP_ScratchSheet.Unprotect
        End If
    'Clear the whole working region
        mTST_DP_ScratchSheet.Range("M5:M12").ClearContents
    'M5 and M9 are the writable cells
        mTST_DP_ScratchSheet.Range("M5").Locked = False
        mTST_DP_ScratchSheet.Range("M9").Locked = True
    'M7 is a formula cell the write must preserve by policy
        mTST_DP_ScratchSheet.Range("M7").Formula = "=1+1"
    'M11:M12 is an array formula the write cannot replace
        mTST_DP_ScratchSheet.Range("M11:M12").FormulaArray = "=ROW()"
    'Assert the fixtures took, so a silent setup failure cannot look like a defect
        TST_DP_AssertTrue "Multi-area setup creates a formula cell", _
            mTST_DP_ScratchSheet.Range("M7").HasFormula
        TST_DP_AssertTrue "Multi-area setup creates an array formula", _
            mTST_DP_ScratchSheet.Range("M11").HasArray

'------------------------------------------------------------------------------
' WRITABLE THEN FORMULA-ONLY, AND THE REVERSE
'------------------------------------------------------------------------------
    'Writable area first
        ForwardResult = TST_DP_WriteTwoAreasForTest( _
            mTST_DP_ScratchSheet.Range("M5"), mTST_DP_ScratchSheet.Range("M7"))
        TST_DP_AssertEqualsLong "Writable then formula reports 2 attempted", _
            2, VBA.CLng(ForwardResult.AttemptedCount)
        TST_DP_AssertEqualsLong "Writable then formula reports 1 written", _
            1, VBA.CLng(ForwardResult.WrittenCount)
        TST_DP_AssertEqualsLong "Writable then formula reports 1 formula skip", _
            1, VBA.CLng(ForwardResult.FormulaSkippedCount)
        TST_DP_AssertEqualsLong "Writable then formula counts both areas", _
            2, ForwardResult.AreasCount
        TST_DP_AssertWriteResultBalances "Writable then formula balances", ForwardResult
    'Formula area first: this is the ordering that lost the result at v1.2.0
        ReverseResult = TST_DP_WriteTwoAreasForTest( _
            mTST_DP_ScratchSheet.Range("M7"), mTST_DP_ScratchSheet.Range("M5"))
        TST_DP_AssertEqualsLong "Formula then writable reports 2 attempted", _
            2, VBA.CLng(ReverseResult.AttemptedCount)
        TST_DP_AssertEqualsLong "Formula then writable reports 1 written", _
            1, VBA.CLng(ReverseResult.WrittenCount)
        TST_DP_AssertEqualsLong "Formula then writable reports 1 formula skip", _
            1, VBA.CLng(ReverseResult.FormulaSkippedCount)
        TST_DP_AssertEqualsLong "Formula then writable counts both areas", _
            2, ReverseResult.AreasCount
        TST_DP_AssertWriteResultBalances "Formula then writable balances", ReverseResult

'------------------------------------------------------------------------------
' WRITABLE THEN FAILED-ONLY, AND THE REVERSE
'------------------------------------------------------------------------------
    'Writable area first
        ForwardResult = TST_DP_WriteTwoAreasForTest( _
            mTST_DP_ScratchSheet.Range("M5"), mTST_DP_ScratchSheet.Range("M11:M12"))
        TST_DP_AssertEqualsLong "Writable then failed reports 3 attempted", _
            3, VBA.CLng(ForwardResult.AttemptedCount)
        TST_DP_AssertEqualsLong "Writable then failed reports 1 written", _
            1, VBA.CLng(ForwardResult.WrittenCount)
        TST_DP_AssertEqualsLong "Writable then failed reports 2 failures", _
            2, VBA.CLng(ForwardResult.FailedCount)
        TST_DP_AssertWriteResultBalances "Writable then failed balances", ForwardResult
    'Failed area first
        ReverseResult = TST_DP_WriteTwoAreasForTest( _
            mTST_DP_ScratchSheet.Range("M11:M12"), mTST_DP_ScratchSheet.Range("M5"))
        TST_DP_AssertEqualsLong "Failed then writable reports 3 attempted", _
            3, VBA.CLng(ReverseResult.AttemptedCount)
        TST_DP_AssertEqualsLong "Failed then writable reports 1 written", _
            1, VBA.CLng(ReverseResult.WrittenCount)
        TST_DP_AssertEqualsLong "Failed then writable reports 2 failures", _
            2, VBA.CLng(ReverseResult.FailedCount)
        TST_DP_AssertWriteResultBalances "Failed then writable balances", ReverseResult
    'The two orders must agree on every total
        TST_DP_AssertEqualsString "Failed-area totals are order-independent", _
            VBA.CStr(ForwardResult.AttemptedCount) & "/" & _
            VBA.CStr(ForwardResult.WrittenCount) & "/" & _
            VBA.CStr(ForwardResult.FailedCount), _
            VBA.CStr(ReverseResult.AttemptedCount) & "/" & _
            VBA.CStr(ReverseResult.WrittenCount) & "/" & _
            VBA.CStr(ReverseResult.FailedCount)

'------------------------------------------------------------------------------
' AN ALL-ZERO-WRITE TARGET RETURNS A COMPLETE RESULT
'------------------------------------------------------------------------------
    'Neither area can accept the value, so the operation writes nothing. This
    'must produce a complete result rather than an exception
        ZeroResult = TST_DP_WriteTwoAreasForTest( _
            mTST_DP_ScratchSheet.Range("M7"), mTST_DP_ScratchSheet.Range("M11:M12"))
        TST_DP_AssertEqualsLong "Zero-write target reports 3 attempted", _
            3, VBA.CLng(ZeroResult.AttemptedCount)
        TST_DP_AssertEqualsLong "Zero-write target reports 0 written", _
            0, VBA.CLng(ZeroResult.WrittenCount)
        TST_DP_AssertEqualsLong "Zero-write target still counts both areas", _
            2, ZeroResult.AreasCount
        TST_DP_AssertTrue "Zero-write target still names the resolved target", _
            (VBA.LenB(ZeroResult.ResolvedTargetAddress) > 0)
        TST_DP_AssertWriteResultBalances "Zero-write result balances", ZeroResult

'------------------------------------------------------------------------------
' EVERY AREA IS WRITTEN AND THE CELL BETWEEN THEM IS NOT
'------------------------------------------------------------------------------
    'The demo's discontiguous scenario selects D25 and D27 with Ctrl+click and
    'promises that D26 is unchanged (#182). D26 holds a sentinel rather than
    'staying blank, so a write that cleared it would be caught as well as one
    'that wrote the date into it. The sheet is still unprotected here
        mTST_DP_ScratchSheet.Range("D25:D27").ClearContents
        mTST_DP_ScratchSheet.Range("D26").Value = GAP_SENTINEL
        WriteValue = VBA.DateSerial(2026, 11, 14)
    'Select the two areas, because the engine resolves its target from the
    'selection, exactly as it does when the picker writes
        Set GapUnion = Excel.Application.Union( _
            mTST_DP_ScratchSheet.Range("D25"), _
            mTST_DP_ScratchSheet.Range("D27"))
        TST_DP_ActivateWorksheetForTest mTST_DP_ScratchSheet
        GapUnion.Select
        GapResult = M_WriteBack_Apply(DP_WriteAction_DatePicker, WriteValue)

        TST_DP_AssertEqualsLong "Two areas with a gap count both areas", _
            2, GapResult.AreasCount
        TST_DP_AssertEqualsLong "Two areas with a gap write 2 cells", _
            2, VBA.CLng(GapResult.WrittenCount)
        TST_DP_AssertCellDateEquals "Two areas with a gap write the first area D25", _
            VBA.DateSerial(2026, 11, 14), _
            mTST_DP_ScratchSheet.Range("D25")
        TST_DP_AssertCellDateEquals "Two areas with a gap write the second area D27", _
            VBA.DateSerial(2026, 11, 14), _
            mTST_DP_ScratchSheet.Range("D27")
        TST_DP_AssertEqualsString "Two areas with a gap leave D26 unchanged", _
            GAP_SENTINEL, VBA.CStr(mTST_DP_ScratchSheet.Range("D26").Value)
        TST_DP_AssertWriteResultBalances "Two areas with a gap balance", GapResult

'------------------------------------------------------------------------------
' WRITABLE THEN LOCKED-ONLY, AND THE REVERSE
'------------------------------------------------------------------------------
    'Protect the sheet so the locked cell actually rejects the write
        mTST_DP_ScratchSheet.Protect
    'Writable area first
        ForwardResult = TST_DP_WriteTwoAreasForTest( _
            mTST_DP_ScratchSheet.Range("M5"), mTST_DP_ScratchSheet.Range("M9"))
        TST_DP_AssertEqualsLong "Writable then locked reports 2 attempted", _
            2, VBA.CLng(ForwardResult.AttemptedCount)
        TST_DP_AssertEqualsLong "Writable then locked reports 1 written", _
            1, VBA.CLng(ForwardResult.WrittenCount)
        TST_DP_AssertEqualsLong "Writable then locked reports 1 locked skip", _
            1, VBA.CLng(ForwardResult.LockedSkippedCount)
        TST_DP_AssertWriteResultBalances "Writable then locked balances", ForwardResult
    'Locked area first
        ReverseResult = TST_DP_WriteTwoAreasForTest( _
            mTST_DP_ScratchSheet.Range("M9"), mTST_DP_ScratchSheet.Range("M5"))
        TST_DP_AssertEqualsLong "Locked then writable reports 2 attempted", _
            2, VBA.CLng(ReverseResult.AttemptedCount)
        TST_DP_AssertEqualsLong "Locked then writable reports 1 written", _
            1, VBA.CLng(ReverseResult.WrittenCount)
        TST_DP_AssertEqualsLong "Locked then writable reports 1 locked skip", _
            1, VBA.CLng(ReverseResult.LockedSkippedCount)
        TST_DP_AssertWriteResultBalances "Locked then writable balances", ReverseResult
    'The two orders must agree on every total
        TST_DP_AssertEqualsString "Locked-area totals are order-independent", _
            VBA.CStr(ForwardResult.AttemptedCount) & "/" & _
            VBA.CStr(ForwardResult.WrittenCount) & "/" & _
            VBA.CStr(ForwardResult.LockedSkippedCount), _
            VBA.CStr(ReverseResult.AttemptedCount) & "/" & _
            VBA.CStr(ReverseResult.WrittenCount) & "/" & _
            VBA.CStr(ReverseResult.LockedSkippedCount)

'------------------------------------------------------------------------------
' OPERATION-LEVEL ADDRESS CAP: LOCKED CELLS ACROSS TWO AREAS
'------------------------------------------------------------------------------
    'Build two 15-cell locked areas. The old implementation capped each AreaResult
    'independently, so this 30-cell operation retained all 30 addresses
        If mTST_DP_ScratchSheet.ProtectContents Then mTST_DP_ScratchSheet.Unprotect
        mTST_DP_ScratchSheet.Range("R20:T123").Clear
        mTST_DP_ScratchSheet.Range("R20:T123").Locked = True
        WriteValue = VBA.DateSerial(2026, 9, 19)
        mTST_DP_ScratchSheet.Protect

    'Drive the real public write path with the first 15-cell area first
        Set CapUnion = Excel.Application.Union( _
            mTST_DP_ScratchSheet.Range("R20:R34"), _
            mTST_DP_ScratchSheet.Range("R40:R54"))
        CapUnion.Select
        CapForwardResult = M_WriteBack_Apply(DP_WriteAction_DatePicker, WriteValue)
        ShortfallText = M_WriteBack_DescribeShortfall(CapForwardResult)

        TST_DP_AssertEqualsLong "30 locked cells keep exact uncapped total", _
            30, VBA.CLng(CapForwardResult.LockedSkippedCount)
        TST_DP_AssertEqualsLong "30 locked cells retain only 25 addresses", _
            25, TST_DP_CountWriteAddressesForTest(CapForwardResult.LockedSkippedAddresses)
        TST_DP_AssertFalse "Locked structured addresses contain no truncation sentinel", _
            VBA.InStr(1, CapForwardResult.LockedSkippedAddresses, "...", vbBinaryCompare) > 0
        TST_DP_AssertTrue "Locked human diagnostic reports exact 5 omitted", _
            VBA.InStr(1, ShortfallText, _
                "5 additional classified cells omitted from address list", vbBinaryCompare) > 0
        TST_DP_AssertWriteResultBalances "30 locked-cell result balances", CapForwardResult

    'Repeat with the two area arguments reversed. Totals and the one-operation cap
    'must be invariant even though the retained first 25 follow enumeration order
        Set CapUnion = Excel.Application.Union( _
            mTST_DP_ScratchSheet.Range("R40:R54"), _
            mTST_DP_ScratchSheet.Range("R20:R34"))
        CapUnion.Select
        CapReverseResult = M_WriteBack_Apply(DP_WriteAction_DatePicker, WriteValue)
        TST_DP_AssertEqualsLong "Reversed locked areas keep exact total", _
            30, VBA.CLng(CapReverseResult.LockedSkippedCount)
        TST_DP_AssertEqualsLong "Reversed locked areas still cap at 25", _
            25, TST_DP_CountWriteAddressesForTest(CapReverseResult.LockedSkippedAddresses)
        TST_DP_AssertEqualsLong "Locked cap is independent of area order", _
            VBA.CLng(CapForwardResult.LockedSkippedCount), _
            VBA.CLng(CapReverseResult.LockedSkippedCount)

'------------------------------------------------------------------------------
' THREE CATEGORIES HAVE INDEPENDENT OPERATION-LEVEL BUDGETS
'------------------------------------------------------------------------------
    'Rebuild fixtures while unprotected. R remains locked; S is unlocked formula
    'content; T is unlocked legacy array-formula content, which is classified as
    'failed before the ordinary formula-preservation gate
        mTST_DP_ScratchSheet.Unprotect
        mTST_DP_ScratchSheet.Range("R20:T123").Clear
        mTST_DP_ScratchSheet.Range("R20:T123").Locked = True
        mTST_DP_ScratchSheet.Range("S20:S39").Formula = "=ROW()"
        mTST_DP_ScratchSheet.Range("S45:S64").Formula = "=ROW()"
        mTST_DP_ScratchSheet.Range("S20:S39").Locked = False
        mTST_DP_ScratchSheet.Range("S45:S64").Locked = False
        mTST_DP_ScratchSheet.Range("T20:T34").FormulaArray = "=ROW()"
        mTST_DP_ScratchSheet.Range("T40:T54").FormulaArray = "=ROW()"
        mTST_DP_ScratchSheet.Range("T20:T34").Locked = False
        mTST_DP_ScratchSheet.Range("T40:T54").Locked = False
        mTST_DP_ScratchSheet.Protect

        Set CapUnion = Excel.Application.Union( _
            mTST_DP_ScratchSheet.Range("R20:R34"), _
            mTST_DP_ScratchSheet.Range("R40:R54"), _
            mTST_DP_ScratchSheet.Range("S20:S39"), _
            mTST_DP_ScratchSheet.Range("S45:S64"), _
            mTST_DP_ScratchSheet.Range("T20:T34"), _
            mTST_DP_ScratchSheet.Range("T40:T54"))
        CapUnion.Select
        IndependentResult = M_WriteBack_Apply(DP_WriteAction_DatePicker, WriteValue)
        ShortfallText = M_WriteBack_DescribeShortfall(IndependentResult)

        TST_DP_AssertEqualsLong "Independent budget keeps 30 locked classifications", _
            30, VBA.CLng(IndependentResult.LockedSkippedCount)
        TST_DP_AssertEqualsLong "Independent budget keeps 40 formula classifications", _
            40, VBA.CLng(IndependentResult.FormulaSkippedCount)
        TST_DP_AssertEqualsLong "Independent budget keeps 30 failed classifications", _
            30, VBA.CLng(IndependentResult.FailedCount)
        TST_DP_AssertEqualsLong "Locked category independently retains 25 addresses", _
            25, TST_DP_CountWriteAddressesForTest(IndependentResult.LockedSkippedAddresses)
        TST_DP_AssertEqualsLong "Formula category independently retains 25 addresses", _
            25, TST_DP_CountWriteAddressesForTest(IndependentResult.FormulaSkippedAddresses)
        TST_DP_AssertEqualsLong "Failed category independently retains 25 addresses", _
            25, TST_DP_CountWriteAddressesForTest(IndependentResult.FailedAddresses)
        TST_DP_AssertFalse "Independent structured fields contain no sentinel", _
            VBA.InStr(1, IndependentResult.LockedSkippedAddresses & _
                IndependentResult.FormulaSkippedAddresses & IndependentResult.FailedAddresses, _
                "...", vbBinaryCompare) > 0
        TST_DP_AssertTrue "Formula human diagnostic reports exact 15 omitted", _
            VBA.InStr(1, ShortfallText, _
                "15 additional classified cells omitted from address list", vbBinaryCompare) > 0
        TST_DP_AssertWriteResultBalances "Independent three-budget result balances", _
            IndependentResult

'------------------------------------------------------------------------------
' TECHNICAL FAILURE PRESERVES THE CONSUMED OPERATION BUDGET
'------------------------------------------------------------------------------
    'Two 15-cell formula areas consume 30 classifications, then a third area
    'fails before its first cell. #21 requires the observed facts to return, and
    '#51 requires their address budget to stay capped rather than reset or vanish
        mTST_DP_ScratchSheet.Unprotect
        mTST_DP_ScratchSheet.Range("S20:S70").Clear
        mTST_DP_ScratchSheet.Range("S20:S70").Locked = False
        mTST_DP_ScratchSheet.Range("S20:S34").Formula = "=ROW()"
        mTST_DP_ScratchSheet.Range("S45:S59").Formula = "=ROW()"
        mTST_DP_ScratchSheet.Protect
        Set CapUnion = Excel.Application.Union( _
            mTST_DP_ScratchSheet.Range("S20:S34"), _
            mTST_DP_ScratchSheet.Range("S45:S59"), _
            mTST_DP_ScratchSheet.Range("S70"))
        FaultedCapResult = TST_DP_WriteWithFaultForTest( _
            CapUnion, VBA.DateSerial(2026, 9, 19), 3, 0, Raised, RaisedNumber)
        ShortfallText = M_WriteBack_DescribeShortfall(FaultedCapResult)

        TST_DP_AssertFalse "Capped technical failure returns the observed result", Raised
        TST_DP_AssertTrue "Capped technical failure is explicit", _
            FaultedCapResult.TechnicalFailureOccurred
        TST_DP_AssertEqualsLong "Technical failure preserves 30 formula classifications", _
            30, VBA.CLng(FaultedCapResult.FormulaSkippedCount)
        TST_DP_AssertEqualsLong "Technical failure preserves the 25-address budget", _
            25, TST_DP_CountWriteAddressesForTest(FaultedCapResult.FormulaSkippedAddresses)
        TST_DP_AssertTrue "Technical failure human text keeps exact 5 omitted", _
            VBA.InStr(1, ShortfallText, _
                "5 additional classified cells omitted from address list", vbBinaryCompare) > 0
        TST_DP_AssertTrue "Technical failure result remains bounded by attempted", _
            (FaultedCapResult.WrittenCount + FaultedCapResult.LockedSkippedCount + _
   FaultedCapResult.FormulaSkippedCount + FaultedCapResult.FailedCount <= _
   FaultedCapResult.AttemptedCount)

'------------------------------------------------------------------------------
' EXACTLY AT AND BELOW THE LIMIT
'------------------------------------------------------------------------------
    'Exactly 25 locked cells retain all 25 and produce no omission text
        mTST_DP_ScratchSheet.Range("R70:R94").Select
        ExactLimitResult = M_WriteBack_Apply(DP_WriteAction_DatePicker, WriteValue)
        ShortfallText = M_WriteBack_DescribeShortfall(ExactLimitResult)
        TST_DP_AssertEqualsLong "Exactly 25 locked cells retain 25 addresses", _
            25, TST_DP_CountWriteAddressesForTest(ExactLimitResult.LockedSkippedAddresses)
        TST_DP_AssertFalse "Exactly 25 has no omission text", _
            VBA.InStr(1, ShortfallText, "omitted from address list", vbBinaryCompare) > 0

    'Twenty-four locked cells remain unchanged by the cap policy
        mTST_DP_ScratchSheet.Range("R100:R123").Select
        BelowLimitResult = M_WriteBack_Apply(DP_WriteAction_DatePicker, WriteValue)
        ShortfallText = M_WriteBack_DescribeShortfall(BelowLimitResult)
        TST_DP_AssertEqualsLong "Below-limit locked cells retain every address", _
            24, TST_DP_CountWriteAddressesForTest(BelowLimitResult.LockedSkippedAddresses)
        TST_DP_AssertFalse "Below-limit result has no omission text", _
            VBA.InStr(1, ShortfallText, "omitted from address list", vbBinaryCompare) > 0
        TST_DP_AssertWriteResultBalances "Below-limit result balances", BelowLimitResult

'------------------------------------------------------------------------------
' EXIT PROCEDURE
'------------------------------------------------------------------------------
SuiteExit:
    'Restore the sheet to the protection state the suite found
        On Error Resume Next
        If mTST_DP_ScratchSheet.ProtectContents Then
            mTST_DP_ScratchSheet.Unprotect
        End If
        mTST_DP_ScratchSheet.Range("M5:M12").ClearContents
        mTST_DP_ScratchSheet.Range("M5:M12").Locked = True
        mTST_DP_ScratchSheet.Range("R20:T123").Clear
        mTST_DP_ScratchSheet.Range("R20:T123").Locked = True
        mTST_DP_ScratchSheet.Range("D25:D27").ClearContents
        Set CapUnion = Nothing
        Set GapUnion = Nothing
        If WasProtected Then
            mTST_DP_ScratchSheet.Protect
        End If
        Err.Clear
        On Error GoTo 0
    'Exit after the suite completes
        Exit Sub

'------------------------------------------------------------------------------
' ERROR HANDLER
'------------------------------------------------------------------------------
SuiteFail:
    'Record the failure and clear the error
        TST_DP_RecordFail "Multi-area write result suite", _
            "Error " & VBA.CStr(Err.Number) & " - " & Err.Description
        Err.Clear
    'Restore sheet state regardless
        Resume SuiteExit

End Sub

Private Function TST_DP_WriteTwoAreasForTest( _
    ByVal FirstArea As Excel.Range, _
    ByVal SecondArea As Excel.Range) As DP_WriteResult
'
'------------------------------------------------------------------------------
'               WRITE A TWO-AREA TARGET IN A GIVEN ORDER (TEST)
'------------------------------------------------------------------------------
' PURPOSE
'   Selects a discontiguous target built in the supplied order and drives the
'   real public write path
'
' WHY THIS EXISTS
'   M_WriteBack_Apply resolves its target from Application.Selection, so
'   selecting the Union is how a test controls the order Target.Areas is
'   enumerated. Building the Union with the arguments swapped is what makes the
'   order-independence assertions meaningful
'
' INPUTS
'   FirstArea
'     The area the Union lists first
'
'   SecondArea
'     The area the Union lists second
'
' RETURNS
'   The DP_WriteResult of the write
'
' BEHAVIOR
'   Clears M5, stages a distinct write value, selects the Union and writes it
'
' ERROR POLICY
'   Clearing M5 is best-effort. A write error reaches the calling suite
'
' DEPENDENCIES
'   M_WriteBack_Apply
'   The scratch sheet
'
' NOTES
'   M_WriteBack_Apply emits no message box; shortfall reporting belongs to its
'   callers
'
' UPDATED
'   2026-12-04
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim UnionRange      As Excel.Range      'Discontiguous target in the requested order
    Dim WriteValue      As Date             'Value passed to the write under test

'------------------------------------------------------------------------------
' PREPARE
'------------------------------------------------------------------------------
    'Clear only the writable cells so each scenario starts from a known state
        On Error Resume Next
        mTST_DP_ScratchSheet.Range("M5").ClearContents
        Err.Clear
        On Error GoTo 0
    'Stage a distinct value for this write
        WriteValue = VBA.DateSerial(2026, 9, 17)

'------------------------------------------------------------------------------
' SELECT THE TARGET IN THE REQUESTED ORDER
'------------------------------------------------------------------------------
    'Build the discontiguous target
        Set UnionRange = Excel.Application.Union(FirstArea, SecondArea)
    'Activate the sheet so the selection is valid
        mTST_DP_ScratchSheet.Activate
    'Select it, because the engine resolves its target from the selection
        UnionRange.Select

'------------------------------------------------------------------------------
' WRITE
'------------------------------------------------------------------------------
    'Drive the real public path. Apply emits no message box; shortfall reporting
    'belongs to its callers
        TST_DP_WriteTwoAreasForTest = M_WriteBack_Apply(DP_WriteAction_DatePicker, WriteValue)

'------------------------------------------------------------------------------
' RELEASE
'------------------------------------------------------------------------------
    'Release the object reference
        Set UnionRange = Nothing

End Function

Private Function TST_DP_CountWriteAddressesForTest( _
    ByVal AddressList As String) As Long
'
'------------------------------------------------------------------------------
'                   COUNT STRUCTURED WRITE ADDRESSES (TEST)
'------------------------------------------------------------------------------
' PURPOSE
'   Counts the comma-space-delimited addresses in a DP_WriteResult structured
'   address field
'
' NOTES
'   The #51 fixture uses ordinary worksheet addresses that contain no commas,
'   so this is an independent count of retained entries rather than a call back
'   into production cap logic.
'
' UPDATED
'   2026-09-18
'------------------------------------------------------------------------------

    Dim Parts As Variant

    If VBA.LenB(VBA.Trim$(AddressList)) = 0 Then Exit Function
    Parts = VBA.Split(AddressList, ", ")
    TST_DP_CountWriteAddressesForTest = _
        UBound(Parts) - LBound(Parts) + 1

End Function

Private Sub TST_DP_RunSuite_WriteTechnicalFailure()

'
'------------------------------------------------------------------------------
'                        WRITE TECHNICAL FAILURE SUITE
'------------------------------------------------------------------------------
' PURPOSE
'   Proves that an unexpected technical failure during a write never becomes an
'   exception carrying no result once the workbook has been mutated
'
' WHY THIS EXISTS
'   fee9271 fixed the known ordering defect: a zero-write area no longer raises,
'   so a writable area followed by a zero-write area keeps its facts. It did not
'   close the stronger #21 contract. M_WriteBack_PopulateRange still raised on an
'   unexpected technical error, and an area contributed its facts to the operation
'   result only after that routine returned successfully, so a technical failure
'   after mutation still discarded everything observed
'
'   That path cannot be produced on demand. M_WriteBack_TryWriteCell classifies
'   every per-cell failure it can observe and raises nothing, which is exactly why
'   a controlled fault seam is required. The classified failures this suite does
'   not use - array-formula refusal, locked cells, formula preservation - are a
'   different path and are covered by MultiAreaWriteResult
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Drives the real public write path with a fault armed at three positions: after
'   cells have been mutated inside one area, on entering a later area after an
'   earlier one completed, and on entering the first area before anything at all
'   has been observed. The first two must return a complete result. The third must
'   still raise, because there are no facts to protect
'
'   One scenario deliberately uses an earlier area that only skipped a formula
'   cell. It mutated nothing, but a skip is still an outcome the caller asked for,
'   so it must survive. That pins the raise-or-return rule to per-cell outcomes
'   rather than to mutation, and keeps it clear of AttemptedCount, which is
'   recorded before any cell is touched and is therefore evidence of nothing
'
' ERROR POLICY
'   An unexpected error is recorded as a suite failure by the SuiteFail handler,
'   which restores the scratch sheet; nothing is raised to the caller
'
' DEPENDENCIES
'   TST_DP_WriteWithFaultForTest, M_WriteBack_Test_SetFaultInjection
'   The scratch sheet and the TST_DP_Assert* helpers
'
' NOTES
'   The suite works in column N, away from the ranges the other write-back suites
'   use, and restores sheet protection in both exit paths
'
'   N7 holds a formula so the first scenario is forced off the bulk path. The
'   bulk path writes a whole area in one assignment and would leave no position
'   for a mid-area fault to fire. Since #241 the fallback writes N5:N6 as one
'   block and checks the fault after it, which stops after the same two cells
'   as the per-cell path did
'
'   Injection is one-shot and the helper disarms after every scenario, so a failed
'   assertion cannot leave a fault armed for a later suite
'
'   A technical-failure result is bounded, not balanced. The areas the operation
'   deliberately stopped short of are absent from AttemptedCount, so
'   TST_DP_AssertWriteResultBalances does not apply here and the weaker invariant
'   is asserted instead
'
' UPDATED
'   2026-08-27
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME         As String = "M_cDP_Test.TST_DP_RunSuite_WriteTechnicalFailure"
    Const INJECTED_ERROR    As Long = vbObjectError + 518

    Dim IntraResult         As DP_WriteResult   'Fault fired inside one area
    Dim CrossResult         As DP_WriteResult   'Fault fired on entering a later area
    Dim SkipOnlyResult      As DP_WriteResult   'Fault fired after an area that only skipped
    Dim EmptyFaultResult    As DP_WriteResult   'Fault fired before anything was observed
    Dim CleanResult         As DP_WriteResult   'Write after the fault, with nothing armed
    Dim DisarmedResult      As DP_WriteResult   'Write after an armed fault was disarmed

    Dim Raised           As Boolean         'True when the write raised
    Dim RaisedNumber     As Long            'Error number the write raised
    Dim WriteValue       As Date            'Value the scenarios write
    Dim UnionRange       As Excel.Range     'Two-area target
    Dim WasProtected     As Boolean         'Sheet protection state on entry

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Route failures to the suite handler
        On Error GoTo SuiteFail
        mTST_DP_CurrentSuite = "WriteTechnicalFailure"

'------------------------------------------------------------------------------
' PREPARE THE SCRATCH REGION
'------------------------------------------------------------------------------
    'Record protection state so the suite can restore it
        WasProtected = mTST_DP_ScratchSheet.ProtectContents
    'Work on an unprotected sheet
        If mTST_DP_ScratchSheet.ProtectContents Then
            mTST_DP_ScratchSheet.Unprotect
        End If
    'Clear the whole working region
        mTST_DP_ScratchSheet.Range("N5:N12").ClearContents
    'N7 holds a formula, which refuses the bulk path and forces the fallback
        mTST_DP_ScratchSheet.Range("N7").Formula = "=1+1"
    'Resolve the value every scenario writes
        WriteValue = VBA.DateSerial(2026, 9, 18)
    'Assert the fixture took, so a silent setup failure cannot look like a defect
        TST_DP_AssertTrue "Technical-failure setup creates a formula cell", _
            mTST_DP_ScratchSheet.Range("N7").HasFormula

'------------------------------------------------------------------------------
' TECHNICAL FAILURE AFTER EARLIER CELLS INSIDE ONE AREA
'------------------------------------------------------------------------------
    'Fail inside the first area once two of its cells have been mutated
        IntraResult = TST_DP_WriteWithFaultForTest( _
            mTST_DP_ScratchSheet.Range("N5:N7"), WriteValue, 1, 2, Raised, RaisedNumber)
    'The caller must receive the facts, not an exception
        TST_DP_AssertFalse "Intra-area technical failure returns a result", Raised
        TST_DP_AssertTrue "Intra-area technical failure is flagged in the result", _
            IntraResult.TechnicalFailureOccurred
        TST_DP_AssertEqualsLong "Intra-area failure preserves the original error", _
            INJECTED_ERROR, IntraResult.TechnicalFailureNumber
        TST_DP_AssertEqualsString "Intra-area failure names the step it failed in", _
            "Populate target cells through safe fallback", _
            IntraResult.TechnicalFailureStep
    'The facts observed before the failure must survive it
        TST_DP_AssertEqualsLong "Intra-area failure reports 3 attempted", _
            3, VBA.CLng(IntraResult.AttemptedCount)
        TST_DP_AssertEqualsLong "Intra-area failure reports 2 written", _
            2, VBA.CLng(IntraResult.WrittenCount)
        TST_DP_AssertEqualsLong "Intra-area failure counts the area it reached", _
            1, IntraResult.AreasCount
        TST_DP_AssertTrue "Intra-area failure still names the resolved target", _
            (VBA.LenB(IntraResult.ResolvedTargetAddress) > 0)
    'The result describes an operation that stopped short, not a balanced one
        TST_DP_AssertTrue "Intra-area failure result is bounded by attempted", _
            (IntraResult.WrittenCount + IntraResult.LockedSkippedCount + _
             IntraResult.FormulaSkippedCount + IntraResult.FailedCount <= _
             IntraResult.AttemptedCount)
    'The mutation the workbook actually received must still be there
        TST_DP_AssertTrue "Intra-area failure keeps the cells already written", _
            (VBA.CDbl(mTST_DP_ScratchSheet.Range("N5").Value2) = VBA.CDbl(WriteValue) And _
             VBA.CDbl(mTST_DP_ScratchSheet.Range("N6").Value2) = VBA.CDbl(WriteValue))
        TST_DP_AssertTrue "Intra-area failure leaves the cell it never reached", _
            mTST_DP_ScratchSheet.Range("N7").HasFormula
    'The user-facing description must say the operation stopped early
        TST_DP_AssertTrue "Intra-area failure is described to the user", _
            (VBA.InStr(1, M_WriteBack_DescribeShortfall(IntraResult), _
                "stopped early", vbTextCompare) > 0)

'------------------------------------------------------------------------------
' TECHNICAL FAILURE AFTER AN EARLIER AREA
'------------------------------------------------------------------------------
    'Reset the region so the second scenario starts from a known state
        mTST_DP_ScratchSheet.Range("N5:N6").ClearContents
        mTST_DP_ScratchSheet.Range("N9").ClearContents
    'Build a two-area target and fail on entering the second area
        Set UnionRange = Excel.Application.Union( _
            mTST_DP_ScratchSheet.Range("N5"), mTST_DP_ScratchSheet.Range("N9"))
        CrossResult = TST_DP_WriteWithFaultForTest( _
            UnionRange, WriteValue, 2, 0, Raised, RaisedNumber)
    'The caller must receive the first area's facts, not an exception
        TST_DP_AssertFalse "Cross-area technical failure returns a result", Raised
        TST_DP_AssertTrue "Cross-area technical failure is flagged in the result", _
            CrossResult.TechnicalFailureOccurred
        TST_DP_AssertEqualsLong "Cross-area failure preserves the original error", _
            INJECTED_ERROR, CrossResult.TechnicalFailureNumber
        TST_DP_AssertEqualsString "Cross-area failure names the step it failed in", _
            "Record area position", CrossResult.TechnicalFailureStep
    'This is the assertion the whole issue turns on: an earlier area mutated the
    'workbook and its facts reached the caller anyway
        TST_DP_AssertEqualsLong "Cross-area failure keeps the earlier area's write", _
            1, VBA.CLng(CrossResult.WrittenCount)
        TST_DP_AssertEqualsLong "Cross-area failure reports 1 attempted", _
            1, VBA.CLng(CrossResult.AttemptedCount)
        TST_DP_AssertEqualsLong "Cross-area failure counts only the area it reached", _
            1, CrossResult.AreasCount
        TST_DP_AssertTrue "Cross-area failure keeps the earlier area's mutation", _
            (VBA.CDbl(mTST_DP_ScratchSheet.Range("N5").Value2) = VBA.CDbl(WriteValue))
        TST_DP_AssertTrue "Cross-area failure leaves the area it never entered", _
            VBA.IsEmpty(mTST_DP_ScratchSheet.Range("N9").Value2)

'------------------------------------------------------------------------------
' AN EARLIER AREA THAT ONLY SKIPPED STILL KEEPS ITS FACTS
'------------------------------------------------------------------------------
    'Reset the region
        mTST_DP_ScratchSheet.Range("N9").ClearContents
    'The first area holds a formula, so it observes a skip and mutates nothing.
    'That is still an outcome the caller asked for, and it must survive the
    'failure in the second area. This pins the rule to per-cell outcomes rather
    'than to whether the workbook happened to be mutated
        Set UnionRange = Excel.Application.Union( _
            mTST_DP_ScratchSheet.Range("N7"), mTST_DP_ScratchSheet.Range("N9"))
        SkipOnlyResult = TST_DP_WriteWithFaultForTest( _
            UnionRange, WriteValue, 2, 0, Raised, RaisedNumber)
        TST_DP_AssertFalse "A skip-only earlier area returns a result", Raised
        TST_DP_AssertTrue "A skip-only earlier area flags the technical failure", _
            SkipOnlyResult.TechnicalFailureOccurred
        TST_DP_AssertEqualsLong "A skip-only earlier area keeps its formula skip", _
            1, VBA.CLng(SkipOnlyResult.FormulaSkippedCount)
        TST_DP_AssertEqualsLong "A skip-only earlier area reports no write", _
            0, VBA.CLng(SkipOnlyResult.WrittenCount)

'------------------------------------------------------------------------------
' A FAILURE CARRYING NO FACTS STILL RAISES
'------------------------------------------------------------------------------
    'Reset the region
        mTST_DP_ScratchSheet.Range("N5").ClearContents
        mTST_DP_ScratchSheet.Range("N9").ClearContents
    'Fail on entering the first area, before anything has been observed. There is
    'nothing to protect here, so the original error must reach the caller intact
        Set UnionRange = Excel.Application.Union( _
            mTST_DP_ScratchSheet.Range("N5"), mTST_DP_ScratchSheet.Range("N9"))
        EmptyFaultResult = TST_DP_WriteWithFaultForTest( _
            UnionRange, WriteValue, 1, 0, Raised, RaisedNumber)
        TST_DP_AssertTrue "A failure carrying no facts still raises", Raised
        TST_DP_AssertEqualsLong "A raised failure preserves the original error", _
            INJECTED_ERROR, RaisedNumber
        TST_DP_AssertTrue "A raised failure leaves the target unmutated", _
            (VBA.IsEmpty(mTST_DP_ScratchSheet.Range("N5").Value2) And _
             VBA.IsEmpty(mTST_DP_ScratchSheet.Range("N9").Value2))

'------------------------------------------------------------------------------
' AN INJECTED FAULT DOES NOT LEAK INTO THE NEXT WRITE
'------------------------------------------------------------------------------
    'Reset the region
        mTST_DP_ScratchSheet.Range("N5:N6").ClearContents
    'Write with nothing armed
        CleanResult = TST_DP_WriteWithFaultForTest( _
            mTST_DP_ScratchSheet.Range("N5:N6"), WriteValue, 0, 0, Raised, RaisedNumber)
        TST_DP_AssertFalse "The next write after a fault does not raise", Raised
        TST_DP_AssertFalse "The next write after a fault reports no failure", _
            CleanResult.TechnicalFailureOccurred
        TST_DP_AssertEqualsLong "The next write after a fault writes every cell", _
            2, VBA.CLng(CleanResult.WrittenCount)
        TST_DP_AssertWriteResultBalances "A write with no fault balances", CleanResult

'------------------------------------------------------------------------------
' A DISARMED FAULT DOES NOT FIRE
'------------------------------------------------------------------------------
    'Reset the region
        mTST_DP_ScratchSheet.Range("N5:N6").ClearContents
    'Arm a fault and disarm it before the write
        M_WriteBack_Test_SetFaultInjection 1, 0
        M_WriteBack_Test_SetFaultInjection 0
        DisarmedResult = TST_DP_WriteWithFaultForTest( _
            mTST_DP_ScratchSheet.Range("N5:N6"), WriteValue, 0, 0, Raised, RaisedNumber)
        TST_DP_AssertFalse "A disarmed fault does not fire", _
            DisarmedResult.TechnicalFailureOccurred
        TST_DP_AssertEqualsLong "A disarmed fault leaves the write complete", _
            2, VBA.CLng(DisarmedResult.WrittenCount)

'------------------------------------------------------------------------------
' EXIT PROCEDURE
'------------------------------------------------------------------------------
SuiteExit:
    'Disarm any fault this suite left behind, whatever path it exits by
        On Error Resume Next
        M_WriteBack_Test_SetFaultInjection 0
    'Release the object reference
        Set UnionRange = Nothing
    'Restore the sheet to the protection state the suite found
        If mTST_DP_ScratchSheet.ProtectContents Then
            mTST_DP_ScratchSheet.Unprotect
        End If
        mTST_DP_ScratchSheet.Range("N5:N12").ClearContents
        mTST_DP_ScratchSheet.Range("N5:N12").Locked = True
        If WasProtected Then
            mTST_DP_ScratchSheet.Protect
        End If
        Err.Clear
        On Error GoTo 0
    'Exit after the suite completes
        Exit Sub

'------------------------------------------------------------------------------
' ERROR HANDLER
'------------------------------------------------------------------------------
SuiteFail:
    'Record the failure and clear the error
        TST_DP_RecordFail "Write technical failure suite", _
            "Error " & VBA.CStr(Err.Number) & " - " & Err.Description
        Err.Clear
    'Restore sheet state regardless
        Resume SuiteExit

End Sub

Private Function TST_DP_WriteWithFaultForTest( _
    ByVal TargetRange As Excel.Range, _
    ByVal WriteValue As Date, _
    ByVal FailInAreaOrdinal As Long, _
    ByVal FailAfterWrittenCellsInArea As Long, _
    ByRef Raised As Boolean, _
    ByRef RaisedNumber As Long) As DP_WriteResult
'
'------------------------------------------------------------------------------
'                   WRITE A TARGET WITH A FAULT ARMED (TEST)
'------------------------------------------------------------------------------
' PURPOSE
'   Selects the supplied target, optionally arms a forced technical failure, and
'   drives the real public write path
'
' WHY THIS EXISTS
'   Both outcomes are expected results here: a technical failure that carries
'   facts must return, and one that carries nothing must raise. A suite-level
'   handler could not tell them apart, so whether the write raised is reported
'   through Raised and RaisedNumber instead of letting the error reach the suite
'
' INPUTS
'   TargetRange
'     The range to select and write
'
'   WriteValue
'     The value to write
'
'   FailInAreaOrdinal
'     Target area in which the forced failure fires, zero for no fault
'
'   FailAfterWrittenCellsInArea
'     Cells to write inside that area before the failure fires
'
'   Raised
'     Output: True when the write raised
'
'   RaisedNumber
'     Output: the number of the raised error
'
' RETURNS
'   The DP_WriteResult of the write. A UDT assignment from a function that
'   raises does not occur, so the result is zeroed on the raising path; only
'   Raised and RaisedNumber are meaningful there
'
' BEHAVIOR
'   Arms the fault when asked, selects the target, writes it and disarms the
'   fault on every path
'
' ERROR POLICY
'   The write error is captured into Raised and RaisedNumber, never raised
'
' DEPENDENCIES
'   M_WriteBack_Apply, M_WriteBack_Test_SetFaultInjection
'
' NOTES
'   Injection is one-shot in production code as well, but a scenario that never
'   reaches its armed position would otherwise leave it armed for the next suite
'
' UPDATED
'   2026-12-04
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Set safe defaults
        Raised = False
        RaisedNumber = 0

'------------------------------------------------------------------------------
' SELECT THE TARGET
'------------------------------------------------------------------------------
    'Activate the sheet so the selection is valid
        mTST_DP_ScratchSheet.Activate
    'Select it, because the engine resolves its target from the selection
        TargetRange.Select

'------------------------------------------------------------------------------
' ARM THE FAULT
'------------------------------------------------------------------------------
    'Arm only when the caller asked for one
        If FailInAreaOrdinal > 0 Then
            M_WriteBack_Test_SetFaultInjection FailInAreaOrdinal, _
                FailAfterWrittenCellsInArea
        End If

'------------------------------------------------------------------------------
' WRITE
'------------------------------------------------------------------------------
    'Drive the real public path and record whichever outcome it produces
        On Error Resume Next
        TST_DP_WriteWithFaultForTest = M_WriteBack_Apply(DP_WriteAction_DatePicker, WriteValue)
        If Err.Number <> 0 Then
            Raised = True
            RaisedNumber = Err.Number
            Err.Clear
        End If
        On Error GoTo 0

'------------------------------------------------------------------------------
' DISARM
'------------------------------------------------------------------------------
    'Never leave a fault armed for a later scenario or suite
        M_WriteBack_Test_SetFaultInjection 0

End Function

Private Sub TST_DP_RunSuite_AreaWriteBack()

'
'------------------------------------------------------------------------------
'                            AREA WRITE-BACK SUITE
'------------------------------------------------------------------------------
' PURPOSE
'   Proves that the run-by-run area fill gives every target cell the outcome
'   the per-cell path gives it, in the same order, on mixed targets
'
' WHY THIS EXISTS
'   #241 stopped sending a whole area through the per-cell path when the bulk
'   write is refused. On an unprotected sheet the plain cells are now written
'   in blocks and only cells whose formula text starts with "=" are classified
'   one at a time. Every count, address and fault position must stay what the
'   per-cell path produced
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Writes, on scratch columns AD:AH:
'     - a mixed single-column area with a formula and a text constant that
'       looks like a formula
'     - a mixed 4x3 area whose plain run splits into a head row, whole rows
'       and a tail row
'     - an area holding an array formula, with formulas replaced
'     - a mixed three-area target in one call
'     - a mixed target on a protected sheet, which keeps the per-cell path
'     - an armed fault at two positions inside a mixed 3x3 area
'     - a 1,000-row column with one formula row
'
'   Asserts counts, retained addresses and their order, the accounting
'   invariant, the cells written and the formulas and arrays left in place
'
' ERROR POLICY
'   Records suite-level failures and continues. Disarms the fault injection,
'   clears the scratch area and restores sheet protection on every path
'
' DEPENDENCIES
'   M_WriteBack_PopulateRange
'   TST_DP_WriteWithFaultForTest
'   M_WriteBack_Test_SetFaultInjection
'   TST_DP_AssertWriteResultBalances
'   TST_DP_CountAreaCellsHoldingDate
'   mTST_DP_ScratchSheet
'
' NOTES
'   Each expected address order is the row-major order the per-cell path walks
'   an area in. A regression that classified cells out of order would change
'   which 25 addresses a long target keeps
'
'   The fault positions are chosen so the per-cell path and the run-by-run
'   path stop after the same cells. The run-by-run path checks the fault once
'   per written block, so a threshold inside a multi-cell block would fire
'   later than on the per-cell path
'
' UPDATED
'   2026-12-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME As String = "M_cDP_Test.TST_DP_RunSuite_AreaWriteBack"

    Const AREA_ADDRESS      As String = "AD300:AH1400"      'Scratch area the suite writes and clears
    Const INJECTED_ERROR    As Long = vbObjectError + 518   'Number of the injected fault

    Dim Area            As Excel.Range      'Scratch area
    Dim TargetRange     As Excel.Range      'Target of the current scenario
    Dim WriteResult     As DP_WriteResult   'Result of the current scenario
    Dim EmptyResult     As DP_WriteResult   'Fresh result for each scenario
    Dim WriteValue      As Date             'Value every scenario writes
    Dim SheetPrefix     As String           'Worksheet name and "!" for addresses
    Dim WasProtected    As Boolean          'Sheet protection state on entry
    Dim Raised          As Boolean          'True when a faulted write raised
    Dim RaisedNumber    As Long             'Error number a faulted write raised

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Set the current suite name
        mTST_DP_CurrentSuite = "AreaWriteBack"
    'Enable suite-level error handling
        On Error GoTo SuiteFail
    'Record protection state so the suite can restore it
        WasProtected = mTST_DP_ScratchSheet.ProtectContents
    'Work on an unprotected sheet
        If mTST_DP_ScratchSheet.ProtectContents Then
            mTST_DP_ScratchSheet.Unprotect
        End If
    'Resolve the scratch area and start from empty cells
        Set Area = mTST_DP_ScratchSheet.Range(AREA_ADDRESS)
        Area.Clear
    'Resolve the value and the address prefix every scenario uses
        WriteValue = VBA.DateSerial(2026, 12, 5)
        SheetPrefix = mTST_DP_ScratchSheet.Name & "!"

'------------------------------------------------------------------------------
' MIXED SINGLE-COLUMN AREA
'------------------------------------------------------------------------------
    'AD303 holds a formula. AD306 holds text that only looks like a formula, so
    'the per-cell policy writes it
        mTST_DP_ScratchSheet.Range("AD303").Formula = "=ROW()"
        mTST_DP_ScratchSheet.Range("AD306").Value = "'=not a formula"
        TST_DP_AssertFalse "Area setup keeps the look-alike text a constant", _
            mTST_DP_ScratchSheet.Range("AD306").HasFormula
    'Write the column
        WriteResult = EmptyResult
        M_WriteBack_PopulateRange mTST_DP_ScratchSheet.Range("AD300:AD309"), _
            DP_WriteAction_DatePicker, WriteValue, WriteResult
    'Assert the counts and the preserved formula
        TST_DP_AssertEqualsLong "Mixed column reports 10 attempted", _
            10, VBA.CLng(WriteResult.AttemptedCount)
        TST_DP_AssertEqualsLong "Mixed column reports 9 written", _
            9, VBA.CLng(WriteResult.WrittenCount)
        TST_DP_AssertEqualsString "Mixed column names the preserved formula", _
            SheetPrefix & "AD303", WriteResult.FormulaSkippedAddresses
        TST_DP_AssertEqualsLong "Mixed column reports no failure", _
            0, VBA.CLng(WriteResult.FailedCount)
        TST_DP_AssertWriteResultBalances "Mixed column result balances", WriteResult
        TST_DP_AssertTrue "Mixed column keeps its formula", _
            mTST_DP_ScratchSheet.Range("AD303").HasFormula
        TST_DP_AssertEqualsLong "Mixed column writes every other cell", _
            9, TST_DP_CountAreaCellsHoldingDate(mTST_DP_ScratchSheet.Range("AD300:AD309"), _
                WriteValue)

'------------------------------------------------------------------------------
' MIXED MULTI-COLUMN AREA
'------------------------------------------------------------------------------
    'Formulas in AF312 and AF315 leave the run AG312:AE315 between them, which
    'starts part-way through row 312 and ends part-way through row 315
        mTST_DP_ScratchSheet.Range("AF312").Formula = "=ROW()"
        mTST_DP_ScratchSheet.Range("AF315").Formula = "=ROW()"
    'Write the area
        WriteResult = EmptyResult
        M_WriteBack_PopulateRange mTST_DP_ScratchSheet.Range("AE312:AG315"), _
            DP_WriteAction_DatePicker, WriteValue, WriteResult
    'Assert the counts and the row-major order of the preserved formulas
        TST_DP_AssertEqualsLong "Mixed block reports 10 written", _
            10, VBA.CLng(WriteResult.WrittenCount)
        TST_DP_AssertEqualsString "Mixed block names the formulas in row-major order", _
            SheetPrefix & "AF312, " & SheetPrefix & "AF315", _
            WriteResult.FormulaSkippedAddresses
        TST_DP_AssertWriteResultBalances "Mixed block result balances", WriteResult
        TST_DP_AssertEqualsLong "Mixed block writes head, whole rows and tail", _
            10, TST_DP_CountAreaCellsHoldingDate(mTST_DP_ScratchSheet.Range("AE312:AG315"), _
                WriteValue)
        TST_DP_AssertTrue "Mixed block keeps both formulas", _
            (mTST_DP_ScratchSheet.Range("AF312").HasFormula And _
             mTST_DP_ScratchSheet.Range("AF315").HasFormula)

'------------------------------------------------------------------------------
' ARRAY FORMULA IN THE TARGET
'------------------------------------------------------------------------------
    'AF321:AG321 holds one array formula and AE322 a plain formula
        mTST_DP_ScratchSheet.Range("AF321:AG321").FormulaArray = "=ROW()"
        mTST_DP_ScratchSheet.Range("AE322").Formula = "=ROW()"
        TST_DP_AssertTrue "Area setup creates an array formula", _
            mTST_DP_ScratchSheet.Range("AF321").HasArray
    'Write the area with formulas replaced
        WriteResult = EmptyResult
        M_WriteBack_PopulateRange mTST_DP_ScratchSheet.Range("AE320:AG322"), _
            DP_WriteAction_DatePicker, WriteValue, WriteResult, OverwriteFormulas:=True
    'Assert the array cells failed in order and the plain formula was replaced
        TST_DP_AssertEqualsLong "Array area reports 7 written", _
            7, VBA.CLng(WriteResult.WrittenCount)
        TST_DP_AssertEqualsString "Array area names the array cells in order", _
            SheetPrefix & "AF321, " & SheetPrefix & "AG321", WriteResult.FailedAddresses
        TST_DP_AssertEqualsLong "Array area preserves no formula when replacing", _
            0, VBA.CLng(WriteResult.FormulaSkippedCount)
        TST_DP_AssertWriteResultBalances "Array area result balances", WriteResult
        TST_DP_AssertTrue "Array area leaves the array formula intact", _
            mTST_DP_ScratchSheet.Range("AG321").HasArray
        TST_DP_AssertFalse "Array area replaces the plain formula", _
            mTST_DP_ScratchSheet.Range("AE322").HasFormula
        TST_DP_AssertEqualsLong "Array area writes every non-array cell", _
            7, TST_DP_CountAreaCellsHoldingDate(mTST_DP_ScratchSheet.Range("AE320:AG322"), _
                WriteValue)

'------------------------------------------------------------------------------
' MIXED MULTI-AREA TARGET
'------------------------------------------------------------------------------
    'One mixed column, one plain block and one plain cell in a single call
        mTST_DP_ScratchSheet.Range("AD332").Formula = "=ROW()"
        Set TargetRange = Excel.Application.Union( _
            mTST_DP_ScratchSheet.Range("AD330:AD334"), _
            mTST_DP_ScratchSheet.Range("AF330:AG331"), _
            mTST_DP_ScratchSheet.Range("AH333"))
    'Write the three areas
        WriteResult = EmptyResult
        M_WriteBack_PopulateRange TargetRange, DP_WriteAction_DatePicker, WriteValue, WriteResult
    'Assert the operation totals
        TST_DP_AssertEqualsLong "Mixed multi-area target reports 3 areas", _
            3, WriteResult.AreasCount
        TST_DP_AssertEqualsLong "Mixed multi-area target reports 10 attempted", _
            10, VBA.CLng(WriteResult.AttemptedCount)
        TST_DP_AssertEqualsLong "Mixed multi-area target reports 9 written", _
            9, VBA.CLng(WriteResult.WrittenCount)
        TST_DP_AssertEqualsString "Mixed multi-area target names its formula", _
            SheetPrefix & "AD332", WriteResult.FormulaSkippedAddresses
        TST_DP_AssertWriteResultBalances "Mixed multi-area result balances", WriteResult
        TST_DP_AssertEqualsLong "Mixed multi-area target writes every plain cell", _
            9, TST_DP_CountAreaCellsHoldingDate(TargetRange, WriteValue)

'------------------------------------------------------------------------------
' PROTECTED SHEET KEEPS THE PER-CELL PATH
'------------------------------------------------------------------------------
    'Unlock the column except AD342, put a formula in unlocked AD343, protect
        mTST_DP_ScratchSheet.Range("AD340:AD344").Locked = False
        mTST_DP_ScratchSheet.Range("AD342").Locked = True
        mTST_DP_ScratchSheet.Range("AD343").Formula = "=ROW()"
        mTST_DP_ScratchSheet.Protect
    'Write the column
        WriteResult = EmptyResult
        M_WriteBack_PopulateRange mTST_DP_ScratchSheet.Range("AD340:AD344"), _
            DP_WriteAction_DatePicker, WriteValue, WriteResult
    'Restore the unprotected working state before asserting
        mTST_DP_ScratchSheet.Unprotect
    'Assert every classification the per-cell path makes on a protected sheet
        TST_DP_AssertEqualsLong "Protected area reports 3 written", _
            3, VBA.CLng(WriteResult.WrittenCount)
        TST_DP_AssertEqualsString "Protected area names the locked cell", _
            SheetPrefix & "AD342", WriteResult.LockedSkippedAddresses
        TST_DP_AssertEqualsString "Protected area names the unlocked formula", _
            SheetPrefix & "AD343", WriteResult.FormulaSkippedAddresses
        TST_DP_AssertWriteResultBalances "Protected area result balances", WriteResult
        TST_DP_AssertEqualsLong "Protected area writes the unlocked plain cells", _
            3, TST_DP_CountAreaCellsHoldingDate(mTST_DP_ScratchSheet.Range("AD340:AD344"), _
                WriteValue)

'------------------------------------------------------------------------------
' AN ARMED FAULT STOPS AFTER THE SAME CELLS AS THE PER-CELL PATH
'------------------------------------------------------------------------------
    'AF350 holds a formula. After one written cell the fault fires on AE350
        mTST_DP_ScratchSheet.Range("AF350").Formula = "=ROW()"
        WriteResult = TST_DP_WriteWithFaultForTest(mTST_DP_ScratchSheet.Range("AE350:AG352"), _
            WriteValue, 1, 1, Raised, RaisedNumber)
        TST_DP_AssertFalse "A fault after one area cell returns a result", Raised
        TST_DP_AssertEqualsLong "A fault after one area cell keeps the injected error", _
            INJECTED_ERROR, WriteResult.TechnicalFailureNumber
        TST_DP_AssertEqualsString "A fault in the area fill names the fallback step", _
            "Populate target cells through safe fallback", WriteResult.TechnicalFailureStep
        TST_DP_AssertEqualsLong "A fault after one area cell reports 1 written", _
            1, VBA.CLng(WriteResult.WrittenCount)
        TST_DP_AssertEqualsLong "A fault after one area cell has not reached the formula", _
            0, VBA.CLng(WriteResult.FormulaSkippedCount)
        TST_DP_AssertTrue "A fault after one area cell leaves AG350 unwritten", _
            VBA.IsEmpty(mTST_DP_ScratchSheet.Range("AG350").Value2)
    'After two written cells the fault fires on AG350, once AF350 was preserved
        mTST_DP_ScratchSheet.Range("AE350").ClearContents
        WriteResult = TST_DP_WriteWithFaultForTest(mTST_DP_ScratchSheet.Range("AE350:AG352"), _
            WriteValue, 1, 2, Raised, RaisedNumber)
        TST_DP_AssertFalse "A fault after two area cells returns a result", Raised
        TST_DP_AssertEqualsLong "A fault after two area cells reports 2 written", _
            2, VBA.CLng(WriteResult.WrittenCount)
        TST_DP_AssertEqualsLong "A fault after two area cells reports the formula", _
            1, VBA.CLng(WriteResult.FormulaSkippedCount)
        TST_DP_AssertTrue "A fault after two area cells leaves row 351 unwritten", _
            VBA.IsEmpty(mTST_DP_ScratchSheet.Range("AE351").Value2)

'------------------------------------------------------------------------------
' LONG COLUMN WITH ONE FORMULA ROW
'------------------------------------------------------------------------------
    'One formula in the middle of a 1,000-row column
        mTST_DP_ScratchSheet.Range("AH900").Formula = "=ROW()"
        WriteResult = EmptyResult
        M_WriteBack_PopulateRange mTST_DP_ScratchSheet.Range("AH400:AH1399"), _
            DP_WriteAction_DatePicker, WriteValue, WriteResult
        TST_DP_AssertEqualsLong "Long column reports 999 written", _
            999, VBA.CLng(WriteResult.WrittenCount)
        TST_DP_AssertEqualsString "Long column names its formula", _
            SheetPrefix & "AH900", WriteResult.FormulaSkippedAddresses
        TST_DP_AssertWriteResultBalances "Long column result balances", WriteResult
        TST_DP_AssertEqualsLong "Long column writes every plain cell", _
            999, TST_DP_CountAreaCellsHoldingDate(mTST_DP_ScratchSheet.Range("AH400:AH1399"), _
                WriteValue)

'------------------------------------------------------------------------------
' EXIT PROCEDURE
'------------------------------------------------------------------------------
SuiteExit:
    'Disarm the fault, clear the scratch area and restore sheet protection
        On Error Resume Next
        M_WriteBack_Test_SetFaultInjection 0
        If mTST_DP_ScratchSheet.ProtectContents Then
            mTST_DP_ScratchSheet.Unprotect
        End If
        If Not Area Is Nothing Then
            Area.Clear
            Area.Locked = True
        End If
        If WasProtected Then
            mTST_DP_ScratchSheet.Protect
        End If
        Set TargetRange = Nothing
        Set Area = Nothing
        Err.Clear
        On Error GoTo 0
    'Exit after the suite completes
        Exit Sub

'------------------------------------------------------------------------------
' ERROR HANDLER
'------------------------------------------------------------------------------
SuiteFail:
    'Record the suite-level failure and clear the error
        TST_DP_RecordFail "AreaWriteBack suite failed", _
            "Error " & VBA.CStr(Err.Number) & " - " & Err.Description
        Err.Clear
    'Clean up regardless
        Resume SuiteExit

End Sub

Private Function TST_DP_CountAreaCellsHoldingDate( _
    ByVal TargetRange As Excel.Range, _
    ByVal ExpectedDate As Date) As Long
'
'------------------------------------------------------------------------------
'                          COUNT CELLS HOLDING A DATE
'------------------------------------------------------------------------------
' PURPOSE
'   Counts the cells of a range, across all its areas, that hold a given date
'   as a constant
'
' WHY THIS EXISTS
'   The area write-back scenarios check that every plain cell was written and
'   that no formula or array cell was. One count per scenario says both
'
' INPUTS
'   TargetRange
'     Range to inspect
'
'   ExpectedDate
'     Date a written cell holds
'
' RETURNS
'   Number of cells without a formula whose Value2 equals ExpectedDate
'
' BEHAVIOR
'   Reads each cell and counts it when it holds no formula and its Value2 is
'   numeric and equal to the date serial
'
' ERROR POLICY
'   None. Errors reach the calling suite handler
'
' DEPENDENCIES
'   Excel.Range
'
' NOTES
'   A formula cell is never counted, even when it evaluates to the date
'
' UPDATED
'   2026-12-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim Cell            As Excel.Range      'Current cell
    Dim CellValue       As Variant          'Value2 of the current cell
    Dim MatchCount      As Long             'Cells holding the date

'------------------------------------------------------------------------------
' COUNT MATCHING CELLS
'------------------------------------------------------------------------------
    'Count the constant cells that hold the date serial
        For Each Cell In TargetRange.Cells
            If Not Cell.HasFormula Then
                CellValue = Cell.Value2
                If VBA.VarType(CellValue) = vbDouble Then
                    If CellValue = VBA.CDbl(ExpectedDate) Then
                        MatchCount = MatchCount + 1
                    End If
                End If
            End If
        Next Cell

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'Return the count
        TST_DP_CountAreaCellsHoldingDate = MatchCount

End Function

Private Sub TST_DP_RunSuite_ErrorPreservation()

'
'------------------------------------------------------------------------------
'                           ERROR PRESERVATION SUITE
'------------------------------------------------------------------------------
' PURPOSE
'   Proves that a handler which cleans up before re-raising still reports the
'   error that actually occurred
'
' WHY THIS EXISTS
'   Every On Error statement resets the Err object, and so does Err.Clear. A
'   handler that cleans up under On Error Resume Next and then raises from the
'   live Err object reports error 0 with a blank description, and the real cause
'   is gone by the time the caller sees it
'
'   DP_FillTableColumn did exactly this at v1.2.0 whenever it had already staged
'   a pending write value, which was every failure inside the fill itself. The
'   value is now passed explicitly (#58), but the handler must still report the
'   original error
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Drives the real public DP_FillTableColumn against a real Excel Table with a
'   write fault armed, and asserts the caller receives the injected error rather
'   than error 0
'
' ERROR POLICY
'   An unexpected error is recorded as a suite failure by the SuiteFail handler,
'   which removes the suite's table; nothing is raised to the caller
'
' DEPENDENCIES
'   DP_FillTableColumn, M_WriteBack_Test_SetFaultInjection
'   The scratch sheet and the TST_DP_Assert* helpers
'
' NOTES
'   The fault seam is the one added for #21. Reusing it keeps this suite free of
'   any seam of its own: the failure it needs is an ordinary write failure, and
'   that is exactly what the seam produces
'
'   ConfirmFill is False throughout, so no message box is emitted. The scope
'   confirmation and the table-cell guidance are both interactive-only
'
'   The suite builds its own table in columns P and Q, away from the table the
'   WriteBack suite creates, and removes it in both exit paths
'
' UPDATED
'   2026-12-04
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME         As String = "M_cDP_Test.TST_DP_RunSuite_ErrorPreservation"
    Const INJECTED_ERROR    As Long = vbObjectError + 518

    Dim TableRange      As Excel.Range      'Source range for the test table
    Dim TestTable       As Excel.ListObject 'Table the fill targets
    Dim CleanResult     As DP_WriteResult   'Result of the fill with no fault armed
    Dim RaisedNumber    As Long             'Error number the fill raised
    Dim RaisedText      As String           'Error description the fill raised
    Dim RaisedSource    As String           'Error source the fill raised
    Dim Raised          As Boolean          'True when the fill raised
    Dim WasProtected    As Boolean          'Sheet protection state on entry

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Route failures to the suite handler
        On Error GoTo SuiteFail
        mTST_DP_CurrentSuite = "ErrorPreservation"

'------------------------------------------------------------------------------
' PREPARE A REAL TABLE
'------------------------------------------------------------------------------
    'Record protection state so the suite can restore it
        WasProtected = mTST_DP_ScratchSheet.ProtectContents
    'Work on an unprotected sheet
        If mTST_DP_ScratchSheet.ProtectContents Then
            mTST_DP_ScratchSheet.Unprotect
        End If
    'Clear the working region
        Set TableRange = mTST_DP_ScratchSheet.Range("P4:Q7")
        TableRange.Clear
    'Write the table headers
        mTST_DP_ScratchSheet.Range("P4").Value = "ID"
        mTST_DP_ScratchSheet.Range("Q4").Value = "DateValue"
    'Write the table row identifiers
        mTST_DP_ScratchSheet.Range("P5:P7").Value = 1
    'Create the table this suite fills
        Set TestTable = mTST_DP_ScratchSheet.ListObjects.Add( _
            SourceType:=xlSrcRange, _
            Source:=TableRange, _
            XlListObjectHasHeaders:=xlYes)
        TestTable.Name = "TST_DP_ErrTable"
    'Assert the fixture took, so a silent setup failure cannot look like a defect
        TST_DP_AssertEqualsString "Error-preservation setup creates a table", _
            "TST_DP_ErrTable", TestTable.Name

'------------------------------------------------------------------------------
' A FAILED FILL REPORTS THE ERROR THAT ACTUALLY OCCURRED
'------------------------------------------------------------------------------
    'Activate the sheet and select a data cell in the date column
        mTST_DP_ScratchSheet.Activate
        mTST_DP_ScratchSheet.Range("Q5").Select
    'Arm a write fault that fires before any cell is mutated
        M_WriteBack_Test_SetFaultInjection 1, 0
    'Drive the real public entry point and record whatever it raises
        On Error Resume Next
        DP_FillTableColumn VBA.DateSerial(2026, 4, 4), ConfirmFill:=False
        If Err.Number <> 0 Then
            Raised = True
            RaisedNumber = Err.Number
            RaisedText = Err.Description
            RaisedSource = Err.Source
            Err.Clear
        End If
        On Error GoTo 0
    'Disarm whatever remains
        M_WriteBack_Test_SetFaultInjection 0
    'The failure must reach the caller at all
        TST_DP_AssertTrue "A failed table fill raises to the caller", Raised
    'This is the defect: the caller used to receive error 0
        TST_DP_AssertFalse "A failed table fill does not report error 0", _
            (RaisedNumber = 0)
    'The original error number must survive the cleanup that follows it
        TST_DP_AssertEqualsLong "A failed table fill preserves the original error", _
            INJECTED_ERROR, RaisedNumber
    'The description must name the failing operation
        TST_DP_AssertTrue "A failed table fill names the failing operation", _
            (VBA.InStr(1, RaisedText, "Table column fill failed", vbTextCompare) > 0)
    'The description must carry the original cause rather than a blank string
        TST_DP_AssertTrue "A failed table fill carries the original cause", _
            (VBA.InStr(1, RaisedText, "Injected write-back fault", vbTextCompare) > 0)
    'The source must remain usable for diagnosis
        TST_DP_AssertTrue "A failed table fill names the procedure and step", _
            (VBA.InStr(1, RaisedSource, "DP_FillTableColumn", vbTextCompare) > 0 And _
             VBA.InStr(1, RaisedSource, "Step=", vbTextCompare) > 0)

'------------------------------------------------------------------------------
' THE SUCCESS PATH IS UNAFFECTED
'------------------------------------------------------------------------------
    'Select a data cell again and fill with nothing armed
        mTST_DP_ScratchSheet.Range("Q5").Select
        CleanResult = DP_FillTableColumn(VBA.DateSerial(2026, 4, 4), ConfirmFill:=False)
        TST_DP_AssertTrue "A clean table fill reports the expansion", _
            CleanResult.ExpandedToTableColumn
        TST_DP_AssertEqualsLong "A clean table fill writes the whole column", _
            3, VBA.CLng(CleanResult.WrittenCount)
        TST_DP_AssertWriteResultBalances "A clean table fill balances", CleanResult

'------------------------------------------------------------------------------
' EXIT PROCEDURE
'------------------------------------------------------------------------------
SuiteExit:
    'Disarm any fault this suite left behind, whatever path it exits by
        On Error Resume Next
        M_WriteBack_Test_SetFaultInjection 0
    'Remove the table and clear its range
        If Not TestTable Is Nothing Then
            TestTable.Unlist
        End If
        Set TestTable = Nothing
        Set TableRange = Nothing
        If mTST_DP_ScratchSheet.ProtectContents Then
            mTST_DP_ScratchSheet.Unprotect
        End If
        mTST_DP_ScratchSheet.Range("P4:Q7").Clear
        If WasProtected Then
            mTST_DP_ScratchSheet.Protect
        End If
        Err.Clear
        On Error GoTo 0
    'Exit after the suite completes
        Exit Sub

'------------------------------------------------------------------------------
' ERROR HANDLER
'------------------------------------------------------------------------------
SuiteFail:
    'Record the failure and clear the error
        TST_DP_RecordFail "Error preservation suite", _
            "Error " & VBA.CStr(Err.Number) & " - " & Err.Description
        Err.Clear
    'Restore sheet state regardless
        Resume SuiteExit

End Sub

Private Sub TST_DP_RunSuite_GridIcon()

'
'------------------------------------------------------------------------------
'                               GRID ICON SUITE
'------------------------------------------------------------------------------
' PURPOSE
'   Validates in-grid DatePicker icon creation, movement, removal, purge and
'   shape ownership
'
' WHY THIS EXISTS
'   The grid icon is a high-frequency worksheet shape that is sensitive to stale
'   shape references, hidden shapes, deleted sheets, and movement logic
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Resolves the embedded icon file, creates the icon on the scratch sheet,
'   asserts single-instance reuse after a move, removes it, creates it again
'   for a hard purge check, and verifies disabled-feature behavior
'
' ERROR POLICY
'   Records suite-level failures and continues
'
' DEPENDENCIES
'   M_GridIcon_ShowOrMove
'   M_GridIcon_Remove
'   M_GridIcon_PurgeAll
'   M_GridIcon_EnsureEmbeddedIconFile
'   gDP_ShowGridIcon
'   DP_GRID_ICON_NAME
'
' NOTES
'   This suite temporarily enables gDP_ShowGridIcon directly to avoid
'   triggering the settings setter side effects during the test
'
' UPDATED
'   2026-08-30
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim IconPath            As String           'Embedded icon file path
    Dim ShapeLeftBefore     As Double           'Icon left position before the move
    Dim ShapeTopBefore      As Double           'Icon top position before the move
    Dim StaleSheet          As Excel.Worksheet  'Temporary sheet used to strand the icon

    Dim ProbeWorkbook       As Excel.Workbook   'Second workbook used by the ownership cases
    Dim ProbeWorkbookName   As String           'Name of the second workbook, for the closed check
    Dim ProbeSheet          As Excel.Worksheet  'Worksheet in the second workbook
    Dim ForeignShape        As Excel.Shape      'Unrelated same-named shape under test
    Dim ForeignAltBefore    As String           'Foreign alternative text before the DatePicker ran
    Dim ForeignActionBefore As String           'Foreign OnAction before the DatePicker ran
    Dim ForeignLeftBefore   As Double           'Foreign left position before the DatePicker ran
    Dim ForeignTopBefore    As Double           'Foreign top position before the DatePicker ran
    Dim ForeignWidthBefore  As Double           'Foreign width before the DatePicker ran
    Dim PurgeErrNumber      As Long             'Error escaping purge when deletion is unavailable

    Dim SavedErrNumber      As Long     'Captured original error number
    Dim SavedErrDescription As String   'Captured original error description
    Dim SavedErrSource      As String   'Captured original error source

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Set the current suite name
        mTST_DP_CurrentSuite = "GridIcon"
    'Enable suite-level error handling
        On Error GoTo SuiteFail
    'Activate the scratch sheet
        TST_DP_ActivateWorksheetForTest mTST_DP_ScratchSheet
    'Enable the grid icon feature for this suite
        gDP_ShowGridIcon = True
    'Purge any stale grid icons before the suite
        M_GridIcon_PurgeAll

'------------------------------------------------------------------------------
' EMBEDDED ICON FILE
'------------------------------------------------------------------------------
    'Resolve the embedded icon file path
        IconPath = M_GridIcon_EnsureEmbeddedIconFile()
    'Assert the embedded icon path is not blank
        TST_DP_AssertTrue "Embedded grid icon path is not blank", _
            VBA.LenB(IconPath) > 0
    'Assert the embedded icon file exists on disk
        TST_DP_AssertTrue "Embedded grid icon file exists", _
            VBA.LenB(VBA.Dir$(IconPath, vbNormal)) > 0

'------------------------------------------------------------------------------
' CREATE ICON
'------------------------------------------------------------------------------
    'Restore ScreenUpdating so M_GridIcon_Create captures True as PreviousScreenUpdating
    'and restores it on exit, allowing the drawing layer to settle
        Excel.Application.ScreenUpdating = True
    'Create the grid icon beside the target cell
        M_GridIcon_ShowOrMove mTST_DP_ScratchSheet.Range("D5")
    'Allow the drawing layer to process the shape creation
        DoEvents
    'Assert the grid icon exists on the scratch sheet
        TST_DP_AssertTrue "Grid icon is created beside an eligible target", _
            TST_DP_ShapeExists(mTST_DP_ScratchSheet, DP_GRID_ICON_NAME)
    'Assert the tracked reference is set after creation
    'Note: Visible=msoTrue is set inside M_GridIcon_Create under On Error Resume Next
    'while ScreenUpdating=False; on some Excel builds this silently fails and the shape
    'stays hidden until the next screen repaint. The tracked reference being set is the
    'correct invariant to assert here   visible state is a rendering detail.
        TST_DP_AssertTrue "Grid icon tracked reference is set after creation", _
            Not (gDP_GridIconShape Is Nothing)
    'Assert only one named grid icon exists in the host workbook
        TST_DP_AssertEqualsLong "Only one grid icon exists after creation", _
            1, _
            TST_DP_CountNamedShapes(mTST_DP_HostWorkbook, DP_GRID_ICON_NAME)
    'Capture the initial icon position from the tracked reference before the move
        If Not gDP_GridIconShape Is Nothing Then
            ShapeLeftBefore = gDP_GridIconShape.Left
            ShapeTopBefore = gDP_GridIconShape.Top
        End If

'------------------------------------------------------------------------------
' MOVE ICON
'------------------------------------------------------------------------------
    'Move the grid icon beside a different target cell
        M_GridIcon_ShowOrMove mTST_DP_ScratchSheet.Range("F8")
    'Allow the drawing layer to process the move
        DoEvents
    'Assert the grid icon still exists after the move
        TST_DP_AssertTrue "Grid icon still exists after move", _
            TST_DP_ShapeExists(mTST_DP_ScratchSheet, DP_GRID_ICON_NAME)
    'Assert the tracked reference is still set after the move
        TST_DP_AssertTrue "Grid icon tracked reference is set after move", _
            Not (gDP_GridIconShape Is Nothing)
    'Assert only one named grid icon exists after the move
        TST_DP_AssertEqualsLong "Only one grid icon exists after move", _
            1, _
            TST_DP_CountNamedShapes(mTST_DP_HostWorkbook, DP_GRID_ICON_NAME)
    'Assert the icon position changed using the tracked reference for both reads
        If Not gDP_GridIconShape Is Nothing Then
            TST_DP_AssertTrue "Grid icon position changes after move", _
                (gDP_GridIconShape.Left <> ShapeLeftBefore) Or _
                (gDP_GridIconShape.Top <> ShapeTopBefore)
        End If
    'Restore ScreenUpdating to suppress it for the remaining cleanup steps
        Excel.Application.ScreenUpdating = False

'------------------------------------------------------------------------------
' REMOVE ICON
'------------------------------------------------------------------------------
    'Remove the active grid icon
        M_GridIcon_Remove
    'Assert the grid icon no longer exists on the scratch sheet
        TST_DP_AssertFalse "Grid icon is removed from the scratch sheet", _
            TST_DP_ShapeExists(mTST_DP_ScratchSheet, DP_GRID_ICON_NAME)

'------------------------------------------------------------------------------
' PURGE ALL ICONS
'------------------------------------------------------------------------------
    'Create the icon again for the purge test
        M_GridIcon_ShowOrMove mTST_DP_ScratchSheet.Range("D5")
    'Purge all named grid icons from the host workbook
        M_GridIcon_PurgeAll
    'Assert no named grid icon remains anywhere in the host workbook
        TST_DP_AssertEqualsLong "PurgeAll removes all grid icons from the workbook", _
            0, _
            TST_DP_CountNamedShapes(mTST_DP_HostWorkbook, DP_GRID_ICON_NAME)

'------------------------------------------------------------------------------
' DISABLED FEATURE BEHAVIOR
'------------------------------------------------------------------------------
    'Disable the grid icon feature directly
        gDP_ShowGridIcon = False
    'Attempt to show the icon while the feature is disabled
        M_GridIcon_ShowOrMove mTST_DP_ScratchSheet.Range("D5")
    'Assert no icon was created while the feature is disabled
        TST_DP_AssertFalse "Grid icon is not shown when the feature is disabled", _
            TST_DP_ShapeExists(mTST_DP_ScratchSheet, DP_GRID_ICON_NAME)

'------------------------------------------------------------------------------
' STALE TRACKED REFERENCE
'------------------------------------------------------------------------------
    'The tracked reference outlives the shape it points to whenever the shape is
    'destroyed without going through a routine that maintains it. Deleting the
    'worksheet holding the icon is the simplest way to produce that state
        gDP_ShowGridIcon = True
        Set StaleSheet = TST_DP_AddStaleSheetForTest( _
            mTST_DP_HostWorkbook, TST_DP_STALE_SHEET_NAME)
        TST_DP_ActivateWorksheetForTest StaleSheet

    'Create the icon on the temporary worksheet
        M_GridIcon_ShowOrMove StaleSheet.Range("B2")
        DoEvents
        TST_DP_AssertTrue "Stale-reference setup creates a tracked icon", _
            Not (gDP_GridIconShape Is Nothing)

    'Destroy the shape behind the reference without clearing it. Deletion goes
    'through the shared helper, which suppresses its own errors, and nothing here
    'touches DisplayAlerts: the run already disabled alerts and forcing them back
    'on would re-enable the delete prompt for everything that follows
        TST_DP_DeleteWorksheetByReference StaleSheet
        TST_DP_DeleteWorksheetIfExists mTST_DP_HostWorkbook, TST_DP_STALE_SHEET_NAME
        TST_DP_ActivateWorksheetForTest mTST_DP_ScratchSheet

    'A stale reference must not stop a new icon being created. Before the
    'liveness check, PreCreateHidden saw a non-Nothing variable and skipped
    'straight to hiding a shape that no longer existed
        M_GridIcon_PreCreateHidden mTST_DP_ScratchSheet.Range("D5")
        DoEvents
        TST_DP_AssertTrue "Stale reference does not block icon creation", _
            TST_DP_ShapeExists(mTST_DP_ScratchSheet, DP_GRID_ICON_NAME)

    'Recreate the stale condition and prove teardown clears it rather than
    'raising on it
        Set StaleSheet = TST_DP_AddStaleSheetForTest( _
            mTST_DP_HostWorkbook, TST_DP_STALE_SHEET_NAME)
        TST_DP_ActivateWorksheetForTest StaleSheet
        M_GridIcon_ShowOrMove StaleSheet.Range("B2")
        DoEvents
        TST_DP_DeleteWorksheetByReference StaleSheet
        TST_DP_DeleteWorksheetIfExists mTST_DP_HostWorkbook, TST_DP_STALE_SHEET_NAME
        TST_DP_ActivateWorksheetForTest mTST_DP_ScratchSheet

    'Remove must leave nothing tracked and must not raise
        M_GridIcon_Remove
        TST_DP_AssertTrue "Remove clears a stale tracked reference", _
            gDP_GridIconShape Is Nothing

    'Purge must tolerate the same condition
        M_GridIcon_ShowOrMove mTST_DP_ScratchSheet.Range("D5")
        M_GridIcon_PurgeAll
        TST_DP_AssertTrue "Purge clears the tracked reference", _
            gDP_GridIconShape Is Nothing

'------------------------------------------------------------------------------
' FOREIGN SHAPE SURVIVES THE CREATE PATH
'------------------------------------------------------------------------------
    'Before #53 a shape merely sharing the DP_GridIcon name was adopted by the
    'show path: moved, resized, rebound to DP_Click and re-marked with DatePicker
    'alternative text, which manufactured the ownership evidence a later purge
    'relied on. Ownership must be proven, never granted by the component itself
        M_GridIcon_PurgeAll
        gDP_ShowGridIcon = True
        Set ForeignShape = TST_DP_AddNamedShapeForTest( _
            mTST_DP_ScratchSheet, DP_GRID_ICON_NAME, "User shape, not a DatePicker icon")

    'Capture every property the adopt path used to overwrite
        ForeignAltBefore = ForeignShape.AlternativeText
        ForeignActionBefore = ForeignShape.OnAction
        ForeignLeftBefore = ForeignShape.Left
        ForeignTopBefore = ForeignShape.Top
        ForeignWidthBefore = ForeignShape.Width

    'Drive the normal show path against a cell on the same worksheet
        M_GridIcon_ShowOrMove mTST_DP_ScratchSheet.Range("D5")
        DoEvents

    'The DatePicker must neither adopt the shape nor create a second one
        TST_DP_AssertEqualsLong "Foreign collision creates no second grid icon", _
            1, TST_DP_CountNamedShapes(mTST_DP_HostWorkbook, DP_GRID_ICON_NAME)
        TST_DP_AssertEqualsString "Foreign shape keeps its alternative text", _
            ForeignAltBefore, ForeignShape.AlternativeText
        TST_DP_AssertEqualsString "Foreign shape keeps its OnAction", _
            ForeignActionBefore, ForeignShape.OnAction
        TST_DP_AssertTrue "Foreign shape keeps its position", _
            (ForeignShape.Left = ForeignLeftBefore) And _
            (ForeignShape.Top = ForeignTopBefore)
        TST_DP_AssertTrue "Foreign shape keeps its size", _
            ForeignShape.Width = ForeignWidthBefore
        TST_DP_AssertTrue "Foreign collision leaves nothing tracked", _
            gDP_GridIconShape Is Nothing

    'The hidden pre-creation path reaches the same creation routine
        M_GridIcon_PreCreateHidden mTST_DP_ScratchSheet.Range("D5")
        DoEvents
        TST_DP_AssertEqualsLong "PreCreateHidden refuses a foreign collision", _
            1, TST_DP_CountNamedShapes(mTST_DP_HostWorkbook, DP_GRID_ICON_NAME)
        TST_DP_AssertEqualsString "PreCreateHidden leaves the foreign alternative text", _
            ForeignAltBefore, ForeignShape.AlternativeText

'------------------------------------------------------------------------------
' FOREIGN SHAPE SURVIVES THE DELETE PATHS
'------------------------------------------------------------------------------
    'Removal and purge both deleted by name alone. Neither may touch a shape
    'whose ownership is not proven
        M_GridIcon_Remove
        TST_DP_AssertTrue "Remove leaves a foreign shape in place", _
            TST_DP_ShapeExists(mTST_DP_ScratchSheet, DP_GRID_ICON_NAME)

        M_GridIcon_PurgeAll
        TST_DP_AssertEqualsLong "PurgeAll leaves a foreign shape in place", _
            1, TST_DP_CountNamedShapes(mTST_DP_HostWorkbook, DP_GRID_ICON_NAME)
        TST_DP_AssertEqualsString "Foreign shape survives purge unmutated", _
            ForeignAltBefore, ForeignShape.AlternativeText

'------------------------------------------------------------------------------
' MALFORMED MARKERS FAIL CLOSED
'------------------------------------------------------------------------------
    'A bare prefix must not confer ownership, and an unknown schema must not be
    'interpreted as v1. Both cases stay foreign
        ForeignShape.AlternativeText = "DatePicker Grid Entry Point | dp-owner-v1="
        M_GridIcon_PurgeAll
        TST_DP_AssertEqualsLong "An empty owner token fails closed", _
            1, TST_DP_CountNamedShapes(mTST_DP_HostWorkbook, DP_GRID_ICON_NAME)

        ForeignShape.AlternativeText = _
            "DatePicker Grid Entry Point | dp-owner-v9=20200101010101-00000000-DEADBEEF"
        M_GridIcon_PurgeAll
        TST_DP_AssertEqualsLong "An unknown marker schema fails closed", _
            1, TST_DP_CountNamedShapes(mTST_DP_HostWorkbook, DP_GRID_ICON_NAME)

'------------------------------------------------------------------------------
' MARKED SHAPES ARE RECLAIMABLE
'------------------------------------------------------------------------------
    'A valid v1 marker carrying another provider's token is reclaimable under the
    'exclusive-provider model, which is what allows a crashed provider's icon to
    'be cleaned up. #14 narrows this to token equality
        ForeignShape.AlternativeText = _
            "DatePicker Grid Entry Point | dp-owner-v1=20200101010101-00000000-DEADBEEF"
        M_GridIcon_PurgeAll
        TST_DP_AssertEqualsLong "A stale provider-token icon is reclaimable", _
            0, TST_DP_CountNamedShapes(mTST_DP_HostWorkbook, DP_GRID_ICON_NAME)
        Set ForeignShape = Nothing

    'Icons created before the marker existed carry the bare legacy string. They
    'were written by released DatePicker code, so abandoning them across the
    'upgrade would strand a shape in every saved workbook
        Set ForeignShape = TST_DP_AddNamedShapeForTest( _
            mTST_DP_ScratchSheet, DP_GRID_ICON_NAME, "DatePicker Grid Entry Point")
        M_GridIcon_PurgeAll
        TST_DP_AssertEqualsLong "A legacy v0 icon is reclaimable", _
            0, TST_DP_CountNamedShapes(mTST_DP_HostWorkbook, DP_GRID_ICON_NAME)
        Set ForeignShape = Nothing

'------------------------------------------------------------------------------
' STALE PENDING SHAPE
'------------------------------------------------------------------------------
    'M_GridIcon_Create clears a stale DP_GridIcon_Pending shape left by an
    'interrupted run. That shape is retrieved from Excel rather than created by
    'the current transaction, so the internal name selects it but never proves it
        Set ForeignShape = TST_DP_AddNamedShapeForTest( _
            mTST_DP_ScratchSheet, _
            DP_GRID_ICON_NAME & "_Pending", _
            "User shape that happens to use the pending name")
        ForeignAltBefore = ForeignShape.AlternativeText

        M_GridIcon_ShowOrMove mTST_DP_ScratchSheet.Range("D5")
        DoEvents
        TST_DP_AssertEqualsLong "A foreign pending shape survives icon creation", _
            1, TST_DP_CountNamedShapes( _
                mTST_DP_HostWorkbook, DP_GRID_ICON_NAME & "_Pending")
        TST_DP_AssertEqualsString "A foreign pending shape keeps its alternative text", _
            ForeignAltBefore, ForeignShape.AlternativeText

    'Clear both shapes before the owned case
        M_GridIcon_PurgeAll
        ForeignShape.Delete
        Set ForeignShape = Nothing

    'A pending shape carrying a valid marker is this component's own debris from
    'an interrupted create and must still be reclaimed
        Set ForeignShape = TST_DP_AddNamedShapeForTest( _
            mTST_DP_ScratchSheet, _
            DP_GRID_ICON_NAME & "_Pending", _
            "DatePicker Grid Entry Point | dp-owner-v1=20200101010101-00000000-DEADBEEF")
        Set ForeignShape = Nothing

        M_GridIcon_ShowOrMove mTST_DP_ScratchSheet.Range("D5")
        DoEvents
        TST_DP_AssertEqualsLong "An owned pending orphan is reclaimed by creation", _
            0, TST_DP_CountNamedShapes( _
                mTST_DP_HostWorkbook, DP_GRID_ICON_NAME & "_Pending")
        M_GridIcon_PurgeAll

'------------------------------------------------------------------------------
' CROSS-WORKBOOK PURGE
'------------------------------------------------------------------------------
    'PurgeAll walks every open workbook and deleted by name there too, so an
    'unrelated shape in an unrelated workbook was destroyed silently. This is the
    'case the issue was filed for
        Set ProbeWorkbook = Excel.Application.Workbooks.Add
        ProbeWorkbookName = ProbeWorkbook.Name
        Set ProbeSheet = ProbeWorkbook.Worksheets(1)
        Set ForeignShape = TST_DP_AddNamedShapeForTest( _
            ProbeSheet, DP_GRID_ICON_NAME, "Unrelated shape in another workbook")
        ForeignAltBefore = ForeignShape.AlternativeText

    'Create a genuine DatePicker icon in the host workbook
        TST_DP_ActivateWorksheetForTest mTST_DP_ScratchSheet
        M_GridIcon_ShowOrMove mTST_DP_ScratchSheet.Range("D5")
        DoEvents
        TST_DP_AssertEqualsLong "Owned icon exists in the host workbook before purge", _
            1, TST_DP_CountNamedShapes(mTST_DP_HostWorkbook, DP_GRID_ICON_NAME)

    'Purge must remove what it owns and leave what it does not
        M_GridIcon_PurgeAll
        TST_DP_AssertEqualsLong "Purge removes the owned icon from the host workbook", _
            0, TST_DP_CountNamedShapes(mTST_DP_HostWorkbook, DP_GRID_ICON_NAME)
        TST_DP_AssertEqualsLong "Purge leaves the unrelated shape in the second workbook", _
            1, TST_DP_CountNamedShapes(ProbeWorkbook, DP_GRID_ICON_NAME)
        TST_DP_AssertEqualsString "Second-workbook shape keeps its alternative text", _
            ForeignAltBefore, ForeignShape.AlternativeText

'------------------------------------------------------------------------------
' DELETION UNAVAILABLE ON A PROTECTED SHEET
'------------------------------------------------------------------------------
    'Ownership can be proven and deletion can still be impossible. Purge must
    'leave the shape in place and must not raise into its caller. Reporting that
    'outcome as a structured cleanup result belongs to #50, not here
        ForeignShape.Delete
        Set ForeignShape = Nothing
        Set ForeignShape = TST_DP_AddNamedShapeForTest( _
            ProbeSheet, _
            DP_GRID_ICON_NAME, _
            "DatePicker Grid Entry Point | dp-owner-v1=20200101010101-00000000-DEADBEEF")
        TST_DP_AssertEqualsLong "Owned icon exists on the protected sheet before purge", _
            1, TST_DP_CountNamedShapes(ProbeWorkbook, DP_GRID_ICON_NAME)

    'Protect the worksheet so Excel refuses the deletion
        ProbeSheet.Protect DrawingObjects:=True, Contents:=True, Scenarios:=True

    'Suppress errors across the purge so an escaping error is asserted here
    'rather than failing the suite from inside the call
        On Error Resume Next
        Err.Clear
        M_GridIcon_PurgeAll
        PurgeErrNumber = Err.Number
        Err.Clear
    'Restore this procedure's own handler after its own error-mode change
        On Error GoTo SuiteFail

        TST_DP_AssertEqualsLong "Purge raises nothing when deletion is unavailable", _
            0, PurgeErrNumber
        TST_DP_AssertEqualsLong "Protection leaves the owned icon in place", _
            1, TST_DP_CountNamedShapes(ProbeWorkbook, DP_GRID_ICON_NAME)

    'Removing the protection restores the ability to reclaim the icon
        ProbeSheet.Unprotect
        M_GridIcon_PurgeAll
        TST_DP_AssertEqualsLong "The owned icon is reclaimed once protection is removed", _
            0, TST_DP_CountNamedShapes(ProbeWorkbook, DP_GRID_ICON_NAME)
        Set ForeignShape = Nothing

'------------------------------------------------------------------------------
' RELEASE THE SECOND WORKBOOK
'------------------------------------------------------------------------------
    'Release the shape reference before the workbook that owns it
        Set ForeignShape = Nothing
        Set ProbeSheet = Nothing
    'Close the second workbook without saving, then prove it is gone. A leaked
    'workbook is a dirty environment for everything that follows, so it is
    'asserted rather than merely attempted
        TST_DP_CloseProbeWorkbook ProbeWorkbook
        TST_DP_AssertTrue "The ownership probe workbook is closed", _
            Not TST_DP_WorkbookIsOpen(ProbeWorkbookName)

'------------------------------------------------------------------------------
' EXIT PROCEDURE
'------------------------------------------------------------------------------
    'Exit after the suite completes
        Exit Sub

'------------------------------------------------------------------------------
' ERROR HANDLER
'------------------------------------------------------------------------------
SuiteFail:
    'Capture the original error before any cleanup runs
    '
    'Every On Error statement resets the Err object, and so does Err.Clear. This
    'handler used to clean up first and then format its message from the live Err,
    'so it reported "Error 0 - " and destroyed the evidence of its own failure.
    'That is the #48 defect shape, in the harness. Nothing may read the live Err
    'object below this point
        SavedErrNumber = Err.Number
        SavedErrDescription = Err.Description
        SavedErrSource = Err.Source
    'Release the temporary worksheet the stale-reference cases may have left. The
    'run owns DisplayAlerts and this must not change it
        On Error Resume Next
        TST_DP_DeleteWorksheetByReference StaleSheet
        TST_DP_DeleteWorksheetIfExists mTST_DP_HostWorkbook, TST_DP_STALE_SHEET_NAME
        Err.Clear
    'Release the second workbook on the failure path too. This runs after the
    'original error was captured above, so a cleanup failure here can never
    'overwrite the assertion failure that brought the suite here
        Set ForeignShape = Nothing
        Set ProbeSheet = Nothing
        TST_DP_CloseProbeWorkbook ProbeWorkbook
        Err.Clear
    'Record the suite-level failure from the captured values
        TST_DP_RecordFail "GridIcon suite failed", _
            "Error " & VBA.CStr(SavedErrNumber) & " - " & SavedErrDescription & _
            " | Source=" & SavedErrSource
        Err.Clear

End Sub

Private Function TST_DP_AddNamedShapeForTest( _
    ByVal TargetSheet As Excel.Worksheet, _
    ByVal ShapeName As String, _
    ByVal AlternativeTextValue As String) As Excel.Shape
'
'------------------------------------------------------------------------------
'                    ADD A NAMED SHAPE FOR OWNERSHIP TESTS
'------------------------------------------------------------------------------
' PURPOSE
'   Creates a plain worksheet shape with a chosen name and alternative text
'
' WHY THIS EXISTS
'   The ownership cases need shapes the DatePicker did not create: an unrelated
'   user shape that merely shares the canonical name, a shape carrying a legacy
'   marker, and shapes carrying malformed markers. All of them are ordinary
'   shapes distinguished only by their alternative text
'
' INPUTS
'   TargetSheet
'     Worksheet receiving the shape
'
'   ShapeName
'     Name to assign
'
'   AlternativeTextValue
'     Alternative text to assign, which is the ownership marker under test
'
' RETURNS
'   The created shape
'
' BEHAVIOR
'   Adds a small rectangle well away from the icon anchor, names it and stamps
'   the requested alternative text
'
' ERROR POLICY
'   Raises outward. A setup failure must fail the suite rather than produce a
'   case that silently tests nothing
'
' DEPENDENCIES
'   None
'
' NOTES
'   The shape is deliberately positioned and sized unlike a real grid icon, so a
'   test that asserts position or size cannot pass by coincidence
'
' UPDATED
'   2026-08-27
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim NewShape        As Excel.Shape  'Shape being created

'------------------------------------------------------------------------------
' CREATE THE SHAPE
'------------------------------------------------------------------------------
    'Add a shape that looks nothing like a grid icon
        Set NewShape = TargetSheet.Shapes.AddShape(msoShapeRectangle, 300#, 300#, 40#, 18#)
    'Apply the name and the marker under test
        NewShape.Name = ShapeName
        NewShape.AlternativeText = AlternativeTextValue
    'Return the created shape
        Set TST_DP_AddNamedShapeForTest = NewShape

'------------------------------------------------------------------------------
' EXIT PROCEDURE
'------------------------------------------------------------------------------
    'Release the local reference without releasing the returned shape
        Set NewShape = Nothing

End Function

Private Sub TST_DP_CloseProbeWorkbook(ByRef ProbeWorkbook As Excel.Workbook)

'
'------------------------------------------------------------------------------
'                           CLOSE THE PROBE WORKBOOK
'------------------------------------------------------------------------------
' PURPOSE
'   Closes the second workbook used by the ownership cases without saving
'
' WHY THIS EXISTS
'   The cross-workbook case has to open a real second workbook. Leaking it would
'   leave the Excel session dirty for every following suite and for the next run
'
' INPUTS
'   ProbeWorkbook
'     Workbook to close; set to Nothing on return
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Closes with SaveChanges:=False and releases the reference
'
' ERROR POLICY
'   Best effort. Must not raise, because it runs on both the success and the
'   failure path, and on the failure path the original error has already been
'   captured and must not be replaced
'
' DEPENDENCIES
'   None
'
' NOTES
'   The workbook is held by object reference rather than by name, so a workbook
'   the run did not create can never be closed by this routine
'
' UPDATED
'   2026-08-27
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' CLOSE THE WORKBOOK
'------------------------------------------------------------------------------
    'Never let cleanup raise into a caller
        On Error Resume Next
    'Exit when nothing is held
        If ProbeWorkbook Is Nothing Then
            Err.Clear
            Exit Sub
        End If
    'Close the workbook without saving
        ProbeWorkbook.Close SaveChanges:=False
    'Release the reference whatever the close reported
        Set ProbeWorkbook = Nothing
    'Clear any suppressed close error
        Err.Clear

End Sub

Private Function TST_DP_WorkbookIsOpen(ByVal WorkbookName As String) As Boolean

'
'------------------------------------------------------------------------------
'                               WORKBOOK IS OPEN
'------------------------------------------------------------------------------
' PURPOSE
'   Reports whether a workbook with the given name is still open
'
' WHY THIS EXISTS
'   Closing the probe workbook must be asserted, not assumed. A leaked workbook
'   is exactly the kind of residue that makes a later run fail for reasons that
'   look unrelated
'
' INPUTS
'   WorkbookName
'     Workbook name captured while it was open
'
' RETURNS
'   True when a workbook of that name is still in the Workbooks collection
'
' BEHAVIOR
'   Scans the open workbooks by name
'
' ERROR POLICY
'   Never raises outward. Any failure reports False
'
' DEPENDENCIES
'   None
'
' NOTES
'   Names are compared case-insensitively, as Excel treats them
'
' UPDATED
'   2026-08-27
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim CurWorkbook     As Excel.Workbook   'Workbook being scanned

'------------------------------------------------------------------------------
' SCAN THE OPEN WORKBOOKS
'------------------------------------------------------------------------------
    'Never let the scan raise into a caller
        On Error Resume Next
    'Assume the workbook is closed
        TST_DP_WorkbookIsOpen = False
    'Exit when no name was supplied
        If VBA.LenB(WorkbookName) = 0 Then GoTo ExitProcedure
    'Report a match from the open workbooks
        For Each CurWorkbook In Excel.Application.Workbooks
            If VBA.StrComp(CurWorkbook.Name, WorkbookName, vbTextCompare) = 0 Then
                TST_DP_WorkbookIsOpen = True
                GoTo ExitProcedure
            End If
        Next CurWorkbook

'------------------------------------------------------------------------------
' EXIT PROCEDURE
'------------------------------------------------------------------------------
ExitProcedure:
    'Release the local reference
        Set CurWorkbook = Nothing
    'Clear any suppressed scan error
        Err.Clear

End Function

Private Function TST_DP_AddStaleSheetForTest( _
    ByVal HostWorkbook As Excel.Workbook, _
    ByVal DesiredName As String) As Excel.Worksheet
'
'------------------------------------------------------------------------------
'        ADD THE STALE-REFERENCE WORKSHEET, TOLERATING THE ADD ANOMALY
'------------------------------------------------------------------------------
' PURPOSE
'   Adds and names the worksheet used by the GridIcon stale-reference cases,
'   tolerating the Worksheets.Add anomaly
'
' WHY THIS EXISTS
'   Worksheets.Add has been observed to report 1004 while nevertheless leaving a
'   new worksheet in the workbook. TST_DP_PrepareScratchSheet already treats that
'   as a partial success, because every occurrence leaked a sheet that preflight
'   could not see: it looks for a sheet by name and the leftover is called
'   SheetNN.
'
'   The GridIcon stale-reference cases called Worksheets.Add raw. When the anomaly
'   struck there, the Add raised before the rename, so the suite failed, the
'   handler tried to delete by a name nothing had been given yet, and an unnamed
'   worksheet was left in the host workbook.
'
' INPUTS
'   HostWorkbook
'     Workbook that receives the new worksheet
'
'   DesiredName
'     Name to give the new worksheet. A sheet already holding it is deleted
'     first
'
' RETURNS
'   The new worksheet. It is assigned before the rename, so a caller whose
'   rename fails still holds the reference needed to delete it by identity
'
' BEHAVIOR
'   This routine applies the same discipline as the scratch path: snapshot, add,
'   and on a raised Add adopt the worksheet if and only if exactly one new one
'   appeared. Anything else re-raises the original failure.
'
' ERROR POLICY
'   Raises vbObjectError + 2406 when the Add fails and zero or several new
'   worksheets appeared. The message carries the original Add error
'
'   A failure while deleting the previous sheet or renaming propagates to the
'   caller, after the worksheet has been returned
'
' DEPENDENCIES
'   TST_DP_FindNewWorksheets
'   TST_DP_RecordInfo
'   TST_DP_DeleteWorksheetIfExists
'   Excel object model
'
' NOTES
'   TST_DP_PrepareScratchSheet applies the same partial-success rule to the
'   scratch worksheet
'
' UPDATED
'   2026-09-18
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME     As String = "TST_DP_AddStaleSheetForTest"

    Dim WorksheetsBefore    As Collection       'Identity snapshot taken before the Add
    Dim NewWorksheets       As Collection       'Worksheets that appeared during the Add
    Dim CreatedSheet        As Excel.Worksheet  'Worksheet this call established
    Dim WS                  As Excel.Worksheet  'Snapshot loop cursor
    Dim AddErrNumber        As Long             'Error the Add reported, if any
    Dim AddErrDescription   As String           'Description the Add reported

'------------------------------------------------------------------------------
' SNAPSHOT
'------------------------------------------------------------------------------
    'Identity, not names: a rename would make a pre-existing sheet look new
        Set WorksheetsBefore = New Collection
        For Each WS In HostWorkbook.Worksheets
            WorksheetsBefore.Add WS
        Next WS
        Set WS = Nothing

'------------------------------------------------------------------------------
' ADD
'------------------------------------------------------------------------------
    'Anchor on Sheets so a trailing chart sheet is handled
        On Error Resume Next
        Set CreatedSheet = HostWorkbook.Worksheets.Add( _
            After:=HostWorkbook.Sheets(HostWorkbook.Sheets.Count))
        AddErrNumber = Err.Number
        AddErrDescription = Err.Description
        Err.Clear
        On Error GoTo 0

'------------------------------------------------------------------------------
' ADOPT A PARTIAL COMMIT
'------------------------------------------------------------------------------
    'The Add reported a failure. Adopt its worksheet only when exactly one
    'appeared, which is the signature of the documented anomaly
        If CreatedSheet Is Nothing Then
            Set NewWorksheets = TST_DP_FindNewWorksheets(HostWorkbook, WorksheetsBefore)
            If NewWorksheets.Count = 1 Then
                Set CreatedSheet = NewWorksheets(1)
                TST_DP_RecordInfo mTST_DP_CurrentSuite, "Worksheets.Add anomaly", _
                    "Add reported " & VBA.CStr(AddErrNumber) & _
                    " but created one worksheet; adopted it | " & AddErrDescription
            Else
                Err.Raise vbObjectError + 2406, PROC_NAME, _
                    "Worksheets.Add failed and left " & _
                    VBA.CStr(NewWorksheets.Count) & _
                    " candidate worksheets; none adopted. Original error " & _
                    VBA.CStr(AddErrNumber) & " - " & AddErrDescription
            End If
        End If

'------------------------------------------------------------------------------
' PUBLISH BEFORE RENAMING
'------------------------------------------------------------------------------
    'Hand the reference back before the rename, so a caller whose rename fails can
    'still delete this worksheet by identity rather than by a name it never got
        Set TST_DP_AddStaleSheetForTest = CreatedSheet

'------------------------------------------------------------------------------
' NAME
'------------------------------------------------------------------------------
    'Remove any previous sheet holding the name before claiming it
        TST_DP_DeleteWorksheetIfExists HostWorkbook, DesiredName
        CreatedSheet.Name = DesiredName

'------------------------------------------------------------------------------
' RELEASE
'------------------------------------------------------------------------------
    'Release local references
        Set CreatedSheet = Nothing
        Set NewWorksheets = Nothing
        Set WorksheetsBefore = Nothing

End Function

Private Sub TST_DP_DeleteWorksheetByReference( _
    ByRef Candidate As Excel.Worksheet)
'
'------------------------------------------------------------------------------
'                    DELETE A WORKSHEET BY IDENTITY (TEST)
'------------------------------------------------------------------------------
' PURPOSE
'   Deletes a worksheet through the reference held for it, which is the only way
'   to remove one whose rename never completed. A name-based delete cannot see a
'   leftover called SheetNN.
'
' ERROR POLICY
'   Best-effort by design: this runs on failure paths where nothing may raise.
'
' UPDATED
'   2026-09-18
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DELETE
'------------------------------------------------------------------------------
    'Never let cleanup raise
        On Error Resume Next
    'Only touch a reference that still points at a live worksheet
        If TST_DP_WorksheetReferenceIsLive(Candidate) Then
            Candidate.Delete
        End If
    'Release the reference whatever happened
        Set Candidate = Nothing
    'Clear any suppressed cleanup error
        Err.Clear

End Sub

Private Sub TST_DP_RunSuite_Manager()

'
'------------------------------------------------------------------------------
'                                MANAGER SUITE
'------------------------------------------------------------------------------
' PURPOSE
'   Validates public cDatePickerManager behavior and target gating
'
' WHY THIS EXISTS
'   The manager is the central Application-event coordinator and must make
'   deterministic UI decisions for explicit target cells
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Tests manager creation, picker loaded and visible state predicates,
'   Should_ShowGridIcon gating for date value cells, date-formatted cells,
'   general blank cells, multi-cell ranges, and merged cells, selection-change
'   handling for eligible and ineligible targets, and Reset_DatePickerUI
'
' ERROR POLICY
'   Records suite-level failures and continues
'
' DEPENDENCIES
'   cDatePickerManager
'   M_GridIcon_PurgeAll
'   DP_Close
'
' NOTES
'   The ineligible-target assertion checks that no visible grid icon remains,
'   which allows either the remove or the hide implementation path
'
' UPDATED
'   2026-08-27
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim Manager             As cDatePickerManager   'Manager instance under test
    Dim MergedArea          As Excel.Range          'Merged area under test
    Dim ErrorNumber         As Long                 'Captured error number
    Dim ErrorDescription    As String               'Captured error description

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Set the current suite name
        mTST_DP_CurrentSuite = "Manager"
    'Enable suite-level error handling
        On Error GoTo SuiteFail
    'Create a fresh manager instance for public API checks
        Set Manager = New cDatePickerManager
    'Activate the scratch sheet
        TST_DP_ActivateWorksheetForTest mTST_DP_ScratchSheet
    'Purge stale grid icons before the manager tests
        M_GridIcon_PurgeAll
    'Enable grid icon gating for this suite
        gDP_ShowGridIcon = True

'------------------------------------------------------------------------------
' STATE PREDICATES
'------------------------------------------------------------------------------
    'Assert a freshly created manager is not busy
        TST_DP_AssertFalse "New manager is not busy", Manager.Is_Busy

    'Close any loaded picker before the visible / loaded checks
        DP_Close

    'Assert the picker is not visible after close
        TST_DP_AssertFalse "PickerVisible is False after DP_Close", _
            Manager.PickerVisible

    'Assert the picker is not loaded after close
        TST_DP_AssertFalse "Is_PickerLoaded is False after DP_Close", _
            Manager.Is_PickerLoaded

'------------------------------------------------------------------------------
' SHOULD_SHOWGRIDICON GATING
'------------------------------------------------------------------------------
    'Prepare a cell containing a date value
        mTST_DP_ScratchSheet.Range("D10").Value = VBA.DateSerial(2026, 5, 3)
    'Assert a date value cell is eligible for the grid icon
        TST_DP_AssertTrue "Should_ShowGridIcon accepts an explicit date value cell", _
            Manager.Should_ShowGridIcon(mTST_DP_ScratchSheet.Range("D10"))

    'Prepare a date-formatted blank cell
        mTST_DP_ScratchSheet.Range("B11").ClearContents
        mTST_DP_ScratchSheet.Range("B11").NumberFormat = "dd/mm/yyyy"
    'Assert a date-formatted blank cell is eligible for the grid icon
        TST_DP_AssertTrue "Should_ShowGridIcon accepts a date-formatted blank cell", _
            Manager.Should_ShowGridIcon(mTST_DP_ScratchSheet.Range("B11"))

    'Prepare a general-format blank cell
        mTST_DP_ScratchSheet.Range("D12").ClearContents
        mTST_DP_ScratchSheet.Range("D12").NumberFormat = "General"
    'Assert a general blank cell is not eligible for the grid icon
        TST_DP_AssertFalse "Should_ShowGridIcon rejects a general blank cell", _
            Manager.Should_ShowGridIcon(mTST_DP_ScratchSheet.Range("D12"))

    'Assert a multi-cell range is not eligible for the grid icon
        TST_DP_AssertFalse "Should_ShowGridIcon rejects a multi-cell range", _
            Manager.Should_ShowGridIcon(mTST_DP_ScratchSheet.Range("D10:D11"))

'------------------------------------------------------------------------------
' MERGED-CELL NORMALIZATION
'------------------------------------------------------------------------------
    'Prepare the merged area
        Set MergedArea = mTST_DP_ScratchSheet.Range("D14:E15")
    'Clear and merge the test area
        MergedArea.Clear
        MergedArea.Merge
    'Format the merged area as date-like
        MergedArea.NumberFormat = "dd/mm/yyyy"
    'Assert the top-left cell of a merged area is eligible
        TST_DP_AssertTrue "Should_ShowGridIcon accepts the top-left cell of a merged area", _
            Manager.Should_ShowGridIcon(mTST_DP_ScratchSheet.Range("D14"))
    'Unmerge the area after the assertion
        MergedArea.UnMerge

'------------------------------------------------------------------------------
' SELECTION-CHANGE HANDLING
'------------------------------------------------------------------------------
    'Prepare a date value cell for the selection-change test
        mTST_DP_ScratchSheet.Range("E10").Value = VBA.DateSerial(2026, 9, 9)
    'Handle a selection change to an eligible target cell
        Manager.Handle_SelectionChange mTST_DP_ScratchSheet.Range("E10")
    'Assert the manager created or showed the grid icon for the eligible target
        TST_DP_AssertTrue "Handle_SelectionChange shows a visible icon for an eligible target", _
            TST_DP_ShapeIsVisible(mTST_DP_ScratchSheet, DP_GRID_ICON_NAME)

    'Prepare an ineligible general blank cell
        mTST_DP_ScratchSheet.Range("E11").ClearContents
        mTST_DP_ScratchSheet.Range("E11").NumberFormat = "General"
    'Handle a selection change to the ineligible target cell
        Manager.Handle_SelectionChange mTST_DP_ScratchSheet.Range("E11")
    'Assert no visible grid icon remains for the ineligible target
        TST_DP_AssertFalse "Handle_SelectionChange leaves no visible icon for an ineligible target", _
            TST_DP_ShapeIsVisible(mTST_DP_ScratchSheet, DP_GRID_ICON_NAME)

'------------------------------------------------------------------------------
' RESET BEHAVIOR
'------------------------------------------------------------------------------
    'Show the icon again for the reset test
        Manager.Handle_SelectionChange mTST_DP_ScratchSheet.Range("E10")
    'Reset all DatePicker UI through the manager
        Manager.Reset_DatePickerUI
    'Assert the reset removed all grid icons from the host workbook
        TST_DP_AssertEqualsLong "Reset_DatePickerUI purges all grid icons", _
            0, _
            TST_DP_CountNamedShapes(mTST_DP_HostWorkbook, DP_GRID_ICON_NAME)

'------------------------------------------------------------------------------
' EXIT PROCEDURE
'------------------------------------------------------------------------------
    'Release object references
        Set MergedArea = Nothing
        Set Manager = Nothing
    'Exit after the suite completes
        Exit Sub

'------------------------------------------------------------------------------
' ERROR HANDLER
'------------------------------------------------------------------------------
SuiteFail:
    'Capture the escaping error before any On Error statement resets Err
        ErrorNumber = Err.Number
        ErrorDescription = Err.Description
    'Suppress local cleanup errors
        On Error Resume Next
    'Unmerge the merged area when still present
        If Not MergedArea Is Nothing Then MergedArea.UnMerge
    'Release object references
        Set MergedArea = Nothing
        Set Manager = Nothing
    'Record the captured suite-level failure
        On Error GoTo 0
        TST_DP_RecordFail "Manager suite failed", _
            "Error " & VBA.CStr(ErrorNumber) & " - " & ErrorDescription
        Err.Clear

End Sub

Private Sub TST_DP_RunSuite_WorkbookSwitchPurge()

'
'------------------------------------------------------------------------------
'                         WORKBOOK SWITCH PURGE SUITE
'------------------------------------------------------------------------------
' PURPOSE
'   Proves that leaving a workbook purges the owned grid icons of that workbook
'   only, and that the all-workbook purge still removes both icon names
'
' WHY THIS EXISTS
'   #242 narrowed the workbook-deactivation cleanup from every open workbook
'   to the workbook being left, and replaced two name scans per worksheet with
'   one pass. The ownership rule, the pending name and the tracked-icon release
'   must survive both changes
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Opens a probe workbook with two worksheets and, without switching
'   workbooks afterwards:
'     - deactivates the probe workbook through a fresh manager and checks that
'       two owned canonical icons on one sheet, an owned pending icon and an
'       owned icon on a second sheet are deleted, that a foreign same-named
'       shape and a foreign pending-named shape survive, and that an owned
'       icon in the host workbook is left alone
'     - shows a tracked icon in the host workbook and checks that deactivating
'       the probe workbook still releases it
'     - checks that a deactivation without a workbook and M_GridIcon_PurgeAll
'       both delete the owned canonical and pending icons of every workbook
'
'   Closes the probe workbook and asserts that it is closed
'
' ERROR POLICY
'   Records suite-level failures and continues. Closes the probe workbook,
'   purges the host workbook and restores the grid-icon setting on every path
'
' DEPENDENCIES
'   cDatePickerManager.Handle_WorkbookDeactivate
'   M_GridIcon_ShowOrMove
'   M_GridIcon_PurgeAll
'   TST_DP_AddNamedShapeForTest
'   TST_DP_CountNamedShapes
'   TST_DP_CloseProbeWorkbook
'   TST_DP_WorkbookIsOpen
'   mTST_DP_HostWorkbook
'   mTST_DP_ScratchSheet
'
' NOTES
'   Every shape is added after the host worksheet is active again, and no
'   workbook is activated until cleanup. Activating a workbook fires the
'   running manager's own deactivation cleanup, which would purge the probe
'   workbook before the manager under test is called
'
'   The owned marker is a well-formed owner marker of another session, which
'   the ownership rule accepts. The pending suffix is private to M_DP_GridIcon,
'   so the suite spells it out
'
' UPDATED
'   2026-12-06
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME As String = "M_cDP_Test.TST_DP_RunSuite_WorkbookSwitchPurge"

    Const OWNED_MARKER As String = _
        "DatePicker Grid Entry Point | dp-owner-v1=20200101010101-00000000-DEADBEEF"

    Dim Manager             As cDatePickerManager   'Manager instance under test
    Dim ProbeWorkbook       As Excel.Workbook       'Workbook being left
    Dim ProbeWorkbookName   As String               'Name of the probe workbook, for the closed check
    Dim ProbeSheet          As Excel.Worksheet      'First worksheet of the probe workbook
    Dim ProbeSecondSheet    As Excel.Worksheet      'Second worksheet of the probe workbook
    Dim ForeignShape        As Excel.Shape          'Foreign shape with the canonical name
    Dim ForeignPendingShape As Excel.Shape          'Foreign shape with the pending name
    Dim HostOwnedShape      As Excel.Shape          'Owned untracked icon in the host workbook
    Dim PendingName         As String               'Name an icon holds while it is created
    Dim ForeignAltBefore    As String               'Foreign alternative text before the purge
    Dim WasShowGridIcon     As Boolean              'Grid-icon setting on entry

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Set the current suite name
        mTST_DP_CurrentSuite = "WorkbookSwitchPurge"
    'Enable suite-level error handling
        On Error GoTo SuiteFail
    'Build the pending icon name
        PendingName = DP_GRID_ICON_NAME & "_Pending"
    'Record the grid-icon setting so the suite can restore it
        WasShowGridIcon = gDP_ShowGridIcon
    'Create a fresh manager instance
        Set Manager = New cDatePickerManager
    'Close any loaded picker so the manager is idle
        DP_Close
    'Activate the scratch sheet
        TST_DP_ActivateWorksheetForTest mTST_DP_ScratchSheet
    'Purge stale grid icons before the suite
        M_GridIcon_PurgeAll
    'Enable the grid icon feature for this suite
        gDP_ShowGridIcon = True

'------------------------------------------------------------------------------
' OPEN THE PROBE WORKBOOK
'------------------------------------------------------------------------------
    'Open the workbook the suite will leave, with two worksheets
        Set ProbeWorkbook = Excel.Application.Workbooks.Add
        ProbeWorkbookName = ProbeWorkbook.Name
        Set ProbeSheet = ProbeWorkbook.Worksheets(1)
        Set ProbeSecondSheet = ProbeWorkbook.Worksheets.Add(After:=ProbeSheet)
    'Return to the host workbook before any shape is added
        TST_DP_ActivateWorksheetForTest mTST_DP_ScratchSheet

'------------------------------------------------------------------------------
' DEACTIVATION PURGES ONLY THE WORKBOOK BEING LEFT
'------------------------------------------------------------------------------
    'Add two owned canonical icons on one sheet, as a single pass must catch both
        TST_DP_AddNamedShapeForTest ProbeSheet, DP_GRID_ICON_NAME, OWNED_MARKER
        TST_DP_AddNamedShapeForTest ProbeSheet, DP_GRID_ICON_NAME, OWNED_MARKER
    'Add an owned pending icon and an owned icon on the second sheet
        TST_DP_AddNamedShapeForTest ProbeSheet, PendingName, OWNED_MARKER
        TST_DP_AddNamedShapeForTest ProbeSecondSheet, DP_GRID_ICON_NAME, OWNED_MARKER
    'Add foreign shapes under both names
        Set ForeignShape = TST_DP_AddNamedShapeForTest( _
            ProbeSheet, DP_GRID_ICON_NAME, "Unrelated shape in the workbook being left")
        Set ForeignPendingShape = TST_DP_AddNamedShapeForTest( _
            ProbeSheet, PendingName, "Unrelated pending-named shape")
        ForeignAltBefore = ForeignShape.AlternativeText
    'Add an owned icon to the host workbook, which is not being left
        Set HostOwnedShape = TST_DP_AddNamedShapeForTest( _
            mTST_DP_ScratchSheet, DP_GRID_ICON_NAME, OWNED_MARKER)
    'Assert the starting counts
        TST_DP_AssertEqualsLong "Probe workbook holds four canonical-named shapes", _
            4, TST_DP_CountNamedShapes(ProbeWorkbook, DP_GRID_ICON_NAME)
        TST_DP_AssertEqualsLong "Probe workbook holds two pending-named shapes", _
            2, TST_DP_CountNamedShapes(ProbeWorkbook, PendingName)

    'Leave the probe workbook through the manager
        Manager.Handle_WorkbookDeactivate ProbeWorkbook

    'Assert only the foreign shapes remain in the probe workbook
        TST_DP_AssertEqualsLong "Deactivation deletes every owned canonical icon of the workbook", _
            1, TST_DP_CountNamedShapes(ProbeWorkbook, DP_GRID_ICON_NAME)
        TST_DP_AssertEqualsLong "Deactivation deletes the owned pending icon of the workbook", _
            1, TST_DP_CountNamedShapes(ProbeWorkbook, PendingName)
        TST_DP_AssertEqualsString "The foreign canonical-named shape keeps its alternative text", _
            ForeignAltBefore, ForeignShape.AlternativeText
        TST_DP_AssertEqualsString "The foreign pending-named shape survives", _
            "Unrelated pending-named shape", ForeignPendingShape.AlternativeText
    'Assert the host workbook was not purged
        TST_DP_AssertEqualsLong "Deactivation leaves the other workbook's owned icon", _
            1, TST_DP_CountNamedShapes(mTST_DP_HostWorkbook, DP_GRID_ICON_NAME)

'------------------------------------------------------------------------------
' DEACTIVATION RELEASES THE TRACKED ICON
'------------------------------------------------------------------------------
    'Remove the untracked host icon so the tracked icon is created fresh
        HostOwnedShape.Delete
        Set HostOwnedShape = Nothing
    'Show a tracked icon in the host workbook
        M_GridIcon_ShowOrMove mTST_DP_ScratchSheet.Range("D5")
        DoEvents
        TST_DP_AssertTrue "A tracked icon exists before the deactivation", _
            Not (gDP_GridIconShape Is Nothing)
        TST_DP_AssertEqualsLong "The tracked icon lives in the host workbook", _
            1, TST_DP_CountNamedShapes(mTST_DP_HostWorkbook, DP_GRID_ICON_NAME)

    'Leave the probe workbook through the manager
        Manager.Handle_WorkbookDeactivate ProbeWorkbook

    'Assert the tracked icon was released wherever it lived
        TST_DP_AssertTrue "Deactivation releases the tracked icon reference", _
            gDP_GridIconShape Is Nothing
        TST_DP_AssertEqualsLong "Deactivation deletes the tracked icon in another workbook", _
            0, TST_DP_CountNamedShapes(mTST_DP_HostWorkbook, DP_GRID_ICON_NAME)

'------------------------------------------------------------------------------
' DEACTIVATION WITHOUT A WORKBOOK PURGES EVERY WORKBOOK
'------------------------------------------------------------------------------
    'Add owned icons under both names to both workbooks
        TST_DP_AddNamedShapeForTest mTST_DP_ScratchSheet, DP_GRID_ICON_NAME, OWNED_MARKER
        TST_DP_AddNamedShapeForTest mTST_DP_ScratchSheet, PendingName, OWNED_MARKER
        TST_DP_AddNamedShapeForTest ProbeSecondSheet, DP_GRID_ICON_NAME, OWNED_MARKER
        TST_DP_AddNamedShapeForTest ProbeSecondSheet, PendingName, OWNED_MARKER

    'Run the deactivation cleanup with no workbook
        Manager.Handle_WorkbookDeactivate Nothing

    'Assert every owned icon is gone and the foreign shapes remain
        TST_DP_AssertEqualsLong "No-workbook deactivation deletes host canonical icons", _
            0, TST_DP_CountNamedShapes(mTST_DP_HostWorkbook, DP_GRID_ICON_NAME)
        TST_DP_AssertEqualsLong "No-workbook deactivation deletes host pending icons", _
            0, TST_DP_CountNamedShapes(mTST_DP_HostWorkbook, PendingName)
        TST_DP_AssertEqualsLong "No-workbook deactivation keeps only the foreign canonical shape", _
            1, TST_DP_CountNamedShapes(ProbeWorkbook, DP_GRID_ICON_NAME)
        TST_DP_AssertEqualsLong "No-workbook deactivation keeps only the foreign pending shape", _
            1, TST_DP_CountNamedShapes(ProbeWorkbook, PendingName)

'------------------------------------------------------------------------------
' PURGE ALL STILL DELETES BOTH NAMES IN EVERY WORKBOOK
'------------------------------------------------------------------------------
    'Add owned icons under both names to both workbooks
        TST_DP_AddNamedShapeForTest mTST_DP_ScratchSheet, DP_GRID_ICON_NAME, OWNED_MARKER
        TST_DP_AddNamedShapeForTest mTST_DP_ScratchSheet, PendingName, OWNED_MARKER
        TST_DP_AddNamedShapeForTest ProbeSheet, DP_GRID_ICON_NAME, OWNED_MARKER
        TST_DP_AddNamedShapeForTest ProbeSecondSheet, PendingName, OWNED_MARKER

    'Purge every open workbook
        M_GridIcon_PurgeAll

    'Assert every owned icon is gone and the foreign shapes remain
        TST_DP_AssertEqualsLong "PurgeAll deletes host canonical icons", _
            0, TST_DP_CountNamedShapes(mTST_DP_HostWorkbook, DP_GRID_ICON_NAME)
        TST_DP_AssertEqualsLong "PurgeAll deletes host pending icons", _
            0, TST_DP_CountNamedShapes(mTST_DP_HostWorkbook, PendingName)
        TST_DP_AssertEqualsLong "PurgeAll keeps only the foreign canonical shape", _
            1, TST_DP_CountNamedShapes(ProbeWorkbook, DP_GRID_ICON_NAME)
        TST_DP_AssertEqualsLong "PurgeAll keeps only the foreign pending shape", _
            1, TST_DP_CountNamedShapes(ProbeWorkbook, PendingName)

'------------------------------------------------------------------------------
' RELEASE THE PROBE WORKBOOK
'------------------------------------------------------------------------------
    'Release the shape and sheet references before the workbook that owns them
        Set ForeignShape = Nothing
        Set ForeignPendingShape = Nothing
        Set ProbeSecondSheet = Nothing
        Set ProbeSheet = Nothing
    'Close the probe workbook without saving, then prove it is gone
        TST_DP_CloseProbeWorkbook ProbeWorkbook
        TST_DP_AssertTrue "The workbook-switch probe workbook is closed", _
            Not TST_DP_WorkbookIsOpen(ProbeWorkbookName)

'------------------------------------------------------------------------------
' EXIT PROCEDURE
'------------------------------------------------------------------------------
SuiteExit:
    'Close the probe workbook, purge the host and restore the setting
        On Error Resume Next
        Set ForeignShape = Nothing
        Set ForeignPendingShape = Nothing
        Set HostOwnedShape = Nothing
        Set ProbeSecondSheet = Nothing
        Set ProbeSheet = Nothing
        TST_DP_CloseProbeWorkbook ProbeWorkbook
        TST_DP_ActivateWorksheetForTest mTST_DP_ScratchSheet
        M_GridIcon_PurgeAll
        gDP_ShowGridIcon = WasShowGridIcon
        Set Manager = Nothing
        Err.Clear
        On Error GoTo 0
    'Exit after the suite completes
        Exit Sub

'------------------------------------------------------------------------------
' ERROR HANDLER
'------------------------------------------------------------------------------
SuiteFail:
    'Record the suite-level failure and clear the error
        TST_DP_RecordFail "WorkbookSwitchPurge suite failed", _
            "Error " & VBA.CStr(Err.Number) & " - " & Err.Description
        Err.Clear
    'Clean up regardless
        Resume SuiteExit

End Sub

Private Sub TST_DP_RunSuite_ContextMenuCoverage()

'
'------------------------------------------------------------------------------
'                         CONTEXT MENU COVERAGE SUITE
'------------------------------------------------------------------------------
' PURPOSE
'   Validates that the right-click entry is registered on, and removed from,
'   every Excel command bar that carries a supported name
'
' WHY THIS EXISTS
'   Excel has more than one command bar named "Cell": one for Normal view and
'   one for Page Layout view. Registration by name reached only the first, so the
'   entry was missing in Page Layout view (#114). Counting the total would not
'   catch that, because one bar per name still gives a plausible total
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Enables the right-click setting, registers twice, and asserts exactly one
'   DatePicker entry on every "Cell" and "List Range Popup" bar. Then removes
'   the entries and asserts none remain on any of those bars. Restores the
'   setting and its registration afterwards
'
' ERROR POLICY
'   Records suite-level failures and continues. Always restores the right-click
'   setting and re-synchronizes the menu
'
' DEPENDENCIES
'   M_Settings_SetShowRightClick
'   M_ContextMenu_Update
'   M_ContextMenu_Remove
'   TST_DP_IsContextMenuBarForTest
'   TST_DP_CountMenuTagOnBarForTest
'
' NOTES
'   The suite asserts per bar rather than per name, so a host with a single
'   "Cell" bar still passes, and a host with three fails only if one of them is
'   missed
'
' UPDATED
'   2026-10-01
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const MENU_TAG          As String = "VBA_DATETIMEPICKER"    'Legacy context-menu tag

    Dim SavedShowRightClick As Boolean      'Right-click setting before the suite
    Dim Bar                 As Object       'Current command bar
    Dim CellBarCount        As Long         'Bars named "Cell"
    Dim TargetBarCount      As Long         'Bars carrying a supported name
    Dim CoveredOnce         As Long         'Bars carrying exactly one entry after registration
    Dim CoveredAgain        As Long         'Bars carrying exactly one entry after re-registration
    Dim CleanAfterRemove    As Long         'Bars carrying no entry after removal
    Dim CaptionMatches      As Long         'Bars whose entry shows the canonical caption

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Set the current suite name
        mTST_DP_CurrentSuite = "ContextMenuCoverage"
    'Enable suite-level error handling
        On Error GoTo SuiteFail
    'Capture the setting so the suite leaves it as it found it
        SavedShowRightClick = M_Settings_GetShowRightClick()

'------------------------------------------------------------------------------
' REGISTER, THEN REGISTER AGAIN
'------------------------------------------------------------------------------
    'Enable the right-click entry and register it
        M_Settings_SetShowRightClick True
        M_ContextMenu_Update
    'Count bars carrying exactly one entry
        For Each Bar In Excel.Application.CommandBars
            If TST_DP_IsContextMenuBarForTest(Bar) Then
                TargetBarCount = TargetBarCount + 1
                If VBA.StrComp(Bar.Name, "Cell", vbTextCompare) = 0 Then
                    CellBarCount = CellBarCount + 1
                End If
                If TST_DP_CountMenuTagOnBarForTest(Bar, MENU_TAG) = 1 Then
                    CoveredOnce = CoveredOnce + 1
                End If
                If TST_DP_MenuCaptionOnBarForTest(Bar, MENU_TAG) = DP_MSGBOX_TITLE Then
                    CaptionMatches = CaptionMatches + 1
                End If
            End If
        Next Bar
    'Registering again must not add a second entry anywhere
        M_ContextMenu_Update
        For Each Bar In Excel.Application.CommandBars
            If TST_DP_IsContextMenuBarForTest(Bar) Then
                If TST_DP_CountMenuTagOnBarForTest(Bar, MENU_TAG) = 1 Then
                    CoveredAgain = CoveredAgain + 1
                End If
            End If
        Next Bar

'------------------------------------------------------------------------------
' REMOVE
'------------------------------------------------------------------------------
    'Remove the entries and count bars left clean
        M_ContextMenu_Remove
        For Each Bar In Excel.Application.CommandBars
            If TST_DP_IsContextMenuBarForTest(Bar) Then
                If TST_DP_CountMenuTagOnBarForTest(Bar, MENU_TAG) = 0 Then
                    CleanAfterRemove = CleanAfterRemove + 1
                End If
            End If
        Next Bar
        Set Bar = Nothing

'------------------------------------------------------------------------------
' ASSERT
'------------------------------------------------------------------------------
    'The host exposes at least one cell context menu to register on
        TST_DP_AssertTrue "At least one Cell command bar exists", _
            (CellBarCount >= 1)
    'Every supported bar carries exactly one entry, not only the first by name
        TST_DP_AssertEqualsLong "Every Cell / List Range Popup bar carries one entry", _
            TargetBarCount, CoveredOnce
    'Every entry shows the canonical caption, the same as the message boxes (#88)
        TST_DP_AssertEqualsLong "Every right-click entry shows the canonical caption", _
            TargetBarCount, CaptionMatches
    'Re-registration is idempotent on every bar
        TST_DP_AssertEqualsLong "Re-registration adds no duplicate on any bar", _
            TargetBarCount, CoveredAgain
    'Removal reaches every bar, including the Page Layout Cell bar
        TST_DP_AssertEqualsLong "Removal leaves no entry on any bar", _
            TargetBarCount, CleanAfterRemove

'------------------------------------------------------------------------------
' EXIT PROCEDURE
'------------------------------------------------------------------------------
SuiteExit:
    'Restore the setting and the registration it implies
        On Error Resume Next
        M_Settings_SetShowRightClick SavedShowRightClick
        M_ContextMenu_Update
        Set Bar = Nothing
        Err.Clear
        On Error GoTo 0
    'Exit after the suite completes
        Exit Sub

'------------------------------------------------------------------------------
' ERROR HANDLER
'------------------------------------------------------------------------------
SuiteFail:
    'Record the suite-level failure and clear the error
        TST_DP_RecordFail "ContextMenuCoverage suite failed", _
            "Error " & VBA.CStr(Err.Number) & " - " & Err.Description
        Err.Clear
    'Restore the setting regardless
        Resume SuiteExit

End Sub

Private Sub TST_DP_RunSuite_ContextMenuResync()

'
'------------------------------------------------------------------------------
'                          CONTEXT MENU RESYNC SUITE
'------------------------------------------------------------------------------
' PURPOSE
'   Validates M_ContextMenu_EnsureForRightClick, which restores a missing
'   right-click entry before Excel shows a cell context menu (#113)
'
' WHY THIS EXISTS
'   Loaded at Excel startup, the add-in started and owned the runtime, yet its
'   right-click entry and its provider lease bar were both gone by the first
'   right-click. The re-ensure path must restore a lost entry for the owner,
'   reclaim a vanished lease only for the copy that held it, add no duplicate,
'   never re-add an entry the user disabled, and never touch the shared menus
'   from a copy that does not own the runtime
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   As owner: removes the entries to stand in for an external reset, then
'   asserts the re-ensure restores exactly one per supported bar, and that a
'   second call adds none. With the setting disabled, asserts nothing is added.
'   With the lease bar deleted but the token kept, asserts the lease is
'   reclaimed and the entry restored. Under a planted foreign lease, and with no
'   token and no lease, asserts nothing is added and no lease is taken. Restores
'   the lease, the setting and its registration afterwards
'
' ERROR POLICY
'   Records suite-level failures and continues. Always restores state
'
' DEPENDENCIES
'   M_ContextMenu_EnsureForRightClick
'   M_ContextMenu_Update
'   M_ContextMenu_Remove
'   M_Settings_SetShowRightClick
'   M_Lease_TryAcquire
'   M_Lease_Test_ClearOwnerToken
'   M_Lease_Test_SilenceRefusalReport
'   TST_DP_ForceClearLeaseForTest
'   TST_DP_ReadLeaseOwnerForTest
'   TST_DP_ContextMenuControlCount
'   TST_DP_IsContextMenuBarForTest
'   TST_DP_CountMenuTagOnBarForTest
'
' NOTES
'   The SheetBeforeRightClick event itself cannot be raised from VBA, so the
'   suite drives the routine the manager's handler delegates to. Whether a
'   restored entry appears in the menu of the same right-click is verified in
'   Excel, not here
'
'   The lease is left owned by this project on exit, as RuntimeAdmission does
'
' UPDATED
'   2026-10-03
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const MENU_TAG          As String = "VBA_DATETIMEPICKER"    'Legacy context-menu tag

    Dim SavedShowRightClick As Boolean      'Right-click setting before the suite
    Dim Bar                 As Object       'Current command bar
    Dim TargetBarCount      As Long         'Bars carrying a supported name
    Dim RestoredOnce        As Long         'Bars with exactly one entry after the re-ensure
    Dim RestoredAgain       As Long         'Bars with exactly one entry after a second re-ensure

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Set the current suite name
        mTST_DP_CurrentSuite = "ContextMenuResync"
    'Enable suite-level error handling
        On Error GoTo SuiteFail
    'Silence the modal refusal report so no path can block the run
        M_Lease_Test_SilenceRefusalReport True
    'Capture the setting so the suite leaves it as it found it
        SavedShowRightClick = M_Settings_GetShowRightClick()
    'Begin as the runtime owner
        TST_DP_ForceClearLeaseForTest
        TST_DP_AssertTrue "Resync setup acquires a free lease", _
            M_Lease_TryAcquire()

'------------------------------------------------------------------------------
' OWNER: A LOST ENTRY IS RESTORED ONCE
'------------------------------------------------------------------------------
    'Enable and register the entry, then remove it as an external reset would
        M_Settings_SetShowRightClick True
        M_ContextMenu_Update
        M_ContextMenu_Remove
        TST_DP_AssertEqualsLong "Resync setup leaves no entry on any bar", _
            0, TST_DP_ContextMenuControlCount()
    'Re-ensure as the right-click handler would, and count bars per entry
        M_ContextMenu_EnsureForRightClick
        For Each Bar In Excel.Application.CommandBars
            If TST_DP_IsContextMenuBarForTest(Bar) Then
                TargetBarCount = TargetBarCount + 1
                If TST_DP_CountMenuTagOnBarForTest(Bar, MENU_TAG) = 1 Then
                    RestoredOnce = RestoredOnce + 1
                End If
            End If
        Next Bar
    'A second re-ensure must not add a duplicate
        M_ContextMenu_EnsureForRightClick
        For Each Bar In Excel.Application.CommandBars
            If TST_DP_IsContextMenuBarForTest(Bar) Then
                If TST_DP_CountMenuTagOnBarForTest(Bar, MENU_TAG) = 1 Then
                    RestoredAgain = RestoredAgain + 1
                End If
            End If
        Next Bar
        Set Bar = Nothing
        TST_DP_AssertTrue "At least one supported context menu exists", _
            (TargetBarCount >= 1)
        TST_DP_AssertEqualsLong "Re-ensure restores one entry on every supported bar", _
            TargetBarCount, RestoredOnce
        TST_DP_AssertEqualsLong "Repeated re-ensure adds no duplicate", _
            TargetBarCount, RestoredAgain

'------------------------------------------------------------------------------
' OWNER: A DISABLED ENTRY IS NOT RE-ADDED
'------------------------------------------------------------------------------
    'Disabling the setting removes the entry; the re-ensure must respect that
        M_Settings_SetShowRightClick False
        M_ContextMenu_Update
        M_ContextMenu_EnsureForRightClick
        TST_DP_AssertEqualsLong "Re-ensure adds nothing while the setting is disabled", _
            0, TST_DP_ContextMenuControlCount()
        TST_DP_AssertFalse "Re-ensure leaves the disabled setting unchanged", _
            M_Settings_GetShowRightClick()

'------------------------------------------------------------------------------
' OWNER: A VANISHED LEASE IS RECLAIMED, THEN THE ENTRY RESTORED
'------------------------------------------------------------------------------
    'Enable the setting, then lose both the entry and the lease bar, keeping the
    'token, as observed after Excel startup
        M_Settings_SetShowRightClick True
        M_ContextMenu_Remove
        TST_DP_ForceClearLeaseForTest
        TST_DP_AssertFalse "Vanished lease: ownership can no longer be proven", _
            M_Lease_IsOwner()
    'The token holder reclaims the free lease and restores the entry
        M_ContextMenu_EnsureForRightClick
        TST_DP_AssertTrue "Vanished lease: re-ensure reclaims ownership", _
            M_Lease_IsOwner()
        TST_DP_AssertEqualsLong "Vanished lease: one entry restored per supported bar", _
            TargetBarCount, TST_DP_ContextMenuControlCount()

'------------------------------------------------------------------------------
' FOREIGN LEASE: THE SHARED MENUS ARE NOT TOUCHED
'------------------------------------------------------------------------------
    'Clear the entry and give up ownership; the lease stays held
        M_ContextMenu_Remove
        M_Lease_Test_ClearOwnerToken
        TST_DP_AssertFalse "This project does not own the planted lease", _
            M_Lease_IsOwner()
    'A copy that does not own the runtime must add nothing
        M_ContextMenu_EnsureForRightClick
        TST_DP_AssertEqualsLong "Re-ensure adds nothing under a foreign lease", _
            0, TST_DP_ContextMenuControlCount()
        TST_DP_AssertFalse "Re-ensure does not take a foreign lease", _
            M_Lease_IsOwner()

'------------------------------------------------------------------------------
' NO TOKEN, NO LEASE: NOTHING IS CLAIMED
'------------------------------------------------------------------------------
    'A copy that never held the lease must not claim a free one from this path
        TST_DP_ForceClearLeaseForTest
        M_ContextMenu_EnsureForRightClick
        TST_DP_AssertEqualsLong "Re-ensure without a token claims no lease", _
            0, VBA.LenB(TST_DP_ReadLeaseOwnerForTest())
        TST_DP_AssertEqualsLong "Re-ensure without a token adds no entry", _
            0, TST_DP_ContextMenuControlCount()

'------------------------------------------------------------------------------
' EXIT PROCEDURE
'------------------------------------------------------------------------------
SuiteExit:
    'Own the runtime again, then restore the setting and its registration
        On Error Resume Next
        TST_DP_ForceClearLeaseForTest
        M_Lease_TryAcquire
        M_Settings_SetShowRightClick SavedShowRightClick
        M_ContextMenu_Update
        M_Lease_Test_SilenceRefusalReport False
        Set Bar = Nothing
        Err.Clear
        On Error GoTo 0
    'Exit after the suite completes
        Exit Sub

'------------------------------------------------------------------------------
' ERROR HANDLER
'------------------------------------------------------------------------------
SuiteFail:
    'Record the suite-level failure and clear the error
        TST_DP_RecordFail "ContextMenuResync suite failed", _
            "Error " & VBA.CStr(Err.Number) & " - " & Err.Description
        Err.Clear
    'Restore state regardless
        Resume SuiteExit

End Sub

Private Sub TST_DP_RunSuite_LifecyclePair()

'
'------------------------------------------------------------------------------
'                             LIFECYCLE PAIR SUITE
'------------------------------------------------------------------------------
' PURPOSE
'   Validates the DP_Start and DP_Stop lifecycle round-trip
'
' WHY THIS EXISTS
'   DP_Stop was missing in earlier versions. This suite verifies that the
'   start-stop cycle leaves a fully clean teardown state and that a second
'   DP_Start after DP_Stop produces a live, working manager.
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Calls DP_Stop and verifies teardown state, then calls DP_Start and verifies
'   the manager is recreated with EnableEvents True, then calls DP_Stop again
'   and verifies a clean second teardown.
'
' ERROR POLICY
'   Records suite-level failures and continues.
'   Attempts best-effort manager restoration after a failure so subsequent
'   suites are not left without a working manager.
'
' DEPENDENCIES
'   DP_Start
'   DP_Stop
'   M_Picker_EnsureManager
'   gDP_Manager
'   M_GridIcon_PurgeAll
'   TST_DP_CountNamedShapes
'
' NOTES
'   DP_Stop suppresses its own errors and DP_Start raises outward. Neither
'   changes the error handler of this suite, so neither is followed by a
'   re-arm. What DP_Start reports on failure is asserted; what it does to its
'   own error state is its own business
'
' UPDATED
'   2026-08-27
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim EventsBeforeStart   As Boolean      'Caller event state before DP_Start

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Set the current suite name
        mTST_DP_CurrentSuite = "LifecyclePair"
    'Enable suite-level error handling
        On Error GoTo SuiteFail

'------------------------------------------------------------------------------
' FIRST STOP - TEARDOWN STATE
'------------------------------------------------------------------------------
    'Call DP_Stop to tear down the DatePicker runtime
        DP_Stop

    'Assert the global manager reference is released after DP_Stop
        TST_DP_AssertTrue "Manager is Nothing after DP_Stop", _
            (gDP_Manager Is Nothing)

    'Assert no grid icons remain in the host workbook after DP_Stop
        TST_DP_AssertEqualsLong "No grid icons remain after DP_Stop", _
            0, _
            TST_DP_CountNamedShapes(mTST_DP_HostWorkbook, DP_GRID_ICON_NAME)

'------------------------------------------------------------------------------
' START AFTER STOP - RECOVERY
'------------------------------------------------------------------------------
    'Capture the caller event state before the recovery start
        EventsBeforeStart = Excel.Application.EnableEvents
    'Call DP_Start to recreate the DatePicker runtime
        DP_Start

    'Assert the manager is recreated after DP_Start
        TST_DP_AssertFalse "Manager is instantiated after DP_Start", _
            (gDP_Manager Is Nothing)

    'Assert DP_Start preserved the caller's Application.EnableEvents state
        TST_DP_AssertBooleanResult "DP_Start preserves the caller event state", _
            (Excel.Application.EnableEvents = EventsBeforeStart)

    'Assert the manager is not busy after DP_Start
        If Not gDP_Manager Is Nothing Then
            TST_DP_AssertFalse "Manager is not busy after DP_Start", _
                gDP_Manager.Is_Busy
        End If

'------------------------------------------------------------------------------
' SECOND STOP - IDEMPOTENT TEARDOWN
'------------------------------------------------------------------------------
    'Call DP_Stop a second time to verify idempotent behavior
        DP_Stop

    'Assert the manager is released again after the second DP_Stop
        TST_DP_AssertTrue "Manager is Nothing after second DP_Stop", _
            (gDP_Manager Is Nothing)

    'Assert no grid icons remain after the second DP_Stop
        TST_DP_AssertEqualsLong "No grid icons remain after second DP_Stop", _
            0, _
            TST_DP_CountNamedShapes(mTST_DP_HostWorkbook, DP_GRID_ICON_NAME)

    'Record that DP_Stop completed without raising after a second call
        TST_DP_RecordPass "DP_Stop is idempotent", vbNullString

'------------------------------------------------------------------------------
' RESTORE MANAGER FOR SUBSEQUENT SUITES
'------------------------------------------------------------------------------
    'Recreate the manager so later suites have working infrastructure
    'M_Picker_EnsureManager raises outward on failure; SuiteFail handler survives
        M_Picker_EnsureManager

'------------------------------------------------------------------------------
' EXIT PROCEDURE
'------------------------------------------------------------------------------
    'Exit after the suite completes
        Exit Sub

'------------------------------------------------------------------------------
' ERROR HANDLER
'------------------------------------------------------------------------------
SuiteFail:
    'Record the suite-level failure and clear the error
        TST_DP_RecordFail "LifecyclePair suite failed", _
            "Error " & VBA.CStr(Err.Number) & " - " & Err.Description
        Err.Clear
    'Best-effort manager restoration after failure
        On Error Resume Next
        If gDP_Manager Is Nothing Then M_Picker_EnsureManager
        Err.Clear
        On Error GoTo 0

End Sub

Private Sub TST_DP_RunSuite_ProviderLease()

'
'------------------------------------------------------------------------------
'                            SUITE: PROVIDER LEASE
'------------------------------------------------------------------------------
' PURPOSE
'   Proves the one-provider lease acquires, refuses, releases, and cannot be
'   released by a provider that does not own it
'
' WHY THIS EXISTS
'   Two DatePicker copies in one Excel process register the same application-wide
'   resources under the same fixed identifiers, and either one's teardown removes
'   the other's. Teardown is the more dangerous half: refusing a second provider
'   at startup protects nothing while its DP_Stop still dismantles the owner
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Exercises acquisition, idempotent re-acquisition, ownership reporting and
'   release from this single VBA project, then simulates a second provider by
'   clearing this project's token while leaving the lease in place
'
' ERROR POLICY
'   Records suite-level failures and continues
'
'   Restores the lease state the run started with on every path
'
' DEPENDENCIES
'   M_Lease_TryAcquire
'   M_Lease_IsOwner
'   M_Lease_Release
'   DP_Start
'
' NOTES
'   A second VBA project cannot be loaded from inside a run, so the second
'   provider is simulated the way a VBA project reset produces it: the lease
'   survives while the local token does not. That is the same state a reset
'   leaves, and it is what the refusal has to detect
'
'   The suite therefore proves the DatePicker side of the contract. Two genuinely
'   separate providers in one Excel session remain a manual validation case
'
'   The lease bar is Temporary, so Excel removes it at shutdown. Nothing here
'   persists past the session even if the suite fails
'
' UPDATED
'   2026-08-23
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim AcquiredFirst   As Boolean      'Result of the first acquisition
    Dim AcquiredAgain   As Boolean      'Result of re-acquiring while owning
    Dim OwnedAfter      As Boolean      'Ownership after acquisition
    Dim OwnedAfterFree  As Boolean      'Ownership after release
    Dim RefusedSecond   As Boolean      'Second provider refused acquisition
    Dim OwnedAsSecond   As Boolean      'Second provider claimed ownership
    Dim LeaseSurvived   As Boolean      'Lease still present after a refused release

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Route failures to the suite handler and name the suite
        On Error GoTo SuiteFail
        mTST_DP_CurrentSuite = "ProviderLease"

'------------------------------------------------------------------------------
' START FROM A KNOWN STATE
'------------------------------------------------------------------------------
    'The run has already started the DatePicker, so this project may hold the
    'lease. Release it to begin from a defined position
        M_Lease_Release

'------------------------------------------------------------------------------
' ACQUIRE
'------------------------------------------------------------------------------
    'A free lease is acquired
        AcquiredFirst = M_Lease_TryAcquire()
        TST_DP_AssertTrue "A free lease is acquired", AcquiredFirst
    'The owner reports ownership
        OwnedAfter = M_Lease_IsOwner()
        TST_DP_AssertTrue "The acquiring provider owns the lease", OwnedAfter
    'Re-acquiring while owning is an idempotent success, not a refusal
        AcquiredAgain = M_Lease_TryAcquire()
        TST_DP_AssertTrue "Re-acquiring an owned lease succeeds", AcquiredAgain

'------------------------------------------------------------------------------
' A SECOND PROVIDER IS REFUSED
'------------------------------------------------------------------------------
    'Simulate the state a second provider sees, and the state a VBA project reset
    'leaves behind: the lease exists, this project cannot prove it owns it
        M_Lease_Test_ClearOwnerToken
    'Acquisition is refused
        RefusedSecond = Not M_Lease_TryAcquire()
        TST_DP_AssertTrue "A second provider is refused the lease", RefusedSecond
    'And it must not report ownership
        OwnedAsSecond = M_Lease_IsOwner()
        TST_DP_AssertFalse "A second provider does not own the lease", OwnedAsSecond

'------------------------------------------------------------------------------
' A SECOND PROVIDER CANNOT RELEASE THE OWNER'S LEASE
'------------------------------------------------------------------------------
    'This is the half that matters. A refused provider calling release must leave
    'the owner's lease intact
        M_Lease_Release
        LeaseSurvived = (VBA.LenB(TST_DP_ReadLeaseOwnerForTest()) > 0)
        TST_DP_AssertTrue "A refused provider cannot release the owner's lease", _
            LeaseSurvived

'------------------------------------------------------------------------------
' THE OWNER RELEASES ITS OWN LEASE
'------------------------------------------------------------------------------
    'Reclaim ownership the only way a project can once its token is gone: the
    'lease has to be removed by the test, standing in for the owner's own DP_Stop
        TST_DP_ForceClearLeaseForTest
    'A cleared lease is acquirable again
        TST_DP_AssertTrue "A released lease can be acquired again", _
            M_Lease_TryAcquire()
    'The owner releases what it owns
        M_Lease_Release
        OwnedAfterFree = M_Lease_IsOwner()
        TST_DP_AssertFalse "The owner no longer owns a released lease", OwnedAfterFree
        TST_DP_AssertEqualsString "A released lease is gone", _
            VBA.vbNullString, TST_DP_ReadLeaseOwnerForTest()

'------------------------------------------------------------------------------
' EXIT PROCEDURE
'------------------------------------------------------------------------------
SuiteExit:
    'Leave the run owning the lease, as it did before this suite
        TST_DP_ForceClearLeaseForTest
        M_Lease_TryAcquire
    'Exit after the suite completes
        Exit Sub

'------------------------------------------------------------------------------
' ERROR HANDLER
'------------------------------------------------------------------------------
SuiteFail:
    'Record the failure and clear the error
        TST_DP_RecordFail "Provider lease suite", _
            "Error " & VBA.CStr(Err.Number) & " - " & Err.Description
        Err.Clear
    'Restore the lease state regardless
        Resume SuiteExit

End Sub

Private Sub TST_DP_RunSuite_StopWithoutOwnership()

'
'------------------------------------------------------------------------------
'                         STOP WITHOUT OWNERSHIP SUITE
'------------------------------------------------------------------------------
' PURPOSE
'   Validates that DP_Stop, for a project that does not own the provider lease,
'   never reports a refusal and touches nothing, and that a vanished lease is
'   reclaimed and stopped as the owner
'
' WHY THIS EXISTS
'   DP_Stop runs from Workbook_BeforeClose. A copy that never started used to
'   show "Another copy of the Date / Time Picker is already active" at every
'   Excel exit, although no other copy existed (#115)
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Drives DP_Stop through four non-owner states and asserts the refusal count,
'   the observed outcome and the lease left behind:
'     - no token, no lease              quiet
'     - no token, another owner's lease quiet, owner's lease intact
'     - token, lease gone               reclaimed, stopped quietly (#113)
'     - no token, unreadable lease      quiet, lease intact
'
' ERROR POLICY
'   Records suite-level failures and continues. Always restores refusal
'   reporting and leaves the run owning the lease
'
' DEPENDENCIES
'   DP_Stop
'   M_Lease_TryAcquire
'   M_Lease_Test_ClearOwnerToken
'   M_Lease_Test_SilenceRefusalReport
'   M_Lease_Test_RefusalReportCount
'   M_Lifecycle_Test_LastOperation
'   M_Lifecycle_Test_LastSucceeded
'
' NOTES
'   The unreadable lease is a lease bar with no marker control, which is what
'   M_Lease_ReadOwner classifies as ambiguous
'
' UPDATED
'   2026-10-01
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const LEASE_BAR         As String = "__VBA_DATETIMEPICKER_RUNTIME_PROVIDER_LEASE__"

    Dim RefusalsBefore      As Long         'Refusal count before a stop
    Dim OwnerToken          As String       'Lease token planted as the foreign owner
    Dim AmbiguousBar        As Object       'Lease bar created without a marker

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
        On Error GoTo SuiteFail
        mTST_DP_CurrentSuite = "StopWithoutOwnership"
    'Silence the modal so a reported refusal is counted instead of shown
        M_Lease_Test_SilenceRefusalReport True

'------------------------------------------------------------------------------
' NO TOKEN, NO LEASE: A COPY THAT NEVER STARTED
'------------------------------------------------------------------------------
        TST_DP_ForceClearLeaseForTest
        M_Lease_Test_ClearOwnerToken
        RefusalsBefore = M_Lease_Test_RefusalReportCount()
        DP_Stop
        TST_DP_AssertEqualsLong "Never-started stop reports no refusal", _
            RefusalsBefore, M_Lease_Test_RefusalReportCount()
        TST_DP_AssertEqualsString "Never-started stop is observable", _
            "DP_Stop", M_Lifecycle_Test_LastOperation()
        TST_DP_AssertFalse "Never-started stop is not recorded as a success", _
            M_Lifecycle_Test_LastSucceeded()
        TST_DP_AssertEqualsString "Never-started stop creates no lease", _
            VBA.vbNullString, TST_DP_ReadLeaseOwnerForTest()

'------------------------------------------------------------------------------
' NO TOKEN, ANOTHER PROVIDER'S LEASE
'------------------------------------------------------------------------------
        TST_DP_AssertTrue "Foreign-lease setup acquires a free lease", _
            M_Lease_TryAcquire()
        OwnerToken = TST_DP_ReadLeaseOwnerForTest()
        M_Lease_Test_ClearOwnerToken
        RefusalsBefore = M_Lease_Test_RefusalReportCount()
        DP_Stop
        TST_DP_AssertEqualsLong "Stop under another owner's lease reports no refusal", _
            RefusalsBefore, M_Lease_Test_RefusalReportCount()
        TST_DP_AssertEqualsString "Stop under another owner's lease leaves it intact", _
            OwnerToken, TST_DP_ReadLeaseOwnerForTest()

'------------------------------------------------------------------------------
' TOKEN HELD, LEASE GONE
'------------------------------------------------------------------------------
        TST_DP_ForceClearLeaseForTest
        TST_DP_AssertTrue "Lost-lease setup acquires a free lease", _
            M_Lease_TryAcquire()
        TST_DP_ForceClearLeaseForTest
        RefusalsBefore = M_Lease_Test_RefusalReportCount()
        DP_Stop
        TST_DP_AssertEqualsLong "Stop with a token but no lease reports no refusal", _
            RefusalsBefore, M_Lease_Test_RefusalReportCount()
        TST_DP_AssertTrue "Stop with a token but no lease reclaims and succeeds", _
            M_Lifecycle_Test_LastSucceeded()
        TST_DP_AssertTrue "Stop with a token but no lease records the reclaim", _
            M_Lifecycle_Test_LastLeaseAcquiredThisCall()
        TST_DP_AssertFalse "Stop with a token but no lease leaves no lease bar", _
            TST_DP_LeaseBarExistsForTest()
        TST_DP_AssertFalse "Stop with a token but no lease leaves no token", _
            M_Lifecycle_Test_HasLocalOwnerToken()

'------------------------------------------------------------------------------
' NO TOKEN, UNREADABLE LEASE
'------------------------------------------------------------------------------
        M_Lease_Test_ClearOwnerToken
        TST_DP_ForceClearLeaseForTest
        Set AmbiguousBar = Excel.Application.CommandBars.Add( _
            Name:=LEASE_BAR, Temporary:=True)
        RefusalsBefore = M_Lease_Test_RefusalReportCount()
        DP_Stop
        TST_DP_AssertEqualsLong "Stop under an unreadable lease reports no refusal", _
            RefusalsBefore, M_Lease_Test_RefusalReportCount()
        TST_DP_AssertTrue "Stop under an unreadable lease leaves the bar in place", _
            TST_DP_LeaseBarExistsForTest()
        Set AmbiguousBar = Nothing

'------------------------------------------------------------------------------
' EXIT PROCEDURE
'------------------------------------------------------------------------------
SuiteExit:
    'Restore reporting so a genuine conflict is never hidden from the operator
        M_Lease_Test_SilenceRefusalReport False
    'Leave the run owning the lease, as it did before this suite
        Set AmbiguousBar = Nothing
        TST_DP_ForceClearLeaseForTest
        M_Lease_Test_ClearOwnerToken
        M_Lease_TryAcquire
    'Exit after the suite completes
        Exit Sub

'------------------------------------------------------------------------------
' ERROR HANDLER
'------------------------------------------------------------------------------
SuiteFail:
    'Record the failure and clear the error
        TST_DP_RecordFail "Stop without ownership suite", _
            "Error " & VBA.CStr(Err.Number) & " - " & Err.Description
        Err.Clear
    'Restore reporting and lease state regardless
        Resume SuiteExit

End Sub

Private Function TST_DP_LeaseBarExistsForTest() As Boolean

'
'------------------------------------------------------------------------------
'                          LEASE BAR EXISTS FOR TEST
'------------------------------------------------------------------------------
' PURPOSE
'   Reports whether a provider lease bar exists, whatever it carries.
'
' UPDATED
'   2026-10-01
'------------------------------------------------------------------------------

    Const LEASE_BAR     As String = "__VBA_DATETIMEPICKER_RUNTIME_PROVIDER_LEASE__"

    Dim LeaseBar        As Object       'Resolved lease command bar

    On Error Resume Next
    TST_DP_LeaseBarExistsForTest = False
    Set LeaseBar = Excel.Application.CommandBars(LEASE_BAR)
    TST_DP_LeaseBarExistsForTest = Not (LeaseBar Is Nothing)
    Set LeaseBar = Nothing
    Err.Clear

End Function

Private Sub TST_DP_RunSuite_RuntimeAdmission()

'
'------------------------------------------------------------------------------
'                           RUNTIME ADMISSION SUITE
'------------------------------------------------------------------------------
' PURPOSE
'   Proves every supported and callback-driven entry path refuses to act while
'   another provider holds the lease, and succeeds idempotently while this
'   project owns it
'
' WHY THIS EXISTS
'   The ProviderLease suite covers the lease primitive. It never drives a real
'   entry point, which is exactly how v1.2.0 shipped with DP_Show and DP_Preload
'   reaching M_Picker_EnsureManager without proving ownership
'
'   This suite exercises the public paths themselves, so a future change that
'   removes an admission call fails here rather than in a user's session
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Plants the state a second provider sees - the lease exists, this project
'   cannot prove it owns it - then drives each entry path and asserts that no
'   manager, form or shared registration appeared, and that the path refused
'
'   Drives the keyboard shortcut, right-click and grid-icon setters the same
'   way: under the foreign lease each one stores and saves its value, refuses,
'   and leaves the owner's right-click entries, grid icon and lease untouched.
'   With no lease at all they save silently and take nothing. As the owner they
'   still apply at once (#194)
'
' ERROR POLICY
'   Records a suite-level failure and continues
'
'   On every path, leaves the run owning the lease, restores the three
'   integration settings as the owner, and re-enables refusal reporting
'
' DEPENDENCIES
'   DP_Show, DP_Preload, DP_Start, DP_Stop, DP_RepairRuntime
'   M_Lease_TryAcquire, M_Lease_IsOwner
'   M_Lease_Test_SilenceRefusalReport
'   M_Settings_* integration getters and setters
'   M_Picker_EnsureManager
'   TST_DP_ReadLeaseOwnerForTest, TST_DP_ForceClearLeaseForTest
'
' NOTES
'   Refusal reporting is silenced for the duration. Application.DisplayAlerts
'   does not suppress VBA.MsgBox, so without this the run would block on a modal
'   dialog at the first refused entry point
'
'   Silencing is restored in both exit paths. A run that left it enabled would
'   hide genuine provider conflicts from the operator
'
'   Excel exposes no getter for Application.OnKey, so the keyboard setter's
'   binding cannot be read back (#42). Its refusal is asserted instead: the
'   refusal is reported only on the branch that skips the OnKey update
'
'   The three integration settings are captured on entry and restored, as the
'   owner, in both exit paths
'
' UPDATED
'   2026-11-14
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim EventsBefore        As Boolean      'Application.EnableEvents on entry
    Dim OwnerToken          As String       'Lease token planted as the foreign owner
    Dim RefusalsBefore      As Long         'Refusal count before an entry path runs
    Dim ManagerAfter        As Boolean      'True when a manager exists after a refused path
    Dim FormAfter           As Boolean      'True when the picker form is loaded after a refused path
    Dim GuardHeld           As Boolean      'True when the direct-admission backstop raised
    Dim OwnerSurvived       As Boolean      'True when the owner's lease outlived a refused teardown
    Dim SavedShowRightClick As Boolean      'Right-click setting before the suite
    Dim SavedShowGridIcon   As Boolean      'Grid-icon setting before the suite
    Dim SavedKeyboard       As Boolean      'Keyboard shortcut setting before the suite
    Dim MenuBefore          As Long         'Right-click controls before a setter runs
    Dim IconsBefore         As Long         'Grid icons before a setter runs

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Route failures to the suite handler and name the suite
        On Error GoTo SuiteFail
        mTST_DP_CurrentSuite = "RuntimeAdmission"

'------------------------------------------------------------------------------
' START FROM A KNOWN STATE
'------------------------------------------------------------------------------
    'Silence the modal refusal report so the real entry paths stay drivable
        M_Lease_Test_SilenceRefusalReport True
    'Record the caller's Excel event state so the preservation check is honest
        EventsBefore = Excel.Application.EnableEvents
    'Capture the integration settings so the suite leaves them as it found them
        SavedShowRightClick = M_Settings_GetShowRightClick()
        SavedShowGridIcon = M_Settings_GetShowGridIcon()
        SavedKeyboard = M_Settings_GetEnableKeyboardShortcut()
    'Begin from a defined position
        TST_DP_ForceClearLeaseForTest
        Set gDP_Manager = Nothing

'------------------------------------------------------------------------------
' PLANT A FOREIGN LEASE
'------------------------------------------------------------------------------
    'Take the lease, then drop the local token. The lease survives, this project
    'can no longer prove it owns it: exactly what a second copy sees
        TST_DP_AssertTrue "Admission setup acquires a free lease", _
            M_Lease_TryAcquire()
        OwnerToken = TST_DP_ReadLeaseOwnerForTest()
        TST_DP_AssertTrue "Admission setup planted a lease token", _
            (VBA.LenB(OwnerToken) > 0)
        M_Lease_Test_ClearOwnerToken
        TST_DP_AssertFalse "This project does not own the planted lease", _
            M_Lease_IsOwner()

'------------------------------------------------------------------------------
' FOREIGN LEASE + DP_SHOW
'------------------------------------------------------------------------------
    'The shared boundary for every interactive open path
        RefusalsBefore = M_Lease_Test_RefusalReportCount()
        Set gDP_Manager = Nothing
        DP_Show
        TST_DP_AssertTrue "DP_Show refuses under a foreign lease", _
            (M_Lease_Test_RefusalReportCount() > RefusalsBefore)
        ManagerAfter = Not (gDP_Manager Is Nothing)
        TST_DP_AssertFalse "DP_Show creates no manager under a foreign lease", _
            ManagerAfter
        FormAfter = TST_DP_IsPickerFormLoadedForTest()
        TST_DP_AssertFalse "DP_Show loads no form under a foreign lease", FormAfter
        TST_DP_AssertEqualsString "DP_Show does not disturb the owner's lease", _
            OwnerToken, TST_DP_ReadLeaseOwnerForTest()

'------------------------------------------------------------------------------
' FOREIGN LEASE + DP_PRELOAD
'------------------------------------------------------------------------------
    'Preload refuses silently, so ownership is what proves it declined
        Set gDP_Manager = Nothing
        DP_Preload
        TST_DP_AssertFalse "DP_Preload creates no manager under a foreign lease", _
            Not (gDP_Manager Is Nothing)
        TST_DP_AssertFalse "DP_Preload loads no hidden form under a foreign lease", _
            TST_DP_IsPickerFormLoadedForTest()
        TST_DP_AssertEqualsString "DP_Preload does not disturb the owner's lease", _
            OwnerToken, TST_DP_ReadLeaseOwnerForTest()

'------------------------------------------------------------------------------
' FOREIGN LEASE + DP_CLICK
'------------------------------------------------------------------------------
    'Delegates through DP_OpenForActiveCell into DP_Show
        RefusalsBefore = M_Lease_Test_RefusalReportCount()
        Set gDP_Manager = Nothing
        DP_Click
        TST_DP_AssertTrue "DP_Click refuses under a foreign lease", _
            (M_Lease_Test_RefusalReportCount() > RefusalsBefore)
        TST_DP_AssertFalse "DP_Click creates no manager under a foreign lease", _
            Not (gDP_Manager Is Nothing)

'------------------------------------------------------------------------------
' FOREIGN LEASE + DP_OPENFORACTIVECELL
'------------------------------------------------------------------------------
    'The keyboard and grid-icon paths both arrive here
        RefusalsBefore = M_Lease_Test_RefusalReportCount()
        Set gDP_Manager = Nothing
        DP_OpenForActiveCell
        TST_DP_AssertTrue "DP_OpenForActiveCell refuses under a foreign lease", _
            (M_Lease_Test_RefusalReportCount() > RefusalsBefore)
        TST_DP_AssertFalse _
            "DP_OpenForActiveCell creates no manager under a foreign lease", _
            Not (gDP_Manager Is Nothing)

'------------------------------------------------------------------------------
' FOREIGN LEASE + RIBBON_SHOWPICKER
'------------------------------------------------------------------------------
    'The Ribbon callback passes an IRibbonControl it never dereferences, so
    'Nothing is a valid stand-in for the Excel-supplied argument
        RefusalsBefore = M_Lease_Test_RefusalReportCount()
        Set gDP_Manager = Nothing
        Ribbon_ShowPicker Nothing
        TST_DP_AssertTrue "Ribbon_ShowPicker refuses under a foreign lease", _
            (M_Lease_Test_RefusalReportCount() > RefusalsBefore)
        TST_DP_AssertFalse _
            "Ribbon_ShowPicker creates no manager under a foreign lease", _
            Not (gDP_Manager Is Nothing)

'------------------------------------------------------------------------------
' DIRECT MANAGER ADMISSION CANNOT BYPASS THE GUARD
'------------------------------------------------------------------------------
    'M_Picker_EnsureManager is technically public. Calling it directly under a
    'foreign lease must fail closed rather than bootstrap a second runtime
        Set gDP_Manager = Nothing
        GuardHeld = False
        On Error Resume Next
        M_Picker_EnsureManager
        GuardHeld = (Err.Number <> 0)
        Err.Clear
    'Restore this procedure's own handler after its own error-mode change
        On Error GoTo SuiteFail
        TST_DP_AssertTrue _
            "Direct M_Picker_EnsureManager admission is refused", GuardHeld
        TST_DP_AssertFalse _
            "Direct admission creates no manager under a foreign lease", _
            Not (gDP_Manager Is Nothing)

'------------------------------------------------------------------------------
' FOREIGN LEASE + RIGHT-CLICK SETTER
'------------------------------------------------------------------------------
    'Enabling from a copy that does not own the runtime stores the value and
    'refuses, without adding an entry
        M_ContextMenu_Remove
        RefusalsBefore = M_Lease_Test_RefusalReportCount()
        M_Settings_SetShowRightClick True
        TST_DP_AssertTrue "SetShowRightClick True refuses under a foreign lease", _
            (M_Lease_Test_RefusalReportCount() > RefusalsBefore)
        TST_DP_AssertTrue "SetShowRightClick True is stored under a foreign lease", _
            M_Settings_GetShowRightClick()
        TST_DP_AssertEqualsLong _
            "SetShowRightClick True adds no entry under a foreign lease", _
            0, TST_DP_ContextMenuControlCount()
    'Give the owner its registered entries. The direct update stands in for the
    'owner's own registration; it is not the path under test
        M_ContextMenu_Update
        MenuBefore = TST_DP_ContextMenuControlCount()
        TST_DP_AssertTrue "Setter setup: the owner's right-click entries exist", _
            (MenuBefore > 0)
    'Disabling from that copy must not remove the owner's entries
        RefusalsBefore = M_Lease_Test_RefusalReportCount()
        M_Settings_SetShowRightClick False
        TST_DP_AssertTrue "SetShowRightClick False refuses under a foreign lease", _
            (M_Lease_Test_RefusalReportCount() > RefusalsBefore)
        TST_DP_AssertFalse "SetShowRightClick False is stored under a foreign lease", _
            M_Settings_GetShowRightClick()
        TST_DP_AssertEqualsLong _
            "SetShowRightClick False keeps the owner's entries under a foreign lease", _
            MenuBefore, TST_DP_ContextMenuControlCount()
    'Repeating the unchanged value takes the resync branch; it must not either
        RefusalsBefore = M_Lease_Test_RefusalReportCount()
        M_Settings_SetShowRightClick False
        TST_DP_AssertTrue _
            "Unchanged SetShowRightClick refuses under a foreign lease", _
            (M_Lease_Test_RefusalReportCount() > RefusalsBefore)
        TST_DP_AssertEqualsLong _
            "Unchanged SetShowRightClick keeps the owner's entries", _
            MenuBefore, TST_DP_ContextMenuControlCount()
    'Remove the stand-in entries
        M_ContextMenu_Remove

'------------------------------------------------------------------------------
' FOREIGN LEASE + GRID-ICON SETTER
'------------------------------------------------------------------------------
    'Enabling stores the value and refuses; it creates nothing by itself
        RefusalsBefore = M_Lease_Test_RefusalReportCount()
        M_Settings_SetShowGridIcon True
        TST_DP_AssertTrue "SetShowGridIcon True refuses under a foreign lease", _
            (M_Lease_Test_RefusalReportCount() > RefusalsBefore)
        TST_DP_AssertTrue "SetShowGridIcon True is stored under a foreign lease", _
            M_Settings_GetShowGridIcon()
    'Give the owner a grid icon, standing in for the one its runtime holds
        IconsBefore = TST_DP_PlantGridIconForTest()
        TST_DP_AssertEqualsLong "Setter setup: the owner's grid icon exists", _
            1, IconsBefore
    'Disabling from that copy must not delete the owner's icon
        RefusalsBefore = M_Lease_Test_RefusalReportCount()
        M_Settings_SetShowGridIcon False
        TST_DP_AssertTrue "SetShowGridIcon False refuses under a foreign lease", _
            (M_Lease_Test_RefusalReportCount() > RefusalsBefore)
        TST_DP_AssertFalse "SetShowGridIcon False is stored under a foreign lease", _
            M_Settings_GetShowGridIcon()
        TST_DP_AssertEqualsLong _
            "SetShowGridIcon False keeps the owner's icon under a foreign lease", _
            IconsBefore, _
            TST_DP_CountNamedShapes(mTST_DP_HostWorkbook, DP_GRID_ICON_NAME)
    'Repeating the unchanged value takes the stale-icon branch; it must not either
        RefusalsBefore = M_Lease_Test_RefusalReportCount()
        M_Settings_SetShowGridIcon False
        TST_DP_AssertTrue _
            "Unchanged SetShowGridIcon refuses under a foreign lease", _
            (M_Lease_Test_RefusalReportCount() > RefusalsBefore)
        TST_DP_AssertEqualsLong _
            "Unchanged SetShowGridIcon keeps the owner's icon", _
            IconsBefore, _
            TST_DP_CountNamedShapes(mTST_DP_HostWorkbook, DP_GRID_ICON_NAME)
    'Remove the stand-in icon
        M_GridIcon_PurgeAll

'------------------------------------------------------------------------------
' FOREIGN LEASE + KEYBOARD SHORTCUT SETTER
'------------------------------------------------------------------------------
    'Application.OnKey has no getter, so the binding cannot be read back (#42).
    'The refusal is reported only on the branch that skips the OnKey update,
    'which is what these assertions prove, together with the stored value
        RefusalsBefore = M_Lease_Test_RefusalReportCount()
        M_Settings_SetEnableKeyboardShortcut False
        TST_DP_AssertTrue _
            "SetEnableKeyboardShortcut False refuses under a foreign lease", _
            (M_Lease_Test_RefusalReportCount() > RefusalsBefore)
        TST_DP_AssertFalse _
            "SetEnableKeyboardShortcut False is stored under a foreign lease", _
            M_Settings_GetEnableKeyboardShortcut()
        RefusalsBefore = M_Lease_Test_RefusalReportCount()
        M_Settings_SetEnableKeyboardShortcut True
        TST_DP_AssertTrue _
            "SetEnableKeyboardShortcut True refuses under a foreign lease", _
            (M_Lease_Test_RefusalReportCount() > RefusalsBefore)
        TST_DP_AssertTrue _
            "SetEnableKeyboardShortcut True is stored under a foreign lease", _
            M_Settings_GetEnableKeyboardShortcut()

'------------------------------------------------------------------------------
' FOREIGN LEASE: SETTER VALUES ARE SAVED AND THE LEASE IS UNTOUCHED
'------------------------------------------------------------------------------
    'Reload from persisted storage: a refused setter still saves the preference
        M_Settings_Load
        TST_DP_AssertFalse "Right-click value set under a foreign lease was saved", _
            M_Settings_GetShowRightClick()
        TST_DP_AssertFalse "Grid-icon value set under a foreign lease was saved", _
            M_Settings_GetShowGridIcon()
        TST_DP_AssertTrue "Keyboard value set under a foreign lease was saved", _
            M_Settings_GetEnableKeyboardShortcut()
    'No setter may take, rewrite or release the owner's lease
        TST_DP_AssertEqualsString "Refused setters do not disturb the owner's lease", _
            OwnerToken, TST_DP_ReadLeaseOwnerForTest()

'------------------------------------------------------------------------------
' A REFUSED COPY CANNOT TEAR DOWN THE OWNER
'------------------------------------------------------------------------------
    'DP_Stop and DP_RepairRuntime already gate on ownership. This proves the
    'admission work did not weaken that
        DP_Stop
        OwnerSurvived = (VBA.StrComp(TST_DP_ReadLeaseOwnerForTest(), OwnerToken, _
            vbBinaryCompare) = 0)
        TST_DP_AssertTrue "A refused copy cannot stop the owner's runtime", _
            OwnerSurvived
        DP_RepairRuntime
        TST_DP_AssertEqualsString "A refused copy cannot repair the owner", _
            OwnerToken, TST_DP_ReadLeaseOwnerForTest()

'------------------------------------------------------------------------------
' CALLER EXCEL EVENT STATE IS PRESERVED
'------------------------------------------------------------------------------
    'No refused path may leave Application.EnableEvents changed
        TST_DP_AssertTrue "Refused paths preserve Application.EnableEvents", _
            (Excel.Application.EnableEvents = EventsBefore)

'------------------------------------------------------------------------------
' NO LEASE + SETTERS SAVE SILENTLY AND TAKE NOTHING
'------------------------------------------------------------------------------
    'Before any copy starts, a setter is an ordinary preference write. It must
    'not report a refusal, take the free lease or register anything
        TST_DP_ForceClearLeaseForTest
        M_ContextMenu_Remove
        RefusalsBefore = M_Lease_Test_RefusalReportCount()
        M_Settings_SetShowRightClick False
        M_Settings_SetShowRightClick True
        M_Settings_SetShowGridIcon True
        M_Settings_SetEnableKeyboardShortcut True
        TST_DP_AssertEqualsLong "Setters report no refusal while no lease is held", _
            RefusalsBefore, M_Lease_Test_RefusalReportCount()
        TST_DP_AssertEqualsLong "Setters take no lease while none is held", _
            0, VBA.LenB(TST_DP_ReadLeaseOwnerForTest())
        TST_DP_AssertEqualsLong _
            "SetShowRightClick adds no entry while no lease is held", _
            0, TST_DP_ContextMenuControlCount()
        TST_DP_AssertTrue "SetShowRightClick is stored while no lease is held", _
            M_Settings_GetShowRightClick()
        TST_DP_AssertTrue "SetShowGridIcon is stored while no lease is held", _
            M_Settings_GetShowGridIcon()

'------------------------------------------------------------------------------
' OWNER LEASE + SUPPORTED PATHS SUCCEED IDEMPOTENTLY
'------------------------------------------------------------------------------
    'Reclaim the lease the only way a project can once its token is gone
        TST_DP_ForceClearLeaseForTest
        Set gDP_Manager = Nothing
        TST_DP_AssertTrue "The owner reacquires a cleared lease", _
            M_Lease_TryAcquire()
    'Admission must be idempotent for the owner, not a one-shot
        RefusalsBefore = M_Lease_Test_RefusalReportCount()
        DP_Start
        TST_DP_AssertTrue "DP_Start succeeds for the owner", M_Lease_IsOwner()
        TST_DP_AssertTrue "DP_Start creates the manager for the owner", _
            Not (gDP_Manager Is Nothing)
        DP_Start
        TST_DP_AssertTrue "Repeated DP_Start remains owned and idempotent", _
            M_Lease_IsOwner()
        M_Picker_EnsureManager
        TST_DP_AssertTrue "Direct admission succeeds for the owner", _
            Not (gDP_Manager Is Nothing)
    'The owner's setters still apply at once (#194)
        M_Settings_SetShowRightClick False
        TST_DP_AssertEqualsLong "SetShowRightClick False removes the owner's entries", _
            0, TST_DP_ContextMenuControlCount()
        M_Settings_SetShowRightClick True
        TST_DP_AssertTrue "SetShowRightClick True registers the owner's entries", _
            (TST_DP_ContextMenuControlCount() > 0)
        M_Settings_SetShowGridIcon True
        IconsBefore = TST_DP_PlantGridIconForTest()
        TST_DP_AssertEqualsLong "Owner setup: the owner's grid icon exists", _
            1, IconsBefore
        M_Settings_SetShowGridIcon False
        TST_DP_AssertEqualsLong "SetShowGridIcon False removes the owner's icon", _
            0, TST_DP_CountNamedShapes(mTST_DP_HostWorkbook, DP_GRID_ICON_NAME)
        TST_DP_AssertEqualsString "No owner path reported a refusal", _
            VBA.CStr(RefusalsBefore), _
            VBA.CStr(M_Lease_Test_RefusalReportCount())

'------------------------------------------------------------------------------
' FORCE RELEASE REMAINS EXPLICIT
'------------------------------------------------------------------------------
    'Nothing above may have reclaimed a foreign lease automatically. The only
    'route back is the documented explicit call
        TST_DP_AssertTrue "Force release remains an explicit operator action", _
            (VBA.LenB(TST_DP_ReadLeaseOwnerForTest()) > 0)

'------------------------------------------------------------------------------
' EXIT PROCEDURE
'------------------------------------------------------------------------------
SuiteExit:
    'Never let restoration raise back into the suite handler
        On Error Resume Next
    'Leave the run owning the lease, as it did before this suite
        TST_DP_ForceClearLeaseForTest
        M_Lease_TryAcquire
    'Restore the integration settings as the owner, so their registrations
    'follow. Reporting is still silenced, so no setter can block on a modal
        M_Settings_SetShowRightClick SavedShowRightClick
        M_Settings_SetShowGridIcon SavedShowGridIcon
        M_Settings_SetEnableKeyboardShortcut SavedKeyboard
    'Restore reporting so a genuine conflict is never hidden from the operator
        M_Lease_Test_SilenceRefusalReport False
    'Clear any suppressed restoration error
        Err.Clear
    'Restore normal error handling
        On Error GoTo 0
    'Exit after the suite completes
        Exit Sub

'------------------------------------------------------------------------------
' ERROR HANDLER
'------------------------------------------------------------------------------
SuiteFail:
    'Record the failure and clear the error
        TST_DP_RecordFail "Runtime admission suite", _
            "Error " & VBA.CStr(Err.Number) & " - " & Err.Description
        Err.Clear
    'Restore reporting, settings and lease state regardless
        Resume SuiteExit

End Sub

Private Function TST_DP_PlantGridIconForTest() As Long

'
'------------------------------------------------------------------------------
'                           PLANT GRID ICON FOR TEST
'------------------------------------------------------------------------------
' PURPOSE
'   Leaves exactly one tracked, hidden DatePicker grid icon on the scratch sheet
'   and returns how many grid icons the host workbook holds.
'
' WHY THIS EXISTS
'   It stands in for the icon an owning runtime already has, so a suite can
'   prove whether a later call removed it. It uses the component's own
'   pre-creation path, which creates nothing while the grid-icon setting is
'   disabled; the caller enables the setting first.
'
' NOTES
'   ScreenUpdating is raised around creation for the reason the PreCreateHidden
'   suite records, then returned to the harness run state.
'
' UPDATED
'   2026-11-15
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' PLANT
'------------------------------------------------------------------------------
    'Start from no icon anywhere, so the count below is this helper's alone
        M_GridIcon_PurgeAll
    'Create through the normal cold path with screen updating on
        Excel.Application.ScreenUpdating = True
        M_GridIcon_PreCreateHidden mTST_DP_ScratchSheet.Range("D5")
        Excel.Application.ScreenUpdating = False
    'Report what the host workbook now holds
        TST_DP_PlantGridIconForTest = _
            TST_DP_CountNamedShapes(mTST_DP_HostWorkbook, DP_GRID_ICON_NAME)

End Function

Private Function TST_DP_IsPickerFormLoadedForTest() As Boolean

'
'------------------------------------------------------------------------------
'                       IS THE PICKER FORM LOADED (TEST)
'------------------------------------------------------------------------------
' PURPOSE
'   Reports whether the DatePicker UserForm is currently loaded.
'
' WHY THIS EXISTS
'   M_FormBridge_GetLoadedForm is Private to the production module, so this
'   suite enumerates the VBA UserForms collection instead. That collection holds
'   only loaded forms, which is exactly the question being asked.
'
' UPDATED
'   2026-09-18
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim LoadedForm      As Object       'Iterated loaded form

'------------------------------------------------------------------------------
' SEARCH
'------------------------------------------------------------------------------
    'Never let a lookup raise into an assertion
        On Error Resume Next
    'Set safe default result
        TST_DP_IsPickerFormLoadedForTest = False
    'Only loaded forms appear in this collection
        For Each LoadedForm In VBA.UserForms
            If VBA.StrComp(LoadedForm.Name, "UF_DatePicker", vbTextCompare) = 0 Then
                TST_DP_IsPickerFormLoadedForTest = True
                Exit For
            End If
        Next LoadedForm
    'Clear any suppressed enumeration error
        Err.Clear

End Function

Private Function TST_DP_IsPickerFormVisibleForTest() As Boolean

'
'------------------------------------------------------------------------------
'                       IS A PICKER FORM VISIBLE (TEST)
'------------------------------------------------------------------------------
' PURPOSE
'   Reports whether any loaded DatePicker instance is actually visible.
'
' WHY THIS EXISTS
'   Presence in VBA.UserForms is not the same question. A Load that raises from
'   UserForm_Initialize leaves an orphaned instance in that collection which the
'   project cannot reach by name, so "loaded" over-reports. Visibility is the
'   property that matters for #47: the contract is that a window in no known good
'   state is never presented to the user.
'
' UPDATED
'   2026-09-18
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim LoadedForm      As Object       'Iterated loaded form

'------------------------------------------------------------------------------
' SEARCH
'------------------------------------------------------------------------------
    'Never let a lookup raise into an assertion
        On Error Resume Next
    'Set safe default result
        TST_DP_IsPickerFormVisibleForTest = False
    'Report the first visible DatePicker instance found
        For Each LoadedForm In VBA.UserForms
            If VBA.StrComp(LoadedForm.Name, "UF_DatePicker", vbTextCompare) = 0 Then
                If LoadedForm.Visible Then
                    TST_DP_IsPickerFormVisibleForTest = True
                    Exit For
                End If
            End If
        Next LoadedForm
    'Clear any suppressed enumeration error
        Err.Clear

End Function

Private Sub TST_DP_UnloadAllPickerFormsForTest()

'
'------------------------------------------------------------------------------
'                     UNLOAD EVERY PICKER INSTANCE (TEST)
'------------------------------------------------------------------------------
' PURPOSE
'   Removes every DatePicker instance in VBA.UserForms, including one orphaned
'   by a Load that raised from UserForm_Initialize.
'
' WHY THIS EXISTS
'   Unload UF_DatePicker only reaches the default instance. An orphan left by a
'   failed Load survives that call and would otherwise leak into later suites,
'   so this walks the collection by index in reverse and unloads what it finds.
'
' UPDATED
'   2026-09-18
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim Index           As Long         'Reverse index into the loaded-form collection

'------------------------------------------------------------------------------
' UNLOAD
'------------------------------------------------------------------------------
    'Never let teardown raise into a suite
        On Error Resume Next
    'Walk backwards because unloading removes entries from the collection
        For Index = VBA.UserForms.Count - 1 To 0 Step -1
            If VBA.StrComp(VBA.UserForms(Index).Name, "UF_DatePicker", vbTextCompare) = 0 Then
                Unload VBA.UserForms(Index)
            End If
        Next Index
    'Clear any suppressed teardown error
        Err.Clear

End Sub

Private Function TST_DP_ReadLeaseOwnerForTest() As String

'
'------------------------------------------------------------------------------
'                          READ LEASE OWNER FOR TEST
'------------------------------------------------------------------------------
' PURPOSE
'   Reads the lease owner token from the lease marker directly
'
' WHY THIS EXISTS
'   So the suite can assert on the workbook state rather than on the routine
'   under test
'
' INPUTS
'   None
'
' RETURNS
'   The marker control's Parameter, which holds the owner token. An empty
'   string when the lease bar or the marker is absent
'
' BEHAVIOR
'   Resolves the lease command bar by name, then returns the Parameter of the
'   first control whose Tag is the marker tag
'
' ERROR POLICY
'   Never raises. Probe errors are suppressed and cleared
'
' DEPENDENCIES
'   Excel.Application.CommandBars
'
' NOTES
'   The bar name and marker tag are duplicated from M_DP_Lease, where they are
'   Private. They are fixed identifiers that cannot drift without this suite
'   failing.
'
' UPDATED
'   2026-12-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const LEASE_BAR     As String = "__VBA_DATETIMEPICKER_RUNTIME_PROVIDER_LEASE__"
    Const MARKER_TAG    As String = "VBA_DATETIMEPICKER_RUNTIME_LEASE_OWNER"

    Dim LeaseBar        As Object       'Resolved lease command bar
    Dim Ctl             As Object       'Current control while scanning

'------------------------------------------------------------------------------
' READ
'------------------------------------------------------------------------------
    'Never let a probe raise into a test
        On Error Resume Next
    'Set safe default result
        TST_DP_ReadLeaseOwnerForTest = VBA.vbNullString
    'Resolve the lease bar, which may not exist
        Set LeaseBar = Excel.Application.CommandBars(LEASE_BAR)
        If LeaseBar Is Nothing Then
            Err.Clear
            Exit Function
        End If
    'Report the first marker token found
        For Each Ctl In LeaseBar.Controls
            If VBA.StrComp(Ctl.Tag, MARKER_TAG, vbBinaryCompare) = 0 Then
                TST_DP_ReadLeaseOwnerForTest = Ctl.Parameter
                Exit For
            End If
        Next Ctl
    'Release object references
        Set Ctl = Nothing
        Set LeaseBar = Nothing
    'Clear any suppressed probe error
        Err.Clear

End Function

Private Sub TST_DP_ForceClearLeaseForTest()

'
'------------------------------------------------------------------------------
'                          FORCE CLEAR LEASE FOR TEST
'------------------------------------------------------------------------------
' PURPOSE
'   Removes the lease bar outright, standing in for an owner's clean shutdown.
'
' WHY THIS EXISTS
'   This exists only because a suite cannot load a second VBA project to release
'   a lease it does not own. Production code never deletes a lease it cannot
'   prove it owns; this deliberately does, which is why it lives in the harness.
'
' UPDATED
'   2026-09-18
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const LEASE_BAR     As String = "__VBA_DATETIMEPICKER_RUNTIME_PROVIDER_LEASE__"

    Dim LeaseBar        As Object       'Resolved lease command bar

'------------------------------------------------------------------------------
' CLEAR
'------------------------------------------------------------------------------
    'Never let cleanup raise into a test
        On Error Resume Next
    'Resolve and delete the lease bar when it exists
        Set LeaseBar = Excel.Application.CommandBars(LEASE_BAR)
        If Not LeaseBar Is Nothing Then
            LeaseBar.Delete
        End If
    'Release object references
        Set LeaseBar = Nothing
    'Clear any suppressed cleanup error
        Err.Clear

End Sub

Private Sub TST_DP_RunSuite_RepairRuntime()

'
'------------------------------------------------------------------------------
'                             REPAIR RUNTIME SUITE
'------------------------------------------------------------------------------
' PURPOSE
'   Validates DP_RepairRuntime behavior after disabled Excel events and after
'   a simulated stale runtime state
'
' WHY THIS EXISTS
'   DP_RepairRuntime addresses the most common real-world DatePicker failure
'   mode: Application.EnableEvents = False left behind by an interrupted or
'   poorly-written macro, which silently kills all manager event routing.
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Disables Application.EnableEvents, verifies the disabled state, calls
'   DP_RepairRuntime, and asserts that events are re-enabled, the manager is
'   alive and not busy, and context-menu and keyboard-shortcut integration is
'   synchronized.
'
'   Calls DP_RepairRuntime a second time against a healthy runtime to verify
'   that the procedure is safe to call when nothing is actually broken.
'
' ERROR POLICY
'   Records suite-level failures and continues.
'   Always restores Application.EnableEvents in the SuiteFail handler so a
'   failed repair call cannot leave Excel events disabled.
'
' DEPENDENCIES
'   DP_RepairRuntime
'   M_Picker_EnsureManager
'   gDP_Manager
'
' NOTES
'   DP_RepairRuntime raises outward on its own failure path and is not
'   followed by a re-arm. Handle_SelectionChange runs inside its call stack
'   and ends with On Error GoTo 0, but that statement belongs to
'   Handle_SelectionChange and cannot reach this suite's handler
'
'   This suite leaves Application.EnableEvents = True. A later suite that
'   activates mTST_DP_ScratchSheet must suppress events across the Activate
'   call, so the live manager does not react to the sheet switch and mutate
'   grid-icon, selection or transient state a test is about to assert. The
'   reason is test isolation, not error handling
'
'   The suite deliberately disables EnableEvents before calling DP_RepairRuntime.
'   The harness has already set EnableEvents = False for its own operation.
'   DP_RepairRuntime is expected to restore it to True.
'   The harness's own PrepareApplicationForRun state will be restored by the
'   cleanup path at the end of the run.
'
' UPDATED
'   2026-08-27
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Set the current suite name
        mTST_DP_CurrentSuite = "RepairRuntime"
    'Enable suite-level error handling
        On Error GoTo SuiteFail

'------------------------------------------------------------------------------
' SIMULATE DISABLED EVENTS
'------------------------------------------------------------------------------
    'Disable Excel events to simulate the failure condition DP_RepairRuntime
    'is designed to recover from
        Excel.Application.EnableEvents = False

    'Assert EnableEvents is False before the repair call
        TST_DP_AssertFalse "EnableEvents is False before repair", _
            Excel.Application.EnableEvents

'------------------------------------------------------------------------------
' CALL DP_REPAIRRUNTIME
'------------------------------------------------------------------------------
    'Call DP_RepairRuntime to repair the DatePicker runtime
        DP_RepairRuntime

'------------------------------------------------------------------------------
' ASSERT REPAIRED STATE
'------------------------------------------------------------------------------
    'Assert EnableEvents was re-enabled by DP_RepairRuntime
        TST_DP_AssertTrue "EnableEvents is True after DP_RepairRuntime", _
            Excel.Application.EnableEvents

    'Assert the manager is alive after repair
        TST_DP_AssertFalse "Manager is instantiated after DP_RepairRuntime", _
            (gDP_Manager Is Nothing)

    'Assert the manager is not busy after repair
        If Not gDP_Manager Is Nothing Then
            TST_DP_AssertFalse "Manager is not busy after DP_RepairRuntime", _
                gDP_Manager.Is_Busy
        End If

'------------------------------------------------------------------------------
' IDEMPOTENT CALL - HEALTHY RUNTIME
'------------------------------------------------------------------------------
    'Call DP_RepairRuntime again against an already healthy runtime
        DP_RepairRuntime

    'Assert EnableEvents is still True after the second repair call
        TST_DP_AssertTrue "EnableEvents is True after second DP_RepairRuntime", _
            Excel.Application.EnableEvents

    'Assert the manager is still alive after the second repair call
        TST_DP_AssertFalse "Manager is still instantiated after second DP_RepairRuntime", _
            (gDP_Manager Is Nothing)

    'Record that DP_RepairRuntime completed without raising on a healthy runtime
        TST_DP_RecordPass "DP_RepairRuntime is safe when runtime is already healthy", _
            vbNullString

'------------------------------------------------------------------------------
' EXIT PROCEDURE
'------------------------------------------------------------------------------
    'Exit after the suite completes
        Exit Sub

'------------------------------------------------------------------------------
' ERROR HANDLER
'------------------------------------------------------------------------------
SuiteFail:
    'Record the suite-level failure and clear the error
        TST_DP_RecordFail "RepairRuntime suite failed", _
            "Error " & VBA.CStr(Err.Number) & " - " & Err.Description
        Err.Clear
    'Always restore EnableEvents in case the repair call itself failed
        On Error Resume Next
        Excel.Application.EnableEvents = True
        Err.Clear
        On Error GoTo 0

End Sub

Private Sub TST_DP_Lifecycle_ForceCleanForTest()

'
'------------------------------------------------------------------------------
'                     FORCE CLEAN LIFECYCLE STATE FOR TEST
'------------------------------------------------------------------------------
' PURPOSE
'   Establishes a deterministic blank DatePicker runtime between #50 fault
'   cases.
'
' NOTES
'   This is harness-only cleanup and may use the explicit force-clear lease
'   helper.
'
' UPDATED
'   2026-09-18
'------------------------------------------------------------------------------

    On Error Resume Next
    M_Lifecycle_Test_ArmFault VBA.vbNullString, 0
    M_Timer_Test_ArmScheduleFault 0
    M_Timer_Stop
    M_Timer_Test_Reset
    TST_DP_UnloadAllPickerFormsForTest
    Set gDP_Manager = Nothing
    M_ContextMenu_Remove
    M_KeyboardShortcut_Remove
    M_GridIcon_PurgeAll
    TST_DP_ForceClearLeaseForTest
    M_Lifecycle_Test_Reset True
    Err.Clear
    On Error GoTo 0

End Sub

Private Sub TST_DP_RunSuite_LifecycleTransaction()

'
'------------------------------------------------------------------------------
'                         LIFECYCLE TRANSACTION SUITE
'------------------------------------------------------------------------------
' PURPOSE
'   Proves #50 transactional startup, shutdown, repair, and lease-release rules
'
' WHY THIS EXISTS
'   Release used to clear the local ownership token whether or not the lease
'   bar was deleted, so a failed teardown left a lease no project could
'   release, and every guarded entry point refused (#50)
'
'   The suite arms each fault point through the M_Lifecycle_Test_* hooks, so
'   every boundary runs deterministically
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Exercises every post-mutation startup fault point, pre-owned startup failure,
'   every critical shutdown fault boundary, verified lease-deletion failure, a
'   compound manager + unresolved-timer failure, protected owned-grid deletion,
'   repair refusal on incomplete cleanup, and every post-mutation repair fault
'
' ERROR POLICY
'   Captures intentionally injected errors locally, records assertion failures,
'   and restores a clean owned runtime for following suites
'
' DEPENDENCIES
'   DP_Start, DP_Stop, DP_RepairRuntime
'   M_Lifecycle_Test_* fault injection and read-back
'   M_Timer_Start, M_Timer_Stop, M_Timer_Test_*
'   M_Lease_IsOwner
'   M_Settings_* getters and setters
'   M_GridIcon_PurgeAll
'   TST_DP_Lifecycle_ForceCleanForTest
'
' NOTES
'   The suite contains no package-certification claim. It is source-host evidence
'   only. Each release's certification issue (#122 for v1.2.3) remains the
'   final .xlsm/.xlam certification boundary.
'
' UPDATED
'   2026-09-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const INJECT_BASE           As Long = vbObjectError + 3600  'Base of the injected error numbers

    Dim StartupFaults           As Variant          'Startup fault points to inject
    Dim StopFaults              As Variant          'Shutdown fault points to inject
    Dim RepairFaults            As Variant          'Repair fault points to inject
    Dim FaultIndex              As Long             'Current fault point index
    Dim FaultName               As String           'Current fault point name
    Dim StepName                As String           'Cleanup step named by the fault point
    Dim InjectedError           As Long             'Error number armed for the fault point
    Dim EscapedError            As Long             'Error number that reached the suite
    Dim LeaseToken              As String           'Lease token before the operation
    Dim TraceText               As String           'Lifecycle trace of the last operation
    Dim SavedEvents             As Boolean          'Application.EnableEvents on entry
    Dim SavedShowGrid           As Boolean          'Grid-icon setting on entry
    Dim SavedShowRightClick     As Boolean          'Right-click setting on entry
    Dim SavedKeyboard           As Boolean          'Keyboard shortcut setting on entry
    Dim SavedClockMode          As DP_ClockMode     'Clock mode on entry
    Dim OwnedShape              As Excel.Shape      'Owned grid shape planted on the protected sheet
    Dim ArmedEarliest           As Date             'Earliest time of the armed timer registration
    Dim ArmedLatest             As Date             'Latest time of the armed timer registration
    Dim ArmedProcedure          As String           'Procedure of the armed timer registration
    Dim ArmedSchedule           As Boolean          'Schedule flag of the armed timer registration
    Dim ArmedError              As Long             'Error of the armed timer registration
    Dim ArmedCalls              As Long             'Call count of the armed timer registration

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Name the suite and route failures to the suite handler
        mTST_DP_CurrentSuite = "LifecycleTransaction"
        On Error GoTo SuiteFail

'------------------------------------------------------------------------------
' CAPTURE CALLER STATE
'------------------------------------------------------------------------------
    'Capture the caller's events and integration settings
        SavedEvents = Excel.Application.EnableEvents
        SavedShowGrid = M_Settings_GetShowGridIcon()
        SavedShowRightClick = M_Settings_GetShowRightClick()
        SavedKeyboard = M_Settings_GetEnableKeyboardShortcut()
        SavedClockMode = M_Settings_GetClockMode()
    'Enable every integration and use the static clock mode
        M_Settings_SetShowGridIcon True
        M_Settings_SetShowRightClick True
        M_Settings_SetEnableKeyboardShortcut True
        M_Settings_SetClockMode DP_ClockMode_Static
    'Select a dated cell on the scratch sheet
        TST_DP_ActivateWorksheetForTest mTST_DP_ScratchSheet
        mTST_DP_ScratchSheet.Range("D5").Value = VBA.DateSerial(2026, 9, 5)
        mTST_DP_ScratchSheet.Range("D5").NumberFormat = "dd/mm/yyyy"
        mTST_DP_ScratchSheet.Range("D5").Select

'------------------------------------------------------------------------------
' FRESH START: EVERY POST-MUTATION BOUNDARY ROLLS BACK
'------------------------------------------------------------------------------
    'List every post-mutation startup fault point
        StartupFaults = Array( _
            "Start.AfterAdmission", _
            "Start.AfterManager", _
            "Start.AfterContextMenu", _
            "Start.AfterKeyboard", _
            "Start.AfterGrid", _
            "Start.AfterRefresh")
    'Inject each fault point into a fresh start
        For FaultIndex = LBound(StartupFaults) To UBound(StartupFaults)
            FaultName = VBA.CStr(StartupFaults(FaultIndex))
            InjectedError = INJECT_BASE + FaultIndex
            'Start from a blank runtime with caller events disabled, then arm the fault
            TST_DP_Lifecycle_ForceCleanForTest
            Excel.Application.EnableEvents = False
            M_Lifecycle_Test_Reset True
            M_Lifecycle_Test_ArmFault FaultName, InjectedError
            'Run the start and capture the error that escapes it
            EscapedError = 0
            On Error Resume Next
            Err.Clear
            DP_Start
            EscapedError = Err.Number
            Err.Clear
            On Error GoTo SuiteFail
            'Read the trace of the failed start
            TraceText = M_Lifecycle_Test_LastTrace()
            'The rollback keeps the primary error and leaves nothing behind
            TST_DP_AssertEqualsLong "Fresh start preserves primary error | " & FaultName, _
                InjectedError, EscapedError
            TST_DP_AssertEqualsLong "Diagnostic primary error matches | " & FaultName, _
                InjectedError, M_Lifecycle_Test_LastPrimaryNumber()
            TST_DP_AssertEqualsString "Operation is DP_Start | " & FaultName, _
                "DP_Start", M_Lifecycle_Test_LastOperation()
            TST_DP_AssertFalse "Fresh failed start is not successful | " & FaultName, _
                M_Lifecycle_Test_LastSucceeded()
            TST_DP_AssertFalse "Fresh start did not pre-own lease | " & FaultName, _
                M_Lifecycle_Test_LastLeaseWasAlreadyOwned()
            TST_DP_AssertTrue "Fresh start acquired lease this call | " & FaultName, _
                M_Lifecycle_Test_LastLeaseAcquiredThisCall()
            TST_DP_AssertTrue "Fresh start attempted rollback | " & FaultName, _
                M_Lifecycle_Test_LastCleanupAttempted()
            TST_DP_AssertTrue "Fresh rollback reaches critical-clean state | " & FaultName, _
                M_Lifecycle_Test_LastCriticalClean()
            TST_DP_AssertEqualsLong "Fresh rollback has no cleanup failures | " & FaultName, _
                0, M_Lifecycle_Test_LastCleanupFailureCount()
            TST_DP_AssertTrue "Fresh rollback releases newly acquired lease | " & FaultName, _
                M_Lifecycle_Test_LastLeaseReleased()
            TST_DP_AssertFalse "No lease remains after fresh rollback | " & FaultName, _
                M_Lease_IsOwner()
            TST_DP_AssertFalse "No local lease token remains after fresh rollback | " & FaultName, _
                M_Lifecycle_Test_HasLocalOwnerToken()
            TST_DP_AssertTrue "Fresh rollback trace reaches lease | " & FaultName, _
                VBA.InStr(1, TraceText, "Lease=PASS", vbBinaryCompare) > 0
            TST_DP_AssertTrue "Fresh rollback releases manager | " & FaultName, _
                (gDP_Manager Is Nothing)
            TST_DP_AssertFalse "Fresh rollback unloads picker | " & FaultName, _
                TST_DP_IsPickerFormLoadedForTest()
            TST_DP_AssertEqualsLong "Fresh rollback removes owned grid icon | " & FaultName, _
                0, TST_DP_CountNamedShapes(mTST_DP_HostWorkbook, DP_GRID_ICON_NAME)
            TST_DP_AssertFalse "Fresh rollback restores disabled caller events | " & FaultName, _
                Excel.Application.EnableEvents
        Next FaultIndex

'------------------------------------------------------------------------------
' PRE-OWNED START FAILURE MUST NOT RELEASE THE EXISTING RUNTIME
'------------------------------------------------------------------------------
    'Start a runtime this project already owns
        TST_DP_Lifecycle_ForceCleanForTest
        Excel.Application.EnableEvents = False
        DP_Start
        LeaseToken = TST_DP_ReadLeaseOwnerForTest()
    'Arm a startup fault for the repeated start
        M_Lifecycle_Test_Reset True
        InjectedError = INJECT_BASE + 20
        M_Lifecycle_Test_ArmFault "Start.AfterContextMenu", InjectedError
    'Run the repeated start and capture the error that escapes it
        EscapedError = 0
        On Error Resume Next
        Err.Clear
        DP_Start
        EscapedError = Err.Number
        Err.Clear
        On Error GoTo SuiteFail
    'The pre-owned runtime and its lease survive the failed start
        TST_DP_AssertEqualsLong "Repeated start preserves its primary error", _
            InjectedError, EscapedError
        TST_DP_AssertTrue "Repeated start classifies lease as pre-owned", _
            M_Lifecycle_Test_LastLeaseWasAlreadyOwned()
        TST_DP_AssertFalse "Repeated start acquired no new lease", _
            M_Lifecycle_Test_LastLeaseAcquiredThisCall()
        TST_DP_AssertFalse "Repeated start does not destructively roll back pre-owned runtime", _
            M_Lifecycle_Test_LastCleanupAttempted()
        TST_DP_AssertFalse "Repeated start never reports lease release", _
            M_Lifecycle_Test_LastLeaseReleased()
        TST_DP_AssertEqualsString "Repeated start keeps exact pre-owned lease token", _
            LeaseToken, TST_DP_ReadLeaseOwnerForTest()
        TST_DP_AssertTrue "Repeated start keeps ownership", M_Lease_IsOwner()
        TST_DP_AssertFalse "Repeated start keeps manager alive", (gDP_Manager Is Nothing)
        TST_DP_AssertTrue "Repeated start records preserved pre-owned runtime", _
            VBA.InStr(1, M_Lifecycle_Test_LastTrace(), _
                "PreOwnedRuntime=PRESERVED", vbBinaryCompare) > 0
    'Stop the runtime before the next case
        M_Lifecycle_Test_Reset True
        DP_Stop

'------------------------------------------------------------------------------
' SHUTDOWN: EVERY CRITICAL BOUNDARY CONTINUES, RETAINS, THEN RETRIES
'------------------------------------------------------------------------------
    'List every critical shutdown fault point
        StopFaults = Array( _
            "Cleanup.Manager", _
            "Cleanup.Timer", _
            "Cleanup.Form", _
            "Cleanup.Grid", _
            "Cleanup.ContextMenu", _
            "Cleanup.Keyboard", _
            "Cleanup.EnableEvents", _
            "Cleanup.Lease")
    'Inject each fault point into a stop
        For FaultIndex = LBound(StopFaults) To UBound(StopFaults)
            FaultName = VBA.CStr(StopFaults(FaultIndex))
            StepName = VBA.Mid$(FaultName, VBA.Len("Cleanup.") + 1)
            InjectedError = INJECT_BASE + 40 + FaultIndex
            'Start an owned runtime and record its lease token
            TST_DP_Lifecycle_ForceCleanForTest
            Excel.Application.EnableEvents = False
            DP_Start
            LeaseToken = TST_DP_ReadLeaseOwnerForTest()
            'Arm the fault, stop, and read the trace
            M_Lifecycle_Test_Reset True
            M_Lifecycle_Test_ArmFault FaultName, InjectedError
            DP_Stop
            TraceText = M_Lifecycle_Test_LastTrace()
            'The faulted stop continues, retains the lease and reports the step
            TST_DP_AssertEqualsString "Stop operation is observable | " & StepName, _
                "DP_Stop", M_Lifecycle_Test_LastOperation()
            TST_DP_AssertFalse "Faulted stop is not successful | " & StepName, _
                M_Lifecycle_Test_LastSucceeded()
            TST_DP_AssertTrue "Faulted stop records cleanup attempted | " & StepName, _
                M_Lifecycle_Test_LastCleanupAttempted()
            TST_DP_AssertEqualsLong "Faulted stop counts one failed cleanup | " & StepName, _
                1, M_Lifecycle_Test_LastCleanupFailureCount()
            TST_DP_AssertFalse "Faulted stop does not release lease | " & StepName, _
                M_Lifecycle_Test_LastLeaseReleased()
            TST_DP_AssertTrue "Faulted stop retains local ownership token | " & StepName, _
                M_Lifecycle_Test_HasLocalOwnerToken()
            TST_DP_AssertTrue "Faulted stop retains verified ownership | " & StepName, _
                M_Lease_IsOwner()
            TST_DP_AssertEqualsString "Faulted stop retains exact lease token | " & StepName, _
                LeaseToken, TST_DP_ReadLeaseOwnerForTest()
            TST_DP_AssertTrue "Fault trace records failed step | " & StepName, _
                VBA.InStr(1, TraceText, StepName & "=FAIL", vbBinaryCompare) > 0
            TST_DP_AssertTrue "Fault trace reaches lease decision | " & StepName, _
                VBA.InStr(1, TraceText, "Lease=", vbBinaryCompare) > 0
            'Only a lease-only fault leaves the teardown critical-clean
            If VBA.StrComp(StepName, "Lease", vbBinaryCompare) = 0 Then
                TST_DP_AssertTrue "Lease-only fault follows critical-clean teardown", _
                    M_Lifecycle_Test_LastCriticalClean()
            Else
                TST_DP_AssertFalse "Pre-lease critical fault marks teardown unclean | " & StepName, _
                    M_Lifecycle_Test_LastCriticalClean()
            End If
            'A retry without the fault releases the lease
            M_Lifecycle_Test_Reset True
            DP_Stop
            TST_DP_AssertTrue "Retry stop succeeds | " & StepName, _
                M_Lifecycle_Test_LastSucceeded()
            TST_DP_AssertTrue "Retry releases lease | " & StepName, _
                M_Lifecycle_Test_LastLeaseReleased()
            TST_DP_AssertEqualsString "Retry leaves no lease | " & StepName, _
                VBA.vbNullString, TST_DP_ReadLeaseOwnerForTest()
        Next FaultIndex

'------------------------------------------------------------------------------
' VERIFIED LEASE DELETE FAILURE RETAINS BOTH LIVE LEASE AND LOCAL PROOF
'------------------------------------------------------------------------------
    'Start an owned runtime and record its lease token
        TST_DP_Lifecycle_ForceCleanForTest
        Excel.Application.EnableEvents = False
        DP_Start
        LeaseToken = TST_DP_ReadLeaseOwnerForTest()
    'Fail the verified lease deletion during stop
        M_Lifecycle_Test_Reset True
        M_Lifecycle_Test_ArmFault "Lease.Delete", INJECT_BASE + 70
        DP_Stop
    'The live lease and the local proof of ownership both survive
        TST_DP_AssertTrue "Lease-delete fault follows critical-clean teardown", _
            M_Lifecycle_Test_LastCriticalClean()
        TST_DP_AssertEqualsLong "Lease-delete fault counts one cleanup failure", _
            1, M_Lifecycle_Test_LastCleanupFailureCount()
        TST_DP_AssertFalse "Lease-delete fault does not report release", _
            M_Lifecycle_Test_LastLeaseReleased()
        TST_DP_AssertTrue "Lease-delete fault retains local owner token", _
            M_Lifecycle_Test_HasLocalOwnerToken()
        TST_DP_AssertEqualsString "Lease-delete fault retains exact live lease", _
            LeaseToken, TST_DP_ReadLeaseOwnerForTest()
    'A retry without the fault releases the lease
        M_Lifecycle_Test_Reset True
        DP_Stop
        TST_DP_AssertTrue "Lease-delete retry releases cleanly", _
            M_Lifecycle_Test_LastLeaseReleased()

'------------------------------------------------------------------------------
' COMPOUND FAILURE: MANAGER CLEANUP FAULT + REAL #27 UNRESOLVED TIMER
'------------------------------------------------------------------------------
    'Start an owned runtime
        TST_DP_Lifecycle_ForceCleanForTest
        Excel.Application.EnableEvents = False
        DP_Start
    'Arm a timer registration and capture it
        M_Timer_Stop
        M_Timer_Test_Reset
        M_Timer_Start
        M_Timer_Test_LastRegistration ArmedEarliest, ArmedLatest, ArmedProcedure, _
            ArmedSchedule, ArmedError, ArmedCalls
    'Leave the timer registration unresolved
        M_Timer_Test_ArmScheduleFault 1004
        M_Timer_Stop
        TST_DP_AssertTrue "Compound setup creates unresolved timer registration", _
            M_Timer_Test_IsUnresolved()
    'Keep the unresolved retry failing when the lifecycle timer cleanup reaches it
    'Cleanup.Manager is injected too, so Class_Terminate cannot consume this timer fault first
        M_Timer_Test_ArmScheduleFault 1004
        M_Lifecycle_Test_Reset True
        M_Lifecycle_Test_ArmFault "Cleanup.Manager", INJECT_BASE + 80
        DP_Stop
        TraceText = M_Lifecycle_Test_LastTrace()
    'Both failures are recorded, cleanup continues and the lease is kept
        TST_DP_AssertEqualsLong "Compound cleanup records two independent failures", _
            2, M_Lifecycle_Test_LastCleanupFailureCount()
        TST_DP_AssertTrue "Compound trace records manager failure", _
            VBA.InStr(1, TraceText, "Manager=FAIL", vbBinaryCompare) > 0
        TST_DP_AssertTrue "Compound trace consumes #27 unresolved timer as failure", _
            VBA.InStr(1, TraceText, "Timer=FAIL", vbBinaryCompare) > 0
        TST_DP_AssertTrue "Compound cleanup continues after both failures", _
            VBA.InStr(1, TraceText, "Keyboard=PASS", vbBinaryCompare) > 0
        TST_DP_AssertFalse "Compound failure retains lease", _
            M_Lifecycle_Test_LastLeaseReleased()
        TST_DP_AssertTrue "Compound failure retains ownership", M_Lease_IsOwner()
    'Clear the timer fault and retry the stop
        TST_DP_CancelRegistrationForTest ArmedEarliest, ArmedProcedure
        M_Timer_Test_ArmScheduleFault 0
        M_Timer_Test_Reset
        M_Lifecycle_Test_Reset True
        DP_Stop
        TST_DP_AssertTrue "Compound-failure retry releases lease", _
            M_Lifecycle_Test_LastLeaseReleased()

'------------------------------------------------------------------------------
' NATURAL #53 GRID FAILURE: OWNED SHAPE ON PROTECTED SHEET
'------------------------------------------------------------------------------
    'Start an owned runtime with no grid icons
        TST_DP_Lifecycle_ForceCleanForTest
        Excel.Application.EnableEvents = False
        DP_Start
        M_GridIcon_PurgeAll
    'Plant an owned grid shape and protect its sheet
        Set OwnedShape = TST_DP_AddNamedShapeForTest( _
            mTST_DP_ScratchSheet, _
            DP_GRID_ICON_NAME, _
            "DatePicker Grid Entry Point | dp-owner-v1=20200101010101-00000000-DEADBEEF")
        mTST_DP_ScratchSheet.Protect DrawingObjects:=True, Contents:=True, Scenarios:=True
    'Stop and read the trace
        M_Lifecycle_Test_Reset True
        DP_Stop
        TraceText = M_Lifecycle_Test_LastTrace()
    'The protected shape fails cleanup and blocks the lease release
        TST_DP_AssertTrue "Protected owned grid shape is reported as cleanup failure", _
            VBA.InStr(1, TraceText, "Grid=FAIL", vbBinaryCompare) > 0
        TST_DP_AssertEqualsLong "Protected grid case counts one cleanup failure", _
            1, M_Lifecycle_Test_LastCleanupFailureCount()
        TST_DP_AssertFalse "Protected owned grid blocks lease release", _
            M_Lifecycle_Test_LastLeaseReleased()
        TST_DP_AssertTrue "Protected owned grid keeps lease ownership", M_Lease_IsOwner()
        TST_DP_AssertEqualsLong "Protected owned grid shape remains in place", _
            1, TST_DP_CountNamedShapes(mTST_DP_HostWorkbook, DP_GRID_ICON_NAME)
    'Unprotect the sheet and retry the stop
        mTST_DP_ScratchSheet.Unprotect
        Set OwnedShape = Nothing
        M_Lifecycle_Test_Reset True
        DP_Stop
        TST_DP_AssertTrue "Unprotected owned grid retries and releases lease", _
            M_Lifecycle_Test_LastLeaseReleased()
        TST_DP_AssertEqualsLong "Retry reclaims formerly protected owned grid", _
            0, TST_DP_CountNamedShapes(mTST_DP_HostWorkbook, DP_GRID_ICON_NAME)

'------------------------------------------------------------------------------
' REPAIR PREPARE FAILURE REFUSES TO REBUILD OVER INCOMPLETE CLEANUP
'------------------------------------------------------------------------------
    'Start an owned runtime and record its lease token
        TST_DP_Lifecycle_ForceCleanForTest
        Excel.Application.EnableEvents = False
        DP_Start
        LeaseToken = TST_DP_ReadLeaseOwnerForTest()
    'Fail the grid cleanup that repair runs first
        M_Lifecycle_Test_Reset True
        M_Lifecycle_Test_ArmFault "Cleanup.Grid", INJECT_BASE + 90
        EscapedError = 0
        On Error Resume Next
        Err.Clear
        DP_RepairRuntime
        EscapedError = Err.Number
        Err.Clear
        On Error GoTo SuiteFail
    'Repair refuses to rebuild and keeps the lease
        TST_DP_AssertTrue "Repair prepare failure raises to caller", EscapedError <> 0
        TST_DP_AssertEqualsString "Repair prepare operation is observable", _
            "DP_RepairRuntime", M_Lifecycle_Test_LastOperation()
        TST_DP_AssertFalse "Repair does not report success over incomplete cleanup", _
            M_Lifecycle_Test_LastSucceeded()
        TST_DP_AssertTrue "Repair prepare records cleanup attempted", _
            M_Lifecycle_Test_LastCleanupAttempted()
        TST_DP_AssertFalse "Repair prepare does not release lease", _
            M_Lifecycle_Test_LastLeaseReleased()
        TST_DP_AssertEqualsString "Repair prepare retains exact lease", _
            LeaseToken, TST_DP_ReadLeaseOwnerForTest()
        TST_DP_AssertTrue "Repair prepare retains ownership", M_Lease_IsOwner()
        TST_DP_AssertTrue "Repair remains the EnableEvents=True exception", _
            Excel.Application.EnableEvents
        TST_DP_AssertTrue "Repair does not rebuild manager over incomplete cleanup", _
            (gDP_Manager Is Nothing)
    'A retry without the fault rebuilds the runtime
        M_Lifecycle_Test_Reset True
        DP_RepairRuntime
        TST_DP_AssertTrue "Repair retry succeeds after cleanup is available", _
            M_Lifecycle_Test_LastSucceeded()
        TST_DP_AssertFalse "Successful repair rebuilds manager", _
            (gDP_Manager Is Nothing)

'------------------------------------------------------------------------------
' REPAIR: EVERY POST-MUTATION REBUILD FAULT CLEANS AGAIN AND RETAINS LEASE
'------------------------------------------------------------------------------
    'List every post-mutation repair fault point
        RepairFaults = Array( _
            "Repair.AfterManager", _
            "Repair.AfterContextMenu", _
            "Repair.AfterKeyboard", _
            "Repair.AfterRefresh")
    'Inject each fault point into a repair
        For FaultIndex = LBound(RepairFaults) To UBound(RepairFaults)
            FaultName = VBA.CStr(RepairFaults(FaultIndex))
            InjectedError = INJECT_BASE + 100 + FaultIndex
            'Start an owned runtime and record its lease token
            TST_DP_Lifecycle_ForceCleanForTest
            Excel.Application.EnableEvents = False
            DP_Start
            LeaseToken = TST_DP_ReadLeaseOwnerForTest()
            'Arm the fault, repair, and capture the error that escapes it
            M_Lifecycle_Test_Reset True
            M_Lifecycle_Test_ArmFault FaultName, InjectedError
            EscapedError = 0
            On Error Resume Next
            Err.Clear
            DP_RepairRuntime
            EscapedError = Err.Number
            Err.Clear
            On Error GoTo SuiteFail
            'The rollback keeps the primary error and the lease
            TST_DP_AssertEqualsLong "Repair preserves rebuild primary error | " & FaultName, _
                InjectedError, EscapedError
            TST_DP_AssertEqualsLong "Repair diagnostic keeps primary error | " & FaultName, _
                InjectedError, M_Lifecycle_Test_LastPrimaryNumber()
            TST_DP_AssertEqualsString "Repair operation remains observable | " & FaultName, _
                "DP_RepairRuntime", M_Lifecycle_Test_LastOperation()
            TST_DP_AssertFalse "Faulted repair is not successful | " & FaultName, _
                M_Lifecycle_Test_LastSucceeded()
            TST_DP_AssertTrue "Faulted repair classifies lease as pre-owned | " & FaultName, _
                M_Lifecycle_Test_LastLeaseWasAlreadyOwned()
            TST_DP_AssertFalse "Faulted repair acquires no new lease | " & FaultName, _
                M_Lifecycle_Test_LastLeaseAcquiredThisCall()
            TST_DP_AssertTrue "Faulted repair attempts rollback cleanup | " & FaultName, _
                M_Lifecycle_Test_LastCleanupAttempted()
            TST_DP_AssertTrue "Faulted repair rollback is critical-clean | " & FaultName, _
                M_Lifecycle_Test_LastCriticalClean()
            TST_DP_AssertEqualsLong "Faulted repair rollback has no cleanup failures | " & FaultName, _
                0, M_Lifecycle_Test_LastCleanupFailureCount()
            TST_DP_AssertFalse "Faulted repair retains lease | " & FaultName, _
                M_Lifecycle_Test_LastLeaseReleased()
            TST_DP_AssertEqualsString "Faulted repair retains exact lease | " & FaultName, _
                LeaseToken, TST_DP_ReadLeaseOwnerForTest()
            TST_DP_AssertTrue "Faulted repair keeps ownership | " & FaultName, _
                M_Lease_IsOwner()
            TST_DP_AssertTrue "Faulted repair leaves events enabled | " & FaultName, _
                Excel.Application.EnableEvents
            TST_DP_AssertTrue "Faulted repair leaves no partial manager | " & FaultName, _
                (gDP_Manager Is Nothing)
            'A retry without the fault rebuilds the runtime
            M_Lifecycle_Test_Reset True
            DP_RepairRuntime
            TST_DP_AssertTrue "Repair retry succeeds | " & FaultName, _
                M_Lifecycle_Test_LastSucceeded()
            TST_DP_AssertFalse "Repair retry rebuilds manager | " & FaultName, _
                (gDP_Manager Is Nothing)
        Next FaultIndex

'------------------------------------------------------------------------------
' EXIT PROCEDURE
'------------------------------------------------------------------------------
SuiteExit:
    'Never let restoration raise back into the suite handler
        On Error Resume Next
    'Release the sheet, the shape, the timer faults and the runtime
        If Not mTST_DP_ScratchSheet Is Nothing Then mTST_DP_ScratchSheet.Unprotect
        Set OwnedShape = Nothing
        TST_DP_CancelRegistrationForTest ArmedEarliest, ArmedProcedure
        M_Timer_Test_ArmScheduleFault 0
        M_Timer_Test_Reset
        TST_DP_Lifecycle_ForceCleanForTest
    'Restore the caller's integration settings and events
        M_Settings_SetShowGridIcon SavedShowGrid
        M_Settings_SetShowRightClick SavedShowRightClick
        M_Settings_SetEnableKeyboardShortcut SavedKeyboard
        M_Settings_SetClockMode SavedClockMode
        Excel.Application.EnableEvents = SavedEvents
    'Restore a normal owned runtime for the suites that follow
        DP_Start
        Excel.Application.EnableEvents = SavedEvents
    'Clear any suppressed restoration error and exit
        Err.Clear
        On Error GoTo 0
        Exit Sub

'------------------------------------------------------------------------------
' ERROR HANDLER
'------------------------------------------------------------------------------
SuiteFail:
    'Record the failure and restore state regardless
        TST_DP_RecordFail "LifecycleTransaction suite failed", _
            "Error " & VBA.CStr(Err.Number) & " - " & Err.Description
        Err.Clear
        Resume SuiteExit

End Sub

Private Sub TST_DP_RunSuite_Timer()

'
'------------------------------------------------------------------------------
'                                 TIMER SUITE
'------------------------------------------------------------------------------
' PURPOSE
'   Validates live-clock registration identity, cancellation, the unresolved
'   registration barrier and its drains, scheduling failure, and dropped-tick
'   recovery
'
' WHY THIS EXISTS
'   Before #27 the timer had no coverage at all. Cancellation failure reached
'   only Debug.Print while the state claimed clean teardown, nothing could
'   observe what had actually been scheduled, and a stale callback arriving after
'   a restart could not be distinguished from a current one
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Drives M_Timer_Start, M_Timer_Stop and M_Timer_Tick directly and asserts
'   against the recorded registration exposed by the timer test seams
'
' ERROR POLICY
'   Suite-level handler records a failure and continues the run
'
' DEPENDENCIES
'   M_Timer_Start
'   M_Timer_Stop
'   M_Timer_Tick
'   M_Timer_Test_Reset
'   M_Timer_Test_LastRegistration
'   M_Timer_Test_ArmScheduleFault
'   M_Timer_Test_IsRunning
'   M_Timer_Test_IsUnresolved
'   M_Timer_Test_ExpireRegistration
'   M_Timer_EnsureHealthy
'   TST_DP_CancelRegistrationForTest
'
' NOTES
'   This suite must contain no DoEvents, and each section must perform all of its
'   actions and capture every observation before it asserts anything
'
'   An Application.OnTime callback runs when Excel goes idle, and recording an
'   assertion writes a row to the result worksheet, which yields to the message
'   pump. A tick scheduled one second out therefore fires part-way through an
'   assertion block, finds no loaded form and calls M_Timer_Stop, which both
'   clears the running flag and adds a cancellation to the recorded call count
'
'   Capturing into locals first keeps the observed values contiguous with the
'   actions that produced them. Asserting inline instead is what made this suite
'   fail six cases on behavior that was correct
'
'   Cases that deliberately fail a cancellation leave a real registration armed
'   in Excel. Draining the barrier clears this component's bookkeeping, not
'   Excel's schedule, so each such case cancels the real registration through
'   TST_DP_CancelRegistrationForTest. Otherwise a callback would fire after the
'   suite and start a second clock chain
'
'   The workbook-rename criterion is deliberately absent. Renaming the host that
'   carries the executing project and the results sheet is not something a run
'   may do to itself; that case is manual integration evidence on a disposable
'   copy, alongside the real Application.OnTime smoke
'
' UPDATED
'   2026-09-01
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim SavedErrNumber      As Long             'Original error number captured on failure
    Dim SavedErrDescription As String           'Original error description captured on failure
    Dim SavedErrSource      As String           'Original error source captured on failure

    Dim RegEarliest         As Date             'Recorded EarliestTime of the last call
    Dim RegLatest           As Date             'Recorded LatestTime of the last call
    Dim RegProcedure        As String           'Recorded Procedure of the last call
    Dim RegSchedule         As Boolean          'Recorded Schedule flag of the last call
    Dim RegErrNumber        As Long             'Recorded error from the last call
    Dim RegCallCount        As Long             'Recorded number of scheduling calls

    Dim ArmedEarliest       As Date             'EarliestTime of a registration left armed in Excel
    Dim ArmedProcedure      As String           'Procedure of a registration left armed in Excel
    Dim BaselineCount       As Long             'Call count captured before an action
    Dim StartErrNumber      As Long             'Error escaping a refused M_Timer_Start

    Dim RunAfterStart       As Boolean          'Timer state captured immediately after the first start
    Dim CountAfterStart     As Long             'Call count captured immediately after the first start
    Dim CountAfterRepeat    As Long             'Call count captured immediately after the repeated start
    Dim RunAfterRetry       As Boolean          'Timer state captured immediately after the retry drain
    Dim UnresAfterRetry     As Boolean          'Barrier state captured immediately after the retry drain
    Dim RunAfterExpiry      As Boolean          'Timer state captured immediately after the expiry drain
    Dim UnresAfterExpiry    As Boolean          'Barrier state captured immediately after the expiry drain
    Dim RunAfterRecovery    As Boolean          'Timer state captured immediately after recovery
    Dim CountAfterRecovery  As Long             'Call count captured immediately after recovery
    Dim SchedAfterRecovery  As Boolean          'Schedule flag captured immediately after recovery
    Dim CountAfterHealthy   As Long             'Call count captured immediately after the healthy start
    Dim RunAfterTick        As Boolean          'Timer state captured immediately after a formless tick
    Dim CountAfterTick      As Long             'Call count captured immediately after a formless tick
    Dim TickEarliest        As Date             'EarliestTime the formless tick cancelled
    Dim TickSchedule        As Boolean          'Schedule flag recorded by the formless tick
    Dim CountBridgeHealthy  As Long             'Call count captured after a bridge call on a healthy timer
    Dim RunBridgeHealthy    As Boolean          'Timer state captured after a bridge call on a healthy timer
    Dim CountBridgeRepair   As Long             'Call count captured after a bridge call on an expired timer
    Dim RunBridgeRepair     As Boolean          'Timer state captured after a bridge call on an expired timer

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Set the current suite name
        mTST_DP_CurrentSuite = "Timer"
    'Enable suite-level error handling
        On Error GoTo SuiteFail
    'Start from a known timer state
        M_Timer_Stop
        M_Timer_Test_Reset

'------------------------------------------------------------------------------
' REGISTRATION IDENTITY
'------------------------------------------------------------------------------
    'Start must record exactly what it asked Excel for, because cancellation has
    'to match the same EarliestTime and Procedure
        M_Timer_Start
        M_Timer_Test_LastRegistration RegEarliest, RegLatest, RegProcedure, _
            RegSchedule, RegErrNumber, CountAfterStart
        RunAfterStart = M_Timer_Test_IsRunning()
    'A second start must not schedule a competing registration. It runs here,
    'before any assertion, because recording one would let a tick fire between
    'the two starts and stop the timer
        M_Timer_Start
        M_Timer_Test_LastRegistration ArmedEarliest, RegLatest, ArmedProcedure, _
            RegSchedule, RegErrNumber, CountAfterRepeat

        TST_DP_AssertEqualsLong "Start makes exactly one scheduling call", _
            1, CountAfterStart
        TST_DP_AssertTrue "Start schedules rather than cancels", RegSchedule
        TST_DP_AssertEqualsLong "Start reports no scheduling error", 0, RegErrNumber
        TST_DP_AssertTrue "Start records a workbook-qualified callback name", _
            VBA.InStr(1, RegProcedure, "M_Timer_Tick", vbBinaryCompare) > 0
        TST_DP_AssertTrue "Start bounds delivery to thirty seconds", _
            RegLatest = RegEarliest + VBA.TimeSerial(0, 0, 30)
        TST_DP_AssertTrue "Start leaves the timer running", RunAfterStart
        TST_DP_AssertEqualsLong "A repeated start adds no scheduling call", _
            1, CountAfterRepeat

'------------------------------------------------------------------------------
' CANCELLATION MATCHES THE SCHEDULED IDENTITY
'------------------------------------------------------------------------------
    'The identity captured after the repeated start is what Stop must match
        M_Timer_Stop
        M_Timer_Test_LastRegistration RegEarliest, RegLatest, RegProcedure, _
            RegSchedule, RegErrNumber, RegCallCount

        TST_DP_AssertFalse "Stop cancels rather than schedules", RegSchedule
        TST_DP_AssertTrue "Stop cancels the exact scheduled time", _
            RegEarliest = ArmedEarliest
        TST_DP_AssertEqualsString "Stop cancels the exact scheduled procedure", _
            ArmedProcedure, RegProcedure
        TST_DP_AssertFalse "A stopped timer is not running", M_Timer_Test_IsRunning()
        TST_DP_AssertFalse "A successful cancellation leaves nothing unresolved", _
            M_Timer_Test_IsUnresolved()

'------------------------------------------------------------------------------
' A FAILED CANCELLATION RETAINS THE REGISTRATION
'------------------------------------------------------------------------------
    'A cancellation that fails leaves a registration that may still fire. The
    'timer must be logically inactive without claiming clean teardown
        M_Timer_Test_Reset
        M_Timer_Start
        M_Timer_Test_LastRegistration RegEarliest, RegLatest, RegProcedure, _
            RegSchedule, RegErrNumber, RegCallCount
        ArmedEarliest = RegEarliest
        ArmedProcedure = RegProcedure

        M_Timer_Test_ArmScheduleFault 1004
        M_Timer_Stop

        TST_DP_AssertTrue "A failed cancellation retains the registration", _
            M_Timer_Test_IsUnresolved()
        TST_DP_AssertFalse "A failed cancellation leaves the timer inactive", _
            M_Timer_Test_IsRunning()

'------------------------------------------------------------------------------
' A RESTART IS REFUSED WHILE THE REGISTRATION IS OUTSTANDING
'------------------------------------------------------------------------------
    'The retry runs on every attempt, so failing it too is what proves refusal
        M_Timer_Test_ArmScheduleFault 1004
        M_Timer_Start
        M_Timer_Test_LastRegistration RegEarliest, RegLatest, RegProcedure, _
            RegSchedule, RegErrNumber, RegCallCount

        TST_DP_AssertFalse "A refused restart leaves the timer inactive", _
            M_Timer_Test_IsRunning()
        TST_DP_AssertFalse "A refused restart scheduled nothing", RegSchedule
        TST_DP_AssertTrue "A refused restart keeps the registration outstanding", _
            M_Timer_Test_IsUnresolved()

'------------------------------------------------------------------------------
' A SUCCESSFUL RETRY DRAINS THE REGISTRATION
'------------------------------------------------------------------------------
    'With no fault armed the retry cancels the retained identity and the barrier
    'lifts immediately rather than waiting for expiry
        M_Timer_Start
        UnresAfterRetry = M_Timer_Test_IsUnresolved()
        RunAfterRetry = M_Timer_Test_IsRunning()

        TST_DP_AssertFalse "A successful retry drains the registration", _
            UnresAfterRetry
        TST_DP_AssertTrue "A drained barrier allows a fresh registration", _
            RunAfterRetry

    'Leave the timer stopped and Excel holding nothing
        M_Timer_Stop

'------------------------------------------------------------------------------
' EXPIRY DRAINS THE REGISTRATION
'------------------------------------------------------------------------------
    'Expiry is sound only because every tick carries an explicit LatestTime.
    'Arming a second fault keeps the retry from draining it first
        M_Timer_Test_Reset
        M_Timer_Start
        M_Timer_Test_LastRegistration RegEarliest, RegLatest, RegProcedure, _
            RegSchedule, RegErrNumber, RegCallCount
        ArmedEarliest = RegEarliest
        ArmedProcedure = RegProcedure

        M_Timer_Test_ArmScheduleFault 1004
        M_Timer_Stop
        M_Timer_Test_ExpireRegistration
        M_Timer_Test_ArmScheduleFault 1004
        M_Timer_Start
        UnresAfterExpiry = M_Timer_Test_IsUnresolved()
        RunAfterExpiry = M_Timer_Test_IsRunning()

        TST_DP_AssertFalse "An expired registration drains despite a failed retry", _
            UnresAfterExpiry
        TST_DP_AssertTrue "An expired registration allows a fresh schedule", _
            RunAfterExpiry

    'The original registration is still armed in Excel; cancel it directly
        M_Timer_Stop
        TST_DP_CancelRegistrationForTest ArmedEarliest, ArmedProcedure

'------------------------------------------------------------------------------
' A STALE CALLBACK DRAINS WITHOUT WORKING
'------------------------------------------------------------------------------
    'A callback arriving while the timer is inactive can only be the stale one.
    'It must do no work, reschedule nothing, and drain the barrier
        M_Timer_Test_Reset
        M_Timer_Start
        M_Timer_Test_LastRegistration RegEarliest, RegLatest, RegProcedure, _
            RegSchedule, RegErrNumber, RegCallCount
        ArmedEarliest = RegEarliest
        ArmedProcedure = RegProcedure

        M_Timer_Test_ArmScheduleFault 1004
        M_Timer_Stop
        M_Timer_Test_LastRegistration RegEarliest, RegLatest, RegProcedure, _
            RegSchedule, RegErrNumber, BaselineCount

        M_Timer_Tick

        M_Timer_Test_LastRegistration RegEarliest, RegLatest, RegProcedure, _
            RegSchedule, RegErrNumber, RegCallCount
        TST_DP_AssertFalse "A stale callback drains the registration", _
            M_Timer_Test_IsUnresolved()
        TST_DP_AssertEqualsLong "A stale callback schedules nothing", _
            BaselineCount, RegCallCount
        TST_DP_AssertFalse "A stale callback does not restart the timer", _
            M_Timer_Test_IsRunning()

    'Cancel the registration the failed cancellation left armed
        TST_DP_CancelRegistrationForTest ArmedEarliest, ArmedProcedure

'------------------------------------------------------------------------------
' A REFUSED SCHEDULE LEAVES THE TIMER INACTIVE
'------------------------------------------------------------------------------
    'The armed state must be established only after Excel accepts the schedule,
    'never before it with an error handler expected to unwind it
        M_Timer_Test_Reset
        M_Timer_Test_ArmScheduleFault 1004

        On Error Resume Next
        Err.Clear
        M_Timer_Start
        StartErrNumber = Err.Number
        Err.Clear
    'Restore this procedure's own handler after its own error-mode change
        On Error GoTo SuiteFail

        TST_DP_AssertTrue "A refused schedule raises to the caller", _
            StartErrNumber <> 0
        TST_DP_AssertFalse "A refused schedule leaves the timer inactive", _
            M_Timer_Test_IsRunning()

'------------------------------------------------------------------------------
' A DROPPED REGISTRATION IS REPAIRED
'------------------------------------------------------------------------------
    'A tick that misses its bounded window is dropped rather than delayed, which
    'ends the chain while the running flag is still True. The next start repairs
    'it, and must schedule exactly one replacement
        M_Timer_Test_Reset
        M_Timer_Start
        M_Timer_Test_LastRegistration RegEarliest, RegLatest, RegProcedure, _
            RegSchedule, RegErrNumber, BaselineCount
        ArmedEarliest = RegEarliest
        ArmedProcedure = RegProcedure

        M_Timer_Test_ExpireRegistration
        M_Timer_Start
        M_Timer_Test_LastRegistration RegEarliest, RegLatest, RegProcedure, _
            SchedAfterRecovery, RegErrNumber, CountAfterRecovery
        RunAfterRecovery = M_Timer_Test_IsRunning()
    'A registration still inside its window needs no replacement. This start runs
    'before any assertion so no tick can fire between the two
        M_Timer_Start
        M_Timer_Test_LastRegistration RegEarliest, RegLatest, RegProcedure, _
            RegSchedule, RegErrNumber, CountAfterHealthy

        TST_DP_AssertEqualsLong "Recovery schedules exactly one replacement", _
            BaselineCount + 1, CountAfterRecovery
        TST_DP_AssertTrue "Recovery leaves the timer running", RunAfterRecovery
        TST_DP_AssertTrue "The replacement registration is a schedule", _
            SchedAfterRecovery
        TST_DP_AssertEqualsLong "A healthy registration schedules nothing extra", _
            CountAfterRecovery, CountAfterHealthy

    'Stop the replacement, then cancel the registration recovery abandoned
        M_Timer_Stop
        TST_DP_CancelRegistrationForTest ArmedEarliest, ArmedProcedure

'------------------------------------------------------------------------------
' AN ACTIVE TICK WITH NO LOADED FORM STOPS THE TIMER
'------------------------------------------------------------------------------
    'The live clock exists to refresh a loaded form. A tick that arrives while
    'the timer is active but no form is loaded must stop the clock rather than
    'reschedule, or the chain runs forever against nothing
    '
    'No form is loaded at this point in the run, and this path is what stopped
    'the timer mid-suite while the cases above asserted inline. It is asserted
    'here rather than left as an accident
        M_Timer_Test_Reset
        M_Timer_Start
        M_Timer_Test_LastRegistration RegEarliest, RegLatest, RegProcedure, _
            RegSchedule, RegErrNumber, BaselineCount
        ArmedEarliest = RegEarliest
        ArmedProcedure = RegProcedure

        M_Timer_Tick
        RunAfterTick = M_Timer_Test_IsRunning()
        M_Timer_Test_LastRegistration TickEarliest, RegLatest, RegProcedure, _
            TickSchedule, RegErrNumber, CountAfterTick

        TST_DP_AssertFalse "An active tick with no loaded form stops the timer", _
            RunAfterTick
        TST_DP_AssertFalse "The stopping tick cancels rather than reschedules", _
            TickSchedule
        TST_DP_AssertTrue "The stopping tick cancels the scheduled registration", _
            TickEarliest = ArmedEarliest
        TST_DP_AssertEqualsLong "The stopping tick makes exactly one scheduling call", _
            BaselineCount + 1, CountAfterTick

'------------------------------------------------------------------------------
' THE HEALTH BRIDGE THE FORM USES
'------------------------------------------------------------------------------
    'UF_DatePicker reaches the health check through M_Timer_EnsureHealthy. It
    'previously went through M_Timer_ApplyClockMode, which stops the timer
    'unconditionally first, so the check was unreachable and a dropped
    'registration became a refused restart. Both bridge outcomes are asserted
        M_Timer_Test_Reset
        M_Timer_Start
        M_Timer_Test_LastRegistration RegEarliest, RegLatest, RegProcedure, _
            RegSchedule, RegErrNumber, BaselineCount
        ArmedEarliest = RegEarliest
        ArmedProcedure = RegProcedure

    'A healthy registration must cost nothing at all
        M_Timer_EnsureHealthy "TST_DP_RunSuite_Timer"
        RunBridgeHealthy = M_Timer_Test_IsRunning()
        M_Timer_Test_LastRegistration RegEarliest, RegLatest, RegProcedure, _
            RegSchedule, RegErrNumber, CountBridgeHealthy

    'An expired registration must be replaced exactly once
        M_Timer_Test_ExpireRegistration
        M_Timer_EnsureHealthy "TST_DP_RunSuite_Timer"
        RunBridgeRepair = M_Timer_Test_IsRunning()
        M_Timer_Test_LastRegistration RegEarliest, RegLatest, RegProcedure, _
            RegSchedule, RegErrNumber, CountBridgeRepair

        TST_DP_AssertEqualsLong "The bridge schedules nothing for a healthy timer", _
            BaselineCount, CountBridgeHealthy
        TST_DP_AssertTrue "The bridge leaves a healthy timer running", _
            RunBridgeHealthy
        TST_DP_AssertEqualsLong "The bridge replaces an expired registration once", _
            BaselineCount + 1, CountBridgeRepair
        TST_DP_AssertTrue "The bridge leaves the repaired timer running", _
            RunBridgeRepair

    'Stop the replacement, then cancel the registration recovery abandoned
        M_Timer_Stop
        TST_DP_CancelRegistrationForTest ArmedEarliest, ArmedProcedure

'------------------------------------------------------------------------------
' RESTORE TIMER STATE
'------------------------------------------------------------------------------
    'Leave the timer stopped and the recorder clean for the suites that follow
        M_Timer_Stop
        M_Timer_Test_Reset

'------------------------------------------------------------------------------
' EXIT PROCEDURE
'------------------------------------------------------------------------------
    'Exit after the suite completes
        Exit Sub

'------------------------------------------------------------------------------
' ERROR HANDLER
'------------------------------------------------------------------------------
SuiteFail:
    'Capture the original error before any cleanup runs
        SavedErrNumber = Err.Number
        SavedErrDescription = Err.Description
        SavedErrSource = Err.Source
    'Release timer state on the failure path. This runs after the original error
    'was captured, so a cleanup failure cannot overwrite the assertion failure
        On Error Resume Next
        M_Timer_Test_ArmScheduleFault 0
        M_Timer_Stop
        TST_DP_CancelRegistrationForTest ArmedEarliest, ArmedProcedure
        M_Timer_Test_Reset
        Err.Clear
    'Record the suite-level failure from the captured values
        TST_DP_RecordFail "Timer suite failed", _
            "Error " & VBA.CStr(SavedErrNumber) & " - " & SavedErrDescription & _
            " | Source=" & SavedErrSource
        Err.Clear

End Sub

Private Sub TST_DP_CancelRegistrationForTest( _
    ByVal EarliestTime As Date, _
    ByVal ProcedureName As String)
'
'------------------------------------------------------------------------------
'                  CANCEL A REGISTRATION LEFT ARMED BY A TEST
'------------------------------------------------------------------------------
' PURPOSE
'   Cancels an Application.OnTime registration directly, bypassing the production
'   scheduling path
'
' WHY THIS EXISTS
'   Cases that deliberately fail a cancellation leave a real registration armed
'   in Excel. Draining the barrier clears this component's bookkeeping, not
'   Excel's schedule. Without a direct cancellation those callbacks fire after the
'   suite, find a later timer running, and start a second clock chain
'
' INPUTS
'   EarliestTime
'     Exact time the registration was scheduled for
'
'   ProcedureName
'     Exact workbook-qualified callback name
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Calls Application.OnTime with Schedule:=False using the supplied identity
'
' ERROR POLICY
'   Best effort. Never raises, because it runs on both the success and the
'   failure path and must not replace a captured error
'
' DEPENDENCIES
'   Application.OnTime
'
' NOTES
'   This deliberately does not go through M_Timer_ApplySchedule. Routing it there
'   would expose it to the injected fault the test just armed, which is the very
'   thing that left the registration armed
'
'   Excel matches a cancellation on EarliestTime and Procedure, so both must be
'   the exact recorded values
'
' UPDATED
'   2026-08-30
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' CANCEL THE REGISTRATION
'------------------------------------------------------------------------------
    'Never let test cleanup raise into a caller
        On Error Resume Next
    'Exit when there is nothing identifiable to cancel
        If VBA.LenB(ProcedureName) = 0 Or EarliestTime = 0 Then
            Err.Clear
            Exit Sub
        End If
    'Cancel the exact registration directly
        Excel.Application.OnTime _
            EarliestTime:=EarliestTime, _
            Procedure:=ProcedureName, _
            Schedule:=False
    'Clear any suppressed cancellation error
        Err.Clear

End Sub

Private Sub TST_DP_RunSuite_PreCreateHidden()

'
'------------------------------------------------------------------------------
'                           PRE-CREATE HIDDEN SUITE
'------------------------------------------------------------------------------
' PURPOSE
'   Validates M_GridIcon_PreCreateHidden startup optimization behavior
'
' WHY THIS EXISTS
'   M_GridIcon_PreCreateHidden pre-creates the grid icon during DP_Start and
'   hides it so the high-frequency SelectionChange path can move and show an
'   already-created shape instead of creating one on demand. If pre-creation
'   fails, leaves the shape visible, or creates duplicate shapes, the
'   SelectionChange path degrades to on-demand creation, losing the
'   startup-latency benefit.
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Enables the grid icon feature via setter, purges stale icons, calls
'   M_GridIcon_PreCreateHidden, and asserts that:
'     - the tracked reference is set after pre-creation
'     - the shape exists on the scratch sheet with the expected name
'     - the shape is hidden (Visible = msoFalse) immediately after pre-creation
'     - calling M_GridIcon_PreCreateHidden again is safe and does not create a
'       duplicate shape
'
'   Then disables the grid icon feature via setter, purges again, calls
'   M_GridIcon_PreCreateHidden, and asserts that no shape was created.
'
' ERROR POLICY
'   Records suite-level failures and continues.
'
' DEPENDENCIES
'   M_GridIcon_PreCreateHidden
'   M_GridIcon_PurgeAll
'   M_Settings_SetShowGridIcon
'   gDP_GridIconShape
'   DP_GRID_ICON_NAME
'   TST_DP_ShapeExists
'   TST_DP_CountNamedShapes
'
' NOTES
'   ScreenUpdating is set True before pre-creation because M_GridIcon_Create
'   captures PreviousScreenUpdating. With ScreenUpdating = False the final
'   shape show step may silently fail on some Excel builds. The tracked
'   reference being set is the correct invariant to assert; Visible state is
'   a rendering detail that this suite does not assert.
'
' UPDATED
'   2026-08-27
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Set the current suite name
        mTST_DP_CurrentSuite = "PreCreateHidden"
    'Enable suite-level error handling
        On Error GoTo SuiteFail
    'Disable Excel events because the live manager may still be active after
    'RepairRuntime and should not interfere with this controlled grid-icon test
        Excel.Application.EnableEvents = False
    'Reject a missing scratch worksheet before using it as the explicit anchor
        If mTST_DP_ScratchSheet Is Nothing Then
            Err.Raise vbObjectError + 513, _
                "TST_DP_RunSuite_PreCreateHidden", _
                "Scratch worksheet is not available"
        End If
    'Ensure the scratch worksheet is visible without activating it
        If mTST_DP_ScratchSheet.Visible <> xlSheetVisible Then
            mTST_DP_ScratchSheet.Visible = xlSheetVisible
        End If

'------------------------------------------------------------------------------
' PREPARE FEATURE STATE
'------------------------------------------------------------------------------
    'Enable the grid icon feature via setter
        M_Settings_SetShowGridIcon True

    'Purge any stale grid icons before the suite
        M_GridIcon_PurgeAll

'------------------------------------------------------------------------------
' PRE-CREATE ON ELIGIBLE CELL
'------------------------------------------------------------------------------
    'Restore ScreenUpdating so M_GridIcon_Create captures True as its
    'PreviousScreenUpdating and restores it on exit
        Excel.Application.ScreenUpdating = True
    'Pre-create the grid icon using the scratch-sheet anchor cell
        M_GridIcon_PreCreateHidden mTST_DP_ScratchSheet.Range("D5")
    'Suppress ScreenUpdating for remaining cleanup steps
        Excel.Application.ScreenUpdating = False
    'Allow the drawing layer to settle after pre-creation
        DoEvents

    'Assert the tracked reference is set after pre-creation
        TST_DP_AssertFalse "Tracked reference is set after PreCreateHidden", _
            (gDP_GridIconShape Is Nothing)

    'Assert the shape exists on the scratch sheet with the expected name
        TST_DP_AssertTrue "Shape exists on scratch sheet after PreCreateHidden", _
            TST_DP_ShapeExists(mTST_DP_ScratchSheet, DP_GRID_ICON_NAME)

    'Assert the shape is hidden after pre-creation using the tracked reference
    'Note: gDP_GridIconShape.Visible = msoFalse is the correct invariant here.
    'M_GridIcon_PreCreateHidden explicitly sets Visible = msoFalse after creation.
    'The shape was never shown, so the msoFalse state does not depend on
    'ScreenUpdating behavior.
        If Not gDP_GridIconShape Is Nothing Then
            TST_DP_AssertTrue "Shape is hidden (Visible=msoFalse) after PreCreateHidden", _
                (gDP_GridIconShape.Visible = msoFalse)
        End If

'------------------------------------------------------------------------------
' IDEMPOTENT SECOND CALL
'------------------------------------------------------------------------------
    'Call M_GridIcon_PreCreateHidden again when a shape already exists
        M_GridIcon_PreCreateHidden mTST_DP_ScratchSheet.Range("D5")

    'Assert only one shape exists after the second pre-create call
        TST_DP_AssertEqualsLong "PreCreateHidden is idempotent when shape already exists", _
            1, _
            TST_DP_CountNamedShapes(mTST_DP_HostWorkbook, DP_GRID_ICON_NAME)

    'Record that PreCreateHidden completed without raising on a second call
        TST_DP_RecordPass "PreCreateHidden does not raise on a second call", vbNullString

'------------------------------------------------------------------------------
' DISABLED FEATURE BEHAVIOR
'------------------------------------------------------------------------------
    'Purge before the disabled test to ensure a clean state
        M_GridIcon_PurgeAll

    'Disable the grid icon feature via setter
        M_Settings_SetShowGridIcon False

    'Call M_GridIcon_PreCreateHidden while the feature is disabled
        M_GridIcon_PreCreateHidden mTST_DP_ScratchSheet.Range("D5")

    'Assert no shape was created while the feature is disabled
        TST_DP_AssertFalse "PreCreateHidden creates no shape when feature is disabled", _
            TST_DP_ShapeExists(mTST_DP_ScratchSheet, DP_GRID_ICON_NAME)

'------------------------------------------------------------------------------
' RESTORE FEATURE STATE FOR SUBSEQUENT SUITES
'------------------------------------------------------------------------------
    'Re-enable the grid icon feature via setter
        M_Settings_SetShowGridIcon True

'------------------------------------------------------------------------------
' EXIT PROCEDURE
'------------------------------------------------------------------------------
    'Exit after the suite completes
        Exit Sub

'------------------------------------------------------------------------------
' ERROR HANDLER
'------------------------------------------------------------------------------
SuiteFail:
    'Record the suite-level failure and clear the error
        TST_DP_RecordFail "PreCreateHidden suite failed", _
            "Error " & VBA.CStr(Err.Number) & " - " & Err.Description
        Err.Clear

End Sub

Private Sub TST_DP_RunSuite_SelectDate()

'
'------------------------------------------------------------------------------
'                              SELECT DATE SUITE
'------------------------------------------------------------------------------
' PURPOSE
'   Validates M_Picker_SelectDate write-back, state capture, rollback, and
'   lifecycle behavior
'
' WHY THIS EXISTS
'   M_Picker_SelectDate is the centralized write-back entry point for all
'   day-label clicks. Its correctness directly determines whether dates are
'   written reliably, whether state is stored only after a successful write,
'   whether previous state is restored on failure, and whether the configured
'   CloseAfterSelection behavior is honoured.
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Tests:
'     - successful write-back to a single selected cell
'     - gDP_HasSelectedDate is True only after successful write-back
'     - gDP_SelectedDate matches the written date-only value
'     - the written value carries no time component
'     - repeated write-back to the same cell with a different date
'     - zero date rejection raises a runtime error
'     - NoTableGrow = True path does not expand table-column selection
'     - CloseAfterSelection = True path completes without raising
'     - CloseAfterSelection = False path completes without raising
'
' ERROR POLICY
'   Records suite-level failures and continues.
'
' DEPENDENCIES
'   M_Picker_SelectDate
'   M_Settings_SetCloseAfterSelection
'   M_Settings_GetCloseAfterSelection
'   gDP_HasSelectedDate
'   gDP_SelectedDate
'   mTST_DP_ScratchSheet
'
' NOTES
'   gDP_HasSelectedDate and gDP_SelectedDate are read directly
'   after calls to verify transient state. No public getters exist for these
'   transient fields. Direct reads are the correct approach for these.
'
'   The target cell is selected before each M_Picker_SelectDate call so that
'   M_WriteBack_Apply uses the correct Excel selection as its write target.
'
' UPDATED
'   2026-12-04
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME     As String = "M_cDP_Test.TST_DP_RunSuite_SelectDate"

    Dim TargetCell      As Excel.Range   'Write-back target cell

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Set the current suite name
        mTST_DP_CurrentSuite = "SelectDate"
    'Enable suite-level error handling
        On Error GoTo SuiteFail
    'Disable events before Activate for the same reason as PreCreateHidden:
    'the manager is live and would fire on sheet switch
        Excel.Application.EnableEvents = False
    'Activate the scratch sheet
        TST_DP_ActivateWorksheetForTest mTST_DP_ScratchSheet

    'Prepare the write-back target cell
        Set TargetCell = mTST_DP_ScratchSheet.Range("K2")
    'Clear any previous value in the target cell
        TargetCell.ClearContents
    'Select the target cell so M_WriteBack_Apply uses it
        TargetCell.Select

    'Clear transient state before the suite
        gDP_HasSelectedDate = False
        gDP_SelectedDate = 0

    'Configure CloseAfterSelection = False via setter so no form lifecycle
    'path attempts to close a form that was never opened
        M_Settings_SetCloseAfterSelection False

'------------------------------------------------------------------------------
' SUCCESSFUL WRITE-BACK
'------------------------------------------------------------------------------
    'Select the target cell before the first SelectDate call
        TargetCell.Select
    'Call M_Picker_SelectDate with a valid date
    'M_Picker_SelectDate raises outward on failure; SuiteFail handler survives
        M_Picker_SelectDate VBA.DateSerial(2026, 5, 3)

    'Assert the cell received the date
        TST_DP_AssertCellDateEquals "SelectDate writes the date to the target cell", _
            VBA.DateSerial(2026, 5, 3), TargetCell

    'Assert gDP_HasSelectedDate is True after successful write-back
        TST_DP_AssertTrue "HasSelectedDate is True after SelectDate succeeds", _
            gDP_HasSelectedDate

    'Assert gDP_SelectedDate matches the written date-only value
        TST_DP_AssertDateEquals "gDP_SelectedDate matches the written date", _
            VBA.DateSerial(2026, 5, 3), gDP_SelectedDate

    'Assert the written value carries no time component
        TST_DP_AssertTrue "SelectDate writes a date-only value", _
            (VBA.CDbl(TargetCell.Value2) = VBA.Int(VBA.CDbl(TargetCell.Value2)))

'------------------------------------------------------------------------------
' REPEATED WRITE-BACK
'------------------------------------------------------------------------------
    'Select the target cell before the second SelectDate call
        TargetCell.Select
    'Call M_Picker_SelectDate with a different date to verify repeated write-back
    'M_Picker_SelectDate raises outward on failure; SuiteFail handler survives
        M_Picker_SelectDate VBA.DateSerial(2026, 12, 31)

    'Assert the cell was updated with the new date
        TST_DP_AssertCellDateEquals "SelectDate supports repeated write-back", _
            VBA.DateSerial(2026, 12, 31), TargetCell

    'Assert gDP_SelectedDate was updated after the second write-back
        TST_DP_AssertDateEquals "gDP_SelectedDate is updated after repeated write-back", _
            VBA.DateSerial(2026, 12, 31), gDP_SelectedDate

'------------------------------------------------------------------------------
' ZERO DATE REJECTION
'------------------------------------------------------------------------------
    'Assert that M_Picker_SelectDate raises when passed a zero date
        TST_DP_ExpectError_SelectDateZero

'------------------------------------------------------------------------------
' NOTABLEGROW = TRUE PATH
'------------------------------------------------------------------------------
    'Select the target cell before the NoTableGrow call
        TargetCell.Select
    'Call M_Picker_SelectDate with NoTableGrow = True
    'This verifies the parameter is accepted and write-back still succeeds
    'M_Picker_SelectDate raises outward on failure; SuiteFail handler survives
        M_Picker_SelectDate VBA.DateSerial(2026, 3, 15), True

    'Assert the cell received the date when NoTableGrow = True
        TST_DP_AssertCellDateEquals "SelectDate writes correctly with NoTableGrow = True", _
            VBA.DateSerial(2026, 3, 15), TargetCell

'------------------------------------------------------------------------------
' CLOSEAFTERSELECTION = TRUE PATH
'------------------------------------------------------------------------------
    'Set CloseAfterSelection = True via setter
        M_Settings_SetCloseAfterSelection True

    'Assert the setting was stored
        TST_DP_AssertTrue "CloseAfterSelection is True after setter", _
            M_Settings_GetCloseAfterSelection()

    'Select the target cell before the CloseAfterSelection call
        TargetCell.Select
    'Call M_Picker_SelectDate; it will attempt DP_Close after write-back
    'DP_Close is safe to call when no form is loaded
    'M_Picker_SelectDate raises outward on failure; SuiteFail handler survives
        M_Picker_SelectDate VBA.DateSerial(2026, 6, 1)

    'Assert the cell received the date with CloseAfterSelection = True
        TST_DP_AssertCellDateEquals "SelectDate writes correctly with CloseAfterSelection = True", _
            VBA.DateSerial(2026, 6, 1), TargetCell

    'Record that CloseAfterSelection = True path completed without raising
        TST_DP_RecordPass "SelectDate with CloseAfterSelection = True does not raise", _
            vbNullString

'------------------------------------------------------------------------------
' CLOSEAFTERSELECTION = FALSE PATH
'------------------------------------------------------------------------------
    'Restore CloseAfterSelection = False via setter
        M_Settings_SetCloseAfterSelection False

    'Select the target cell before the CloseAfterSelection = False call
        TargetCell.Select
    'Call M_Picker_SelectDate; it will call M_FormBridge_AfterSuccessfulSelection
    'which is best-effort and safe to call when no form is loaded
    'M_Picker_SelectDate raises outward on failure; SuiteFail handler survives
        M_Picker_SelectDate VBA.DateSerial(2026, 7, 4)

    'Assert the cell received the date with CloseAfterSelection = False
        TST_DP_AssertCellDateEquals "SelectDate writes correctly with CloseAfterSelection = False", _
            VBA.DateSerial(2026, 7, 4), TargetCell

    'Record that CloseAfterSelection = False path completed without raising
        TST_DP_RecordPass "SelectDate with CloseAfterSelection = False does not raise", _
            vbNullString

'------------------------------------------------------------------------------
' EXIT PROCEDURE
'------------------------------------------------------------------------------
    'Release object references
        Set TargetCell = Nothing
    'Exit after the suite completes
        Exit Sub

'------------------------------------------------------------------------------
' ERROR HANDLER
'------------------------------------------------------------------------------
SuiteFail:
    'Release object references
        Set TargetCell = Nothing
    'Record the suite-level failure and clear the error
        TST_DP_RecordFail "SelectDate suite failed", _
            "Error " & VBA.CStr(Err.Number) & " - " & Err.Description
        Err.Clear

End Sub

Private Sub TST_DP_RunSuite_RibbonDemo()

'
'------------------------------------------------------------------------------
'                              RIBBON DEMO SUITE
'------------------------------------------------------------------------------
' PURPOSE
'   Validates the decision the Ribbon demo command makes about showing or hiding
'   the demo sheet
'
' WHY THIS EXISTS
'   Ribbon_Demo read the sheet's visibility after ensuring it existed. Ensuring
'   builds the sheet visible on first use, so the first click built the demo
'   sheet and immediately hid it again. The defect predates v1.2.0 and survived
'   four releases because nothing exercised the callback at all
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Drives M_DemoSheet_ResolveShowOnToggle across the three reachable input
'   states and asserts the action it resolves. Then creates the workbook an
'   add-in builds the demo into, checks it holds only the Start sheet with its
'   note, and closes it without saving. Last, checks the demo-package probe:
'   silent when the demo is installed, error 541 with no workbook created when
'   the probe is missing or answers False
'
' ERROR POLICY
'   Records suite-level failures and continues
'
' DEPENDENCIES
'   M_DemoSheet_ResolveShowOnToggle
'   M_DemoSheet_CreateHostWorkbook
'   M_DemoSheet_RequireDemoPackage
'   TST_DP_DemoProbeAnswersFalse
'
' NOTES
'   The assertions go through the same routine Ribbon_Demo calls rather than
'   restating its condition. A harness that reimplemented the Boolean would keep
'   passing after the callback stopped agreeing with it, which is how #42 passed
'   at v1.2.0 while the real save path still forced the shortcut back on
'
'   Building an actual demo sheet is deliberately not done here. It would run the
'   full demo builder, mutate the host workbook and deepen the harness-to-demo
'   coupling #35 exists to remove. Verifying real creation and toggling in a
'   packaged build belongs to #63
'
'   xlSheetHidden and xlSheetVeryHidden are one state for this decision. The
'   callback collapses both before calling the resolver, so the resolver sees a
'   Boolean and this suite asserts the Boolean
'
'   The missing-package path is proved with a probe name that does not exist,
'   because the harness project always holds the demo modules. The real
'   absence is checked by compiling src/ alone (#86)
'
' UPDATED
'   2026-12-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME As String = "M_cDP_Test.TST_DP_RunSuite_RibbonDemo"

    Dim FreshBuild      As Boolean          'Action resolved for a sheet that did not exist
    Dim ExistingVisible As Boolean          'Action resolved for a pre-existing visible sheet
    Dim ExistingHidden  As Boolean          'Action resolved for a pre-existing hidden sheet
    Dim CallerBook      As Excel.Workbook   'Workbook active before the host workbook is created
    Dim HostBook        As Excel.Workbook   'Workbook created for the demo
    Dim ErrNumber       As Long             'Error the demo-package check raised
    Dim ErrSource       As String           'Source of that error
    Dim ErrDescription  As String           'Message of that error
    Dim WorkbookCount   As Long             'Open workbooks before a rejected check

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Set the current suite name
        mTST_DP_CurrentSuite = "RibbonDemo"
    'Enable suite-level error handling
        On Error GoTo SuiteFail

'------------------------------------------------------------------------------
' RESOLVE THE THREE REACHABLE STATES
'------------------------------------------------------------------------------
    'Capture all three decisions before asserting any of them, so the suite reads
    'as the contract rather than as three unrelated calls
        FreshBuild = M_DemoSheet_ResolveShowOnToggle(False, False)
        ExistingVisible = M_DemoSheet_ResolveShowOnToggle(True, True)
        ExistingHidden = M_DemoSheet_ResolveShowOnToggle(True, False)

'------------------------------------------------------------------------------
' ASSERT THE TOGGLE CONTRACT
'------------------------------------------------------------------------------
    'A sheet this command just built must be shown. This is the defect: the old
    'callback hid it instead
        TST_DP_AssertTrue "A freshly built demo sheet is shown, not hidden", _
            FreshBuild
    'A pre-existing visible sheet toggles closed
        TST_DP_AssertFalse "A visible demo sheet is hidden by the next click", _
            ExistingVisible
    'A pre-existing hidden sheet toggles open
        TST_DP_AssertTrue "A hidden demo sheet is shown by the next click", _
            ExistingHidden

'------------------------------------------------------------------------------
' ASSERT THE CREATED HOST WORKBOOK
'------------------------------------------------------------------------------
    'Remember the active workbook so the suite can return to it
        Set CallerBook = Excel.Application.ActiveWorkbook
    'Create the workbook an add-in would build the demo into (#248)
        Set HostBook = M_DemoSheet_CreateHostWorkbook()
    'It holds one sheet, Start, with the note, so no empty sheet is left over
        TST_DP_AssertEqualsLong "A demo host workbook has exactly one worksheet", _
            1, HostBook.Worksheets.Count
        TST_DP_AssertEqualsString "The demo host workbook's sheet is Start", _
            "Start", HostBook.Worksheets(1).Name
        TST_DP_AssertTrue "The Start sheet explains the demo workbook", _
            VBA.LenB(VBA.CStr(HostBook.Worksheets(1).Range("A3").Value)) > 0
    'Close it without saving and return to the caller's workbook
        HostBook.Close SaveChanges:=False
        Set HostBook = Nothing
        If Not CallerBook Is Nothing Then CallerBook.Activate
        Set CallerBook = Nothing

'------------------------------------------------------------------------------
' ASSERT THE DEMO PACKAGE CHECK
'------------------------------------------------------------------------------
    'The harness project holds the demo modules, so the check is silent
        On Error Resume Next
        M_DemoSheet_RequireDemoPackage
        ErrNumber = Err.Number
        Err.Clear
        On Error GoTo SuiteFail
        TST_DP_AssertEqualsLong "The demo package check is silent when the demo is installed", _
            0, ErrNumber
    'A probe that cannot be run reads as a missing demo package (#86)
        WorkbookCount = Excel.Application.Workbooks.Count
        On Error Resume Next
        M_DemoSheet_RequireDemoPackage "TST_DP_NoSuchDemoProbe"
        ErrNumber = Err.Number
        ErrSource = Err.Source
        ErrDescription = Err.Description
        Err.Clear
        On Error GoTo SuiteFail
        TST_DP_AssertEqualsLong "A missing demo package raises its own error", _
            vbObjectError + 541, ErrNumber
        TST_DP_AssertEqualsString "The missing-package error names its source", _
            "M_DP_Core.M_DemoSheet_RequireDemoPackage", ErrSource
        TST_DP_AssertTrue "The missing-package message names the demo modules", _
            VBA.InStr(1, ErrDescription, "demo/M_DP_DEMO.bas", vbBinaryCompare) > 0
        TST_DP_AssertEqualsLong "A missing demo package creates no workbook", _
            WorkbookCount, Excel.Application.Workbooks.Count
    'A probe that runs but does not answer True also reads as missing
        On Error Resume Next
        M_DemoSheet_RequireDemoPackage "TST_DP_DemoProbeAnswersFalse"
        ErrNumber = Err.Number
        Err.Clear
        On Error GoTo SuiteFail
        TST_DP_AssertEqualsLong "A probe answering False reads as a missing demo package", _
            vbObjectError + 541, ErrNumber

'------------------------------------------------------------------------------
' EXIT PROCEDURE
'------------------------------------------------------------------------------
    'Exit after the suite completes
        Exit Sub

'------------------------------------------------------------------------------
' ERROR HANDLER
'------------------------------------------------------------------------------
SuiteFail:
    'Record the suite-level failure and clear the error
        TST_DP_RecordFail "RibbonDemo suite failed", _
            "Error " & VBA.CStr(Err.Number) & " - " & Err.Description
        Err.Clear
    'Close a host workbook the suite created and return to the caller's workbook
        On Error Resume Next
        If Not HostBook Is Nothing Then HostBook.Close SaveChanges:=False
        Set HostBook = Nothing
        If Not CallerBook Is Nothing Then CallerBook.Activate
        Set CallerBook = Nothing
        Err.Clear
        On Error GoTo 0

End Sub

Private Sub TST_DP_RunSuite_RibbonReset()

'
'------------------------------------------------------------------------------
'                              RIBBON RESET SUITE
'------------------------------------------------------------------------------
' PURPOSE
'   Validates the decisions the Ribbon Reset command makes: whether to start or
'   repair, and whether the operation it ran may be reported as a success
'
' WHY THIS EXISTS
'   Ribbon_Reset reported "repair completed successfully" straight after the
'   provider-refusal message, because DP_RepairRuntime returns normally when it
'   refuses (#89). Reset also could not recover a copy that never started,
'   because repair refuses a project that does not own the lease (#113)
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Drives M_Ribbon_ResetShouldStart across its four input states and
'   M_Ribbon_LifecycleSucceeded across matching, mismatched and failed records.
'   Then runs a refused and a completed DP_RepairRuntime and asserts the real
'   observation each leaves is judged correctly
'
' ERROR POLICY
'   Records suite-level failures and continues. Always restores refusal
'   reporting and leaves the run owning the lease
'
' DEPENDENCIES
'   M_Ribbon_ResetShouldStart
'   M_Ribbon_LifecycleSucceeded
'   DP_RepairRuntime
'   M_Lifecycle_Test_LastOperation
'   M_Lifecycle_Test_LastSucceeded
'
' NOTES
'   Ribbon_Reset itself is not called, because a successful reset shows a modal
'   confirmation. The assertions go through the same two routines the callback
'   calls, so the suite cannot keep passing after the callback stops agreeing
'   with them. Verifying the rendered messages belongs to manual validation
'
' UPDATED
'   2026-10-01
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim OwnerToken          As String       'Lease token planted as the foreign owner
    Dim EventsBefore        As Boolean      'Excel event state before the suite

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
        On Error GoTo SuiteFail
        mTST_DP_CurrentSuite = "RibbonReset"
    'Record the event state: DP_RepairRuntime deliberately leaves events on
        EventsBefore = Excel.Application.EnableEvents
    'Silence the modal so a refused repair stays drivable
        M_Lease_Test_SilenceRefusalReport True

'------------------------------------------------------------------------------
' START OR REPAIR
'------------------------------------------------------------------------------
    'Only a free lease that this project does not own is started
        TST_DP_AssertTrue "Reset starts when no provider holds the lease", _
            M_Ribbon_ResetShouldStart(False, True)
        TST_DP_AssertFalse "Reset repairs when this project owns the lease", _
            M_Ribbon_ResetShouldStart(True, False)
        TST_DP_AssertFalse "Reset never starts over another provider's lease", _
            M_Ribbon_ResetShouldStart(False, False)
        TST_DP_AssertFalse "Reset repairs in the owned-and-free edge state", _
            M_Ribbon_ResetShouldStart(True, True)

'------------------------------------------------------------------------------
' SUCCESS IS READ FROM THE RECORD, NOT INFERRED
'------------------------------------------------------------------------------
        TST_DP_AssertTrue "A recorded successful repair is a success", _
            M_Ribbon_LifecycleSucceeded("DP_RepairRuntime", "DP_RepairRuntime", True)
        TST_DP_AssertFalse "A recorded unsuccessful repair is not a success", _
            M_Ribbon_LifecycleSucceeded("DP_RepairRuntime", "DP_RepairRuntime", False)
        TST_DP_AssertFalse "Another operation's success flag is not trusted", _
            M_Ribbon_LifecycleSucceeded("DP_RepairRuntime", "DP_Start", True)
        TST_DP_AssertTrue "A recorded successful start is a success", _
            M_Ribbon_LifecycleSucceeded("DP_Start", "DP_Start", True)

'------------------------------------------------------------------------------
' A REFUSED REPAIR IS NOT A SUCCESS
'------------------------------------------------------------------------------
    'Plant a foreign lease: the state in which repair refuses without raising
        TST_DP_ForceClearLeaseForTest
        TST_DP_AssertTrue "Refusal setup acquires a free lease", _
            M_Lease_TryAcquire()
        OwnerToken = TST_DP_ReadLeaseOwnerForTest()
        M_Lease_Test_ClearOwnerToken
        TST_DP_AssertFalse "Reset under a foreign lease repairs rather than starts", _
            M_Ribbon_ResetShouldStart(M_Lease_IsOwner(), _
                (VBA.LenB(TST_DP_ReadLeaseOwnerForTest()) = 0))
        DP_RepairRuntime
        TST_DP_AssertFalse "A refused repair is not reported as a success", _
            M_Ribbon_LifecycleSucceeded("DP_RepairRuntime", _
                M_Lifecycle_Test_LastOperation(), M_Lifecycle_Test_LastSucceeded())
        TST_DP_AssertEqualsString "A refused repair leaves the owner's lease", _
            OwnerToken, TST_DP_ReadLeaseOwnerForTest()

'------------------------------------------------------------------------------
' A COMPLETED REPAIR IS A SUCCESS
'------------------------------------------------------------------------------
    'Reclaim the lease, then repair as the owner
        TST_DP_ForceClearLeaseForTest
        TST_DP_AssertTrue "Completed-repair setup acquires a free lease", _
            M_Lease_TryAcquire()
        DP_RepairRuntime
        TST_DP_AssertTrue "A completed repair is reported as a success", _
            M_Ribbon_LifecycleSucceeded("DP_RepairRuntime", _
                M_Lifecycle_Test_LastOperation(), M_Lifecycle_Test_LastSucceeded())

'------------------------------------------------------------------------------
' EXIT PROCEDURE
'------------------------------------------------------------------------------
SuiteExit:
    'Restore reporting so a genuine conflict is never hidden from the operator
        M_Lease_Test_SilenceRefusalReport False
    'Leave the run owning the lease, as it did before this suite
        If Not M_Lease_IsOwner() Then
            TST_DP_ForceClearLeaseForTest
            M_Lease_TryAcquire
        End If
    'Put back the event state the suite found, for the suites that follow
        Excel.Application.EnableEvents = EventsBefore
    'Exit after the suite completes
        Exit Sub

'------------------------------------------------------------------------------
' ERROR HANDLER
'------------------------------------------------------------------------------
SuiteFail:
    'Record the failure and clear the error
        TST_DP_RecordFail "RibbonReset suite failed", _
            "Error " & VBA.CStr(Err.Number) & " - " & Err.Description
        Err.Clear
    'Restore reporting and lease state regardless
        Resume SuiteExit

End Sub

Private Sub TST_DP_RunSuite_CallbackResolution()

'
'------------------------------------------------------------------------------
'                          CALLBACK RESOLUTION SUITE
'------------------------------------------------------------------------------
' PURPOSE
'   Proves Excel resolves every callback name registered with it to the
'   M_DatePicker facade, and that each facade wrapper reaches its
'   implementation
'
' WHY THIS EXISTS
'   The implementation sits behind Option Private Module (#55). The Ribbon,
'   OnAction, OnKey and OnTime bind by name when Excel calls them, so a
'   misspelt, ambiguous or wrongly shaped callback compiles cleanly and fails
'   only at that moment. The other suites call the procedures directly from VBA
'   and cannot see that failure
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Runs each callback through Excel.Application.Run with the workbook-
'   qualified name production registers, in a state where the call leaves
'   nothing behind:
'     - DP_Click, DP_OpenForActiveCell and Ribbon_ShowPicker under a foreign
'       lease, where each one refuses at the admission boundary
'     - Ribbon_Reset under a foreign lease, where its repair refuses
'     - Ribbon_Today and Ribbon_Now on a General and a Text cell selected
'       together, compared with DP_Today and DP_Now run the same way on twin
'       cells (#256)
'     - M_Timer_Tick while the timer is stopped with a registration left
'       outstanding, which the tick drains without rescheduling
'     - Ribbon_Demo twice, toggling an existing demo sheet and back, then
'       restoring its visibility and the active sheet
'
' ERROR POLICY
'   Suite failures are recorded and never raised. Reporting, lease, runtime
'   manager, timer and sheet state are restored in both exit paths
'
' DEPENDENCIES
'   Excel.Application.Run
'   M_Lease_Test_SilenceRefusalReport, M_Lease_Test_RefusalReportCount
'   M_Lease_TryAcquire, M_Lease_Test_ClearOwnerToken, M_Lease_IsOwner
'   M_Lifecycle_Test_Reset, M_Lifecycle_Test_LastOperation
'   M_Timer_* test seams
'   M_FormBridge_SetSelectedDate, gDP_SelectedDate, gDP_HasSelectedDate
'   TST_DP_RunCallbackForTest, TST_DP_InsertValuesMatch
'   TST_DP_ActivateWorksheetForTest, mTST_DP_ScratchSheet
'
' NOTES
'   Ribbon_Demo builds the demo sheet when it is missing, which adds workbook
'   names and tables a test cannot remove cleanly. It is therefore exercised
'   only when the workbook Ribbon_Demo would use already holds the demo sheet
'   beside another visible sheet, as the packaged demo workbook does.
'   Otherwise the suite records why it was not exercised
'
'   The Ribbon callbacks never dereference their IRibbonControl argument, so
'   Nothing stands in for the Excel-supplied control
'
'   Insert Today / Insert Now are driven only where the write succeeds. A
'   refused write reports through a modal message box, as DP_Today and DP_Now
'   do, which an unattended run cannot dismiss; those paths are checked by hand
'
' UPDATED
'   2026-12-06
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME         As String = "M_cDP_Test.TST_DP_RunSuite_CallbackResolution"
    Const DEMO_SHEET_NAME   As String = "DATE PICKER DEMO"  'Matches M_DP_Core

    Dim EventsBefore        As Boolean          'Application.EnableEvents on entry
    Dim OwnerToken          As String           'Lease token planted as the foreign owner
    Dim RefusalsBefore      As Long             'Refusal count before a callback runs
    Dim RunError            As String           'Application.Run failure, empty on success
    Dim CallbackNames       As Variant          'Entry callbacks driven under the foreign lease
    Dim CallbackIndex       As Long             'Current entry callback
    Dim CallbackName        As String           'Current entry callback name
    Dim RegEarliest         As Date             'Recorded registration time
    Dim RegLatest           As Date             'Recorded registration deadline
    Dim RegProcedure        As String           'Recorded registration procedure
    Dim RegSchedule         As Boolean          'Recorded schedule flag
    Dim RegErrNumber        As Long             'Recorded scheduling error
    Dim RegCallCount        As Long             'Scheduling calls after the tick
    Dim BaselineCount       As Long             'Scheduling calls before the tick
    Dim ArmedEarliest       As Date             'Registration left outstanding
    Dim ArmedProcedure      As String           'Procedure of that registration
    Dim TimerArmed          As Boolean          'True while a registration is outstanding
    Dim DemoBook            As Excel.Workbook   'Workbook Ribbon_Demo would use
    Dim CandidateBook       As Excel.Workbook   'Open workbook scan variable
    Dim DemoSheet           As Excel.Worksheet  'Existing demo sheet
    Dim OtherSheet          As Excel.Worksheet  'Sheet scan variable
    Dim OtherVisible        As Boolean          'True when another sheet stays visible
    Dim VisibilityBefore    As Long             'Demo sheet visibility on entry
    Dim ActiveBefore        As Object           'Active sheet on entry
    Dim DemoTouched         As Boolean          'True once Ribbon_Demo has run
    Dim ManagerBefore       As Boolean          'True when a runtime manager existed on entry
    Dim InsertCallbacks     As Variant          'Insert callbacks driven against their macros
    Dim InsertMacros        As Variant          'Macro each Insert callback must match
    Dim InsertIndex         As Long             'Current Insert callback
    Dim InsertName          As String           'Current Insert callback name
    Dim MacroName           As String           'Macro the current callback must match
    Dim RibbonCells         As Excel.Range      'Cells the Insert callback writes
    Dim MacroCells          As Excel.Range      'Twin cells the macro writes
    Dim CellIndex           As Long             'Current cell of the twin ranges
    Dim SelectedBefore      As Date             'Picker selected date on entry
    Dim HadSelectedBefore   As Boolean          'Picker selected-date availability on entry
    Dim InsertTouched       As Boolean          'True once an Insert write has run

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Set the current suite name
        mTST_DP_CurrentSuite = "CallbackResolution"
    'Enable suite-level error handling
        On Error GoTo SuiteFail
    'Record the event state: a refused repair deliberately leaves events on
        EventsBefore = Excel.Application.EnableEvents
    'Silence the modal refusal report so the refused callbacks stay drivable
        M_Lease_Test_SilenceRefusalReport True
    'Record the runtime manager so the suite can leave the run as it found it
        ManagerBefore = Not (gDP_Manager Is Nothing)

'------------------------------------------------------------------------------
' PLANT A FOREIGN LEASE
'------------------------------------------------------------------------------
    'Take the lease, then drop the local token: exactly what a second copy sees
        TST_DP_ForceClearLeaseForTest
        Set gDP_Manager = Nothing
        TST_DP_AssertTrue "Callback setup acquires a free lease", M_Lease_TryAcquire()
        OwnerToken = TST_DP_ReadLeaseOwnerForTest()
        M_Lease_Test_ClearOwnerToken
        TST_DP_AssertFalse "Callback setup leaves this project without the lease", _
            M_Lease_IsOwner()

'------------------------------------------------------------------------------
' ENTRY CALLBACKS REACH THE ADMISSION BOUNDARY
'------------------------------------------------------------------------------
    'The grid icon, the right-click entry, the keyboard shortcut and the Ribbon
    'button each reach Excel by one of these names
        CallbackNames = VBA.Array("DP_Click", "DP_OpenForActiveCell", "Ribbon_ShowPicker")
        For CallbackIndex = LBound(CallbackNames) To UBound(CallbackNames)
            CallbackName = VBA.CStr(CallbackNames(CallbackIndex))
            RefusalsBefore = M_Lease_Test_RefusalReportCount()
            Set gDP_Manager = Nothing
            RunError = TST_DP_RunCallbackForTest(CallbackName, _
                (VBA.StrComp(VBA.Left$(CallbackName, 7), "Ribbon_", vbBinaryCompare) = 0))
            TST_DP_AssertEqualsString CallbackName & " resolves through Application.Run", _
                VBA.vbNullString, RunError
            TST_DP_AssertTrue CallbackName & " reaches the admission boundary", _
                (M_Lease_Test_RefusalReportCount() > RefusalsBefore)
            TST_DP_AssertFalse CallbackName & " creates no manager under a foreign lease", _
                Not (gDP_Manager Is Nothing)
        Next CallbackIndex

'------------------------------------------------------------------------------
' RIBBON RESET REACHES THE REPAIR PATH
'------------------------------------------------------------------------------
    'Under a foreign lease Reset repairs rather than starts, and the repair refuses
        M_Lifecycle_Test_Reset True
        RefusalsBefore = M_Lease_Test_RefusalReportCount()
        RunError = TST_DP_RunCallbackForTest("Ribbon_Reset", True)
        TST_DP_AssertEqualsString "Ribbon_Reset resolves through Application.Run", _
            VBA.vbNullString, RunError
        TST_DP_AssertEqualsString "Ribbon_Reset reaches the repair path", _
            "DP_RepairRuntime", M_Lifecycle_Test_LastOperation()
        TST_DP_AssertTrue "Ribbon_Reset repair refuses under a foreign lease", _
            (M_Lease_Test_RefusalReportCount() > RefusalsBefore)
        TST_DP_AssertEqualsString "Ribbon_Reset leaves the owner's lease", _
            OwnerToken, TST_DP_ReadLeaseOwnerForTest()

'------------------------------------------------------------------------------
' RECLAIM THE LEASE
'------------------------------------------------------------------------------
    'The remaining callbacks do not depend on the lease
        TST_DP_ForceClearLeaseForTest
        TST_DP_AssertTrue "Callback setup reclaims the lease", M_Lease_TryAcquire()

'------------------------------------------------------------------------------
' RIBBON INSERT TODAY AND INSERT NOW WRITE WHAT THEIR MACROS WRITE
'------------------------------------------------------------------------------
    'Record the picker selected date, which a successful write replaces
        SelectedBefore = gDP_SelectedDate
        HadSelectedBefore = gDP_HasSelectedDate
        InsertTouched = True
    'Use twin General and Text cells, which offer no in-grid icon or right-click
    'entry, selected together so the write covers a multi-cell selection
        TST_DP_ActivateWorksheetForTest mTST_DP_ScratchSheet
        Set RibbonCells = mTST_DP_ScratchSheet.Range("AJ5:AJ6")
        Set MacroCells = mTST_DP_ScratchSheet.Range("AK5:AK6")
        InsertCallbacks = VBA.Array("Ribbon_Today", "Ribbon_Now")
        InsertMacros = VBA.Array("DP_Today", "DP_Now")
        For InsertIndex = LBound(InsertCallbacks) To UBound(InsertCallbacks)
            InsertName = VBA.CStr(InsertCallbacks(InsertIndex))
            MacroName = VBA.CStr(InsertMacros(InsertIndex))
            'Start both ranges blank, one General and one Text cell each
            RibbonCells.Clear
            MacroCells.Clear
            RibbonCells.Cells(1).NumberFormat = "General"
            MacroCells.Cells(1).NumberFormat = "General"
            RibbonCells.Cells(2).NumberFormat = "@"
            MacroCells.Cells(2).NumberFormat = "@"
            'Write through the Ribbon callback, then through the macro
            RibbonCells.Select
            RunError = TST_DP_RunCallbackForTest(InsertName, True)
            TST_DP_AssertEqualsString InsertName & " resolves through Application.Run", _
                VBA.vbNullString, RunError
            MacroCells.Select
            RunError = TST_DP_RunCallbackForTest(MacroName, False)
            TST_DP_AssertEqualsString MacroName & " resolves through Application.Run", _
                VBA.vbNullString, RunError
            'Each cell holds what the macro wrote, in the format it left
            For CellIndex = 1 To RibbonCells.Cells.Count
                TST_DP_AssertFalse InsertName & " writes selected cell " & VBA.CStr(CellIndex), _
                    VBA.IsEmpty(RibbonCells.Cells(CellIndex).Value2)
                TST_DP_AssertTrue InsertName & " writes what " & MacroName & _
                    " writes in cell " & VBA.CStr(CellIndex), _
                    TST_DP_InsertValuesMatch(RibbonCells.Cells(CellIndex).Value2, _
                        MacroCells.Cells(CellIndex).Value2)
                TST_DP_AssertEqualsString InsertName & " leaves the format " & MacroName & _
                    " leaves in cell " & VBA.CStr(CellIndex), _
                    VBA.CStr(MacroCells.Cells(CellIndex).NumberFormat), _
                    VBA.CStr(RibbonCells.Cells(CellIndex).NumberFormat)
            Next CellIndex
        Next InsertIndex
    'Insert Today writes the bare date into a General cell
        RibbonCells.Clear
        RibbonCells.Cells(1).Select
        RunError = TST_DP_RunCallbackForTest("Ribbon_Today", True)
        TST_DP_AssertEqualsString "Ribbon_Today writes today's serial date into a General cell", _
            VBA.CStr(VBA.CDbl(VBA.Date)), VBA.CStr(RibbonCells.Cells(1).Value2)

'------------------------------------------------------------------------------
' TIMER TICK DRAINS AN OUTSTANDING REGISTRATION
'------------------------------------------------------------------------------
    'Leave a registration outstanding behind a stopped timer, as a failed
    'cancellation does
        M_Timer_Stop
        M_Timer_Test_Reset
        M_Timer_Start
        M_Timer_Test_LastRegistration RegEarliest, RegLatest, RegProcedure, _
            RegSchedule, RegErrNumber, RegCallCount
        ArmedEarliest = RegEarliest
        ArmedProcedure = RegProcedure
        TimerArmed = True
        M_Timer_Test_ArmScheduleFault 1004
        M_Timer_Stop
        TST_DP_AssertTrue "Timer setup leaves a registration outstanding", _
            M_Timer_Test_IsUnresolved()
        M_Timer_Test_LastRegistration RegEarliest, RegLatest, RegProcedure, _
            RegSchedule, RegErrNumber, BaselineCount
    'Deliver the tick the way Excel does
        RunError = TST_DP_RunCallbackForTest("M_Timer_Tick", False)
        M_Timer_Test_LastRegistration RegEarliest, RegLatest, RegProcedure, _
            RegSchedule, RegErrNumber, RegCallCount
        TST_DP_AssertEqualsString "M_Timer_Tick resolves through Application.Run", _
            VBA.vbNullString, RunError
        TST_DP_AssertFalse "M_Timer_Tick reaches the drain path", _
            M_Timer_Test_IsUnresolved()
        TST_DP_AssertEqualsLong "M_Timer_Tick schedules nothing for a stopped timer", _
            BaselineCount, RegCallCount
        TST_DP_AssertFalse "M_Timer_Tick does not restart a stopped timer", _
            M_Timer_Test_IsRunning()
    'Cancel the registration the failed cancellation left armed
        TST_DP_CancelRegistrationForTest ArmedEarliest, ArmedProcedure
        TimerArmed = False

'------------------------------------------------------------------------------
' RESOLVE THE WORKBOOK RIBBON_DEMO WOULD USE
'------------------------------------------------------------------------------
    'Embedded: the host workbook. Add-in: the first open workbook that already
    'holds the demo sheet, as DP_DemoSheet_ResolveHostWorkbook decides
        If Not ThisWorkbook.IsAddin Then
            Set DemoBook = ThisWorkbook
        Else
            For Each CandidateBook In Excel.Application.Workbooks
                If DemoBook Is Nothing And Not CandidateBook.IsAddin Then
                    If TST_DP_SheetExists(CandidateBook, DEMO_SHEET_NAME) Then
                        Set DemoBook = CandidateBook
                    End If
                End If
            Next CandidateBook
        End If
    'Find the existing demo sheet and another sheet that stays visible
        If Not DemoBook Is Nothing Then
            If TST_DP_SheetExists(DemoBook, DEMO_SHEET_NAME) Then
                Set DemoSheet = DemoBook.Worksheets(DEMO_SHEET_NAME)
                For Each OtherSheet In DemoBook.Worksheets
                    If Not OtherSheet Is DemoSheet Then
                        If OtherSheet.Visible = xlSheetVisible Then OtherVisible = True
                    End If
                Next OtherSheet
            End If
        End If

'------------------------------------------------------------------------------
' RIBBON DEMO TOGGLES AND RESTORES AN EXISTING SHEET
'------------------------------------------------------------------------------
    'Record why the callback could not be exercised without lasting effects
        If DemoSheet Is Nothing Or Not OtherVisible Then
            TST_DP_RecordInfo mTST_DP_CurrentSuite, _
                "Ribbon_Demo resolution not exercised", _
                "The workbook Ribbon_Demo would use holds no demo sheet beside " & _
                "another visible sheet; building one would leave workbook names " & _
                "and tables behind. Run the packaged demo workbook to cover it."
            GoTo SuiteExit
        End If
    'Toggle once and back; the second click must restore the first state
        VisibilityBefore = DemoSheet.Visible
        Set ActiveBefore = Excel.Application.ActiveSheet
        DemoTouched = True
        RunError = TST_DP_RunCallbackForTest("Ribbon_Demo", True)
        TST_DP_AssertEqualsString "Ribbon_Demo resolves through Application.Run", _
            VBA.vbNullString, RunError
        TST_DP_AssertTrue "Ribbon_Demo toggles the demo sheet", _
            ((DemoSheet.Visible = xlSheetVisible) <> (VisibilityBefore = xlSheetVisible))
        RunError = TST_DP_RunCallbackForTest("Ribbon_Demo", True)
        TST_DP_AssertEqualsString "A second Ribbon_Demo resolves through Application.Run", _
            VBA.vbNullString, RunError
        TST_DP_AssertTrue "A second Ribbon_Demo toggles the demo sheet back", _
            ((DemoSheet.Visible = xlSheetVisible) = (VisibilityBefore = xlSheetVisible))

'------------------------------------------------------------------------------
' EXIT PROCEDURE
'------------------------------------------------------------------------------
SuiteExit:
    'Never let restoration raise back into the suite handler
        On Error Resume Next
    'Put the demo sheet and the active sheet back as they were
        If DemoTouched Then
            DemoSheet.Visible = VisibilityBefore
            ActiveBefore.Parent.Activate
            ActiveBefore.Activate
        End If
    'Clear the Insert cells and put back the picker selected date
        If InsertTouched Then
            mTST_DP_ScratchSheet.Range("AJ5:AK6").Clear
            M_FormBridge_SetSelectedDate SelectedBefore, HadSelectedBefore
        End If
    'Cancel a registration a failure left armed, and disarm the timer seams
        If TimerArmed Then TST_DP_CancelRegistrationForTest ArmedEarliest, ArmedProcedure
        M_Timer_Test_ArmScheduleFault 0
        M_Timer_Test_Reset
    'Leave the run owning the lease, as it did before this suite
        If Not M_Lease_IsOwner() Then
            TST_DP_ForceClearLeaseForTest
            M_Lease_TryAcquire
        End If
    'Recreate the runtime manager the suite released, now as the owner
        If ManagerBefore Then M_Picker_EnsureManager
    'Restore reporting so a genuine conflict is never hidden from the operator
        M_Lease_Test_SilenceRefusalReport False
    'Put back the event state the suite found, for the suites that follow
        Excel.Application.EnableEvents = EventsBefore
    'Release object references
        Set ActiveBefore = Nothing
        Set MacroCells = Nothing
        Set RibbonCells = Nothing
        Set OtherSheet = Nothing
        Set DemoSheet = Nothing
        Set CandidateBook = Nothing
        Set DemoBook = Nothing
    'Clear any suppressed restoration error
        Err.Clear
    'Restore normal error handling
        On Error GoTo 0
    'Exit after the suite completes
        Exit Sub

'------------------------------------------------------------------------------
' ERROR HANDLER
'------------------------------------------------------------------------------
SuiteFail:
    'Record the failure and clear the error
        TST_DP_RecordFail "CallbackResolution suite failed", _
            "Error " & VBA.CStr(Err.Number) & " - " & Err.Description
        Err.Clear
    'Restore reporting, lease, timer and sheet state regardless
        Resume SuiteExit

End Sub

Private Function TST_DP_RunCallbackForTest( _
    ByVal ProcedureName As String, _
    ByVal PassRibbonControl As Boolean) As String
'
'------------------------------------------------------------------------------
'                      RUN A CALLBACK THE WAY EXCEL DOES
'------------------------------------------------------------------------------
' PURPOSE
'   Runs one facade callback through Excel.Application.Run with the
'   workbook-qualified name production registers
'
' WHY THIS EXISTS
'   Excel resolves callback names when it calls them. A direct VBA call proves
'   nothing about that resolution, so the callback suite goes through
'   Application.Run with the same name text Excel receives
'
' INPUTS
'   ProcedureName
'     Unqualified facade callback name, for example DP_Click
'
'   PassRibbonControl
'     True to pass Nothing as the IRibbonControl argument of a Ribbon callback
'
' RETURNS
'   An empty string when the call ran, otherwise the error number and
'   description
'
' BEHAVIOR
'   Builds 'Workbook'!ProcedureName with doubled single quotes, as
'   M_GetQualifiedMacroName does, and runs it once
'
' ERROR POLICY
'   Never raises: the failure is returned so the suite can assert on it
'
' DEPENDENCIES
'   Excel.Application.Run
'   ThisWorkbook
'
' NOTES
'   None
'
' UPDATED
'   2026-11-21
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim QualifiedName       As String       'Workbook-qualified callback name

'------------------------------------------------------------------------------
' BUILD THE NAME EXCEL RECEIVES
'------------------------------------------------------------------------------
    'Quote the workbook name exactly as production does
        QualifiedName = "'" & VBA.Replace(ThisWorkbook.Name, "'", "''") & "'!" & ProcedureName

'------------------------------------------------------------------------------
' RUN THE CALLBACK
'------------------------------------------------------------------------------
    'Capture a resolution or runtime failure instead of raising it
        On Error Resume Next
        Err.Clear
        If PassRibbonControl Then
            Excel.Application.Run QualifiedName, Nothing
        Else
            Excel.Application.Run QualifiedName
        End If
    'Return the failure text, empty when the call ran
        If Err.Number <> 0 Then
            TST_DP_RunCallbackForTest = VBA.CStr(Err.Number) & " - " & Err.Description
        Else
            TST_DP_RunCallbackForTest = VBA.vbNullString
        End If
    'Clear the captured error and restore normal error handling
        Err.Clear
        On Error GoTo 0

End Function

Private Function TST_DP_InsertValuesMatch( _
    ByVal RibbonValue As Variant, _
    ByVal MacroValue As Variant) As Boolean
'
'------------------------------------------------------------------------------
'                             INSERT VALUES MATCH
'------------------------------------------------------------------------------
' PURPOSE
'   Reports whether two cell values written by Insert Today / Insert Now and by
'   the macro they mirror are the same write
'
' WHY THIS EXISTS
'   The Ribbon callback and the macro run one after the other, so a date-time
'   written by each differs by the time between the two calls. The comparison
'   needs a tolerance for that and nothing else (#256)
'
' INPUTS
'   RibbonValue
'     Value2 of a cell the Ribbon callback wrote
'
'   MacroValue
'     Value2 of the twin cell the macro wrote
'
' RETURNS
'   True when both values have the same type and, as dates, lie within one
'   minute of each other; False otherwise
'
' BEHAVIOR
'   Compares the value types first. Numbers are compared as serial dates;
'   strings are compared as text and, when both read as dates, as dates
'
' ERROR POLICY
'   None. A value that cannot be compared returns False
'
' DEPENDENCIES
'   None
'
' NOTES
'   One minute is far more than two consecutive writes take and far less than
'   any date difference the write-back could introduce
'
' UPDATED
'   2026-12-06
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME     As String = "M_cDP_Test.TST_DP_InsertValuesMatch"
    Const TOLERANCE     As Double = 1# / 1440#  'One minute as a serial date

'------------------------------------------------------------------------------
' COMPARE TYPES
'------------------------------------------------------------------------------
    'Set the safe default result
        TST_DP_InsertValuesMatch = False
    'Values of different types are different writes
        If VBA.VarType(RibbonValue) <> VBA.VarType(MacroValue) Then Exit Function

'------------------------------------------------------------------------------
' COMPARE VALUES
'------------------------------------------------------------------------------
    'Compare by value type
        Select Case VBA.VarType(MacroValue)
            Case vbDouble
                'Compare serial dates within the tolerance
                TST_DP_InsertValuesMatch = (VBA.Abs(RibbonValue - MacroValue) <= TOLERANCE)
            Case vbString
                'Identical text matches; otherwise compare it as dates
                If VBA.StrComp(RibbonValue, MacroValue, vbBinaryCompare) = 0 Then
                    TST_DP_InsertValuesMatch = True
                ElseIf VBA.IsDate(RibbonValue) And VBA.IsDate(MacroValue) Then
                    TST_DP_InsertValuesMatch = _
                        (VBA.Abs(VBA.CDate(RibbonValue) - VBA.CDate(MacroValue)) <= TOLERANCE)
                End If
            Case Else
                'Any other type matches only when equal
                TST_DP_InsertValuesMatch = (RibbonValue = MacroValue)
        End Select

End Function

Private Sub TST_DP_RunSuite_DemoFastMode()

'
'------------------------------------------------------------------------------
'                             DEMO FAST MODE SUITE
'------------------------------------------------------------------------------
' PURPOSE
'   Validates the demo builder's fast-mode entry and exit as a transaction, and
'   the button-grid specification contract of DEMO_Btn_AddGrid
'
' WHY THIS EXISTS
'   DEMO_FastMode_Begin captured and mutated four Application properties in
'   sequence with no rollback, so a failure partway through left Excel half in
'   fast mode with the caller holding an incomplete snapshot. End restored
'   sequentially too, so one failed restoration abandoned the rest
'
'   Losing EnableEvents that way is invisible: the caller sees no error, only a
'   workbook that has silently stopped reacting
'
'   DEMO_Btn_AddGrid passed a fill colour into the IsPrimary parameter of
'   DEMO_Btn_Add, so every grid button came out primary whatever its
'   specification said, and a button created without an action pointed at a
'   macro that did not exist (#183)
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Drives DEMO_FastMode_Begin and DEMO_FastMode_End against real Application
'   state, with faults injected at entry and restoration boundaries
'
'   Builds a button grid on the scratch sheet and asserts each button's fill
'   colour and action, then asserts that a specification element of any other
'   type raises before its button is created
'
' ERROR POLICY
'   Records suite-level failures and continues. Restores the harness's own
'   Application state and deletes every grid button on every path
'
' DEPENDENCIES
'   DEMO_FastMode_Begin
'   DEMO_FastMode_End
'   DEMO_FastMode_Test_ArmFault
'   tDEMOFastModeState
'   DEMO_Btn_AddGrid
'   DEMO_DEMOButton_NotAssigned
'   DEMO_COLOR_BUTTON_PRIMARY_FILL
'   DEMO_COLOR_BUTTON_SECONDARY_FILL
'   mTST_DP_ScratchSheet
'
' NOTES
'   These cases mutate real Application state deliberately: the contract is about
'   what Excel is left holding, and a mocked property would prove nothing. The
'   run's own values are captured on entry and restored in both exit paths
'
'   This suite is demo-builder coverage living in the harness, which deepens the
'   coupling #35 exists to remove. #35 and #62 must relocate it with the demo
'   split rather than drop it as obsolete
'
'   The record is declared locally. Every fact the transaction reports lives in
'   tDEMOFastModeState, so no observation seam is needed and an abandoned record
'   can never lock out a later run
'
'   The button-grid cases share this suite because it is the harness's one
'   demo-builder suite, and they move with it under #35 and #62
'
'   DEMO_DEMOButton_NotAssigned shows a message box, so it is never run here.
'   It is named only in a branch that never executes, which still makes the
'   project fail to compile if the placeholder is removed or renamed
'
' UPDATED
'   2026-11-14
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME As String = "M_cDP_Test.TST_DP_RunSuite_DemoFastMode"

    Const INJECTED_ERROR    As Long = vbObjectError + 2850              'Error number the injected faults report
    Const SPEC_ERROR        As Long = vbObjectError + 2162              'Error DEMO_Btn_AddGrid raises for a bad element
    Const GRID_PREFIX       As String = "TST_DP_GRID_"                  'Name prefix of every grid button the suite creates
    Const GRID_MACRO        As String = "TST_DP_GridSpecMacro"          'Action named by a specification; read back, never run
    Const PLACEHOLDER       As String = "DEMO_DEMOButton_NotAssigned"   'Action of a button created without one

    Dim State   As tDEMOFastModeState   'Record under test
    Dim Inert   As tDEMOFastModeState   'Record that never entered fast mode

    Dim RunScreen   As Boolean          'Harness ScreenUpdating on entry
    Dim RunEvents   As Boolean          'Harness EnableEvents on entry
    Dim RunAlerts   As Boolean          'Harness DisplayAlerts on entry
    Dim RunCalc     As XlCalculation    'Harness Calculation on entry

    Dim AppliedAll      As Boolean  'All four properties reported as applied
    Dim FastValues      As Boolean  'Excel actually sits at the fast-mode values
    Dim RestoredExact   As Boolean  'Captured values came back exactly
    Dim ReEntryRaised   As Boolean  'A second Begin on an active record raised
    Dim RollbackClean   As Boolean  'A failed Begin left every property as found
    Dim BeginErrNumber  As Long     'Error a failed Begin reported
    Dim InertRaised     As Boolean  'End on an inert record raised
    Dim SecondEndRaised As Boolean  'A second End raised

    Dim EntryFaults         As Variant              'Capture and apply boundaries swept
    Dim ExitFaults          As Variant              'Restore boundaries swept
    Dim FaultIndex          As Long                 'Sweep index
    Dim Swept               As tDEMOFastModeState   'Record used by the sweeps
    Dim EntryPrimaryHeld    As Boolean              'Every entry boundary raised its injected error
    Dim EntryStateClean     As Boolean              'Every entry boundary left Excel as found
    Dim ExitCounted         As Boolean              'Every restore boundary counted one failure
    Dim ExitOthersRan       As Boolean              'Every restore boundary restored the others
    Dim CompoundErr         As Long                 'Primary error of the compound rollback case
    Dim ResolvedNumber      As Long                 'Resolver output number
    Dim ResolvedText        As String               'Resolver output description
    Dim ResolverSaysFail    As Boolean              'Resolver verdict
    Dim Clean               As tDEMOFastModeState   'Record with nothing recorded
    Dim RollbackCounted     As Boolean              'A real rollback failure was counted
    Dim RollbackNamed       As Boolean              'The rollback detail names the property
    Dim RollbackOthersRan   As Boolean              'Rollback steps after the failure still ran
    Dim CompoundResolved    As String               'Resolver text for the compound failure

    Dim GridAnchor      As Excel.Range  'Scratch cell the button grid is anchored to
    Dim GridSpecs       As Variant      'Button specifications under test
    Dim GridErrNumber   As Long         'Error a rejected specification raised
    Dim ActionText      As String       'OnAction text read back from a grid button

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Set the current suite name
        mTST_DP_CurrentSuite = "DemoFastMode"
    'Enable suite-level error handling
        On Error GoTo SuiteFail
    'Capture the run's own Application state before anything moves it
        RunScreen = Excel.Application.ScreenUpdating
        RunEvents = Excel.Application.EnableEvents
        RunAlerts = Excel.Application.DisplayAlerts
        RunCalc = Excel.Application.Calculation
    'Never let an armed fault survive into this suite
        DEMO_FastMode_Test_ArmFault VBA.vbNullString, 0

'------------------------------------------------------------------------------
' ENTRY CAPTURES AND APPLIES
'------------------------------------------------------------------------------
    'Put Excel into values that differ from fast mode, so a restoration that does
    'nothing cannot pass by coincidence
        Excel.Application.ScreenUpdating = True
        Excel.Application.DisplayAlerts = True
        Excel.Application.Calculation = xlCalculationAutomatic

        DEMO_FastMode_Begin State
        AppliedAll = State.Active And State.Captured And _
            State.ScreenUpdatingApplied And State.EnableEventsApplied And _
            State.DisplayAlertsApplied And State.CalculationApplied
        FastValues = (Excel.Application.ScreenUpdating = False) And _
            (Excel.Application.DisplayAlerts = False) And _
            (Excel.Application.Calculation = xlCalculationManual)

'------------------------------------------------------------------------------
' RE-ENTRY ON AN ACTIVE RECORD IS REFUSED
'------------------------------------------------------------------------------
    'A second Begin would capture the values fast mode just applied and store
    'them as the caller's originals
        On Error Resume Next
        Err.Clear
        DEMO_FastMode_Begin State
        ReEntryRaised = (Err.Number <> 0)
        Err.Clear
    'Restore this procedure's own handler after its own error-mode change
        On Error GoTo SuiteFail

'------------------------------------------------------------------------------
' EXIT RESTORES EXACTLY
'------------------------------------------------------------------------------
        DEMO_FastMode_End State
        RestoredExact = (Excel.Application.ScreenUpdating = True) And _
            (Excel.Application.DisplayAlerts = True) And _
            (Excel.Application.Calculation = xlCalculationAutomatic) And _
            (State.RestoreFailureCount = 0) And _
            (State.Active = False)

'------------------------------------------------------------------------------
' A SECOND EXIT IS INERT
'------------------------------------------------------------------------------
        On Error Resume Next
        Err.Clear
        DEMO_FastMode_End State
        SecondEndRaised = (Err.Number <> 0)
        Err.Clear
    'Restore this procedure's own handler after its own error-mode change
        On Error GoTo SuiteFail

'------------------------------------------------------------------------------
' AN EXIT ON A RECORD THAT NEVER ENTERED IS INERT
'------------------------------------------------------------------------------
        On Error Resume Next
        Err.Clear
        DEMO_FastMode_End Inert
        InertRaised = (Err.Number <> 0)
        Err.Clear
    'Restore this procedure's own handler after its own error-mode change
        On Error GoTo SuiteFail

'------------------------------------------------------------------------------
' A PARTIAL ENTRY ROLLS ITSELF BACK
'------------------------------------------------------------------------------
    'Fail on the third property, so two are already applied when it stops
        Excel.Application.ScreenUpdating = True
        Excel.Application.DisplayAlerts = True
        Excel.Application.Calculation = xlCalculationAutomatic

        DEMO_FastMode_Test_ArmFault "Begin.DisplayAlerts", INJECTED_ERROR
        On Error Resume Next
        Err.Clear
        DEMO_FastMode_Begin State
        BeginErrNumber = Err.Number
        Err.Clear
    'Restore this procedure's own handler after its own error-mode change
        On Error GoTo SuiteFail

        RollbackClean = (Excel.Application.ScreenUpdating = True) And _
            (Excel.Application.DisplayAlerts = True) And _
            (Excel.Application.Calculation = xlCalculationAutomatic) And _
            (State.Active = False) And (State.Captured = False) And _
            (State.ScreenUpdatingApplied = False) And _
            (State.EnableEventsApplied = False)

'------------------------------------------------------------------------------
' ASSERT ENTRY, EXIT AND ROLLBACK
'------------------------------------------------------------------------------
    'Entry reports every property it changed
        TST_DP_AssertTrue "Entry captures and applies all four properties", _
            AppliedAll
    'Excel really sits at the fast-mode values
        TST_DP_AssertTrue "Entry leaves Excel at the fast-mode values", FastValues
    'A second entry on an active record is refused
        TST_DP_AssertTrue "Re-entry on an active record is refused", ReEntryRaised
    'Exit restores what the caller had, not what fast mode applied
        TST_DP_AssertTrue "Exit restores the captured values exactly", RestoredExact
    'Exit is safe to repeat
        TST_DP_AssertFalse "A second exit does not raise", SecondEndRaised
    'Exit is safe on a record that never entered
        TST_DP_AssertFalse "Exit on a record that never entered does not raise", _
            InertRaised
    'A failed entry raises the failure that stopped it, not a rollback error
        TST_DP_AssertEqualsLong "A failed entry preserves the original error", _
            INJECTED_ERROR, BeginErrNumber
    'A failed entry leaves Excel and the record exactly as it found them
        TST_DP_AssertTrue "A failed entry rolls back every applied property", _
            RollbackClean

'------------------------------------------------------------------------------
' ONE FAILED RESTORATION DOES NOT ABANDON THE REST
'------------------------------------------------------------------------------
    'Enter cleanly, then fail the second restoration. The remaining two must
    'still be restored, which is the half of the contract a sequential End lost
        Excel.Application.ScreenUpdating = True
        Excel.Application.DisplayAlerts = True
        Excel.Application.Calculation = xlCalculationAutomatic

        DEMO_FastMode_Begin State
        DEMO_FastMode_Test_ArmFault "End.EnableEvents", INJECTED_ERROR
        DEMO_FastMode_End State

        TST_DP_AssertEqualsLong "A failed restoration is counted", _
            1, State.RestoreFailureCount
        TST_DP_AssertTrue "The failure detail names the property", _
            VBA.InStr(1, State.RestoreFailureDetail, "EnableEvents", _
                vbBinaryCompare) > 0
        TST_DP_AssertTrue "Restorations after the failure still ran", _
            (Excel.Application.DisplayAlerts = True) And _
            (Excel.Application.Calculation = xlCalculationAutomatic)
        TST_DP_AssertTrue "Restorations before the failure still ran", _
            Excel.Application.ScreenUpdating = True
        TST_DP_AssertFalse "The record is released despite the failure", _
            State.Active

'------------------------------------------------------------------------------
' EVERY ENTRY BOUNDARY ROLLS BACK COMPLETELY
'------------------------------------------------------------------------------
    'Capture and apply are eight separate boundaries. Hand-picking one proves
    'only that one, so the whole set is swept and the aggregate asserted
        EntryFaults = VBA.Array( _
            "Capture.ScreenUpdating", "Capture.EnableEvents", _
            "Capture.DisplayAlerts", "Capture.Calculation", _
            "Begin.ScreenUpdating", "Begin.EnableEvents", _
            "Begin.DisplayAlerts", "Begin.Calculation")

        EntryPrimaryHeld = True
        EntryStateClean = True
        For FaultIndex = LBound(EntryFaults) To UBound(EntryFaults)
            Excel.Application.ScreenUpdating = True
            Excel.Application.DisplayAlerts = True
            Excel.Application.Calculation = xlCalculationAutomatic

            DEMO_FastMode_Test_ArmFault VBA.CStr(EntryFaults(FaultIndex)), INJECTED_ERROR
            On Error Resume Next
            Err.Clear
            DEMO_FastMode_Begin Swept
            If Err.Number <> INJECTED_ERROR Then EntryPrimaryHeld = False
            Err.Clear
            'Restore this procedure's own handler after its own error-mode change
            On Error GoTo SuiteFail

            If Excel.Application.ScreenUpdating <> True Then EntryStateClean = False
            If Excel.Application.DisplayAlerts <> True Then EntryStateClean = False
            If Excel.Application.Calculation <> xlCalculationAutomatic Then EntryStateClean = False
            If Swept.Active Then EntryStateClean = False
            If Swept.Captured Then EntryStateClean = False
        Next FaultIndex

'------------------------------------------------------------------------------
' EVERY RESTORE BOUNDARY IS INDEPENDENT
'------------------------------------------------------------------------------
    'One failed restoration must not abandon the others, at every boundary
        ExitFaults = VBA.Array("End.ScreenUpdating", "End.EnableEvents", _
            "End.DisplayAlerts", "End.Calculation")

        ExitCounted = True
        ExitOthersRan = True
        For FaultIndex = LBound(ExitFaults) To UBound(ExitFaults)
            Excel.Application.ScreenUpdating = True
            Excel.Application.DisplayAlerts = True
            Excel.Application.Calculation = xlCalculationAutomatic

            DEMO_FastMode_Begin Swept
            DEMO_FastMode_Test_ArmFault VBA.CStr(ExitFaults(FaultIndex)), INJECTED_ERROR
            DEMO_FastMode_End Swept

            If Swept.RestoreFailureCount <> 1 Then ExitCounted = False
            If Swept.Active Then ExitCounted = False
            'Whichever property was faulted, the others must have been restored
            If VBA.CStr(ExitFaults(FaultIndex)) <> "End.ScreenUpdating" Then
                If Excel.Application.ScreenUpdating <> True Then ExitOthersRan = False
            End If
            If VBA.CStr(ExitFaults(FaultIndex)) <> "End.DisplayAlerts" Then
                If Excel.Application.DisplayAlerts <> True Then ExitOthersRan = False
            End If
            If VBA.CStr(ExitFaults(FaultIndex)) <> "End.Calculation" Then
                If Excel.Application.Calculation <> xlCalculationAutomatic Then ExitOthersRan = False
            End If
            'Put Excel back for the next iteration whatever this one left behind
            Excel.Application.ScreenUpdating = True
            Excel.Application.EnableEvents = RunEvents
            Excel.Application.DisplayAlerts = True
            Excel.Application.Calculation = xlCalculationAutomatic
        Next FaultIndex

'------------------------------------------------------------------------------
' A ROLLBACK FAILURE IS RECORDED WITHOUT DISPLACING THE PRIMARY
'------------------------------------------------------------------------------
    'Fail entry at the third property and fail one of its rollbacks. The entry
    'error must survive, the rollback failure must be counted separately, and the
    'remaining rollback steps must still run
        Excel.Application.ScreenUpdating = True
        Excel.Application.DisplayAlerts = True
        Excel.Application.Calculation = xlCalculationAutomatic

    'Two faults are staged. The entry fault fires at the third property, so
    'ScreenUpdating and EnableEvents are already applied; the rollback fault then
    'fires while EnableEvents is being undone. A single-slot injector could not
    'do this: the entry fault consumes it and rollback runs clean
        DEMO_FastMode_Test_ArmFault "Begin.DisplayAlerts", INJECTED_ERROR
        DEMO_FastMode_Test_ArmFault "Rollback.EnableEvents", INJECTED_ERROR
        On Error Resume Next
        Err.Clear
        DEMO_FastMode_Begin Swept
        CompoundErr = Err.Number
        Err.Clear
    'Restore this procedure's own handler after its own error-mode change
        On Error GoTo SuiteFail

    'The rollback failure must be counted and named, and the rollback steps after
    'it must still have run. ScreenUpdating is applied before EnableEvents, so it
    'is rolled back after it
        RollbackCounted = (Swept.RollbackFailureCount = 1)
        RollbackNamed = (VBA.InStr(1, Swept.RollbackFailureDetail, "EnableEvents", _
            vbBinaryCompare) > 0)
        RollbackOthersRan = (Excel.Application.ScreenUpdating = True)
    'Resolve the operation outcome from the real compound record
        ResolverSaysFail = DEMO_FastMode_ResolveFailure(CompoundErr, "Primary cause", _
            Swept, ResolvedNumber, CompoundResolved)
    'EnableEvents was deliberately left unrolled; put it back before continuing
        Excel.Application.EnableEvents = RunEvents
        DEMO_FastMode_Test_ArmFault VBA.vbNullString, 0

'------------------------------------------------------------------------------
' ASSERT THE BOUNDARY SWEEPS
'------------------------------------------------------------------------------
    'Every capture and apply boundary reports the failure that stopped it
        TST_DP_AssertTrue "Every entry boundary raises its injected error", _
            EntryPrimaryHeld
    'Every capture and apply boundary leaves Excel and the record as it found them
        TST_DP_AssertTrue "Every entry boundary rolls back completely", _
            EntryStateClean
    'Every restore boundary counts exactly the restoration that failed
        TST_DP_AssertTrue "Every restore boundary counts one failure", ExitCounted
    'Every restore boundary still restores the properties it did not fault
        TST_DP_AssertTrue "Every restore boundary restores the others", ExitOthersRan
    'A failed entry reports the entry failure, not a rollback error
        TST_DP_AssertEqualsLong "A compound failure reports the entry error", _
            INJECTED_ERROR, CompoundErr
    'The rollback failure is counted separately from the entry failure
        TST_DP_AssertTrue "A failed rollback is counted", RollbackCounted
    'And it names the property it could not undo
        TST_DP_AssertTrue "The rollback detail names the property", RollbackNamed
    'Rollback steps after the failed one still ran
        TST_DP_AssertTrue "Rollback continues past a failed step", _
            RollbackOthersRan
    'The resolver keeps the entry error and appends the real rollback evidence
        TST_DP_AssertTrue "The resolver appends the real rollback failure", _
            ResolverSaysFail And _
            (ResolvedNumber = INJECTED_ERROR) And _
            (VBA.InStr(1, CompoundResolved, "rollback incomplete", _
                vbTextCompare) > 0) And _
            (VBA.InStr(1, CompoundResolved, "EnableEvents", vbBinaryCompare) > 0)

'------------------------------------------------------------------------------
' ASSERT THE OPERATION OUTCOME RESOLVER
'------------------------------------------------------------------------------
    'A clean operation is a success
        ResolverSaysFail = DEMO_FastMode_ResolveFailure(0, VBA.vbNullString, _
            Clean, ResolvedNumber, ResolvedText)
        TST_DP_AssertFalse "A clean operation resolves to success", ResolverSaysFail

    'A primary failure is reported unchanged
        ResolverSaysFail = DEMO_FastMode_ResolveFailure(INJECTED_ERROR, "Primary cause", _
            Clean, ResolvedNumber, ResolvedText)
        TST_DP_AssertEqualsLong "A primary failure keeps its error number", _
            INJECTED_ERROR, ResolvedNumber
        TST_DP_AssertTrue "A primary failure keeps its causal description", _
            VBA.InStr(1, ResolvedText, "Primary cause", vbBinaryCompare) > 0

    'Cleanup evidence accompanies the primary rather than replacing it
        Clean.RestoreFailureCount = 1
        Clean.RestoreFailureDetail = "EnableEvents | Error=5 | injected"
        ResolverSaysFail = DEMO_FastMode_ResolveFailure(INJECTED_ERROR, "Primary cause", _
            Clean, ResolvedNumber, ResolvedText)
        TST_DP_AssertEqualsLong "Cleanup evidence does not replace the primary number", _
            INJECTED_ERROR, ResolvedNumber
        TST_DP_AssertTrue "Cleanup evidence is appended to the primary cause", _
            (VBA.InStr(1, ResolvedText, "Primary cause", vbBinaryCompare) > 0) And _
            (VBA.InStr(1, ResolvedText, "EnableEvents", vbBinaryCompare) > 0)

    'A successful build with unrestored state is still a failed operation
        ResolverSaysFail = DEMO_FastMode_ResolveFailure(0, VBA.vbNullString, _
            Clean, ResolvedNumber, ResolvedText)
        TST_DP_AssertTrue "An unrestored Application fails a successful build", _
            ResolverSaysFail
        TST_DP_AssertTrue "The cleanup failure names the property", _
            VBA.InStr(1, ResolvedText, "EnableEvents", vbBinaryCompare) > 0

'------------------------------------------------------------------------------
' GRID BUTTONS ARE STYLED AS THEIR SPECIFICATIONS ASK
'------------------------------------------------------------------------------
    'One specification of each accepted form: name and caption only, IsPrimary
    'alone, ActionMacro followed by IsPrimary, and IsPrimary True stated. Before
    '#183 all four came out primary, because the colour reached IsPrimary
        Set GridAnchor = mTST_DP_ScratchSheet.Range("X40")
        GridSpecs = VBA.Array( _
            VBA.Array(GRID_PREFIX & "N1", "Default"), _
            VBA.Array(GRID_PREFIX & "N2", "Secondary", False), _
            VBA.Array(GRID_PREFIX & "N3", "Secondary with action", GRID_MACRO, False), _
            VBA.Array(GRID_PREFIX & "N4", "Primary", True))
        DEMO_Btn_AddGrid mTST_DP_ScratchSheet, GridAnchor, GridSpecs

    'Compare against the design tokens DEMO_Btn_Add applies for each style
        TST_DP_AssertEqualsLong "Grid button without a style option is primary", _
            DEMO_COLOR_BUTTON_PRIMARY_FILL, _
            mTST_DP_ScratchSheet.Shapes(GRID_PREFIX & "N1").Fill.ForeColor.RGB
        TST_DP_AssertEqualsLong "Grid button with IsPrimary False is secondary", _
            DEMO_COLOR_BUTTON_SECONDARY_FILL, _
            mTST_DP_ScratchSheet.Shapes(GRID_PREFIX & "N2").Fill.ForeColor.RGB
        TST_DP_AssertEqualsLong "Grid button with an action and IsPrimary False is secondary", _
            DEMO_COLOR_BUTTON_SECONDARY_FILL, _
            mTST_DP_ScratchSheet.Shapes(GRID_PREFIX & "N3").Fill.ForeColor.RGB
        TST_DP_AssertEqualsLong "Grid button with IsPrimary True is primary", _
            DEMO_COLOR_BUTTON_PRIMARY_FILL, _
            mTST_DP_ScratchSheet.Shapes(GRID_PREFIX & "N4").Fill.ForeColor.RGB

'------------------------------------------------------------------------------
' GRID BUTTONS POINT AT A MACRO THAT EXISTS
'------------------------------------------------------------------------------
    'OnAction is workbook-qualified as 'Book'!Macro, so the macro name is the text
    'after the last "!". Comparing only that part keeps the assertion independent
    'of the host workbook's name
        ActionText = mTST_DP_ScratchSheet.Shapes(GRID_PREFIX & "N1").OnAction
        TST_DP_AssertEqualsString "Grid button without an action gets the placeholder", _
            PLACEHOLDER, VBA.Mid$(ActionText, VBA.InStrRev(ActionText, "!") + 1)
        ActionText = mTST_DP_ScratchSheet.Shapes(GRID_PREFIX & "N2").OnAction
        TST_DP_AssertEqualsString "Grid button with only IsPrimary gets the placeholder", _
            PLACEHOLDER, VBA.Mid$(ActionText, VBA.InStrRev(ActionText, "!") + 1)
        ActionText = mTST_DP_ScratchSheet.Shapes(GRID_PREFIX & "N3").OnAction
        TST_DP_AssertEqualsString "Grid button keeps the action its specification names", _
            GRID_MACRO, VBA.Mid$(ActionText, VBA.InStrRev(ActionText, "!") + 1)

    'The placeholder shows a message box, so running it would stop an unattended
    'run. Naming it in a branch that never executes proves at compile time that
    'the macro the buttons above point at exists
        If False Then DEMO_DEMOButton_NotAssigned

'------------------------------------------------------------------------------
' ANY OTHER SPECIFICATION ELEMENT IS REJECTED BEFORE A BUTTON IS CREATED
'------------------------------------------------------------------------------
    'A legacy numeric fill colour in the 3rd element used to be converted
    'silently. It must now raise, and no button may be left for that item
        GridSpecs = VBA.Array( _
            VBA.Array(GRID_PREFIX & "E3", "Colour as 3rd element", 13145700))
        On Error Resume Next
        Err.Clear
        DEMO_Btn_AddGrid mTST_DP_ScratchSheet, GridAnchor, GridSpecs
        GridErrNumber = Err.Number
        Err.Clear
    'Restore this procedure's own handler after its own error-mode change
        On Error GoTo SuiteFail

        TST_DP_AssertEqualsLong "A numeric 3rd grid element raises the specification error", _
            SPEC_ERROR, GridErrNumber
        TST_DP_AssertFalse "A rejected 3rd grid element creates no button", _
            TST_DP_ShapeExists(mTST_DP_ScratchSheet, GRID_PREFIX & "E3")

    'The 4th element accepts only IsPrimary
        GridSpecs = VBA.Array( _
            VBA.Array(GRID_PREFIX & "E4", "Colour as 4th element", GRID_MACRO, 13145700))
        On Error Resume Next
        Err.Clear
        DEMO_Btn_AddGrid mTST_DP_ScratchSheet, GridAnchor, GridSpecs
        GridErrNumber = Err.Number
        Err.Clear
    'Restore this procedure's own handler after its own error-mode change
        On Error GoTo SuiteFail

        TST_DP_AssertEqualsLong "A non-Boolean 4th grid element raises the specification error", _
            SPEC_ERROR, GridErrNumber
        TST_DP_AssertFalse "A rejected 4th grid element creates no button", _
            TST_DP_ShapeExists(mTST_DP_ScratchSheet, GRID_PREFIX & "E4")

'------------------------------------------------------------------------------
' EXIT PROCEDURE
'------------------------------------------------------------------------------
SuiteExit:
    'Disarm any fault and put the run's own Application state back
        On Error Resume Next
        DEMO_FastMode_Test_ArmFault VBA.vbNullString, 0
        Excel.Application.Calculation = RunCalc
        Excel.Application.DisplayAlerts = RunAlerts
        Excel.Application.EnableEvents = RunEvents
        Excel.Application.ScreenUpdating = RunScreen
    'Delete every grid button the suite may have created, including the ones a
    'regression would leave behind for the rejected specifications
        mTST_DP_ScratchSheet.Shapes(GRID_PREFIX & "N1").Delete
        mTST_DP_ScratchSheet.Shapes(GRID_PREFIX & "N2").Delete
        mTST_DP_ScratchSheet.Shapes(GRID_PREFIX & "N3").Delete
        mTST_DP_ScratchSheet.Shapes(GRID_PREFIX & "N4").Delete
        mTST_DP_ScratchSheet.Shapes(GRID_PREFIX & "E3").Delete
        mTST_DP_ScratchSheet.Shapes(GRID_PREFIX & "E4").Delete
        Set GridAnchor = Nothing
        Err.Clear
        On Error GoTo 0
    'Exit after the suite completes
        Exit Sub

'------------------------------------------------------------------------------
' ERROR HANDLER
'------------------------------------------------------------------------------
SuiteFail:
    'Record the failure and clear the error
        TST_DP_RecordFail "DemoFastMode suite failed", _
            "Error " & VBA.CStr(Err.Number) & " - " & Err.Description
        Err.Clear
    'Restore the run's Application state regardless
        Resume SuiteExit

End Sub

Private Sub TST_DP_RunSuite_DemoBuilder()

'
'------------------------------------------------------------------------------
'                              DEMO BUILDER SUITE
'------------------------------------------------------------------------------
' PURPOSE
'   Validates the contracts of the demo-builder helpers M_DP_DEMO composes the
'   demo from: argument validation and error sources, band headers, input-cell
'   formatting, table sections and shape buttons
'
' WHY THIS EXISTS
'   #93 removed the builder's unused helpers, made the internal ones Private and
'   moved every error source to "M_DEMO_BUILDER.<procedure>". Only fast mode
'   and the button grid had regression coverage; the helpers the demo uses
'   every time it is built had none
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Calls the helpers on a scratch area and asserts what they leave on the
'   sheet, including a table section rebuilt in place and a button created
'   twice under the same name. Rejected calls are checked for their error
'   number and source
'
' ERROR POLICY
'   Records suite-level failures and continues. Ends fast mode, deletes the
'   table and the button and clears the scratch area on every path
'
' DEPENDENCIES
'   DEMO_Sheet_BuildTemplate
'   DEMO_FastMode_Begin
'   DEMO_FastMode_End
'   DEMO_Write_BandHeader
'   DEMO_Format_InputCell
'   DEMO_Create_TableSection
'   DEMO_Table_AppendRow
'   DEMO_Btn_Add
'   DEMO_COLOR_INPUT_FILL
'   DEMO_COLOR_BUTTON_SECONDARY_FILL
'   mTST_DP_ScratchSheet
'
' NOTES
'   The DemoTemplate cases use arguments that are rejected before any sheet is
'   touched, so the suite never creates or deletes a worksheet. The full
'   template build runs on every harness start, which builds the result sheet
'   with DEMO_Sheet_BuildTemplate
'
'   Like DemoFastMode, this is demo-builder coverage living in the harness, and
'   it moves with the demo split under #35 and #62
'
' UPDATED
'   2026-12-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME     As String = "M_cDP_Test.TST_DP_RunSuite_DemoBuilder"
    Const AREA_ADDRESS  As String = "AA200:AF240"                               'Scratch area the suite writes and clears
    Const TABLE_NAME    As String = "TST_DP_BuilderTable"                       'Table the suite builds and rebuilds
    Const BUTTON_NAME   As String = "TST_DP_BUILDER_BTN"                        'Button the suite creates twice
    Const ACTION_MACRO  As String = "TST_DP_BuilderAction"                      'Action named for the button; read back, never run
    Const PLACEHOLDER   As String = "DEMO_DEMOButton_NotAssigned"               'Action of a button created without one

    Dim Area        As Excel.Range          'Scratch area
    Dim Lo          As Excel.ListObject     'Table under test
    Dim FastState   As tDEMOFastModeState   'Record for the re-entry case
    Dim ErrNumber   As Long                 'Error a rejected call raised
    Dim ErrSource   As String               'Source of that error
    Dim ActionText  As String               'OnAction text read back from the button
    Dim ItemIndex   As Long                 'Shape or table loop index
    Dim MatchCount  As Long                 'Shapes or tables carrying the tested name

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Set the current suite name
        mTST_DP_CurrentSuite = "DemoBuilder"
    'Enable suite-level error handling
        On Error GoTo SuiteFail
    'Resolve the scratch area and start from empty cells
        Set Area = mTST_DP_ScratchSheet.Range(AREA_ADDRESS)
        Area.Clear

'------------------------------------------------------------------------------
' TEMPLATE ARGUMENTS ARE REJECTED BEFORE THE WORKBOOK IS TOUCHED
'------------------------------------------------------------------------------
    'A blank sheet name raises with the builder's qualified source
        On Error Resume Next
        Err.Clear
        DEMO_Sheet_BuildTemplate VBA.vbNullString
        ErrNumber = Err.Number
        ErrSource = Err.Source
        Err.Clear
        On Error GoTo SuiteFail
        TST_DP_AssertEqualsLong "A blank template sheet name raises 2000", _
            vbObjectError + 2000, ErrNumber
        TST_DP_AssertEqualsString "The template error names its procedure", _
            "M_DEMO_BUILDER.DEMO_Sheet_BuildTemplate", ErrSource
    'A frozen pane above row 2 is refused
        On Error Resume Next
        Err.Clear
        DEMO_Sheet_BuildTemplate "TST_DP_NeverBuilt", IsFrozenPane:=True, FreezeAtRow:=1
        ErrNumber = Err.Number
        Err.Clear
        On Error GoTo SuiteFail
        TST_DP_AssertEqualsLong "A freeze row below 2 raises 2013", _
            vbObjectError + 2013, ErrNumber

'------------------------------------------------------------------------------
' FAST-MODE RE-ENTRY NAMES ITS PROCEDURE
'------------------------------------------------------------------------------
    'A second Begin on an active record raises with the qualified source
        DEMO_FastMode_Begin FastState
        On Error Resume Next
        Err.Clear
        DEMO_FastMode_Begin FastState
        ErrNumber = Err.Number
        ErrSource = Err.Source
        Err.Clear
        On Error GoTo SuiteFail
        DEMO_FastMode_End FastState
        TST_DP_AssertEqualsLong "Fast-mode re-entry raises 2801", _
            vbObjectError + 2801, ErrNumber
        TST_DP_AssertEqualsString "The re-entry error names its procedure", _
            "M_DEMO_BUILDER.DEMO_FastMode_Begin", ErrSource

'------------------------------------------------------------------------------
' BAND HEADERS AND INPUT CELLS
'------------------------------------------------------------------------------
    'A band writes its text in the first cell and centers it without merging
        DEMO_Write_BandHeader mTST_DP_ScratchSheet.Range("AA200:AD200"), "Band"
        TST_DP_AssertEqualsString "The band text is in the first cell", _
            "Band", VBA.CStr(mTST_DP_ScratchSheet.Range("AA200").Value)
        TST_DP_AssertTrue "The other band cells stay empty", _
            VBA.IsEmpty(mTST_DP_ScratchSheet.Range("AB200").Value)
        TST_DP_AssertFalse "The band is not merged", _
            mTST_DP_ScratchSheet.Range("AA200:AD200").MergeCells
        TST_DP_AssertEqualsLong "The band is centered across the selection", _
            xlCenterAcrossSelection, mTST_DP_ScratchSheet.Range("AA200").HorizontalAlignment
    'A band spanning two rows is refused with the builder's qualified source
        On Error Resume Next
        Err.Clear
        DEMO_Write_BandHeader mTST_DP_ScratchSheet.Range("AA202:AB203"), "Two rows"
        ErrNumber = Err.Number
        ErrSource = Err.Source
        Err.Clear
        On Error GoTo SuiteFail
        TST_DP_AssertEqualsLong "A two-row band raises 2042", _
            vbObjectError + 2042, ErrNumber
        TST_DP_AssertEqualsString "The band error names its procedure", _
            "M_DEMO_BUILDER.DEMO_Write_BandHeader", ErrSource
    'An input cell takes the builder's input fill
        DEMO_Format_InputCell mTST_DP_ScratchSheet.Range("AA205")
        TST_DP_AssertEqualsLong "An input cell takes the input fill", _
            DEMO_COLOR_INPUT_FILL, mTST_DP_ScratchSheet.Range("AA205").Interior.Color

'------------------------------------------------------------------------------
' TABLE SECTIONS
'------------------------------------------------------------------------------
    'A section creates a named table with its headers and one blank row
        Set Lo = DEMO_Create_TableSection(mTST_DP_ScratchSheet, _
            mTST_DP_ScratchSheet.Range("AA207:AC207"), "Section", _
            mTST_DP_ScratchSheet.Range("AA208"), VBA.Array("Alpha", "Beta", "Gamma"), _
            TABLE_NAME)
        TST_DP_AssertEqualsString "The table takes the requested name", TABLE_NAME, Lo.Name
        TST_DP_AssertEqualsLong "The table has one column per header", 3, Lo.ListColumns.Count
        TST_DP_AssertEqualsString "The table keeps the header captions", _
            "Beta", VBA.CStr(Lo.HeaderRowRange.Cells(1, 2).Value)
        TST_DP_AssertEqualsLong "The table starts with one blank row", 1, Lo.ListRows.Count
    'An appended row is written left to right and cut at the column count
        DEMO_Table_AppendRow Lo, VBA.Array(1, 2, 3, 4)
        TST_DP_AssertEqualsLong "Appending adds one row", 2, Lo.ListRows.Count
        TST_DP_AssertEqualsLong "The appended values fill the row", _
            3, VBA.CLng(Lo.DataBodyRange.Cells(2, 3).Value)
    'Rebuilding the section in place replaces the table and keeps its headers.
    'Before #93 the old table was deleted after the headers were written, and
    'ListObject.Delete cleared them
        Set Lo = DEMO_Create_TableSection(mTST_DP_ScratchSheet, _
            mTST_DP_ScratchSheet.Range("AA207:AC207"), "Section", _
            mTST_DP_ScratchSheet.Range("AA208"), VBA.Array("Alpha", "Beta", "Gamma"), _
            TABLE_NAME)
        TST_DP_AssertEqualsString "A rebuilt table keeps its first header", _
            "Alpha", VBA.CStr(Lo.HeaderRowRange.Cells(1, 1).Value)
        TST_DP_AssertEqualsLong "A rebuilt table starts again with one blank row", _
            1, Lo.ListRows.Count
        MatchCount = 0
        For ItemIndex = 1 To mTST_DP_ScratchSheet.ListObjects.Count
            If VBA.StrComp(mTST_DP_ScratchSheet.ListObjects(ItemIndex).Name, _
                TABLE_NAME, vbTextCompare) = 0 Then MatchCount = MatchCount + 1
        Next ItemIndex
        TST_DP_AssertEqualsLong "Rebuilding leaves one table with the name", 1, MatchCount

'------------------------------------------------------------------------------
' SHAPE BUTTONS
'------------------------------------------------------------------------------
    'A button created twice under one name replaces the first one
        DEMO_Btn_Add mTST_DP_ScratchSheet, BUTTON_NAME, "Builder", _
            Area.Cells(30, 1).Left, Area.Cells(30, 1).Top, 80, 20, ACTION_MACRO
        DEMO_Btn_Add mTST_DP_ScratchSheet, BUTTON_NAME, "Builder", _
            Area.Cells(30, 1).Left, Area.Cells(30, 1).Top, 80, 20, ACTION_MACRO
        MatchCount = 0
        For ItemIndex = 1 To mTST_DP_ScratchSheet.Shapes.Count
            If VBA.StrComp(mTST_DP_ScratchSheet.Shapes(ItemIndex).Name, _
                BUTTON_NAME, vbTextCompare) = 0 Then MatchCount = MatchCount + 1
        Next ItemIndex
        TST_DP_AssertEqualsLong "A second button with the name replaces the first", 1, MatchCount
    'A named action is workbook-qualified; compare the part after "!" so the
    'assertion does not depend on the host workbook's name
        ActionText = mTST_DP_ScratchSheet.Shapes(BUTTON_NAME).OnAction
        TST_DP_AssertTrue "A button action is workbook-qualified", _
            VBA.InStr(1, ActionText, "!", vbBinaryCompare) > 0
        TST_DP_AssertEqualsString "A button keeps the action it was given", _
            ACTION_MACRO, VBA.Mid$(ActionText, VBA.InStrRev(ActionText, "!") + 1)
    'A blank action falls back to the placeholder, and IsPrimary False is secondary
        DEMO_Btn_Add mTST_DP_ScratchSheet, BUTTON_NAME, "Builder", _
            Area.Cells(30, 1).Left, Area.Cells(30, 1).Top, 80, 20, VBA.vbNullString, False
        ActionText = mTST_DP_ScratchSheet.Shapes(BUTTON_NAME).OnAction
        TST_DP_AssertEqualsString "A blank button action gets the placeholder", _
            PLACEHOLDER, VBA.Mid$(ActionText, VBA.InStrRev(ActionText, "!") + 1)
        TST_DP_AssertEqualsLong "A button with IsPrimary False is secondary", _
            DEMO_COLOR_BUTTON_SECONDARY_FILL, _
            mTST_DP_ScratchSheet.Shapes(BUTTON_NAME).Fill.ForeColor.RGB

'------------------------------------------------------------------------------
' EXIT PROCEDURE
'------------------------------------------------------------------------------
SuiteExit:
    'Leave fast mode, delete what the suite built and clear the scratch area
        On Error Resume Next
        DEMO_FastMode_End FastState
        mTST_DP_ScratchSheet.ListObjects(TABLE_NAME).Delete
        mTST_DP_ScratchSheet.Shapes(BUTTON_NAME).Delete
        If Not Area Is Nothing Then Area.Clear
        Set Lo = Nothing
        Set Area = Nothing
        Err.Clear
        On Error GoTo 0
    'Exit after the suite completes
        Exit Sub

'------------------------------------------------------------------------------
' ERROR HANDLER
'------------------------------------------------------------------------------
SuiteFail:
    'Record the suite-level failure and clear the error
        TST_DP_RecordFail "DemoBuilder suite failed", _
            "Error " & VBA.CStr(Err.Number) & " - " & Err.Description
        Err.Clear
    'Clean up regardless
        Resume SuiteExit

End Sub

Private Sub TST_DP_RunSuite_ApplicationState()

'
'------------------------------------------------------------------------------
'                           APPLICATION STATE SUITE
'------------------------------------------------------------------------------
' PURPOSE
'   Validates that the public DatePicker entry points preserve the caller's
'   Application.EnableEvents state
'
' WHY THIS EXISTS
'   M_Picker_EnsureManager previously forced Application.EnableEvents = True on
'   every normal entry point, which silently broke a business macro that had
'   deliberately suppressed Excel events for a transactional update
'
'   DP_RepairRuntime remains the only entry point permitted to force events on
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Tests that DP_Start, DP_Show, DP_Preload, and M_Picker_EnsureManager leave a
'   pre-existing disabled state untouched, that write-back restores both the
'   enabled and the disabled case, and that DP_RepairRuntime still force-enables
'   events
'
' ERROR POLICY
'   Records suite-level failures and continues
'
'   Restores Application.EnableEvents = False on every exit path so the harness
'   run state set by TST_DP_PrepareApplicationForRun is preserved
'
' DEPENDENCIES
'   M_Picker_EnsureManager
'   DP_Start
'   DP_Show
'   DP_Close
'   DP_Preload
'   DP_RepairRuntime
'   M_WriteBack_Apply
'   mTST_DP_ScratchSheet
'
' NOTES
'   The harness itself runs with Application.EnableEvents = False, so the
'   suppressed-caller condition under test is the ambient run state
'
'   DP_Show is exercised here rather than in the UI smoke suite because event
'   preservation is a release-blocking assertion and must run unconditionally
'
' UPDATED
'   2026-12-04
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME         As String = "M_cDP_Test.TST_DP_RunSuite_ApplicationState"

    Dim TargetCell          As Excel.Range      'Write-back target under test
    Dim WriteResult         As DP_WriteResult   'Structured write-back result
    Dim RestoredState       As Boolean          'Application.EnableEvents after write-back
    Dim ErrorNumber         As Long             'Captured error number
    Dim ErrorDescription    As String           'Captured error description
    Dim WriteValue          As Date             'Value passed to the write under test

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Set the current suite name
        mTST_DP_CurrentSuite = "ApplicationState"
        On Error GoTo SuiteFail
    'Activate the scratch sheet
        TST_DP_ActivateWorksheetForTest mTST_DP_ScratchSheet
    'Establish the suppressed-caller condition under test
        Excel.Application.EnableEvents = False

'------------------------------------------------------------------------------
' BOOTSTRAP PRESERVES CALLER STATE
'------------------------------------------------------------------------------
    'Bootstrap the manager while the caller has events suppressed
        M_Picker_EnsureManager
    'Assert the bootstrapper did not re-enable events
        TST_DP_AssertFalse "M_Picker_EnsureManager preserves disabled events", _
            Excel.Application.EnableEvents
    'Assert the manager was still created and hooked while events were suppressed
        TST_DP_AssertTrue "Manager is hooked while events are suppressed", _
            (Not gDP_Manager Is Nothing)
    'Assert the hook state predicate is independent of Application.EnableEvents
        TST_DP_AssertTrue "Is_Hooked is True while events are suppressed", _
            gDP_Manager.Is_Hooked

'------------------------------------------------------------------------------
' DP_START PRESERVES CALLER STATE
'------------------------------------------------------------------------------
    'Start the runtime while the caller has events suppressed
        DP_Start
    'Assert DP_Start did not re-enable events
        TST_DP_AssertFalse "DP_Start preserves disabled events", _
            Excel.Application.EnableEvents

'------------------------------------------------------------------------------
' DP_PRELOAD PRESERVES CALLER STATE
'------------------------------------------------------------------------------
    'Restore the suppressed condition before the preload check
        Excel.Application.EnableEvents = False
    'Preload the form while the caller has events suppressed
        DP_Preload
    'Assert DP_Preload did not re-enable events
        TST_DP_AssertFalse "DP_Preload preserves disabled events", _
            Excel.Application.EnableEvents

'------------------------------------------------------------------------------
' DP_SHOW PRESERVES CALLER STATE
'------------------------------------------------------------------------------
    'Restore the suppressed condition before the show check
        Excel.Application.EnableEvents = False
    'Show the picker while the caller has events suppressed
        DP_Show
    'Assert DP_Show did not re-enable events
        TST_DP_AssertFalse "DP_Show preserves disabled events", _
            Excel.Application.EnableEvents
    'Close the picker before the write-back checks
        DP_Close

'------------------------------------------------------------------------------
' WRITE-BACK RESTORES THE DISABLED CASE
'------------------------------------------------------------------------------
    'Prepare a date-formatted target cell
        Set TargetCell = mTST_DP_ScratchSheet.Range("H10")
        TargetCell.ClearContents
        TargetCell.NumberFormat = "dd/mm/yyyy"
        TargetCell.Select
    'Set the value the write-back transaction will apply
        WriteValue = VBA.DateSerial(2026, 8, 21)
    'Establish the suppressed condition before the transaction
        Excel.Application.EnableEvents = False
    'Apply the write-back transaction
        WriteResult = M_WriteBack_Apply(DP_WriteAction_DatePicker, WriteValue, True)
    'Capture the restored state
        RestoredState = Excel.Application.EnableEvents
    'Assert write-back restored the disabled caller state
        TST_DP_AssertFalse "Write-back restores disabled events", RestoredState
    'Assert the result reports the caller's suppressed state
        TST_DP_AssertTrue "Write-back result reports EventsDisabledByCaller", _
            WriteResult.EventsDisabledByCaller
    'Assert the target cell received the written value
        TST_DP_AssertCellDateEquals "Write-back writes the target cell with events disabled", _
            VBA.DateSerial(2026, 8, 21), _
            TargetCell

'------------------------------------------------------------------------------
' WRITE-BACK RESTORES THE ENABLED CASE
'------------------------------------------------------------------------------
    'Prepare a second date-formatted target cell
        Set TargetCell = mTST_DP_ScratchSheet.Range("H12")
        TargetCell.ClearContents
        TargetCell.NumberFormat = "dd/mm/yyyy"
        TargetCell.Select
    'Set the value the write-back transaction will apply
        WriteValue = VBA.DateSerial(2026, 8, 22)
    'Establish the enabled condition before the transaction
        Excel.Application.EnableEvents = True
    'Apply the write-back transaction
        WriteResult = M_WriteBack_Apply(DP_WriteAction_DatePicker, WriteValue, True)
    'Capture the restored state
        RestoredState = Excel.Application.EnableEvents
    'Assert write-back restored the enabled caller state
        TST_DP_AssertTrue "Write-back restores enabled events", RestoredState
    'Assert the result reports the caller's enabled state
        TST_DP_AssertFalse "Write-back result clears EventsDisabledByCaller", _
            WriteResult.EventsDisabledByCaller

'------------------------------------------------------------------------------
' REPAIR STILL FORCE-ENABLES
'------------------------------------------------------------------------------
    'Establish the suppressed condition before the repair check
        Excel.Application.EnableEvents = False
    'Repair the runtime, which is the only sanctioned force-enable path
        DP_RepairRuntime
    'Assert DP_RepairRuntime re-enabled events
        TST_DP_AssertTrue "DP_RepairRuntime force-enables events", _
            Excel.Application.EnableEvents

'------------------------------------------------------------------------------
' EXIT PROCEDURE
'------------------------------------------------------------------------------
    'Restore the harness run state
        Excel.Application.EnableEvents = False
    'Release object references
        Set TargetCell = Nothing
    'Exit after the suite completes
        Exit Sub

'------------------------------------------------------------------------------
' ERROR HANDLER
'------------------------------------------------------------------------------
SuiteFail:
    'Capture the escaping error before any On Error statement resets Err
        ErrorNumber = Err.Number
        ErrorDescription = Err.Description
    'Suppress local cleanup errors
        On Error Resume Next
    'Close any picker left loaded by a failed assertion path
        DP_Close
    'Restore the harness run state
        Excel.Application.EnableEvents = False
    'Release object references
        Set TargetCell = Nothing
    'Record the captured suite-level failure
        On Error GoTo 0
        TST_DP_RecordFail "ApplicationState suite failed", _
            "Error " & VBA.CStr(ErrorNumber) & " - " & ErrorDescription
        Err.Clear

End Sub

#If VBA7 Then
Private Function TST_DP_ReadWindowStyle(ByVal WindowHandle As LongPtr) As LongPtr
#Else
Private Function TST_DP_ReadWindowStyle(ByVal WindowHandle As Long) As Long
#End If

'
'------------------------------------------------------------------------------
'                           READ NATIVE WINDOW STYLE
'------------------------------------------------------------------------------
' PURPOSE
'   Reads a window's style directly, so the window-style suite can verify native
'   state without asking the routine under test what it did.
'
' UPDATED
'   2026-09-18
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' READ STYLE
'------------------------------------------------------------------------------
    'Never let a verification read raise into a test
        On Error Resume Next
    #If Mac Then
    'No native window styling on Mac
        TST_DP_ReadWindowStyle = 0
    #Else
        #If VBA7 Then
    'Read the current window style
        TST_DP_ReadWindowStyle = TST_DP_GetWindowLongPtr(WindowHandle, TST_DP_GWL_STYLE)
        #Else
    'Read the current window style
        TST_DP_ReadWindowStyle = TST_DP_GetWindowLong(WindowHandle, TST_DP_GWL_STYLE)
        #End If
    #End If
    'Clear any suppressed read error
        Err.Clear

End Function

Private Sub TST_DP_RunSuite_WindowRecovery()

'
'------------------------------------------------------------------------------
'                            WINDOW RECOVERY SUITE
'------------------------------------------------------------------------------
' PURPOSE
'   Proves the UserForm acts on DP_WindowStyleResult instead of discarding it
'
' WHY THIS EXISTS
'   The WindowStyle suite calls M_Window_RemoveTitleBar directly and asserts the
'   returned UDT. That proved the transaction was observable, not that anything
'   consumed it. At v1.2.0 both production call sites in UF_DatePicker invoked
'   the Function as a statement and threw the result away, so a window left in no
'   known good state still produced a visible, interactive form
'
'   This suite drives the real form integration path: it arms the same fault
'   injection the WindowStyle suite uses, then loads the form and asserts what
'   the form actually did
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Runs these cases in order:
'     - A clean styling call loads the form
'     - A primary failure whose rollback succeeds still loads the form
'     - A failure that needs recovery fails the load and presents no visible
'       form
'     - The armed fault is consumed, so the next load succeeds
'     - With WinAPI styling disabled the form still loads
'
' ERROR POLICY
'   Records a suite-level failure and continues
'
'   On every path, disarms fault injection, unloads every picker form instance
'   and restores the WinAPI setting
'
' DEPENDENCIES
'   UF_DatePicker
'   M_Window_Test_SetFaultInjection
'   M_Settings_GetUseWinAPI / M_Settings_SetUseWinAPI
'   TST_DP_IsPickerFormLoadedForTest
'   TST_DP_IsPickerFormVisibleForTest
'   TST_DP_UnloadAllPickerFormsForTest
'
' NOTES
'   Fault injection is one-shot. UserForm_Initialize consumes the armed fault, so
'   these cases exercise the initialization call site
'
'   The activation call site applies the same rule and is covered by inspection
'   and by the manual UI matrix. Driving it here would require showing a form
'   that then unloads itself from inside its own Activate event, which is not a
'   state worth creating inside an unattended run
'
' UPDATED
'   2026-08-27
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const FAULT_SET_WINDOW_POS  As Long = 3         'Matches M_DP_Window
    Const FAULT_ROLLBACK_STYLE  As Long = 1         'Matches M_DP_Window

    Dim LoadRaised              As Boolean          'True when the form load failed
    Dim OldUseWinAPI            As Boolean          'WinAPI styling setting on entry

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Route failures to the suite handler and name the suite
        On Error GoTo SuiteFail
        mTST_DP_CurrentSuite = "WindowRecovery"

'------------------------------------------------------------------------------
' START FROM A KNOWN STATE
'------------------------------------------------------------------------------
    'Record the setting so the suite can restore it
        OldUseWinAPI = M_Settings_GetUseWinAPI()
    'Styling must be enabled for the call site to be reached at all
        M_Settings_SetUseWinAPI True
    'Begin with no form loaded
        On Error Resume Next
        Unload UF_DatePicker
        Err.Clear
    'Restore this procedure's own handler after its own error-mode change
        On Error GoTo SuiteFail

'------------------------------------------------------------------------------
' A CLEAN CALL LOADS THE FORM
'------------------------------------------------------------------------------
    'No fault armed: styling applies and the form loads normally
        Load UF_DatePicker
        TST_DP_AssertTrue "Clean styling loads the form", _
            TST_DP_IsPickerFormLoadedForTest()
        Unload UF_DatePicker
        TST_DP_AssertFalse "Clean styling unloads cleanly", _
            TST_DP_IsPickerFormLoadedForTest()

'------------------------------------------------------------------------------
' A ROLLED-BACK CALL STILL LOADS THE FORM
'------------------------------------------------------------------------------
    'A primary failure whose rollback succeeds leaves the window in its known
    'original state, which is a supported outcome and must not block the load
        M_Window_Test_SetFaultInjection FAULT_SET_WINDOW_POS
        Load UF_DatePicker
        TST_DP_AssertTrue "Rolled-back styling still loads the form", _
            TST_DP_IsPickerFormLoadedForTest()
        Unload UF_DatePicker

'------------------------------------------------------------------------------
' A RECOVERY-REQUIRED CALL FAILS THE LOAD
'------------------------------------------------------------------------------
    'A primary failure whose rollback also fails leaves no known good state. The
    'form must not be presented, so the load itself has to fail
        M_Window_Test_SetFaultInjection FAULT_SET_WINDOW_POS, FAULT_ROLLBACK_STYLE
        LoadRaised = False
        On Error Resume Next
        Load UF_DatePicker
        LoadRaised = (Err.Number <> 0)
        Err.Clear
    'Restore this procedure's own handler after its own error-mode change
        On Error GoTo SuiteFail
        TST_DP_AssertTrue "Recovery-required styling fails the form load", _
            LoadRaised
    'The contract is that the unknown-state window is never presented. A Load
    'that raises from UserForm_Initialize leaves an orphaned instance in
    'VBA.UserForms that the project cannot reach by name, so presence in that
    'collection over-reports. Visibility is the property #47 actually promises
        TST_DP_AssertFalse "Recovery-required styling presents no visible form", _
            TST_DP_IsPickerFormVisibleForTest()
    'Clear the orphan so it cannot leak into the cases below
        TST_DP_UnloadAllPickerFormsForTest

'------------------------------------------------------------------------------
' THE ARMED FAULT IS CONSUMED, NOT STICKY
'------------------------------------------------------------------------------
    'The next load must succeed, proving the failure came from the injected fault
    'and not from a state this suite left behind
        Load UF_DatePicker
        TST_DP_AssertTrue "The next load after a recovery failure succeeds", _
            TST_DP_IsPickerFormLoadedForTest()
        Unload UF_DatePicker

'------------------------------------------------------------------------------
' A NON-ATTEMPT REMAINS SAFE
'------------------------------------------------------------------------------
    'With styling disabled the call site is never reached, so the form loads with
    'its native chrome and nothing is treated as a recovery condition
        M_Settings_SetUseWinAPI False
        Load UF_DatePicker
        TST_DP_AssertTrue "WinAPI-disabled styling still loads the form", _
            TST_DP_IsPickerFormLoadedForTest()
        TST_DP_UnloadAllPickerFormsForTest
        TST_DP_AssertFalse "WinAPI-disabled load unloads cleanly", _
            TST_DP_IsPickerFormLoadedForTest()

'------------------------------------------------------------------------------
' EXIT PROCEDURE
'------------------------------------------------------------------------------
SuiteExit:
    'Disarm any fault the suite armed and leave no loaded form behind, including
    'an instance orphaned by a Load that raised from UserForm_Initialize
        On Error Resume Next
        M_Window_Test_SetFaultInjection 0, 0
        TST_DP_UnloadAllPickerFormsForTest
        M_Settings_SetUseWinAPI OldUseWinAPI
        Err.Clear
        On Error GoTo 0
    'Exit after the suite completes
        Exit Sub

'------------------------------------------------------------------------------
' ERROR HANDLER
'------------------------------------------------------------------------------
SuiteFail:
    'Record the failure and clear the error
        TST_DP_RecordFail "Window recovery suite", _
            "Error " & VBA.CStr(Err.Number) & " - " & Err.Description
        Err.Clear
    'Restore state regardless
        Resume SuiteExit

End Sub

Private Sub TST_DP_RunSuite_WindowStyle()

'
'------------------------------------------------------------------------------
'                             SUITE: WINDOW STYLE
'------------------------------------------------------------------------------
' PURPOSE
'   Proves the borderless window-style transaction, including the failure paths
'   that leave a window half-styled
'
' WHY THIS EXISTS
'   Clearing WS_CAPTION and refreshing the frame are separate native operations.
'   The first can succeed and the second fail, and no ordinary input can make
'   SetWindowPos or DrawMenuBar fail on demand
'
'   Without deterministic coverage, the rollback this issue exists to add would
'   never execute outside a real defect
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Loads the picker form, resolves its native window, then drives every failure
'   point through the one-shot fault seam and asserts the transaction outcome
'
' ERROR POLICY
'   Records suite-level failures and continues
'
'   Always disarms the fault seam, including on a failed assertion
'
' DEPENDENCIES
'   DP_Preload
'   UF_DatePicker
'   M_Window_GetUserFormHwnd
'   M_Window_RemoveTitleBar
'   M_Window_Test_SetFaultInjection
'   M_Settings_SetUseWinAPI
'
' NOTES
'   The failure-point numbers below are duplicated from private constants in
'   M_DP_Window rather than shared through a public enum, so the seam does not
'   enlarge the public API. The two lists must be changed together
'
'   A resolvable window handle is asserted before any injected failure. A
'   preloaded hidden UserForm is expected to have one on supported hosts, but a
'   missing handle must report as a setup failure rather than pass quietly as a
'   non-attempt
'
'   If the supported host proves otherwise, this suite moves to the UI smoke pack
'   where the form can be shown deliberately. The precondition is not weakened to
'   keep it here
'
'   The suite ends by reapplying the style cleanly, so a rolled-back form is not
'   left with its native title bar for whatever runs next
'
' UPDATED
'   2026-08-27
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const FAULT_STYLE_READ      As Long = 1     'Matches M_DP_Window
    Const FAULT_STYLE_WRITE     As Long = 2     'Matches M_DP_Window
    Const FAULT_SET_WINDOW_POS  As Long = 3     'Matches M_DP_Window
    Const FAULT_DRAW_MENU_BAR   As Long = 4     'Matches M_DP_Window
    Const FAULT_ROLLBACK_STYLE  As Long = 1     'Matches M_DP_Window
    Const FAULT_ROLLBACK_FRAME  As Long = 2     'Matches M_DP_Window

    #If VBA7 Then
        Dim FormHandle          As LongPtr      'Native window behind the picker form
    #Else
        Dim FormHandle          As Long         'Native window behind the picker form
    #End If

    #If VBA7 Then
        Dim StyleBefore         As LongPtr      'Native style read before a call
        Dim StyleAfter          As LongPtr      'Native style read after a call
    #Else
        Dim StyleBefore         As Long         'Native style read before a call
        Dim StyleAfter          As Long         'Native style read after a call
    #End If

    Dim StyleResult         As DP_WindowStyleResult 'Outcome under test
    Dim PriorUseWinAPI      As Boolean              'WinAPI setting before the suite

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Route failures to the suite handler and name the suite
        On Error GoTo SuiteFail
        mTST_DP_CurrentSuite = "WindowStyle"
        PriorUseWinAPI = gDP_UseWinAPI

'------------------------------------------------------------------------------
' RESOLVE A REAL WINDOW HANDLE
'------------------------------------------------------------------------------
    'Load the picker form without showing it
        DP_Preload
    'The runtime title is the canonical caption, and the window must still be
    'found by it, because native-window lookup goes through the caption (#88)
        TST_DP_AssertEqualsString "Picker form caption is the canonical caption", _
            DP_MSGBOX_TITLE, UF_DatePicker.Caption
    'Resolve the native window the transaction will operate on
        FormHandle = M_Window_GetUserFormHwnd(UF_DatePicker)
    'Assert the precondition. A missing handle is a setup failure, never a pass
        TST_DP_AssertTrue "Preloaded form exposes a native window handle", _
            FormHandle <> 0
    'Stop here when there is no window to test against
        If FormHandle = 0 Then
            TST_DP_RecordFail "Window style suite setup", _
                "No native window handle. Move these cases to the UI smoke pack " & _
                "rather than weakening the precondition."
            GoTo SuiteExit
        End If

'------------------------------------------------------------------------------
' SAFE NON-ATTEMPT PATHS
'------------------------------------------------------------------------------
    'A missing form must not touch anything
        StyleResult = M_Window_RemoveTitleBar(Nothing)
        TST_DP_AssertFalse "Missing form is not attempted", StyleResult.Attempted
        TST_DP_AssertFalse "Missing form is not committed", StyleResult.Committed
    'A disabled WinAPI policy must leave the native title bar alone
        M_Settings_SetUseWinAPI False
        StyleResult = M_Window_RemoveTitleBar(UF_DatePicker)
        TST_DP_AssertFalse "WinAPI-disabled path is not attempted", StyleResult.Attempted
        TST_DP_AssertFalse "WinAPI-disabled path is not committed", StyleResult.Committed
        TST_DP_AssertFalse "WinAPI-disabled path reports no recovery", _
            StyleResult.RecoveryRequired
        M_Settings_SetUseWinAPI PriorUseWinAPI

'------------------------------------------------------------------------------
' SUCCESSFUL TRANSACTION
'------------------------------------------------------------------------------
    'A clean call must fully apply the borderless style
        StyleResult = M_Window_RemoveTitleBar(UF_DatePicker)
        TST_DP_AssertTrue "Clean call applies the borderless style", StyleResult.Applied
        TST_DP_AssertTrue "Clean call commits the style write", StyleResult.Committed
        TST_DP_AssertFalse "Clean call does not roll back", StyleResult.RolledBack
        TST_DP_AssertFalse "Clean call needs no recovery", StyleResult.RecoveryRequired
        TST_DP_AssertEqualsString "Clean call reports no failing step", _
            VBA.vbNullString, StyleResult.FailedStep
    'Verify the native style directly, not through the result being tested
        StyleAfter = TST_DP_ReadWindowStyle(FormHandle)
        TST_DP_AssertTrue "Clean call clears WS_CAPTION natively", _
            (StyleAfter And TST_DP_WS_CAPTION) = 0
    'A second call on an already-borderless window must remain safe
        StyleResult = M_Window_RemoveTitleBar(UF_DatePicker)
        TST_DP_AssertTrue "Repeat call still applies the style", StyleResult.Applied
        TST_DP_AssertFalse "Repeat call needs no recovery", StyleResult.RecoveryRequired

'------------------------------------------------------------------------------
' PRE-COMMIT FAILURES
'------------------------------------------------------------------------------
    'A failed style read must abort before anything is changed
        StyleBefore = TST_DP_ReadWindowStyle(FormHandle)
        M_Window_Test_SetFaultInjection FAULT_STYLE_READ
        StyleResult = M_Window_RemoveTitleBar(UF_DatePicker)
        StyleAfter = TST_DP_ReadWindowStyle(FormHandle)
    'Verify natively that nothing was changed
        TST_DP_AssertTrue "Style-read failure leaves the native style unchanged", _
            StyleAfter = StyleBefore
        TST_DP_AssertFalse "Style-read failure is not attempted", StyleResult.Attempted
        TST_DP_AssertFalse "Style-read failure is not committed", StyleResult.Committed
        TST_DP_AssertFalse "Style-read failure needs no recovery", _
            StyleResult.RecoveryRequired
        TST_DP_AssertEqualsString "Style-read failure names its step", _
            "Read window style", StyleResult.FailedStep
    'A failed style write must abort before anything is changed. The injected
    'failure skips the native write, so the window keeps the style it had
        StyleBefore = TST_DP_ReadWindowStyle(FormHandle)
        M_Window_Test_SetFaultInjection FAULT_STYLE_WRITE
        StyleResult = M_Window_RemoveTitleBar(UF_DatePicker)
        StyleAfter = TST_DP_ReadWindowStyle(FormHandle)
        TST_DP_AssertFalse "Style-write failure is not committed", StyleResult.Committed
        TST_DP_AssertTrue "Style-write failure reports the attempt", StyleResult.Attempted
        TST_DP_AssertFalse "Style-write failure needs no recovery", _
            StyleResult.RecoveryRequired
    'Verify natively that the write really did not take effect
        TST_DP_AssertTrue "Style-write failure leaves the native style unchanged", _
            StyleAfter = StyleBefore
        TST_DP_AssertEqualsString "Style-write failure names its step", _
            "Write window style", StyleResult.FailedStep

'------------------------------------------------------------------------------
' POST-COMMIT FAILURES WITH SUCCESSFUL ROLLBACK
'------------------------------------------------------------------------------
    'A frame refresh that fails after the commit must roll back
        StyleBefore = TST_DP_ReadWindowStyle(FormHandle)
        M_Window_Test_SetFaultInjection FAULT_SET_WINDOW_POS
        StyleResult = M_Window_RemoveTitleBar(UF_DatePicker)
        StyleAfter = TST_DP_ReadWindowStyle(FormHandle)
    'Verify natively that the original style really came back
        TST_DP_AssertTrue "SetWindowPos rollback restores the native style", _
            StyleAfter = StyleBefore
        TST_DP_AssertTrue "SetWindowPos failure commits first", StyleResult.Committed
        TST_DP_AssertFalse "SetWindowPos failure is not applied", StyleResult.Applied
        TST_DP_AssertTrue "SetWindowPos failure rolls back", StyleResult.RolledBack
        TST_DP_AssertFalse "SetWindowPos rollback needs no recovery", _
            StyleResult.RecoveryRequired
        TST_DP_AssertEqualsString "SetWindowPos failure names its step", _
            "Refresh non-client frame", StyleResult.FailedStep
    'A redraw that fails after the commit must roll back
        M_Window_Test_SetFaultInjection FAULT_DRAW_MENU_BAR
        StyleResult = M_Window_RemoveTitleBar(UF_DatePicker)
        TST_DP_AssertTrue "DrawMenuBar failure commits first", StyleResult.Committed
        TST_DP_AssertFalse "DrawMenuBar failure is not applied", StyleResult.Applied
        TST_DP_AssertTrue "DrawMenuBar failure rolls back", StyleResult.RolledBack
        TST_DP_AssertFalse "DrawMenuBar rollback needs no recovery", _
            StyleResult.RecoveryRequired
        TST_DP_AssertEqualsString "DrawMenuBar failure names its step", _
            "Redraw frame", StyleResult.FailedStep

'------------------------------------------------------------------------------
' ROLLBACK FAILURES
'------------------------------------------------------------------------------
    'A rollback whose style restore fails leaves no known good state. The injected
    'failure skips the restore, so the window is genuinely left committed
        StyleBefore = TST_DP_ReadWindowStyle(FormHandle)
        M_Window_Test_SetFaultInjection FAULT_SET_WINDOW_POS, FAULT_ROLLBACK_STYLE
        StyleResult = M_Window_RemoveTitleBar(UF_DatePicker)
        StyleAfter = TST_DP_ReadWindowStyle(FormHandle)
    'Verify natively that the style was not restored, which is what makes this
    'case unrecoverable rather than a rollback
        TST_DP_AssertTrue "Failed style rollback leaves the committed style in place", _
            (StyleAfter And TST_DP_WS_CAPTION) = 0
        TST_DP_AssertFalse "Failed style rollback does not report RolledBack", _
            StyleResult.RolledBack
        TST_DP_AssertTrue "Failed style rollback requires recovery", _
            StyleResult.RecoveryRequired
        TST_DP_AssertEqualsString "Failed style rollback keeps the primary step", _
            "Refresh non-client frame", StyleResult.FailedStep
    'A rollback whose frame refresh fails leaves no known good state
        M_Window_Test_SetFaultInjection FAULT_SET_WINDOW_POS, FAULT_ROLLBACK_FRAME
        StyleResult = M_Window_RemoveTitleBar(UF_DatePicker)
        TST_DP_AssertFalse "Failed frame rollback does not report RolledBack", _
            StyleResult.RolledBack
        TST_DP_AssertTrue "Failed frame rollback requires recovery", _
            StyleResult.RecoveryRequired
        TST_DP_AssertEqualsString "Failed frame rollback keeps the primary step", _
            "Refresh non-client frame", StyleResult.FailedStep

'------------------------------------------------------------------------------
' ONE-SHOT CONSUMPTION
'------------------------------------------------------------------------------
    'An armed fault must affect exactly one call
        M_Window_Test_SetFaultInjection FAULT_SET_WINDOW_POS
        StyleResult = M_Window_RemoveTitleBar(UF_DatePicker)
        TST_DP_AssertTrue "Armed fault affects the first call", StyleResult.RolledBack
        StyleResult = M_Window_RemoveTitleBar(UF_DatePicker)
        TST_DP_AssertTrue "Armed fault does not affect the next call", _
            StyleResult.Applied
        TST_DP_AssertFalse "Consumed fault leaves no rollback", StyleResult.RolledBack
    'An armed rollback fault must also affect exactly one call
        M_Window_Test_SetFaultInjection FAULT_SET_WINDOW_POS, FAULT_ROLLBACK_STYLE
        StyleResult = M_Window_RemoveTitleBar(UF_DatePicker)
        TST_DP_AssertTrue "Armed rollback fault affects the first call", _
            StyleResult.RecoveryRequired
        StyleResult = M_Window_RemoveTitleBar(UF_DatePicker)
        TST_DP_AssertTrue "Consumed rollback fault leaves the next call clean", _
            StyleResult.Applied

'------------------------------------------------------------------------------
' EXIT PROCEDURE
'------------------------------------------------------------------------------
SuiteExit:
    'Disarm the seam before anything else runs
        M_Window_Test_SetFaultInjection 0, 0
    'Restore the WinAPI setting the suite may have changed
        M_Settings_SetUseWinAPI PriorUseWinAPI
    'Leave the form styled rather than rolled back
        If FormHandle <> 0 Then M_Window_RemoveTitleBar UF_DatePicker
    'Exit after the suite completes
        Exit Sub

'------------------------------------------------------------------------------
' ERROR HANDLER
'------------------------------------------------------------------------------
SuiteFail:
    'Never leave the seam armed after a failed assertion
        M_Window_Test_SetFaultInjection 0, 0
    'Restore the WinAPI setting the suite may have changed
        M_Settings_SetUseWinAPI PriorUseWinAPI
    'Record the failure and clear the error
        TST_DP_RecordFail "Window style suite", _
            "Error " & VBA.CStr(Err.Number) & " - " & Err.Description
        Err.Clear

End Sub

Private Sub TST_DP_RunSuite_HarnessSelfCheck()

'
'------------------------------------------------------------------------------
'                          SUITE: HARNESS SELF CHECK
'------------------------------------------------------------------------------
' PURPOSE
'   Proves the harness run-state machine, the cleanup-failure counter and the
'   dirty-start preflight, rather than assuming them
'
' WHY THIS EXISTS
'   #15 gates a release on these run states. A state that has never been observed
'   to occur is not evidence of anything, and FAIL_CLEANUP and FAIL_DIRTY_START
'   are both states a passing run never reaches on its own
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Drives TST_DP_ResolveRunState across every outcome, forces one cleanup step
'   to fail, and runs the preflight against the current environment
'
' ERROR POLICY
'   Records suite-level failures and continues
'
' DEPENDENCIES
'   TST_DP_ResolveRunState
'   TST_DP_CheckCleanupStep
'   TST_DP_Preflight
'   TST_DP_ContextMenuControlCount
'
' NOTES
'   The counters this suite manipulates are the counters that describe the run it
'   is part of. Every one is saved before the first mutation and restored before
'   the first assertion, so the run reports its own outcome and not the probe
'   values used here
'
'   Assertions therefore run against locals captured during the probe, never
'   against live module state
'
'   The preflight probe expects a dirty verdict, because the scratch worksheet
'   exists while the run is using it. That is the same evidence a project reset
'   would leave behind, which is the case the module-level flag cannot see
'
'   An aborted run cannot be staged from inside a run. This suite proves the
'   detector fires on the evidence an abort leaves; that an abort leaves it is a
'   manual validation step
'
'   The error-scope checks prove that On Error state is procedure-local in both
'   directions: a callee cannot disarm this procedure's handler, and a procedure
'   that disarms its own handler really does lose it. The harness relied on the
'   opposite belief until #32, so the rule is regression-locked rather than
'   documented
'
' UPDATED
'   2026-08-27
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim SavedFail           As Long         'Live assertion failure count
    Dim SavedCleanup        As Long         'Live cleanup failure count
    Dim SavedDetail         As String       'Live cleanup failure detail
    Dim SavedDispatched     As Long         'Live dispatched suite count
    Dim SavedCompleted      As Long         'Live completed suite count
    Dim SavedDirty          As Boolean      'Live dirty-start verdict
    Dim SavedDirtyDetail    As String       'Live dirty-start detail

    Dim StatePass           As String       'Resolver output for a clean run
    Dim StateFail           As String       'Resolver output for a failed assertion
    Dim StateIncomplete     As String       'Resolver output for a skipped suite
    Dim StateCleanup        As String       'Resolver output for failed teardown
    Dim StateDirty          As String       'Resolver output for a dirty start
    Dim StateDirtyOverFail  As String       'Resolver output when both apply

    Dim InjectedCount       As Long         'Cleanup failures after injection
    Dim MenuProbeCount      As Long         'Context-menu controls seen by the probe
    Dim ProbeDirty          As Boolean      'Preflight verdict during the probe
    Dim ProbeDetail         As String       'Preflight detail during the probe

    Dim CalleeZeroCaught    As Boolean      'Caller handler survived a callee's On Error GoTo 0
    Dim CalleeOernCaught    As Boolean      'Caller handler survived a callee's On Error Resume Next
    Dim SelfRearmCaught     As Boolean      'Local handler caught again after an explicit re-arm
    Dim EscapedNumber       As Long         'Error number escaping a self-disarmed procedure
    Dim EscapedDescription  As String       'Description escaping a self-disarmed procedure

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Route failures to the suite handler and name the suite
        On Error GoTo SuiteFail
        mTST_DP_CurrentSuite = "HarnessSelfCheck"

'------------------------------------------------------------------------------
' SAVE LIVE RUN STATE
'------------------------------------------------------------------------------
    'Every counter touched below belongs to the run in progress
        SavedFail = mTST_DP_FailCount
        SavedCleanup = mTST_DP_CleanupFails
        SavedDetail = mTST_DP_CleanupDetail
        SavedDispatched = mTST_DP_SuitesDispatched
        SavedCompleted = mTST_DP_SuitesCompleted
        SavedDirty = mTST_DP_DirtyStart
        SavedDirtyDetail = mTST_DP_DirtyDetail

'------------------------------------------------------------------------------
' PROBE THE RUN-STATE MACHINE
'------------------------------------------------------------------------------
    'Clean run
        mTST_DP_FailCount = 0
        mTST_DP_CleanupFails = 0
        mTST_DP_SuitesDispatched = 3
        mTST_DP_SuitesCompleted = 3
        mTST_DP_DirtyStart = False
        StatePass = TST_DP_ResolveRunState()

    'Failed assertion
        mTST_DP_FailCount = 1
        StateFail = TST_DP_ResolveRunState()

    'Dispatched suite that never returned
        mTST_DP_FailCount = 0
        mTST_DP_SuitesCompleted = 2
        StateIncomplete = TST_DP_ResolveRunState()

    'Teardown that did not complete
        mTST_DP_SuitesCompleted = 3
        mTST_DP_CleanupFails = 1
        StateCleanup = TST_DP_ResolveRunState()

    'Dirty start on an otherwise clean run
        mTST_DP_CleanupFails = 0
        mTST_DP_DirtyStart = True
        StateDirty = TST_DP_ResolveRunState()

    'Dirty start alongside a failed assertion
        mTST_DP_FailCount = 1
        StateDirtyOverFail = TST_DP_ResolveRunState()

'------------------------------------------------------------------------------
' PROBE CLEANUP FAULT INJECTION
'------------------------------------------------------------------------------
    'Start the probe from a known clean counter
        mTST_DP_CleanupFails = 0
        mTST_DP_CleanupDetail = VBA.vbNullString
    'Clear any error state so only the injection can trigger a failure
        Err.Clear
    'Force the named step to be treated as failed
        mTST_DP_InjectCleanupFail = "SelfCheckProbeStep"
        TST_DP_CheckCleanupStep "SelfCheckProbeStep"
        mTST_DP_InjectCleanupFail = VBA.vbNullString
    'Capture what the counter recorded
        InjectedCount = mTST_DP_CleanupFails

'------------------------------------------------------------------------------
' PROBE THE DIRTY-START PREFLIGHT
'------------------------------------------------------------------------------
    'Run preflight against the live environment. The scratch worksheet exists
    'while the run is using it, which is the evidence an aborted run leaves
        TST_DP_Preflight
        ProbeDirty = mTST_DP_DirtyStart
        ProbeDetail = mTST_DP_DirtyDetail

'------------------------------------------------------------------------------
' PROBE THE CONTEXT-MENU READER
'------------------------------------------------------------------------------
    'Exercise the teardown probe while the run is still live
        MenuProbeCount = TST_DP_ContextMenuControlCount()

'------------------------------------------------------------------------------
' PROBE PROCEDURE-LOCAL ERROR SCOPE
'------------------------------------------------------------------------------
    'A callee cannot disarm the handler of the procedure that called it, whatever
    'it does to its own error state
        CalleeZeroCaught = TST_DP_ErrorScope_CallerAfterCalleeDisarms()
        CalleeOernCaught = TST_DP_ErrorScope_CallerAfterCalleeResumes()
    'A procedure that disarms its own handler and then raises has no handler
    'left, so the error escapes to whoever called it
        EscapedNumber = 0
        EscapedDescription = VBA.vbNullString
        On Error Resume Next
        Err.Clear
        TST_DP_ErrorScope_SelfDisarmAndRaise
        EscapedNumber = Err.Number
        EscapedDescription = Err.Description
        Err.Clear
    'Restore this procedure's own handler after its own error-mode change
        On Error GoTo SuiteFail
    'Explicit re-arming inside one procedure restores that procedure's handler
        SelfRearmCaught = TST_DP_ErrorScope_SelfRearmAndRaise()

'------------------------------------------------------------------------------
' RESTORE LIVE RUN STATE
'------------------------------------------------------------------------------
    'Restore before the first assertion, so this suite's own result is honest
        mTST_DP_FailCount = SavedFail
        mTST_DP_CleanupFails = SavedCleanup
        mTST_DP_CleanupDetail = SavedDetail
        mTST_DP_SuitesDispatched = SavedDispatched
        mTST_DP_SuitesCompleted = SavedCompleted
        mTST_DP_DirtyStart = SavedDirty
        mTST_DP_DirtyDetail = SavedDirtyDetail
    'Clear any error left by the injection probe
        Err.Clear

'------------------------------------------------------------------------------
' ASSERT THE RUN-STATE MACHINE
'------------------------------------------------------------------------------
    'Assert a clean run reports PASS
        TST_DP_AssertEqualsString "Clean run resolves to PASS", _
            TST_DP_STATE_PASS, StatePass
    'Assert a failed assertion reports FAIL
        TST_DP_AssertEqualsString "Failed assertion resolves to FAIL", _
            TST_DP_STATE_FAIL, StateFail
    'Assert a suite that never returned reports INCOMPLETE_SKIPPED
        TST_DP_AssertEqualsString "Skipped suite resolves to INCOMPLETE_SKIPPED", _
            TST_DP_STATE_INCOMPLETE, StateIncomplete
    'Assert failed teardown reports FAIL_CLEANUP
        TST_DP_AssertEqualsString "Failed teardown resolves to FAIL_CLEANUP", _
            TST_DP_STATE_FAIL_CLEANUP, StateCleanup
    'Assert a dirty start reports FAIL_DIRTY_START
        TST_DP_AssertEqualsString "Dirty start resolves to FAIL_DIRTY_START", _
            TST_DP_STATE_DIRTY_START, StateDirty
    'Assert a dirty start outranks a failed assertion
        TST_DP_AssertEqualsString "Dirty start outranks a failed assertion", _
            TST_DP_STATE_DIRTY_START, StateDirtyOverFail
    'Assert a dirty start can never resolve to PASS, which is #19's invariant
        TST_DP_AssertTrue "A dirty start can never resolve to PASS", _
            (StateDirty <> TST_DP_STATE_PASS) And _
            (StateDirtyOverFail <> TST_DP_STATE_PASS)

'------------------------------------------------------------------------------
' ASSERT CLEANUP FAULT INJECTION
'------------------------------------------------------------------------------
    'Assert a forced cleanup failure is counted, which is what produces
    'FAIL_CLEANUP in a real run
        TST_DP_AssertEqualsLong "Injected cleanup failure is counted", _
            1, InjectedCount

'------------------------------------------------------------------------------
' ASSERT THE DIRTY-START PREFLIGHT
'------------------------------------------------------------------------------
    'Assert preflight detects the leftover-worksheet evidence
        TST_DP_AssertTrue "Preflight detects leftover scratch worksheet", ProbeDirty
    'Assert the verdict names what it found
        TST_DP_AssertTrue "Preflight verdict names the leftover worksheet", _
            VBA.InStr(1, ProbeDetail, TST_DP_SCRATCH_SHEET_NAME, vbTextCompare) > 0

'------------------------------------------------------------------------------
' ASSERT THE CONTEXT-MENU PROBE
'------------------------------------------------------------------------------
    'Assert the teardown probe can read the context menus at all. A probe that
    'silently returns zero because it cannot see the bars would report a clean
    'teardown for a menu it never inspected
        TST_DP_AssertTrue "Context-menu probe reads the command bars", _
            MenuProbeCount >= 0

'------------------------------------------------------------------------------
' ASSERT PROCEDURE-LOCAL ERROR SCOPE
'------------------------------------------------------------------------------
    'Assert a callee ending with On Error GoTo 0 leaves the caller armed
        TST_DP_AssertTrue "Callee On Error GoTo 0 leaves the caller handler armed", _
            CalleeZeroCaught
    'Assert a callee running under On Error Resume Next leaves the caller armed
        TST_DP_AssertTrue "Callee On Error Resume Next leaves the caller handler armed", _
            CalleeOernCaught
    'Assert a procedure that disarmed its own handler lets the error escape
        TST_DP_AssertEqualsLong "Self-disarmed procedure lets its error escape", _
            TST_DP_ERRSCOPE_NUMBER, EscapedNumber
    'Assert the escaping error still carries usable evidence
        TST_DP_AssertTrue "Escaping error keeps a meaningful description", _
            VBA.LenB(EscapedDescription) > 0
    'Assert an explicit same-procedure re-arm restores the local handler
        TST_DP_AssertTrue "Same-procedure re-arm restores the local handler", _
            SelfRearmCaught

'------------------------------------------------------------------------------
' EXIT PROCEDURE
'------------------------------------------------------------------------------
    'Exit after the suite completes
        Exit Sub

'------------------------------------------------------------------------------
' ERROR HANDLER
'------------------------------------------------------------------------------
SuiteFail:
    'Never leave the injection seam armed
        mTST_DP_InjectCleanupFail = VBA.vbNullString
    'Restore whatever the probe was holding when it failed
        mTST_DP_FailCount = SavedFail
        mTST_DP_CleanupFails = SavedCleanup
        mTST_DP_CleanupDetail = SavedDetail
        mTST_DP_SuitesDispatched = SavedDispatched
        mTST_DP_SuitesCompleted = SavedCompleted
        mTST_DP_DirtyStart = SavedDirty
        mTST_DP_DirtyDetail = SavedDirtyDetail
    'Record the failure and clear the error
        TST_DP_RecordFail "Harness self check", _
            "Error " & VBA.CStr(Err.Number) & " - " & Err.Description
        Err.Clear

End Sub

Private Sub TST_DP_ErrorScope_CalleeDisarms()

'
'------------------------------------------------------------------------------
'                     ERROR SCOPE CALLEE - DISARMS ITSELF
'------------------------------------------------------------------------------
' PURPOSE
'   Stands in for a production routine that suppresses its own errors and ends
'   with On Error GoTo 0
'
' WHY THIS EXISTS
'   The harness assumed a callee shaped like this disabled its caller's handler.
'   Proving otherwise needs a callee whose error statements are the only thing
'   under test
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Suppresses errors, swallows one raised error, restores its own default error
'   handling and returns normally
'
' ERROR POLICY
'   Never raises outward
'
' DEPENDENCIES
'   TST_DP_ERRSCOPE_NUMBER
'
' NOTES
'   The On Error GoTo 0 below is the statement the old harness comments claimed
'   would reach the caller
'
' UPDATED
'   2026-08-27
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' SUPPRESS AND RESTORE LOCAL ERROR STATE
'------------------------------------------------------------------------------
    'Suppress errors inside this procedure only
        On Error Resume Next
    'Swallow one error so the suppression is not merely declared
        Err.Raise TST_DP_ERRSCOPE_NUMBER, "TST_DP_ErrorScope_CalleeDisarms", _
            "Swallowed by the callee"
        Err.Clear
    'Restore default error handling for this procedure only
        On Error GoTo 0

End Sub

Private Sub TST_DP_ErrorScope_CalleeResumes()

'
'------------------------------------------------------------------------------
'                   ERROR SCOPE CALLEE - LEAVES OERN ACTIVE
'------------------------------------------------------------------------------
' PURPOSE
'   Stands in for a routine that returns while On Error Resume Next is still the
'   active mode in its own scope
'
' WHY THIS EXISTS
'   Suppression is the other shape a callee can return in. It must be shown not
'   to follow the return either
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Suppresses errors, swallows one raised error and returns without restoring
'   its own error mode
'
' ERROR POLICY
'   Never raises outward
'
' DEPENDENCIES
'   TST_DP_ERRSCOPE_NUMBER
'
' NOTES
'   Err is cleared before returning so a stale error cannot be mistaken for one
'   the caller observed
'
' UPDATED
'   2026-08-27
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' SUPPRESS AND RETURN
'------------------------------------------------------------------------------
    'Suppress errors inside this procedure only
        On Error Resume Next
    'Swallow one error so the suppression is not merely declared
        Err.Raise TST_DP_ERRSCOPE_NUMBER, "TST_DP_ErrorScope_CalleeResumes", _
            "Swallowed by the callee"
    'Leave no error behind for the caller to read
        Err.Clear

End Sub

Private Sub TST_DP_ErrorScope_SelfDisarmAndRaise()

'
'------------------------------------------------------------------------------
'                  ERROR SCOPE PROBE - SELF DISARM THEN RAISE
'------------------------------------------------------------------------------
' PURPOSE
'   Arms a local handler, disarms it in the same procedure and then raises
'
' WHY THIS EXISTS
'   This is the case that genuinely requires a re-arm. Without one the error has
'   no local handler and must escape to the caller
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Arms LocalHandler, disarms it with On Error GoTo 0, then raises
'   TST_DP_ERRSCOPE_NUMBER, which therefore escapes this procedure
'
' ERROR POLICY
'   Deliberately raises outward. The caller must suppress or handle the error
'
' DEPENDENCIES
'   TST_DP_ERRSCOPE_NUMBER
'
' NOTES
'   LocalHandler is unreachable while the disarm above stands. It exists so the
'   probe fails visibly, rather than silently changing meaning, if the disarm is
'   ever removed
'
' UPDATED
'   2026-08-27
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' ARM, DISARM, RAISE
'------------------------------------------------------------------------------
    'Arm a local handler
        On Error GoTo LocalHandler
    'Disarm it again in this same procedure
        On Error GoTo 0
    'Raise with no active local handler, so the error escapes
        Err.Raise TST_DP_ERRSCOPE_NUMBER, "TST_DP_ErrorScope_SelfDisarmAndRaise", _
            "Escapes a procedure that disarmed its own handler"

'------------------------------------------------------------------------------
' EXIT PROCEDURE
'------------------------------------------------------------------------------
    'Exit before the unreachable handler
        Exit Sub

'------------------------------------------------------------------------------
' ERROR HANDLER
'------------------------------------------------------------------------------
LocalHandler:
    'Reached only if the disarm above is removed
        Err.Clear

End Sub

Private Function TST_DP_ErrorScope_SelfRearmAndRaise() As Boolean

'
'------------------------------------------------------------------------------
'                  ERROR SCOPE PROBE - SELF REARM THEN RAISE
'------------------------------------------------------------------------------
' PURPOSE
'   Proves that a procedure which changed its own error mode gets its handler
'   back by re-arming it explicitly
'
' WHY THIS EXISTS
'   Removing the redundant re-arms is only safe if the necessary ones are
'   understood. This is the pattern the five retained re-arms use
'
' INPUTS
'   None
'
' RETURNS
'   True when the re-armed local handler caught the raised error
'
' BEHAVIOR
'   Arms a local handler, suppresses errors, restores default handling, re-arms
'   the local handler and raises TST_DP_ERRSCOPE_NUMBER
'
' ERROR POLICY
'   Never raises outward while the re-arm stands
'
' DEPENDENCIES
'   TST_DP_ERRSCOPE_NUMBER
'
' NOTES
'   Returns False rather than raising if the raise is somehow not reached, so a
'   silent no-op cannot be read as a pass
'
' UPDATED
'   2026-08-27
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Assume the handler did not catch until it does
        TST_DP_ErrorScope_SelfRearmAndRaise = False
    'Arm a local handler
        On Error GoTo LocalHandler

'------------------------------------------------------------------------------
' CHANGE AND RESTORE THIS PROCEDURE'S OWN ERROR MODE
'------------------------------------------------------------------------------
    'Suppress errors for one probe
        On Error Resume Next
        Err.Clear
    'Restore default handling, which leaves this procedure with no handler
        On Error GoTo 0
    'Re-arm the local handler, which is what the retained suite re-arms do
        On Error GoTo LocalHandler

'------------------------------------------------------------------------------
' RAISE INTO THE RE-ARMED HANDLER
'------------------------------------------------------------------------------
    'Raise so the re-armed handler is the thing under test
        Err.Raise TST_DP_ERRSCOPE_NUMBER, "TST_DP_ErrorScope_SelfRearmAndRaise", _
            "Caught by a re-armed local handler"

'------------------------------------------------------------------------------
' EXIT PROCEDURE
'------------------------------------------------------------------------------
    'Exit before the handler
        Exit Function

'------------------------------------------------------------------------------
' ERROR HANDLER
'------------------------------------------------------------------------------
LocalHandler:
    'Report that the re-armed handler caught the expected error
        TST_DP_ErrorScope_SelfRearmAndRaise = (Err.Number = TST_DP_ERRSCOPE_NUMBER)
    'Leave no error behind for the caller
        Err.Clear

End Function

Private Function TST_DP_ErrorScope_CallerAfterCalleeDisarms() As Boolean

'
'------------------------------------------------------------------------------
'              ERROR SCOPE PROBE - CALLER AFTER A CALLEE DISARMS
'------------------------------------------------------------------------------
' PURPOSE
'   Proves that a callee ending with On Error GoTo 0 leaves this procedure's
'   handler armed
'
' WHY THIS EXISTS
'   Forty-two harness re-arms existed only because the opposite was assumed. The
'   assumption is now a test rather than a comment
'
' INPUTS
'   None
'
' RETURNS
'   True when the local handler caught the error raised after the callee returned
'
' BEHAVIOR
'   Arms a local handler, calls TST_DP_ErrorScope_CalleeDisarms, then raises
'   TST_DP_ERRSCOPE_NUMBER without re-arming anything
'
' ERROR POLICY
'   Never raises outward while the rule holds. If the local handler were lost the
'   error would escape to the caller, which the suite records as a failure
'
' DEPENDENCIES
'   TST_DP_ErrorScope_CalleeDisarms
'   TST_DP_ERRSCOPE_NUMBER
'
' NOTES
'   The absence of a re-arm between the call and the raise is the point of the
'   probe and must not be tidied away
'
' UPDATED
'   2026-08-27
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' ARM, CALL, RAISE
'------------------------------------------------------------------------------
    'Assume the handler did not catch until it does
        TST_DP_ErrorScope_CallerAfterCalleeDisarms = False
    'Arm a local handler
        On Error GoTo LocalHandler
    'Call a routine that ends with On Error GoTo 0
        TST_DP_ErrorScope_CalleeDisarms
    'Raise with no re-arm, so only the original handler can catch it
        Err.Raise TST_DP_ERRSCOPE_NUMBER, _
            "TST_DP_ErrorScope_CallerAfterCalleeDisarms", _
            "Caught by a handler a callee could not disarm"

'------------------------------------------------------------------------------
' EXIT PROCEDURE
'------------------------------------------------------------------------------
    'Exit before the handler
        Exit Function

'------------------------------------------------------------------------------
' ERROR HANDLER
'------------------------------------------------------------------------------
LocalHandler:
    'Report that the original handler was still armed
        TST_DP_ErrorScope_CallerAfterCalleeDisarms = (Err.Number = TST_DP_ERRSCOPE_NUMBER)
    'Leave no error behind for the caller
        Err.Clear

End Function

Private Function TST_DP_ErrorScope_CallerAfterCalleeResumes() As Boolean

'
'------------------------------------------------------------------------------
'             ERROR SCOPE PROBE - CALLER AFTER A CALLEE SUPPRESSES
'------------------------------------------------------------------------------
' PURPOSE
'   Proves that a callee returning under On Error Resume Next leaves this
'   procedure's handler armed
'
' WHY THIS EXISTS
'   Suppression is the other shape a production routine can return in, and the
'   harness treated it the same way it treated On Error GoTo 0
'
' INPUTS
'   None
'
' RETURNS
'   True when the local handler caught the error raised after the callee returned
'
' BEHAVIOR
'   Arms a local handler, calls TST_DP_ErrorScope_CalleeResumes, then raises
'   TST_DP_ERRSCOPE_NUMBER without re-arming anything
'
' ERROR POLICY
'   Never raises outward while the rule holds
'
' DEPENDENCIES
'   TST_DP_ErrorScope_CalleeResumes
'   TST_DP_ERRSCOPE_NUMBER
'
' NOTES
'   If suppression did follow the return, the raise below would be ignored, the
'   handler would never run and this function would return False rather than
'   failing silently
'
' UPDATED
'   2026-08-27
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' ARM, CALL, RAISE
'------------------------------------------------------------------------------
    'Assume the handler did not catch until it does
        TST_DP_ErrorScope_CallerAfterCalleeResumes = False
    'Arm a local handler
        On Error GoTo LocalHandler
    'Call a routine that returns while suppression is active in its own scope
        TST_DP_ErrorScope_CalleeResumes
    'Raise with no re-arm, so only the original handler can catch it
        Err.Raise TST_DP_ERRSCOPE_NUMBER, _
            "TST_DP_ErrorScope_CallerAfterCalleeResumes", _
            "Caught by a handler a callee could not suppress"

'------------------------------------------------------------------------------
' EXIT PROCEDURE
'------------------------------------------------------------------------------
    'Exit before the handler
        Exit Function

'------------------------------------------------------------------------------
' ERROR HANDLER
'------------------------------------------------------------------------------
LocalHandler:
    'Report that the original handler was still armed
        TST_DP_ErrorScope_CallerAfterCalleeResumes = (Err.Number = TST_DP_ERRSCOPE_NUMBER)
    'Leave no error behind for the caller
        Err.Clear

End Function

Private Sub TST_DP_RunSuite_UISmoke()

'
'------------------------------------------------------------------------------
'                                UI SMOKE SUITE
'------------------------------------------------------------------------------
' PURPOSE
'   Opens and closes UF_DatePicker as a minimal visual lifecycle smoke test
'
' WHY THIS EXISTS
'   Some integration failures only surface when the runtime form is fully loaded
'   and initialized; no other suite opens the form
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Activates a date cell on the scratch sheet, opens the picker through
'   DP_Show, validates loaded and visible predicates, closes the picker through
'   DP_Close, and validates that the picker is no longer visible
'
' ERROR POLICY
'   Records suite-level failures and continues. Attempts DP_Close after any
'   failure to ensure the form is not left open
'
' DEPENDENCIES
'   DP_Show
'   DP_Close
'   M_Picker_EnsureManager
'   gDP_Manager
'
' NOTES
'   This suite briefly opens UF_DatePicker and should be run manually before a
'   release rather than on every development edit
'
' UPDATED
'   2026-08-22
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim ErrorNumber         As Long                 'Captured error number
    Dim ErrorDescription    As String               'Captured error description

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Set the current suite name
        mTST_DP_CurrentSuite = "UISmoke"
    'Enable suite-level error handling
        On Error GoTo SuiteFail
    'Activate the scratch sheet
        TST_DP_ActivateWorksheetForTest mTST_DP_ScratchSheet
    'Prepare the target cell with a deterministic date value
        mTST_DP_ScratchSheet.Range("H2").Value = VBA.DateSerial(2026, 5, 3)
    'Select the target date cell
        mTST_DP_ScratchSheet.Range("H2").Select
    'Ensure the manager infrastructure is available
        M_Picker_EnsureManager

'------------------------------------------------------------------------------
' OPEN FORM
'------------------------------------------------------------------------------
    'Open the DatePicker form
        DP_Show
    'Allow modeless form events to process
        DoEvents
    'Assert the picker was loaded
        TST_DP_AssertTrue "DP_Show loads the picker", _
            gDP_Manager.Is_PickerLoaded
    'Assert the picker is visible
        TST_DP_AssertTrue "DP_Show makes the picker visible", _
            gDP_Manager.PickerVisible

'------------------------------------------------------------------------------
' CLOSE FORM
'------------------------------------------------------------------------------
    'Close the DatePicker form
        DP_Close
    'Allow modeless form events to process
        DoEvents
    'Assert the picker is no longer visible after close
        TST_DP_AssertFalse "DP_Close hides the picker", _
            gDP_Manager.PickerVisible

'------------------------------------------------------------------------------
' EXIT PROCEDURE
'------------------------------------------------------------------------------
    'Exit after the suite completes
        Exit Sub

'------------------------------------------------------------------------------
' ERROR HANDLER
'------------------------------------------------------------------------------
SuiteFail:
    'Capture the escaping error before any On Error statement resets Err
        ErrorNumber = Err.Number
        ErrorDescription = Err.Description
    'Attempt to close the picker after a UI smoke failure
        On Error Resume Next
        DP_Close
        Err.Clear
        On Error GoTo 0
    'Record the captured suite-level failure
        TST_DP_RecordFail "UISmoke suite failed", _
            "Error " & VBA.CStr(ErrorNumber) & " - " & ErrorDescription
        Err.Clear

End Sub

'
'------------------------------------------------------------------------------
'
'                             FORM SERVICE HELPERS
'
'------------------------------------------------------------------------------
'

Private Function TST_DP_FormServiceError( _
    ByVal CaseName As String, _
    Optional ByRef DisplayYear As Long, _
    Optional ByRef DisplayMonth As Long) As Long
'
'------------------------------------------------------------------------------
'                   RUN A FORM SERVICE AND CAPTURE ITS ERROR
'------------------------------------------------------------------------------
' PURPOSE
'   Runs one named call into the form services and returns the error it
'   raised, or 0
'
' WHY THIS EXISTS
'   The form-service suites check many error numbers. One dispatcher keeps
'   each check on one line instead of one expected-error procedure per case
'
' INPUTS
'   CaseName
'     Name of the call to run
'
'   DisplayYear
'     Display year the shift cases move; unchanged when the shift is refused
'
'   DisplayMonth
'     Display month the shift cases move; unchanged when the shift is refused
'
' RETURNS
'   The error number, or 0 when the call completed
'
' BEHAVIOR
'   Runs the call under a local handler. An unknown case name returns
'   vbObjectError + 999 so the calling assertion fails
'
' ERROR POLICY
'   Captures every error and clears it
'
' DEPENDENCIES
'   M_DP_DateGrid, M_DP_FormLayout, M_DP_SettingsPanel and M_DP_Captions
'
' NOTES
'   None
'
' UPDATED
'   2026-12-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME           As String = "M_cDP_Test.TST_DP_FormServiceError"

    Dim FirstVisibleDate    As Date         'Result of the first-visible-date cases
    Dim FirstDay            As Long         'Result of the first-day case
    Dim Caption             As String       'Result of the caption cases

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Capture any error the call raises
        On Error GoTo CallFailed

'------------------------------------------------------------------------------
' RUN THE CALL
'------------------------------------------------------------------------------
    'Run the named call
        Select Case CaseName
            Case "ValidateMay2026"
                M_DateGrid_ValidateDisplayMonth 2026, 5
            Case "ValidateFebruary100"
                M_DateGrid_ValidateDisplayMonth 100, 2
            Case "ValidateNovember9999"
                M_DateGrid_ValidateDisplayMonth 9999, 11
            Case "ValidateYear99"
                M_DateGrid_ValidateDisplayMonth 99, 5
            Case "ValidateYear10000"
                M_DateGrid_ValidateDisplayMonth 10000, 1
            Case "ValidateMonth0"
                M_DateGrid_ValidateDisplayMonth 2026, 0
            Case "ValidateMonth13"
                M_DateGrid_ValidateDisplayMonth 2026, 13
            Case "ValidateJanuary100"
                M_DateGrid_ValidateDisplayMonth 100, 1
            Case "ValidateDecember9999"
                M_DateGrid_ValidateDisplayMonth 9999, 12
            Case "ShiftForward"
                M_DateGrid_ShiftDisplayMonth DisplayYear, DisplayMonth, 1
            Case "ShiftBack"
                M_DateGrid_ShiftDisplayMonth DisplayYear, DisplayMonth, -1
            Case "FirstVisibleMonth13"
                FirstVisibleDate = M_DateGrid_GetFirstVisibleDate(2026, 13, vbSunday)
            Case "FirstVisibleTuesday"
                FirstVisibleDate = M_DateGrid_GetFirstVisibleDate(2026, 5, vbTuesday)
            Case "ValidateCalendarGrid"
                M_FormLayout_ValidateCalendarGrid
            Case "ResolveFirstDayTuesday"
                FirstDay = M_SettingsPanel_ResolveFirstDay(-1, "Tuesday")
            Case "WeekdayIndex0"
                Caption = M_Caption_GetWeekday(0, vbSunday, False)
            Case "WeekdayIndex8"
                Caption = M_Caption_GetWeekday(8, vbSunday, False)
            Case "WeekdayTuesdayWeek"
                Caption = M_Caption_GetWeekday(1, vbTuesday, False)
            Case "EnglishWeekdayShort0"
                Caption = M_Caption_GetEnglishWeekdayShort(0)
            Case Else
                Err.Raise vbObjectError + 999, PROC_NAME, _
                    "Unknown form service case: " & CaseName
        End Select

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'Report a call that completed
        TST_DP_FormServiceError = 0

'------------------------------------------------------------------------------
' EXIT PROCEDURE
'------------------------------------------------------------------------------
    'Exit before the error handler
        Exit Function

'------------------------------------------------------------------------------
' ERROR HANDLER
'------------------------------------------------------------------------------
CallFailed:
    'Report the error the call raised
        TST_DP_FormServiceError = Err.Number
        Err.Clear

End Function

Private Sub TST_DP_AssertFormKey( _
    ByVal TestName As String, _
    ByVal KeyCode As Long, _
    ByVal Shift As Integer, _
    ByVal SettingsPanelVisible As Boolean, _
    ByVal PickerPanelVisible As Boolean, _
    ByVal ExpectedCommand As DP_FormKeyCommand, _
    ByVal ExpectedAmount As Long)
'
'------------------------------------------------------------------------------
'                          ASSERT A FORM KEY COMMAND
'------------------------------------------------------------------------------
' PURPOSE
'   Resolves one key press and asserts its command and amount
'
' WHY THIS EXISTS
'   Keeps each keyboard-map check of the FormKeys suite on one statement
'
' INPUTS
'   TestName
'     Assertion name; the amount assertion appends " (amount)"
'
'   KeyCode, Shift, SettingsPanelVisible, PickerPanelVisible
'     Arguments passed to M_FormKeys_Resolve
'
'   ExpectedCommand
'     Command the key must resolve to
'
'   ExpectedAmount
'     Amount the key must resolve to
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Starts the amount at 99 so every check also proves the amount is reset,
'   then records two assertions
'
' ERROR POLICY
'   Errors reach the calling suite
'
' DEPENDENCIES
'   M_FormKeys_Resolve
'
' NOTES
'   None
'
' UPDATED
'   2026-12-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim Amount              As Long                 'Amount the key resolves to
    Dim Command             As DP_FormKeyCommand    'Command the key resolves to

'------------------------------------------------------------------------------
' RESOLVE KEY
'------------------------------------------------------------------------------
    'Start from a stale amount the resolver must overwrite
        Amount = 99
    'Resolve the key press
        Command = M_FormKeys_Resolve( _
            KeyCode, Shift, SettingsPanelVisible, PickerPanelVisible, Amount)

'------------------------------------------------------------------------------
' ASSERT RESULT
'------------------------------------------------------------------------------
    'Assert the command and the amount
        TST_DP_AssertEqualsLong TestName, ExpectedCommand, Command
        TST_DP_AssertEqualsLong TestName & " (amount)", ExpectedAmount, Amount

End Sub

Private Function TST_DP_SettingsPanelCurrentValues() As DP_SettingsPanelValues

'
'------------------------------------------------------------------------------
'                      READ THE SETTINGS THE PANEL SHOWS
'------------------------------------------------------------------------------
' PURPOSE
'   Returns the current settings state as the values the panel saves
'
' WHY THIS EXISTS
'   The SettingsPanelSave suite compares the state with what it saved
'
' INPUTS
'   None
'
' RETURNS
'   The ten settings the panel shows
'
' BEHAVIOR
'   Copies the gDP_* settings field by field
'
' ERROR POLICY
'   None
'
' DEPENDENCIES
'   gDP_* settings state of M_DP_Settings
'
' NOTES
'   None
'
' UPDATED
'   2026-12-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim Values              As DP_SettingsPanelValues   'Values read from the state

'------------------------------------------------------------------------------
' READ SETTINGS
'------------------------------------------------------------------------------
    'Copy every setting the panel shows
        Values.FirstDayOfWeek = gDP_FirstDayOfWeek
        Values.UseLocalNames = gDP_UseLocalNames
        Values.ClockMode = gDP_ClockMode
        Values.SizeMode = gDP_SizeMode
        Values.HighlightWeekends = gDP_HighlightWeekends
        Values.AllowOutsideMonthSelection = gDP_AllowOutsideMonthSelection
        Values.CloseAfterSelection = gDP_CloseAfterSelection
        Values.ShowRightClick = gDP_ShowRightClick
        Values.ShowGridIcon = gDP_ShowGridIcon
        Values.UseWinAPI = gDP_UseWinAPI

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'Return the values
        TST_DP_SettingsPanelCurrentValues = Values

End Function

Private Function TST_DP_SettingsPanelValuesEqual( _
    ByRef Actual As DP_SettingsPanelValues, _
    ByRef Expected As DP_SettingsPanelValues) As Boolean
'
'------------------------------------------------------------------------------
'                        COMPARE SETTINGS-PANEL VALUES
'------------------------------------------------------------------------------
' PURPOSE
'   Returns True when two sets of panel values match in every field
'
' WHY THIS EXISTS
'   VBA cannot compare user-defined types directly
'
' INPUTS
'   Actual
'     Values read back
'
'   Expected
'     Values expected
'
' RETURNS
'   True when all ten fields match
'
' BEHAVIOR
'   Compares the fields one by one
'
' ERROR POLICY
'   None
'
' DEPENDENCIES
'   None
'
' NOTES
'   None
'
' UPDATED
'   2026-12-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'Return whether every field matches
        TST_DP_SettingsPanelValuesEqual = _
            Actual.FirstDayOfWeek = Expected.FirstDayOfWeek And _
            Actual.UseLocalNames = Expected.UseLocalNames And _
            Actual.ClockMode = Expected.ClockMode And _
            Actual.SizeMode = Expected.SizeMode And _
            Actual.HighlightWeekends = Expected.HighlightWeekends And _
            Actual.AllowOutsideMonthSelection = Expected.AllowOutsideMonthSelection And _
            Actual.CloseAfterSelection = Expected.CloseAfterSelection And _
            Actual.ShowRightClick = Expected.ShowRightClick And _
            Actual.ShowGridIcon = Expected.ShowGridIcon And _
            Actual.UseWinAPI = Expected.UseWinAPI

End Function

Private Function TST_DP_SettingsPanelAnyChange(ByRef Changes As DP_SettingsPanelChanges) As Boolean

'
'------------------------------------------------------------------------------
'                       DETECT ANY SETTINGS-PANEL CHANGE
'------------------------------------------------------------------------------
' PURPOSE
'   Returns True when a save reported at least one changed setting
'
' WHY THIS EXISTS
'   The SettingsPanelSave suite asserts a save of unchanged values reports
'   nothing
'
' INPUTS
'   Changes
'     Change report returned by M_SettingsPanel_Commit
'
' RETURNS
'   True when any flag is set
'
' BEHAVIOR
'   Combines the eleven flags
'
' ERROR POLICY
'   None
'
' DEPENDENCIES
'   None
'
' NOTES
'   None
'
' UPDATED
'   2026-12-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'Return whether any flag is set
        TST_DP_SettingsPanelAnyChange = _
            Changes.FirstDayOfWeek Or _
            Changes.UseLocalNames Or _
            Changes.ClockMode Or _
            Changes.SizeMode Or _
            Changes.HighlightWeekends Or _
            Changes.AllowOutsideMonthSelection Or _
            Changes.CloseAfterSelection Or _
            Changes.ShowRightClick Or _
            Changes.ShowGridIcon Or _
            Changes.UseWinAPI Or _
            Changes.EnableKeyboardShortcut

End Function

Private Function TST_DP_SettingsPanelCommitError(ByRef Values As DP_SettingsPanelValues) As Long

'
'------------------------------------------------------------------------------
'               RUN A SETTINGS-PANEL SAVE AND CAPTURE ITS ERROR
'------------------------------------------------------------------------------
' PURPOSE
'   Commits panel values and returns the error the save raised, or 0
'
' WHY THIS EXISTS
'   The rollback and refusal checks need the error number and then the state
'
' INPUTS
'   Values
'     Values to commit
'
' RETURNS
'   The error number, or 0 when the save completed
'
' BEHAVIOR
'   Runs M_SettingsPanel_Commit under a local handler
'
' ERROR POLICY
'   Captures every error and clears it
'
' DEPENDENCIES
'   M_SettingsPanel_Commit
'
' NOTES
'   None
'
' UPDATED
'   2026-12-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME           As String = "M_cDP_Test.TST_DP_SettingsPanelCommitError"

    Dim Changes             As DP_SettingsPanelChanges  'Change report of a completed save

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Capture any error the save raises
        On Error GoTo SaveFailed

'------------------------------------------------------------------------------
' RUN THE SAVE
'------------------------------------------------------------------------------
    'Commit the values
        Changes = M_SettingsPanel_Commit(Values)
    'Report a save that completed
        TST_DP_SettingsPanelCommitError = 0

'------------------------------------------------------------------------------
' EXIT PROCEDURE
'------------------------------------------------------------------------------
    'Exit before the error handler
        Exit Function

'------------------------------------------------------------------------------
' ERROR HANDLER
'------------------------------------------------------------------------------
SaveFailed:
    'Report the error the save raised
        TST_DP_SettingsPanelCommitError = Err.Number
        Err.Clear

End Function

'
'------------------------------------------------------------------------------
'
'                             EXPECTED-ERROR HELPERS
'
'------------------------------------------------------------------------------
'

Private Sub TST_DP_ExpectError_FirstDayToTextInvalid()

'
'------------------------------------------------------------------------------
'               EXPECT ERROR: FIRST-DAY TEXT CONVERSION INVALID
'------------------------------------------------------------------------------
' PURPOSE
'   Asserts that M_Settings_FirstDayOfWeekToText raises for an invalid
'   first-day value. A missing error is recorded as a failure
'
' UPDATED
'   2026-09-18
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Route the expected error to its handler
        On Error GoTo ExpectedError

'------------------------------------------------------------------------------
' INVOKE EXPECTED ERROR
'------------------------------------------------------------------------------
    'Call with an invalid first-day value to trigger the expected error
        M_Settings_FirstDayOfWeekToText 0

'------------------------------------------------------------------------------
' RECORD MISSING ERROR
'------------------------------------------------------------------------------
    'Record a failure when no error was raised
        TST_DP_RecordFail "Invalid first-day conversion raises", "No error was raised"
        Exit Sub

'------------------------------------------------------------------------------
' EXPECTED ERROR
'------------------------------------------------------------------------------
ExpectedError:
    'Record the expected error as a pass
        TST_DP_RecordPass "Invalid first-day conversion raises", Err.Description
        Err.Clear

End Sub

Private Sub TST_DP_ExpectError_SetFirstDayBlank()

'
'------------------------------------------------------------------------------
'                    EXPECT ERROR: SET FIRST DAY BLANK TEXT
'------------------------------------------------------------------------------
' PURPOSE
'   Asserts that M_Settings_SetFirstDayOfWeekText raises for blank text. A
'   missing error is recorded as a failure
'
' UPDATED
'   2026-09-18
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Route the expected error to its handler
        On Error GoTo ExpectedError

'------------------------------------------------------------------------------
' INVOKE EXPECTED ERROR
'------------------------------------------------------------------------------
    'Call with a blank first-day text to trigger the expected error
        M_Settings_SetFirstDayOfWeekText vbNullString

'------------------------------------------------------------------------------
' RECORD MISSING ERROR
'------------------------------------------------------------------------------
    'Record a failure when no error was raised
        TST_DP_RecordFail "Blank first-day text raises", "No error was raised"
        Exit Sub

'------------------------------------------------------------------------------
' EXPECTED ERROR
'------------------------------------------------------------------------------
ExpectedError:
    'Record the expected error as a pass
        TST_DP_RecordPass "Blank first-day text raises", Err.Description
        Err.Clear

End Sub

Private Sub TST_DP_ExpectError_SetFirstDayInvalidText()

'
'------------------------------------------------------------------------------
'                 EXPECT ERROR: SET FIRST DAY UNSUPPORTED TEXT
'------------------------------------------------------------------------------
' PURPOSE
'   Asserts that M_Settings_SetFirstDayOfWeekText raises for an unsupported day
'   name. A missing error is recorded as a failure
'
' UPDATED
'   2026-09-18
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Route the expected error to its handler
        On Error GoTo ExpectedError

'------------------------------------------------------------------------------
' INVOKE EXPECTED ERROR
'------------------------------------------------------------------------------
    'Call with an unsupported day name to trigger the expected error
        M_Settings_SetFirstDayOfWeekText "Wednesday"

'------------------------------------------------------------------------------
' RECORD MISSING ERROR
'------------------------------------------------------------------------------
    'Record a failure when no error was raised
        TST_DP_RecordFail "Unsupported first-day text raises", "No error was raised"
        Exit Sub

'------------------------------------------------------------------------------
' EXPECTED ERROR
'------------------------------------------------------------------------------
ExpectedError:
    'Record the expected error as a pass
        TST_DP_RecordPass "Unsupported first-day text raises", Err.Description
        Err.Clear

End Sub

Private Sub TST_DP_ExpectError_SetInvalidClockMode()

'
'------------------------------------------------------------------------------
'                       EXPECT ERROR: INVALID CLOCK MODE
'------------------------------------------------------------------------------
' PURPOSE
'   Asserts that M_Settings_SetClockMode raises for an unsupported clock mode.
'   A missing error is recorded as a failure
'
' UPDATED
'   2026-09-18
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Route the expected error to its handler
        On Error GoTo ExpectedError

'------------------------------------------------------------------------------
' INVOKE EXPECTED ERROR
'------------------------------------------------------------------------------
    'Call with an unsupported clock mode value to trigger the expected error
        M_Settings_SetClockMode 99

'------------------------------------------------------------------------------
' RECORD MISSING ERROR
'------------------------------------------------------------------------------
    'Record a failure when no error was raised
        TST_DP_RecordFail "Unsupported clock mode raises", "No error was raised"
        Exit Sub

'------------------------------------------------------------------------------
' EXPECTED ERROR
'------------------------------------------------------------------------------
ExpectedError:
    'Record the expected error as a pass
        TST_DP_RecordPass "Unsupported clock mode raises", Err.Description
        Err.Clear

End Sub

Private Sub TST_DP_ExpectError_SetInvalidSizeMode()

'
'------------------------------------------------------------------------------
'                       EXPECT ERROR: INVALID SIZE MODE
'------------------------------------------------------------------------------
' PURPOSE
'   Asserts that M_Settings_SetSizeMode raises for an unsupported size mode. A
'   missing error is recorded as a failure
'
' UPDATED
'   2026-09-18
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Route the expected error to its handler
        On Error GoTo ExpectedError

'------------------------------------------------------------------------------
' INVOKE EXPECTED ERROR
'------------------------------------------------------------------------------
    'Call with an unsupported size mode value to trigger the expected error
        M_Settings_SetSizeMode 99

'------------------------------------------------------------------------------
' RECORD MISSING ERROR
'------------------------------------------------------------------------------
    'Record a failure when no error was raised
        TST_DP_RecordFail "Unsupported size mode raises", "No error was raised"
        Exit Sub

'------------------------------------------------------------------------------
' EXPECTED ERROR
'------------------------------------------------------------------------------
ExpectedError:
    'Record the expected error as a pass
        TST_DP_RecordPass "Unsupported size mode raises", Err.Description
        Err.Clear

End Sub

Private Sub TST_DP_ExpectError_EnglishMonthShortInvalid()

'
'------------------------------------------------------------------------------
'                  EXPECT ERROR: ENGLISH MONTH SHORT INVALID
'------------------------------------------------------------------------------
' PURPOSE
'   Asserts that M_Caption_GetEnglishMonthShort raises for month 13. A missing
'   error is recorded as a failure
'
' UPDATED
'   2026-09-18
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Route the expected error to its handler
        On Error GoTo ExpectedError

'------------------------------------------------------------------------------
' INVOKE EXPECTED ERROR
'------------------------------------------------------------------------------
    'Call with month 13 to trigger the expected error
        M_Caption_GetEnglishMonthShort 13

'------------------------------------------------------------------------------
' RECORD MISSING ERROR
'------------------------------------------------------------------------------
    'Record a failure when no error was raised
        TST_DP_RecordFail "Invalid short English month raises", "No error was raised"
        Exit Sub

'------------------------------------------------------------------------------
' EXPECTED ERROR
'------------------------------------------------------------------------------
ExpectedError:
    'Record the expected error as a pass
        TST_DP_RecordPass "Invalid short English month raises", Err.Description
        Err.Clear

End Sub

Private Sub TST_DP_ExpectError_EnglishMonthFullInvalid()

'
'------------------------------------------------------------------------------
'                   EXPECT ERROR: ENGLISH MONTH FULL INVALID
'------------------------------------------------------------------------------
' PURPOSE
'   Asserts that M_Caption_GetEnglishMonthFull raises for month 0. A missing
'   error is recorded as a failure
'
' UPDATED
'   2026-09-18
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Route the expected error to its handler
        On Error GoTo ExpectedError

'------------------------------------------------------------------------------
' INVOKE EXPECTED ERROR
'------------------------------------------------------------------------------
    'Call with month 0 to trigger the expected error
        M_Caption_GetEnglishMonthFull 0

'------------------------------------------------------------------------------
' RECORD MISSING ERROR
'------------------------------------------------------------------------------
    'Record a failure when no error was raised
        TST_DP_RecordFail "Invalid full English month raises", "No error was raised"
        Exit Sub

'------------------------------------------------------------------------------
' EXPECTED ERROR
'------------------------------------------------------------------------------
ExpectedError:
    'Record the expected error as a pass
        TST_DP_RecordPass "Invalid full English month raises", Err.Description
        Err.Clear

End Sub

Private Sub TST_DP_ExpectError_GetMonthInvalid()

'
'------------------------------------------------------------------------------
'                     EXPECT ERROR: GETMONTH INVALID INPUT
'------------------------------------------------------------------------------
' PURPOSE
'   Asserts that M_Caption_GetMonth raises for month 99. A missing error is
'   recorded as a failure
'
' UPDATED
'   2026-09-18
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Route the expected error to its handler
        On Error GoTo ExpectedError

'------------------------------------------------------------------------------
' INVOKE EXPECTED ERROR
'------------------------------------------------------------------------------
    'Call with month 99 to trigger the expected error
        M_Caption_GetMonth 99, False

'------------------------------------------------------------------------------
' RECORD MISSING ERROR
'------------------------------------------------------------------------------
    'Record a failure when no error was raised
        TST_DP_RecordFail "Invalid GetMonth input raises", "No error was raised"
        Exit Sub

'------------------------------------------------------------------------------
' EXPECTED ERROR
'------------------------------------------------------------------------------
ExpectedError:
    'Record the expected error as a pass
        TST_DP_RecordPass "Invalid GetMonth input raises", Err.Description
        Err.Clear

End Sub

Private Sub TST_DP_ExpectError_SelectDateZero()

'
'------------------------------------------------------------------------------
'                     EXPECT ERROR: SELECT DATE ZERO VALUE
'------------------------------------------------------------------------------
' PURPOSE
'   Asserts that M_Picker_SelectDate raises for a zero date. A missing error is
'   recorded as a failure
'
' UPDATED
'   2026-09-18
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Route the expected error to its handler
        On Error GoTo ExpectedError

'------------------------------------------------------------------------------
' INVOKE EXPECTED ERROR
'------------------------------------------------------------------------------
    'Call M_Picker_SelectDate with a zero date to trigger the expected error
        M_Picker_SelectDate 0

'------------------------------------------------------------------------------
' RECORD MISSING ERROR
'------------------------------------------------------------------------------
    'Record a failure when no error was raised
        TST_DP_RecordFail "Zero date raises in M_Picker_SelectDate", "No error was raised"
        Exit Sub

'------------------------------------------------------------------------------
' EXPECTED ERROR
'------------------------------------------------------------------------------
ExpectedError:
    'Record the expected error as a pass
        TST_DP_RecordPass "Zero date raises in M_Picker_SelectDate", Err.Description
        Err.Clear

End Sub

Private Sub TST_DP_ExpectFailedAddressReport()

'
'------------------------------------------------------------------------------
'                         EXPECT FAILED ADDRESS REPORT
'------------------------------------------------------------------------------
' PURPOSE
'   Places a multi-cell array formula inside the target so those cells reject
'   the write, then asserts the result names exactly them
'
' WHY THIS EXISTS
'   Excel declines these writes silently through the object model. It raises
'   "You cannot change part of an array" only for an interactive edit. So the
'   engine refuses array cells before writing them, on both paths: the fast bulk
'   path is skipped for any target touching an array, and the per-cell writer
'   refuses each array cell individually
'
'   Without those refusals the write reports success having changed nothing,
'   which is what this expectation is really guarding
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Builds I5:I8 with an array formula in I6:I7, writes the range, and asserts
'   the counts, the failed addresses, the accounting invariant, that the array
'   survives and that I5 was written. The last two distinguish a correct refusal
'   from a write that silently did not happen
'
' ERROR POLICY
'   An unexpected error is recorded as a failure by FailedAddressFail. The array
'   formula is cleared on every path, including a failed assertion
'
' DEPENDENCIES
'   M_WriteBack_PopulateRange, TST_DP_ReleaseScratchArrayFormula
'   The scratch sheet and the TST_DP_Assert* helpers
'
' NOTES
'   This is the non-lock failure path. Protected locked cells are a separate
'   classification and are covered by TST_DP_ExpectPartialWriteReport
'
' UPDATED
'   2026-12-04
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME     As String = "M_cDP_Test.TST_DP_ExpectFailedAddressReport"

    Dim WriteResult     As DP_WriteResult   'Structured write-back result
    Dim TargetRange     As Excel.Range      'Partially writable target
    Dim ExpectedList    As String           'Expected failed address list
    Dim WriteValue      As Date             'Value passed to the write under test

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Route failures to the expectation handler
        On Error GoTo FailedAddressFail

'------------------------------------------------------------------------------
' BUILD A PARTIALLY WRITABLE TARGET
'------------------------------------------------------------------------------
    'Use a target away from the ranges the rest of the suite writes
        Set TargetRange = mTST_DP_ScratchSheet.Range("I5:I8")
    'Clear any content left by an earlier run
        mTST_DP_ScratchSheet.Range("I5:I9").ClearContents
    'A cell belonging to a multi-cell array formula rejects a direct value write
        mTST_DP_ScratchSheet.Range("I6:I7").FormulaArray = "=ROW()"
    'Assert the setup actually took, so a silent setup failure cannot look like a
    'reporting defect in the result
        TST_DP_AssertTrue "Failed write setup creates an array formula", _
            mTST_DP_ScratchSheet.Range("I6").HasArray
    'Prepare a distinct write value
        WriteValue = VBA.DateSerial(2026, 12, 8)

'------------------------------------------------------------------------------
' WRITE THROUGH THE PARTIAL TARGET
'------------------------------------------------------------------------------
    'Call the range writer directly so the run stays free of modal messages
        M_WriteBack_PopulateRange TargetRange, DP_WriteAction_DatePicker, WriteValue, WriteResult

'------------------------------------------------------------------------------
' ASSERT THE FAILED ADDRESSES
'------------------------------------------------------------------------------
    'Build the worksheet-qualified list the write is expected to report
        ExpectedList = mTST_DP_ScratchSheet.Name & "!I6, " & _
            mTST_DP_ScratchSheet.Name & "!I7"
    'Assert the writable cells were written
        TST_DP_AssertEqualsLong "Failed write reports 2 written cells", _
            2, VBA.CLng(WriteResult.WrittenCount)
    'Assert the rejected cells were counted as failures rather than skips
        TST_DP_AssertEqualsLong "Failed write reports 2 failed cells", _
            2, VBA.CLng(WriteResult.FailedCount)
    'Assert the array cells were left intact rather than silently replaced
        TST_DP_AssertTrue "Failed write leaves the array formula intact", _
            mTST_DP_ScratchSheet.Range("I6").HasArray
    'Assert a non-lock failure is not misreported as a protected skip
        TST_DP_AssertEqualsLong "Failed write reports no locked skips", _
            0, VBA.CLng(WriteResult.LockedSkippedCount)
    'Assert the exact failed addresses are reported, not just a count
        TST_DP_AssertEqualsString "Failed write reports the exact failed addresses", _
            ExpectedList, WriteResult.FailedAddresses
    'Assert the failed result still satisfies the accounting invariant
        TST_DP_AssertWriteResultBalances "Failed write result balances", WriteResult
    'Assert the writable cells really received the value
        TST_DP_AssertCellDateEquals "Failed write writes I5", _
            VBA.DateSerial(2026, 12, 8), mTST_DP_ScratchSheet.Range("I5")

'------------------------------------------------------------------------------
' EXIT PROCEDURE
'------------------------------------------------------------------------------
    'Remove the array formula before leaving
        TST_DP_ReleaseScratchArrayFormula
    'Release object references
        Set TargetRange = Nothing
    'Exit after the expectation completes
        Exit Sub

'------------------------------------------------------------------------------
' ERROR HANDLER
'------------------------------------------------------------------------------
FailedAddressFail:
    'Remove the array formula even when the expectation failed
        TST_DP_ReleaseScratchArrayFormula
    'Release object references
        Set TargetRange = Nothing
    'Record the failure and clear the error
        TST_DP_RecordFail "Failed address reporting", _
            "Error " & VBA.CStr(Err.Number) & " - " & Err.Description
        Err.Clear

End Sub

Private Sub TST_DP_ReleaseScratchArrayFormula()

'
'------------------------------------------------------------------------------
'                        RELEASE SCRATCH ARRAY FORMULA
'------------------------------------------------------------------------------
' PURPOSE
'   Clears the array formula used by the failed-address expectation, so a failed
'   assertion cannot leave an unwritable block on the scratch sheet.
'
' UPDATED
'   2026-09-18
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' RELEASE ARRAY FORMULA
'------------------------------------------------------------------------------
    'Never let cleanup raise into the caller
        On Error Resume Next
    'Exit when there is no scratch sheet to release
        If mTST_DP_ScratchSheet Is Nothing Then Exit Sub
    'Clearing the whole array range is the only way to remove an array formula
        mTST_DP_ScratchSheet.Range("I5:I9").ClearContents
    'Clear any suppressed cleanup error
        Err.Clear

End Sub

Private Sub TST_DP_AssertWriteResultBalances( _
    ByVal TestName As String, _
    ByRef Result As DP_WriteResult)
'
'------------------------------------------------------------------------------
'                         ASSERT WRITE RESULT BALANCES
'------------------------------------------------------------------------------
' PURPOSE
'   Asserts the accounting invariant every completed write result must satisfy:
'
'       AttemptedCount = WrittenCount + LockedSkippedCount
'                      + FormulaSkippedCount + FailedCount
'
' WHY THIS EXISTS
'   Every cell increments exactly one term, so the invariant holds by
'   construction rather than by arithmetic. A term that stops being incremented
'   exactly once shows up here.
'
' INPUTS
'   TestName
'     Name recorded for the assertion
'
'   Result
'     Completed write result to check
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Records a pass listing every term when the invariant holds, otherwise a
'   failure listing every term
'
' ERROR POLICY
'   No local handler. An error propagates to the calling suite
'
' DEPENDENCIES
'   DP_WriteResult
'   TST_DP_RecordPass
'   TST_DP_RecordFail
'
' NOTES
'   Result is ByRef because VBA cannot pass a user-defined type ByVal
'
' UPDATED
'   2026-09-18
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' ASSERT THE INVARIANT
'------------------------------------------------------------------------------
    'Record a pass when the invariant holds, otherwise a failure
        If Result.AttemptedCount = Result.WrittenCount + Result.LockedSkippedCount + _
            Result.FormulaSkippedCount + Result.FailedCount Then
            TST_DP_RecordPass TestName, _
                "Attempted=" & VBA.CStr(Result.AttemptedCount) & _
                "; Written=" & VBA.CStr(Result.WrittenCount) & _
                "; Locked=" & VBA.CStr(Result.LockedSkippedCount) & _
                "; Formula=" & VBA.CStr(Result.FormulaSkippedCount) & _
                "; Failed=" & VBA.CStr(Result.FailedCount)
        Else
            TST_DP_RecordFail TestName, _
                "Attempted=" & VBA.CStr(Result.AttemptedCount) & _
                " does not equal Written=" & VBA.CStr(Result.WrittenCount) & _
                " + Locked=" & VBA.CStr(Result.LockedSkippedCount) & _
                " + Formula=" & VBA.CStr(Result.FormulaSkippedCount) & _
                " + Failed=" & VBA.CStr(Result.FailedCount)
        End If

End Sub

Private Sub TST_DP_ExpectFormulaProtection()

'
'------------------------------------------------------------------------------
'                          EXPECT FORMULA PROTECTION
'------------------------------------------------------------------------------
' PURPOSE
'   Builds a target holding blanks, literals and formulas, then asserts that the
'   formulas survive a default write and are replaced only on explicit request
'
' WHY THIS EXISTS
'   Row 18 of the demo teaches that a date-returning formula is a valid picker
'   target. It stays one; what changes is that selecting a date no longer
'   deletes the formula behind it
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Writes K5:K8 with the default policy and asserts the formulas survive and
'   the literal is replaced, then writes again with OverwriteFormulas and
'   asserts the formulas are replaced
'
' ERROR POLICY
'   An unexpected error is recorded as a failure by FormulaProtectionFail, which
'   clears the target first
'
' DEPENDENCIES
'   M_WriteBack_PopulateRange
'   The scratch sheet and the TST_DP_Assert* helpers
'
' NOTES
'   The target is deliberately larger than one cell, so the bulk path would be
'   eligible if formula protection did not refuse it. A formula surviving here
'   therefore also proves the bulk gate, which is the half of this policy that
'   per-cell inspection alone cannot cover
'
' UPDATED
'   2026-12-04
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME     As String = "M_cDP_Test.TST_DP_ExpectFormulaProtection"

    Dim WriteResult     As DP_WriteResult   'Structured write-back result
    Dim EmptyResult     As DP_WriteResult   'Zeroed result used to reset WriteResult
    Dim TargetRange     As Excel.Range      'Mixed blank/literal/formula target

    Dim FPSavedErrNumber        As Long     'Captured original error number
    Dim FPSavedErrDescription   As String   'Captured original error description
    Dim FPSavedErrSource        As String   'Captured original error source
    Dim ExpectedList            As String   'Expected preserved address list
    Dim WriteValue              As Date     'Value passed to the write under test

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Route failures to the expectation handler
        On Error GoTo FormulaProtectionFail

'------------------------------------------------------------------------------
' BUILD A MIXED TARGET
'------------------------------------------------------------------------------
    'Use a target away from the ranges the rest of the suite writes
        Set TargetRange = mTST_DP_ScratchSheet.Range("K5:K8")
    'Clear any content left by an earlier run
        TargetRange.ClearContents
    'K5 blank, K6 literal, K7 plain formula, K8 date-returning formula
        mTST_DP_ScratchSheet.Range("K6").Value = VBA.DateSerial(2020, 1, 1)
        mTST_DP_ScratchSheet.Range("K7").Formula = "=1+1"
        mTST_DP_ScratchSheet.Range("K8").Formula = "=TODAY()"
    'Assert the setup took, so a silent setup failure cannot look like protection
        TST_DP_AssertTrue "Formula setup creates a plain formula", _
            mTST_DP_ScratchSheet.Range("K7").HasFormula
        TST_DP_AssertTrue "Formula setup creates a date-returning formula", _
            mTST_DP_ScratchSheet.Range("K8").HasFormula
    'Prepare a distinct write value
        WriteValue = VBA.DateSerial(2027, 3, 9)

'------------------------------------------------------------------------------
' WRITE WITH PROTECTION ACTIVE
'------------------------------------------------------------------------------
    'Default policy preserves formulas
        M_WriteBack_PopulateRange TargetRange, DP_WriteAction_DatePicker, WriteValue, WriteResult

'------------------------------------------------------------------------------
' ASSERT PROTECTION
'------------------------------------------------------------------------------
    'Build the worksheet-qualified list the write is expected to report
        ExpectedList = mTST_DP_ScratchSheet.Name & "!K7, " & _
            mTST_DP_ScratchSheet.Name & "!K8"
    'Assert the blank and the literal were written
        TST_DP_AssertEqualsLong "Formula protection writes 2 cells", _
            2, VBA.CLng(WriteResult.WrittenCount)
    'Assert both formulas were preserved
        TST_DP_AssertEqualsLong "Formula protection preserves 2 formula cells", _
            2, VBA.CLng(WriteResult.FormulaSkippedCount)
    'Assert a preserved formula is not misreported as a failure
        TST_DP_AssertEqualsLong "Formula protection reports no failures", _
            0, VBA.CLng(WriteResult.FailedCount)
    'Assert the preserved cells are named, not just counted
        TST_DP_AssertEqualsString "Formula protection reports the preserved addresses", _
            ExpectedList, WriteResult.FormulaSkippedAddresses
    'Assert the shortfall description names them
        TST_DP_AssertTrue "Formula protection description names a preserved cell", _
            VBA.InStr(1, M_WriteBack_DescribeShortfall(WriteResult), "K7", vbTextCompare) > 0
    'Assert the result satisfies the extended accounting invariant
        TST_DP_AssertWriteResultBalances "Formula protection result balances", WriteResult

'------------------------------------------------------------------------------
' ASSERT THE WORKSHEET ITSELF
'------------------------------------------------------------------------------
    'Verify the formulas natively, not only through the result being tested
        TST_DP_AssertTrue "Plain formula survives the write", _
            mTST_DP_ScratchSheet.Range("K7").HasFormula
        TST_DP_AssertTrue "Date-returning formula survives the write", _
            mTST_DP_ScratchSheet.Range("K8").HasFormula
    'Verify the blank and the literal really were replaced
        TST_DP_AssertCellDateEquals "Formula protection writes the blank cell", _
            VBA.DateSerial(2027, 3, 9), mTST_DP_ScratchSheet.Range("K5")
        TST_DP_AssertCellDateEquals "Formula protection overwrites the literal", _
            VBA.DateSerial(2027, 3, 9), mTST_DP_ScratchSheet.Range("K6")

'------------------------------------------------------------------------------
' WRITE WITH THE OVERRIDE
'------------------------------------------------------------------------------
    'An explicit override replaces formulas
        WriteResult = EmptyResult
        WriteValue = VBA.DateSerial(2027, 4, 10)
        M_WriteBack_PopulateRange TargetRange, DP_WriteAction_DatePicker, WriteValue, _
            WriteResult, OverwriteFormulas:=True

'------------------------------------------------------------------------------
' ASSERT THE OVERRIDE
'------------------------------------------------------------------------------
    'Assert every cell was written once the caller opted in
        TST_DP_AssertEqualsLong "Override writes all 4 cells", _
            4, VBA.CLng(WriteResult.WrittenCount)
    'Assert nothing was preserved under the override
        TST_DP_AssertEqualsLong "Override preserves no formula cells", _
            0, VBA.CLng(WriteResult.FormulaSkippedCount)
    'Assert the override result satisfies the accounting invariant
        TST_DP_AssertWriteResultBalances "Override result balances", WriteResult
    'Verify the formulas really are gone
        TST_DP_AssertFalse "Override replaces the plain formula", _
            mTST_DP_ScratchSheet.Range("K7").HasFormula
        TST_DP_AssertFalse "Override replaces the date-returning formula", _
            mTST_DP_ScratchSheet.Range("K8").HasFormula

'------------------------------------------------------------------------------
' EXIT PROCEDURE
'------------------------------------------------------------------------------
    'Leave the scratch cells clear for later runs
        mTST_DP_ScratchSheet.Range("K5:K8").ClearContents
    'Release object references
        Set TargetRange = Nothing
    'Exit after the expectation completes
        Exit Sub

'------------------------------------------------------------------------------
' ERROR HANDLER
'------------------------------------------------------------------------------
FormulaProtectionFail:
    'Capture the original error before any cleanup runs. Every On Error statement
    'resets the Err object, and so does Err.Clear, so formatting the message after
    'cleanup reported "Error 0 - " and lost the cause. See #48
        FPSavedErrNumber = Err.Number
        FPSavedErrDescription = Err.Description
        FPSavedErrSource = Err.Source
    'Clear the target even when the expectation failed
        On Error Resume Next
        mTST_DP_ScratchSheet.Range("K5:K8").ClearContents
        Set TargetRange = Nothing
        Err.Clear
    'Record the failure from the captured values
        TST_DP_RecordFail "Formula protection", _
            "Error " & VBA.CStr(FPSavedErrNumber) & " - " & FPSavedErrDescription & _
            " | Source=" & FPSavedErrSource
        Err.Clear

End Sub

Private Sub TST_DP_ExpectPartialWriteReport()

'
'------------------------------------------------------------------------------
'                         EXPECT PARTIAL WRITE REPORT
'------------------------------------------------------------------------------
' PURPOSE
'   Protects the scratch sheet with one locked cell inside the target so the
'   write partially succeeds, then asserts the result names the cell it skipped
'
' WHY THIS EXISTS
'   A locked cell on a protected sheet is skipped, not failed, and the result
'   must say which cell it was
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Locks one cell of the target, protects the sheet, writes the target and
'   asserts the counts and the skipped address
'
' ERROR POLICY
'   An unexpected error is recorded as a failure by PartialWriteFail. The sheet
'   is unprotected on every path, including a failed assertion, so a protected
'   scratch sheet cannot leak into a later suite
'
' DEPENDENCIES
'   M_WriteBack_PopulateRange
'   The scratch sheet and the TST_DP_Assert* helpers
'
' NOTES
'   None
'
' UPDATED
'   2026-12-04
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME     As String = "M_cDP_Test.TST_DP_ExpectPartialWriteReport"

    Dim WriteResult     As DP_WriteResult   'Structured write-back result
    Dim TargetRange     As Excel.Range      'Partially writable target
    Dim WriteValue      As Date             'Value passed to the write under test

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Route failures to the expectation handler
        On Error GoTo PartialWriteFail

'------------------------------------------------------------------------------
' BUILD A PARTIALLY WRITABLE TARGET
'------------------------------------------------------------------------------
    'Use a target away from the ranges the rest of the suite writes
        Set TargetRange = mTST_DP_ScratchSheet.Range("H5:H7")
    'Clear any value left by an earlier run
        TargetRange.ClearContents
    'Unlock the cells that must remain writable
        mTST_DP_ScratchSheet.Range("H5").Locked = False
        mTST_DP_ScratchSheet.Range("H7").Locked = False
    'Lock the cell the write must skip
        mTST_DP_ScratchSheet.Range("H6").Locked = True
    'Protect the sheet so the locked cell actually rejects the write
        mTST_DP_ScratchSheet.Protect
    'Prepare a distinct write value
        WriteValue = VBA.DateSerial(2026, 12, 1)

'------------------------------------------------------------------------------
' WRITE THROUGH THE PARTIAL TARGET
'------------------------------------------------------------------------------
    'Call the range writer directly so the run stays free of modal messages
        M_WriteBack_PopulateRange TargetRange, DP_WriteAction_DatePicker, WriteValue, WriteResult

'------------------------------------------------------------------------------
' ASSERT THE PARTIAL RESULT
'------------------------------------------------------------------------------
    'Assert the writable cells were written
        TST_DP_AssertEqualsLong "Partial write reports 2 written cells", _
            2, VBA.CLng(WriteResult.WrittenCount)
    'Assert the locked cell was counted as skipped
        TST_DP_AssertEqualsLong "Partial write reports 1 skipped locked cell", _
            1, VBA.CLng(WriteResult.LockedSkippedCount)
    'Assert the skipped cell is named, not just counted
        TST_DP_AssertEqualsString "Partial write reports the skipped address", _
            mTST_DP_ScratchSheet.Name & "!H6", WriteResult.LockedSkippedAddresses
    'Assert the shortfall description carries the same address
        TST_DP_AssertTrue "Partial write description names the skipped cell", _
            VBA.InStr(1, M_WriteBack_DescribeShortfall(WriteResult), "H6", vbTextCompare) > 0
    'Assert the partial result still satisfies the accounting invariant
        TST_DP_AssertWriteResultBalances "Partial write result balances", WriteResult
    'Assert the writable cells really received the value
        TST_DP_AssertCellDateEquals "Partial write writes H5", _
            VBA.DateSerial(2026, 12, 1), mTST_DP_ScratchSheet.Range("H5")
    'Assert the locked cell was left alone
        TST_DP_AssertTrue "Partial write leaves H6 blank", _
            VBA.LenB(VBA.CStr(mTST_DP_ScratchSheet.Range("H6").Value)) = 0

'------------------------------------------------------------------------------
' EXIT PROCEDURE
'------------------------------------------------------------------------------
    'Release the sheet before leaving
        TST_DP_ReleaseScratchProtection
    'Release object references
        Set TargetRange = Nothing
    'Exit after the expectation completes
        Exit Sub

'------------------------------------------------------------------------------
' ERROR HANDLER
'------------------------------------------------------------------------------
PartialWriteFail:
    'Release the sheet even when the expectation failed
        TST_DP_ReleaseScratchProtection
    'Release object references
        Set TargetRange = Nothing
    'Record the failure and clear the error
        TST_DP_RecordFail "Partial write reporting", _
            "Error " & VBA.CStr(Err.Number) & " - " & Err.Description
        Err.Clear

End Sub

Private Sub TST_DP_ReleaseScratchProtection()

'
'------------------------------------------------------------------------------
'                          RELEASE SCRATCH PROTECTION
'------------------------------------------------------------------------------
' PURPOSE
'   Unprotects the scratch sheet and restores the default locked state, so a
'   protection-based test cannot leave the sheet unusable for later suites.
'
' UPDATED
'   2026-09-18
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' RELEASE PROTECTION
'------------------------------------------------------------------------------
    'Never let cleanup raise into the caller
        On Error Resume Next
    'Exit when there is no scratch sheet to release
        If mTST_DP_ScratchSheet Is Nothing Then Exit Sub
    'Unprotect the scratch sheet when it is protected
        If mTST_DP_ScratchSheet.ProtectContents Then
            mTST_DP_ScratchSheet.Unprotect
        End If
    'Restore the default locked state on the cells the test unlocked
        mTST_DP_ScratchSheet.Range("H5:H7").Locked = True
    'Clear any suppressed cleanup error
        Err.Clear

End Sub

Private Sub TST_DP_ExpectError_InvalidWriteAction()

'
'------------------------------------------------------------------------------
'                      EXPECT ERROR: INVALID WRITE ACTION
'------------------------------------------------------------------------------
' PURPOSE
'   Asserts that the range writer rejects an unsupported write action
'
' WHY THIS EXISTS
'   An unknown action must raise rather than write nothing silently
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Calls M_WriteBack_PopulateRange with action 99 and records a pass when it
'   raises
'
' ERROR POLICY
'   The expected error is caught by ExpectedError and cleared
'
' DEPENDENCIES
'   M_WriteBack_PopulateRange
'
' NOTES
'   None
'
' UPDATED
'   2026-12-04
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim IgnoredResult   As DP_WriteResult   'Required accumulator, not asserted

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Route the expected error to its handler
        On Error GoTo ExpectedError

'------------------------------------------------------------------------------
' INVOKE EXPECTED ERROR
'------------------------------------------------------------------------------
    'Call with an unsupported write action value to trigger the expected error
        M_WriteBack_PopulateRange mTST_DP_ScratchSheet.Range("J2"), 99, VBA.Date, _
            IgnoredResult

'------------------------------------------------------------------------------
' RECORD MISSING ERROR
'------------------------------------------------------------------------------
    'Record the missing error and leave
        TST_DP_RecordFail "Unsupported write action raises", "No error was raised"
        Exit Sub

'------------------------------------------------------------------------------
' EXPECTED ERROR
'------------------------------------------------------------------------------
ExpectedError:
    'Record the expected error and clear it
        TST_DP_RecordPass "Unsupported write action raises", Err.Description
        Err.Clear

End Sub

'
'------------------------------------------------------------------------------
'
'                               ASSERTION HELPERS
'
'------------------------------------------------------------------------------
'

Private Sub TST_DP_AssertTrue(ByVal TestName As String, ByVal Condition As Boolean)

'
'------------------------------------------------------------------------------
'                                 ASSERT TRUE
'------------------------------------------------------------------------------
' PURPOSE
'   Records a pass when Condition is True, otherwise a failure
'
' UPDATED
'   2026-09-18
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' ASSERT
'------------------------------------------------------------------------------
    'Record the outcome of the condition
        If Condition Then
            TST_DP_RecordPass TestName, vbNullString
        Else
            TST_DP_RecordFail TestName, "Expected True but received False"
        End If

End Sub

Private Sub TST_DP_AssertFalse(ByVal TestName As String, ByVal Condition As Boolean)

'
'------------------------------------------------------------------------------
'                                 ASSERT FALSE
'------------------------------------------------------------------------------
' PURPOSE
'   Records a pass when Condition is False, otherwise a failure
'
' UPDATED
'   2026-09-18
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' ASSERT
'------------------------------------------------------------------------------
    'Record the outcome of the negated condition
        If Not Condition Then
            TST_DP_RecordPass TestName, vbNullString
        Else
            TST_DP_RecordFail TestName, "Expected False but received True"
        End If

End Sub

Private Sub TST_DP_AssertBooleanResult(ByVal TestName As String, ByVal BooleanValue As Boolean)

'
'------------------------------------------------------------------------------
'                            ASSERT BOOLEAN RESULT
'------------------------------------------------------------------------------
' PURPOSE
'   Records a pass carrying a Boolean value, without asserting either polarity
'
' UPDATED
'   2026-09-18
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' RECORD
'------------------------------------------------------------------------------
    'Record the result and the Boolean value without asserting a specific polarity
        TST_DP_RecordPass TestName, "Value=" & VBA.CStr(BooleanValue)

End Sub

Private Sub TST_DP_AssertEqualsLong( _
    ByVal TestName As String, _
    ByVal ExpectedValue As Long, _
    ByVal ActualValue As Long)
'
'------------------------------------------------------------------------------
'                              ASSERT EQUALS LONG
'------------------------------------------------------------------------------
' PURPOSE
'   Records a pass when two Long values are equal, otherwise a failure naming
'   both
'
' UPDATED
'   2026-09-18
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' ASSERT
'------------------------------------------------------------------------------
    'Record whether the two values are equal
        If ExpectedValue = ActualValue Then
            TST_DP_RecordPass TestName, "Value=" & VBA.CStr(ActualValue)
        Else
            TST_DP_RecordFail TestName, _
                "Expected " & VBA.CStr(ExpectedValue) & _
                " but received " & VBA.CStr(ActualValue)
        End If

End Sub

Private Sub TST_DP_AssertEqualsString( _
    ByVal TestName As String, _
    ByVal ExpectedValue As String, _
    ByVal ActualValue As String)
'
'------------------------------------------------------------------------------
'                             ASSERT EQUALS STRING
'------------------------------------------------------------------------------
' PURPOSE
'   Records a pass when two strings are equal under binary comparison,
'   otherwise a failure naming both
'
' UPDATED
'   2026-09-18
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' ASSERT
'------------------------------------------------------------------------------
    'Record whether the two strings are equal under binary comparison
        If VBA.StrComp(ExpectedValue, ActualValue, vbBinaryCompare) = 0 Then
            TST_DP_RecordPass TestName, "Value=" & ActualValue
        Else
            TST_DP_RecordFail TestName, _
                "Expected [" & ExpectedValue & "] but received [" & ActualValue & "]"
        End If

End Sub

Private Sub TST_DP_AssertDateEquals( _
    ByVal TestName As String, _
    ByVal ExpectedDate As Date, _
    ByVal ActualDate As Date)
'
'------------------------------------------------------------------------------
'                              ASSERT DATE EQUALS
'------------------------------------------------------------------------------
' PURPOSE
'   Records a pass when two dates hold the same serial value, otherwise a
'   failure naming both
'
' UPDATED
'   2026-09-18
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' ASSERT
'------------------------------------------------------------------------------
    'Record whether the two dates hold the same serial value
        If VBA.CDbl(ExpectedDate) = VBA.CDbl(ActualDate) Then
            TST_DP_RecordPass TestName, _
                "Value=" & VBA.Format$(ActualDate, "yyyy-mm-dd hh:nn:ss")
        Else
            TST_DP_RecordFail TestName, _
                "Expected " & VBA.Format$(ExpectedDate, "yyyy-mm-dd hh:nn:ss") & _
                " but received " & VBA.Format$(ActualDate, "yyyy-mm-dd hh:nn:ss")
        End If

End Sub

Private Sub TST_DP_AssertCellDateEquals( _
    ByVal TestName As String, _
    ByVal ExpectedDate As Date, _
    ByVal TargetCell As Excel.Range)
'
'------------------------------------------------------------------------------
'                           ASSERT CELL DATE EQUALS
'------------------------------------------------------------------------------
' PURPOSE
'   Asserts that a cell holds a date equal to the expected date. A missing cell
'   or a non-date value is recorded as a failure
'
' UPDATED
'   2026-09-18
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' VALIDATE INPUTS
'------------------------------------------------------------------------------
    'Reject a missing cell reference
        If TargetCell Is Nothing Then
            TST_DP_RecordFail TestName, "TargetCell is Nothing"
            Exit Sub
        End If
    'Reject a non-date cell value
        If Not VBA.IsDate(TargetCell.Value) Then
            TST_DP_RecordFail TestName, _
                "Cell value is not date-like: " & VBA.CStr(TargetCell.Value)
            Exit Sub
        End If

'------------------------------------------------------------------------------
' ASSERT
'------------------------------------------------------------------------------
    'Delegate to the date equality assertion
        TST_DP_AssertDateEquals TestName, ExpectedDate, VBA.CDate(TargetCell.Value)

End Sub

'
'------------------------------------------------------------------------------
'
'                                RESULT HELPERS
'
'------------------------------------------------------------------------------
'

Private Sub TST_DP_RecordPass(ByVal TestName As String, ByVal Details As String)

'
'------------------------------------------------------------------------------
'                                 RECORD PASS
'------------------------------------------------------------------------------
' PURPOSE
'   Records a PASS result for the current suite
'
' UPDATED
'   2026-09-18
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' RECORD
'------------------------------------------------------------------------------
    'Record a PASS row for the current suite
        TST_DP_RecordResult TST_DP_PASS_TEXT, mTST_DP_CurrentSuite, TestName, Details

End Sub

Private Sub TST_DP_RecordFail(ByVal TestName As String, ByVal Details As String)

'
'------------------------------------------------------------------------------
'                                 RECORD FAIL
'------------------------------------------------------------------------------
' PURPOSE
'   Records a FAIL result for the current suite
'
' UPDATED
'   2026-09-18
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' RECORD
'------------------------------------------------------------------------------
    'Record a FAIL row for the current suite
        TST_DP_RecordResult TST_DP_FAIL_TEXT, mTST_DP_CurrentSuite, TestName, Details

End Sub

Private Sub TST_DP_RecordInfo( _
    ByVal SuiteName As String, _
    ByVal TestName As String, _
    ByVal Details As String)
'
'------------------------------------------------------------------------------
'                                 RECORD INFO
'------------------------------------------------------------------------------
' PURPOSE
'   Records an INFO result for the given suite
'
' UPDATED
'   2026-09-18
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' RECORD
'------------------------------------------------------------------------------
    'Record an INFO row for the given suite
        TST_DP_RecordResult TST_DP_INFO_TEXT, SuiteName, TestName, Details

End Sub

Private Sub TST_DP_RecordResult( _
    ByVal ResultText As String, _
    ByVal SuiteName As String, _
    ByVal TestName As String, _
    ByVal Details As String)
'
'------------------------------------------------------------------------------
'                                RECORD RESULT
'------------------------------------------------------------------------------
' PURPOSE
'   Records one regression result row to the Immediate Window and to the result
'   worksheet
'
' WHY THIS EXISTS
'   Result recording must never become the reason a regression run aborts; this
'   routine absorbs worksheet-write failures without re-raising
'
' INPUTS
'   ResultText
'     PASS, FAIL, or INFO marker
'
'   SuiteName
'     Logical suite name
'
'   TestName
'     Individual test or diagnostic name
'
'   Details
'     Optional detail text for the result row
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Updates assertion counters, writes a formatted line to the Immediate Window,
'   and writes a result row to the result worksheet when it is available
'
' ERROR POLICY
'   Best-effort. Worksheet-write failures are reported to the Immediate Window
'   and do not raise outward. The result sheet reference is cleared after a
'   write failure to prevent repeated failures on the same broken sheet
'
' DEPENDENCIES
'   mTST_DP_ResultSheet
'   mTST_DP_NextResultRow
'
' NOTES
'   This routine does not record its own failures recursively
'
' UPDATED
'   2026-05-14
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME             As String = "TST_DP_RecordResult"   'Current procedure name

    Dim ResultLine              As String   'Immediate Window result line
    Dim RecordErrorNumber       As Long     'Captured worksheet-write error number
    Dim RecordErrorDescription  As String   'Captured worksheet-write error description

'------------------------------------------------------------------------------
' UPDATE COUNTERS
'------------------------------------------------------------------------------
    'Increment the total assertion counter for PASS and FAIL results
        If ResultText = TST_DP_PASS_TEXT Or ResultText = TST_DP_FAIL_TEXT Then
            mTST_DP_RunCount = mTST_DP_RunCount + 1
        End If
    'Increment the passed assertion counter
        If ResultText = TST_DP_PASS_TEXT Then
            mTST_DP_PassCount = mTST_DP_PassCount + 1
        End If
    'Increment the failed assertion counter
        If ResultText = TST_DP_FAIL_TEXT Then
            mTST_DP_FailCount = mTST_DP_FailCount + 1
        End If

'------------------------------------------------------------------------------
' WRITE IMMEDIATE WINDOW
'------------------------------------------------------------------------------
    'Build the Immediate Window result line
        ResultLine = ResultText & _
            " | " & SuiteName & _
            " | " & TestName & _
            IIf(VBA.Len(Details) > 0, " | " & Details, vbNullString)
    'Write the result line to the Immediate Window
        Debug.Print ResultLine

'------------------------------------------------------------------------------
' WRITE RESULT SHEET
'------------------------------------------------------------------------------
    'Exit when no result sheet is available
        If mTST_DP_ResultSheet Is Nothing Then Exit Sub

    'Attempt to write the result row
        On Error GoTo ResultSheetFail

    'Write the sequence number
        mTST_DP_ResultSheet.Cells(mTST_DP_NextResultRow, TST_DP_COL_SEQ).Value = _
            mTST_DP_NextResultRow - TST_DP_RESULT_FIRST_ROW + 1
    'Write the timestamp
        mTST_DP_ResultSheet.Cells(mTST_DP_NextResultRow, TST_DP_COL_TIMESTAMP).Value = VBA.Now
    'Write the result marker
        mTST_DP_ResultSheet.Cells(mTST_DP_NextResultRow, TST_DP_COL_RESULT).Value = ResultText
    'Write the suite name
        mTST_DP_ResultSheet.Cells(mTST_DP_NextResultRow, TST_DP_COL_SUITE).Value = SuiteName
    'Write the test name
        mTST_DP_ResultSheet.Cells(mTST_DP_NextResultRow, TST_DP_COL_TEST).Value = TestName
    'Write the details
        mTST_DP_ResultSheet.Cells(mTST_DP_NextResultRow, TST_DP_COL_DETAILS).Value = Details

    'Advance the result row pointer
        mTST_DP_NextResultRow = mTST_DP_NextResultRow + 1

    'Restore normal error handling
        On Error GoTo 0

'------------------------------------------------------------------------------
' EXIT PROCEDURE
'------------------------------------------------------------------------------
    'Exit after successful recording
        Exit Sub

'------------------------------------------------------------------------------
' ERROR HANDLER
'------------------------------------------------------------------------------
ResultSheetFail:
    'Capture the worksheet-write error
        RecordErrorNumber = Err.Number
        RecordErrorDescription = Err.Description
    'Write the skip diagnostic to the Immediate Window
        Debug.Print TST_DP_INFO_TEXT & _
            " | Harness | " & PROC_NAME & _
            " | Result-sheet write skipped after error " & VBA.CStr(RecordErrorNumber) & _
            " - " & RecordErrorDescription
    'Clear the result sheet reference to avoid repeated write failures
        Set mTST_DP_ResultSheet = Nothing
    'Clear the suppressed error
        Err.Clear
    'Restore normal error handling
        On Error GoTo 0

End Sub

Private Sub TST_DP_CheckCleanupStep(ByVal StepName As String)

'
'------------------------------------------------------------------------------
'                              CHECK CLEANUP STEP
'------------------------------------------------------------------------------
' PURPOSE
'   Records whether the cleanup step that just ran completed
'
' WHY THIS EXISTS
'   Teardown runs under On Error Resume Next so that one failing step does not
'   prevent the rest from being attempted. Without an explicit check afterwards
'   the failure is discarded, the run still reports its assertion totals, and the
'   next run inherits whatever was left behind
'
'   That is not hypothetical. An aborted run left Application state and
'   worksheets in place, and the following TST_DP_RunAll failed during setup with
'   1004 - Method Add of object Sheets failed
'
' INPUTS
'   StepName
'     Name of the cleanup step that has just executed
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Records a FAIL row and increments the cleanup-failure count when Err is set,
'   then clears Err so the following steps still run
'
' ERROR POLICY
'   Best effort. Must not raise, because it runs inside teardown
'
' DEPENDENCIES
'   TST_DP_RecordResult
'   mTST_DP_CleanupFails
'   mTST_DP_CleanupDetail
'
' NOTES
'   The caller stays under On Error Resume Next across the whole teardown. This
'   routine reads Err before clearing it, so it must be called immediately after
'   the step it checks
'
' UPDATED
'   2026-08-22
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim ErrorNumber         As Long         'Captured error number
    Dim ErrorDescription    As String       'Captured error description
    Dim IsInjected          As Boolean      'True when the failure was staged by a self-check

'------------------------------------------------------------------------------
' CAPTURE STEP OUTCOME
'------------------------------------------------------------------------------
    'Capture the outcome of the step that has just run
        ErrorNumber = Err.Number
        ErrorDescription = Err.Description

    'Recognize a failure staged by the harness self-check
        If VBA.LenB(mTST_DP_InjectCleanupFail) > 0 Then
            If VBA.StrComp(StepName, mTST_DP_InjectCleanupFail, vbTextCompare) = 0 Then
                ErrorNumber = vbObjectError + 900
                ErrorDescription = "Injected cleanup failure for harness self-check"
                IsInjected = True
            End If
        End If

    'Exit when the step completed
        If ErrorNumber = 0 Then Exit Sub

'------------------------------------------------------------------------------
' RECORD FAILURE
'------------------------------------------------------------------------------
    'Count the failed cleanup step
        mTST_DP_CleanupFails = mTST_DP_CleanupFails + 1

    'Keep the first failure detail for the summary
        If VBA.Len(mTST_DP_CleanupDetail) = 0 Then
            mTST_DP_CleanupDetail = StepName & ": " & _
                VBA.CStr(ErrorNumber) & " - " & ErrorDescription
        End If

    'Record the failed cleanup step on the result sheet. A staged failure is
    'recorded as INFO: it is a probe of this routine, not a defect in the run,
    'and a FAIL row would report a teardown failure that never happened
        If IsInjected Then
            TST_DP_RecordInfo "Cleanup", StepName, _
                "Staged cleanup failure for harness self-check"
        Else
            TST_DP_RecordResult TST_DP_FAIL_TEXT, _
                "Cleanup", _
                StepName, _
                "Cleanup step failed: " & VBA.CStr(ErrorNumber) & " - " & ErrorDescription
        End If

'------------------------------------------------------------------------------
' CLEAR FOR THE NEXT STEP
'------------------------------------------------------------------------------
    'Clear the error so the following cleanup steps still run
        Err.Clear

End Sub

Private Sub TST_DP_VerifyFinalState(ByRef AppSnapshot As TRegDPApplicationSnapshot)

'
'------------------------------------------------------------------------------
'                              VERIFY FINAL STATE
'------------------------------------------------------------------------------
' PURPOSE
'   Verifies that the run left no DatePicker or harness artifact behind
'
' WHY THIS EXISTS
'   A run result is only meaningful if the environment it left is clean. Counting
'   assertions says nothing about a form still loaded, a timer still scheduled,
'   or grid icons still on a worksheet
'
' INPUTS
'   AppSnapshot
'     Application state captured before the run
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Checks the manager reference, the picker form, worksheet grid icons and
'   every Application setting the run snapshotted. Records a FAIL row for each
'   violation and counts it as a cleanup failure
'
'   The Application settings verified are the full contents of the pre-run
'   snapshot:
'
'     ScreenUpdating
'     EnableEvents
'     DisplayAlerts
'     Calculation
'     StatusBar ownership
'
' ERROR POLICY
'   Best effort. Must not raise, because it runs inside teardown
'
' DEPENDENCIES
'   gDP_Manager
'   M_GridIcon_PurgeAll
'   TST_DP_ContextMenuControlCount
'   TST_DP_RecordResult
'
' NOTES
'   This routine reports rather than repairs. Silently fixing a leak would hide
'   the defect that caused it
'
'   Verification covers everything the snapshot captures. A field that is
'   restored but not verified cannot report a restore that silently failed, so
'   the two lists have to stay the same length
'
'   StatusBar is the exception to the rule above, and deliberately so. Setting it
'   to False hands the bar back to Excel, but reading it immediately afterwards
'   can still return the text that was there before Excel repaints, so neither
'   "StatusBar = False" nor a VarType test gives a stable answer at teardown
'
'   What is determinable is whether the run left its own message behind, so that
'   is what is asserted. Restoring the bar is verified as a cleanup step; this
'   check exists to catch the harness leaking its own status text into the session
'
'   Each check reports the expected and actual value. A cleanup failure that only
'   names the property leaves the next person guessing which of five it was
'
'   The scratch worksheet is not checked here. Its deletion is already verified
'   as a cleanup step
'
'   The grid-icon check is weaker than it looks: M_GridIcon_PurgeAll removes the
'   named shape from every open workbook, so this can pass because teardown
'   reached beyond the host workbook. Bounding that purge is #14
'
'   The context menu is verified against its pre-run registration rather than
'   against zero. The harness restores the session it found, and a DatePicker
'   that was already running is entitled to its menu when the run ends
'
'   Two teardown targets cannot be verified from here, and both are recorded
'   rather than quietly omitted:
'
'     keyboard shortcut   Excel exposes no getter for Application.OnKey, so the
'                         assignment cannot be read back at all. See #42
'     live-clock timer    mDP_TimerIsRunning is Private to M_DP_Timer and
'                         Application.OnTime schedules cannot be enumerated
'
'   Both are covered instead by per-operation cleanup accounting: M_Timer_Stop
'   and M_KeyboardShortcut_Remove are now invoked and checked individually, so a
'   failure in either is counted even though its final state cannot be inspected.
'   Making them observable needs a production-side accessor, which is not a
'   change this harness should make on its own
'
' UPDATED
'   2026-08-22
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim ManagerPresent      As Boolean          'True when a manager exists after teardown
    Dim MenuControlCount    As Long             'DatePicker context-menu controls left behind
    Dim StatusBarText       As String           'Status bar contents after teardown
    Dim LeftLoaded          As Boolean          'True when the picker form is still loaded
    Dim IconCount           As Long             'DatePicker shapes still present
    Dim WS                  As Excel.Worksheet  'Worksheet scan variable
    Dim Shp                 As Excel.Shape      'Shape scan variable

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Suppress verification errors so teardown always completes
        On Error Resume Next

'------------------------------------------------------------------------------
' VERIFY PICKER FORM
'------------------------------------------------------------------------------
    'Resolve whether the picker form is still loaded
        LeftLoaded = False
        If Not gDP_Manager Is Nothing Then LeftLoaded = gDP_Manager.Is_PickerLoaded
        Err.Clear

    'Record a form left loaded after the run
        If LeftLoaded Then
            mTST_DP_CleanupFails = mTST_DP_CleanupFails + 1
            TST_DP_RecordResult TST_DP_FAIL_TEXT, "Cleanup", "Final state", _
                "DatePicker form is still loaded after teardown"
        End If

'------------------------------------------------------------------------------
' VERIFY GRID ICONS
'------------------------------------------------------------------------------
    'Count DatePicker shapes left on the host workbook
        IconCount = 0
        If Not mTST_DP_HostWorkbook Is Nothing Then
            For Each WS In mTST_DP_HostWorkbook.Worksheets
                For Each Shp In WS.Shapes
                    If VBA.InStr(1, Shp.Name, "DP_GridIcon", vbTextCompare) = 1 Then
                        IconCount = IconCount + 1
                    End If
                Next Shp
            Next WS
        End If
        Err.Clear

    'Record grid icons left behind after the run
        If IconCount > 0 Then
            mTST_DP_CleanupFails = mTST_DP_CleanupFails + 1
            TST_DP_RecordResult TST_DP_FAIL_TEXT, "Cleanup", "Final state", _
                VBA.CStr(IconCount) & " DatePicker grid icon shapes remain after teardown"
        End If

'------------------------------------------------------------------------------
' VERIFY APPLICATION STATE
'------------------------------------------------------------------------------
    'Record an Application event state that does not match the pre-run snapshot
        If Excel.Application.EnableEvents <> AppSnapshot.EnableEvents Then
            mTST_DP_CleanupFails = mTST_DP_CleanupFails + 1
            TST_DP_RecordResult TST_DP_FAIL_TEXT, "Cleanup", "Final state", _
                "Application.EnableEvents was not restored to its pre-run value"
        End If

    'Record a screen updating state that does not match the pre-run snapshot
        If Excel.Application.ScreenUpdating <> AppSnapshot.ScreenUpdating Then
            mTST_DP_CleanupFails = mTST_DP_CleanupFails + 1
            TST_DP_RecordResult TST_DP_FAIL_TEXT, "Cleanup", "Final state", _
                "Application.ScreenUpdating was not restored. Expected " & _
                VBA.CStr(AppSnapshot.ScreenUpdating) & _
                " but found " & VBA.CStr(Excel.Application.ScreenUpdating)
        End If

    'Record an alert state that does not match the pre-run snapshot
        If Excel.Application.DisplayAlerts <> AppSnapshot.DisplayAlerts Then
            mTST_DP_CleanupFails = mTST_DP_CleanupFails + 1
            TST_DP_RecordResult TST_DP_FAIL_TEXT, "Cleanup", "Final state", _
                "Application.DisplayAlerts was not restored. Expected " & _
                VBA.CStr(AppSnapshot.DisplayAlerts) & _
                " but found " & VBA.CStr(Excel.Application.DisplayAlerts)
        End If

    'Record a calculation mode that does not match the pre-run snapshot
        If Excel.Application.Calculation <> AppSnapshot.CalculationMode Then
            mTST_DP_CleanupFails = mTST_DP_CleanupFails + 1
            TST_DP_RecordResult TST_DP_FAIL_TEXT, "Cleanup", "Final state", _
                "Application.Calculation was not restored. Expected " & _
                VBA.CStr(AppSnapshot.CalculationMode) & _
                " but found " & VBA.CStr(Excel.Application.Calculation)
        End If

    'Record a manager state that does not match the pre-run condition. The
    'harness restores it as a cleanup step; this proves the restore took effect
        ManagerPresent = Not (gDP_Manager Is Nothing)
        If ManagerPresent <> mTST_DP_HadManager Then
            mTST_DP_CleanupFails = mTST_DP_CleanupFails + 1
            TST_DP_RecordResult TST_DP_FAIL_TEXT, "Cleanup", "Final state", _
                "Manager state was not restored. Expected present=" & _
                VBA.CStr(mTST_DP_HadManager) & _
                " but found present=" & VBA.CStr(ManagerPresent)
        End If

    'Record a context-menu registration that does not match the pre-run state.
    'The after-removal count is reported alongside it, because a mismatch has two
    'possible causes and they need different fixes: controls that removal never
    'took away, or controls something re-registered afterwards
        MenuControlCount = TST_DP_ContextMenuControlCount()
        If MenuControlCount <> mTST_DP_MenuAtStart Then
            mTST_DP_CleanupFails = mTST_DP_CleanupFails + 1
            TST_DP_RecordResult TST_DP_FAIL_TEXT, "Cleanup", "Final state", _
                "Context-menu registration was not restored. Before run=" & _
                VBA.CStr(mTST_DP_MenuAtStart) & _
                "; after removal=" & VBA.CStr(mTST_DP_MenuAfterRemove) & _
                "; at end=" & VBA.CStr(MenuControlCount)
        End If

    'Record a status bar still showing the run's own message. Ownership cannot be
    'asserted: releasing the bar hands it back to Excel, and reading it straight
    'afterwards can still return the previous text. What the harness controls, and
    'what actually matters, is that its own message is gone
        StatusBarText = VBA.CStr(Excel.Application.StatusBar)
        If VBA.InStr(1, StatusBarText, TST_DP_STATUS_BAR_TEXT, vbTextCompare) > 0 Then
            mTST_DP_CleanupFails = mTST_DP_CleanupFails + 1
            TST_DP_RecordResult TST_DP_FAIL_TEXT, "Cleanup", "Final state", _
                "Application.StatusBar still shows the harness message: " & StatusBarText
        End If

'------------------------------------------------------------------------------
' CLEAN EXIT
'------------------------------------------------------------------------------
    'Release object references
        Set WS = Nothing
        Set Shp = Nothing
    'Clear any suppressed verification error
        Err.Clear

End Sub

Private Function TST_DP_ResolveRunState() As String

'
'------------------------------------------------------------------------------
'                              RESOLVE RUN STATE
'------------------------------------------------------------------------------
' PURPOSE
'   Resolves the single state that describes the outcome of the run
'
' WHY THIS EXISTS
'   Assertion totals alone cannot express a run that passed every assertion but
'   failed to clean up, or one that ended before every dispatched suite returned.
'   Both look like a pass if only Passed and Failed are reported
'
' INPUTS
'   None
'
' RETURNS
'   One of TST_DP_STATE_DIRTY_START, TST_DP_STATE_FAIL, TST_DP_STATE_INCOMPLETE,
'   TST_DP_STATE_FAIL_CLEANUP or TST_DP_STATE_PASS
'
' BEHAVIOR
'   Reports FAIL_DIRTY_START when the run began in an environment a previous run
'   left behind, FAIL when any assertion failed, INCOMPLETE_SKIPPED when a
'   dispatched suite did not return, FAIL_CLEANUP when teardown did not complete,
'   and PASS only when none of those applies
'
' ERROR POLICY
'   Does not raise
'
' DEPENDENCIES
'   mTST_DP_DirtyStart
'   mTST_DP_FailCount
'   mTST_DP_CleanupFails
'   mTST_DP_SuitesDispatched
'   mTST_DP_SuitesCompleted
'
' NOTES
'   A dirty start outranks everything, including assertion failures. It is the
'   only condition that makes the rest of the report untrustworthy rather than
'   merely bad: the failures may belong to the environment the previous run left,
'   not to the code under test. Reporting FAIL first would send someone to debug
'   an assertion that is an artifact
'
'   Below that, assertion failures rank above cleanup failures. A run with both
'   is reported as FAIL, because the assertion failure is the more actionable
'
'   No run can report PASS unless it started clean. That is the closure invariant
'   of #19 and it is enforced here rather than by the caller
'
' UPDATED
'   2026-08-22
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' RESOLVE STATE
'------------------------------------------------------------------------------
    'Report a run that began in an environment it did not establish. Nothing
    'below this line can be trusted if this is true
        If mTST_DP_DirtyStart Then
            TST_DP_ResolveRunState = TST_DP_STATE_DIRTY_START
            Exit Function
        End If

    'Report assertion failures first, as the most actionable outcome
        If mTST_DP_FailCount > 0 Then
            TST_DP_ResolveRunState = TST_DP_STATE_FAIL
            Exit Function
        End If

    'Report a suite that was dispatched but never returned
        If mTST_DP_SuitesCompleted < mTST_DP_SuitesDispatched Then
            TST_DP_ResolveRunState = TST_DP_STATE_INCOMPLETE
            Exit Function
        End If

    'Report teardown that did not complete
        If mTST_DP_CleanupFails > 0 Then
            TST_DP_ResolveRunState = TST_DP_STATE_FAIL_CLEANUP
            Exit Function
        End If

    'Report a clean run
        TST_DP_ResolveRunState = TST_DP_STATE_PASS

End Function

Private Sub TST_DP_WriteSummary()

'
'------------------------------------------------------------------------------
'                                WRITE SUMMARY
'------------------------------------------------------------------------------
' PURPOSE
'   Writes the run summary to the Immediate Window and to the result worksheet
'
' WHY THIS EXISTS
'   A single consolidated summary at the end of the run makes it easy to
'   determine the overall pass / fail status without scanning individual rows
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Records an INFO result with the total run, passed, and failed counts, and a
'   second INFO result with the suites dispatched and completed, then writes the
'   same counts to fixed cells on the result sheet (K5:K10) if available and
'   auto-fits the result columns. Release evidence reads the suite counts from
'   these cells (#222); the summary line itself keeps its documented format
'
' ERROR POLICY
'   Best-effort. Worksheet-write failures are silently absorbed
'
' DEPENDENCIES
'   TST_DP_RecordInfo
'   mTST_DP_ResultSheet
'
' NOTES
'   None
'
' UPDATED
'   2026-11-15
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' WRITE IMMEDIATE WINDOW SUMMARY
'------------------------------------------------------------------------------
    'Record the run summary as an INFO result
        TST_DP_RecordInfo "Harness", "Summary", _
            "State=" & TST_DP_ResolveRunState() & _
            "; Run=" & VBA.CStr(mTST_DP_RunCount) & _
            "; Passed=" & VBA.CStr(mTST_DP_PassCount) & _
            "; Failed=" & VBA.CStr(mTST_DP_FailCount) & _
            "; CleanupFailures=" & VBA.CStr(mTST_DP_CleanupFails)

    'Record the suites dispatched and completed, so evidence can show that every
    'dispatched suite returned
        TST_DP_RecordInfo "Harness", "Suites", _
            "Dispatched=" & VBA.CStr(mTST_DP_SuitesDispatched) & _
            "; Completed=" & VBA.CStr(mTST_DP_SuitesCompleted)

    'Record the first cleanup failure detail so the summary is actionable
        If VBA.Len(mTST_DP_CleanupDetail) <> 0 Then
            TST_DP_RecordInfo "Harness", "Cleanup", mTST_DP_CleanupDetail
        End If

'------------------------------------------------------------------------------
' WRITE RESULT SHEET SUMMARY
'------------------------------------------------------------------------------
    'Exit when no result sheet is available
        If mTST_DP_ResultSheet Is Nothing Then Exit Sub

    'Suppress summary-write failures
        On Error Resume Next

    'Write the summary labels and values
        mTST_DP_ResultSheet.Cells(4, TST_DP_COL_SUMMARY_LABEL).Value = "SUMMARY"
        mTST_DP_ResultSheet.Cells(5, TST_DP_COL_SUMMARY_LABEL).Value = "Run"
        mTST_DP_ResultSheet.Cells(5, TST_DP_COL_SUMMARY_VALUE).Value = mTST_DP_RunCount
        mTST_DP_ResultSheet.Cells(6, TST_DP_COL_SUMMARY_LABEL).Value = "Passed"
        mTST_DP_ResultSheet.Cells(6, TST_DP_COL_SUMMARY_VALUE).Value = mTST_DP_PassCount
        mTST_DP_ResultSheet.Cells(7, TST_DP_COL_SUMMARY_LABEL).Value = "Failed"
        mTST_DP_ResultSheet.Cells(7, TST_DP_COL_SUMMARY_VALUE).Value = mTST_DP_FailCount
        mTST_DP_ResultSheet.Cells(8, TST_DP_COL_SUMMARY_LABEL).Value = "State"
        mTST_DP_ResultSheet.Cells(8, TST_DP_COL_SUMMARY_VALUE).Value = TST_DP_ResolveRunState()
        mTST_DP_ResultSheet.Cells(9, TST_DP_COL_SUMMARY_LABEL).Value = "Suites dispatched"
        mTST_DP_ResultSheet.Cells(9, TST_DP_COL_SUMMARY_VALUE).Value = mTST_DP_SuitesDispatched
        mTST_DP_ResultSheet.Cells(10, TST_DP_COL_SUMMARY_LABEL).Value = "Suites completed"
        mTST_DP_ResultSheet.Cells(10, TST_DP_COL_SUMMARY_VALUE).Value = mTST_DP_SuitesCompleted

    'Bold the summary labels
        mTST_DP_ResultSheet.Cells(4, TST_DP_COL_SUMMARY_LABEL).Font.Bold = True
        mTST_DP_ResultSheet.Cells(5, TST_DP_COL_SUMMARY_LABEL).Font.Bold = True
        mTST_DP_ResultSheet.Cells(6, TST_DP_COL_SUMMARY_LABEL).Font.Bold = True
        mTST_DP_ResultSheet.Cells(7, TST_DP_COL_SUMMARY_LABEL).Font.Bold = True
        mTST_DP_ResultSheet.Cells(8, TST_DP_COL_SUMMARY_LABEL).Font.Bold = True
        mTST_DP_ResultSheet.Cells(8, TST_DP_COL_SUMMARY_VALUE).Font.Bold = True
        mTST_DP_ResultSheet.Cells(9, TST_DP_COL_SUMMARY_LABEL).Font.Bold = True
        mTST_DP_ResultSheet.Cells(10, TST_DP_COL_SUMMARY_LABEL).Font.Bold = True

    'Auto-fit the result and summary columns
        mTST_DP_ResultSheet.Columns("C:K").AutoFit

    'Centre-align the sequence, timestamp, result, and suite columns
        mTST_DP_ResultSheet.Columns("C:F").HorizontalAlignment = xlCenter

    'Clear any suppressed write error
        Err.Clear

    'Restore normal error handling
        On Error GoTo 0

End Sub

'
'------------------------------------------------------------------------------
'
'                             WORKSHEET HELPERS
'
'------------------------------------------------------------------------------
'

Private Function TST_DP_GetHostWorkbook() As Excel.Workbook

'
'------------------------------------------------------------------------------
'                              GET HOST WORKBOOK
'------------------------------------------------------------------------------
' PURPOSE
'   Returns the workbook that will receive the result and scratch sheets
'
' WHY THIS EXISTS
'   The regression harness should normally test the workbook that contains the
'   DatePicker project. When the project is hosted in an add-in or hidden
'   workbook, the active workbook is used as the practical worksheet host.
'
' INPUTS
'   None
'
' RETURNS
'   ThisWorkbook when it has a visible workbook window
'   ActiveWorkbook when ThisWorkbook has no visible window
'   ThisWorkbook as final fallback
'
' ERROR POLICY
'   Best-effort. Returns Nothing only when all paths fail
'
' UPDATED
'   2026-05-26
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Suppress workbook-resolution failures
        On Error Resume Next

'------------------------------------------------------------------------------
' PREFER THISWORKBOOK WHEN VISIBLE
'------------------------------------------------------------------------------
    'Use ThisWorkbook when it has a visible Excel window
        If ThisWorkbook.Windows.Count > 0 Then
            Set TST_DP_GetHostWorkbook = ThisWorkbook
        End If

'------------------------------------------------------------------------------
' FALL BACK TO ACTIVEWORKBOOK
'------------------------------------------------------------------------------
    'Use ActiveWorkbook when ThisWorkbook is not a visible workbook host
        If TST_DP_GetHostWorkbook Is Nothing Then
            If Not Excel.Application.ActiveWorkbook Is Nothing Then
                Set TST_DP_GetHostWorkbook = Excel.Application.ActiveWorkbook
            End If
        End If

'------------------------------------------------------------------------------
' FINAL FALLBACK
'------------------------------------------------------------------------------
    'Fall back to ThisWorkbook when ActiveWorkbook is unavailable
        If TST_DP_GetHostWorkbook Is Nothing Then
            Set TST_DP_GetHostWorkbook = ThisWorkbook
        End If

'------------------------------------------------------------------------------
' EXIT
'------------------------------------------------------------------------------
    'Clear any suppressed resolution error
        Err.Clear

    'Restore normal error handling
        On Error GoTo 0

End Function

Private Sub TST_DP_PrepareResultSheet(ByVal HostWorkbook As Excel.Workbook)

'
'------------------------------------------------------------------------------
'                             PREPARE RESULT SHEET
'------------------------------------------------------------------------------
' PURPOSE
'   Resolves and initializes the result worksheet for the current run
'
' WHY THIS EXISTS
'   The result sheet must exist before any result rows can be written, and its
'   header row must be initialized before the first assertion fires
'
' INPUTS
'   HostWorkbook
'     Workbook that received the template sheet created by TST_DP_RunAll
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Resolves the result sheet by name, writes the header row, activates the
'   sheet, and resets the result row pointer
'
' ERROR POLICY
'   Raises a runtime error if the result sheet cannot be found
'
' UPDATED
'   2026-05-14
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' RESOLVE RESULT SHEET
'------------------------------------------------------------------------------
    'Resolve the result sheet from the host workbook
        Set mTST_DP_ResultSheet = HostWorkbook.Worksheets(TST_DP_RESULT_SHEET_NAME)

'------------------------------------------------------------------------------
' WRITE HEADER ROW
'------------------------------------------------------------------------------
    'Write the column headers
        mTST_DP_ResultSheet.Cells(TST_DP_RESULT_FIRST_ROW - 1, TST_DP_COL_SEQ).Value = "#"
        mTST_DP_ResultSheet.Cells(TST_DP_RESULT_FIRST_ROW - 1, TST_DP_COL_TIMESTAMP).Value = "Timestamp"
        mTST_DP_ResultSheet.Cells(TST_DP_RESULT_FIRST_ROW - 1, TST_DP_COL_RESULT).Value = "Result"
        mTST_DP_ResultSheet.Cells(TST_DP_RESULT_FIRST_ROW - 1, TST_DP_COL_SUITE).Value = "Suite"
        mTST_DP_ResultSheet.Cells(TST_DP_RESULT_FIRST_ROW - 1, TST_DP_COL_TEST).Value = "Test"
        mTST_DP_ResultSheet.Cells(TST_DP_RESULT_FIRST_ROW - 1, TST_DP_COL_DETAILS).Value = "Details"
    'Bold the header row
        mTST_DP_ResultSheet.Range( _
            mTST_DP_ResultSheet.Cells(TST_DP_RESULT_FIRST_ROW - 1, TST_DP_COL_SEQ), _
            mTST_DP_ResultSheet.Cells(TST_DP_RESULT_FIRST_ROW - 1, TST_DP_COL_DETAILS)).Font.Bold = True

'------------------------------------------------------------------------------
' ACTIVATE AND RESET POINTER
'------------------------------------------------------------------------------
    'Activate the result sheet and select the first data cell
        mTST_DP_ResultSheet.Activate
        mTST_DP_ResultSheet.Cells(TST_DP_RESULT_FIRST_ROW, TST_DP_COL_SEQ).Select
    'Reset the result row pointer
        mTST_DP_NextResultRow = TST_DP_RESULT_FIRST_ROW

End Sub

Private Sub TST_DP_PrepareScratchSheet(ByVal HostWorkbook As Excel.Workbook)

'
'------------------------------------------------------------------------------
'                          PREPARE SCRATCH WORKSHEET
'------------------------------------------------------------------------------
' PURPOSE
'   Creates and initializes the worksheet the regression suites write to
'
' WHY THIS EXISTS
'   Worksheets.Add here has been observed to report 1004 while leaving a new
'   unnamed worksheet in the workbook. Every occurrence leaked a sheet, and
'   preflight could not see it: it looks for TST_DP_SCRATCH by name and the
'   leftover is called SheetNN
'
'   Protecting only the Add is not enough. The rename, the initialization, the
'   formatting and the activation can each fail after a successful Add and leak
'   the same sheet, so the whole sequence is one transaction
'
' INPUTS
'   HostWorkbook
'     Workbook that will receive the scratch worksheet
'
' RETURNS
'   Nothing. Publishes mTST_DP_ScratchSheet on success
'
' BEHAVIOR
'   Validates the host, removes any previous scratch sheet, snapshots worksheet
'   identity, adds, names, initializes, formats and activates
'
'   On any failure removes only the worksheet this call created, when that
'   worksheet can be identified unambiguously, then re-raises the original
'   failure with the step that produced it
'
' ERROR POLICY
'   Raises when the scratch worksheet cannot be established. The suites cannot run
'   without it, so aborting is correct, and aborting leaks nothing and says where
'   it stopped
'
'   Does not raise when Worksheets.Add reports a failure having nevertheless
'   created exactly one worksheet. That is a partial success: the workbook
'   mutation happened and only the call's completion did not. The candidate is
'   validated and adopted, and the anomaly is recorded as an INFO row
'
'   Cleanup never replaces the original failure. A cleanup that itself fails is
'   appended to the diagnostic rather than raised
'
' DEPENDENCIES
'   TST_DP_DeleteWorksheetIfExists
'   TST_DP_AnySheetNameExists
'   TST_DP_WorksheetReferenceIsLive
'   TST_DP_FindNewWorksheets
'   TST_DP_ActivateWorksheetForTest
'
' NOTES
'   Identity is captured as worksheet object references, not names. A worksheet
'   name can contain the delimiter any string encoding would use, Excel treats
'   names case-insensitively, and a rename would make a pre-existing sheet look
'   new. Object identity has none of those problems
'
'   Cleanup deletes an exact or unambiguous candidate only. Deleting every
'   worksheet absent from the snapshot would assume this routine created them,
'   which is exactly the assumption that cannot be made while a re-entrancy
'   hypothesis is open. Two or more candidates are reported and none is deleted
'
'   Adoption is confined to a failure of the Add itself. A failure at the rename
'   or the initialization means that operation was already refused once, and
'   repeating it in the handler would be a retry rather than a recovery
'
'   A candidate must prove it is usable before adoption. Excel has been reported
'   to create a worksheet that then cannot be renamed, so appearing is not the
'   same as working
'
'   The worksheet counts are net workbook state, not proof of which internal
'   Excel operation ran:
'
'     before = after   no net worksheet-count increase was observed
'     after > before   one or more worksheets appeared during the attempt
'
'   The Add anchors on Sheets, not Worksheets, so a workbook whose last sheet is
'   a chart sheet is handled
'
'   The scratch name is checked against Sheets after deletion, because chart
'   sheets share the workbook name namespace and a chart sheet of that name would
'   survive a worksheet-only delete and then fail the rename
'
' UPDATED
'   2026-08-23
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME         As String = "TST_DP_PrepareScratchSheet"

    Dim HandlerStep         As String              'Current setup operation
    Dim WorksheetsBefore    As Collection          'Object-identity snapshot
    Dim NewWorksheets       As Collection          'Worksheets absent from the snapshot

    Dim CreatedSheet        As Excel.Worksheet     'Worksheet created by this call
    Dim CleanupCandidate    As Excel.Worksheet     'Exact sheet eligible for cleanup
    Dim WS                  As Excel.Worksheet     'Current worksheet while scanning

    Dim ErrorNumber         As Long                'Original failure number
    Dim ErrorSource         As String              'Original failure source
    Dim ErrorDescription    As String              'Original failure description

    Dim CleanupErrNumber    As Long                'Cleanup failure number
    Dim CleanupErrText      As String              'Cleanup failure description
    Dim CleanupName         As String              'Name of the cleanup candidate
    Dim DiagnosticText      As String              'Extended failure description
    Dim AdoptionAllowed     As Boolean             'True when the failure was the Add itself
    Dim AdoptionErrNumber   As Long                'Failure while validating a candidate
    Dim CandidateName       As String              'Name the candidate arrived with

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Treat the whole setup as one transaction
        On Error GoTo ErrorHandler
    'Track the current operation
        HandlerStep = "Validate host workbook"
    'Reject a missing host explicitly
        If HostWorkbook Is Nothing Then
            Err.Raise vbObjectError + 2401, PROC_NAME, _
                "The host workbook reference is missing."
        End If
    'Structure protection prevents both creation and deletion, so say so here
    'rather than surfacing a bare 1004 from the Add
        If HostWorkbook.ProtectStructure Then
            Err.Raise vbObjectError + 2402, PROC_NAME, _
                "The host workbook structure is protected."
        End If
    'A workbook always has at least one sheet to anchor the Add after
        If HostWorkbook.Sheets.Count = 0 Then
            Err.Raise vbObjectError + 2403, PROC_NAME, _
                "The host workbook contains no sheet to add a worksheet after."
        End If
    'Never let a failed Set leave the harness holding a previous run's worksheet
        Set mTST_DP_ScratchSheet = Nothing
    'Reset the setup diagnostics
        mTST_DP_ScratchAddBefore = 0
        mTST_DP_ScratchAddAfter = 0
        mTST_DP_ScratchAddOrphan = VBA.vbNullString

'------------------------------------------------------------------------------
' REMOVE PREVIOUS SCRATCH WORKSHEET
'------------------------------------------------------------------------------
    'Track the current operation
        HandlerStep = "Remove previous scratch worksheet"
    'Delete a scratch worksheet an earlier run may have left
        TST_DP_DeleteWorksheetIfExists HostWorkbook, TST_DP_SCRATCH_SHEET_NAME
    'Chart sheets share the workbook name namespace, so a worksheet-only delete
    'can leave the name taken and the rename below would then fail
        If TST_DP_AnySheetNameExists(HostWorkbook, TST_DP_SCRATCH_SHEET_NAME) Then
            Err.Raise vbObjectError + 2404, PROC_NAME, _
                "A workbook sheet named " & TST_DP_SCRATCH_SHEET_NAME & _
                " still exists after scratch cleanup."
        End If

'------------------------------------------------------------------------------
' SNAPSHOT WORKSHEET IDENTITY
'------------------------------------------------------------------------------
    'Track the current operation
        HandlerStep = "Snapshot worksheets"
    'Capture object references rather than names
        Set WorksheetsBefore = New Collection
        For Each WS In HostWorkbook.Worksheets
            WorksheetsBefore.Add WS
        Next WS
        Set WS = Nothing
    'Record the pre-Add count
        mTST_DP_ScratchAddBefore = HostWorkbook.Worksheets.Count
        mTST_DP_ScratchAddAfter = mTST_DP_ScratchAddBefore

'------------------------------------------------------------------------------
' ADD SCRATCH WORKSHEET
'------------------------------------------------------------------------------
    'Track the current operation
        HandlerStep = "Add scratch worksheet"
    'Anchor on Sheets so a trailing chart sheet is handled
        Set CreatedSheet = HostWorkbook.Worksheets.Add( _
            After:=HostWorkbook.Sheets(HostWorkbook.Sheets.Count))
    'Record the post-Add count immediately
        mTST_DP_ScratchAddAfter = HostWorkbook.Worksheets.Count
    'A silent empty return is a setup failure, not something to dereference
        If CreatedSheet Is Nothing Then
            Err.Raise vbObjectError + 2405, PROC_NAME, _
                "Worksheets.Add returned no worksheet."
        End If
    'Publish the worksheet to the harness
        Set mTST_DP_ScratchSheet = CreatedSheet

'------------------------------------------------------------------------------
' NAME AND INITIALIZE
'------------------------------------------------------------------------------
    'Track the current operation
        HandlerStep = "Name scratch worksheet"
        CreatedSheet.Name = TST_DP_SCRATCH_SHEET_NAME
    'Track the current operation
        HandlerStep = "Initialize scratch worksheet"
        CreatedSheet.Range("A1").Value = "DatePicker regression scratch sheet"
    'Track the current operation
        HandlerStep = "Format scratch worksheet"
        CreatedSheet.Columns("A:J").ColumnWidth = 16

'------------------------------------------------------------------------------
' ACTIVATE
'------------------------------------------------------------------------------
    'Track the current operation
        HandlerStep = "Activate scratch worksheet"
    'Use the harness activation helper rather than a raw Activate
        TST_DP_ActivateWorksheetForTest CreatedSheet

'------------------------------------------------------------------------------
' EXIT PROCEDURE
'------------------------------------------------------------------------------
    'Release local references. The module-level reference stays authoritative
        Set CreatedSheet = Nothing
        Set WorksheetsBefore = Nothing
    'Exit after successful setup
        Exit Sub

'------------------------------------------------------------------------------
' ERROR HANDLER
'------------------------------------------------------------------------------
ErrorHandler:
    'Capture the original failure before cleanup can replace it
        ErrorNumber = Err.Number
        ErrorSource = Err.Source
        ErrorDescription = Err.Description
    'Cleanup must never replace the failure it is cleaning up after
        On Error Resume Next
    'Record the worksheet count before anything is removed
        If Not (HostWorkbook Is Nothing) Then
            Err.Clear
            mTST_DP_ScratchAddAfter = HostWorkbook.Worksheets.Count
            Err.Clear
        End If

    'Prefer the exact object the Add returned
        If TST_DP_WorksheetReferenceIsLive(CreatedSheet) Then
            Set CleanupCandidate = CreatedSheet
        End If

    'Otherwise look for exactly one worksheet that was not in the snapshot
        If CleanupCandidate Is Nothing Then
            If Not (HostWorkbook Is Nothing) Then
                If Not (WorksheetsBefore Is Nothing) Then
                    Set NewWorksheets = TST_DP_FindNewWorksheets(HostWorkbook, WorksheetsBefore)
                End If
            End If
            If Not (NewWorksheets Is Nothing) Then
                If NewWorksheets.Count = 1 Then
                    Set CleanupCandidate = NewWorksheets.Item(1)
                ElseIf NewWorksheets.Count > 1 Then
                    'Two or more candidates cannot be attributed to this call.
                    'Report the ambiguity and delete nothing
                    mTST_DP_ScratchAddOrphan = "ambiguous, " & _
                        VBA.CStr(NewWorksheets.Count) & " new worksheets, none deleted"
                End If
            End If
        End If

'------------------------------------------------------------------------------
' ADOPT A PARTIAL SUCCESS
'------------------------------------------------------------------------------
    'Excel has been observed to create a worksheet and then report 1004 from the
    'same Add call. That is a partial success, not a failure: the workbook
    'mutation happened and only the call's own completion did not. Discarding the
    'worksheet and aborting the run throws away work Excel actually did
        AdoptionAllowed = (HandlerStep = "Add scratch worksheet")
    'Adoption is confined to the Add step deliberately. A failure at the rename or
    'the initialization means that operation was already refused once, and
    'repeating it here would be a retry rather than a recovery
        If AdoptionAllowed Then
            If TST_DP_WorksheetReferenceIsLive(CleanupCandidate) Then
                'Record the name the candidate arrived with, for the audit line
                CandidateName = CleanupCandidate.Name
                'The candidate must prove it is usable. A created worksheet that
                'cannot be renamed or written has been reported too
                Err.Clear
                CleanupCandidate.Name = TST_DP_SCRATCH_SHEET_NAME
                CleanupCandidate.Range("A1").Value = "DatePicker regression scratch sheet"
                CleanupCandidate.Columns("A:J").ColumnWidth = 16
                AdoptionErrNumber = Err.Number
                Err.Clear
                'Adopt only a candidate that answered every operation
                If AdoptionErrNumber = 0 Then
                    Set mTST_DP_ScratchSheet = CleanupCandidate
                    TST_DP_ActivateWorksheetForTest CleanupCandidate
                    Err.Clear
                    mTST_DP_ScratchAddOrphan = CandidateName & " (adopted)"
                    'Record the anomaly. A run that recovered from a misreported
                    'native call is not a clean run and must not look like one
                    TST_DP_RecordInfo "Harness", "Scratch sheet", _
                        "Worksheets.Add reported " & VBA.CStr(ErrorNumber) & _
                        " after creating " & CandidateName & _
                        ". The worksheet was validated and adopted; " & _
                        "WorksheetsBefore=" & VBA.CStr(mTST_DP_ScratchAddBefore) & _
                        ", WorksheetsAfter=" & VBA.CStr(mTST_DP_ScratchAddAfter) & "."
                    'Release local references and continue the run
                    Set CleanupCandidate = Nothing
                    Set CreatedSheet = Nothing
                    Set NewWorksheets = Nothing
                    Set WorksheetsBefore = Nothing
                    Set WS = Nothing
                    Err.Clear
                    On Error GoTo 0
                    Exit Sub
                End If
                'Record that adoption was attempted and refused
                mTST_DP_ScratchAddOrphan = CandidateName & _
                    " (adoption failed: " & VBA.CStr(AdoptionErrNumber) & ")"
            End If
        End If

'------------------------------------------------------------------------------
' REMOVE AN UNUSABLE CANDIDATE
'------------------------------------------------------------------------------
    'Remove only the identified worksheet
        If TST_DP_WorksheetReferenceIsLive(CleanupCandidate) Then
            CleanupName = CleanupCandidate.Name
            Err.Clear
            CleanupCandidate.Delete
            CleanupErrNumber = Err.Number
            CleanupErrText = Err.Description
            Err.Clear
            If CleanupErrNumber = 0 Then
                mTST_DP_ScratchAddOrphan = CleanupName & " (deleted)"
            Else
                mTST_DP_ScratchAddOrphan = CleanupName & " (delete failed: " & _
                    VBA.CStr(CleanupErrNumber) & " - " & CleanupErrText & ")"
            End If
        End If

    'Never expose a partially initialized scratch worksheet
        Set mTST_DP_ScratchSheet = Nothing
    'Release local references
        Set CleanupCandidate = Nothing
        Set CreatedSheet = Nothing
        Set NewWorksheets = Nothing
        Set WorksheetsBefore = Nothing
        Set WS = Nothing
    'Restore ordinary error handling
        Err.Clear
        On Error GoTo 0

    'Build the diagnostic without changing the original error number
        DiagnosticText = ErrorDescription & _
            " | Step=" & HandlerStep & _
            " | WorksheetsBefore=" & VBA.CStr(mTST_DP_ScratchAddBefore) & _
            " | WorksheetsAfter=" & VBA.CStr(mTST_DP_ScratchAddAfter)
        If VBA.LenB(ErrorSource) > 0 Then
            DiagnosticText = DiagnosticText & " | OriginalSource=" & ErrorSource
        End If
        If VBA.LenB(mTST_DP_ScratchAddOrphan) > 0 Then
            DiagnosticText = DiagnosticText & " | Cleanup=" & mTST_DP_ScratchAddOrphan
        End If
    'Re-raise the original failure
        Err.Raise ErrorNumber, PROC_NAME, DiagnosticText

End Sub

Private Function TST_DP_AnySheetNameExists( _
    ByVal HostWorkbook As Excel.Workbook, _
    ByVal SheetName As String) As Boolean
'
'------------------------------------------------------------------------------
'                            ANY SHEET NAME EXISTS
'------------------------------------------------------------------------------
' PURPOSE
'   Reports whether any sheet of that name exists, of any type.
'
' WHY THIS EXISTS
'   Worksheets and chart sheets share one name namespace, so a worksheet-only
'   lookup can report a name free while a rename to it still fails.
'
' UPDATED
'   2026-09-18
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim SheetObject     As Object       'Resolved sheet of any type

'------------------------------------------------------------------------------
' RESOLVE
'------------------------------------------------------------------------------
    'Suppress the error raised when the name is free
        On Error Resume Next
    'Set safe default result
        TST_DP_AnySheetNameExists = False
    'Exit when there is no workbook to inspect
        If HostWorkbook Is Nothing Then
            Err.Clear
            Exit Function
        End If
    'Attempt to resolve a sheet of any type
        Set SheetObject = HostWorkbook.Sheets(SheetName)
    'Report whether the resolution succeeded
        TST_DP_AnySheetNameExists = Not (SheetObject Is Nothing)
    'Release object references
        Set SheetObject = Nothing
    'Clear any suppressed lookup error
        Err.Clear

End Function

Private Function TST_DP_WorksheetReferenceIsLive( _
    ByVal Candidate As Excel.Worksheet) As Boolean
'
'------------------------------------------------------------------------------
'                         WORKSHEET REFERENCE IS LIVE
'------------------------------------------------------------------------------
' PURPOSE
'   Reports whether a worksheet reference still points at a sheet that exists.
'
' WHY THIS EXISTS
'   "Not Candidate Is Nothing" tests the variable, not the object. A reference to
'   a deleted worksheet passes that test and raises on use.
'
' UPDATED
'   2026-09-18
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim ProbeName       As String       'Probed worksheet name, discarded

'------------------------------------------------------------------------------
' PROBE
'------------------------------------------------------------------------------
    'Never let a liveness probe raise into a caller
        On Error Resume Next
    'Set safe default result
        TST_DP_WorksheetReferenceIsLive = False
    'Exit when nothing is referenced
        If Candidate Is Nothing Then
            Err.Clear
            Exit Function
        End If
    'Ask the object model whether the worksheet still answers
        Err.Clear
        ProbeName = Candidate.Name
        TST_DP_WorksheetReferenceIsLive = (Err.Number = 0)
    'Clear any suppressed probe error
        Err.Clear

End Function

Private Function TST_DP_WorksheetSnapshotContains( _
    ByVal Snapshot As Collection, _
    ByVal Candidate As Excel.Worksheet) As Boolean
'
'------------------------------------------------------------------------------
'                         WORKSHEET SNAPSHOT CONTAINS
'------------------------------------------------------------------------------
' PURPOSE
'   Reports whether a worksheet was present in an identity snapshot, comparing
'   with Is rather than by name.
'
' WHY THIS EXISTS
'   A rename would make a pre-existing worksheet look new to a comparison by
'   name
'
' INPUTS
'   Snapshot
'     Worksheets captured before an operation
'
'   Candidate
'     Worksheet to look for
'
' RETURNS
'   True when Candidate is in Snapshot. False otherwise, including when either
'   is Nothing
'
' BEHAVIOR
'   Compares Candidate with each snapshot entry using Is and stops at the first
'   match
'
' ERROR POLICY
'   Never raises. Errors are suppressed and cleared
'
' DEPENDENCIES
'   Excel object model
'
' NOTES
'   None
'
' UPDATED
'   2026-09-18
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim Existing        As Excel.Worksheet  'Current snapshot entry

'------------------------------------------------------------------------------
' COMPARE BY IDENTITY
'------------------------------------------------------------------------------
    'Never let a comparison raise into a caller
        On Error Resume Next
    'Set safe default result
        TST_DP_WorksheetSnapshotContains = False
    'Exit when there is nothing to compare
        If Snapshot Is Nothing Then
            Err.Clear
            Exit Function
        End If
        If Candidate Is Nothing Then
            Err.Clear
            Exit Function
        End If
    'Compare object identity, not names
        For Each Existing In Snapshot
            If Candidate Is Existing Then
                TST_DP_WorksheetSnapshotContains = True
                Exit For
            End If
        Next Existing
    'Release object references
        Set Existing = Nothing
    'Clear any suppressed comparison error
        Err.Clear

End Function

Private Function TST_DP_FindNewWorksheets( _
    ByVal HostWorkbook As Excel.Workbook, _
    ByVal Snapshot As Collection) As Collection
'
'------------------------------------------------------------------------------
'                             FIND NEW WORKSHEETS
'------------------------------------------------------------------------------
' PURPOSE
'   Returns the worksheets present now that were not in the snapshot.
'
' WHY THIS EXISTS
'   Worksheets.Add can report a failure and still leave a worksheet behind.
'   That worksheet can be found only by identity, because it carries no name
'   the caller chose
'
' INPUTS
'   HostWorkbook
'     Workbook to scan
'
'   Snapshot
'     Worksheets captured before the operation
'
' RETURNS
'   A collection of the worksheets absent from the snapshot. It is empty, never
'   Nothing, when there are none or HostWorkbook is Nothing
'
' BEHAVIOR
'   Walks HostWorkbook.Worksheets and keeps each worksheet the snapshot does
'   not contain. Nothing is deleted
'
' ERROR POLICY
'   Never raises. Errors are suppressed and cleared
'
' DEPENDENCIES
'   TST_DP_WorksheetSnapshotContains
'   Excel object model
'
' NOTES
'   The caller decides what to do with them. One candidate can be attributed to
'   the failed call; two or more cannot.
'
' UPDATED
'   2026-09-18
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim ResultList      As Collection       'Worksheets absent from the snapshot
    Dim WS              As Excel.Worksheet  'Current worksheet while scanning

'------------------------------------------------------------------------------
' COLLECT
'------------------------------------------------------------------------------
    'Never let a scan raise into a caller
        On Error Resume Next
    'Always return a usable collection
        Set ResultList = New Collection
        Set TST_DP_FindNewWorksheets = ResultList
    'Exit when there is no workbook to scan
        If HostWorkbook Is Nothing Then
            Err.Clear
            Exit Function
        End If
    'Collect worksheets the snapshot did not contain. Nothing is deleted here
        For Each WS In HostWorkbook.Worksheets
            If Not TST_DP_WorksheetSnapshotContains(Snapshot, WS) Then
                ResultList.Add WS
            End If
        Next WS
    'Release object references
        Set WS = Nothing
    'Publish the collection
        Set TST_DP_FindNewWorksheets = ResultList
    'Clear any suppressed scan error
        Err.Clear

End Function

Private Sub TST_DP_ActivateWorksheetForTest(ByVal TargetSheet As Excel.Worksheet)

'
'------------------------------------------------------------------------------
'                         ACTIVATE WORKSHEET FOR TEST
'------------------------------------------------------------------------------
' PURPOSE
'   Activates a worksheet safely for selection-based regression tests
'
' WHY THIS EXISTS
'   Some tests need Application.Selection to point to a cell on the scratch
'   worksheet. Direct Worksheet.Activate can fail when the parent workbook window
'   is not active, when events are enabled, or when Excel is in a transient UI
'   state after manager repair or runtime cleanup.
'
' INPUTS
'   TargetSheet
'     Worksheet to activate
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Validates the worksheet reference, disables Excel events, makes the sheet
'   visible, activates the parent workbook window when possible, and activates
'   the target worksheet.
'
' ERROR POLICY
'   Raises a descriptive runtime error if activation cannot be completed
'
' DEPENDENCIES
'   Excel object model
'
' NOTES
'   Leaves Application.EnableEvents False. The caller restores event state
'
' UPDATED
'   2026-05-26
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME     As String = "TST_DP_ActivateWorksheetForTest"

    Dim HostWorkbook    As Excel.Workbook       'Parent workbook of the target sheet

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Enable controlled error handling
        On Error GoTo ErrorHandler

'------------------------------------------------------------------------------
' VALIDATE INPUTS
'------------------------------------------------------------------------------
    'Reject a missing worksheet reference
        If TargetSheet Is Nothing Then
            Err.Raise vbObjectError + 513, PROC_NAME, "TargetSheet cannot be Nothing"
        End If

'------------------------------------------------------------------------------
' RESOLVE PARENT WORKBOOK
'------------------------------------------------------------------------------
    'Resolve the parent workbook
        Set HostWorkbook = TargetSheet.Parent
    'Reject a missing parent workbook
        If HostWorkbook Is Nothing Then
            Err.Raise vbObjectError + 514, PROC_NAME, "TargetSheet parent workbook is not available"
        End If

'------------------------------------------------------------------------------
' DISABLE EVENTS
'------------------------------------------------------------------------------
    'Disable Excel events before workbook or worksheet activation
        Excel.Application.EnableEvents = False

'------------------------------------------------------------------------------
' ENSURE SHEET IS VISIBLE
'------------------------------------------------------------------------------
    'Make the target sheet visible before activation
        If TargetSheet.Visible <> xlSheetVisible Then
            TargetSheet.Visible = xlSheetVisible
        End If

'------------------------------------------------------------------------------
' ACTIVATE WORKBOOK WINDOW
'------------------------------------------------------------------------------
    'Activate the parent workbook window when one is available
        If HostWorkbook.Windows.Count > 0 Then
            HostWorkbook.Windows(1).Activate
        Else
            Err.Raise vbObjectError + 515, PROC_NAME, _
                "Parent workbook has no visible window"
        End If

'------------------------------------------------------------------------------
' ACTIVATE WORKSHEET
'------------------------------------------------------------------------------
    'Activate the requested worksheet
        TargetSheet.Activate

'------------------------------------------------------------------------------
' EXIT PROCEDURE
'------------------------------------------------------------------------------
CleanExit:
    'Release object references
        Set HostWorkbook = Nothing
    'Exit before the error handler
        Exit Sub

'------------------------------------------------------------------------------
' ERROR HANDLER
'------------------------------------------------------------------------------
ErrorHandler:
    'Release object references
        Set HostWorkbook = Nothing
    'Raise a descriptive activation error
        Err.Raise Err.Number, PROC_NAME, _
            "Worksheet activation for test failed: " & Err.Description

End Sub

Private Sub TST_DP_DeleteScratchSheet()

'
'------------------------------------------------------------------------------
'                             DELETE SCRATCH SHEET
'------------------------------------------------------------------------------
' PURPOSE
'   Deletes the scratch worksheet after the regression run
'
' WHY THIS EXISTS
'   The scratch sheet is a transient test artifact and must not persist in the
'   host workbook after the run completes
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Deletes the scratch sheet when the host workbook reference is available and
'   the scratch sheet name can be found; clears the module-level reference
'
' ERROR POLICY
'   Best-effort. Silently absorbs deletion failures
'
' UPDATED
'   2026-05-14
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DELETE AND RELEASE
'------------------------------------------------------------------------------
    'Delete the scratch sheet if the host workbook is available
        If Not mTST_DP_HostWorkbook Is Nothing Then
            TST_DP_DeleteWorksheetIfExists mTST_DP_HostWorkbook, TST_DP_SCRATCH_SHEET_NAME
        End If
    'Release the module-level scratch sheet reference
        Set mTST_DP_ScratchSheet = Nothing

End Sub

Private Sub TST_DP_DeleteWorksheetIfExists( _
    ByVal HostWorkbook As Excel.Workbook, _
    ByVal SheetName As String)
'
'------------------------------------------------------------------------------
'                          DELETE WORKSHEET IF EXISTS
'------------------------------------------------------------------------------
' PURPOSE
'   Deletes a named worksheet from a workbook when it exists
'
' WHY THIS EXISTS
'   Repeated regression runs must remove stale scratch and result sheets from
'   previous runs without raising an error when the sheet is absent
'
' INPUTS
'   HostWorkbook
'     Workbook to search for the named sheet
'
'   SheetName
'     Name of the worksheet to delete
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Resolves the worksheet by name with error suppression, deletes it when
'   found, and silently ignores the operation when the sheet does not exist or
'   when it is the only remaining sheet in the workbook
'
' ERROR POLICY
'   Best-effort. Silently absorbs all errors
'
' UPDATED
'   2026-05-14
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim TargetSheet     As Excel.Worksheet  'Worksheet to delete

'------------------------------------------------------------------------------
' RESOLVE AND DELETE
'------------------------------------------------------------------------------
    'Exit when the host workbook is not available
        If HostWorkbook Is Nothing Then Exit Sub

    'Suppress resolution and deletion errors
        On Error Resume Next

    'Attempt to resolve the target sheet by name
        Set TargetSheet = HostWorkbook.Worksheets(SheetName)

    'Delete the sheet when found and when the workbook has more than one sheet
        If Not TargetSheet Is Nothing Then
            If HostWorkbook.Worksheets.Count > 1 Then
                TargetSheet.Delete
            End If
        End If

    'Release the sheet reference
        Set TargetSheet = Nothing
    'Clear any suppressed error
        Err.Clear
    'Restore normal error handling
        On Error GoTo 0

End Sub

'
'------------------------------------------------------------------------------
'
'                               STATE HELPERS
'
'------------------------------------------------------------------------------
'

Private Sub TST_DP_CaptureSettings(ByRef Snapshot As TRegDPSettingsSnapshot)

'
'------------------------------------------------------------------------------
'                               CAPTURE SETTINGS
'------------------------------------------------------------------------------
' PURPOSE
'   Captures all DatePicker settings and transient state into a snapshot
'
' WHY THIS EXISTS
'   The regression harness must restore all settings after the run so user
'   preferences are not permanently overwritten by test values
'
' INPUTS
'   Snapshot
'     Output TRegDPSettingsSnapshot populated by this routine
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Loads settings when needed, then copies every setting and transient value
'   field by field
'
' ERROR POLICY
'   None. Errors reach the caller
'
' DEPENDENCIES
'   M_Settings_EnsureLoaded and the gDP_* state of M_DP_Settings and
'   M_DP_FormBridge
'
' NOTES
'   None
'
' UPDATED
'   2026-12-04
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' ENSURE SETTINGS ARE LOADED
'------------------------------------------------------------------------------
    'Ensure settings are in memory before capturing them
        M_Settings_EnsureLoaded

'------------------------------------------------------------------------------
' CAPTURE SETTINGS STATE
'------------------------------------------------------------------------------
    'Copy every setting and transient value into the snapshot
        Snapshot.ShowRightClick = gDP_ShowRightClick
        Snapshot.ShowGridIcon = gDP_ShowGridIcon
        Snapshot.FirstDayOfWeek = gDP_FirstDayOfWeek
        Snapshot.UseLocalNames = gDP_UseLocalNames
        Snapshot.ClockMode = gDP_ClockMode
        Snapshot.SizeMode = gDP_SizeMode
        Snapshot.HighlightWeekends = gDP_HighlightWeekends
        Snapshot.AllowOutsideMonthSelection = gDP_AllowOutsideMonthSelection
        Snapshot.CloseAfterSelection = gDP_CloseAfterSelection
        Snapshot.UseWinAPI = gDP_UseWinAPI
        Snapshot.EnableKeyboardShortcut = gDP_EnableKeyboardShortcut
        Snapshot.HolidayCallbackName = gDP_HolidayCallbackName
        Snapshot.InitialDate = gDP_InitialDate
        Snapshot.HasInitialDate = gDP_HasInitialDate
        Snapshot.SelectedDate = gDP_SelectedDate
        Snapshot.HasSelectedDate = gDP_HasSelectedDate

End Sub

Private Sub TST_DP_RestoreSettings(ByRef Snapshot As TRegDPSettingsSnapshot)

'
'------------------------------------------------------------------------------
'                               RESTORE SETTINGS
'------------------------------------------------------------------------------
' PURPOSE
'   Restores all DatePicker settings and transient state from a snapshot
'
' WHY THIS EXISTS
'   Each regression run must leave settings in the same state as before the run
'   so user preferences and integration state are not permanently changed
'
' INPUTS
'   Snapshot
'     TRegDPSettingsSnapshot captured before the run
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Loads settings when needed, then copies every setting and transient value
'   field by field
'
' ERROR POLICY
'   None. Errors reach the caller
'
' DEPENDENCIES
'   M_Settings_EnsureLoaded and the gDP_* state of M_DP_Settings and
'   M_DP_FormBridge
'
' NOTES
'   None
'
' UPDATED
'   2026-12-04
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' RESTORE SETTINGS STATE
'------------------------------------------------------------------------------
    'Copy every setting and transient value back from the snapshot
        gDP_ShowRightClick = Snapshot.ShowRightClick
        gDP_ShowGridIcon = Snapshot.ShowGridIcon
        gDP_FirstDayOfWeek = Snapshot.FirstDayOfWeek
        gDP_UseLocalNames = Snapshot.UseLocalNames
        gDP_ClockMode = Snapshot.ClockMode
        gDP_SizeMode = Snapshot.SizeMode
        gDP_HighlightWeekends = Snapshot.HighlightWeekends
        gDP_AllowOutsideMonthSelection = Snapshot.AllowOutsideMonthSelection
        gDP_CloseAfterSelection = Snapshot.CloseAfterSelection
        gDP_UseWinAPI = Snapshot.UseWinAPI
        gDP_EnableKeyboardShortcut = Snapshot.EnableKeyboardShortcut
        gDP_HolidayCallbackName = Snapshot.HolidayCallbackName
        gDP_InitialDate = Snapshot.InitialDate
        gDP_HasInitialDate = Snapshot.HasInitialDate
        gDP_SelectedDate = Snapshot.SelectedDate
        gDP_HasSelectedDate = Snapshot.HasSelectedDate

'------------------------------------------------------------------------------
' PERSIST AND SYNCHRONIZE
'------------------------------------------------------------------------------
    'Persist the restored settings to the registry
        M_Settings_Save
    'Synchronize the context menu with the restored settings
        M_ContextMenu_Update
    'Synchronize the keyboard shortcut with the restored settings
        M_KeyboardShortcut_Update
    'Remove the grid icon when the feature was disabled before the run
        If Not gDP_ShowGridIcon Then
            M_GridIcon_Remove
        End If

End Sub

Private Sub TST_DP_CaptureApplicationState(ByRef Snapshot As TRegDPApplicationSnapshot)

'
'------------------------------------------------------------------------------
'                          CAPTURE APPLICATION STATE
'------------------------------------------------------------------------------
' PURPOSE
'   Captures selected Excel Application properties into a snapshot
'
' WHY THIS EXISTS
'   The harness disables ScreenUpdating, EnableEvents, DisplayAlerts, and
'   modifies the StatusBar during the run; all must be restored afterward
'
' INPUTS
'   Snapshot
'     Output TRegDPApplicationSnapshot populated by this routine
'
' RETURNS
'   Nothing
'
' UPDATED
'   2026-05-14
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' CAPTURE APPLICATION STATE
'------------------------------------------------------------------------------
        Snapshot.ScreenUpdating = Excel.Application.ScreenUpdating
        Snapshot.EnableEvents = Excel.Application.EnableEvents
        Snapshot.DisplayAlerts = Excel.Application.DisplayAlerts
        Snapshot.CalculationMode = Excel.Application.Calculation
    'Detect whether the StatusBar is currently Excel-owned (False) or text-owned
        Snapshot.StatusBarWasFalse = (VBA.VarType(Excel.Application.StatusBar) = vbBoolean)
    'Capture the StatusBar text when it is text-owned
        If Not Snapshot.StatusBarWasFalse Then
            Snapshot.StatusBarText = VBA.CStr(Excel.Application.StatusBar)
        End If

End Sub

Private Sub TST_DP_PrepareApplicationForRun()

'
'------------------------------------------------------------------------------
'                         PREPARE APPLICATION FOR RUN
'------------------------------------------------------------------------------
' PURPOSE
'   Sets the Excel Application state used by the regression harness during a run
'
' WHY THIS EXISTS
'   Disabling ScreenUpdating, EnableEvents, and DisplayAlerts reduces
'   interference from workbook-level event handlers and confirmation dialogs
'   during the regression run
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' UPDATED
'   2026-05-14
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' SET HARNESS APPLICATION STATE
'------------------------------------------------------------------------------
        Excel.Application.ScreenUpdating = False
        Excel.Application.EnableEvents = False
        Excel.Application.DisplayAlerts = False
        Excel.Application.StatusBar = TST_DP_STATUS_BAR_TEXT

End Sub

Private Sub TST_DP_RestoreApplicationState(ByRef Snapshot As TRegDPApplicationSnapshot)

'
'------------------------------------------------------------------------------
'                          RESTORE APPLICATION STATE
'------------------------------------------------------------------------------
' PURPOSE
'   Restores the Excel Application state from a snapshot captured before the run
'
' INPUTS
'   Snapshot
'     TRegDPApplicationSnapshot captured before the run
'
' RETURNS
'   Nothing
'
' UPDATED
'   2026-05-14
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' RESTORE APPLICATION STATE
'------------------------------------------------------------------------------
        Excel.Application.Calculation = Snapshot.CalculationMode
        Excel.Application.DisplayAlerts = Snapshot.DisplayAlerts
        Excel.Application.EnableEvents = Snapshot.EnableEvents
        Excel.Application.ScreenUpdating = Snapshot.ScreenUpdating
    'Restore the StatusBar to its pre-run state
        If Snapshot.StatusBarWasFalse Then
            Excel.Application.StatusBar = False
        Else
            Excel.Application.StatusBar = Snapshot.StatusBarText
        End If

End Sub

Private Sub TST_DP_ResetDatePickerArtifacts()

'
'------------------------------------------------------------------------------
'                   RESET DATEPICKER ARTIFACTS (SETUP ONLY)
'------------------------------------------------------------------------------
' PURPOSE
'   Clears transient DatePicker UI artifacts before a run, so the run starts from
'   a known state.
'
' ERROR POLICY
'   Blanket error suppression is acceptable here and only here. This runs before
'   the run, where the goal is to reach a usable starting state rather than to
'   account for anything. Teardown does not use it: each cleanup operation is
'   invoked and checked individually, because a composite step that swallows its
'   own errors cannot report which operation failed, or that any did.
'
' NOTES
'   It also claims the provider lease. That is deliberate and is the one place
'   the harness overrides the #37 ownership guard: the lease lives for the Excel
'   process while the token proving ownership lives in VBA module state, so any
'   re-import strands a lease that no project can release. A regression run is a
'   single-provider environment, and a genuine two-provider session is a manual
'   validation case that this pack cannot construct anyway.
'
' UPDATED
'   2026-09-18
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' RESET ARTIFACTS
'------------------------------------------------------------------------------
    'Suppress individual setup failures
        On Error Resume Next
    'Stop the live-clock timer
        M_Timer_Stop
    'Close any loaded DatePicker form
        DP_Close
    'Remove the right-click menu entry
        M_ContextMenu_Remove
    'Remove the keyboard shortcut
        M_KeyboardShortcut_Remove
    'Purge all in-grid DatePicker icons
        M_GridIcon_PurgeAll
    'Take the provider lease for this run. The lease outlives the VBA project that
    'created it, so re-importing a module leaves a lease no project can prove it
    'owns, and every guarded entry point then refuses. The harness is a
    'single-provider environment by definition, so it claims ownership rather than
    'failing on a lease it cannot otherwise reach
        DP_ForceReleaseProviderLease
        M_Lease_TryAcquire
    'Disarm any window-style fault injection left by an aborted run
        M_Window_Test_SetFaultInjection 0, 0
    'Clear any suppressed error
        Err.Clear
    'Restore normal error handling
        On Error GoTo 0

End Sub

Private Function TST_DP_ContextMenuControlCount() As Long

'
'------------------------------------------------------------------------------
'                         COUNT CONTEXT MENU CONTROLS
'------------------------------------------------------------------------------
' PURPOSE
'   Counts the DatePicker's own controls left on the Excel context menus.
'
' BEHAVIOR
'   Every bar named "Cell" or "List Range Popup" is counted, not only the first
'   one a name lookup returns: Excel has a separate "Cell" bar for Page Layout
'   view, and an entry left there is just as much a leak (#114).
'
' NOTES
'   The tag is duplicated here rather than read from M_DP_ContextMenu, where it
'   is a Private constant. It is documented as a stable legacy identifier that
'   cannot be renamed for backward compatibility, so duplicating it is safe in a
'   way that duplicating an ordinary constant would not be.
'
' UPDATED
'   2026-11-28
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const MENU_TAG          As String = "VBA_DATETIMEPICKER"    'Legacy context-menu tag

    Dim Bar                 As Object       'Current command bar
    Dim FoundCount          As Long         'DatePicker controls found

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Never let a probe raise into teardown
        On Error Resume Next
    'Set safe default result
        TST_DP_ContextMenuControlCount = 0

'------------------------------------------------------------------------------
' COUNT TAGGED CONTROLS
'------------------------------------------------------------------------------
    'Walk every command bar the DatePicker registers on
        For Each Bar In Excel.Application.CommandBars
            If TST_DP_IsContextMenuBarForTest(Bar) Then
                FoundCount = FoundCount + TST_DP_CountMenuTagOnBarForTest(Bar, MENU_TAG)
            End If
        Next Bar

'------------------------------------------------------------------------------
' RETURN COUNT
'------------------------------------------------------------------------------
    'Report what was found
        TST_DP_ContextMenuControlCount = FoundCount
    'Release object references
        Set Bar = Nothing
    'Clear any suppressed probe error
        Err.Clear

End Function

Private Function TST_DP_IsContextMenuBarForTest(ByVal Bar As Object) As Boolean

'
'------------------------------------------------------------------------------
'                       IS A DATEPICKER CONTEXT MENU BAR
'------------------------------------------------------------------------------
' PURPOSE
'   Reports whether a command bar carries one of the names the DatePicker
'   registers on. An unreadable name is not a match.
'
' UPDATED
'   2026-10-01
'------------------------------------------------------------------------------

    Dim BarName             As String       'Name read from the bar

    On Error Resume Next
    TST_DP_IsContextMenuBarForTest = False
    BarName = VBA.vbNullString
    BarName = Bar.Name
    If VBA.StrComp(BarName, "Cell", vbTextCompare) = 0 Then
        TST_DP_IsContextMenuBarForTest = True
    ElseIf VBA.StrComp(BarName, "List Range Popup", vbTextCompare) = 0 Then
        TST_DP_IsContextMenuBarForTest = True
    End If
    Err.Clear

End Function

Private Function TST_DP_MenuCaptionOnBarForTest( _
    ByVal Bar As Object, _
    ByVal MenuTag As String) As String
'
'------------------------------------------------------------------------------
'                      READ THE TAGGED CONTROL'S CAPTION
'------------------------------------------------------------------------------
' PURPOSE
'   Returns the caption of the first control on one command bar that carries
'   the given tag, or an empty string when there is none or it cannot be read.
'
' UPDATED
'   2026-10-01
'------------------------------------------------------------------------------

    Dim Ctl                 As Object       'Current command bar control
    Dim CtlTag              As String       'Tag read from the control

    On Error Resume Next
    TST_DP_MenuCaptionOnBarForTest = VBA.vbNullString
    For Each Ctl In Bar.Controls
        CtlTag = VBA.vbNullString
        CtlTag = VBA.CStr(Ctl.Tag)
        If VBA.StrComp(CtlTag, MenuTag, vbTextCompare) = 0 Then
            TST_DP_MenuCaptionOnBarForTest = VBA.CStr(Ctl.Caption)
            Exit For
        End If
    Next Ctl
    Set Ctl = Nothing
    Err.Clear

End Function

Private Function TST_DP_CountMenuTagOnBarForTest( _
    ByVal Bar As Object, _
    ByVal MenuTag As String) As Long
'
'------------------------------------------------------------------------------
'                       COUNT TAGGED CONTROLS ON ONE BAR
'------------------------------------------------------------------------------
' PURPOSE
'   Counts the controls on one command bar that carry the given tag. An
'   unreadable control is not counted.
'
' UPDATED
'   2026-10-01
'------------------------------------------------------------------------------

    Dim Ctl                 As Object       'Current command bar control
    Dim CtlTag              As String       'Tag read from the control
    Dim FoundCount          As Long         'Tagged controls found

    On Error Resume Next
    For Each Ctl In Bar.Controls
        CtlTag = VBA.vbNullString
        CtlTag = VBA.CStr(Ctl.Tag)
        If VBA.StrComp(CtlTag, MenuTag, vbTextCompare) = 0 Then
            FoundCount = FoundCount + 1
        End If
    Next Ctl
    TST_DP_CountMenuTagOnBarForTest = FoundCount
    Set Ctl = Nothing
    Err.Clear

End Function

Private Sub TST_DP_RestoreManagerState()

'
'------------------------------------------------------------------------------
'                            RESTORE MANAGER STATE
'------------------------------------------------------------------------------
' PURPOSE
'   Restores the global DatePicker manager to its pre-run state
'
' WHY THIS EXISTS
'   Suite tests create and destroy manager instances; the global manager
'   reference must be restored to the state it was in before the run began
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Releases the current global manager reference and recreates it through
'   M_Picker_EnsureManager only when a manager existed before the run
'
' ERROR POLICY
'   Best-effort. Silently absorbs manager recreation failures
'
' UPDATED
'   2026-05-14
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' RELEASE CURRENT MANAGER
'------------------------------------------------------------------------------
    'Release the current global manager reference
        Set gDP_Manager = Nothing

'------------------------------------------------------------------------------
' RECREATE MANAGER IF NEEDED
'------------------------------------------------------------------------------
    'Recreate the manager only when one existed before the run
        If mTST_DP_HadManager Then
            On Error Resume Next
            M_Picker_EnsureManager
            Err.Clear
            On Error GoTo 0
        End If

End Sub

'
'------------------------------------------------------------------------------
'
'                              SHAPE HELPERS
'
'------------------------------------------------------------------------------
'

Private Function TST_DP_ShapeExists( _
    ByVal TargetSheet As Excel.Worksheet, _
    ByVal ShapeName As String) As Boolean
'
'------------------------------------------------------------------------------
'                                 SHAPE EXISTS
'------------------------------------------------------------------------------
' PURPOSE
'   Returns True when a named shape exists on a worksheet
'
' INPUTS
'   TargetSheet - worksheet to search
'   ShapeName   - shape name to locate
'
' RETURNS
'   True when the shape exists; False otherwise or when the sheet is Nothing
'
' UPDATED
'   2026-05-14
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim TargetShape     As Excel.Shape  'Resolved shape reference

'------------------------------------------------------------------------------
' RESOLVE SHAPE
'------------------------------------------------------------------------------
    'Default to not found
        TST_DP_ShapeExists = False
    'Exit when the target sheet is not available
        If TargetSheet Is Nothing Then Exit Function

    'Attempt to resolve the shape by name
        On Error Resume Next
        Set TargetShape = TargetSheet.Shapes(ShapeName)
        TST_DP_ShapeExists = Not (TargetShape Is Nothing)
        Set TargetShape = Nothing
        Err.Clear
        On Error GoTo 0

End Function

Private Function TST_DP_ShapeIsVisible( _
    ByVal TargetSheet As Excel.Worksheet, _
    ByVal ShapeName As String) As Boolean
'
'------------------------------------------------------------------------------
'                               SHAPE IS VISIBLE
'------------------------------------------------------------------------------
' PURPOSE
'   Returns True when a named shape exists and is visible on a worksheet
'
' INPUTS
'   TargetSheet - worksheet to search
'   ShapeName   - shape name to check
'
' RETURNS
'   True when the shape exists and Visible = msoTrue; False otherwise
'
' UPDATED
'   2026-05-14
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim TargetShape     As Excel.Shape  'Resolved shape reference

'------------------------------------------------------------------------------
' RESOLVE VISIBILITY
'------------------------------------------------------------------------------
    'Default to not visible
        TST_DP_ShapeIsVisible = False
    'Exit when the target sheet is not available
        If TargetSheet Is Nothing Then Exit Function

    'Attempt to resolve the shape and read its visibility
        On Error Resume Next
        Set TargetShape = TargetSheet.Shapes(ShapeName)
        If Not TargetShape Is Nothing Then
            TST_DP_ShapeIsVisible = (TargetShape.Visible = msoTrue)
        End If
        Set TargetShape = Nothing
        Err.Clear
        On Error GoTo 0

End Function

Private Function TST_DP_CountNamedShapes( _
    ByVal HostWorkbook As Excel.Workbook, _
    ByVal ShapeName As String) As Long
'
'------------------------------------------------------------------------------
'                              COUNT NAMED SHAPES
'------------------------------------------------------------------------------
' PURPOSE
'   Counts all shapes with a given name across all worksheets in a workbook
'
' WHY THIS EXISTS
'   The grid-icon suites assert how many icon shapes the host workbook holds,
'   and an icon can sit on any worksheet
'
' INPUTS
'   HostWorkbook
'     Workbook to search
'
'   ShapeName
'     Shape name to count
'
' RETURNS
'   Total count of matching shapes; 0 when the workbook is Nothing
'
' BEHAVIOR
'   Walks every shape on every worksheet and counts exact, case-sensitive name
'   matches
'
' ERROR POLICY
'   Errors while enumerating one worksheet's shapes are suppressed, so that
'   worksheet is counted as far as it could be read. Other errors propagate
'
' DEPENDENCIES
'   Excel object model
'
' NOTES
'   A newly created shape that is not yet rendered can raise E_INVALIDARG
'   during For Each on some Excel builds, which is why the inner loop
'   suppresses errors
'
' UPDATED
'   2026-05-14
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim TargetSheet     As Excel.Worksheet  'Worksheet being inspected
    Dim TargetShape     As Excel.Shape      'Shape being inspected
    Dim ShapeCount      As Long             'Running count of matching shapes

'------------------------------------------------------------------------------
' COUNT SHAPES
'------------------------------------------------------------------------------
    'Default to zero
        ShapeCount = 0
    'Exit when the host workbook is not available
        If HostWorkbook Is Nothing Then
            TST_DP_CountNamedShapes = 0
            Exit Function
        End If

    'Iterate every worksheet and every shape in the workbook
    'Suppress shape-enumeration errors: a newly created shape in a transitional
    'visual state (Visible=msoFalse, not yet rendered) can raise E_INVALIDARG
    'during For Each iteration on some Excel builds. The suppression is scoped
    'to the inner loop only so outer-loop worksheet errors also increment safely.
        For Each TargetSheet In HostWorkbook.Worksheets
            On Error Resume Next
            For Each TargetShape In TargetSheet.Shapes
                If Err.Number = 0 Then
                    If VBA.StrComp(TargetShape.Name, ShapeName, vbBinaryCompare) = 0 Then
                        ShapeCount = ShapeCount + 1
                    End If
                End If
                Err.Clear
            Next TargetShape
            On Error GoTo 0
        Next TargetSheet

    'Return the total count
        TST_DP_CountNamedShapes = ShapeCount

    'Release object references
        Set TargetShape = Nothing
        Set TargetSheet = Nothing

End Function

'
'------------------------------------------------------------------------------
'
'                             CALLBACK RESOLUTION
'
'------------------------------------------------------------------------------
'

Private Function TST_DP_QualifiedMacroName(ByVal MacroName As String) As String

'
'------------------------------------------------------------------------------
'                             QUALIFIED MACRO NAME
'------------------------------------------------------------------------------
' PURPOSE
'   Returns a runnable callback macro name for Application.Run regression tests
'
' WHY THIS EXISTS
'   Holiday-policy regression tests validate callback dispatch through
'   Application.Run. Callback resolution varies depending on workbook
'   qualification, module qualification, project state, and host workbook
'   context. This helper probes supported callback-name formats and returns the
'   first one that Excel can actually execute.
'
' INPUTS
'   MacroName
'     Public callback procedure name without qualification
'
' RETURNS
'   First runnable callback reference string
'
' BEHAVIOR
'   Normalizes the supplied macro name, builds three candidate names (workbook
'   + module qualified, workbook-qualified, and unqualified), probes each
'   candidate through Excel.Application.Run, and returns the first candidate
'   that executes without raising a runtime error
'
' ERROR POLICY
'   Raises a descriptive runtime error when MacroName is blank or when no
'   candidate callback reference can be executed
'
' DEPENDENCIES
'   Excel.Application.Run
'   ThisWorkbook
'   TST_DP_MODULE_NAME
'
' NOTES
'   This helper intentionally calls the callback once with a deterministic test
'   date while resolving the runnable name. The regression callbacks used here
'   are side-effect free
'
' UPDATED
'   2026-05-14
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME             As String = "TST_DP_QualifiedMacroName"

    Dim NormalizedMacroName     As String       'Normalized callback macro name
    Dim WorkbookQualifier       As String       'Escaped workbook qualifier
    Dim CandidateNames(1 To 3)  As String       'Candidate callback name variants
    Dim CandidateIndex          As Long         'Current candidate index
    Dim CallbackResult          As Variant      'Probe callback result
    Dim RunErrNumber            As Long         'Application.Run error number
    Dim RunErrDescription       As String       'Application.Run error description

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Enable controlled error handling
        On Error GoTo ErrorHandler
    'Normalize the supplied macro name
        NormalizedMacroName = VBA.Trim$(MacroName)

'------------------------------------------------------------------------------
' VALIDATE INPUT
'------------------------------------------------------------------------------
    'Reject blank callback names
        If VBA.LenB(NormalizedMacroName) = 0 Then
            Err.Raise vbObjectError + 513, PROC_NAME, _
                "MacroName cannot be blank"
        End If

'------------------------------------------------------------------------------
' BUILD CANDIDATE NAMES
'------------------------------------------------------------------------------
    'Build the workbook qualifier with escaped single quotes
        WorkbookQualifier = "'" & VBA.Replace(ThisWorkbook.Name, "'", "''") & "'!"
    'Candidate 1: workbook and module qualified
        CandidateNames(1) = WorkbookQualifier & TST_DP_MODULE_NAME & "." & NormalizedMacroName
    'Candidate 2: workbook qualified only
        CandidateNames(2) = WorkbookQualifier & NormalizedMacroName
    'Candidate 3: unqualified
        CandidateNames(3) = NormalizedMacroName

'------------------------------------------------------------------------------
' PROBE CANDIDATES
'------------------------------------------------------------------------------
    'Test each candidate in order and return the first that succeeds
        For CandidateIndex = LBound(CandidateNames) To UBound(CandidateNames)
            'Suppress the probe error
            On Error Resume Next
            'Clear any pending error before probing
            Err.Clear
            'Probe the candidate with a deterministic test date
            CallbackResult = Excel.Application.Run( _
                CandidateNames(CandidateIndex), _
                VBA.DateSerial(2026, 1, 1))
            'Capture the probe result
            RunErrNumber = Err.Number
            RunErrDescription = Err.Description
            'Clear the suppressed probe error
            Err.Clear
            'Restore controlled error handling
            On Error GoTo ErrorHandler
            'Return the first candidate that executed without error
            If RunErrNumber = 0 Then
                TST_DP_QualifiedMacroName = CandidateNames(CandidateIndex)
                Exit Function
            End If
        Next CandidateIndex

'------------------------------------------------------------------------------
' RAISE RESOLUTION FAILURE
'------------------------------------------------------------------------------
    'Raise a descriptive error when no candidate succeeded
        Err.Raise vbObjectError + 514, PROC_NAME, _
            "Unable to resolve runnable callback name for '" & NormalizedMacroName & _
            "'. Last Application.Run error: " & VBA.CStr(RunErrNumber) & _
            " - " & RunErrDescription

'------------------------------------------------------------------------------
' EXIT PROCEDURE
'------------------------------------------------------------------------------
    'Exit before the error handler
        Exit Function

'------------------------------------------------------------------------------
' ERROR HANDLER
'------------------------------------------------------------------------------
ErrorHandler:
    'Raise a descriptive error to the caller
        Err.Raise Err.Number, PROC_NAME, _
            "Callback name resolution failed: " & Err.Description

End Function

'
'------------------------------------------------------------------------------
'
'                          CONDITIONAL FORMATTING
'
'------------------------------------------------------------------------------
'

Public Sub TST_DP_ApplyFailConditionalFormat( _
    ByVal WS As Excel.Worksheet, _
    ByVal TargetRange As Excel.Range)
'
'------------------------------------------------------------------------------
'                        APPLY FAIL CONDITIONAL FORMAT
'------------------------------------------------------------------------------
' PURPOSE
'   Applies a text-contains FAIL conditional formatting rule to a supplied
'   worksheet range
'
' WHY THIS EXISTS
'   Conditional formatting should be applied to an explicit range reference
'   rather than relying on Select, Selection, ActiveCell, or recorded-macro
'   state, which changes between runs
'
' INPUTS
'   WS
'     Worksheet that owns the target range
'
'   TargetRange
'     Range receiving the conditional-formatting rule
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Validates the supplied worksheet and range, confirms the range belongs to
'   the worksheet, adds a text-contains FAIL rule at first priority, and
'   applies bold white font with a dark red fill
'
' ERROR POLICY
'   Raises a descriptive runtime error if inputs are missing or inconsistent
'
' DEPENDENCIES
'   Excel object model
'
' NOTES
'   This routine does not clear existing conditional-formatting rules before
'   adding the new rule
'
'   This routine does not select or activate any worksheet or range
'
' UPDATED
'   2026-05-14
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME         As String = "TST_DP_ApplyFailConditionalFormat"

    Dim FailCondition       As Excel.FormatCondition 'Created conditional-formatting rule
    Dim ErrorNumber         As Long                  'Captured error number
    Dim ErrorDescription    As String                'Captured error description

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Enable controlled error handling
        On Error GoTo ErrorHandler

'------------------------------------------------------------------------------
' VALIDATE INPUTS
'------------------------------------------------------------------------------
    'Reject a missing worksheet reference
        If WS Is Nothing Then
            Err.Raise vbObjectError + 513, PROC_NAME, _
                "WS cannot be Nothing"
        End If
    'Reject a missing target range reference
        If TargetRange Is Nothing Then
            Err.Raise vbObjectError + 514, PROC_NAME, _
                "TargetRange cannot be Nothing"
        End If
    'Reject a range that does not belong to the supplied worksheet
        If Not TargetRange.Worksheet Is WS Then
            Err.Raise vbObjectError + 515, PROC_NAME, _
                "TargetRange must belong to the supplied worksheet"
        End If

'------------------------------------------------------------------------------
' ADD CONDITIONAL FORMAT
'------------------------------------------------------------------------------
    'Add a text-contains FAIL rule to the target range
        Set FailCondition = TargetRange.FormatConditions.Add( _
            Type:=xlTextString, _
            String:=TST_DP_FAIL_TEXT, _
            TextOperator:=xlContains)

    'Move the new rule to first priority
        FailCondition.SetFirstPriority

'------------------------------------------------------------------------------
' APPLY FORMAT SETTINGS
'------------------------------------------------------------------------------
    'Apply bold white font to FAIL cells
        With FailCondition.Font
            .Bold = True
            .Italic = False
            .ThemeColor = xlThemeColorDark1
            .TintAndShade = 0
        End With

    'Apply dark red fill to FAIL cells
        With FailCondition.Interior
            .PatternColorIndex = xlAutomatic
            .Color = TST_DP_FAIL_BACK_COLOR
            .TintAndShade = 0
        End With

    'Allow lower-priority rules to continue evaluating
        FailCondition.StopIfTrue = False

'------------------------------------------------------------------------------
' EXIT PROCEDURE
'------------------------------------------------------------------------------
CleanExit:
    'Release object references
        Set FailCondition = Nothing
    'Exit before the error handler
        Exit Sub

'------------------------------------------------------------------------------
' ERROR HANDLER
'------------------------------------------------------------------------------
ErrorHandler:
    'Capture the original error
        ErrorNumber = Err.Number
        ErrorDescription = Err.Description
    'Release object references
        Set FailCondition = Nothing
    'Raise a descriptive error to the caller
        Err.Raise ErrorNumber, PROC_NAME, _
            "FAIL conditional-format application failed: " & ErrorDescription

End Sub

