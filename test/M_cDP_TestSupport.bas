Attribute VB_Name = "M_cDP_TestSupport"

Option Explicit
Option Private Module

'
'-------------------------------------------------------------------------------
' MODULE: M_cDP_TestSupport
'-------------------------------------------------------------------------------
' PURPOSE
'   Runs the regression run engine and holds the code the suite modules share
'
' WHY THIS EXISTS
'   The run engine, the suite registry, result recording, cleanup
'   verification, and the shared assertion, worksheet, state and shape helpers
'   form one contract that every suite module uses. Keeping them in one module
'   keeps the run state Private to the code that owns it (#61)
'
' INPUTS
'   None at module level
'
' RETURNS
'   Nothing at module level
'
' BEHAVIOR
'   TST_DP_RunPack sets up a run for an entry point of M_cDP_Test.
'   TST_DP_RunAllInternal captures DatePicker and Application state, prepares
'   the result and scratch sheets, dispatches the registered suites through
'   TST_DP_DispatchSuites and TST_DP_RunSuiteSafe, verifies cleanup, writes the
'   summary, and restores the captured state
'
'   Holds the HarnessSelfCheck suite, which tests the run-state, preflight and
'   error-scope logic of this module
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
'   M_cDP_Test
'     entry points, and the callbacks TST_DP_QualifiedMacroName names
'   The suite modules M_cDP_TestSettings, M_cDP_TestUI, M_cDP_TestWriteBack,
'   M_cDP_TestRuntime, M_cDP_TestIntegrations, M_cDP_TestWindow,
'   M_cDP_TestCoexistence and M_cDP_TestModalPick
'   demo/test/M_DEMO_TEST.bas, by name through Application.Run only
'   M_DatePicker
'   M_DP_Core
'   M_DP_Registry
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
'   Excel object model
'
' NOTES
'   Option Private Module keeps these procedures out of the Alt+F8 macro list
'   and out of other VBA projects. A procedure is Public only where another
'   harness module, or demo/test/M_DEMO_TEST.bas, calls it
'
'   Run state that crosses modules is Public with the g prefix:
'   gTST_DP_HostWorkbook and gTST_DP_ScratchSheet, which the suites work in,
'   gTST_DP_CurrentSuite, which each suite sets to its own name, and
'   gTST_DP_CleanupFails, which a suite's own cleanup can add to. Every other
'   counter and the run state are Private to this module
'
'   tools/assemble_release.py counts the TST_DP_RegisterSuite lines of
'   TST_DP_SuiteRegistry, and tools/test_certify_excel.py reads the summary
'   cells TST_DP_WriteSummary writes. Keep both in this module
'
' UPDATED
'   2027-01-04
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' PRIVATE TYPES
'-------------------------------------------------------------------------------
    Private Type TRegDPSettingsSnapshot
        ShowRightClick              As Boolean  'Right-click feature setting
        ShowGridIcon                As Boolean  'Grid-icon feature setting
        OpenOnDoubleClick           As Boolean  'Double-click feature setting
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

'-------------------------------------------------------------------------------
' WINDOWS API DECLARATIONS
'-------------------------------------------------------------------------------
    'The harness reads and writes the provider registry itself. A check that used
    'the production module for it would test that module with its own answer
    #If Mac Then
    #Else
        #If VBA7 Then
            Private Declare PtrSafe Function TST_DP_SetEnvironmentVariable Lib "kernel32" Alias "SetEnvironmentVariableW" ( _
                ByVal lpName As LongPtr, _
                ByVal lpValue As LongPtr) As Long

            Private Declare PtrSafe Function TST_DP_GetEnvironmentVariable Lib "kernel32" Alias "GetEnvironmentVariableW" ( _
                ByVal lpName As LongPtr, _
                ByVal lpBuffer As LongPtr, _
                ByVal nSize As Long) As Long
        #Else
            Private Declare Function TST_DP_SetEnvironmentVariable Lib "kernel32" Alias "SetEnvironmentVariableW" ( _
                ByVal lpName As Long, _
                ByVal lpValue As Long) As Long

            Private Declare Function TST_DP_GetEnvironmentVariable Lib "kernel32" Alias "GetEnvironmentVariableW" ( _
                ByVal lpName As Long, _
                ByVal lpBuffer As Long, _
                ByVal nSize As Long) As Long
        #End If
    #End If

'-------------------------------------------------------------------------------
' PRIVATE CONSTANTS
'-------------------------------------------------------------------------------
    Private Const TST_DP_RESULT_SHEET_NAME  As String = "TST_DP_RESULTS"        'Regression result worksheet name
    Private Const TST_DP_SCRATCH_SHEET_NAME As String = "TST_DP_SCRATCH"        'Regression scratch worksheet name
    Private Const TST_DP_PASS_TEXT          As String = "PASS"                  'Passed test marker
    Private Const TST_DP_INFO_TEXT          As String = "INFO"                  'Information marker

    '-----------------------------RUN STATES-----------------------------------
    'A run reports one of these. PASS is the only state that means the run both
    'completed and left the environment as it found it
    Private Const TST_DP_STATE_PASS         As String = "PASS"                  'All assertions passed and cleanup verified
    Private Const TST_DP_STATE_FAIL         As String = "FAIL"                  'One or more assertions failed
    Private Const TST_DP_STATE_FAIL_CLEANUP As String = "FAIL_CLEANUP"          'Assertions passed but cleanup did not complete
    Private Const TST_DP_STATE_INCOMPLETE   As String = "INCOMPLETE_SKIPPED"    'A dispatched suite did not complete
    Private Const TST_DP_STATE_DIRTY_START  As String = "FAIL_DIRTY_START"      'The run began in an environment a previous run left behind
    Private Const TST_DP_MODULE_NAME        As String = "M_cDP_Test"            'Runner module that holds the callbacks

    'Provider registry, duplicated from M_DP_Registry where it is Private
    Private Const TST_DP_REGISTRY_VARIABLE  As String = "VBA_DATETIMEPICKER_RUNTIME_REGISTRY"           'Environment variable of the Excel process
    Private Const TST_DP_LEASE_BAR_NAME     As String = "__VBA_DATETIMEPICKER_RUNTIME_PROVIDER_LEASE__" 'Lease command bar of earlier releases
    Private Const TST_DP_OTHER_HOST         As String = "DatePicker_Second_Copy.xlsm"                   'Workbook name of the simulated second copy

    'Demo test package, reached only by name so this module compiles without demo/ (#35)
    Private Const TST_DP_DEMO_TEST_PROBE    As String = "DEMO_TST_IsInstalled"  'Answers True when demo/test/M_DEMO_TEST.bas is imported
    Private Const TST_DP_DEMO_TEST_RUNNER   As String = "DEMO_TST_RunSuite"     'Runs one demo suite by name

    'Result sheet layout
    Private Const TST_DP_RESULT_FIRST_ROW   As Long = 5                                             'First result data row on the result sheet
    Private Const TST_DP_STATUS_BAR_TEXT    As String = "Running DatePicker regression tests..."    'Status bar text the run displays
    Private Const TST_DP_ERRSCOPE_NUMBER    As Long = vbObjectError + 3232                          'Error number raised by the error-scope probes
    Private Const TST_DP_COL_SEQ            As Long = 3                                             'Result sequence number column index
    Private Const TST_DP_COL_TIMESTAMP      As Long = 4                                             'Result timestamp column index
    Private Const TST_DP_COL_RESULT         As Long = 5                                             'Result marker column index
    Private Const TST_DP_COL_SUITE          As Long = 6                                             'Suite name column index
    Private Const TST_DP_COL_TEST           As Long = 7                                             'Test name column index
    Private Const TST_DP_COL_DETAILS        As Long = 8                                             'Details column index
    Private Const TST_DP_COL_SUMMARY_LABEL  As Long = 10                                            'Summary label column index
    Private Const TST_DP_COL_SUMMARY_VALUE  As Long = 11                                            'Summary value column index

    'Result sheet title bands
    Private Const TST_DP_RESULT_TITLE       As String = "DATE PICKER"   'Result sheet title text
    Private Const TST_DP_RESULT_SUBTITLE    As String = "Test Sheet"    'Result sheet subtitle text
    Private Const TST_DP_TITLE_FILL         As Long = 0                 'Black - title band fill
    Private Const TST_DP_TITLE_FONT         As Long = &HC0FF&           'Amber, RGB(255, 192, 0) - title text
    Private Const TST_DP_SUBTITLE_FILL      As Long = 6568980           'Dark blue - subtitle band fill
    Private Const TST_DP_SUBTITLE_FONT      As Long = &HFFFFFF          'White - subtitle text

    'Conditional formatting
    Private Const TST_DP_FAIL_BACK_COLOR    As Long = 192                       'FAIL cell background color

    'Suite kinds in the registry (#61)
    Private Const TST_DP_SUITE_CORE         As Long = 1     'Core suite, dispatched by every full pack
    Private Const TST_DP_SUITE_DEMO         As Long = 2     'Demo suite, dispatched when demo/test/M_DEMO_TEST.bas is imported
    Private Const TST_DP_SUITE_UISMOKE      As Long = 3     'UI smoke suite, dispatched by the UI-smoke pack or when named

'-------------------------------------------------------------------------------
' PUBLIC CONSTANTS
'-------------------------------------------------------------------------------
    Public Const TST_DP_FAIL_TEXT           As String = "FAIL"                  'Failed test marker

'-------------------------------------------------------------------------------
' PUBLIC STATE
'-------------------------------------------------------------------------------
    Public gTST_DP_ScratchSheet         As Excel.Worksheet  'Scratch worksheet used by the current run
    Public gTST_DP_HostWorkbook         As Excel.Workbook   'Workbook receiving test sheets
    Public gTST_DP_CurrentSuite         As String           'Suite name currently being executed
    Public gTST_DP_CleanupFails         As Long             'Cleanup steps that did not complete in the current run

'-------------------------------------------------------------------------------
' PRIVATE STATE
'-------------------------------------------------------------------------------
    Private mTST_DP_ResultSheet         As Excel.Worksheet  'Result worksheet used by the current run
    Private mTST_DP_NextResultRow       As Long             'Next available result row on the result sheet
    Private mTST_DP_RunCount            As Long             'Total assertions executed in the current run
    Private mTST_DP_PassCount           As Long             'Total assertions passed in the current run
    Private mTST_DP_FailCount           As Long             'Total assertions failed in the current run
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
    Private mTST_DP_CleanupDetail       As String           'First cleanup failure detail in the current run
    Private mTST_DP_SuitesDispatched    As Long             'Suites dispatched in the current run
    Private mTST_DP_SuitesCompleted     As Long             'Suites that returned without escaping


'
'-------------------------------------------------------------------------------
'
'                                   RUN ENTRY
'
'-------------------------------------------------------------------------------
'

Public Sub TST_DP_RunPack( _
    ByVal IncludeUISmoke As Boolean, _
    ByVal IsSelectiveRun As Boolean, _
    ByVal SuiteSelection As String, _
    ByVal EntryPointName As String)
'
'-------------------------------------------------------------------------------
'                            RUN ONE REGRESSION RUN
'-------------------------------------------------------------------------------
' PURPOSE
'   Sets up, runs and tears down one regression run for a runner entry point
'
' WHY THIS EXISTS
'   The entry points of M_cDP_Test differ only in what they select. One setup
'   path keeps preflight, the result sheet build and the setup-failure report
'   identical for all of them
'
' INPUTS
'   IncludeUISmoke
'     True to include UISmoke in a full pack
'   IsSelectiveRun
'     True to run only the suites SuiteSelection names
'   SuiteSelection
'     Comma-separated suite names of a selective run; ignored otherwise
'   EntryPointName
'     Name of the calling entry point, used in the setup-failure report
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Resets the harness state, resolves the host workbook, runs preflight, and
'   stops with a dirty-start report when a previous run left the environment
'   behind. Otherwise builds the result sheet and hands over to
'   TST_DP_RunAllInternal
'
' ERROR POLICY
'   A setup failure is reported with the workbook conditions behind it and is
'   not re-raised. Errors after setup are handled by TST_DP_RunAllInternal,
'   which re-raises a fatal error after cleanup
'
' DEPENDENCIES
'   TST_DP_ResetHarnessState
'   TST_DP_GetHostWorkbook
'   TST_DP_Preflight
'   TST_DP_ReportDirtyStart
'   TST_DP_BuildResultSheet
'   TST_DP_RunAllInternal
'   TST_DP_ReportSetupFailure
'
' NOTES
'   Preflight runs before the result sheet template is built, because building
'   it over a previous run's leftovers is one of the ways an aborted predecessor
'   presents
'
'   Before #61 each entry point carried this setup itself
'
' Author: Daniele Penza
' Updated: 2026-12-08
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME     As String = "M_cDP_TestSupport.TST_DP_RunPack"  'Current procedure name

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
    'Report a setup failure with the conditions that caused it, rather than
    'surfacing a bare 1004 from a workbook that cannot accept a worksheet
        On Error GoTo SetupFailed
    'Reset module-level counters and object references before the run
        TST_DP_ResetHarnessState

'-------------------------------------------------------------------------------
' PREPARE HOST
'-------------------------------------------------------------------------------
    'Resolve the workbook that will receive the result and scratch sheets
        Set gTST_DP_HostWorkbook = TST_DP_GetHostWorkbook()
    'Decide whether the environment is clean before anything in this run changes it
        TST_DP_Preflight
    'Stop before touching the workbook when the environment is not this run's to use
        If mTST_DP_DirtyStart Then
            TST_DP_ReportDirtyStart
            Exit Sub
        End If
    'Build the result sheet in the host workbook, which is not ThisWorkbook when
    'the component runs as an .xlam
        TST_DP_BuildResultSheet gTST_DP_HostWorkbook

'-------------------------------------------------------------------------------
' RUN
'-------------------------------------------------------------------------------
    'Restore normal error handling before the run takes over
        On Error GoTo 0
    'Run the selected suites
        TST_DP_RunAllInternal IncludeUISmoke, IsSelectiveRun, SuiteSelection

'-------------------------------------------------------------------------------
' EXIT PROCEDURE
'-------------------------------------------------------------------------------
    'Exit before the setup handler
        Exit Sub

'-------------------------------------------------------------------------------
' ERROR HANDLER
'-------------------------------------------------------------------------------
SetupFailed:
    'Report what failed and the workbook conditions behind it
        TST_DP_ReportSetupFailure EntryPointName

End Sub

Public Sub TST_DP_PrintEnvironment()

'
'-------------------------------------------------------------------------------
'                        PRINT HOST WORKBOOK CONDITIONS
'-------------------------------------------------------------------------------
' PURPOSE
'   Prints the host workbook conditions that decide whether the harness can set
'   itself up
'
' WHY THIS EXISTS
'   TST_DP_ReportEnvironment of M_cDP_Test is the operator's entry point; the
'   host reference it needs is harness state, which lives in this module
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Resolves the host exactly as a run does, prints its description, then
'   releases the host reference. It writes nothing to the workbook
'
' ERROR POLICY
'   Never raises. Diagnostic errors are suppressed and cleared
'
' DEPENDENCIES
'   TST_DP_GetHostWorkbook
'   TST_DP_DescribeHostWorkbook
'
' NOTES
'   None
'
' Author: Daniele Penza
' Updated: 2026-12-08
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' REPORT
'-------------------------------------------------------------------------------
    'Never let a diagnostic raise
        On Error Resume Next
    'Resolve the host exactly as a run would
        Set gTST_DP_HostWorkbook = TST_DP_GetHostWorkbook()
    'Print the conditions that block Worksheets.Add
        Debug.Print "TST_DP | Environment | " & TST_DP_DescribeHostWorkbook()
    'Release the reference so the probe leaves nothing behind
        Set gTST_DP_HostWorkbook = Nothing
    'Clear any suppressed diagnostic error
        Err.Clear

End Sub

'
'-------------------------------------------------------------------------------
'
'                                   RUN SETUP
'
'-------------------------------------------------------------------------------
'

Private Sub TST_DP_Preflight()

'
'-------------------------------------------------------------------------------
'                               HARNESS PREFLIGHT
'-------------------------------------------------------------------------------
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
'   gTST_DP_HostWorkbook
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
' Author: Daniele Penza
' Updated: 2026-08-22
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME     As String = "M_cDP_TestSupport.TST_DP_Preflight"    'Current procedure name

    Dim Detail          As String       'Accumulated evidence description

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
    'Preflight must never break a run before it starts
        On Error GoTo PreflightUnreadable
    'Assume a clean start until evidence says otherwise
        mTST_DP_DirtyStart = False
        mTST_DP_DirtyDetail = VBA.vbNullString

'-------------------------------------------------------------------------------
' EVIDENCE: MODULE STATE
'-------------------------------------------------------------------------------
    'A run that set the flag and never cleared it did not reach teardown
        If mTST_DP_RunInProgress Then
            Detail = "the previous run did not complete teardown"
        End If

'-------------------------------------------------------------------------------
' EVIDENCE: LEFTOVER WORKSHEET
'-------------------------------------------------------------------------------
    'The scratch sheet is deleted during teardown, so its presence outlives a
    'project reset that would have cleared the flag above
        If Not gTST_DP_HostWorkbook Is Nothing Then
            If TST_DP_SheetExists(gTST_DP_HostWorkbook, TST_DP_SCRATCH_SHEET_NAME) Then
                If VBA.LenB(Detail) = 0 Then
                    Detail = "worksheet " & TST_DP_SCRATCH_SHEET_NAME & " was left behind"
                Else
                    Detail = Detail & ", and worksheet " & TST_DP_SCRATCH_SHEET_NAME & _
                        " was left behind"
                End If
            End If
        End If

'-------------------------------------------------------------------------------
' RESOLVE PREFLIGHT
'-------------------------------------------------------------------------------
    'Record the verdict for the run to report once it can write results
        If VBA.LenB(Detail) > 0 Then
            mTST_DP_DirtyStart = True
            mTST_DP_DirtyDetail = "Dirty start: " & Detail & _
                ". Results describe an environment this run did not establish."
        End If

'-------------------------------------------------------------------------------
' EXIT PROCEDURE
'-------------------------------------------------------------------------------
    'Exit after a completed preflight
        Exit Sub

'-------------------------------------------------------------------------------
' ERROR HANDLER
'-------------------------------------------------------------------------------
PreflightUnreadable:
    'An environment that cannot be inspected is not known to be clean
        mTST_DP_DirtyStart = True
        mTST_DP_DirtyDetail = "Dirty start: the pre-run environment could not be " & _
            "inspected (error " & VBA.CStr(Err.Number) & " - " & Err.Description & ")."
        Err.Clear

End Sub

Private Sub TST_DP_ReportSetupFailure(ByVal EntryPoint As String)

'
'-------------------------------------------------------------------------------
'                             REPORT SETUP FAILURE
'-------------------------------------------------------------------------------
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
' Author: Daniele Penza
' Updated: 2026-09-18
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME         As String = "M_cDP_TestSupport.TST_DP_ReportSetupFailure"   'Current procedure name

    Dim ErrorNumber         As Long         'Captured error number
    Dim ErrorDescription    As String       'Captured error description

'-------------------------------------------------------------------------------
' REPORT
'-------------------------------------------------------------------------------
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

Private Sub TST_DP_ReportDirtyStart()

'
'-------------------------------------------------------------------------------
'                              REPORT DIRTY START
'-------------------------------------------------------------------------------
' PURPOSE
'   Reports a refused run without writing anything to the workbook.
'
' WHY THIS EXISTS
'   The result sheet cannot be used here. Building it is a mutation, and a run
'   that has just decided the environment is not its own must not mutate it.
'   Building that template over a previous run's leftovers is the failure this
'   whole path exists to prevent.
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   In order:
'     - Prints the dirty-start state and mTST_DP_DirtyDetail to the Immediate
'       window
'     - Prints the host workbook description from TST_DP_DescribeHostWorkbook
'     - Shows a message box that asks the operator to restart Excel, delete any
'       leftover scratch worksheet and run again
'
' ERROR POLICY
'   Never raises. Reporting errors are suppressed and cleared
'
' DEPENDENCIES
'   TST_DP_DescribeHostWorkbook, mTST_DP_DirtyDetail, TST_DP_STATE_DIRTY_START,
'   TST_DP_SCRATCH_SHEET_NAME
'
' NOTES
'   Called by TST_DP_RunPack when TST_DP_Preflight has set mTST_DP_DirtyStart.
'   TST_DP_RunPack exits right after it. The message box waits for the operator
'
' Author: Daniele Penza
' Updated: 2026-09-18
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' REPORT AND REFUSE
'-------------------------------------------------------------------------------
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
'-------------------------------------------------------------------------------
'                            DESCRIBE HOST WORKBOOK
'-------------------------------------------------------------------------------
' PURPOSE
'   Describes the host workbook conditions that can stop a worksheet being
'   added
'
' WHY THIS EXISTS
'   So a setup failure names its cause instead of surfacing a bare 1004
'
' INPUTS
'   None. Reads gTST_DP_HostWorkbook and the scratch-sheet Add counters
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
' Author: Daniele Penza
' Updated: 2026-09-18
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME     As String = "M_cDP_TestSupport.TST_DP_DescribeHostWorkbook" 'Current procedure name

    Dim Description     As String       'Accumulated description

'-------------------------------------------------------------------------------
' DESCRIBE
'-------------------------------------------------------------------------------
    'Never let a diagnostic raise
        On Error Resume Next
    'Set safe default result
        TST_DP_DescribeHostWorkbook = "host workbook could not be described"
    'Report when no host workbook was resolved at all
        If gTST_DP_HostWorkbook Is Nothing Then
            TST_DP_DescribeHostWorkbook = "no host workbook was resolved"
            Err.Clear
            Exit Function
        End If
    'Name the workbook and the conditions that block Worksheets.Add
        Description = "Host=" & gTST_DP_HostWorkbook.Name & _
            "; IsAddin=" & VBA.CStr(gTST_DP_HostWorkbook.IsAddin) & _
            "; ProtectStructure=" & VBA.CStr(gTST_DP_HostWorkbook.ProtectStructure) & _
            "; ReadOnly=" & VBA.CStr(gTST_DP_HostWorkbook.ReadOnly) & _
            "; Worksheets=" & VBA.CStr(gTST_DP_HostWorkbook.Worksheets.Count) & _
            "; Sheets=" & VBA.CStr(gTST_DP_HostWorkbook.Sheets.Count) & _
            "; " & TST_DP_RESULT_SHEET_NAME & " exists=" & _
            VBA.CStr(TST_DP_SheetExists(gTST_DP_HostWorkbook, TST_DP_RESULT_SHEET_NAME)) & _
            "; " & TST_DP_SCRATCH_SHEET_NAME & " exists=" & _
            VBA.CStr(TST_DP_SheetExists(gTST_DP_HostWorkbook, TST_DP_SCRATCH_SHEET_NAME)) & _
            "; WorksheetsBeforeAdd=" & VBA.CStr(mTST_DP_ScratchAddBefore) & _
            "; WorksheetsAfterAdd=" & VBA.CStr(mTST_DP_ScratchAddAfter) & _
            "; ScratchCleanup=" & _
            VBA.IIf(VBA.LenB(mTST_DP_ScratchAddOrphan) = 0, "none", mTST_DP_ScratchAddOrphan)
    'Return the description
        TST_DP_DescribeHostWorkbook = Description
    'Clear any suppressed diagnostic error
        Err.Clear

End Function

Public Function TST_DP_SheetExists( _
    ByVal Book As Excel.Workbook, _
    ByVal SheetName As String) As Boolean
'
'-------------------------------------------------------------------------------
'                                 SHEET EXISTS
'-------------------------------------------------------------------------------
' PURPOSE
'   Reports whether a worksheet of the given name exists in the workbook,
'   without creating it and without raising when it does not.
'
' WHY THIS EXISTS
'   Preflight and the grid-icon suites must look for a leftover worksheet
'   without the lookup itself raising or changing the workbook
'
' INPUTS
'   Book
'     Workbook to search
'
'   SheetName
'     Worksheet name to look for
'
' RETURNS
'   True when Book.Worksheets(SheetName) resolves; False otherwise, including
'   when the lookup raises
'
' BEHAVIOR
'   Resolves the worksheet by name with errors suppressed and reports whether
'   a reference came back
'
' ERROR POLICY
'   Never raises. Lookup errors are suppressed and cleared
'
' DEPENDENCIES
'   Excel object model
'
' NOTES
'   None
'
' Author: Daniele Penza
' Updated: 2026-09-18
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME     As String = "M_cDP_TestSupport.TST_DP_SheetExists"  'Current procedure name

    Dim WS              As Excel.Worksheet  'Resolved worksheet

'-------------------------------------------------------------------------------
' RESOLVE SHEET
'-------------------------------------------------------------------------------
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

'
'-------------------------------------------------------------------------------
'
'                               RUN ORCHESTRATION
'
'-------------------------------------------------------------------------------
'

Private Sub TST_DP_RunAllInternal( _
    ByVal IncludeUISmoke As Boolean, _
    ByVal IsSelectiveRun As Boolean, _
    ByVal SuiteSelection As String)
'
'-------------------------------------------------------------------------------
'                               RUN ALL INTERNAL
'-------------------------------------------------------------------------------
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
'     True to include the UF_DatePicker open / close smoke suite in a full
'     pack; False to run only non-disruptive suites
'
'   IsSelectiveRun
'     True to run only the suites SuiteSelection names
'
'   SuiteSelection
'     Comma-separated suite names of a selective run; ignored otherwise
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Captures DatePicker settings and Excel Application state, prepares the
'   result and scratch worksheets, runs the suites the run includes through
'   TST_DP_DispatchSuites, writes the run summary, and restores all captured state on exit
'
' ERROR POLICY
'   Records fatal harness failures, attempts cleanup in CleanExit, then
'   re-raises the original error to the caller
'
' DEPENDENCIES
'   TST_DP_DispatchSuites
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
'   DemoFastMode and DemoBuilder run only when demo/test/M_DEMO_TEST.bas is
'   imported. Without it the run records an INFO row and dispatches two suites
'   fewer
'
'   The suites and their order come from TST_DP_SuiteRegistry (#61)
'
' Author: Daniele Penza
' Updated: 2026-12-08
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME         As String = "M_cDP_TestSupport.TST_DP_RunAllInternal" 'Current procedure name

    Dim SettingsSnapshot    As TRegDPSettingsSnapshot               'DatePicker state snapshot
    Dim AppSnapshot         As TRegDPApplicationSnapshot            'Excel Application state snapshot
    Dim FatalNumber         As Long                                 'Fatal error number
    Dim FatalDescription    As String                               'Fatal error description
    Dim HasFatalError       As Boolean                              'True when a fatal error must be re-raised
    Dim HandlerStep         As String                               'Current setup step for diagnostics

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
    'Enable controlled fatal handling
        On Error GoTo FatalHandler
    'Track the current setup step so a fatal names where it happened
        HandlerStep = "Initialize"
    'Mark the run as in progress until teardown completes
        mTST_DP_RunInProgress = True
    'Reset the per-run cleanup and suite counters
        gTST_DP_CleanupFails = 0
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

'-------------------------------------------------------------------------------
' PREPARE ISOLATED RUN STATE
'-------------------------------------------------------------------------------
    'Prepare the Excel Application state for the regression run
        HandlerStep = "Prepare Application for run"
        TST_DP_PrepareApplicationForRun
    'Reset transient DatePicker UI artifacts before testing
        HandlerStep = "Reset DatePicker artifacts"
        TST_DP_ResetDatePickerArtifacts
    'Prepare the result worksheet
        HandlerStep = "Prepare result sheet"
        TST_DP_PrepareResultSheet gTST_DP_HostWorkbook
    'Prepare the scratch worksheet
        HandlerStep = "Prepare scratch sheet"
        TST_DP_PrepareScratchSheet gTST_DP_HostWorkbook
    'Record the run header, naming the selection of a selective run
        If IsSelectiveRun Then
            TST_DP_RecordInfo "Harness", "Start", _
                "IncludeUISmoke=" & VBA.CStr(IncludeUISmoke) & "; Suites=" & SuiteSelection
        Else
            TST_DP_RecordInfo "Harness", "Start", _
                "IncludeUISmoke=" & VBA.CStr(IncludeUISmoke)
        End If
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

'-------------------------------------------------------------------------------
' RUN SUITES
'-------------------------------------------------------------------------------
    'Skip every suite when the run did not start clean. A dirty run tears down and
    'reports, but it never executes tests it could not interpret
        If mTST_DP_DirtyStart Then GoTo CleanExit
    'Dispatch the registered suites this run includes, in registration order
        TST_DP_DispatchSuites IncludeUISmoke, IsSelectiveRun, SuiteSelection

'-------------------------------------------------------------------------------
' APPLY CONDITIONAL FORMATTING
'-------------------------------------------------------------------------------
    'Apply FAIL conditional formatting to the result column
        If Not mTST_DP_ResultSheet Is Nothing Then
            TST_DP_ApplyFailConditionalFormat _
                mTST_DP_ResultSheet, _
                mTST_DP_ResultSheet.Range( _
                    mTST_DP_ResultSheet.Cells(TST_DP_RESULT_FIRST_ROW, TST_DP_COL_RESULT), _
                    mTST_DP_ResultSheet.Cells(1000, TST_DP_COL_RESULT))
        End If

'-------------------------------------------------------------------------------
' EXIT PROCEDURE
'-------------------------------------------------------------------------------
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
        Set gTST_DP_ScratchSheet = Nothing
        Set mTST_DP_ResultSheet = Nothing
        Set gTST_DP_HostWorkbook = Nothing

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

'-------------------------------------------------------------------------------
' ERROR HANDLER
'-------------------------------------------------------------------------------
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
'-------------------------------------------------------------------------------
'                              RESET HARNESS STATE
'-------------------------------------------------------------------------------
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
' Author: Daniele Penza
' Updated: 2026-05-14
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' RESET COUNTERS
'-------------------------------------------------------------------------------
    'Reset the total assertion counter
        mTST_DP_RunCount = 0
    'Reset the passed assertion counter
        mTST_DP_PassCount = 0
    'Reset the failed assertion counter
        mTST_DP_FailCount = 0
    'Reset the result row pointer to the first data row
        mTST_DP_NextResultRow = TST_DP_RESULT_FIRST_ROW
    'Reset the current suite name
        gTST_DP_CurrentSuite = vbNullString

'-------------------------------------------------------------------------------
' RESET REFERENCES
'-------------------------------------------------------------------------------
    'Clear the result sheet reference
        Set mTST_DP_ResultSheet = Nothing
    'Clear the scratch sheet reference
        Set gTST_DP_ScratchSheet = Nothing
    'Clear the host workbook reference
        Set gTST_DP_HostWorkbook = Nothing

End Sub

'
'-------------------------------------------------------------------------------
'
'                                SUITE REGISTRY
'
'-------------------------------------------------------------------------------
'

Private Function TST_DP_SuiteRegistry() As Collection

'
'-------------------------------------------------------------------------------
'                          LIST THE REGRESSION SUITES
'-------------------------------------------------------------------------------
' PURPOSE
'   Lists every regression suite with its kind, in dispatch order
'
' WHY THIS EXISTS
'   A full pack, the UI-smoke pack and a selective run all read the suite list
'   from here, so what a run dispatches is decided in one place.
'   tools/assemble_release.py counts these registrations to know how many
'   suites each certification pack must dispatch, and tools/check_source.py
'   checks that every registered name has a dispatch case
'
' INPUTS
'   None
'
' RETURNS
'   A new Collection of two-item arrays: the suite name and its kind, one of
'   TST_DP_SUITE_CORE, TST_DP_SUITE_DEMO and TST_DP_SUITE_UISMOKE
'
' BEHAVIOR
'   Registers the suites in the order a full run dispatches them
'
' ERROR POLICY
'   None
'
' DEPENDENCIES
'   TST_DP_RegisterSuite
'
' NOTES
'   Keep one TST_DP_RegisterSuite call per line with the name as a literal: the
'   tools read these lines as text
'
'   The standard pack dispatches the core and demo suites; the UI-smoke pack
'   also dispatches UISmoke. Without demo/test/M_DEMO_TEST.bas the demo suites
'   are skipped and the run records why
'
' Author: Daniele Penza
' Updated: 2027-01-04
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME     As String = "M_cDP_TestSupport.TST_DP_SuiteRegistry"    'Current procedure name

    Dim Registry        As Collection   'Registered suites in dispatch order

'-------------------------------------------------------------------------------
' CREATE REGISTRY
'-------------------------------------------------------------------------------
    'Start an empty registry
        Set Registry = New Collection

'-------------------------------------------------------------------------------
' REGISTER SUITES
'-------------------------------------------------------------------------------
    'Register environment and manager smoke checks
        TST_DP_RegisterSuite Registry, "Environment", TST_DP_SUITE_CORE
    'Register settings and persisted-state checks
        TST_DP_RegisterSuite Registry, "Settings", TST_DP_SUITE_CORE
    'Register the settings namespace isolation suite
        TST_DP_RegisterSuite Registry, "SettingsNamespace", TST_DP_SUITE_CORE
    'Register settings-panel save resolution checks
        TST_DP_RegisterSuite Registry, "SettingsSaveResolution", TST_DP_SUITE_CORE
    'Register date-selection policy checks
        TST_DP_RegisterSuite Registry, "DatePolicy", TST_DP_SUITE_CORE
    'Register holiday callback dispatch and fail-safe checks
        TST_DP_RegisterSuite Registry, "HolidayPolicy", TST_DP_SUITE_CORE
    'Register month, date and weekday caption helper checks
        TST_DP_RegisterSuite Registry, "Captions", TST_DP_SUITE_CORE
    'Register calendar-grid date and day-cell state checks
        TST_DP_RegisterSuite Registry, "DateGrid", TST_DP_SUITE_CORE
    'Register form key-command checks
        TST_DP_RegisterSuite Registry, "FormKeys", TST_DP_SUITE_CORE
    'Register calendar-grid geometry checks
        TST_DP_RegisterSuite Registry, "FormLayout", TST_DP_SUITE_CORE
    'Register the settings-panel save without the form
        TST_DP_RegisterSuite Registry, "SettingsPanelSave", TST_DP_SUITE_CORE
    'Register form bridge state checks
        TST_DP_RegisterSuite Registry, "FormBridge", TST_DP_SUITE_CORE
    'Register worksheet write-back checks
        TST_DP_RegisterSuite Registry, "WriteBack", TST_DP_SUITE_CORE
    'Register discontiguous write-result completeness and order-independence checks
        TST_DP_RegisterSuite Registry, "MultiAreaWriteResult", TST_DP_SUITE_CORE
    'Register technical-failure result-preservation checks
        TST_DP_RegisterSuite Registry, "WriteTechnicalFailure", TST_DP_SUITE_CORE
    'Register run-by-run area write-back checks on mixed targets
        TST_DP_RegisterSuite Registry, "AreaWriteBack", TST_DP_SUITE_CORE
    'Register original-error preservation checks across cleanup
        TST_DP_RegisterSuite Registry, "ErrorPreservation", TST_DP_SUITE_CORE
    'Register in-grid icon lifecycle checks
        TST_DP_RegisterSuite Registry, "GridIcon", TST_DP_SUITE_CORE
    'Register manager public API and target gating checks
        TST_DP_RegisterSuite Registry, "Manager", TST_DP_SUITE_CORE
    'Register workbook-switch grid-icon purge scope checks
        TST_DP_RegisterSuite Registry, "WorkbookSwitchPurge", TST_DP_SUITE_CORE
    'Register right-click registration coverage across same-named context menus
        TST_DP_RegisterSuite Registry, "ContextMenuCoverage", TST_DP_SUITE_CORE
    'Register the double-click entry point checks
        TST_DP_RegisterSuite Registry, "DoubleClick", TST_DP_SUITE_CORE
    'Register DP_Start and DP_Stop lifecycle round-trip checks
        TST_DP_RegisterSuite Registry, "LifecyclePair", TST_DP_SUITE_CORE
    'Register the checks of the modal picker that returns a date
        TST_DP_RegisterSuite Registry, "ModalPick", TST_DP_SUITE_CORE
    'Register the provider lease suite
        TST_DP_RegisterSuite Registry, "ProviderLease", TST_DP_SUITE_CORE
    'Register DP_Stop checks for a copy that cannot prove ownership: silent, no
    'side effects, and a vanished lease reclaimed
        TST_DP_RegisterSuite Registry, "StopWithoutOwnership", TST_DP_SUITE_CORE
    'Register entry-path admission checks under owned and foreign leases
        TST_DP_RegisterSuite Registry, "RuntimeAdmission", TST_DP_SUITE_CORE
    'Register the rules several running copies follow
        TST_DP_RegisterSuite Registry, "ProviderCoexistence", TST_DP_SUITE_CORE
    'Register the checks with real copies side by side
        TST_DP_RegisterSuite Registry, "TwoProviders", TST_DP_SUITE_CORE
    'Register right-click entry re-ensure checks for owned and foreign leases
        TST_DP_RegisterSuite Registry, "ContextMenuResync", TST_DP_SUITE_CORE
    'Register DP_RepairRuntime behavior checks
        TST_DP_RegisterSuite Registry, "RepairRuntime", TST_DP_SUITE_CORE
    'Register transactional startup / shutdown / repair fault matrices
        TST_DP_RegisterSuite Registry, "LifecycleTransaction", TST_DP_SUITE_CORE
    'Register deterministic live-clock timer registration and drain checks
        TST_DP_RegisterSuite Registry, "Timer", TST_DP_SUITE_CORE
    'Register M_GridIcon_PreCreateHidden startup optimization checks
        TST_DP_RegisterSuite Registry, "PreCreateHidden", TST_DP_SUITE_CORE
    'Register M_Picker_SelectDate write-back and state-management checks
        TST_DP_RegisterSuite Registry, "SelectDate", TST_DP_SUITE_CORE
    'Register Ribbon demo-sheet toggle decision checks
        TST_DP_RegisterSuite Registry, "RibbonDemo", TST_DP_SUITE_CORE
    'Register the Ribbon Reset outcome checks
        TST_DP_RegisterSuite Registry, "RibbonReset", TST_DP_SUITE_CORE
    'Register the Excel callback-name resolution checks
        TST_DP_RegisterSuite Registry, "CallbackResolution", TST_DP_SUITE_CORE
    'Register demo builder fast-mode transaction and button-grid checks
        TST_DP_RegisterSuite Registry, "DemoFastMode", TST_DP_SUITE_DEMO
    'Register the demo builder helper contract checks
        TST_DP_RegisterSuite Registry, "DemoBuilder", TST_DP_SUITE_DEMO
    'Register the application-state suite
        TST_DP_RegisterSuite Registry, "ApplicationState", TST_DP_SUITE_CORE
    'Register the borderless window-style transaction suite
        TST_DP_RegisterSuite Registry, "WindowStyle", TST_DP_SUITE_CORE
    'Register form-level window recovery checks
        TST_DP_RegisterSuite Registry, "WindowRecovery", TST_DP_SUITE_CORE
    'Register the checks that a form resolves to its own native window
        TST_DP_RegisterSuite Registry, "WindowIdentity", TST_DP_SUITE_CORE
    'Register the harness run-state and preflight self-checks
        TST_DP_RegisterSuite Registry, "HarnessSelfCheck", TST_DP_SUITE_CORE
    'Register optional UF_DatePicker open / close smoke check when requested
        TST_DP_RegisterSuite Registry, "UISmoke", TST_DP_SUITE_UISMOKE

'-------------------------------------------------------------------------------
' RETURN VALUE
'-------------------------------------------------------------------------------
    'Return the registry
        Set TST_DP_SuiteRegistry = Registry
    'Release the local reference
        Set Registry = Nothing

End Function

Private Sub TST_DP_RegisterSuite( _
    ByVal Registry As Collection, _
    ByVal SuiteName As String, _
    ByVal SuiteKind As Long)
'
'-------------------------------------------------------------------------------
'                              REGISTER ONE SUITE
'-------------------------------------------------------------------------------
' PURPOSE
'   Adds one suite and its kind to the registry
'
' WHY THIS EXISTS
'   Keeps each registration on one line of TST_DP_SuiteRegistry, where the
'   release tools can count it
'
' INPUTS
'   Registry
'     Collection being built by TST_DP_SuiteRegistry
'
'   SuiteName
'     Suite name as TST_DP_RunSuiteSafe dispatches it
'
'   SuiteKind
'     TST_DP_SUITE_CORE, TST_DP_SUITE_DEMO or TST_DP_SUITE_UISMOKE
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Appends a two-item array: SuiteName, then SuiteKind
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
' Author: Daniele Penza
' Updated: 2026-12-08
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' REGISTER
'-------------------------------------------------------------------------------
    'Append the suite name and kind
        Registry.Add Array(SuiteName, SuiteKind)

End Sub

Private Sub TST_DP_DispatchSuites( _
    ByVal IncludeUISmoke As Boolean, _
    ByVal IsSelectiveRun As Boolean, _
    ByVal SuiteSelection As String)
'
'-------------------------------------------------------------------------------
'                         DISPATCH THE SELECTED SUITES
'-------------------------------------------------------------------------------
' PURPOSE
'   Runs the registered suites a run includes, in registration order
'
' WHY THIS EXISTS
'   One registry decides what a full pack, the UI-smoke pack and a selective
'   run dispatch, so the suite totals come from the registrations and not from
'   prose that can go stale
'
' INPUTS
'   IncludeUISmoke
'     True to include UISmoke in a full pack
'
'   IsSelectiveRun
'     True to run only the suites SuiteSelection names
'
'   SuiteSelection
'     Comma-separated suite names of a selective run; ignored otherwise
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   A full pack runs every core suite, the demo suites when the demo test
'   package is imported, and UISmoke when IncludeUISmoke is True. A missing
'   demo package is recorded once, as an INFO row, where the demo suites would
'   have run
'
'   A selective run first records a FAIL row when it names no suite and for
'   each name that is not registered, then runs the registered suites it names.
'   A named demo suite whose package is not imported is recorded as a FAIL row
'
' ERROR POLICY
'   Suite failures are contained by TST_DP_RunSuiteSafe. Any other error
'   propagates to TST_DP_RunAllInternal, which records it as a fatal failure
'
' DEPENDENCIES
'   TST_DP_SuiteRegistry
'   TST_DP_SelectionNames
'   TST_DP_SelectionHas
'   TST_DP_RunSuiteSafe
'   TST_DP_DemoTestPackageInstalled
'   TST_DP_RecordInfo
'   TST_DP_RecordResult
'
' NOTES
'   The demo probe runs once, at the first demo suite the run includes, which
'   is where the run asked it before the registry existed
'
' Author: Daniele Penza
' Updated: 2026-12-08
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME     As String = "M_cDP_TestSupport.TST_DP_DispatchSuites"   'Current procedure name

    Dim Registry        As Collection   'Registered suites in dispatch order
    Dim Selected        As Collection   'Upper-case names a selective run asked for
    Dim Entry           As Variant      'One registration: name and kind
    Dim SelectedName    As Variant      'One selected name
    Dim SuiteName       As String       'Registered suite name
    Dim SuiteKind       As Long         'Registered suite kind
    Dim IsRegistered    As Boolean      'True when a selected name is registered
    Dim IsIncluded      As Boolean      'True when this run dispatches the suite
    Dim DemoProbed      As Boolean      'True once the demo probe has run
    Dim DemoInstalled   As Boolean      'Answer of the demo probe

'-------------------------------------------------------------------------------
' LOAD REGISTRY
'-------------------------------------------------------------------------------
    'Read the registered suites in dispatch order
        Set Registry = TST_DP_SuiteRegistry()

'-------------------------------------------------------------------------------
' VALIDATE SELECTION
'-------------------------------------------------------------------------------
    'Fail a selection that names nothing, or names a suite that is not
    'registered, so a typo cannot produce a passing run
        If IsSelectiveRun Then
            'Read the selected names
            Set Selected = TST_DP_SelectionNames(SuiteSelection)
            'Fail a selection that names no suite
            If Selected.Count = 0 Then
                TST_DP_RecordResult TST_DP_FAIL_TEXT, "Harness", "Suite selection", _
                    "No suite named. Pass registered suite names, comma-separated."
            End If
            'Fail each selected name that is not registered
            For Each SelectedName In Selected
                IsRegistered = False
                For Each Entry In Registry
                    If VBA.UCase$(Entry(0)) = SelectedName Then IsRegistered = True
                Next Entry
                If Not IsRegistered Then
                    TST_DP_RecordResult TST_DP_FAIL_TEXT, "Harness", "Suite selection", _
                        "Unknown suite: " & SelectedName
                End If
            Next SelectedName
        End If

'-------------------------------------------------------------------------------
' DISPATCH SUITES
'-------------------------------------------------------------------------------
    'Run each registered suite this run includes, in registration order
        For Each Entry In Registry
            'Read the registration
            SuiteName = Entry(0)
            SuiteKind = Entry(1)
            'Decide whether this run includes the suite
            If IsSelectiveRun Then
                IsIncluded = TST_DP_SelectionHas(Selected, SuiteName)
            ElseIf SuiteKind = TST_DP_SUITE_UISMOKE Then
                IsIncluded = IncludeUISmoke
            Else
                IsIncluded = True
            End If
            'Ask the demo probe once, at the first demo suite the run includes
            If IsIncluded And SuiteKind = TST_DP_SUITE_DEMO And Not DemoProbed Then
                DemoInstalled = TST_DP_DemoTestPackageInstalled()
                DemoProbed = True
                'Say why the demo suites are missing from a full pack. The demo
                'suites live in demo/test, so this harness compiles and runs
                'without demo/ (#35)
                If Not DemoInstalled And Not IsSelectiveRun Then
                    TST_DP_RecordInfo "Harness", "Demo suites not run", _
                        "demo/test/M_DEMO_TEST.bas is not imported, so DemoFastMode " & _
                        "and DemoBuilder did not run."
                End If
            End If
            'Skip a demo suite whose package is missing; a selective run fails it
            If IsIncluded And SuiteKind = TST_DP_SUITE_DEMO And Not DemoInstalled Then
                IsIncluded = False
                If IsSelectiveRun Then
                    TST_DP_RecordResult TST_DP_FAIL_TEXT, "Harness", "Suite selection", _
                        SuiteName & " needs demo/test/M_DEMO_TEST.bas, which is not imported."
                End If
            End If
            'Run the suite with its failures contained
            If IsIncluded Then TST_DP_RunSuiteSafe SuiteName
        Next Entry

End Sub

Private Function TST_DP_SelectionNames(ByVal SuiteSelection As String) As Collection

'
'-------------------------------------------------------------------------------
'                         READ THE SELECTED SUITE NAMES
'-------------------------------------------------------------------------------
' PURPOSE
'   Splits a selective run's suite list into distinct upper-case names
'
' WHY THIS EXISTS
'   Suite names are matched without regard to case or surrounding spaces, and
'   a name given twice must still run its suite once
'
' INPUTS
'   SuiteSelection
'     Comma-separated suite names
'
' RETURNS
'   A new Collection of distinct, trimmed, upper-case names, in the order they
'   first appear. Empty items are dropped, so a blank selection returns an
'   empty Collection
'
' BEHAVIOR
'   Splits on commas, trims and upper-cases each item, and skips empty and
'   repeated items
'
' ERROR POLICY
'   None
'
' DEPENDENCIES
'   TST_DP_SelectionHas
'
' NOTES
'   None
'
' Author: Daniele Penza
' Updated: 2026-12-08
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME     As String = "M_cDP_TestSupport.TST_DP_SelectionNames"   'Current procedure name

    Dim Names           As Collection   'Distinct selected names
    Dim Items           As Variant      'Raw comma-separated items
    Dim ItemIndex       As Long         'Current item index
    Dim ItemName        As String       'Current item, trimmed and upper-cased

'-------------------------------------------------------------------------------
' SPLIT SELECTION
'-------------------------------------------------------------------------------
    'Start an empty result
        Set Names = New Collection
    'Split the selection on commas
        Items = VBA.Split(SuiteSelection, ",")
    'Keep each distinct, non-empty name once
        For ItemIndex = LBound(Items) To UBound(Items)
            ItemName = VBA.UCase$(VBA.Trim$(Items(ItemIndex)))
            If VBA.Len(ItemName) > 0 Then
                If Not TST_DP_SelectionHas(Names, ItemName) Then Names.Add ItemName
            End If
        Next ItemIndex

'-------------------------------------------------------------------------------
' RETURN VALUE
'-------------------------------------------------------------------------------
    'Return the distinct names
        Set TST_DP_SelectionNames = Names

End Function

Private Function TST_DP_SelectionHas( _
    ByVal Names As Collection, _
    ByVal SuiteName As String) As Boolean
'
'-------------------------------------------------------------------------------
'                       CHECK A NAME AGAINST A SELECTION
'-------------------------------------------------------------------------------
' PURPOSE
'   Tells whether a selection holds a suite name
'
' WHY THIS EXISTS
'   Selected names are stored upper-case, while registered names keep their
'   case
'
' INPUTS
'   Names
'     Upper-case names, as TST_DP_SelectionNames returns them
'
'   SuiteName
'     Name to look for, in any case
'
' RETURNS
'   True when Names holds SuiteName, ignoring case
'
' BEHAVIOR
'   Compares the upper-case SuiteName with each item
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
' Author: Daniele Penza
' Updated: 2026-12-08
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME     As String = "M_cDP_TestSupport.TST_DP_SelectionHas" 'Current procedure name

    Dim Item            As Variant      'One selected name

'-------------------------------------------------------------------------------
' SEARCH SELECTION
'-------------------------------------------------------------------------------
    'Return True at the first matching name
        For Each Item In Names
            If Item = VBA.UCase$(SuiteName) Then
                TST_DP_SelectionHas = True
                Exit Function
            End If
        Next Item

End Function

'
'-------------------------------------------------------------------------------
'
'                                 SUITE RUNNER
'
'-------------------------------------------------------------------------------
'

Private Sub TST_DP_RunSuiteSafe(ByVal SuiteName As String)

'
'-------------------------------------------------------------------------------
'                                RUN SUITE SAFE
'-------------------------------------------------------------------------------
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
'   TST_DP_RunDemoSuite
'
' NOTES
'   The Select Case dispatch keeps suite routines Private and avoids relying on
'   Application.Run for internal dispatch
'
'   The demo suites are the exception: they live in demo/test/M_DEMO_TEST.bas
'   and are reached by name through TST_DP_RunDemoSuite (#35). They pass
'   through the same boundary, so an error escaping them is recorded here
'
' Author: Daniele Penza
' Updated: 2027-01-04
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME         As String = "M_cDP_TestSupport.TST_DP_RunSuiteSafe" 'Current procedure name

    Dim ErrorNumber         As Long                             'Captured suite error number
    Dim ErrorDescription    As String                           'Captured suite error description

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
    'Set the current suite name for recording context
        gTST_DP_CurrentSuite = SuiteName
    'Count the dispatch so a suite that never returns can be detected
        mTST_DP_SuitesDispatched = mTST_DP_SuitesDispatched + 1
    'Protect the harness from escaping suite failures
        On Error GoTo SuiteFail

'-------------------------------------------------------------------------------
' DISPATCH SUITE
'-------------------------------------------------------------------------------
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

            Case "PROVIDERCOEXISTENCE"
                TST_DP_RunSuite_ProviderCoexistence

            Case "TWOPROVIDERS"
                TST_DP_RunSuite_TwoProviders

            Case "LIFECYCLEPAIR"
                TST_DP_RunSuite_LifecyclePair

            Case "MODALPICK"
                TST_DP_RunSuite_ModalPick

            Case "CONTEXTMENUCOVERAGE"
                TST_DP_RunSuite_ContextMenuCoverage

            Case "DOUBLECLICK"
                TST_DP_RunSuite_DoubleClick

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

            Case "DEMOFASTMODE", "DEMOBUILDER"
                TST_DP_RunDemoSuite SuiteName

            Case "APPLICATIONSTATE"
                TST_DP_RunSuite_ApplicationState

            Case "WINDOWRECOVERY"
                TST_DP_RunSuite_WindowRecovery

            Case "WINDOWIDENTITY"
                TST_DP_RunSuite_WindowIdentity

            Case "WINDOWSTYLE"
                TST_DP_RunSuite_WindowStyle

            Case "HARNESSSELFCHECK"
                TST_DP_RunSuite_HarnessSelfCheck

            Case "UISMOKE"
                TST_DP_RunSuite_UISmoke

            Case Else
                TST_DP_RecordFail "Unknown suite name", "SuiteName=" & SuiteName

        End Select

'-------------------------------------------------------------------------------
' RECORD COMPLETION
'-------------------------------------------------------------------------------
    'Count the suite as completed only when it returned without escaping
        mTST_DP_SuitesCompleted = mTST_DP_SuitesCompleted + 1

'-------------------------------------------------------------------------------
' EXIT PROCEDURE
'-------------------------------------------------------------------------------
    'Exit after the suite dispatch completes
        Exit Sub

'-------------------------------------------------------------------------------
' ERROR HANDLER
'-------------------------------------------------------------------------------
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

Private Function TST_DP_DemoTestPackageInstalled() As Boolean

'
'-------------------------------------------------------------------------------
'                        CHECK FOR THE DEMO TEST PACKAGE
'-------------------------------------------------------------------------------
' PURPOSE
'   Reports whether demo/test/M_DEMO_TEST.bas is part of this VBA project
'
' WHY THIS EXISTS
'   The harness must compile without demo/ (#35), so it cannot name the demo
'   suites. It asks the demo test package a harmless question by name instead,
'   as production asks the demo package (#86)
'
' INPUTS
'   None
'
' RETURNS
'   True when the probe ran and answered True; False otherwise
'
' BEHAVIOR
'   Runs TST_DP_DEMO_TEST_PROBE through Application.Run with the workbook-
'   qualified name and reads the answer. Changes nothing
'
' ERROR POLICY
'   Suppresses every error: a probe that cannot be run, raises, or answers
'   anything but True reads as "not imported"
'
' DEPENDENCIES
'   Excel.Application.Run
'   TST_DP_DEMO_TEST_PROBE
'   DEMO_TST_IsInstalled of M_DEMO_TEST, by name
'
' NOTES
'   The probe has no other way to fail, so reading a failure as absence cannot
'   hide a defect of the demo suites: when the module is imported, its suites
'   run and report for themselves
'
' Author: Daniele Penza
' Updated: 2026-12-07
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Dim ProbeAnswer     As Variant  'Value the probe returned
    Dim ProbeFailed     As Boolean  'True when the probe could not be run or raised

'-------------------------------------------------------------------------------
' ASK THE DEMO TEST PACKAGE
'-------------------------------------------------------------------------------
    'Run the probe by name, so the harness keeps no reference to demo code
        On Error Resume Next
        Err.Clear
        ProbeAnswer = Excel.Application.Run("'" & _
            VBA.Replace(ThisWorkbook.Name, "'", "''") & "'!" & TST_DP_DEMO_TEST_PROBE)
        ProbeFailed = (Err.Number <> 0)
        Err.Clear
    'Restore normal error handling
        On Error GoTo 0

'-------------------------------------------------------------------------------
' RETURN VALUE
'-------------------------------------------------------------------------------
    'Accept only a probe that ran and answered True
        TST_DP_DemoTestPackageInstalled = False
        If Not ProbeFailed Then
            If VBA.VarType(ProbeAnswer) = vbBoolean Then
                TST_DP_DemoTestPackageInstalled = ProbeAnswer
            End If
        End If

End Function

Private Sub TST_DP_RunDemoSuite(ByVal SuiteName As String)

'
'-------------------------------------------------------------------------------
'                        RUN A SUITE OF THE DEMO PACKAGE
'-------------------------------------------------------------------------------
' PURPOSE
'   Runs one suite of demo/test/M_DEMO_TEST.bas by name
'
' WHY THIS EXISTS
'   The demo suites moved out of this module under #35, so the harness reaches
'   them through Application.Run instead of a direct call
'
' INPUTS
'   SuiteName
'     DemoFastMode or DemoBuilder, passed on unchanged
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Runs TST_DP_DEMO_TEST_RUNNER with the workbook-qualified name and
'   SuiteName as its argument
'
' ERROR POLICY
'   Lets every error raise to TST_DP_RunSuiteSafe, which records it as an
'   escaped suite error, as it does for the suites of this module
'
' DEPENDENCIES
'   Excel.Application.Run
'   TST_DP_DEMO_TEST_RUNNER
'   DEMO_TST_RunSuite of M_DEMO_TEST, by name
'
' NOTES
'   TST_DP_RunAllInternal dispatches the demo suites only after
'   TST_DP_DemoTestPackageInstalled has answered True
'
' Author: Daniele Penza
' Updated: 2026-12-07
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' RUN THE SUITE
'-------------------------------------------------------------------------------
    'Run the named suite in the demo test package
        Excel.Application.Run "'" & VBA.Replace(ThisWorkbook.Name, "'", "''") & _
            "'!" & TST_DP_DEMO_TEST_RUNNER, SuiteName

End Sub

Public Function TST_DP_GetScratchSheet() As Excel.Worksheet

'
'-------------------------------------------------------------------------------
'                         RETURN THE SCRATCH WORKSHEET
'-------------------------------------------------------------------------------
' PURPOSE
'   Returns the scratch worksheet of the current run
'
' WHY THIS EXISTS
'   The demo suites in demo/test/M_DEMO_TEST.bas build their shapes, tables
'   and cells on the harness's scratch sheet, which is module state here
'
' INPUTS
'   None
'
' RETURNS
'   The scratch worksheet, or Nothing outside a run
'
' BEHAVIOR
'   Returns the reference and changes nothing
'
' ERROR POLICY
'   None
'
' DEPENDENCIES
'   gTST_DP_ScratchSheet
'
' NOTES
'   Public for the demo test package (#35). A Function does not appear in the
'   Macro dialog
'
' Author: Daniele Penza
' Updated: 2026-12-07
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' RETURN VALUE
'-------------------------------------------------------------------------------
    'Return the scratch worksheet of the current run
        Set TST_DP_GetScratchSheet = gTST_DP_ScratchSheet

End Function

'
'-------------------------------------------------------------------------------
'
'                           HARNESS SELF-CHECK SUITE
'
'-------------------------------------------------------------------------------
'

Private Sub TST_DP_RunSuite_HarnessSelfCheck()

'
'-------------------------------------------------------------------------------
'                           SUITE: HARNESS SELF CHECK
'-------------------------------------------------------------------------------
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
' Author: Daniele Penza
' Updated: 2026-08-27
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME         As String = "M_cDP_TestSupport.TST_DP_RunSuite_HarnessSelfCheck"    'Current procedure name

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

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
    'Route failures to the suite handler and name the suite
        On Error GoTo SuiteFail
        gTST_DP_CurrentSuite = "HarnessSelfCheck"

'-------------------------------------------------------------------------------
' SAVE LIVE RUN STATE
'-------------------------------------------------------------------------------
    'Every counter touched below belongs to the run in progress
        SavedFail = mTST_DP_FailCount
        SavedCleanup = gTST_DP_CleanupFails
        SavedDetail = mTST_DP_CleanupDetail
        SavedDispatched = mTST_DP_SuitesDispatched
        SavedCompleted = mTST_DP_SuitesCompleted
        SavedDirty = mTST_DP_DirtyStart
        SavedDirtyDetail = mTST_DP_DirtyDetail

'-------------------------------------------------------------------------------
' PROBE THE RUN-STATE MACHINE
'-------------------------------------------------------------------------------
    'Clean run
        mTST_DP_FailCount = 0
        gTST_DP_CleanupFails = 0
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
        gTST_DP_CleanupFails = 1
        StateCleanup = TST_DP_ResolveRunState()

    'Dirty start on an otherwise clean run
        gTST_DP_CleanupFails = 0
        mTST_DP_DirtyStart = True
        StateDirty = TST_DP_ResolveRunState()

    'Dirty start alongside a failed assertion
        mTST_DP_FailCount = 1
        StateDirtyOverFail = TST_DP_ResolveRunState()

'-------------------------------------------------------------------------------
' PROBE CLEANUP FAULT INJECTION
'-------------------------------------------------------------------------------
    'Start the probe from a known clean counter
        gTST_DP_CleanupFails = 0
        mTST_DP_CleanupDetail = VBA.vbNullString
    'Clear any error state so only the injection can trigger a failure
        Err.Clear
    'Force the named step to be treated as failed
        mTST_DP_InjectCleanupFail = "SelfCheckProbeStep"
        TST_DP_CheckCleanupStep "SelfCheckProbeStep"
        mTST_DP_InjectCleanupFail = VBA.vbNullString
    'Capture what the counter recorded
        InjectedCount = gTST_DP_CleanupFails

'-------------------------------------------------------------------------------
' PROBE THE DIRTY-START PREFLIGHT
'-------------------------------------------------------------------------------
    'Run preflight against the live environment. The scratch worksheet exists
    'while the run is using it, which is the evidence an aborted run leaves
        TST_DP_Preflight
        ProbeDirty = mTST_DP_DirtyStart
        ProbeDetail = mTST_DP_DirtyDetail

'-------------------------------------------------------------------------------
' PROBE THE CONTEXT-MENU READER
'-------------------------------------------------------------------------------
    'Exercise the teardown probe while the run is still live
        MenuProbeCount = TST_DP_ContextMenuControlCount()

'-------------------------------------------------------------------------------
' PROBE PROCEDURE-LOCAL ERROR SCOPE
'-------------------------------------------------------------------------------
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

'-------------------------------------------------------------------------------
' RESTORE LIVE RUN STATE
'-------------------------------------------------------------------------------
    'Restore before the first assertion, so this suite's own result is honest
        mTST_DP_FailCount = SavedFail
        gTST_DP_CleanupFails = SavedCleanup
        mTST_DP_CleanupDetail = SavedDetail
        mTST_DP_SuitesDispatched = SavedDispatched
        mTST_DP_SuitesCompleted = SavedCompleted
        mTST_DP_DirtyStart = SavedDirty
        mTST_DP_DirtyDetail = SavedDirtyDetail
    'Clear any error left by the injection probe
        Err.Clear

'-------------------------------------------------------------------------------
' ASSERT THE RUN-STATE MACHINE
'-------------------------------------------------------------------------------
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

'-------------------------------------------------------------------------------
' ASSERT CLEANUP FAULT INJECTION
'-------------------------------------------------------------------------------
    'Assert a forced cleanup failure is counted, which is what produces
    'FAIL_CLEANUP in a real run
        TST_DP_AssertEqualsLong "Injected cleanup failure is counted", _
            1, InjectedCount

'-------------------------------------------------------------------------------
' ASSERT THE DIRTY-START PREFLIGHT
'-------------------------------------------------------------------------------
    'Assert preflight detects the leftover-worksheet evidence
        TST_DP_AssertTrue "Preflight detects leftover scratch worksheet", ProbeDirty
    'Assert the verdict names what it found
        TST_DP_AssertTrue "Preflight verdict names the leftover worksheet", _
            VBA.InStr(1, ProbeDetail, TST_DP_SCRATCH_SHEET_NAME, vbTextCompare) > 0

'-------------------------------------------------------------------------------
' ASSERT THE CONTEXT-MENU PROBE
'-------------------------------------------------------------------------------
    'Assert the teardown probe can read the context menus at all. A probe that
    'silently returns zero because it cannot see the bars would report a clean
    'teardown for a menu it never inspected
        TST_DP_AssertTrue "Context-menu probe reads the command bars", _
            MenuProbeCount >= 0

'-------------------------------------------------------------------------------
' ASSERT PROCEDURE-LOCAL ERROR SCOPE
'-------------------------------------------------------------------------------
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

'-------------------------------------------------------------------------------
' EXIT PROCEDURE
'-------------------------------------------------------------------------------
    'Exit after the suite completes
        Exit Sub

'-------------------------------------------------------------------------------
' ERROR HANDLER
'-------------------------------------------------------------------------------
SuiteFail:
    'Never leave the injection seam armed
        mTST_DP_InjectCleanupFail = VBA.vbNullString
    'Restore whatever the probe was holding when it failed
        mTST_DP_FailCount = SavedFail
        gTST_DP_CleanupFails = SavedCleanup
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
'-------------------------------------------------------------------------------
'                      ERROR SCOPE CALLEE - DISARMS ITSELF
'-------------------------------------------------------------------------------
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
' Author: Daniele Penza
' Updated: 2026-08-27
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' SUPPRESS AND RESTORE LOCAL ERROR STATE
'-------------------------------------------------------------------------------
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
'-------------------------------------------------------------------------------
'                    ERROR SCOPE CALLEE - LEAVES OERN ACTIVE
'-------------------------------------------------------------------------------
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
' Author: Daniele Penza
' Updated: 2026-08-27
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' SUPPRESS AND RETURN
'-------------------------------------------------------------------------------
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
'-------------------------------------------------------------------------------
'                  ERROR SCOPE PROBE - SELF DISARM THEN RAISE
'-------------------------------------------------------------------------------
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
' Author: Daniele Penza
' Updated: 2026-08-27
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' ARM, DISARM, RAISE
'-------------------------------------------------------------------------------
    'Arm a local handler
        On Error GoTo LocalHandler
    'Disarm it again in this same procedure
        On Error GoTo 0
    'Raise with no active local handler, so the error escapes
        Err.Raise TST_DP_ERRSCOPE_NUMBER, "TST_DP_ErrorScope_SelfDisarmAndRaise", _
            "Escapes a procedure that disarmed its own handler"

'-------------------------------------------------------------------------------
' EXIT PROCEDURE
'-------------------------------------------------------------------------------
    'Exit before the unreachable handler
        Exit Sub

'-------------------------------------------------------------------------------
' ERROR HANDLER
'-------------------------------------------------------------------------------
LocalHandler:
    'Reached only if the disarm above is removed
        Err.Clear

End Sub

Private Function TST_DP_ErrorScope_SelfRearmAndRaise() As Boolean

'
'-------------------------------------------------------------------------------
'                   ERROR SCOPE PROBE - SELF REARM THEN RAISE
'-------------------------------------------------------------------------------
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
' Author: Daniele Penza
' Updated: 2026-08-27
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
    'Assume the handler did not catch until it does
        TST_DP_ErrorScope_SelfRearmAndRaise = False
    'Arm a local handler
        On Error GoTo LocalHandler

'-------------------------------------------------------------------------------
' CHANGE AND RESTORE THIS PROCEDURE'S OWN ERROR MODE
'-------------------------------------------------------------------------------
    'Suppress errors for one probe
        On Error Resume Next
        Err.Clear
    'Restore default handling, which leaves this procedure with no handler
        On Error GoTo 0
    'Re-arm the local handler, which is what the retained suite re-arms do
        On Error GoTo LocalHandler

'-------------------------------------------------------------------------------
' RAISE INTO THE RE-ARMED HANDLER
'-------------------------------------------------------------------------------
    'Raise so the re-armed handler is the thing under test
        Err.Raise TST_DP_ERRSCOPE_NUMBER, "TST_DP_ErrorScope_SelfRearmAndRaise", _
            "Caught by a re-armed local handler"

'-------------------------------------------------------------------------------
' EXIT PROCEDURE
'-------------------------------------------------------------------------------
    'Exit before the handler
        Exit Function

'-------------------------------------------------------------------------------
' ERROR HANDLER
'-------------------------------------------------------------------------------
LocalHandler:
    'Report that the re-armed handler caught the expected error
        TST_DP_ErrorScope_SelfRearmAndRaise = (Err.Number = TST_DP_ERRSCOPE_NUMBER)
    'Leave no error behind for the caller
        Err.Clear

End Function

Private Function TST_DP_ErrorScope_CallerAfterCalleeDisarms() As Boolean

'
'-------------------------------------------------------------------------------
'               ERROR SCOPE PROBE - CALLER AFTER A CALLEE DISARMS
'-------------------------------------------------------------------------------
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
' Author: Daniele Penza
' Updated: 2026-08-27
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' ARM, CALL, RAISE
'-------------------------------------------------------------------------------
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

'-------------------------------------------------------------------------------
' EXIT PROCEDURE
'-------------------------------------------------------------------------------
    'Exit before the handler
        Exit Function

'-------------------------------------------------------------------------------
' ERROR HANDLER
'-------------------------------------------------------------------------------
LocalHandler:
    'Report that the original handler was still armed
        TST_DP_ErrorScope_CallerAfterCalleeDisarms = (Err.Number = TST_DP_ERRSCOPE_NUMBER)
    'Leave no error behind for the caller
        Err.Clear

End Function

Private Function TST_DP_ErrorScope_CallerAfterCalleeResumes() As Boolean

'
'-------------------------------------------------------------------------------
'             ERROR SCOPE PROBE - CALLER AFTER A CALLEE SUPPRESSES
'-------------------------------------------------------------------------------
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
' Author: Daniele Penza
' Updated: 2026-08-27
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' ARM, CALL, RAISE
'-------------------------------------------------------------------------------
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

'-------------------------------------------------------------------------------
' EXIT PROCEDURE
'-------------------------------------------------------------------------------
    'Exit before the handler
        Exit Function

'-------------------------------------------------------------------------------
' ERROR HANDLER
'-------------------------------------------------------------------------------
LocalHandler:
    'Report that the original handler was still armed
        TST_DP_ErrorScope_CallerAfterCalleeResumes = (Err.Number = TST_DP_ERRSCOPE_NUMBER)
    'Leave no error behind for the caller
        Err.Clear

End Function

'
'-------------------------------------------------------------------------------
'
'                             SHARED SUITE HELPERS
'
'-------------------------------------------------------------------------------
'

Public Function TST_DP_AddNamedShapeForTest( _
    ByVal TargetSheet As Excel.Worksheet, _
    ByVal ShapeName As String, _
    ByVal AlternativeTextValue As String) As Excel.Shape
'
'-------------------------------------------------------------------------------
'                     ADD A NAMED SHAPE FOR OWNERSHIP TESTS
'-------------------------------------------------------------------------------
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
' Author: Daniele Penza
' Updated: 2026-08-27
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME     As String = "M_cDP_TestSupport.TST_DP_AddNamedShapeForTest" 'Current procedure name

    Dim NewShape        As Excel.Shape  'Shape being created

'-------------------------------------------------------------------------------
' CREATE THE SHAPE
'-------------------------------------------------------------------------------
    'Add a shape that looks nothing like a grid icon
        Set NewShape = TargetSheet.Shapes.AddShape(msoShapeRectangle, 300#, 300#, 40#, 18#)
    'Apply the name and the marker under test
        NewShape.Name = ShapeName
        NewShape.AlternativeText = AlternativeTextValue
    'Return the created shape
        Set TST_DP_AddNamedShapeForTest = NewShape

'-------------------------------------------------------------------------------
' EXIT PROCEDURE
'-------------------------------------------------------------------------------
    'Release the local reference without releasing the returned shape
        Set NewShape = Nothing

End Function

Public Function TST_DP_IsPickerFormLoadedForTest() As Boolean

'
'-------------------------------------------------------------------------------
'                       IS THE PICKER FORM LOADED (TEST)
'-------------------------------------------------------------------------------
' PURPOSE
'   Reports whether the DatePicker UserForm is currently loaded.
'
' WHY THIS EXISTS
'   M_FormBridge_GetLoadedForm is Private to the production module, so this
'   suite enumerates the VBA UserForms collection instead. That collection holds
'   only loaded forms, which is exactly the question being asked.
'
' INPUTS
'   None
'
' RETURNS
'   True when a loaded form is named UF_DatePicker; False otherwise
'
' BEHAVIOR
'   Walks VBA.UserForms and stops at the first form named UF_DatePicker,
'   ignoring case
'
' ERROR POLICY
'   Never raises. Enumeration errors are suppressed and cleared
'
' DEPENDENCIES
'   VBA.UserForms
'
' NOTES
'   None
'
' Author: Daniele Penza
' Updated: 2026-09-18
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME     As String = "M_cDP_TestSupport.TST_DP_IsPickerFormLoadedForTest"    'Current procedure name

    Dim LoadedForm      As Object       'Iterated loaded form

'-------------------------------------------------------------------------------
' SEARCH
'-------------------------------------------------------------------------------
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

Public Sub TST_DP_UnloadAllPickerFormsForTest()

'
'-------------------------------------------------------------------------------
'                      UNLOAD EVERY PICKER INSTANCE (TEST)
'-------------------------------------------------------------------------------
' PURPOSE
'   Removes every DatePicker instance in VBA.UserForms, including one orphaned
'   by a Load that raised from UserForm_Initialize.
'
' WHY THIS EXISTS
'   Unload UF_DatePicker only reaches the default instance. An orphan left by a
'   failed Load survives that call and would otherwise leak into later suites,
'   so this walks the collection by index in reverse and unloads what it finds.
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Walks VBA.UserForms from the last index to the first and unloads every form
'   named UF_DatePicker, ignoring case
'
' ERROR POLICY
'   Never raises. Teardown errors are suppressed and cleared
'
' DEPENDENCIES
'   VBA.UserForms
'
' NOTES
'   None
'
' Author: Daniele Penza
' Updated: 2026-09-18
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME     As String = "M_cDP_TestSupport.TST_DP_UnloadAllPickerFormsForTest"  'Current procedure name

    Dim Index           As Long         'Reverse index into the loaded-form collection

'-------------------------------------------------------------------------------
' UNLOAD
'-------------------------------------------------------------------------------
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

Public Function TST_DP_ReadRegistryTextForTest() As String

'
'-------------------------------------------------------------------------------
'                            READ THE REGISTRY TEXT
'-------------------------------------------------------------------------------
' PURPOSE
'   Reads the stored provider registry directly
'
' WHY THIS EXISTS
'   The suites assert on the stored value, not on the answer of the module under
'   test
'
' INPUTS
'   None
'
' RETURNS
'   The stored text, or an empty string when nothing is stored
'
' BEHAVIOR
'   Asks Windows for the length of the environment variable, then reads it
'
' ERROR POLICY
'   Has no handler. The API reports a failure through its return value
'
' DEPENDENCIES
'   TST_DP_GetEnvironmentVariable
'
' NOTES
'   Harness-only. The regression run is a Windows run, so on the Mac this
'   returns an empty string
'
' Author: Daniele Penza
' Updated: 2026-12-31
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME         As String = "M_cDP_TestSupport.TST_DP_ReadRegistryTextForTest"  'Current procedure name

    #If Mac Then
    #Else
        Dim VariableName    As String   'Name of the environment variable
        Dim RequiredLength  As Long     'Length with the terminating character
        Dim Buffer          As String   'Buffer that receives the value
    #End If

'-------------------------------------------------------------------------------
' READ
'-------------------------------------------------------------------------------
    #If Mac Then
        'The regression run is a Windows run
            TST_DP_ReadRegistryTextForTest = VBA.vbNullString
    #Else
        'Without a length there is no value
            VariableName = TST_DP_REGISTRY_VARIABLE
            RequiredLength = TST_DP_GetEnvironmentVariable(StrPtr(VariableName), 0, 0)
            If RequiredLength = 0 Then Exit Function
        'Read the value and drop the terminating character
            Buffer = VBA.String$(RequiredLength, VBA.vbNullChar)
            TST_DP_GetEnvironmentVariable _
                StrPtr(VariableName), StrPtr(Buffer), RequiredLength
            TST_DP_ReadRegistryTextForTest = VBA.Left$(Buffer, RequiredLength - 1)
    #End If

End Function

Public Sub TST_DP_WriteRegistryTextForTest(ByVal RegistryText As String)

'
'-------------------------------------------------------------------------------
'                            WRITE THE REGISTRY TEXT
'-------------------------------------------------------------------------------
' PURPOSE
'   Stores a provider registry directly
'
' WHY THIS EXISTS
'   A suite needs values that production code never writes, such as the entry of
'   a closed workbook or a value nobody can interpret
'
' INPUTS
'   RegistryText
'     Text to store. Empty deletes the value
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Sets or deletes the environment variable
'
' ERROR POLICY
'   Has no handler. The suites read the value back where it matters
'
' DEPENDENCIES
'   TST_DP_SetEnvironmentVariable
'
' NOTES
'   Harness-only
'
' Author: Daniele Penza
' Updated: 2026-12-31
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME         As String = "M_cDP_TestSupport.TST_DP_WriteRegistryTextForTest" 'Current procedure name

    #If Mac Then
    #Else
        Dim VariableName    As String   'Name of the environment variable
    #End If

'-------------------------------------------------------------------------------
' WRITE
'-------------------------------------------------------------------------------
    #If Mac Then
    #Else
        'Delete the value, or store the text
            VariableName = TST_DP_REGISTRY_VARIABLE
            If VBA.LenB(RegistryText) = 0 Then
                TST_DP_SetEnvironmentVariable StrPtr(VariableName), 0
            Else
                TST_DP_SetEnvironmentVariable StrPtr(VariableName), StrPtr(RegistryText)
            End If
    #End If

End Sub

Public Function TST_DP_ReadLeaseOwnerForTest() As String

'
'-------------------------------------------------------------------------------
'                           READ LEASE OWNER FOR TEST
'-------------------------------------------------------------------------------
' PURPOSE
'   Reads the owner token of the first registered copy directly
'
' WHY THIS EXISTS
'   So the suites can assert on the stored state rather than on the routine
'   under test
'
' INPUTS
'   None
'
' RETURNS
'   The token of the first record, or an empty string when nothing is stored or
'   the value has no record
'
' BEHAVIOR
'   Splits the stored text by its two separators
'
' ERROR POLICY
'   Has no handler: an unexpected error raises to the calling suite
'
' DEPENDENCIES
'   TST_DP_ReadRegistryTextForTest
'
' NOTES
'   Names this project only where no other copy is registered before it
'
' Author: Daniele Penza
' Updated: 2027-01-01
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME As String = "M_cDP_TestSupport.TST_DP_ReadLeaseOwnerForTest"    'Current procedure name

    Dim Records()       As String       'Header and one record for each copy

'-------------------------------------------------------------------------------
' READ
'-------------------------------------------------------------------------------
    'Return the first field of the first record
        Records = VBA.Split(TST_DP_ReadRegistryTextForTest(), "/")
        If UBound(Records) >= 1 Then
            If VBA.LenB(Records(1)) > 0 Then
                TST_DP_ReadLeaseOwnerForTest = VBA.Split(Records(1), "|")(0)
            End If
        End If

End Function

Public Sub TST_DP_ForceClearLeaseForTest()

'
'-------------------------------------------------------------------------------
'                          FORCE CLEAR LEASE FOR TEST
'-------------------------------------------------------------------------------
' PURPOSE
'   Removes the registry and the lease bar, standing in for an owner's clean
'   shutdown
'
' WHY THIS EXISTS
'   A suite cannot load a second VBA project to release a lease it does not own.
'   Production code never deletes an entry it cannot prove it owns; this
'   deliberately does, which is why it lives in the harness
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Deletes the stored registry and the lease command bar, and returns this
'   project to its real workbook name. Keeps this project's token
'
' ERROR POLICY
'   Never raises. Cleanup errors are suppressed and cleared
'
' DEPENDENCIES
'   TST_DP_WriteRegistryTextForTest
'   M_Lease_Test_SetHostName
'   Excel.Application.CommandBars
'
' NOTES
'   A token without a stored entry is the state of a copy whose entry vanished
'
' Author: Daniele Penza
' Updated: 2026-12-31
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME     As String = "M_cDP_TestSupport.TST_DP_ForceClearLeaseForTest"   'Current procedure name

    Dim LeaseBar        As Object       'Resolved lease command bar

'-------------------------------------------------------------------------------
' CLEAR
'-------------------------------------------------------------------------------
    'Never let cleanup raise into a test
        On Error Resume Next
    'Delete the registry and use the real workbook name again
        TST_DP_WriteRegistryTextForTest VBA.vbNullString
        M_Lease_Test_SetHostName VBA.vbNullString
    'Resolve and delete the lease bar when it exists
        Set LeaseBar = Excel.Application.CommandBars(TST_DP_LEASE_BAR_NAME)
        If Not LeaseBar Is Nothing Then LeaseBar.Delete
    'Release object references
        Set LeaseBar = Nothing
    'Clear any suppressed cleanup error
        Err.Clear

End Sub

Public Sub TST_DP_ActAsOtherCopyForTest()

'
'-------------------------------------------------------------------------------
'                              ACT AS ANOTHER COPY
'-------------------------------------------------------------------------------
' PURPOSE
'   Turns this project into a copy that is not registered while another one is
'
' WHY THIS EXISTS
'   Clearing the token alone is a VBA reset, after which this project finds its
'   own entry again. A second copy also has another workbook name (#14)
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Clears this project's token and gives it a workbook name that no entry has.
'   The entry stored before belongs to the test workbook, which is open
'
' ERROR POLICY
'   Has no handler. Setting the two values does not raise
'
' DEPENDENCIES
'   M_Lease_Test_ClearOwnerToken
'   M_Lease_Test_SetHostName
'
' NOTES
'   Harness-only. TST_DP_ForceClearLeaseForTest returns to the real workbook
'   name
'
' Author: Daniele Penza
' Updated: 2027-01-01
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' APPLY
'-------------------------------------------------------------------------------
    'Forget the token and the name that lead back to the entry
        M_Lease_Test_ClearOwnerToken
        M_Lease_Test_SetHostName TST_DP_OTHER_HOST

End Sub

Public Sub TST_DP_CancelRegistrationForTest( _
    ByVal EarliestTime As Date, _
    ByVal ProcedureName As String)
'
'-------------------------------------------------------------------------------
'                  CANCEL A REGISTRATION LEFT ARMED BY A TEST
'-------------------------------------------------------------------------------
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
' Author: Daniele Penza
' Updated: 2026-08-30
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' CANCEL THE REGISTRATION
'-------------------------------------------------------------------------------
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

'
'-------------------------------------------------------------------------------
'
'                             FORM SERVICE HELPERS
'
'-------------------------------------------------------------------------------
'

Public Function TST_DP_FormServiceError( _
    ByVal CaseName As String, _
    Optional ByRef DisplayYear As Long, _
    Optional ByRef DisplayMonth As Long) As Long
'
'-------------------------------------------------------------------------------
'                   RUN A FORM SERVICE AND CAPTURE ITS ERROR
'-------------------------------------------------------------------------------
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
' Author: Daniele Penza
' Updated: 2026-12-05
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME           As String = "M_cDP_TestSupport.TST_DP_FormServiceError"   'Current procedure name

    Dim FirstVisibleDate    As Date         'Result of the first-visible-date cases
    Dim FirstDay            As Long         'Result of the first-day case
    Dim Caption             As String       'Result of the caption cases

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
    'Capture any error the call raises
        On Error GoTo CallFailed

'-------------------------------------------------------------------------------
' RUN THE CALL
'-------------------------------------------------------------------------------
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

'-------------------------------------------------------------------------------
' RETURN VALUE
'-------------------------------------------------------------------------------
    'Report a call that completed
        TST_DP_FormServiceError = 0

'-------------------------------------------------------------------------------
' EXIT PROCEDURE
'-------------------------------------------------------------------------------
    'Exit before the error handler
        Exit Function

'-------------------------------------------------------------------------------
' ERROR HANDLER
'-------------------------------------------------------------------------------
CallFailed:
    'Report the error the call raised
        TST_DP_FormServiceError = Err.Number
        Err.Clear

End Function

'
'-------------------------------------------------------------------------------
'
'                               ASSERTION HELPERS
'
'-------------------------------------------------------------------------------
'

Public Sub TST_DP_AssertTrue(ByVal TestName As String, ByVal Condition As Boolean)

'
'-------------------------------------------------------------------------------
'                                  ASSERT TRUE
'-------------------------------------------------------------------------------
' PURPOSE
'   Records a pass when Condition is True, otherwise a failure
'
' WHY THIS EXISTS
'   Gives every suite one way to assert a condition, so each assertion becomes
'   one counted result row
'
' INPUTS
'   TestName
'     Name written in the Test column
'   Condition
'     Value that must be True
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Records PASS with no detail when Condition is True; otherwise records FAIL
'   with "Expected True but received False"
'
' ERROR POLICY
'   Raises whatever TST_DP_RecordResult raises
'
' DEPENDENCIES
'   TST_DP_RecordPass
'   TST_DP_RecordFail
'
' NOTES
'   Public so the demo suites in demo/test/M_DEMO_TEST.bas record through the
'   harness (#35). It takes arguments, so it does not appear in the Macro
'   dialog
'
' Author: Daniele Penza
' Updated: 2026-12-07
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' ASSERT
'-------------------------------------------------------------------------------
    'Record the outcome of the condition
        If Condition Then
            TST_DP_RecordPass TestName, vbNullString
        Else
            TST_DP_RecordFail TestName, "Expected True but received False"
        End If

End Sub

Public Sub TST_DP_AssertFalse(ByVal TestName As String, ByVal Condition As Boolean)

'
'-------------------------------------------------------------------------------
'                                 ASSERT FALSE
'-------------------------------------------------------------------------------
' PURPOSE
'   Records a pass when Condition is False, otherwise a failure
'
' WHY THIS EXISTS
'   States a negative expectation directly, instead of asserting Not Condition
'   with a message that would then read backwards
'
' INPUTS
'   TestName
'     Name written in the Test column
'   Condition
'     Value that must be False
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Records PASS with no detail when Condition is False; otherwise records
'   FAIL with "Expected False but received True"
'
' ERROR POLICY
'   Raises whatever TST_DP_RecordResult raises
'
' DEPENDENCIES
'   TST_DP_RecordPass
'   TST_DP_RecordFail
'
' NOTES
'   Public so the demo suites in demo/test/M_DEMO_TEST.bas record through the
'   harness (#35). It takes arguments, so it does not appear in the Macro
'   dialog
'
' Author: Daniele Penza
' Updated: 2026-12-07
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' ASSERT
'-------------------------------------------------------------------------------
    'Record the outcome of the negated condition
        If Not Condition Then
            TST_DP_RecordPass TestName, vbNullString
        Else
            TST_DP_RecordFail TestName, "Expected False but received True"
        End If

End Sub

Public Sub TST_DP_AssertBooleanResult(ByVal TestName As String, ByVal BooleanValue As Boolean)

'
'-------------------------------------------------------------------------------
'                             ASSERT BOOLEAN RESULT
'-------------------------------------------------------------------------------
' PURPOSE
'   Records a pass carrying a Boolean value, without asserting either polarity
'
' WHY THIS EXISTS
'   Some results, such as the WinAPI capability or the caller's event state,
'   depend on the host, so a suite records the value it observed without
'   failing on either answer
'
' INPUTS
'   TestName
'     Name of the check
'
'   BooleanValue
'     Value to record
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Records a PASS row whose details carry the value
'
' ERROR POLICY
'   None. Errors from TST_DP_RecordPass propagate
'
' DEPENDENCIES
'   TST_DP_RecordPass
'
' NOTES
'   None
'
' Author: Daniele Penza
' Updated: 2026-09-18
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' RECORD
'-------------------------------------------------------------------------------
    'Record the result and the Boolean value without asserting a specific polarity
        TST_DP_RecordPass TestName, "Value=" & VBA.CStr(BooleanValue)

End Sub

Public Sub TST_DP_AssertEqualsLong( _
    ByVal TestName As String, _
    ByVal ExpectedValue As Long, _
    ByVal ActualValue As Long)
'
'-------------------------------------------------------------------------------
'                              ASSERT EQUALS LONG
'-------------------------------------------------------------------------------
' PURPOSE
'   Records a pass when two Long values are equal, otherwise a failure naming
'   both
'
' WHY THIS EXISTS
'   A failed comparison is diagnosable only when the result row shows both
'   values; a bare True/False assertion would hide them
'
' INPUTS
'   TestName
'     Name written in the Test column
'   ExpectedValue
'     Value the code under test should produce
'   ActualValue
'     Value it produced
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Records PASS with "Value=<actual>" when the values are equal; otherwise
'   records FAIL with "Expected <expected> but received <actual>"
'
' ERROR POLICY
'   Raises whatever TST_DP_RecordResult raises
'
' DEPENDENCIES
'   TST_DP_RecordPass
'   TST_DP_RecordFail
'
' NOTES
'   Public so the demo suites in demo/test/M_DEMO_TEST.bas record through the
'   harness (#35). It takes arguments, so it does not appear in the Macro
'   dialog
'
' Author: Daniele Penza
' Updated: 2026-12-07
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' ASSERT
'-------------------------------------------------------------------------------
    'Record whether the two values are equal
        If ExpectedValue = ActualValue Then
            TST_DP_RecordPass TestName, "Value=" & VBA.CStr(ActualValue)
        Else
            TST_DP_RecordFail TestName, _
                "Expected " & VBA.CStr(ExpectedValue) & _
                " but received " & VBA.CStr(ActualValue)
        End If

End Sub

Public Sub TST_DP_AssertEqualsString( _
    ByVal TestName As String, _
    ByVal ExpectedValue As String, _
    ByVal ActualValue As String)
'
'-------------------------------------------------------------------------------
'                             ASSERT EQUALS STRING
'-------------------------------------------------------------------------------
' PURPOSE
'   Records a pass when two strings are equal under binary comparison,
'   otherwise a failure naming both
'
' WHY THIS EXISTS
'   Error sources, captions and names must match exactly, including case, and
'   a failed comparison must show both strings
'
' INPUTS
'   TestName
'     Name written in the Test column
'   ExpectedValue
'     String the code under test should produce
'   ActualValue
'     String it produced
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Records PASS with "Value=<actual>" when the strings are equal under
'   vbBinaryCompare; otherwise records FAIL with both strings in brackets
'
' ERROR POLICY
'   Raises whatever TST_DP_RecordResult raises
'
' DEPENDENCIES
'   TST_DP_RecordPass
'   TST_DP_RecordFail
'
' NOTES
'   Public so the demo suites in demo/test/M_DEMO_TEST.bas record through the
'   harness (#35). It takes arguments, so it does not appear in the Macro
'   dialog
'
' Author: Daniele Penza
' Updated: 2026-12-07
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' ASSERT
'-------------------------------------------------------------------------------
    'Record whether the two strings are equal under binary comparison
        If VBA.StrComp(ExpectedValue, ActualValue, vbBinaryCompare) = 0 Then
            TST_DP_RecordPass TestName, "Value=" & ActualValue
        Else
            TST_DP_RecordFail TestName, _
                "Expected [" & ExpectedValue & "] but received [" & ActualValue & "]"
        End If

End Sub

Public Sub TST_DP_AssertDateEquals( _
    ByVal TestName As String, _
    ByVal ExpectedDate As Date, _
    ByVal ActualDate As Date)
'
'-------------------------------------------------------------------------------
'                              ASSERT DATE EQUALS
'-------------------------------------------------------------------------------
' PURPOSE
'   Records a pass when two dates hold the same serial value, otherwise a
'   failure naming both
'
' WHY THIS EXISTS
'   Date assertions compare the serial value, so a date and the same date with
'   a different time are not equal
'
' INPUTS
'   TestName
'     Name of the check
'
'   ExpectedDate
'     Date the check expects
'
'   ActualDate
'     Date the code under test produced
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Compares the two dates as Double values and records a PASS or a FAIL row,
'   formatting dates as yyyy-mm-dd hh:nn:ss
'
' ERROR POLICY
'   None. Errors from the result recorders propagate
'
' DEPENDENCIES
'   TST_DP_RecordPass
'   TST_DP_RecordFail
'
' NOTES
'   None
'
' Author: Daniele Penza
' Updated: 2026-09-18
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' ASSERT
'-------------------------------------------------------------------------------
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

Public Sub TST_DP_AssertCellDateEquals( _
    ByVal TestName As String, _
    ByVal ExpectedDate As Date, _
    ByVal TargetCell As Excel.Range)
'
'-------------------------------------------------------------------------------
'                            ASSERT CELL DATE EQUALS
'-------------------------------------------------------------------------------
' PURPOSE
'   Asserts that a cell holds a date equal to the expected date. A missing cell
'   or a non-date value is recorded as a failure
'
' WHY THIS EXISTS
'   Write-back checks read the written cell, which may be missing or hold
'   something other than a date
'
' INPUTS
'   TestName
'     Name of the check
'
'   ExpectedDate
'     Date the cell should hold
'
'   TargetCell
'     Cell to read
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Records a FAIL row for a missing cell or a value VBA.IsDate rejects,
'   otherwise delegates to TST_DP_AssertDateEquals
'
' ERROR POLICY
'   None. Errors from the result recorders propagate
'
' DEPENDENCIES
'   TST_DP_AssertDateEquals
'   TST_DP_RecordFail
'
' NOTES
'   None
'
' Author: Daniele Penza
' Updated: 2026-09-18
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' VALIDATE INPUTS
'-------------------------------------------------------------------------------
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

'-------------------------------------------------------------------------------
' ASSERT
'-------------------------------------------------------------------------------
    'Delegate to the date equality assertion
        TST_DP_AssertDateEquals TestName, ExpectedDate, VBA.CDate(TargetCell.Value)

End Sub

'
'-------------------------------------------------------------------------------
'
'                                RESULT HELPERS
'
'-------------------------------------------------------------------------------
'

Public Sub TST_DP_RecordPass(ByVal TestName As String, ByVal Details As String)

'
'-------------------------------------------------------------------------------
'                                  RECORD PASS
'-------------------------------------------------------------------------------
' PURPOSE
'   Records a PASS result for the current suite
'
' WHY THIS EXISTS
'   Suites record results without naming themselves on every row
'
' INPUTS
'   TestName
'     Name of the check
'
'   Details
'     Detail text for the result row
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Records a PASS row under gTST_DP_CurrentSuite
'
' ERROR POLICY
'   None. Errors from TST_DP_RecordResult propagate
'
' DEPENDENCIES
'   TST_DP_RecordResult
'   gTST_DP_CurrentSuite
'
' NOTES
'   None
'
' Author: Daniele Penza
' Updated: 2026-09-18
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' RECORD
'-------------------------------------------------------------------------------
    'Record a PASS row for the current suite
        TST_DP_RecordResult TST_DP_PASS_TEXT, gTST_DP_CurrentSuite, TestName, Details

End Sub

Public Sub TST_DP_RecordFail(ByVal TestName As String, ByVal Details As String)

'
'-------------------------------------------------------------------------------
'                                  RECORD FAIL
'-------------------------------------------------------------------------------
' PURPOSE
'   Records a FAIL result for the current suite
'
' WHY THIS EXISTS
'   Assertion helpers and suite error handlers report a failure the same way,
'   under the suite that is running
'
' INPUTS
'   TestName
'     Name written in the Test column
'   Details
'     Text written in the Details column
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Writes one FAIL row with gTST_DP_CurrentSuite as the suite name
'
' ERROR POLICY
'   Raises whatever TST_DP_RecordResult raises
'
' DEPENDENCIES
'   TST_DP_RecordResult
'   gTST_DP_CurrentSuite
'
' NOTES
'   Public so the demo suites in demo/test/M_DEMO_TEST.bas record through the
'   harness (#35). It takes arguments, so it does not appear in the Macro
'   dialog
'
' Author: Daniele Penza
' Updated: 2026-12-07
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' RECORD
'-------------------------------------------------------------------------------
    'Record a FAIL row for the current suite
        TST_DP_RecordResult TST_DP_FAIL_TEXT, gTST_DP_CurrentSuite, TestName, Details

End Sub

Public Sub TST_DP_RecordInfo( _
    ByVal SuiteName As String, _
    ByVal TestName As String, _
    ByVal Details As String)
'
'-------------------------------------------------------------------------------
'                                  RECORD INFO
'-------------------------------------------------------------------------------
' PURPOSE
'   Records an INFO result for the given suite
'
' WHY THIS EXISTS
'   Information rows document conditions that are neither a pass nor a
'   failure, such as a run's header or a host anomaly
'
' INPUTS
'   SuiteName
'     Suite the row belongs to
'
'   TestName
'     Name of the row
'
'   Details
'     Detail text for the row
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Records an INFO row under SuiteName
'
' ERROR POLICY
'   None. Errors from TST_DP_RecordResult propagate
'
' DEPENDENCIES
'   TST_DP_RecordResult
'
' NOTES
'   An INFO row does not change the run counters
'
' Author: Daniele Penza
' Updated: 2026-09-18
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' RECORD
'-------------------------------------------------------------------------------
    'Record an INFO row for the given suite
        TST_DP_RecordResult TST_DP_INFO_TEXT, SuiteName, TestName, Details

End Sub

Public Sub TST_DP_RecordResult( _
    ByVal ResultText As String, _
    ByVal SuiteName As String, _
    ByVal TestName As String, _
    ByVal Details As String)
'
'-------------------------------------------------------------------------------
'                                 RECORD RESULT
'-------------------------------------------------------------------------------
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
'   and writes a result row to the result worksheet when it is available. The row
'   is written with Application events off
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
'   A change of the result worksheet is an event for every copy that runs. With
'   events on, the timestamp would draw the grid icon to that sheet
'
' Author: Daniele Penza
' Updated: 2027-01-02
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME             As String = "M_cDP_TestSupport.TST_DP_RecordResult"    'Current procedure name

    Dim ResultLine              As String   'Immediate Window result line
    Dim RecordErrorNumber       As Long     'Captured worksheet-write error number
    Dim SavedEvents             As Boolean      'EnableEvents before the row is written
    Dim RecordErrorDescription  As String   'Captured worksheet-write error description

'-------------------------------------------------------------------------------
' UPDATE COUNTERS
'-------------------------------------------------------------------------------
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

'-------------------------------------------------------------------------------
' WRITE IMMEDIATE WINDOW
'-------------------------------------------------------------------------------
    'Build the Immediate Window result line
        ResultLine = ResultText & _
            " | " & SuiteName & _
            " | " & TestName & _
            IIf(VBA.Len(Details) > 0, " | " & Details, vbNullString)
    'Write the result line to the Immediate Window
        Debug.Print ResultLine

'-------------------------------------------------------------------------------
' WRITE RESULT SHEET
'-------------------------------------------------------------------------------
    'Exit when no result sheet is available
        If mTST_DP_ResultSheet Is Nothing Then Exit Sub

    'Attempt to write the result row, unseen by the copies that are under test
        SavedEvents = Excel.Application.EnableEvents
        On Error GoTo ResultSheetFail
        Excel.Application.EnableEvents = False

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

    'Restore the event state and normal error handling
        Excel.Application.EnableEvents = SavedEvents
        On Error GoTo 0

'-------------------------------------------------------------------------------
' EXIT PROCEDURE
'-------------------------------------------------------------------------------
    'Exit after successful recording
        Exit Sub

'-------------------------------------------------------------------------------
' ERROR HANDLER
'-------------------------------------------------------------------------------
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
    'Restore the event state and normal error handling
        Excel.Application.EnableEvents = SavedEvents
        On Error GoTo 0

End Sub

Private Sub TST_DP_CheckCleanupStep(ByVal StepName As String)

'
'-------------------------------------------------------------------------------
'                              CHECK CLEANUP STEP
'-------------------------------------------------------------------------------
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
'   gTST_DP_CleanupFails
'   mTST_DP_CleanupDetail
'
' NOTES
'   The caller stays under On Error Resume Next across the whole teardown. This
'   routine reads Err before clearing it, so it must be called immediately after
'   the step it checks
'
' Author: Daniele Penza
' Updated: 2026-08-22
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME         As String = "M_cDP_TestSupport.TST_DP_CheckCleanupStep" 'Current procedure name

    Dim ErrorNumber         As Long         'Captured error number
    Dim ErrorDescription    As String       'Captured error description
    Dim IsInjected          As Boolean      'True when the failure was staged by a self-check

'-------------------------------------------------------------------------------
' CAPTURE STEP OUTCOME
'-------------------------------------------------------------------------------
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

'-------------------------------------------------------------------------------
' RECORD FAILURE
'-------------------------------------------------------------------------------
    'Count the failed cleanup step
        gTST_DP_CleanupFails = gTST_DP_CleanupFails + 1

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

'-------------------------------------------------------------------------------
' CLEAR FOR THE NEXT STEP
'-------------------------------------------------------------------------------
    'Clear the error so the following cleanup steps still run
        Err.Clear

End Sub

Private Sub TST_DP_VerifyFinalState(ByRef AppSnapshot As TRegDPApplicationSnapshot)

'
'-------------------------------------------------------------------------------
'                              VERIFY FINAL STATE
'-------------------------------------------------------------------------------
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
' Author: Daniele Penza
' Updated: 2026-08-22
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME         As String = "M_cDP_TestSupport.TST_DP_VerifyFinalState" 'Current procedure name

    Dim ManagerPresent      As Boolean          'True when a manager exists after teardown
    Dim MenuControlCount    As Long             'DatePicker context-menu controls left behind
    Dim StatusBarText       As String           'Status bar contents after teardown
    Dim LeftLoaded          As Boolean          'True when the picker form is still loaded
    Dim IconCount           As Long             'DatePicker shapes still present
    Dim WS                  As Excel.Worksheet  'Worksheet scan variable
    Dim Shp                 As Excel.Shape      'Shape scan variable

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
    'Suppress verification errors so teardown always completes
        On Error Resume Next

'-------------------------------------------------------------------------------
' VERIFY PICKER FORM
'-------------------------------------------------------------------------------
    'Resolve whether the picker form is still loaded
        LeftLoaded = False
        If Not gDP_Manager Is Nothing Then LeftLoaded = gDP_Manager.Is_PickerLoaded
        Err.Clear

    'Record a form left loaded after the run
        If LeftLoaded Then
            gTST_DP_CleanupFails = gTST_DP_CleanupFails + 1
            TST_DP_RecordResult TST_DP_FAIL_TEXT, "Cleanup", "Final state", _
                "DatePicker form is still loaded after teardown"
        End If

'-------------------------------------------------------------------------------
' VERIFY GRID ICONS
'-------------------------------------------------------------------------------
    'Count DatePicker shapes left on the host workbook
        IconCount = 0
        If Not gTST_DP_HostWorkbook Is Nothing Then
            For Each WS In gTST_DP_HostWorkbook.Worksheets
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
            gTST_DP_CleanupFails = gTST_DP_CleanupFails + 1
            TST_DP_RecordResult TST_DP_FAIL_TEXT, "Cleanup", "Final state", _
                VBA.CStr(IconCount) & " DatePicker grid icon shapes remain after teardown"
        End If

'-------------------------------------------------------------------------------
' VERIFY APPLICATION STATE
'-------------------------------------------------------------------------------
    'Record an Application event state that does not match the pre-run snapshot
        If Excel.Application.EnableEvents <> AppSnapshot.EnableEvents Then
            gTST_DP_CleanupFails = gTST_DP_CleanupFails + 1
            TST_DP_RecordResult TST_DP_FAIL_TEXT, "Cleanup", "Final state", _
                "Application.EnableEvents was not restored to its pre-run value"
        End If

    'Record a screen updating state that does not match the pre-run snapshot
        If Excel.Application.ScreenUpdating <> AppSnapshot.ScreenUpdating Then
            gTST_DP_CleanupFails = gTST_DP_CleanupFails + 1
            TST_DP_RecordResult TST_DP_FAIL_TEXT, "Cleanup", "Final state", _
                "Application.ScreenUpdating was not restored. Expected " & _
                VBA.CStr(AppSnapshot.ScreenUpdating) & _
                " but found " & VBA.CStr(Excel.Application.ScreenUpdating)
        End If

    'Record an alert state that does not match the pre-run snapshot
        If Excel.Application.DisplayAlerts <> AppSnapshot.DisplayAlerts Then
            gTST_DP_CleanupFails = gTST_DP_CleanupFails + 1
            TST_DP_RecordResult TST_DP_FAIL_TEXT, "Cleanup", "Final state", _
                "Application.DisplayAlerts was not restored. Expected " & _
                VBA.CStr(AppSnapshot.DisplayAlerts) & _
                " but found " & VBA.CStr(Excel.Application.DisplayAlerts)
        End If

    'Record a calculation mode that does not match the pre-run snapshot
        If Excel.Application.Calculation <> AppSnapshot.CalculationMode Then
            gTST_DP_CleanupFails = gTST_DP_CleanupFails + 1
            TST_DP_RecordResult TST_DP_FAIL_TEXT, "Cleanup", "Final state", _
                "Application.Calculation was not restored. Expected " & _
                VBA.CStr(AppSnapshot.CalculationMode) & _
                " but found " & VBA.CStr(Excel.Application.Calculation)
        End If

    'Record a manager state that does not match the pre-run condition. The
    'harness restores it as a cleanup step; this proves the restore took effect
        ManagerPresent = Not (gDP_Manager Is Nothing)
        If ManagerPresent <> mTST_DP_HadManager Then
            gTST_DP_CleanupFails = gTST_DP_CleanupFails + 1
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
            gTST_DP_CleanupFails = gTST_DP_CleanupFails + 1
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
            gTST_DP_CleanupFails = gTST_DP_CleanupFails + 1
            TST_DP_RecordResult TST_DP_FAIL_TEXT, "Cleanup", "Final state", _
                "Application.StatusBar still shows the harness message: " & StatusBarText
        End If

'-------------------------------------------------------------------------------
' CLEAN EXIT
'-------------------------------------------------------------------------------
    'Release object references
        Set WS = Nothing
        Set Shp = Nothing
    'Clear any suppressed verification error
        Err.Clear

End Sub

Private Function TST_DP_ResolveRunState() As String

'
'-------------------------------------------------------------------------------
'                               RESOLVE RUN STATE
'-------------------------------------------------------------------------------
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
'   gTST_DP_CleanupFails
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
' Author: Daniele Penza
' Updated: 2026-08-22
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' RESOLVE STATE
'-------------------------------------------------------------------------------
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
        If gTST_DP_CleanupFails > 0 Then
            TST_DP_ResolveRunState = TST_DP_STATE_FAIL_CLEANUP
            Exit Function
        End If

    'Report a clean run
        TST_DP_ResolveRunState = TST_DP_STATE_PASS

End Function

Private Sub TST_DP_WriteSummary()

'
'-------------------------------------------------------------------------------
'                                 WRITE SUMMARY
'-------------------------------------------------------------------------------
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
' Author: Daniele Penza
' Updated: 2026-11-15
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' WRITE IMMEDIATE WINDOW SUMMARY
'-------------------------------------------------------------------------------
    'Record the run summary as an INFO result
        TST_DP_RecordInfo "Harness", "Summary", _
            "State=" & TST_DP_ResolveRunState() & _
            "; Run=" & VBA.CStr(mTST_DP_RunCount) & _
            "; Passed=" & VBA.CStr(mTST_DP_PassCount) & _
            "; Failed=" & VBA.CStr(mTST_DP_FailCount) & _
            "; CleanupFailures=" & VBA.CStr(gTST_DP_CleanupFails)

    'Record the suites dispatched and completed, so evidence can show that every
    'dispatched suite returned
        TST_DP_RecordInfo "Harness", "Suites", _
            "Dispatched=" & VBA.CStr(mTST_DP_SuitesDispatched) & _
            "; Completed=" & VBA.CStr(mTST_DP_SuitesCompleted)

    'Record the first cleanup failure detail so the summary is actionable
        If VBA.Len(mTST_DP_CleanupDetail) <> 0 Then
            TST_DP_RecordInfo "Harness", "Cleanup", mTST_DP_CleanupDetail
        End If

'-------------------------------------------------------------------------------
' WRITE RESULT SHEET SUMMARY
'-------------------------------------------------------------------------------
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
'-------------------------------------------------------------------------------
'
'                               WORKSHEET HELPERS
'
'-------------------------------------------------------------------------------
'

Private Function TST_DP_GetHostWorkbook() As Excel.Workbook

'
'-------------------------------------------------------------------------------
'                               GET HOST WORKBOOK
'-------------------------------------------------------------------------------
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
' BEHAVIOR
'   Uses ThisWorkbook when ThisWorkbook.Windows.Count is above zero, otherwise
'   ActiveWorkbook when there is one, otherwise ThisWorkbook
'
' ERROR POLICY
'   Best-effort. Returns Nothing only when all paths fail
'
' DEPENDENCIES
'   ThisWorkbook, Excel.Application.ActiveWorkbook
'
' NOTES
'   Called by TST_DP_RunPack and TST_DP_PrintEnvironment
'
' Author: Daniele Penza
' Updated: 2026-05-26
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
    'Suppress workbook-resolution failures
        On Error Resume Next

'-------------------------------------------------------------------------------
' PREFER THISWORKBOOK WHEN VISIBLE
'-------------------------------------------------------------------------------
    'Use ThisWorkbook when it has a visible Excel window
        If ThisWorkbook.Windows.Count > 0 Then
            Set TST_DP_GetHostWorkbook = ThisWorkbook
        End If

'-------------------------------------------------------------------------------
' FALL BACK TO ACTIVEWORKBOOK
'-------------------------------------------------------------------------------
    'Use ActiveWorkbook when ThisWorkbook is not a visible workbook host
        If TST_DP_GetHostWorkbook Is Nothing Then
            If Not Excel.Application.ActiveWorkbook Is Nothing Then
                Set TST_DP_GetHostWorkbook = Excel.Application.ActiveWorkbook
            End If
        End If

'-------------------------------------------------------------------------------
' FINAL FALLBACK
'-------------------------------------------------------------------------------
    'Fall back to ThisWorkbook when ActiveWorkbook is unavailable
        If TST_DP_GetHostWorkbook Is Nothing Then
            Set TST_DP_GetHostWorkbook = ThisWorkbook
        End If

'-------------------------------------------------------------------------------
' EXIT
'-------------------------------------------------------------------------------
    'Clear any suppressed resolution error
        Err.Clear

    'Restore normal error handling
        On Error GoTo 0

End Function

Private Sub TST_DP_BuildResultSheet(ByVal HostWorkbook As Excel.Workbook)

'
'-------------------------------------------------------------------------------
'                         BUILD THE RESULT SHEET LAYOUT
'-------------------------------------------------------------------------------
' PURPOSE
'   Creates or resets the result worksheet in the host workbook and lays out
'   its title bands, column widths and frozen header rows
'
' WHY THIS EXISTS
'   The harness built this sheet with DEMO_Sheet_BuildTemplate from the demo
'   builder, so the core regression package did not compile without demo/
'   (#35). The result sheet needs a clean sheet and a readable layout, not the
'   demo template engine
'
' INPUTS
'   HostWorkbook
'     Workbook that receives the result sheet
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   - Resolves TST_DP_RESULTS by name, ignoring case as Excel does, or adds it
'     after the last worksheet
'   - Deletes its shapes and tables, unmerges and clears every cell, and
'     removes validation, comments and notes, so no earlier run's rows survive
'   - Unhides every row and column, resets sizes, then sets the base font,
'     the column widths and the row heights
'   - Writes the title band in row 1 and the subtitle band in row 2
'   - When the host workbook is the active workbook, hides the gridlines,
'     freezes the rows above the first result row and returns to the sheet
'     that was active
'
' ERROR POLICY
'   Raises to the caller, which reports a setup failure. Removing validation,
'   comments and notes, and returning to the previously active sheet, are
'   best-effort
'
' DEPENDENCIES
'   TST_DP_RESULT_SHEET_NAME
'   TST_DP_RESULT_FIRST_ROW
'   TST_DP_RESULT_TITLE
'   TST_DP_RESULT_SUBTITLE
'
' NOTES
'   The layout is the one DEMO_Sheet_BuildTemplate produced for this sheet:
'   columns A:B narrow, C:M wide, N a separator, the same bands and freeze row.
'   The summary stays in J:K, where Certify-Excel.ps1 reads it
'
'   Demo-only presentation is left out: the columns after N stay visible, the
'   tab is not coloured, and the formula bar, headings and scroll bars are not
'   changed
'
' Author: Daniele Penza
' Updated: 2026-12-07
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME     As String = "M_cDP_TestSupport.TST_DP_BuildResultSheet" 'Current procedure name

    Dim WS              As Excel.Worksheet  'Result worksheet
    Dim Candidate       As Excel.Worksheet  'Worksheet compared by name
    Dim PriorSheet      As Object           'Sheet active before the view change
    Dim ItemIndex       As Long             'Reverse index over shapes and tables

'-------------------------------------------------------------------------------
' RESOLVE THE RESULT SHEET
'-------------------------------------------------------------------------------
    'Reuse an existing result sheet, matching the name as Excel does
        For Each Candidate In HostWorkbook.Worksheets
            If VBA.StrComp(Candidate.Name, TST_DP_RESULT_SHEET_NAME, vbTextCompare) = 0 Then
                Set WS = Candidate
                Exit For
            End If
        Next Candidate
    'Add the result sheet after the last worksheet when it does not exist
        If WS Is Nothing Then
            Set WS = HostWorkbook.Worksheets.Add( _
                After:=HostWorkbook.Worksheets(HostWorkbook.Worksheets.Count))
            WS.Name = TST_DP_RESULT_SHEET_NAME
        End If

'-------------------------------------------------------------------------------
' CLEAR EARLIER CONTENT
'-------------------------------------------------------------------------------
    'Delete the shapes left on the sheet
        For ItemIndex = WS.Shapes.Count To 1 Step -1
            WS.Shapes(ItemIndex).Delete
        Next ItemIndex
    'Delete the tables left on the sheet
        For ItemIndex = WS.ListObjects.Count To 1 Step -1
            WS.ListObjects(ItemIndex).Delete
        Next ItemIndex
    'Unmerge and clear every cell, with its formats and conditional formats
        WS.Cells.UnMerge
        WS.Cells.Clear
    'Remove validation, comments and notes. Each raises when there is none
        On Error Resume Next
        WS.Cells.Validation.Delete
        WS.Cells.ClearComments
        WS.Cells.ClearNotes
        Err.Clear
        On Error GoTo 0

'-------------------------------------------------------------------------------
' LAY OUT THE SHEET
'-------------------------------------------------------------------------------
    'Unhide every row and column and reset the sizes an earlier layout left
        WS.Rows.Hidden = False
        WS.Columns.Hidden = False
        WS.Cells.ColumnWidth = 8.43
        WS.Cells.RowHeight = 15
    'Apply the base font and alignment
        With WS.Cells
            .Font.Name = "Aptos"
            .Font.Size = 9
            .HorizontalAlignment = xlLeft
            .VerticalAlignment = xlCenter
        End With
    'Size the margin, result and summary, and separator columns
        WS.Columns("A:B").ColumnWidth = 2
        WS.Columns("C:M").ColumnWidth = 20
        WS.Columns("N:N").ColumnWidth = 2
    'Size the title, subtitle and body rows
        WS.Rows(1).RowHeight = 24
        WS.Rows(2).RowHeight = 28
        WS.Rows("3:1000").RowHeight = 20

'-------------------------------------------------------------------------------
' WRITE THE TITLE BANDS
'-------------------------------------------------------------------------------
    'Write the title band
        WS.Range("B1").Value = TST_DP_RESULT_TITLE
        With WS.Range("B1:M1")
            .Interior.Color = TST_DP_TITLE_FILL
            .Font.Color = TST_DP_TITLE_FONT
            .Font.Bold = True
            .Font.Size = 14
        End With
    'Write the subtitle band
        WS.Range("B2").Value = TST_DP_RESULT_SUBTITLE
        With WS.Range("B2:M2")
            .Interior.Color = TST_DP_SUBTITLE_FILL
            .Font.Color = TST_DP_SUBTITLE_FONT
            .Font.Bold = True
            .Font.Size = 16
        End With

'-------------------------------------------------------------------------------
' SET THE WINDOW VIEW
'-------------------------------------------------------------------------------
    'Change the window only when it shows the host workbook
        If HostWorkbook Is Excel.Application.ActiveWorkbook Then
            'Remember the active sheet so the caller's view comes back
            Set PriorSheet = HostWorkbook.ActiveSheet
            'Hide the gridlines and freeze the rows above the first result row
            WS.Activate
            With Excel.Application.ActiveWindow
                .DisplayGridlines = False
                .FreezePanes = False
                .SplitColumn = 0
                WS.Cells(TST_DP_RESULT_FIRST_ROW, 1).Select
                .FreezePanes = True
            End With
            'Return to the sheet that was active, on a best-effort basis
            On Error Resume Next
            If Not PriorSheet Is Nothing Then PriorSheet.Activate
            Err.Clear
            On Error GoTo 0
        End If

'-------------------------------------------------------------------------------
' RELEASE REFERENCES
'-------------------------------------------------------------------------------
    'Release object references
        Set PriorSheet = Nothing
        Set Candidate = Nothing
        Set WS = Nothing

End Sub

Private Sub TST_DP_PrepareResultSheet(ByVal HostWorkbook As Excel.Workbook)

'
'-------------------------------------------------------------------------------
'                             PREPARE RESULT SHEET
'-------------------------------------------------------------------------------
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
' DEPENDENCIES
'   TST_DP_RESULT_SHEET_NAME, TST_DP_RESULT_FIRST_ROW, the TST_DP_COL_*
'   constants, mTST_DP_ResultSheet, mTST_DP_NextResultRow
'
' NOTES
'   The sheet is built earlier by TST_DP_BuildResultSheet in TST_DP_RunPack;
'   this routine only resolves it by name. Called by TST_DP_RunAllInternal
'
' Author: Daniele Penza
' Updated: 2026-05-14
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' RESOLVE RESULT SHEET
'-------------------------------------------------------------------------------
    'Resolve the result sheet from the host workbook
        Set mTST_DP_ResultSheet = HostWorkbook.Worksheets(TST_DP_RESULT_SHEET_NAME)

'-------------------------------------------------------------------------------
' WRITE HEADER ROW
'-------------------------------------------------------------------------------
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

'-------------------------------------------------------------------------------
' ACTIVATE AND RESET POINTER
'-------------------------------------------------------------------------------
    'Activate the result sheet and select the first data cell
        mTST_DP_ResultSheet.Activate
        mTST_DP_ResultSheet.Cells(TST_DP_RESULT_FIRST_ROW, TST_DP_COL_SEQ).Select
    'Reset the result row pointer
        mTST_DP_NextResultRow = TST_DP_RESULT_FIRST_ROW

End Sub

Private Sub TST_DP_PrepareScratchSheet(ByVal HostWorkbook As Excel.Workbook)

'
'-------------------------------------------------------------------------------
'                           PREPARE SCRATCH WORKSHEET
'-------------------------------------------------------------------------------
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
'   Nothing. Publishes gTST_DP_ScratchSheet on success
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
' Author: Daniele Penza
' Updated: 2026-08-23
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME         As String = "M_cDP_TestSupport.TST_DP_PrepareScratchSheet"  'Current procedure name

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

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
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
        Set gTST_DP_ScratchSheet = Nothing
    'Reset the setup diagnostics
        mTST_DP_ScratchAddBefore = 0
        mTST_DP_ScratchAddAfter = 0
        mTST_DP_ScratchAddOrphan = VBA.vbNullString

'-------------------------------------------------------------------------------
' REMOVE PREVIOUS SCRATCH WORKSHEET
'-------------------------------------------------------------------------------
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

'-------------------------------------------------------------------------------
' SNAPSHOT WORKSHEET IDENTITY
'-------------------------------------------------------------------------------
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

'-------------------------------------------------------------------------------
' ADD SCRATCH WORKSHEET
'-------------------------------------------------------------------------------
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
        Set gTST_DP_ScratchSheet = CreatedSheet

'-------------------------------------------------------------------------------
' NAME AND INITIALIZE
'-------------------------------------------------------------------------------
    'Track the current operation
        HandlerStep = "Name scratch worksheet"
        CreatedSheet.Name = TST_DP_SCRATCH_SHEET_NAME
    'Track the current operation
        HandlerStep = "Initialize scratch worksheet"
        CreatedSheet.Range("A1").Value = "DatePicker regression scratch sheet"
    'Track the current operation
        HandlerStep = "Format scratch worksheet"
        CreatedSheet.Columns("A:J").ColumnWidth = 16

'-------------------------------------------------------------------------------
' ACTIVATE
'-------------------------------------------------------------------------------
    'Track the current operation
        HandlerStep = "Activate scratch worksheet"
    'Use the harness activation helper rather than a raw Activate
        TST_DP_ActivateWorksheetForTest CreatedSheet

'-------------------------------------------------------------------------------
' EXIT PROCEDURE
'-------------------------------------------------------------------------------
    'Release local references. The module-level reference stays authoritative
        Set CreatedSheet = Nothing
        Set WorksheetsBefore = Nothing
    'Exit after successful setup
        Exit Sub

'-------------------------------------------------------------------------------
' ERROR HANDLER
'-------------------------------------------------------------------------------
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

'-------------------------------------------------------------------------------
' ADOPT A PARTIAL SUCCESS
'-------------------------------------------------------------------------------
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
                    Set gTST_DP_ScratchSheet = CleanupCandidate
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

'-------------------------------------------------------------------------------
' REMOVE AN UNUSABLE CANDIDATE
'-------------------------------------------------------------------------------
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
        Set gTST_DP_ScratchSheet = Nothing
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
'-------------------------------------------------------------------------------
'                             ANY SHEET NAME EXISTS
'-------------------------------------------------------------------------------
' PURPOSE
'   Reports whether any sheet of that name exists, of any type.
'
' WHY THIS EXISTS
'   Worksheets and chart sheets share one name namespace, so a worksheet-only
'   lookup can report a name free while a rename to it still fails.
'
' INPUTS
'   HostWorkbook
'     Workbook to search. Nothing returns False
'
'   SheetName
'     Sheet name to look up
'
' RETURNS
'   True when HostWorkbook.Sheets(SheetName) resolves to a sheet of any type.
'   False when it does not, or when HostWorkbook is Nothing
'
' BEHAVIOR
'   Resolves HostWorkbook.Sheets(SheetName) with errors suppressed and reports
'   whether a sheet came back
'
' ERROR POLICY
'   Never raises. Lookup errors are suppressed and cleared
'
' DEPENDENCIES
'   Excel.Workbook.Sheets
'
' NOTES
'   Called by TST_DP_PrepareScratchSheet to confirm that the scratch sheet name
'   is free after the previous scratch worksheet was deleted
'
' Author: Daniele Penza
' Updated: 2026-09-18
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Dim SheetObject     As Object       'Resolved sheet of any type

'-------------------------------------------------------------------------------
' RESOLVE
'-------------------------------------------------------------------------------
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

Public Function TST_DP_WorksheetReferenceIsLive( _
    ByVal Candidate As Excel.Worksheet) As Boolean
'
'-------------------------------------------------------------------------------
'                          WORKSHEET REFERENCE IS LIVE
'-------------------------------------------------------------------------------
' PURPOSE
'   Reports whether a worksheet reference still points at a sheet that exists.
'
' WHY THIS EXISTS
'   "Not Candidate Is Nothing" tests the variable, not the object. A reference to
'   a deleted worksheet passes that test and raises on use.
'
' INPUTS
'   Candidate
'     Worksheet reference to probe
'
' RETURNS
'   True when Candidate is set and its Name can be read; False otherwise
'
' BEHAVIOR
'   Reads Candidate.Name with errors suppressed and reports whether the read
'   succeeded
'
' ERROR POLICY
'   Never raises. Probe errors are suppressed and cleared
'
' DEPENDENCIES
'   Excel object model
'
' NOTES
'   None
'
' Author: Daniele Penza
' Updated: 2026-09-18
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME     As String = "M_cDP_TestSupport.TST_DP_WorksheetReferenceIsLive" 'Current procedure name

    Dim ProbeName       As String       'Probed worksheet name, discarded

'-------------------------------------------------------------------------------
' PROBE
'-------------------------------------------------------------------------------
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
'-------------------------------------------------------------------------------
'                          WORKSHEET SNAPSHOT CONTAINS
'-------------------------------------------------------------------------------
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
' Author: Daniele Penza
' Updated: 2026-09-18
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME     As String = "M_cDP_TestSupport.TST_DP_WorksheetSnapshotContains"    'Current procedure name

    Dim Existing        As Excel.Worksheet  'Current snapshot entry

'-------------------------------------------------------------------------------
' COMPARE BY IDENTITY
'-------------------------------------------------------------------------------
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

Public Function TST_DP_FindNewWorksheets( _
    ByVal HostWorkbook As Excel.Workbook, _
    ByVal Snapshot As Collection) As Collection
'
'-------------------------------------------------------------------------------
'                              FIND NEW WORKSHEETS
'-------------------------------------------------------------------------------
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
' Author: Daniele Penza
' Updated: 2026-09-18
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME     As String = "M_cDP_TestSupport.TST_DP_FindNewWorksheets"    'Current procedure name

    Dim ResultList      As Collection       'Worksheets absent from the snapshot
    Dim WS              As Excel.Worksheet  'Current worksheet while scanning

'-------------------------------------------------------------------------------
' COLLECT
'-------------------------------------------------------------------------------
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

Public Sub TST_DP_ActivateWorksheetForTest(ByVal TargetSheet As Excel.Worksheet)

'
'-------------------------------------------------------------------------------
'                          ACTIVATE WORKSHEET FOR TEST
'-------------------------------------------------------------------------------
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
' Author: Daniele Penza
' Updated: 2026-05-26
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME     As String = "M_cDP_TestSupport.TST_DP_ActivateWorksheetForTest" 'Current procedure name

    Dim HostWorkbook    As Excel.Workbook       'Parent workbook of the target sheet

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
    'Enable controlled error handling
        On Error GoTo ErrorHandler

'-------------------------------------------------------------------------------
' VALIDATE INPUTS
'-------------------------------------------------------------------------------
    'Reject a missing worksheet reference
        If TargetSheet Is Nothing Then
            Err.Raise vbObjectError + 513, PROC_NAME, "TargetSheet cannot be Nothing"
        End If

'-------------------------------------------------------------------------------
' RESOLVE PARENT WORKBOOK
'-------------------------------------------------------------------------------
    'Resolve the parent workbook
        Set HostWorkbook = TargetSheet.Parent
    'Reject a missing parent workbook
        If HostWorkbook Is Nothing Then
            Err.Raise vbObjectError + 514, PROC_NAME, "TargetSheet parent workbook is not available"
        End If

'-------------------------------------------------------------------------------
' DISABLE EVENTS
'-------------------------------------------------------------------------------
    'Disable Excel events before workbook or worksheet activation
        Excel.Application.EnableEvents = False

'-------------------------------------------------------------------------------
' ENSURE SHEET IS VISIBLE
'-------------------------------------------------------------------------------
    'Make the target sheet visible before activation
        If TargetSheet.Visible <> xlSheetVisible Then
            TargetSheet.Visible = xlSheetVisible
        End If

'-------------------------------------------------------------------------------
' ACTIVATE WORKBOOK WINDOW
'-------------------------------------------------------------------------------
    'Activate the parent workbook window when one is available
        If HostWorkbook.Windows.Count > 0 Then
            HostWorkbook.Windows(1).Activate
        Else
            Err.Raise vbObjectError + 515, PROC_NAME, _
                "Parent workbook has no visible window"
        End If

'-------------------------------------------------------------------------------
' ACTIVATE WORKSHEET
'-------------------------------------------------------------------------------
    'Activate the requested worksheet
        TargetSheet.Activate

'-------------------------------------------------------------------------------
' EXIT PROCEDURE
'-------------------------------------------------------------------------------
CleanExit:
    'Release object references
        Set HostWorkbook = Nothing
    'Exit before the error handler
        Exit Sub

'-------------------------------------------------------------------------------
' ERROR HANDLER
'-------------------------------------------------------------------------------
ErrorHandler:
    'Release object references
        Set HostWorkbook = Nothing
    'Raise a descriptive activation error
        Err.Raise Err.Number, PROC_NAME, _
            "Worksheet activation for test failed: " & Err.Description

End Sub

Private Sub TST_DP_DeleteScratchSheet()

'
'-------------------------------------------------------------------------------
'                             DELETE SCRATCH SHEET
'-------------------------------------------------------------------------------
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
' DEPENDENCIES
'   TST_DP_DeleteWorksheetIfExists, gTST_DP_HostWorkbook, gTST_DP_ScratchSheet,
'   TST_DP_SCRATCH_SHEET_NAME
'
' NOTES
'   Called from the CleanExit path of TST_DP_RunAllInternal, which runs under
'   On Error Resume Next and checks the step with TST_DP_CheckCleanupStep
'
' Author: Daniele Penza
' Updated: 2026-05-14
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DELETE AND RELEASE
'-------------------------------------------------------------------------------
    'Delete the scratch sheet if the host workbook is available
        If Not gTST_DP_HostWorkbook Is Nothing Then
            TST_DP_DeleteWorksheetIfExists gTST_DP_HostWorkbook, TST_DP_SCRATCH_SHEET_NAME
        End If
    'Release the module-level scratch sheet reference
        Set gTST_DP_ScratchSheet = Nothing

End Sub

Public Sub TST_DP_DeleteWorksheetIfExists( _
    ByVal HostWorkbook As Excel.Workbook, _
    ByVal SheetName As String)
'
'-------------------------------------------------------------------------------
'                          DELETE WORKSHEET IF EXISTS
'-------------------------------------------------------------------------------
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
' DEPENDENCIES
'   Excel object model
'
' NOTES
'   The caller is responsible for DisplayAlerts: Worksheet.Delete asks for
'   confirmation when alerts are on
'
' Author: Daniele Penza
' Updated: 2026-05-14
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME     As String = "M_cDP_TestSupport.TST_DP_DeleteWorksheetIfExists"  'Current procedure name

    Dim TargetSheet     As Excel.Worksheet  'Worksheet to delete

'-------------------------------------------------------------------------------
' RESOLVE AND DELETE
'-------------------------------------------------------------------------------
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
'-------------------------------------------------------------------------------
'
'                                 STATE HELPERS
'
'-------------------------------------------------------------------------------
'

Private Sub TST_DP_CaptureSettings(ByRef Snapshot As TRegDPSettingsSnapshot)

'
'-------------------------------------------------------------------------------
'                               CAPTURE SETTINGS
'-------------------------------------------------------------------------------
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
' Author: Daniele Penza
' Updated: 2027-01-04
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' ENSURE SETTINGS ARE LOADED
'-------------------------------------------------------------------------------
    'Ensure settings are in memory before capturing them
        M_Settings_EnsureLoaded

'-------------------------------------------------------------------------------
' CAPTURE SETTINGS STATE
'-------------------------------------------------------------------------------
    'Copy every setting and transient value into the snapshot
        Snapshot.ShowRightClick = gDP_ShowRightClick
        Snapshot.ShowGridIcon = gDP_ShowGridIcon
        Snapshot.OpenOnDoubleClick = gDP_OpenOnDoubleClick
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
'-------------------------------------------------------------------------------
'                               RESTORE SETTINGS
'-------------------------------------------------------------------------------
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
' Author: Daniele Penza
' Updated: 2027-01-04
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' RESTORE SETTINGS STATE
'-------------------------------------------------------------------------------
    'Copy every setting and transient value back from the snapshot
        gDP_ShowRightClick = Snapshot.ShowRightClick
        gDP_ShowGridIcon = Snapshot.ShowGridIcon
        gDP_OpenOnDoubleClick = Snapshot.OpenOnDoubleClick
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

'-------------------------------------------------------------------------------
' PERSIST AND SYNCHRONIZE
'-------------------------------------------------------------------------------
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
'-------------------------------------------------------------------------------
'                           CAPTURE APPLICATION STATE
'-------------------------------------------------------------------------------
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
' BEHAVIOR
'   In order:
'     - Copies ScreenUpdating, EnableEvents, DisplayAlerts and Calculation into
'       Snapshot
'     - Records whether the StatusBar is Excel-owned (it returns False)
'     - Copies the StatusBar text when it is text-owned
'
' ERROR POLICY
'   No handler of its own: an error propagates to TST_DP_RunAllInternal, which
'   names the step through HandlerStep
'
' DEPENDENCIES
'   Excel.Application, TRegDPApplicationSnapshot
'
' NOTES
'   Snapshot.StatusBarText is left unchanged when the StatusBar is Excel-owned.
'   TST_DP_RestoreApplicationState puts back what this captures
'
' Author: Daniele Penza
' Updated: 2026-05-14
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' CAPTURE APPLICATION STATE
'-------------------------------------------------------------------------------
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
'-------------------------------------------------------------------------------
'                          PREPARE APPLICATION FOR RUN
'-------------------------------------------------------------------------------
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
' BEHAVIOR
'   Turns ScreenUpdating, EnableEvents and DisplayAlerts off and sets the
'   StatusBar to TST_DP_STATUS_BAR_TEXT
'
' ERROR POLICY
'   No handler of its own: an error propagates to TST_DP_RunAllInternal, which
'   names the step through HandlerStep
'
' DEPENDENCIES
'   Excel.Application, TST_DP_STATUS_BAR_TEXT
'
' NOTES
'   Called by TST_DP_RunAllInternal after TST_DP_CaptureApplicationState.
'   Calculation is captured there but not changed here
'
' Author: Daniele Penza
' Updated: 2026-05-14
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' SET HARNESS APPLICATION STATE
'-------------------------------------------------------------------------------
        Excel.Application.ScreenUpdating = False
        Excel.Application.EnableEvents = False
        Excel.Application.DisplayAlerts = False
        Excel.Application.StatusBar = TST_DP_STATUS_BAR_TEXT

End Sub

Private Sub TST_DP_RestoreApplicationState(ByRef Snapshot As TRegDPApplicationSnapshot)

'
'-------------------------------------------------------------------------------
'                           RESTORE APPLICATION STATE
'-------------------------------------------------------------------------------
' PURPOSE
'   Restores the Excel Application state from a snapshot captured before the run
'
' WHY THIS EXISTS
'   The harness changes Application state for the run, and its contract is to
'   leave the session as it found it
'
' INPUTS
'   Snapshot
'     TRegDPApplicationSnapshot captured before the run
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   In order:
'     - Restores Calculation, DisplayAlerts, EnableEvents and ScreenUpdating
'       from Snapshot
'     - Sets the StatusBar to False when it was Excel-owned, otherwise back to
'       the captured text
'
' ERROR POLICY
'   No handler of its own: an error ends the routine and propagates to the
'   CleanExit path of TST_DP_RunAllInternal, which checks the step with
'   TST_DP_CheckCleanupStep
'
' DEPENDENCIES
'   Excel.Application, TRegDPApplicationSnapshot
'
' NOTES
'   Snapshot is filled by TST_DP_CaptureApplicationState before the run
'
' Author: Daniele Penza
' Updated: 2026-05-14
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' RESTORE APPLICATION STATE
'-------------------------------------------------------------------------------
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
'-------------------------------------------------------------------------------
'                    RESET DATEPICKER ARTIFACTS (SETUP ONLY)
'-------------------------------------------------------------------------------
' PURPOSE
'   Clears transient DatePicker UI artifacts before a run, so the run starts from
'   a known state.
'
' WHY THIS EXISTS
'   A run must not start with a timer, a loaded form, menu entries, a keyboard
'   shortcut, grid icons, a stranded provider lease or an armed window fault
'   left by an earlier run
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   In order:
'     - Stops the live-clock timer and closes any loaded DatePicker form
'     - Removes the keyboard shortcut and every grid icon
'     - Force-releases the provider lease and acquires it for this run
'     - Removes the context menu entries, now as the owner
'     - Disarms window-style fault injection
'
' ERROR POLICY
'   Blanket error suppression is acceptable here and only here. This runs before
'   the run, where the goal is to reach a usable starting state rather than to
'   account for anything. Teardown does not use it: each cleanup operation is
'   invoked and checked individually, because a composite step that swallows its
'   own errors cannot report which operation failed, or that any did.
'
' DEPENDENCIES
'   M_Timer_Stop, DP_Close, M_KeyboardShortcut_Remove, M_GridIcon_PurgeAll,
'   M_Lease_Test_SetHostName, DP_ForceReleaseProviderLease,
'   M_Lease_TryAcquire, M_ContextMenu_Remove,
'   M_Window_Test_SetFaultInjection
'
' NOTES
'   It also claims the provider lease. That is deliberate and is the one place
'   the harness overrides the #37 ownership guard: an aborted run can leave a
'   registry value that no project may touch by itself. A regression run is a
'   single-provider environment, and a genuine two-provider session is a manual
'   validation case that this pack cannot construct anyway.
'
'   The menu entries and the grid icons go after the lease. Each carries the
'   token of the lease it was created under, and removal leaves what belongs to
'   a lease another project holds, which is how a stranded lease looks (#14).
'
' Author: Daniele Penza
' Updated: 2026-12-31
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' RESET ARTIFACTS
'-------------------------------------------------------------------------------
    'Suppress individual setup failures
        On Error Resume Next
    'Stop the live-clock timer
        M_Timer_Stop
    'Close any loaded DatePicker form
        DP_Close
    'Remove the keyboard shortcut
        M_KeyboardShortcut_Remove
    'Take the provider lease for this run, under the real workbook name. The
    'harness is a single-provider environment by definition, so it claims
    'ownership rather than failing on a value an aborted run left behind
        M_Lease_Test_SetHostName VBA.vbNullString
        DP_ForceReleaseProviderLease
        M_Lease_TryAcquire
    'Remove the right-click menu entries, including those of a stranded lease
        M_ContextMenu_Remove
    'Purge all in-grid DatePicker icons, including those of a stranded lease
        M_GridIcon_PurgeAll
    'Disarm any window-style fault injection left by an aborted run
        M_Window_Test_SetFaultInjection 0, 0
    'Clear any suppressed error
        Err.Clear
    'Restore normal error handling
        On Error GoTo 0

End Sub

Public Function TST_DP_ContextMenuControlCount() As Long

'
'-------------------------------------------------------------------------------
'                          COUNT CONTEXT MENU CONTROLS
'-------------------------------------------------------------------------------
' PURPOSE
'   Counts the DatePicker's own controls left on the Excel context menus.
'
' WHY THIS EXISTS
'   Teardown must restore the context-menu registration the run found, so the
'   harness counts the DatePicker's controls before and after a run
'
' INPUTS
'   None
'
' RETURNS
'   The number of controls tagged VBA_DATETIMEPICKER on every Cell and List
'   Range Popup command bar; 0 when none can be read
'
' BEHAVIOR
'   Every bar named "Cell" or "List Range Popup" is counted, not only the first
'   one a name lookup returns: Excel has a separate "Cell" bar for Page Layout
'   view, and an entry left there is just as much a leak (#114).
'
' ERROR POLICY
'   Never raises. Probe errors are suppressed and cleared
'
' DEPENDENCIES
'   TST_DP_IsContextMenuBarForTest
'   TST_DP_CountMenuTagOnBarForTest
'
' NOTES
'   The tag is duplicated here rather than read from M_DP_ContextMenu, where it
'   is a Private constant. It is documented as a stable legacy identifier that
'   cannot be renamed for backward compatibility, so duplicating it is safe in a
'   way that duplicating an ordinary constant would not be.
'
' Author: Daniele Penza
' Updated: 2026-11-28
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME         As String = "M_cDP_TestSupport.TST_DP_ContextMenuControlCount"  'Current procedure name

    Const MENU_TAG          As String = "VBA_DATETIMEPICKER"    'Legacy context-menu tag

    Dim Bar                 As Object       'Current command bar
    Dim FoundCount          As Long         'DatePicker controls found

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
    'Never let a probe raise into teardown
        On Error Resume Next
    'Set safe default result
        TST_DP_ContextMenuControlCount = 0

'-------------------------------------------------------------------------------
' COUNT TAGGED CONTROLS
'-------------------------------------------------------------------------------
    'Walk every command bar the DatePicker registers on
        For Each Bar In Excel.Application.CommandBars
            If TST_DP_IsContextMenuBarForTest(Bar) Then
                FoundCount = FoundCount + TST_DP_CountMenuTagOnBarForTest(Bar, MENU_TAG)
            End If
        Next Bar

'-------------------------------------------------------------------------------
' RETURN COUNT
'-------------------------------------------------------------------------------
    'Report what was found
        TST_DP_ContextMenuControlCount = FoundCount
    'Release object references
        Set Bar = Nothing
    'Clear any suppressed probe error
        Err.Clear

End Function

Public Function TST_DP_IsContextMenuBarForTest(ByVal Bar As Object) As Boolean

'
'-------------------------------------------------------------------------------
'                       IS A DATEPICKER CONTEXT MENU BAR
'-------------------------------------------------------------------------------
' PURPOSE
'   Reports whether a command bar carries one of the names the DatePicker
'   registers on. An unreadable name is not a match.
'
' WHY THIS EXISTS
'   Excel has more than one bar named "Cell", so the context-menu checks walk
'   every bar and ask this question of each
'
' INPUTS
'   Bar
'     Command bar to inspect
'
' RETURNS
'   True when the bar is named "Cell" or "List Range Popup", ignoring case;
'   False otherwise, including when the name cannot be read
'
' BEHAVIOR
'   Reads the bar name with errors suppressed and compares it with both names
'
' ERROR POLICY
'   Never raises. Read errors are suppressed and cleared
'
' DEPENDENCIES
'   None
'
' NOTES
'   None
'
' Author: Daniele Penza
' Updated: 2026-10-01
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME     As String = "M_cDP_TestSupport.TST_DP_IsContextMenuBarForTest"  'Current procedure name

    Dim BarName         As String       'Name read from the bar

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
    'Treat an unreadable bar as no match
        On Error Resume Next
    'Set safe default result
        TST_DP_IsContextMenuBarForTest = False

'-------------------------------------------------------------------------------
' MATCH BAR NAME
'-------------------------------------------------------------------------------
    'Read the bar name, leaving it empty when it cannot be read
        BarName = VBA.vbNullString
        BarName = Bar.Name
    'Match either name the DatePicker registers on
        If VBA.StrComp(BarName, "Cell", vbTextCompare) = 0 Then
            TST_DP_IsContextMenuBarForTest = True
        ElseIf VBA.StrComp(BarName, "List Range Popup", vbTextCompare) = 0 Then
            TST_DP_IsContextMenuBarForTest = True
        End If
    'Clear any suppressed read error
        Err.Clear

End Function

Public Function TST_DP_MenuCaptionOnBarForTest( _
    ByVal Bar As Object, _
    ByVal MenuTag As String) As String
'
'-------------------------------------------------------------------------------
'                       READ THE TAGGED CONTROL'S CAPTION
'-------------------------------------------------------------------------------
' PURPOSE
'   Returns the caption of the first control on one command bar that carries
'   the given tag, or an empty string when there is none or it cannot be read.
'
' WHY THIS EXISTS
'   The context-menu checks verify the caption of the DatePicker entry on each
'   bar it registers on
'
' INPUTS
'   Bar
'     Command bar to inspect
'
'   MenuTag
'     Control tag to look for
'
' RETURNS
'   The caption of the first control whose tag matches MenuTag, ignoring case;
'   an empty string when none matches or the caption cannot be read
'
' BEHAVIOR
'   Walks the bar's controls and stops at the first matching tag
'
' ERROR POLICY
'   Never raises. Read errors are suppressed and cleared
'
' DEPENDENCIES
'   None
'
' NOTES
'   None
'
' Author: Daniele Penza
' Updated: 2026-10-01
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME     As String = "M_cDP_TestSupport.TST_DP_MenuCaptionOnBarForTest"  'Current procedure name

    Dim Ctl             As Object       'Current command bar control
    Dim CtlTag          As String       'Tag read from the control

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
    'Treat an unreadable control as no match
        On Error Resume Next
    'Set safe default result
        TST_DP_MenuCaptionOnBarForTest = VBA.vbNullString

'-------------------------------------------------------------------------------
' FIND TAGGED CONTROL
'-------------------------------------------------------------------------------
    'Return the caption of the first control carrying the tag
        For Each Ctl In Bar.Controls
            'Read the tag, leaving it empty when it cannot be read
            CtlTag = VBA.vbNullString
            CtlTag = VBA.CStr(Ctl.Tag)
            'Stop at the first match
            If VBA.StrComp(CtlTag, MenuTag, vbTextCompare) = 0 Then
                TST_DP_MenuCaptionOnBarForTest = VBA.CStr(Ctl.Caption)
                Exit For
            End If
        Next Ctl

'-------------------------------------------------------------------------------
' EXIT PROCEDURE
'-------------------------------------------------------------------------------
    'Release object references
        Set Ctl = Nothing
    'Clear any suppressed read error
        Err.Clear

End Function

Public Function TST_DP_CountMenuTagOnBarForTest( _
    ByVal Bar As Object, _
    ByVal MenuTag As String) As Long
'
'-------------------------------------------------------------------------------
'                       COUNT TAGGED CONTROLS ON ONE BAR
'-------------------------------------------------------------------------------
' PURPOSE
'   Counts the controls on one command bar that carry the given tag. An
'   unreadable control is not counted.
'
' WHY THIS EXISTS
'   A duplicate DatePicker entry on one bar is a registration defect, so the
'   checks count entries per bar
'
' INPUTS
'   Bar
'     Command bar to inspect
'
'   MenuTag
'     Control tag to count
'
' RETURNS
'   The number of controls whose tag matches MenuTag, ignoring case
'
' BEHAVIOR
'   Walks the bar's controls and counts each matching tag
'
' ERROR POLICY
'   Never raises. Read errors are suppressed and cleared
'
' DEPENDENCIES
'   None
'
' NOTES
'   None
'
' Author: Daniele Penza
' Updated: 2026-10-01
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME     As String = "M_cDP_TestSupport.TST_DP_CountMenuTagOnBarForTest" 'Current procedure name

    Dim Ctl             As Object       'Current command bar control
    Dim CtlTag          As String       'Tag read from the control
    Dim FoundCount      As Long         'Tagged controls found

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
    'Treat an unreadable control as no match
        On Error Resume Next

'-------------------------------------------------------------------------------
' COUNT TAGGED CONTROLS
'-------------------------------------------------------------------------------
    'Count every control carrying the tag
        For Each Ctl In Bar.Controls
            'Read the tag, leaving it empty when it cannot be read
            CtlTag = VBA.vbNullString
            CtlTag = VBA.CStr(Ctl.Tag)
            'Count a match
            If VBA.StrComp(CtlTag, MenuTag, vbTextCompare) = 0 Then
                FoundCount = FoundCount + 1
            End If
        Next Ctl

'-------------------------------------------------------------------------------
' RETURN VALUE
'-------------------------------------------------------------------------------
    'Return the count
        TST_DP_CountMenuTagOnBarForTest = FoundCount
    'Release object references
        Set Ctl = Nothing
    'Clear any suppressed read error
        Err.Clear

End Function

Public Function TST_DP_CountMenuTokenForTest( _
    ByVal OwnerToken As String, _
    Optional ByVal MacroName As String = vbNullString) As Long
'
'-------------------------------------------------------------------------------
'                        COUNT MENU ENTRIES OF ONE OWNER
'-------------------------------------------------------------------------------
' PURPOSE
'   Counts the DatePicker entries on the Excel context menus that carry the
'   given owner token.
'
' WHY THIS EXISTS
'   Two copies tag their entries alike. The ownership checks have to tell the
'   entry of one copy from the entry of the other (#14)
'
' INPUTS
'   OwnerToken
'     Token to count. An empty string counts the entries without a token
'
'   MacroName
'     When given, only entries whose action contains this macro name count
'
' RETURNS
'   The number of entries with that token on every Cell and List Range Popup
'   command bar; 0 when none can be read
'
' BEHAVIOR
'   Walks every command bar the DatePicker registers on, counts the controls
'   that carry the DatePicker tag, whose Parameter equals the token and whose
'   action contains MacroName. An empty MacroName accepts every action
'
' ERROR POLICY
'   Never raises. Read errors are suppressed and cleared
'
' DEPENDENCIES
'   TST_DP_IsContextMenuBarForTest
'
' NOTES
'   None
'
' Author: Daniele Penza
' Updated: 2027-01-01
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME         As String = "M_cDP_TestSupport.TST_DP_CountMenuTokenForTest"    'Current procedure name

    Const MENU_TAG          As String = "VBA_DATETIMEPICKER"    'Legacy context-menu tag

    Dim Bar                 As Object       'Current command bar
    Dim Ctl                 As Object       'Current command bar control
    Dim CtlTag              As String       'Tag read from the control
    Dim CtlToken            As String       'Owner token read from the control
    Dim CtlAction           As String       'Action read from the control
    Dim FoundCount          As Long         'Entries found with the token

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
    'Treat an unreadable control as no match
        On Error Resume Next

'-------------------------------------------------------------------------------
' COUNT ENTRIES
'-------------------------------------------------------------------------------
    'Count every tagged control whose token is the requested one
        For Each Bar In Excel.Application.CommandBars
            If TST_DP_IsContextMenuBarForTest(Bar) Then
                For Each Ctl In Bar.Controls
                    'Read the tag, the token and the action; an unreadable token is marked
                    CtlTag = VBA.vbNullString
                    CtlTag = VBA.CStr(Ctl.Tag)
                    CtlToken = "(unreadable)"
                    CtlToken = VBA.CStr(Ctl.Parameter)
                    CtlAction = VBA.vbNullString
                    CtlAction = VBA.CStr(Ctl.OnAction)
                    'Count a match on all of them
                    If VBA.StrComp(CtlTag, MENU_TAG, vbBinaryCompare) = 0 Then
                        If VBA.StrComp(CtlToken, OwnerToken, vbBinaryCompare) = 0 Then
                            If VBA.LenB(MacroName) = 0 Or _
                                VBA.InStr(1, CtlAction, MacroName, vbBinaryCompare) > 0 Then
                                FoundCount = FoundCount + 1
                            End If
                        End If
                    End If
                Next Ctl
            End If
        Next Bar

'-------------------------------------------------------------------------------
' RETURN VALUE
'-------------------------------------------------------------------------------
    'Return the count
        TST_DP_CountMenuTokenForTest = FoundCount
    'Release object references
        Set Ctl = Nothing
        Set Bar = Nothing
    'Clear any suppressed read error
        Err.Clear

End Function

Public Function TST_DP_PlantMenuEntriesForTest(ByVal OwnerToken As String) As Long

'
'-------------------------------------------------------------------------------
'                        PLANT MENU ENTRIES OF ONE OWNER
'-------------------------------------------------------------------------------
' PURPOSE
'   Adds one DatePicker entry with the given owner token to every Excel context
'   menu the DatePicker registers on.
'
' WHY THIS EXISTS
'   It stands in for the entries another copy added, or an earlier copy left
'   behind, which this project cannot produce through its own code (#14)
'
' INPUTS
'   OwnerToken
'     Token to write. An empty string plants the entry of a release without
'     tokens
'
' RETURNS
'   The number of command bars that received an entry
'
' BEHAVIOR
'   Adds a temporary button with the DatePicker tag to every Cell and List Range
'   Popup command bar. Its caption says it is a test entry and it runs nothing
'
' ERROR POLICY
'   Has no handler: an error propagates to the calling suite
'
' DEPENDENCIES
'   TST_DP_IsContextMenuBarForTest
'
' NOTES
'   TST_DP_DeleteMenuEntriesForTest removes them whoever owns the lease
'
' Author: Daniele Penza
' Updated: 2026-12-29
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME         As String = "M_cDP_TestSupport.TST_DP_PlantMenuEntriesForTest"  'Current procedure name

    Const MENU_TAG          As String = "VBA_DATETIMEPICKER"    'Legacy context-menu tag

    Dim Bar                 As Object       'Current command bar
    Dim Ctl                 As Object       'Planted control
    Dim PlantedCount        As Long         'Bars that received an entry

'-------------------------------------------------------------------------------
' PLANT ENTRIES
'-------------------------------------------------------------------------------
    'Add one tagged temporary button to every supported bar
        For Each Bar In Excel.Application.CommandBars
            If TST_DP_IsContextMenuBarForTest(Bar) Then
                Set Ctl = Bar.Controls.Add(Type:=1, Before:=1, Temporary:=True)
                Ctl.Caption = "DatePicker test entry"
                Ctl.Tag = MENU_TAG
                If VBA.LenB(OwnerToken) > 0 Then Ctl.Parameter = OwnerToken
                PlantedCount = PlantedCount + 1
            End If
        Next Bar

'-------------------------------------------------------------------------------
' RETURN VALUE
'-------------------------------------------------------------------------------
    'Return how many bars received an entry
        TST_DP_PlantMenuEntriesForTest = PlantedCount
    'Release object references
        Set Ctl = Nothing
        Set Bar = Nothing

End Function

Public Sub TST_DP_DeleteMenuEntriesForTest()

'
'-------------------------------------------------------------------------------
'                            DELETE EVERY MENU ENTRY
'-------------------------------------------------------------------------------
' PURPOSE
'   Deletes every DatePicker entry from the Excel context menus, whoever added
'   it.
'
' WHY THIS EXISTS
'   The component never removes the entry of another running copy, so a suite
'   that planted one needs its own way to clear it (#14)
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Scans every Cell and List Range Popup command bar backwards and deletes each
'   control that carries the DatePicker tag
'
' ERROR POLICY
'   Never raises. A control that cannot be read or deleted is left, and the
'   caller's count shows it
'
' DEPENDENCIES
'   TST_DP_IsContextMenuBarForTest
'
' NOTES
'   Harness-only. Production code removes entries through M_ContextMenu_Remove
'
' Author: Daniele Penza
' Updated: 2026-12-29
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME         As String = "M_cDP_TestSupport.TST_DP_DeleteMenuEntriesForTest" 'Current procedure name

    Const MENU_TAG          As String = "VBA_DATETIMEPICKER"    'Legacy context-menu tag

    Dim Bar                 As Object       'Current command bar
    Dim CtlIndex            As Long         'Position of the current control
    Dim CtlTag              As String       'Tag read from the control

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
    'Never let cleanup raise into a test
        On Error Resume Next

'-------------------------------------------------------------------------------
' DELETE ENTRIES
'-------------------------------------------------------------------------------
    'Scan backwards so deletion does not disturb pending positions
        For Each Bar In Excel.Application.CommandBars
            If TST_DP_IsContextMenuBarForTest(Bar) Then
                For CtlIndex = Bar.Controls.Count To 1 Step -1
                    CtlTag = VBA.vbNullString
                    CtlTag = VBA.CStr(Bar.Controls(CtlIndex).Tag)
                    If VBA.StrComp(CtlTag, MENU_TAG, vbBinaryCompare) = 0 Then
                        Bar.Controls(CtlIndex).Delete
                    End If
                Next CtlIndex
            End If
        Next Bar

'-------------------------------------------------------------------------------
' EXIT PROCEDURE
'-------------------------------------------------------------------------------
    'Release object references
        Set Bar = Nothing
    'Clear any suppressed cleanup error
        Err.Clear

End Sub

Public Sub TST_DP_SetLeaseOwnerForTest(ByVal OwnerToken As String)

'
'-------------------------------------------------------------------------------
'                              SET THE LEASE OWNER
'-------------------------------------------------------------------------------
' PURPOSE
'   Hands the lease to another copy while this project keeps its own token
'
' WHY THIS EXISTS
'   It is the state of a copy whose entry was deleted by a forced release while
'   another copy runs (#14)
'
' INPUTS
'   OwnerToken
'     Token of the other copy
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Replaces this project's token in its stored entry, then gives this project a
'   workbook name that no entry has
'
' ERROR POLICY
'   Has no handler: an error raises to the calling suite
'
' DEPENDENCIES
'   TST_DP_ReadRegistryTextForTest
'   TST_DP_WriteRegistryTextForTest
'   M_Lease_LocalOwnerId
'   M_Lease_Test_SetHostName
'
' NOTES
'   Harness-only. This project must own the lease when it is called
'
'   TST_DP_ForceClearLeaseForTest returns to the real workbook name
'
' Author: Daniele Penza
' Updated: 2027-01-01
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME     As String = "M_cDP_TestSupport.TST_DP_SetLeaseOwnerForTest" 'Current procedure name

'-------------------------------------------------------------------------------
' HAND THE LEASE OVER
'-------------------------------------------------------------------------------
    'Put the other copy's token on the entry of the test workbook, which is open
        TST_DP_WriteRegistryTextForTest VBA.Replace( _
            TST_DP_ReadRegistryTextForTest(), M_Lease_LocalOwnerId(), OwnerToken, _
            1, -1, vbBinaryCompare)
    'Stop recognizing that entry by the workbook name
        M_Lease_Test_SetHostName TST_DP_OTHER_HOST

End Sub

Public Sub TST_DP_AddRegistryEntryForTest( _
    ByVal OwnerToken As String, _
    ByVal HostKind As String, _
    ByVal HostName As String)
'
'-------------------------------------------------------------------------------
'                             REGISTER ANOTHER COPY
'-------------------------------------------------------------------------------
' PURPOSE
'   Adds the entry of another copy after those already stored
'
' WHY THIS EXISTS
'   A second VBA project cannot be loaded from inside a run. Its entry is all
'   that this project can see of it (#14)
'
' INPUTS
'   OwnerToken
'     Token of the other copy
'
'   HostKind
'     addin or workbook
'
'   HostName
'     Name of its workbook. The copy runs while a workbook with that name is
'     open
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Appends one record to the stored text, or starts a registry with it when
'   nothing is stored
'
' ERROR POLICY
'   Has no handler: an error raises to the calling suite
'
' DEPENDENCIES
'   TST_DP_ReadRegistryTextForTest
'   TST_DP_WriteRegistryTextForTest
'
' NOTES
'   Harness-only
'
' Author: Daniele Penza
' Updated: 2027-01-01
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME     As String = "M_cDP_TestSupport.TST_DP_AddRegistryEntryForTest"  'Current procedure name

    Dim RegistryText    As String       'Stored text

'-------------------------------------------------------------------------------
' ADD
'-------------------------------------------------------------------------------
    'Start a registry when there is none
        RegistryText = TST_DP_ReadRegistryTextForTest()
        If VBA.LenB(RegistryText) = 0 Then RegistryText = "v2|1|"
    'Append the record
        TST_DP_WriteRegistryTextForTest _
            RegistryText & "/" & OwnerToken & "|" & HostKind & "|" & HostName

End Sub

Public Function TST_DP_ReadShortcutHolderForTest() As String

'
'-------------------------------------------------------------------------------
'                           READ THE SHORTCUT HOLDER
'-------------------------------------------------------------------------------
' PURPOSE
'   Reads the recorded holder of the shortcut key directly
'
' WHY THIS EXISTS
'   Application.OnKey has no getter, so the record is the only state a suite can
'   check (#14)
'
' INPUTS
'   None
'
' RETURNS
'   The recorded token, or an empty string
'
' BEHAVIOR
'   Returns the third field of the stored header
'
' ERROR POLICY
'   Has no handler: an unexpected error raises to the calling suite
'
' DEPENDENCIES
'   TST_DP_ReadRegistryTextForTest
'
' NOTES
'   Harness-only
'
' Author: Daniele Penza
' Updated: 2027-01-01
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME     As String = "M_cDP_TestSupport.TST_DP_ReadShortcutHolderForTest"    'Current procedure name

    Dim HeaderFields()  As String       'Version, generation and holder

'-------------------------------------------------------------------------------
' READ
'-------------------------------------------------------------------------------
    'Return the holder of a stored header
        HeaderFields = VBA.Split(VBA.Split( _
            TST_DP_ReadRegistryTextForTest() & "/", "/")(0), "|")
        If UBound(HeaderFields) >= 2 Then TST_DP_ReadShortcutHolderForTest = HeaderFields(2)

End Function

Public Sub TST_DP_WriteShortcutHolderForTest(ByVal HolderToken As String)

'
'-------------------------------------------------------------------------------
'                           WRITE THE SHORTCUT HOLDER
'-------------------------------------------------------------------------------
' PURPOSE
'   Records another copy as the holder of the shortcut key
'
' WHY THIS EXISTS
'   It stands in for the moment another copy binds the key (#14)
'
' INPUTS
'   HolderToken
'     Token to record. Empty records no holder
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Replaces the third field of the stored header and keeps every record
'
' ERROR POLICY
'   Has no handler: an error raises to the calling suite
'
' DEPENDENCIES
'   TST_DP_ReadRegistryTextForTest
'   TST_DP_WriteRegistryTextForTest
'
' NOTES
'   Harness-only. The registry must hold at least one record. The key itself is
'   not bound
'
' Author: Daniele Penza
' Updated: 2027-01-01
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME     As String = "M_cDP_TestSupport.TST_DP_WriteShortcutHolderForTest"   'Current procedure name

    Dim RegistryText    As String       'Stored text
    Dim HeaderFields()  As String       'Version, generation and holder

'-------------------------------------------------------------------------------
' WRITE
'-------------------------------------------------------------------------------
    'Rebuild the header in front of the first record
        RegistryText = TST_DP_ReadRegistryTextForTest()
        HeaderFields = VBA.Split(VBA.Split(RegistryText, "/")(0), "|")
        TST_DP_WriteRegistryTextForTest HeaderFields(0) & "|" & HeaderFields(1) & "|" & _
            HolderToken & VBA.Mid$(RegistryText, VBA.InStr(1, RegistryText, "/", vbBinaryCompare))

End Sub

Private Sub TST_DP_RestoreManagerState()

'
'-------------------------------------------------------------------------------
'                             RESTORE MANAGER STATE
'-------------------------------------------------------------------------------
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
' DEPENDENCIES
'   gDP_Manager, mTST_DP_HadManager, M_Picker_EnsureManager
'
' NOTES
'   mTST_DP_HadManager is captured by TST_DP_RunAllInternal before the run.
'   Errors are suppressed only around M_Picker_EnsureManager
'
' Author: Daniele Penza
' Updated: 2026-05-14
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' RELEASE CURRENT MANAGER
'-------------------------------------------------------------------------------
    'Release the current global manager reference
        Set gDP_Manager = Nothing

'-------------------------------------------------------------------------------
' RECREATE MANAGER IF NEEDED
'-------------------------------------------------------------------------------
    'Recreate the manager only when one existed before the run
        If mTST_DP_HadManager Then
            On Error Resume Next
            M_Picker_EnsureManager
            Err.Clear
            On Error GoTo 0
        End If

End Sub

'
'-------------------------------------------------------------------------------
'
'                                 SHAPE HELPERS
'
'-------------------------------------------------------------------------------
'

Public Function TST_DP_ShapeExists( _
    ByVal TargetSheet As Excel.Worksheet, _
    ByVal ShapeName As String) As Boolean
'
'-------------------------------------------------------------------------------
'                                 SHAPE EXISTS
'-------------------------------------------------------------------------------
' PURPOSE
'   Returns True when a named shape exists on a worksheet
'
' WHY THIS EXISTS
'   Suites check that shapes were created or removed without raising when a
'   name is missing
'
' INPUTS
'   TargetSheet
'     Worksheet to search
'   ShapeName
'     Shape name to locate
'
' RETURNS
'   True when the shape exists; False otherwise or when the sheet is Nothing
'
' BEHAVIOR
'   Resolves the shape by name and reports whether that succeeded. Changes
'   nothing
'
' ERROR POLICY
'   Suppresses the lookup error raised for a missing shape
'
' DEPENDENCIES
'   None
'
' NOTES
'   Public so the demo suites in demo/test/M_DEMO_TEST.bas can call it (#35).
'   A Function does not appear in the Macro dialog
'
' Author: Daniele Penza
' Updated: 2026-12-07
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME     As String = "M_cDP_TestSupport.TST_DP_ShapeExists"  'Current procedure name

    Dim TargetShape     As Excel.Shape  'Resolved shape reference

'-------------------------------------------------------------------------------
' RESOLVE SHAPE
'-------------------------------------------------------------------------------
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

Public Function TST_DP_ShapeIsVisible( _
    ByVal TargetSheet As Excel.Worksheet, _
    ByVal ShapeName As String) As Boolean
'
'-------------------------------------------------------------------------------
'                               SHAPE IS VISIBLE
'-------------------------------------------------------------------------------
' PURPOSE
'   Returns True when a named shape exists and is visible on a worksheet
'
' WHY THIS EXISTS
'   The manager checks must tell a hidden grid icon from a shown one, not only
'   whether it exists
'
' INPUTS
'   TargetSheet
'     Worksheet to search
'
'   ShapeName
'     Shape name to check
'
' RETURNS
'   True when the shape exists and Visible = msoTrue; False otherwise
'
' BEHAVIOR
'   Resolves the shape by name with errors suppressed and reads its Visible
'   property
'
' ERROR POLICY
'   Never raises. Lookup errors are suppressed and cleared
'
' DEPENDENCIES
'   Excel object model
'
' NOTES
'   None
'
' Author: Daniele Penza
' Updated: 2026-05-14
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME     As String = "M_cDP_TestSupport.TST_DP_ShapeIsVisible"   'Current procedure name

    Dim TargetShape     As Excel.Shape  'Resolved shape reference

'-------------------------------------------------------------------------------
' RESOLVE VISIBILITY
'-------------------------------------------------------------------------------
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

Public Function TST_DP_CountNamedShapes( _
    ByVal HostWorkbook As Excel.Workbook, _
    ByVal ShapeName As String) As Long
'
'-------------------------------------------------------------------------------
'                              COUNT NAMED SHAPES
'-------------------------------------------------------------------------------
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
' Author: Daniele Penza
' Updated: 2026-05-14
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME     As String = "M_cDP_TestSupport.TST_DP_CountNamedShapes" 'Current procedure name

    Dim TargetSheet     As Excel.Worksheet  'Worksheet being inspected
    Dim TargetShape     As Excel.Shape      'Shape being inspected
    Dim ShapeCount      As Long             'Running count of matching shapes

'-------------------------------------------------------------------------------
' COUNT SHAPES
'-------------------------------------------------------------------------------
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

Public Function TST_DP_CountIconsByMarkerForTest(ByVal MarkerText As String) As Long

'
'-------------------------------------------------------------------------------
'                             COUNT ICONS BY MARKER
'-------------------------------------------------------------------------------
' PURPOSE
'   Counts the shapes of the scratch sheet that carry a given ownership marker
'
' WHY THIS EXISTS
'   Icons of different copies share one name, so a count by name cannot tell
'   whose icon a purge removed (#14)
'
' INPUTS
'   MarkerText
'     Alternative text to count, compared exactly
'
' RETURNS
'   The number of shapes whose alternative text equals MarkerText
'
' BEHAVIOR
'   Walks the scratch sheet's shapes by index
'
' ERROR POLICY
'   Has no handler: a failure to read a shape raises to the calling suite
'
' DEPENDENCIES
'   gTST_DP_ScratchSheet
'
' NOTES
'   Harness-only
'
' Author: Daniele Penza
' Updated: 2026-12-30
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME     As String = "M_cDP_TestSupport.TST_DP_CountIconsByMarkerForTest"    'Current procedure name

    Dim ShapeIndex      As Long         'Index of the shape being inspected
    Dim ShapeCount      As Long         'Running count of matching shapes

'-------------------------------------------------------------------------------
' COUNT SHAPES
'-------------------------------------------------------------------------------
    'Compare the alternative text of every shape
        For ShapeIndex = 1 To gTST_DP_ScratchSheet.Shapes.Count
            If VBA.StrComp( _
                gTST_DP_ScratchSheet.Shapes(ShapeIndex).AlternativeText, _
                MarkerText, _
                vbBinaryCompare) = 0 Then
                ShapeCount = ShapeCount + 1
            End If
        Next ShapeIndex
    'Return the total count
        TST_DP_CountIconsByMarkerForTest = ShapeCount

End Function

'
'-------------------------------------------------------------------------------
'
'                              CALLBACK RESOLUTION
'
'-------------------------------------------------------------------------------
'

Public Function TST_DP_QualifiedMacroName(ByVal MacroName As String) As String

'
'-------------------------------------------------------------------------------
'                             QUALIFIED MACRO NAME
'-------------------------------------------------------------------------------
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
' Author: Daniele Penza
' Updated: 2026-05-14
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME             As String = "M_cDP_TestSupport.TST_DP_QualifiedMacroName"   'Current procedure name

    Dim NormalizedMacroName     As String       'Normalized callback macro name
    Dim WorkbookQualifier       As String       'Escaped workbook qualifier
    Dim CandidateNames(1 To 3)  As String       'Candidate callback name variants
    Dim CandidateIndex          As Long         'Current candidate index
    Dim CallbackResult          As Variant      'Probe callback result
    Dim RunErrNumber            As Long         'Application.Run error number
    Dim RunErrDescription       As String       'Application.Run error description

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
    'Enable controlled error handling
        On Error GoTo ErrorHandler
    'Normalize the supplied macro name
        NormalizedMacroName = VBA.Trim$(MacroName)

'-------------------------------------------------------------------------------
' VALIDATE INPUT
'-------------------------------------------------------------------------------
    'Reject blank callback names
        If VBA.LenB(NormalizedMacroName) = 0 Then
            Err.Raise vbObjectError + 513, PROC_NAME, _
                "MacroName cannot be blank"
        End If

'-------------------------------------------------------------------------------
' BUILD CANDIDATE NAMES
'-------------------------------------------------------------------------------
    'Build the workbook qualifier with escaped single quotes
        WorkbookQualifier = "'" & VBA.Replace(ThisWorkbook.Name, "'", "''") & "'!"
    'Candidate 1: workbook and module qualified
        CandidateNames(1) = WorkbookQualifier & TST_DP_MODULE_NAME & "." & NormalizedMacroName
    'Candidate 2: workbook qualified only
        CandidateNames(2) = WorkbookQualifier & NormalizedMacroName
    'Candidate 3: unqualified
        CandidateNames(3) = NormalizedMacroName

'-------------------------------------------------------------------------------
' PROBE CANDIDATES
'-------------------------------------------------------------------------------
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

'-------------------------------------------------------------------------------
' RAISE RESOLUTION FAILURE
'-------------------------------------------------------------------------------
    'Raise a descriptive error when no candidate succeeded
        Err.Raise vbObjectError + 514, PROC_NAME, _
            "Unable to resolve runnable callback name for '" & NormalizedMacroName & _
            "'. Last Application.Run error: " & VBA.CStr(RunErrNumber) & _
            " - " & RunErrDescription

'-------------------------------------------------------------------------------
' EXIT PROCEDURE
'-------------------------------------------------------------------------------
    'Exit before the error handler
        Exit Function

'-------------------------------------------------------------------------------
' ERROR HANDLER
'-------------------------------------------------------------------------------
ErrorHandler:
    'Raise a descriptive error to the caller
        Err.Raise Err.Number, PROC_NAME, _
            "Callback name resolution failed: " & Err.Description

End Function

'
'-------------------------------------------------------------------------------
'
'                            CONDITIONAL FORMATTING
'
'-------------------------------------------------------------------------------
'

Public Sub TST_DP_ApplyFailConditionalFormat( _
    ByVal WS As Excel.Worksheet, _
    ByVal TargetRange As Excel.Range)
'
'-------------------------------------------------------------------------------
'                         APPLY FAIL CONDITIONAL FORMAT
'-------------------------------------------------------------------------------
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
' Author: Daniele Penza
' Updated: 2026-05-14
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME         As String = "M_cDP_TestSupport.TST_DP_ApplyFailConditionalFormat"   'Current procedure name

    Dim FailCondition       As Excel.FormatCondition 'Created conditional-formatting rule
    Dim ErrorNumber         As Long                  'Captured error number
    Dim ErrorDescription    As String                'Captured error description

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
    'Enable controlled error handling
        On Error GoTo ErrorHandler

'-------------------------------------------------------------------------------
' VALIDATE INPUTS
'-------------------------------------------------------------------------------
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

'-------------------------------------------------------------------------------
' ADD CONDITIONAL FORMAT
'-------------------------------------------------------------------------------
    'Add a text-contains FAIL rule to the target range
        Set FailCondition = TargetRange.FormatConditions.Add( _
            Type:=xlTextString, _
            String:=TST_DP_FAIL_TEXT, _
            TextOperator:=xlContains)

    'Move the new rule to first priority
        FailCondition.SetFirstPriority

'-------------------------------------------------------------------------------
' APPLY FORMAT SETTINGS
'-------------------------------------------------------------------------------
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

'-------------------------------------------------------------------------------
' EXIT PROCEDURE
'-------------------------------------------------------------------------------
CleanExit:
    'Release object references
        Set FailCondition = Nothing
    'Exit before the error handler
        Exit Sub

'-------------------------------------------------------------------------------
' ERROR HANDLER
'-------------------------------------------------------------------------------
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
