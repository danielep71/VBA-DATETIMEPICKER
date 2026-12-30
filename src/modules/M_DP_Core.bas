Attribute VB_Name = "M_DP_Core"

Option Explicit
Option Private Module

'
'-------------------------------------------------------------------------------
' MODULE: M_DP_Core
'-------------------------------------------------------------------------------
' PURPOSE
'   Holds the Ribbon callbacks and the demo-sheet operations
'
' WHY THIS EXISTS
'   Option Private Module keeps the implementation out of the Alt+F8 macro
'   dialog and out of other projects, while the facade keeps the supported
'   names stable. This module is what remains after #56 to #59 split the
'   implementation into the M_DP_* responsibility modules: #56 moved captions,
'   date policy, qualified macro names and native window services; #57 the
'   timer, context menu, keyboard shortcut, grid icon and grid-icon asset; #58
'   settings and the write-back engine; #59 the provider lease, the runtime
'   lifecycle, the picker commands and the form bridge
'
' INPUTS
'   None at module level
'
' RETURNS
'   Nothing at module level
'
' BEHAVIOR
'   Provides:
'     - Ribbon_ShowPicker_Impl, Ribbon_Today_Impl, Ribbon_Now_Impl,
'       Ribbon_Reset_Impl and Ribbon_Demo_Impl, with their decision and
'       reporting helpers
'     - the demo-sheet host resolution and hiding
'     - the macro notice of the Start sheet, shown in saved files and hidden
'       while macros run, and the zoom that fits the cover to the window (#312)
'     - the by-name dispatch to the demo package (#86)
'
' ERROR POLICY
'   Public routines raise descriptive runtime errors unless explicitly documented
'   as best-effort or safe-default routines
'
' DEPENDENCIES
'   Excel object model
'   M_DP_Captions (DP_MSGBOX_TITLE)
'   M_DP_Lease (M_Lease_IsOwner, M_Lease_IsBlocked)
'   M_DP_Runtime (DP_Start_Impl, DP_RepairRuntime_Impl, the last lifecycle
'     outcome)
'   M_DP_Picker (DP_Show_Impl, DP_Today_Impl, DP_Now_Impl)
'
' NOTES
'   Each supported or callback procedure of M_DatePicker has its implementation
'   here or in another M_DP_* module as <Name>_Impl. Internal code calls those
'   procedures and never the facade wrappers. Callback names registered with
'   Excel are the facade names, because Excel cannot run a procedure of a
'   private module from outside it
'
'   Registry and context-menu identifiers retain VBA_DATETIMEPICKER as stable
'   legacy names for backward compatibility
'
'   The demo package (demo/M_DP_DEMO.bas with the demo/M_DEMO_*.bas builder
'   modules) is reached only by name through Application.Run, so production
'   source compiles without it (#86). When it is missing, the Ribbon demo
'   command reports that the demo is not part of the installation
'
'   The constants several modules share moved to M_DP_Shared, because this
'   module calls the runtime and the picker and a module they depend on
'   cannot also hold their constants without a dependency cycle (#24)
'
' UPDATED
'   2027-01-01
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' PRIVATE CONSTANTS
'-------------------------------------------------------------------------------
    Private Const DP_DEMO_SHEET_NAME               As String = "DATE PICKER DEMO"        'Demo worksheet name
    Private Const DP_DEMO_START_SHEET_NAME         As String = "Start"                   'First sheet of a workbook created for the demo
    Private Const DP_DEMO_PROBE_MACRO              As String = "DP_Demo_IsInstalled"     'Demo macro that answers True when the demo is installed (#86)
    Private Const DP_DEMO_ENSURE_MACRO             As String = "DP_Demo_EnsureDemoSheet" 'Demo macro that returns or builds the demo sheet (#86)
    Private Const DP_DEMO_MACRO_NOTICE_NAME        As String = "StartMacroNotice"        'Worksheet-level name of the Start sheet's macro notice (#312)
    Private Const DP_DEMO_COVER_AREA_NAME          As String = "StartCoverArea"          'Worksheet-level name of the Start sheet's cover area (#312)
    Private Const DP_DEMO_COVER_ZOOM_MIN           As Long = 50                          'Smallest zoom the cover fit applies
    Private Const DP_DEMO_COVER_ZOOM_MAX           As Long = 200                         'Largest zoom the cover fit applies


'
'-------------------------------------------------------------------------------
'
'                               RIBBON CALLBACKS
'
'-------------------------------------------------------------------------------
'

Public Sub Ribbon_ShowPicker_Impl(ByVal control As IRibbonControl)

'
'-------------------------------------------------------------------------------
'                              RIBBON SHOW PICKER
'-------------------------------------------------------------------------------
' PURPOSE
'   Implements the supported entry point M_DatePicker.Ribbon_ShowPicker
'
' WHY THIS EXISTS
'   The facade keeps the supported name and signature; the implementation
'   lives in this private module so internal code never calls the facade
'
' INPUTS
'   As documented on M_DatePicker.Ribbon_ShowPicker
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   As documented on M_DatePicker.Ribbon_ShowPicker
'
' ERROR POLICY
'   As documented on M_DatePicker.Ribbon_ShowPicker. PROC_NAME keeps the supported name, so the
'   error source a caller sees is unchanged
'
' DEPENDENCIES
'   IRibbonControl
'   DP_Show
'   Ribbon_ReportError
'
' NOTES
'   Internal code calls this procedure, never the facade wrapper
'
' Author: Daniele Penza
' Updated: 2026-11-21
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME As String = "Ribbon_ShowPicker"

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
    'Enable controlled error handling
        On Error GoTo ErrorHandler

'-------------------------------------------------------------------------------
' SHOW PICKER
'-------------------------------------------------------------------------------
    'Open or refresh the Date / Time Picker
        DP_Show_Impl

'-------------------------------------------------------------------------------
' EXIT PROCEDURE
'-------------------------------------------------------------------------------
    'Exit before the error handler
        Exit Sub

'-------------------------------------------------------------------------------
' ERROR HANDLER
'-------------------------------------------------------------------------------
ErrorHandler:
    'Report the Ribbon callback failure
        Ribbon_ReportError PROC_NAME, Err.Number, Err.Description

End Sub

Public Sub Ribbon_Today_Impl(ByVal control As IRibbonControl)

'
'-------------------------------------------------------------------------------
'                              RIBBON INSERT TODAY
'-------------------------------------------------------------------------------
' PURPOSE
'   Implements the supported entry point M_DatePicker.Ribbon_Today
'
' WHY THIS EXISTS
'   The facade keeps the supported name and signature; the implementation
'   lives in this private module so internal code never calls the facade
'
' INPUTS
'   As documented on M_DatePicker.Ribbon_Today
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Runs DP_Today_Impl, the implementation behind DP_Today, so Insert Today writes
'   exactly what DP_Today writes. No write-back logic of its own (#256)
'
' ERROR POLICY
'   As documented on M_DatePicker.Ribbon_Today. PROC_NAME keeps the supported
'   name, so the error source a caller sees is unchanged
'
' DEPENDENCIES
'   IRibbonControl
'   DP_Today_Impl
'   Ribbon_ReportError
'
' NOTES
'   Internal code calls this procedure, never the facade wrapper
'
' Author: Daniele Penza
' Updated: 2026-12-06
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME As String = "Ribbon_Today"

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
    'Enable controlled error handling
        On Error GoTo ErrorHandler

'-------------------------------------------------------------------------------
' WRITE TODAY
'-------------------------------------------------------------------------------
    'Write today's date to the current Excel target
        DP_Today_Impl

'-------------------------------------------------------------------------------
' EXIT PROCEDURE
'-------------------------------------------------------------------------------
    'Exit before the error handler
        Exit Sub

'-------------------------------------------------------------------------------
' ERROR HANDLER
'-------------------------------------------------------------------------------
ErrorHandler:
    'Report the Ribbon callback failure
        Ribbon_ReportError PROC_NAME, Err.Number, Err.Description

End Sub

Public Sub Ribbon_Now_Impl(ByVal control As IRibbonControl)

'
'-------------------------------------------------------------------------------
'                               RIBBON INSERT NOW
'-------------------------------------------------------------------------------
' PURPOSE
'   Implements the supported entry point M_DatePicker.Ribbon_Now
'
' WHY THIS EXISTS
'   The facade keeps the supported name and signature; the implementation
'   lives in this private module so internal code never calls the facade
'
' INPUTS
'   As documented on M_DatePicker.Ribbon_Now
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Runs DP_Now_Impl, the implementation behind DP_Now, so Insert Now writes
'   exactly what DP_Now writes. No write-back logic of its own (#256)
'
' ERROR POLICY
'   As documented on M_DatePicker.Ribbon_Now. PROC_NAME keeps the supported
'   name, so the error source a caller sees is unchanged
'
' DEPENDENCIES
'   IRibbonControl
'   DP_Now_Impl
'   Ribbon_ReportError
'
' NOTES
'   Internal code calls this procedure, never the facade wrapper
'
' Author: Daniele Penza
' Updated: 2026-12-06
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME As String = "Ribbon_Now"

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
    'Enable controlled error handling
        On Error GoTo ErrorHandler

'-------------------------------------------------------------------------------
' WRITE NOW
'-------------------------------------------------------------------------------
    'Write the current date and time to the current Excel target
        DP_Now_Impl

'-------------------------------------------------------------------------------
' EXIT PROCEDURE
'-------------------------------------------------------------------------------
    'Exit before the error handler
        Exit Sub

'-------------------------------------------------------------------------------
' ERROR HANDLER
'-------------------------------------------------------------------------------
ErrorHandler:
    'Report the Ribbon callback failure
        Ribbon_ReportError PROC_NAME, Err.Number, Err.Description

End Sub

Public Sub Ribbon_Reset_Impl(ByVal control As IRibbonControl)

'
'-------------------------------------------------------------------------------
'                            RIBBON RESET DATEPICKER
'-------------------------------------------------------------------------------
' PURPOSE
'   Implements the supported entry point M_DatePicker.Ribbon_Reset
'
' WHY THIS EXISTS
'   The facade keeps the supported name and signature; the implementation
'   lives in this private module so internal code never calls the facade
'
' INPUTS
'   As documented on M_DatePicker.Ribbon_Reset
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   As documented on M_DatePicker.Ribbon_Reset
'
' ERROR POLICY
'   As documented on M_DatePicker.Ribbon_Reset. PROC_NAME keeps the supported name, so the
'   error source a caller sees is unchanged
'
' DEPENDENCIES
'   IRibbonControl
'   M_Lease_IsOwner
'   M_Lease_IsBlocked
'   DP_Start_Impl
'   DP_RepairRuntime_Impl
'   M_Lifecycle_GetLastOutcome
'   M_Ribbon_ResetShouldStart
'   M_Ribbon_LifecycleSucceeded
'   Ribbon_ReportInfo
'   Ribbon_ReportError
'
' NOTES
'   Internal code calls this procedure, never the facade wrapper
'
' Author: Daniele Penza
' Updated: 2027-01-01
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME As String = "Ribbon_Reset"

    Dim StartInstead    As Boolean      'True to start rather than repair
    Dim OperationName   As String       'Lifecycle operation this callback ran
    Dim LastOperation   As String       'Lifecycle operation that ran last
    Dim LastSucceeded   As Boolean      'True when that operation succeeded

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
    'Enable controlled error handling
        On Error GoTo ErrorHandler

'-------------------------------------------------------------------------------
' START OR REPAIR RUNTIME
'-------------------------------------------------------------------------------
    'Start a copy that is not running and may run; repair otherwise
        StartInstead = M_Ribbon_ResetShouldStart( _
            M_Lease_IsOwner(), Not M_Lease_IsBlocked())
        If StartInstead Then
            OperationName = "DP_Start"
            DP_Start_Impl
        Else
            OperationName = "DP_RepairRuntime"
            DP_RepairRuntime_Impl
        End If

'-------------------------------------------------------------------------------
' CONFIRM SUCCESS
'-------------------------------------------------------------------------------
    'Read the outcome the lifecycle recorded
        M_Lifecycle_GetLastOutcome LastOperation, LastSucceeded
    'Say nothing more after a refusal: it has already been reported
        If Not M_Ribbon_LifecycleSucceeded(OperationName, _
            LastOperation, LastSucceeded) Then
            Exit Sub
        End If
    'Report the successful start or repair to the user
        If StartInstead Then
            Ribbon_ReportInfo _
                "Date / Time Picker runtime started." & _
                VBA.vbCrLf & VBA.vbCrLf & _
                "You can now select a date cell or click Show Picker again."
        Else
            Ribbon_ReportInfo _
                "Date / Time Picker runtime repair completed successfully." & _
                VBA.vbCrLf & VBA.vbCrLf & _
                "You can now select a date cell or click Show Picker again."
        End If

'-------------------------------------------------------------------------------
' EXIT PROCEDURE
'-------------------------------------------------------------------------------
    'Exit before the error handler
        Exit Sub

'-------------------------------------------------------------------------------
' ERROR HANDLER
'-------------------------------------------------------------------------------
ErrorHandler:
    'Report the Ribbon callback failure
        Ribbon_ReportError PROC_NAME, Err.Number, Err.Description

End Sub

Public Function M_Ribbon_ResetShouldStart( _
    ByVal IsLeaseOwner As Boolean, _
    ByVal MayStart As Boolean) As Boolean
'
'-------------------------------------------------------------------------------
'                 DECIDE WHETHER RIBBON RESET STARTS OR REPAIRS
'-------------------------------------------------------------------------------
' PURPOSE
'   Decides whether the Ribbon Reset command starts the runtime or repairs it
'
' WHY THIS EXISTS
'   DP_RepairRuntime refuses unless this project owns the lease, so Reset could
'   not recover a copy that had never started. When nothing keeps this copy out
'   of the session, starting is exactly what DP_Start would admit anyway (#113)
'
' INPUTS
'   IsLeaseOwner
'     True when this project owns the provider lease
'
'   MayStart
'     True when nothing keeps this project from starting
'
' RETURNS
'   True to start with DP_Start, False to repair with DP_RepairRuntime
'
' BEHAVIOR
'   Starts only when this project does not own a lease and may have one. An owner
'   repairs. A project that must stay out goes to repair, which refuses it
'
' ERROR POLICY
'   Cannot raise. Boolean logic only
'
' DEPENDENCIES
'   None
'
' NOTES
'   Ribbon_Reset is the only production consumer. Public only because the
'   regression harness is a separate module. It takes arguments, so it does not
'   appear in the macro dialog, and it is internal rather than supported API
'
' Author: Daniele Penza
' Updated: 2027-01-01
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECIDE
'-------------------------------------------------------------------------------
    'Start only a copy that is not running and may run
        M_Ribbon_ResetShouldStart = (Not IsLeaseOwner) And MayStart

End Function

Public Function M_Ribbon_LifecycleSucceeded( _
    ByVal ExpectedOperation As String, _
    ByVal ObservedOperation As String, _
    ByVal ObservedSucceeded As Boolean) As Boolean
'
'-------------------------------------------------------------------------------
'              DECIDE WHETHER A RIBBON LIFECYCLE ACTION SUCCEEDED
'-------------------------------------------------------------------------------
' PURPOSE
'   Decides whether a Ribbon command may report success for the lifecycle
'   operation it just ran
'
' WHY THIS EXISTS
'   DP_Start and DP_RepairRuntime return normally when they refuse, so "the call
'   returned" is not "the call succeeded". Ribbon_Reset reported success after a
'   refused repair (#89). Both operations already record their outcome
'
' INPUTS
'   ExpectedOperation
'     Name of the lifecycle operation the caller ran
'
'   ObservedOperation
'     Operation name recorded by the lifecycle observation fields
'
'   ObservedSucceeded
'     Success flag recorded by the lifecycle observation fields
'
' RETURNS
'   True only when the recorded operation is the expected one and it succeeded
'
' BEHAVIOR
'   Trusts the success flag only after confirming it belongs to the operation
'   the caller ran, so a stale record from an earlier operation cannot pass
'
' ERROR POLICY
'   Cannot raise. String comparison and Boolean logic only
'
' DEPENDENCIES
'   None
'
' NOTES
'   Ribbon_Reset is the only production consumer. Public only because the
'   regression harness is a separate module. It takes arguments, so it does not
'   appear in the macro dialog, and it is internal rather than supported API
'
' Author: Daniele Penza
' Updated: 2026-10-01
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECIDE
'-------------------------------------------------------------------------------
    'A success flag counts only for the operation the caller actually ran
        M_Ribbon_LifecycleSucceeded = ObservedSucceeded And _
            (VBA.StrComp(ObservedOperation, ExpectedOperation, vbBinaryCompare) = 0)

End Function

Public Function M_DemoSheet_ResolveShowOnToggle( _
    ByVal ExistedBefore As Boolean, _
    ByVal VisibleBefore As Boolean) As Boolean
'
'-------------------------------------------------------------------------------
'                     RESOLVE THE DEMO SHEET TOGGLE ACTION
'-------------------------------------------------------------------------------
' PURPOSE
'   Decides whether the Ribbon demo command should show the demo sheet or hide it
'
' WHY THIS EXISTS
'   Ribbon_Demo read the sheet's visibility after ensuring it existed. Ensuring it
'   builds it visible on first use, so the very first click built the demo sheet
'   and immediately hid it again, and the command appeared to do nothing
'
'   The decision depends on state that exists only before the sheet is ensured,
'   so it cannot be read from the sheet afterwards. Isolating it here gives the
'   regression a deterministic target without pulling the demo builder into the
'   harness
'
' INPUTS
'   ExistedBefore
'     True when the demo sheet already existed before this command ran
'
'   VisibleBefore
'     True when that pre-existing sheet was visible. Ignored when ExistedBefore
'     is False
'
' RETURNS
'   True to show and activate the sheet, False to hide it
'
' BEHAVIOR
'   A sheet that did not exist has just been built and is always shown. A sheet
'   that existed toggles on the visibility it had before the command ran
'
' ERROR POLICY
'   Cannot raise. Boolean logic only
'
' DEPENDENCIES
'   None
'
' NOTES
'   xlSheetHidden and xlSheetVeryHidden are the same pre-existing state for this
'   decision. The caller collapses both to VisibleBefore = False, so a demo sheet
'   hidden either way is shown by the next click
'
'   Ribbon_Demo is the only production consumer. The regression asserts through
'   this routine rather than restating the condition, so a change here cannot
'   pass a test that no longer describes the callback
'
'   Public only because the regression harness is a separate module. It takes
'   arguments, so it does not appear in the macro dialog, and #25 classifies it
'   as internal rather than supported API
'
' Author: Daniele Penza
' Updated: 2026-09-17
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' RESOLVE THE ACTION
'-------------------------------------------------------------------------------
    'A sheet this command just built is always shown, never hidden
        If Not ExistedBefore Then
            M_DemoSheet_ResolveShowOnToggle = True
            Exit Function
        End If
    'A pre-existing sheet toggles on the visibility it had beforehand
        M_DemoSheet_ResolveShowOnToggle = Not VisibleBefore

End Function

Public Sub Ribbon_Demo_Impl(ByVal control As IRibbonControl)

'
'-------------------------------------------------------------------------------
'                           RIBBON TOGGLE DEMO SHEET
'-------------------------------------------------------------------------------
' PURPOSE
'   Implements the supported entry point M_DatePicker.Ribbon_Demo
'
' WHY THIS EXISTS
'   The facade keeps the supported name and signature; the implementation
'   lives in this private module so internal code never calls the facade
'
' INPUTS
'   As documented on M_DatePicker.Ribbon_Demo
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   As documented on M_DatePicker.Ribbon_Demo
'
' ERROR POLICY
'   As documented on M_DatePicker.Ribbon_Demo. PROC_NAME keeps the supported name, so the
'   error source a caller sees is unchanged
'
' DEPENDENCIES
'   IRibbonControl
'   DP_DemoSheet_ResolveHostWorkbook
'   M_DemoSheet_RequireDemoPackage
'   M_DemoSheet_EnsureFromDemoPackage
'   DP_DEMO_SHEET_NAME
'   M_DemoSheet_ResolveShowOnToggle
'   DP_DemoSheet_HideVeryHidden
'   Ribbon_ReportError
'
' NOTES
'   Internal code calls this procedure, never the facade wrapper
'
' Author: Daniele Penza
' Updated: 2026-12-05
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME As String = "Ribbon_Demo"

    Dim HostBook        As Excel.Workbook   'Workbook that holds the demo sheet
    Dim DemoSheet       As Excel.Worksheet  'DatePicker demo worksheet
    Dim ExistingSheet   As Excel.Worksheet  'Demo sheet as it stood before this command
    Dim ExistedBefore   As Boolean          'True when the demo sheet already existed
    Dim VisibleBefore   As Boolean          'True when that pre-existing sheet was visible

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
    'Enable controlled error handling
        On Error GoTo ErrorHandler

'-------------------------------------------------------------------------------
' REQUIRE THE DEMO PACKAGE
'-------------------------------------------------------------------------------
    'Stop before a host workbook is created when the demo modules are missing
        M_DemoSheet_RequireDemoPackage

'-------------------------------------------------------------------------------
' RESOLVE HOST WORKBOOK
'-------------------------------------------------------------------------------
    'Resolve the workbook that should hold the demo sheet, creating one when the
    'component runs as an add-in and no open workbook already holds it
        Set HostBook = DP_DemoSheet_ResolveHostWorkbook(True)

    'Reject the case where no host workbook could be resolved
        If HostBook Is Nothing Then
            Err.Raise vbObjectError + 540, PROC_NAME, _
                "No workbook is available to hold the demo sheet."
        End If

'-------------------------------------------------------------------------------
' RESOLVE DEMO SHEET
'-------------------------------------------------------------------------------
    'Record whether the demo sheet already existed, and whether it was visible,
    'before anything can create it. Ensuring the sheet builds it visible, so a
    'visibility read taken afterwards cannot distinguish a sheet this command
    'just built from one the user had already opened
        On Error Resume Next
        Set ExistingSheet = HostBook.Worksheets(DP_DEMO_SHEET_NAME)
        Err.Clear
    'Restore this procedure's own handler after its own error-mode change
        On Error GoTo ErrorHandler
        ExistedBefore = Not (ExistingSheet Is Nothing)
    'Collapse xlSheetHidden and xlSheetVeryHidden to one hidden state
        If ExistedBefore Then
            VisibleBefore = (ExistingSheet.Visible = xlSheetVisible)
        End If
        Set ExistingSheet = Nothing
    'Build the demo sheet on first use, through the demo package, then return it
        Set DemoSheet = M_DemoSheet_EnsureFromDemoPackage(HostBook)

'-------------------------------------------------------------------------------
' TOGGLE DEMO SHEET
'-------------------------------------------------------------------------------
    'Apply the action resolved from the state captured before the sheet was
    'ensured, so a sheet this command just built is shown rather than hidden
        If M_DemoSheet_ResolveShowOnToggle(ExistedBefore, VisibleBefore) Then
            DemoSheet.Visible = xlSheetVisible
            DemoSheet.Activate
        Else
            DP_DemoSheet_HideVeryHidden
        End If

'-------------------------------------------------------------------------------
' EXIT PROCEDURE
'-------------------------------------------------------------------------------
    'Exit before the error handler
        Exit Sub

'-------------------------------------------------------------------------------
' ERROR HANDLER
'-------------------------------------------------------------------------------
ErrorHandler:
    'Report the Ribbon callback failure
        Ribbon_ReportError PROC_NAME, Err.Number, Err.Description

End Sub

Private Sub Ribbon_ReportError( _
    ByVal ProcedureName As String, _
    ByVal ErrorNumber As Long, _
    ByVal ErrorDescription As String)
'
'-------------------------------------------------------------------------------
'                              REPORT RIBBON ERROR
'-------------------------------------------------------------------------------
' PURPOSE
'   Reports Ribbon callback failures consistently
'
' WHY THIS EXISTS
'   Ribbon callbacks often fail silently or show poor diagnostics when errors
'   are not handled explicitly. This helper gives the user a clear message and
'   writes the same diagnostic to the Immediate Window
'
' INPUTS
'   ProcedureName
'     Name of the Ribbon callback that failed
'
'   ErrorNumber
'     Captured runtime error number
'
'   ErrorDescription
'     Captured runtime error description
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Builds a diagnostic message, writes it to the Immediate Window, and displays
'   it in a message box
'
' ERROR POLICY
'   Suppresses reporting errors so the error reporter cannot raise a secondary
'   Ribbon callback failure
'
' DEPENDENCIES
'   DP_MSGBOX_TITLE
'
' NOTES
'   Keep this helper private. RibbonX should call only the public callback
'   procedures
'
' Author: Daniele Penza
' Updated: 2026-05-15
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Dim MessageText As String       'User-facing diagnostic message

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
    'Suppress secondary reporting errors
        On Error Resume Next

'-------------------------------------------------------------------------------
' BUILD MESSAGE
'-------------------------------------------------------------------------------
    'Build the diagnostic message
        MessageText = _
            "Date / Time Picker Ribbon action failed." & VBA.vbCrLf & VBA.vbCrLf & _
            "Procedure: " & ProcedureName & VBA.vbCrLf & _
            "Error: " & VBA.CStr(ErrorNumber) & VBA.vbCrLf & _
            "Description: " & ErrorDescription

'-------------------------------------------------------------------------------
' REPORT MESSAGE
'-------------------------------------------------------------------------------
    'Write the diagnostic message to the Immediate Window
        Debug.Print MessageText

    'Display the diagnostic message to the user
        VBA.MsgBox MessageText, vbExclamation, DP_MSGBOX_TITLE

'-------------------------------------------------------------------------------
' EXIT
'-------------------------------------------------------------------------------
    'Clear any suppressed reporting error
        Err.Clear

    'Restore normal error handling
        On Error GoTo 0

End Sub

Public Sub DP_DemoSheet_HideVeryHidden()

'
'-------------------------------------------------------------------------------
'                          HIDE DEMO SHEET VERY HIDDEN
'-------------------------------------------------------------------------------
' PURPOSE
'   Hides the DatePicker demo worksheet using xlSheetVeryHidden
'
' WHY THIS EXISTS
'   The demo worksheet is useful for showcase and validation, but it should not
'   remain visible in normal user workflows or be accidentally saved as the
'   active workbook surface
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Resolves the demo worksheet, activates a safe visible non-demo worksheet
'   when needed, and sets the demo worksheet to xlSheetVeryHidden
'
' ERROR POLICY
'   Best-effort cleanup. Suppresses errors because workbook open, save, and
'   close lifecycle should not be interrupted by a missing demo sheet, protected
'   workbook structure, or unavailable workbook window
'
' DEPENDENCIES
'   DP_DemoSheet_ResolveHostWorkbook
'   Excel.Worksheet
'   DP_DEMO_SHEET_NAME
'   DP_DemoSheet_GetSafeVisibleSheet
'
' NOTES
'   Excel requires at least one visible worksheet. This routine therefore exits
'   safely when no visible non-demo worksheet is available
'
'   Safe to call repeatedly
'
' Author: Daniele Penza
' Updated: 2026-08-22
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Dim HostBook        As Excel.Workbook        'Workbook that holds the demo sheet
    Dim DemoSheet       As Excel.Worksheet       'DatePicker demo worksheet
    Dim SafeSheet       As Excel.Worksheet       'Visible non-demo worksheet

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
    'Suppress lifecycle cleanup errors
        On Error Resume Next

'-------------------------------------------------------------------------------
' RESOLVE DEMO SHEET
'-------------------------------------------------------------------------------
    'Resolve the workbook that holds the demo sheet
        Set HostBook = DP_DemoSheet_ResolveHostWorkbook(False)

    'Exit if no open workbook holds a demo sheet
        If HostBook Is Nothing Then GoTo CleanExit

    'Retrieve the demo worksheet from the resolved workbook
        Set DemoSheet = HostBook.Worksheets(DP_DEMO_SHEET_NAME)

    'Exit if the demo worksheet is not available
        If DemoSheet Is Nothing Then GoTo CleanExit

'-------------------------------------------------------------------------------
' EXIT IF ALREADY VERY HIDDEN
'-------------------------------------------------------------------------------
    'Exit if the demo worksheet is already very hidden
        If DemoSheet.Visible = xlSheetVeryHidden Then GoTo CleanExit

'-------------------------------------------------------------------------------
' HANDLE NON-VISIBLE DEMO SHEET
'-------------------------------------------------------------------------------
    'Convert ordinary hidden state to very hidden without changing active sheet
        If DemoSheet.Visible <> xlSheetVisible Then
            DemoSheet.Visible = xlSheetVeryHidden
            GoTo CleanExit
        End If

'-------------------------------------------------------------------------------
' RESOLVE SAFE VISIBLE SHEET
'-------------------------------------------------------------------------------
    'Find a visible non-demo worksheet before hiding the demo worksheet
        Set SafeSheet = DP_DemoSheet_GetSafeVisibleSheet(DemoSheet)

    'Exit if no safe visible worksheet exists
        If SafeSheet Is Nothing Then GoTo CleanExit

'-------------------------------------------------------------------------------
' MOVE ACTIVE SHEET WHEN NEEDED
'-------------------------------------------------------------------------------
    'Activate the safe sheet when the demo sheet is currently active
        If Excel.Application.ActiveSheet Is DemoSheet Then SafeSheet.Activate

'-------------------------------------------------------------------------------
' HIDE DEMO SHEET
'-------------------------------------------------------------------------------
    'Set the demo worksheet to very hidden
        DemoSheet.Visible = xlSheetVeryHidden

'-------------------------------------------------------------------------------
' CLEAN EXIT
'-------------------------------------------------------------------------------
CleanExit:
    'Clear any suppressed lifecycle error
        Err.Clear

    'Restore normal error handling
        On Error GoTo 0

End Sub

Public Sub M_DemoSheet_SetMacroNotice( _
    ByVal HostBook As Excel.Workbook, _
    ByVal IsVisible As Boolean)
'
'-------------------------------------------------------------------------------
'                         SHOW OR HIDE THE MACRO NOTICE
'-------------------------------------------------------------------------------
' PURPOSE
'   Shows or hides the macro notice row of the Start sheet of HostBook, without
'   changing whether HostBook counts as saved
'
' WHY THIS EXISTS
'   The Start sheet of the release demo workbook carries a notice that macros
'   are disabled (#312). The notice must be visible in the saved file, where a
'   reader without macros sees it, and hidden while macros run. Hiding a row
'   marks the workbook as changed, which would make Excel prompt to save a
'   workbook that was only opened
'
' INPUTS
'   HostBook
'     Workbook whose Start sheet holds the notice
'
'   IsVisible
'     True to show the notice row, False to hide it
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Does nothing for Nothing, an add-in, a workbook without a Start sheet, a
'   Start sheet without the notice name, or a row already in the requested
'   state. Otherwise records HostBook.Saved, shows or hides the row and
'   restores HostBook.Saved
'
' ERROR POLICY
'   Best-effort. Suppresses every error, because workbook open and save must
'   not be interrupted by the notice
'
' DEPENDENCIES
'   DP_DEMO_START_SHEET_NAME
'   DP_DEMO_MACRO_NOTICE_NAME
'
' NOTES
'   Workbook_Open hides the notice; Workbook_BeforeSave shows it and
'   Workbook_AfterSave hides it again, so every saved file shows it
'
'   The notice name is a worksheet-level name that demo/M_DP_DEMO.bas defines
'   when it builds the release Start sheet. The two modules share its text, as
'   they share the sheet names
'
'   Saved is restored to its own earlier value, not forced to True: a workbook
'   with unsaved changes still prompts on close
'
'   Public only so the workbook module and the regression harness can call it;
'   Option Private Module keeps it inside the project
'
' Author: Daniele Penza
' Updated: 2026-12-19
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME     As String = "M_DP_Core.M_DemoSheet_SetMacroNotice"

    Dim StartSheet      As Excel.Worksheet      'Start sheet of HostBook
    Dim NoticeCell      As Excel.Range          'Cell the notice name refers to
    Dim WasSaved        As Boolean              'HostBook.Saved before the change

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
    'Suppress errors: open and save must not be interrupted by the notice
        On Error Resume Next

'-------------------------------------------------------------------------------
' RESOLVE NOTICE
'-------------------------------------------------------------------------------
    'Exit for a missing workbook or an add-in, which shows no worksheet
        If HostBook Is Nothing Then GoTo CleanExit
        If HostBook.IsAddin Then GoTo CleanExit
    'Resolve the Start sheet
        Set StartSheet = HostBook.Worksheets(DP_DEMO_START_SHEET_NAME)
        If StartSheet Is Nothing Then GoTo CleanExit
    'Resolve the notice cell through its worksheet-level name
        Set NoticeCell = StartSheet.Range(DP_DEMO_MACRO_NOTICE_NAME)
        If NoticeCell Is Nothing Then GoTo CleanExit
    'Exit when the row is already in the requested state
        If NoticeCell.EntireRow.Hidden <> IsVisible Then GoTo CleanExit

'-------------------------------------------------------------------------------
' CHANGE ROW
'-------------------------------------------------------------------------------
    'Remember whether the workbook counted as saved
        WasSaved = HostBook.Saved
    'Show or hide the notice row
        NoticeCell.EntireRow.Hidden = Not IsVisible
    'Restore the saved state that the change cleared
        HostBook.Saved = WasSaved

'-------------------------------------------------------------------------------
' CLEAN EXIT
'-------------------------------------------------------------------------------
CleanExit:
    'Release object references
        Set NoticeCell = Nothing
        Set StartSheet = Nothing
    'Clear any suppressed error
        Err.Clear
    'Restore normal error handling
        On Error GoTo 0

End Sub

Public Sub M_DemoSheet_FitStartSheet(ByVal HostBook As Excel.Workbook)

'
'-------------------------------------------------------------------------------
'                          FIT THE COVER TO THE WINDOW
'-------------------------------------------------------------------------------
' PURPOSE
'   Zooms the Start sheet of HostBook so its cover fills the window, without
'   changing the active sheet or whether HostBook counts as saved
'
' WHY THIS EXISTS
'   The cover of #312 is drawn at a fixed size. At one zoom it looks small on a
'   large screen and is cut off at the bottom on a small one, because the free
'   height under the Ribbon differs from screen to screen. Excel's zoom to
'   selection computes the zoom for the window it is shown in
'
' INPUTS
'   HostBook
'     Workbook whose Start sheet holds the cover
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Does nothing for Nothing, an add-in, a workbook that is not the active
'   workbook, a workbook without a Start sheet, or a Start sheet without the
'   cover area name. Otherwise records HostBook.Saved and the active sheet,
'   activates the Start sheet, selects the cover area, zooms the window to it,
'   keeps the zoom between DP_DEMO_COVER_ZOOM_MIN and DP_DEMO_COVER_ZOOM_MAX,
'   selects A1, scrolls to the top left, activates the earlier sheet again and
'   restores HostBook.Saved
'
' ERROR POLICY
'   Best-effort. Suppresses every error, because opening the workbook and
'   showing the demo must not be interrupted by the zoom. On an error the
'   sheet keeps the zoom saved in the file
'
' DEPENDENCIES
'   DP_DEMO_START_SHEET_NAME
'   DP_DEMO_COVER_AREA_NAME
'   DP_DEMO_COVER_ZOOM_MIN
'   DP_DEMO_COVER_ZOOM_MAX
'
' NOTES
'   Workbook_Open calls it for the release demo workbook, and the demo package
'   calls it after it builds the cover of a workbook that the add-in's Demo
'   command created. With macros disabled the zoom saved in the file applies
'
'   The zoom of a window is kept per sheet, so the Start sheet keeps the fitted
'   zoom after the earlier sheet is activated again
'
'   The cover area name is a worksheet-level name that demo/M_DP_DEMO.bas
'   defines when it builds the cover. The two modules share its text, as they
'   share the sheet names
'
'   Public only so the workbook module and the demo package can call it;
'   Option Private Module keeps it inside the project
'
' Author: Daniele Penza
' Updated: 2026-12-19
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME     As String = "M_DP_Core.M_DemoSheet_FitStartSheet"

    Dim StartSheet      As Excel.Worksheet      'Start sheet of HostBook
    Dim CoverArea       As Excel.Range          'Range the cover area name refers to
    Dim PriorSheet      As Object               'Sheet that was active before the fit
    Dim FitWindow       As Excel.Window         'Window that shows HostBook
    Dim WasSaved        As Boolean              'HostBook.Saved before the fit

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
    'Suppress errors: opening and the demo must not be interrupted by the zoom
        On Error Resume Next

'-------------------------------------------------------------------------------
' RESOLVE COVER
'-------------------------------------------------------------------------------
    'Exit for a missing workbook or an add-in, which shows no worksheet
        If HostBook Is Nothing Then GoTo CleanExit
        If HostBook.IsAddin Then GoTo CleanExit
    'Exit unless HostBook is shown in the active window
        If Not Excel.Application.ActiveWorkbook Is HostBook Then GoTo CleanExit
        Set FitWindow = Excel.Application.ActiveWindow
        If FitWindow Is Nothing Then GoTo CleanExit
    'Resolve the Start sheet
        Set StartSheet = HostBook.Worksheets(DP_DEMO_START_SHEET_NAME)
        If StartSheet Is Nothing Then GoTo CleanExit
    'Resolve the cover area through its worksheet-level name
        Set CoverArea = StartSheet.Range(DP_DEMO_COVER_AREA_NAME)
        If CoverArea Is Nothing Then GoTo CleanExit

'-------------------------------------------------------------------------------
' FIT ZOOM
'-------------------------------------------------------------------------------
    'Remember whether the workbook counted as saved, and the active sheet
        WasSaved = HostBook.Saved
        Set PriorSheet = HostBook.ActiveSheet
    'Show the Start sheet in the window
        If Not PriorSheet Is StartSheet Then StartSheet.Activate
    'Zoom the window to the cover area
        CoverArea.Select
        FitWindow.Zoom = True
    'Keep the zoom readable on a small window and moderate on a large one
        If FitWindow.Zoom > DP_DEMO_COVER_ZOOM_MAX Then FitWindow.Zoom = DP_DEMO_COVER_ZOOM_MAX
        If FitWindow.Zoom < DP_DEMO_COVER_ZOOM_MIN Then FitWindow.Zoom = DP_DEMO_COVER_ZOOM_MIN
    'Leave one cell selected and the cover at the top left
        StartSheet.Range("A1").Select
        FitWindow.ScrollRow = 1
        FitWindow.ScrollColumn = 1

'-------------------------------------------------------------------------------
' RESTORE STATE
'-------------------------------------------------------------------------------
    'Activate the earlier sheet again
        If Not PriorSheet Is Nothing Then
            If Not PriorSheet Is StartSheet Then PriorSheet.Activate
        End If
    'Restore the saved state that the fit may have cleared
        HostBook.Saved = WasSaved

'-------------------------------------------------------------------------------
' CLEAN EXIT
'-------------------------------------------------------------------------------
CleanExit:
    'Release object references
        Set CoverArea = Nothing
        Set StartSheet = Nothing
        Set PriorSheet = Nothing
        Set FitWindow = Nothing
    'Clear any suppressed error
        Err.Clear
    'Restore normal error handling
        On Error GoTo 0

End Sub

Public Function M_DemoSheet_CreateHostWorkbook() As Excel.Workbook

'
'-------------------------------------------------------------------------------
'                          CREATE A DEMO HOST WORKBOOK
'-------------------------------------------------------------------------------
' PURPOSE
'   Creates the workbook that holds the demo sheet when the component runs as
'   an add-in: one worksheet, named Start, carrying a short note
'
' WHY THIS EXISTS
'   Workbooks.Add left Excel's default sheet beside the demo sheet, empty, so it
'   looked like a mistake. A second sheet is still needed: hiding the demo sheet
'   requires another visible sheet in the workbook (#248)
'
' INPUTS
'   None
'
' RETURNS
'   The new workbook, active, with exactly one worksheet
'
' BEHAVIOR
'   Adds a workbook from the single-worksheet template, whatever number of
'   sheets Excel adds by default, names the sheet Start and writes the note: what
'   the workbook is, that Ribbon Demo shows or hides the demo sheet, and that
'   the workbook can be closed without saving
'
' ERROR POLICY
'   Raises with PROC_NAME as the source. A workbook created before the failure
'   is closed without saving
'
' DEPENDENCIES
'   Excel.Application.Workbooks
'   DP_DEMO_START_SHEET_NAME
'   DP_MSGBOX_TITLE
'
' NOTES
'   Public only so the regression harness can check the workbook it creates;
'   Option Private Module keeps it inside the project
'
' Author: Daniele Penza
' Updated: 2026-12-05
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME         As String = "M_DP_Core.M_DemoSheet_CreateHostWorkbook"

    Dim NewBook             As Excel.Workbook       'Workbook created for the demo
    Dim StartSheet          As Excel.Worksheet      'Its only worksheet
    Dim ErrorNumber         As Long                 'Captured error number
    Dim ErrorDescription    As String               'Captured error description

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
    'Route failures to the error handler
        On Error GoTo ErrorHandler

'-------------------------------------------------------------------------------
' CREATE THE WORKBOOK
'-------------------------------------------------------------------------------
    'Start from the single-worksheet template, whatever Excel's default sheet count
        Set NewBook = Excel.Application.Workbooks.Add(xlWBATWorksheet)
        Set StartSheet = NewBook.Worksheets(1)

'-------------------------------------------------------------------------------
' PREPARE THE START SHEET
'-------------------------------------------------------------------------------
    'Name the sheet so it reads as part of the demo
        StartSheet.Name = DP_DEMO_START_SHEET_NAME
    'Title the note
        StartSheet.Range("A1").Value = DP_MSGBOX_TITLE & " demo"
        StartSheet.Range("A1").Font.Bold = True
        StartSheet.Range("A1").Font.Size = 14
    'Explain the workbook and how to use it
        StartSheet.Range("A3").Value = "This workbook was created by the Demo button on the " & _
            "Date / Time Picker Ribbon to hold the DATE PICKER DEMO sheet."
        StartSheet.Range("A4").Value = "Click Demo on the Ribbon to show or hide the demo sheet."
        StartSheet.Range("A5").Value = "You can close this workbook without saving it."

'-------------------------------------------------------------------------------
' RETURN VALUE
'-------------------------------------------------------------------------------
    'Return the prepared workbook
        Set M_DemoSheet_CreateHostWorkbook = NewBook

'-------------------------------------------------------------------------------
' EXIT PROCEDURE
'-------------------------------------------------------------------------------
    'Release object references
        Set StartSheet = Nothing
        Set NewBook = Nothing
        Exit Function

'-------------------------------------------------------------------------------
' ERROR HANDLER
'-------------------------------------------------------------------------------
ErrorHandler:
    'Capture the error number
        ErrorNumber = Err.Number
    'Capture the error description
        ErrorDescription = Err.Description
    'Suppress cleanup errors
        On Error Resume Next
    'Close a half-prepared workbook without saving
        If Not NewBook Is Nothing Then NewBook.Close SaveChanges:=False
        Set StartSheet = Nothing
        Set NewBook = Nothing
    'Restore normal error handling
        On Error GoTo 0
    'Raise a descriptive error
        Err.Raise ErrorNumber, PROC_NAME, "Demo workbook creation failed: " & ErrorDescription

End Function

Public Sub M_DemoSheet_RequireDemoPackage( _
    Optional ByVal ProbeName As String = DP_DEMO_PROBE_MACRO)
'
'-------------------------------------------------------------------------------
'                    REQUIRE THE DEMO PACKAGE TO BE PRESENT
'-------------------------------------------------------------------------------
' PURPOSE
'   Raises a clear error when the demo modules are not part of this VBA project
'
' WHY THIS EXISTS
'   Production source must compile without the demo/ modules (#86), so it
'   reaches the demo builder only by name through Application.Run. A missing
'   macro then fails at run time with Excel's generic "Cannot run the macro"
'   message. Asking the demo package a harmless question first turns that into
'   one deterministic error that says what is missing
'
' INPUTS
'   ProbeName
'     Name of the demo macro that answers True when the demo is installed.
'     Defaults to DP_DEMO_PROBE_MACRO; the regression harness passes a name
'     that does not exist to prove the missing-package path
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Runs the probe through Application.Run with the workbook-qualified name.
'   Returns when the probe ran and answered True. Raises otherwise, without
'   creating, changing or activating anything
'
' ERROR POLICY
'   Raises vbObjectError + 541 with PROC_NAME as the source when the probe
'   cannot be run, raises, or does not answer True
'
' DEPENDENCIES
'   Excel.Application.Run
'   M_GetQualifiedMacroName
'   DP_DEMO_PROBE_MACRO
'
' NOTES
'   Any failure of the probe is read as "not installed": the probe has no
'   other way to fail, so a failure cannot hide a real defect of the demo
'
'   Public only so the regression harness can call it; Option Private Module
'   keeps it inside the project
'
' Author: Daniele Penza
' Updated: 2026-12-12
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME     As String = "M_DP_Core.M_DemoSheet_RequireDemoPackage"

    Dim ProbeAnswer     As Variant  'Value the probe returned
    Dim ProbeFailed     As Boolean  'True when the probe could not be run or raised

'-------------------------------------------------------------------------------
' ASK THE DEMO PACKAGE
'-------------------------------------------------------------------------------
    'Run the probe by name, so production source keeps no reference to demo code
        On Error Resume Next
        ProbeAnswer = Excel.Application.Run(M_GetQualifiedMacroName(ProbeName))
        ProbeFailed = (Err.Number <> 0)
        Err.Clear
    'Restore normal error handling
        On Error GoTo 0

'-------------------------------------------------------------------------------
' REJECT A MISSING PACKAGE
'-------------------------------------------------------------------------------
    'Accept only a probe that ran and answered True
        If Not ProbeFailed Then
            If VBA.VarType(ProbeAnswer) = vbBoolean Then
                If ProbeAnswer Then Exit Sub
            End If
        End If
    'Say what is missing and how to add it
        Err.Raise vbObjectError + 541, PROC_NAME, _
            "The demo sheet is not part of this installation. Import " & _
            "demo/M_DP_DEMO.bas and the demo/M_DEMO_*.bas modules to use it."

End Sub

Private Function M_DemoSheet_EnsureFromDemoPackage( _
    ByVal HostBook As Excel.Workbook) As Excel.Worksheet
'
'-------------------------------------------------------------------------------
'                ENSURE THE DEMO SHEET THROUGH THE DEMO PACKAGE
'-------------------------------------------------------------------------------
' PURPOSE
'   Asks the demo package to build the demo sheet when it is missing, then
'   returns the sheet
'
' WHY THIS EXISTS
'   The demo builder lives under demo/, which production source must not
'   reference at compile time (#86). This is the one place where production
'   code reaches it, by name
'
' INPUTS
'   HostBook
'     Workbook that holds, or will hold, the demo sheet
'
' RETURNS
'   The demo worksheet of HostBook
'
' BEHAVIOR
'   Runs DP_DEMO_ENSURE_MACRO through Application.Run with HostBook. That macro
'   returns an existing demo sheet unchanged and builds a missing one. The sheet
'   is then read back from HostBook by name
'
' ERROR POLICY
'   Errors raised while the demo package builds the sheet reach the caller.
'   Raises vbObjectError + 542 with PROC_NAME as the source when HostBook still
'   has no demo sheet afterwards
'
' DEPENDENCIES
'   Excel.Application.Run
'   M_GetQualifiedMacroName
'   DP_DEMO_ENSURE_MACRO
'   DP_DEMO_SHEET_NAME
'
' NOTES
'   Call M_DemoSheet_RequireDemoPackage first, so a missing package is reported
'   as such rather than as Excel's generic macro error
'
'   The sheet is read back by name instead of taken from Application.Run's
'   return value, so the contract with the demo package is the sheet name both
'   sides already share
'
' Author: Daniele Penza
' Updated: 2026-12-05
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME     As String = "M_DP_Core.M_DemoSheet_EnsureFromDemoPackage"

    Dim DemoSheet       As Excel.Worksheet  'Demo sheet read back from HostBook

'-------------------------------------------------------------------------------
' BUILD THROUGH THE DEMO PACKAGE
'-------------------------------------------------------------------------------
    'Ask the demo package to return or build the demo sheet in HostBook
        Excel.Application.Run M_GetQualifiedMacroName(DP_DEMO_ENSURE_MACRO), HostBook

'-------------------------------------------------------------------------------
' READ THE SHEET BACK
'-------------------------------------------------------------------------------
    'Look the sheet up by the name both sides share
        On Error Resume Next
        Set DemoSheet = HostBook.Worksheets(DP_DEMO_SHEET_NAME)
        Err.Clear
    'Restore normal error handling
        On Error GoTo 0
    'Reject a build that left no demo sheet behind
        If DemoSheet Is Nothing Then
            Err.Raise vbObjectError + 542, PROC_NAME, _
                "The demo package did not create the '" & DP_DEMO_SHEET_NAME & "' sheet."
        End If

'-------------------------------------------------------------------------------
' RETURN VALUE
'-------------------------------------------------------------------------------
    'Return the demo sheet
        Set M_DemoSheet_EnsureFromDemoPackage = DemoSheet
        Set DemoSheet = Nothing

End Function

Private Function DP_DemoSheet_ResolveHostWorkbook( _
    ByVal CreateWhenMissing As Boolean) As Excel.Workbook
'
'-------------------------------------------------------------------------------
'                          RESOLVE DEMO HOST WORKBOOK
'-------------------------------------------------------------------------------
' PURPOSE
'   Resolves the workbook that holds, or should hold, the DatePicker demo sheet
'
' WHY THIS EXISTS
'   The demo routines previously resolved the sheet from ThisWorkbook. That is
'   correct when the component is embedded in the demo workbook and wrong when it
'   is loaded as an add-in, where ThisWorkbook is the add-in and has no
'   worksheets at all
'
'   Centralizing the decision keeps the four demo routines in agreement about
'   which workbook they are operating on
'
' INPUTS
'   CreateWhenMissing
'     True to add a new workbook when running as an add-in and no open workbook
'     already holds the demo sheet
'
' RETURNS
'   Workbook that holds or will hold the demo sheet, or Nothing
'
' BEHAVIOR
'   Returns ThisWorkbook when the component is embedded
'
'   When running as an add-in, returns the first open workbook that already holds
'   the demo sheet. Creates one through M_DemoSheet_CreateHostWorkbook when none
'   does and CreateWhenMissing is True. Otherwise returns Nothing
'
' ERROR POLICY
'   Safe default. Returns Nothing rather than raising when no workbook can be
'   resolved, so lifecycle cleanup paths can exit quietly
'
' DEPENDENCIES
'   DP_DEMO_SHEET_NAME
'   M_DemoSheet_CreateHostWorkbook
'
' NOTES
'   The add-in deliberately does not build the demo into whichever workbook
'   happens to be active. Adding an unrequested sheet to a user's live workbook
'   is a worse outcome than opening a new one
'
'   An add-in, a workbook with protected structure, and a workbook already
'   holding the demo are all distinguished here rather than left to fail later
'
' Author: Daniele Penza
' Updated: 2026-12-05
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME     As String = "M_DP_Core.DP_DemoSheet_ResolveHostWorkbook"

    Dim CandidateBook   As Excel.Workbook       'Workbook scan variable
    Dim ProbeSheet      As Excel.Worksheet      'Demo sheet probe

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
    'Return the safe default unless a workbook can be resolved
        Set DP_DemoSheet_ResolveHostWorkbook = Nothing
    'Suppress resolution errors through the local fail-safe path
        On Error GoTo FailSafe

'-------------------------------------------------------------------------------
' EMBEDDED DEPLOYMENT
'-------------------------------------------------------------------------------
    'Use the host workbook when the component is embedded in one
        If Not ThisWorkbook.IsAddin Then
            Set DP_DemoSheet_ResolveHostWorkbook = ThisWorkbook
            Exit Function
        End If

'-------------------------------------------------------------------------------
' REUSE AN OPEN DEMO WORKBOOK
'-------------------------------------------------------------------------------
    'Return the first open workbook that already holds the demo sheet
        For Each CandidateBook In Excel.Application.Workbooks
            'Skip add-ins, which cannot hold a worksheet
            If Not CandidateBook.IsAddin Then
                'Probe for the demo sheet without raising when it is absent
                Set ProbeSheet = Nothing
                On Error Resume Next
                Set ProbeSheet = CandidateBook.Worksheets(DP_DEMO_SHEET_NAME)
                Err.Clear
                On Error GoTo FailSafe
                'Return the workbook that already holds the demo sheet
                If Not ProbeSheet Is Nothing Then
                    Set DP_DemoSheet_ResolveHostWorkbook = CandidateBook
                    Exit Function
                End If
            End If
        Next CandidateBook

'-------------------------------------------------------------------------------
' CREATE A DEMO WORKBOOK
'-------------------------------------------------------------------------------
    'Exit with the safe default when the caller does not want one created
        If Not CreateWhenMissing Then Exit Function

    'Add a workbook to hold the demo rather than writing into the user's own
        Set DP_DemoSheet_ResolveHostWorkbook = M_DemoSheet_CreateHostWorkbook()

'-------------------------------------------------------------------------------
' EXIT PROCEDURE
'-------------------------------------------------------------------------------
    'Exit before the fail-safe handler
        Exit Function

'-------------------------------------------------------------------------------
' ERROR HANDLER
'-------------------------------------------------------------------------------
FailSafe:
    'Return the safe default
        Set DP_DemoSheet_ResolveHostWorkbook = Nothing
    'Clear the suppressed resolution error
        Err.Clear

End Function

Private Function DP_DemoSheet_GetSafeVisibleSheet( _
    ByVal DemoSheet As Excel.Worksheet) As Excel.Worksheet
'
'-------------------------------------------------------------------------------
'                            GET SAFE VISIBLE SHEET
'-------------------------------------------------------------------------------
' PURPOSE
'   Returns a visible non-demo worksheet that can remain visible while the demo
'   worksheet is hidden
'
' WHY THIS EXISTS
'   Excel does not allow all worksheets in a workbook to be hidden. Before the
'   demo worksheet is made very hidden, the workbook must have another visible
'   worksheet available
'
' INPUTS
'   DemoSheet
'     Demo worksheet that should be excluded from the search
'
' RETURNS
'   First visible non-demo worksheet in the workbook that owns the demo sheet
'   Nothing when no suitable worksheet exists
'
' BEHAVIOR
'   Scans the worksheets of the workbook that owns the supplied demo sheet and
'   returns the first visible worksheet that
'   is not the supplied demo worksheet
'
' ERROR POLICY
'   Best-effort lookup. Returns Nothing on error
'
' DEPENDENCIES
'   Worksheet.Parent
'   Excel.Worksheet
'
' NOTES
'   This helper does not create sheets and does not change visibility
'
' Author: Daniele Penza
' Updated: 2026-08-22
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Dim WS As Excel.Worksheet       'Worksheet scan variable

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
    'Suppress lookup errors
        On Error Resume Next

'-------------------------------------------------------------------------------
' FIND SAFE SHEET
'-------------------------------------------------------------------------------
    'Loop through worksheets in the workbook that owns the demo sheet
        For Each WS In DemoSheet.Parent.Worksheets
            'Return the first visible worksheet that is not the demo sheet
            If Not WS Is DemoSheet Then
                If WS.Visible = xlSheetVisible Then
                    Set DP_DemoSheet_GetSafeVisibleSheet = WS
                    Exit Function
                End If
            End If
        Next WS

'-------------------------------------------------------------------------------
' FALLBACK
'-------------------------------------------------------------------------------
    'Return Nothing when no safe visible sheet is available
        Set DP_DemoSheet_GetSafeVisibleSheet = Nothing

End Function

Private Sub Ribbon_ReportInfo(ByVal MessageText As String)

'
'-------------------------------------------------------------------------------
'                              REPORT RIBBON INFO
'-------------------------------------------------------------------------------
' PURPOSE
'   Displays a standard informational message for successful Ribbon actions
'
' WHY THIS EXISTS
'   Some Ribbon actions, such as runtime repair, complete without a visible UI
'   change. A confirmation message reassures the user that the action completed
'
' INPUTS
'   MessageText
'     Message to display to the user
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Writes the message to the Immediate Window and shows a standard information
'   message box
'
' ERROR POLICY
'   Suppresses reporting errors so the info reporter cannot raise a secondary
'   Ribbon callback failure
'
' DEPENDENCIES
'   DP_MSGBOX_TITLE
'
' NOTES
'   Keep this helper private. RibbonX should call only the public callbacks
'
' Author: Daniele Penza
' Updated: 2026-05-15
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
    'Suppress secondary reporting errors
        On Error Resume Next

'-------------------------------------------------------------------------------
' REPORT MESSAGE
'-------------------------------------------------------------------------------
    'Write the message to the Immediate Window
        Debug.Print MessageText

    'Show the message to the user
        VBA.MsgBox MessageText, vbInformation, DP_MSGBOX_TITLE

'-------------------------------------------------------------------------------
' EXIT
'-------------------------------------------------------------------------------
    'Clear any suppressed reporting error
        Err.Clear

    'Restore normal error handling
        On Error GoTo 0

End Sub
