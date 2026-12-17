Attribute VB_Name = "M_cDP_TestWindow"

Option Explicit
Option Private Module

'
'-------------------------------------------------------------------------------
' MODULE: M_cDP_TestWindow
'-------------------------------------------------------------------------------
' PURPOSE
'   Holds the Application-state, window-style and window-recovery regression
'   suites
'
' WHY THIS EXISTS
'   Splits the regression harness by domain (#61), so each module stays
'   readable and a suite is found by what it tests
'
' INPUTS
'   None at module level
'
' RETURNS
'   Nothing at module level
'
' BEHAVIOR
'   Each TST_DP_RunSuite_* procedure runs one suite. M_cDP_TestSupport
'   dispatches it by name through TST_DP_RunSuiteSafe, in the order of
'   TST_DP_SuiteRegistry. The other procedures are helpers only these suites
'   use
'
' ERROR POLICY
'   A suite records assertion failures and continues. An error that escapes a
'   suite is recorded by TST_DP_RunSuiteSafe, and the run goes on with the next
'   suite
'
' DEPENDENCIES
'   M_cDP_TestSupport
'   M_DatePicker
'   M_DP_Window
'   UF_DatePicker
'   Excel object model
'
' NOTES
'   Option Private Module keeps these procedures out of the Alt+F8 macro list
'   and out of other VBA projects. A procedure is Public only where another
'   harness module calls it
'
'   Run one suite on its own with TST_DP_RunSuites of M_cDP_Test
'
' UPDATED
'   2026-12-08
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' NATIVE DECLARATIONS FOR INDEPENDENT WINDOW-STYLE VERIFICATION
'-------------------------------------------------------------------------------
'   The window-style suite must be able to read the native style itself. Proving
'   a transaction only from the result the transaction returns is the function
'   testing itself
'
'   GWL_STYLE and WS_CAPTION are duplicated from M_DP_Window, where they are
'   Private. They are fixed Windows values and cannot drift
'-------------------------------------------------------------------------------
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


'
'-------------------------------------------------------------------------------
'
'                                 WINDOW SUITES
'
'-------------------------------------------------------------------------------
'

Private Function TST_DP_IsPickerFormVisibleForTest() As Boolean

'
'-------------------------------------------------------------------------------
'                        IS A PICKER FORM VISIBLE (TEST)
'-------------------------------------------------------------------------------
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
' INPUTS
'   None
'
' RETURNS
'   True when an entry of VBA.UserForms named UF_DatePicker is visible. False
'   when none is, or when the enumeration fails
'
' BEHAVIOR
'   Walks VBA.UserForms, compares each name with UF_DatePicker without regard
'   to case, and stops at the first visible instance
'
' ERROR POLICY
'   Never raises. Enumeration errors are suppressed and cleared
'
' DEPENDENCIES
'   VBA.UserForms
'
' NOTES
'   Called by TST_DP_RunSuite_WindowRecovery after a form load that is expected
'   to fail
'
' Author: Daniele Penza
' Updated: 2026-09-18
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Dim LoadedForm      As Object       'Iterated loaded form

'-------------------------------------------------------------------------------
' SEARCH
'-------------------------------------------------------------------------------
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

Public Sub TST_DP_RunSuite_ApplicationState()

'
'-------------------------------------------------------------------------------
'                            APPLICATION STATE SUITE
'-------------------------------------------------------------------------------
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
'   gTST_DP_ScratchSheet
'
' NOTES
'   The harness itself runs with Application.EnableEvents = False, so the
'   suppressed-caller condition under test is the ambient run state
'
'   DP_Show is exercised here rather than in the UI smoke suite because event
'   preservation is a release-blocking assertion and must run unconditionally
'
' Author: Daniele Penza
' Updated: 2026-12-04
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME         As String = "M_cDP_TestWindow.TST_DP_RunSuite_ApplicationState" 'Current procedure name

    Dim TargetCell          As Excel.Range      'Write-back target under test
    Dim WriteResult         As DP_WriteResult   'Structured write-back result
    Dim RestoredState       As Boolean          'Application.EnableEvents after write-back
    Dim ErrorNumber         As Long             'Captured error number
    Dim ErrorDescription    As String           'Captured error description
    Dim WriteValue          As Date             'Value passed to the write under test

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
    'Set the current suite name
        gTST_DP_CurrentSuite = "ApplicationState"
        On Error GoTo SuiteFail
    'Activate the scratch sheet
        TST_DP_ActivateWorksheetForTest gTST_DP_ScratchSheet
    'Establish the suppressed-caller condition under test
        Excel.Application.EnableEvents = False

'-------------------------------------------------------------------------------
' BOOTSTRAP PRESERVES CALLER STATE
'-------------------------------------------------------------------------------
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

'-------------------------------------------------------------------------------
' DP_START PRESERVES CALLER STATE
'-------------------------------------------------------------------------------
    'Start the runtime while the caller has events suppressed
        DP_Start
    'Assert DP_Start did not re-enable events
        TST_DP_AssertFalse "DP_Start preserves disabled events", _
            Excel.Application.EnableEvents

'-------------------------------------------------------------------------------
' DP_PRELOAD PRESERVES CALLER STATE
'-------------------------------------------------------------------------------
    'Restore the suppressed condition before the preload check
        Excel.Application.EnableEvents = False
    'Preload the form while the caller has events suppressed
        DP_Preload
    'Assert DP_Preload did not re-enable events
        TST_DP_AssertFalse "DP_Preload preserves disabled events", _
            Excel.Application.EnableEvents

'-------------------------------------------------------------------------------
' DP_SHOW PRESERVES CALLER STATE
'-------------------------------------------------------------------------------
    'Restore the suppressed condition before the show check
        Excel.Application.EnableEvents = False
    'Show the picker while the caller has events suppressed
        DP_Show
    'Assert DP_Show did not re-enable events
        TST_DP_AssertFalse "DP_Show preserves disabled events", _
            Excel.Application.EnableEvents
    'Close the picker before the write-back checks
        DP_Close

'-------------------------------------------------------------------------------
' WRITE-BACK RESTORES THE DISABLED CASE
'-------------------------------------------------------------------------------
    'Prepare a date-formatted target cell
        Set TargetCell = gTST_DP_ScratchSheet.Range("H10")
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

'-------------------------------------------------------------------------------
' WRITE-BACK RESTORES THE ENABLED CASE
'-------------------------------------------------------------------------------
    'Prepare a second date-formatted target cell
        Set TargetCell = gTST_DP_ScratchSheet.Range("H12")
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

'-------------------------------------------------------------------------------
' REPAIR STILL FORCE-ENABLES
'-------------------------------------------------------------------------------
    'Establish the suppressed condition before the repair check
        Excel.Application.EnableEvents = False
    'Repair the runtime, which is the only sanctioned force-enable path
        DP_RepairRuntime
    'Assert DP_RepairRuntime re-enabled events
        TST_DP_AssertTrue "DP_RepairRuntime force-enables events", _
            Excel.Application.EnableEvents

'-------------------------------------------------------------------------------
' EXIT PROCEDURE
'-------------------------------------------------------------------------------
    'Restore the harness run state
        Excel.Application.EnableEvents = False
    'Release object references
        Set TargetCell = Nothing
    'Exit after the suite completes
        Exit Sub

'-------------------------------------------------------------------------------
' ERROR HANDLER
'-------------------------------------------------------------------------------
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
'-------------------------------------------------------------------------------
'                           READ NATIVE WINDOW STYLE
'-------------------------------------------------------------------------------
' PURPOSE
'   Reads a window's style directly, so the window-style suite can verify native
'   state without asking the routine under test what it did.
'
' WHY THIS EXISTS
'   Proving a window-style transaction only from the result the transaction
'   returns is the function testing itself
'
' INPUTS
'   WindowHandle
'     Handle of the window to read
'
' RETURNS
'   The window's GWL_STYLE value; 0 on Mac or when the read fails
'
' BEHAVIOR
'   Calls GetWindowLongPtr on 64-bit and VBA7 hosts, GetWindowLong on legacy
'   hosts, and returns 0 on Mac
'
' ERROR POLICY
'   Never raises. Read errors are suppressed and cleared
'
' DEPENDENCIES
'   TST_DP_GetWindowLongPtr
'   TST_DP_GetWindowLong
'
' NOTES
'   The signature is split by #If VBA7 because LongPtr does not exist on
'   legacy hosts
'
' Author: Daniele Penza
' Updated: 2026-09-18
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' READ STYLE
'-------------------------------------------------------------------------------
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

Public Sub TST_DP_RunSuite_WindowRecovery()

'
'-------------------------------------------------------------------------------
'                             WINDOW RECOVERY SUITE
'-------------------------------------------------------------------------------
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
' Author: Daniele Penza
' Updated: 2026-08-27
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME As String = "M_cDP_TestWindow.TST_DP_RunSuite_WindowRecovery"   'Current procedure name

    Const FAULT_SET_WINDOW_POS  As Long = 3         'Matches M_DP_Window
    Const FAULT_ROLLBACK_STYLE  As Long = 1         'Matches M_DP_Window

    Dim LoadRaised              As Boolean          'True when the form load failed
    Dim OldUseWinAPI            As Boolean          'WinAPI styling setting on entry

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
    'Route failures to the suite handler and name the suite
        On Error GoTo SuiteFail
        gTST_DP_CurrentSuite = "WindowRecovery"

'-------------------------------------------------------------------------------
' START FROM A KNOWN STATE
'-------------------------------------------------------------------------------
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

'-------------------------------------------------------------------------------
' A CLEAN CALL LOADS THE FORM
'-------------------------------------------------------------------------------
    'No fault armed: styling applies and the form loads normally
        Load UF_DatePicker
        TST_DP_AssertTrue "Clean styling loads the form", _
            TST_DP_IsPickerFormLoadedForTest()
        Unload UF_DatePicker
        TST_DP_AssertFalse "Clean styling unloads cleanly", _
            TST_DP_IsPickerFormLoadedForTest()

'-------------------------------------------------------------------------------
' A ROLLED-BACK CALL STILL LOADS THE FORM
'-------------------------------------------------------------------------------
    'A primary failure whose rollback succeeds leaves the window in its known
    'original state, which is a supported outcome and must not block the load
        M_Window_Test_SetFaultInjection FAULT_SET_WINDOW_POS
        Load UF_DatePicker
        TST_DP_AssertTrue "Rolled-back styling still loads the form", _
            TST_DP_IsPickerFormLoadedForTest()
        Unload UF_DatePicker

'-------------------------------------------------------------------------------
' A RECOVERY-REQUIRED CALL FAILS THE LOAD
'-------------------------------------------------------------------------------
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

'-------------------------------------------------------------------------------
' THE ARMED FAULT IS CONSUMED, NOT STICKY
'-------------------------------------------------------------------------------
    'The next load must succeed, proving the failure came from the injected fault
    'and not from a state this suite left behind
        Load UF_DatePicker
        TST_DP_AssertTrue "The next load after a recovery failure succeeds", _
            TST_DP_IsPickerFormLoadedForTest()
        Unload UF_DatePicker

'-------------------------------------------------------------------------------
' A NON-ATTEMPT REMAINS SAFE
'-------------------------------------------------------------------------------
    'With styling disabled the call site is never reached, so the form loads with
    'its native chrome and nothing is treated as a recovery condition
        M_Settings_SetUseWinAPI False
        Load UF_DatePicker
        TST_DP_AssertTrue "WinAPI-disabled styling still loads the form", _
            TST_DP_IsPickerFormLoadedForTest()
        TST_DP_UnloadAllPickerFormsForTest
        TST_DP_AssertFalse "WinAPI-disabled load unloads cleanly", _
            TST_DP_IsPickerFormLoadedForTest()

'-------------------------------------------------------------------------------
' EXIT PROCEDURE
'-------------------------------------------------------------------------------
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

'-------------------------------------------------------------------------------
' ERROR HANDLER
'-------------------------------------------------------------------------------
SuiteFail:
    'Record the failure and clear the error
        TST_DP_RecordFail "Window recovery suite", _
            "Error " & VBA.CStr(Err.Number) & " - " & Err.Description
        Err.Clear
    'Restore state regardless
        Resume SuiteExit

End Sub

Public Sub TST_DP_RunSuite_WindowStyle()

'
'-------------------------------------------------------------------------------
'                              SUITE: WINDOW STYLE
'-------------------------------------------------------------------------------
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
' Author: Daniele Penza
' Updated: 2026-08-27
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME As String = "M_cDP_TestWindow.TST_DP_RunSuite_WindowStyle"  'Current procedure name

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

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
    'Route failures to the suite handler and name the suite
        On Error GoTo SuiteFail
        gTST_DP_CurrentSuite = "WindowStyle"
        PriorUseWinAPI = gDP_UseWinAPI

'-------------------------------------------------------------------------------
' RESOLVE A REAL WINDOW HANDLE
'-------------------------------------------------------------------------------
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

'-------------------------------------------------------------------------------
' SAFE NON-ATTEMPT PATHS
'-------------------------------------------------------------------------------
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

'-------------------------------------------------------------------------------
' SUCCESSFUL TRANSACTION
'-------------------------------------------------------------------------------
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

'-------------------------------------------------------------------------------
' PRE-COMMIT FAILURES
'-------------------------------------------------------------------------------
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

'-------------------------------------------------------------------------------
' POST-COMMIT FAILURES WITH SUCCESSFUL ROLLBACK
'-------------------------------------------------------------------------------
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

'-------------------------------------------------------------------------------
' ROLLBACK FAILURES
'-------------------------------------------------------------------------------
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

'-------------------------------------------------------------------------------
' ONE-SHOT CONSUMPTION
'-------------------------------------------------------------------------------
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

'-------------------------------------------------------------------------------
' EXIT PROCEDURE
'-------------------------------------------------------------------------------
SuiteExit:
    'Disarm the seam before anything else runs
        M_Window_Test_SetFaultInjection 0, 0
    'Restore the WinAPI setting the suite may have changed
        M_Settings_SetUseWinAPI PriorUseWinAPI
    'Leave the form styled rather than rolled back
        If FormHandle <> 0 Then M_Window_RemoveTitleBar UF_DatePicker
    'Exit after the suite completes
        Exit Sub

'-------------------------------------------------------------------------------
' ERROR HANDLER
'-------------------------------------------------------------------------------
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
