Attribute VB_Name = "M_DP_Runtime"

Option Explicit
Option Private Module

'
'-------------------------------------------------------------------------------
' MODULE: M_DP_Runtime
'-------------------------------------------------------------------------------
' PURPOSE
'   Owns the runtime manager and the lifecycle transactions: start, stop,
'   repair and the verified shutdown cleanup
'
' WHY THIS EXISTS
'   Start, stop and repair must release every shared registration they
'   create, in a fixed order, and report what they could not clean. The
'   lifecycle was one responsibility of M_DP_Core; one module now owns the
'   manager object and the lifecycle state (#59)
'
' INPUTS
'   None at module level
'
' RETURNS
'   Nothing at module level
'
' BEHAVIOR
'   Provides:
'     - M_Picker_EnsureManager, which creates the application-event manager
'     - DP_Start_Impl, DP_Stop_Impl and DP_RepairRuntime_Impl
'     - M_Lifecycle_Reconcile, which keeps this copy in line with the other
'       running copies when the active workbook or the list of copies changes
'     - M_Lifecycle_Cleanup, the ordered cleanup transaction, which calls the
'       verified teardown of each integration module
'     - M_Lifecycle_GetLastOutcome for the Ribbon reset callback
'     - the M_Lifecycle_Test_* seams used by the regression harness
'
' ERROR POLICY
'   Each procedure documents its own policy
'
' DEPENDENCIES
'   Excel object model
'   cDatePickerManager
'   M_DP_Lease (M_Lease_EnsureAdmitted, M_Lease_IsOwner, M_Lease_ReportRefusal,
'     M_Lease_TryAcquire, M_Lease_TryReclaimVanished, M_Lease_TryRelease,
'     M_Lease_LocalOwnerId, M_Lease_RefreshHostName,
'     M_Lease_RemoveDeadEntries, M_Lease_ServesActiveWorkbook)
'   M_DP_Registry (M_Registry_ReadText)
'   M_DP_FormBridge (DP_FORM_NAME, M_FormBridge_GetLoadedForm,
'     M_FormBridge_SetInitialDate)
'   M_DP_Settings (M_Settings_EnsureLoaded)
'   M_DP_Timer, M_DP_ContextMenu, M_DP_Keyboard, M_DP_GridIcon (verified
'     teardown and registration updates)
'   M_DP_MacroNames (M_GetQualifiedMacroName_ClearCache)
'
' NOTES
'   Option Private Module keeps every procedure out of other VBA projects
'   and out of the macro dialog. Procedures are Public only where another
'   module of the project calls them
'
' UPDATED
'   2027-01-01
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' PUBLIC STATE
'-------------------------------------------------------------------------------
    Public gDP_Manager                  As cDatePickerManager   'DatePicker manager/controller

'-------------------------------------------------------------------------------
' PRIVATE STATE
'-------------------------------------------------------------------------------
    'Issue #14 reconciliation state
    Private mDP_ReconciledRegistry                  As String   'Registry text this copy was last brought in line with

    'Issue #50 lifecycle transaction / deterministic fault state
    Private mDP_LifecycleFaultStep                  As String   'One-shot lifecycle fault step, blank when disarmed
    Private mDP_LifecycleFaultNumber                As Long     'One-shot lifecycle fault number
    Private mDP_LifecycleLastTrace                  As String   'Ordered cleanup trace from the last lifecycle transaction
    Private mDP_LifecycleLastCleanupDetail          As String   'First cleanup failure from the last lifecycle transaction
    Private mDP_LifecycleLastCriticalClean          As Boolean  'True when every critical cleanup step proved clean
    Private mDP_LifecycleLastLeaseReleased          As Boolean  'True when the last transaction verified lease release
    Private mDP_LifecycleLastPrimaryNumber          As Long     'Primary lifecycle failure number preserved across cleanup
    Private mDP_LifecycleLastPrimaryStep            As String   'Primary lifecycle failure step preserved across cleanup
    Private mDP_LifecycleLastPrimaryDescription     As String   'Primary lifecycle failure description preserved across cleanup
    Private mDP_LifecycleLastOperation              As String   'Lifecycle entry point represented by the current diagnostic state
    Private mDP_LifecycleLastSucceeded              As Boolean  'True only when the lifecycle entry point completed its contract
    Private mDP_LifecycleLastCleanupAttempted       As Boolean  'True once the lifecycle cleanup transaction was entered
    Private mDP_LifecycleLastCleanupFailureCount    As Long     'Number of cleanup steps that actually failed
    Private mDP_LifecycleLastLeaseWasAlreadyOwned   As Boolean  'True when the provider lease pre-dated the lifecycle call
    Private mDP_LifecycleLastLeaseAcquiredThisCall  As Boolean  'True when the lifecycle call acquired the provider lease


'
'-------------------------------------------------------------------------------
'
'                             RUNTIME AND LIFECYCLE
'
'-------------------------------------------------------------------------------
'

Public Sub M_Picker_EnsureManager()

'
'-------------------------------------------------------------------------------
'                           ENSURE DATEPICKER MANAGER
'-------------------------------------------------------------------------------
' PURPOSE
'   Ensures the global DatePicker manager object is instantiated and hooked
'
' WHY THIS EXISTS
'   The DatePicker manager owns the Excel Application event hooks used to
'   coordinate context-sensitive DatePicker behavior
'
'   After VBA reset, project import, workbook reload, or partial teardown, the
'   global manager reference may be missing or may exist without a valid
'   Application event hook
'
' INPUTS
'   None. The parameterless signature deliberately preserves eligibility for
'   Alt+F8, assigned controls and other Excel macro entry points.
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Ensures persisted settings are loaded, preserves the caller's Excel event
'   state, creates the manager when missing, and recreates it when the existing
'   manager is not hooked
'
' ERROR POLICY
'   Raises a descriptive runtime error if settings cannot be loaded, or if the
'   manager cannot be instantiated or re-instantiated
'
'   Does not raise when Excel events are disabled. That is a valid caller state
'
' DEPENDENCIES
'   Excel.Application.EnableEvents
'   M_Settings_EnsureLoaded
'   cDatePickerManager
'   gDP_Manager
'
' NOTES
'   2026-09-03 restored the parameterless Excel macro entry point
'
'   This routine is the canonical manager bootstrapper
'
'   The Is_Hooked check prevents a stale manager object from silently disabling
'   Application event handling
'
'   This routine does not modify Application.EnableEvents. A caller that
'   deliberately suppresses Excel events keeps that state across this call
'
'   A manager hooked while events are disabled is a valid, self-correcting state.
'   The WithEvents reference remains live and Excel resumes dispatching as soon
'   as the caller restores Application.EnableEvents = True
'
'   Is_Hooked reports the manager's own hook state and does not consult
'   Application.EnableEvents, so a suppressed-event session does not trigger
'   repeated manager recreation
'
'   DP_RepairRuntime is the only entry point that force-enables Excel events
'
' Author: Daniele Penza
' Updated: 2027-01-01
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME             As String = "M_Picker_EnsureManager"

    Dim ManagerNeedsCreate      As Boolean      'True when manager must be created
    Dim ManagerNeedsRecreate    As Boolean      'True when manager exists but is not hooked
    Dim ErrorNumber             As Long         'Captured error number
    Dim ErrorDescription        As String       'Captured error description

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
    'Route failures to the error handler
        On Error GoTo ErrorHandler

'-------------------------------------------------------------------------------
' VERIFY RUNTIME ADMISSION
'-------------------------------------------------------------------------------
    'Prove ownership before any side effect. This is the backstop for direct
    'calls to this technically public bootstrapper: supported entry paths admit
    'themselves first and exit quietly, so reaching here unadmitted means the
    'guard was bypassed rather than a user action being refused
        If Not M_Lease_TryAcquire() Then
            Err.Raise vbObjectError + 515, PROC_NAME, _
                "DatePicker manager admission refused: this copy cannot join the " & _
                "copies running in this Excel session"
        End If

'-------------------------------------------------------------------------------
' LOAD SETTINGS
'-------------------------------------------------------------------------------
    'Ensure persisted DatePicker settings are available before manager startup
        M_Settings_EnsureLoaded

'-------------------------------------------------------------------------------
' RESOLVE MANAGER STATE
'-------------------------------------------------------------------------------
    'Detect missing manager
        ManagerNeedsCreate = (gDP_Manager Is Nothing)
    'Check hook state only when a manager already exists
        If Not ManagerNeedsCreate Then
            ManagerNeedsRecreate = Not gDP_Manager.Is_Hooked
        End If

'-------------------------------------------------------------------------------
' RECREATE STALE MANAGER IF NEEDED
'-------------------------------------------------------------------------------
    'Release stale manager when the Application event hook is not active
        If ManagerNeedsRecreate Then
            Set gDP_Manager = Nothing
            ManagerNeedsCreate = True
        End If

'-------------------------------------------------------------------------------
' ENSURE MANAGER
'-------------------------------------------------------------------------------
    'Instantiate the manager when missing or after stale-manager release
        If ManagerNeedsCreate Then
            Set gDP_Manager = New cDatePickerManager
        End If

'-------------------------------------------------------------------------------
' VALIDATE MANAGER
'-------------------------------------------------------------------------------
    'Reject failed manager creation
        If gDP_Manager Is Nothing Then
            Err.Raise vbObjectError + 513, PROC_NAME, "DatePicker manager was not created"
        End If
    'Reject manager creation without Application event hook
        If Not gDP_Manager.Is_Hooked Then
            Err.Raise vbObjectError + 514, PROC_NAME, "DatePicker manager was created but Application events are not hooked"
        End If

'-------------------------------------------------------------------------------
' EXIT PROCEDURE
'-------------------------------------------------------------------------------
    'Leave before the error handler
        Exit Sub

'-------------------------------------------------------------------------------
' ERROR HANDLER
'-------------------------------------------------------------------------------
ErrorHandler:
    'Capture the error number
        ErrorNumber = Err.Number
    'Capture the error description
        ErrorDescription = Err.Description
    'Raise a descriptive error
        Err.Raise ErrorNumber, PROC_NAME, _
            "DatePicker manager initialization failed: " & ErrorDescription

End Sub

Public Sub M_Lifecycle_Reconcile(Optional ByVal OnlyIfChanged As Boolean = False)

'
'-------------------------------------------------------------------------------
'                        RECONCILE WITH THE OTHER COPIES
'-------------------------------------------------------------------------------
' PURPOSE
'   Brings this copy in line with the list of running copies and the active
'   workbook
'
' WHY THIS EXISTS
'   Several copies can run, and one of them serves each workbook. Which one it
'   is changes when another workbook comes to the front and when a copy starts,
'   stops or closes. No copy can tell the others, so each one looks (#14)
'
' INPUTS
'   OnlyIfChanged
'     True to stop when the registry is the same as at the last reconciliation.
'     For frequent events, which do not change the active workbook
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Always brings the registered name of this copy's workbook up to date and
'   removes the entries of copies whose workbook closed
'
'   Then, unless nothing changed:
'     - registers this copy again when its entry vanished, and stops when this
'       copy is not running
'     - takes the shortcut key over, or gives it back, for the active workbook
'     - removes this copy's grid icon when another copy serves that workbook
'
' ERROR POLICY
'   Best-effort. A failure is written to the Immediate Window, because the
'   caller is an Excel event
'
' DEPENDENCIES
'   M_Lease_RefreshHostName
'   M_Registry_ReadText
'   M_Lease_IsOwner
'   M_Lease_TryReclaimVanished
'   M_Lease_RemoveDeadEntries
'   M_KeyboardShortcut_Reconcile
'   M_Lease_ServesActiveWorkbook
'   M_GridIcon_Remove
'
' NOTES
'   A hidden icon of this copy still holds the icon name on its sheet, and the
'   copy that serves the workbook could not show its own. That is why the icon
'   is removed rather than hidden
'
'   The right-click entry is not handled here. Excel keeps one set of menus for
'   each window, so it is brought in line at the right-click itself
'
' Author: Daniele Penza
' Updated: 2027-01-01
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME         As String = "M_DP_Runtime.M_Lifecycle_Reconcile"    'Current procedure name

    Dim ErrorNumber         As Long             'Captured error number
    Dim ErrorDescription    As String           'Captured error description

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
    'Protect the calling Excel event
        On Error GoTo ErrorHandler

'-------------------------------------------------------------------------------
' KEEP THE REGISTERED NAME
'-------------------------------------------------------------------------------
    'A rename can raise no save event; without this another copy could take this
    'one for closed
        M_Lease_RefreshHostName

'-------------------------------------------------------------------------------
' DROP THE CLOSED COPIES
'-------------------------------------------------------------------------------
    'A copy that closed without DP_Stop leaves the list as it was. Its entry goes
    'before the comparison, so that its shortcut is taken over as well
        M_Lease_RemoveDeadEntries
    'Stop when no copy started, stopped or took the shortcut since the last time
        If OnlyIfChanged Then
            If VBA.StrComp(M_Registry_ReadText(), mDP_ReconciledRegistry, vbBinaryCompare) = 0 Then
                Exit Sub
            End If
        End If

'-------------------------------------------------------------------------------
' RECONCILE
'-------------------------------------------------------------------------------
    'Only a running copy takes part; one whose entry vanished registers again
        If Not M_Lease_IsOwner() Then
            If Not M_Lease_TryReclaimVanished(PROC_NAME) Then Exit Sub
            M_Lease_RemoveDeadEntries
        End If
    'Let the shortcut follow the active workbook
        M_KeyboardShortcut_Reconcile
    'Leave the worksheet to the copy that serves it
        If Not M_Lease_ServesActiveWorkbook() Then M_GridIcon_Remove
    'Remember the list, with the changes made here
        mDP_ReconciledRegistry = M_Registry_ReadText()

'-------------------------------------------------------------------------------
' EXIT PROCEDURE
'-------------------------------------------------------------------------------
    'Exit before the error handler
        Exit Sub

'-------------------------------------------------------------------------------
' ERROR HANDLER
'-------------------------------------------------------------------------------
ErrorHandler:
    'Capture the error number
        ErrorNumber = Err.Number
    'Capture the error description
        ErrorDescription = Err.Description
    'Write the diagnostic without interrupting the event
        Err.Clear
        Debug.Print PROC_NAME & " | Error=" & VBA.CStr(ErrorNumber) & " | " & ErrorDescription

End Sub

Private Sub M_Lifecycle_ResetObservation()

'
'-------------------------------------------------------------------------------
'                          RESET LIFECYCLE OBSERVATION
'-------------------------------------------------------------------------------
' PURPOSE
'   Clears every field describing the previous lifecycle operation
'
' WHY THIS EXISTS
'   The observation fields are module-level and outlive the call that wrote them.
'   A later operation that failed before reaching a given step would otherwise be
'   read through the previous operation's values, which is worse than having none
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Zeroes the trace, the cleanup detail and count, the primary failure, the
'   operation name, and every lease and success flag
'
' ERROR POLICY
'   Cannot raise. Assignment to module-level scalars only
'
' DEPENDENCIES
'   The mDP_Lifecycle* observation fields
'
' NOTES
'   Called at the top of DP_Start, DP_Stop and DP_RepairRuntime, before anything
'   those routines do can fail. Every entry point must reset before it observes,
'   or a refused call reports the last successful one
'
'   This clears observation only. It never touches the provider lease, the
'   manager, the timer or any Excel state
'
' Author: Daniele Penza
' Updated: 2026-09-05
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' RESET OBSERVATION
'-------------------------------------------------------------------------------
    'Clear the cleanup trace and its first failure detail
        mDP_LifecycleLastTrace = VBA.vbNullString
        mDP_LifecycleLastCleanupDetail = VBA.vbNullString
    'Clear the critical-clean and lease-release verdicts
        mDP_LifecycleLastCriticalClean = False
        mDP_LifecycleLastLeaseReleased = False
    'Clear the primary failure
        mDP_LifecycleLastPrimaryNumber = 0
        mDP_LifecycleLastPrimaryStep = VBA.vbNullString
        mDP_LifecycleLastPrimaryDescription = VBA.vbNullString
    'Clear the operation outcome
        mDP_LifecycleLastOperation = VBA.vbNullString
        mDP_LifecycleLastSucceeded = False
    'Clear the cleanup accounting
        mDP_LifecycleLastCleanupAttempted = False
        mDP_LifecycleLastCleanupFailureCount = 0
    'Clear the lease classification of the last call
        mDP_LifecycleLastLeaseWasAlreadyOwned = False
        mDP_LifecycleLastLeaseAcquiredThisCall = False

End Sub

Private Sub M_Lifecycle_SetPrimaryFailure( _
    ByVal ErrorNumber As Long, _
    ByVal StepName As String, _
    ByVal ErrorDescription As String)
'
'-------------------------------------------------------------------------------
'                          RECORD THE PRIMARY FAILURE
'-------------------------------------------------------------------------------
' PURPOSE
'   Records the failure that caused a lifecycle operation to stop
'
' WHY THIS EXISTS
'   Cleanup runs after the primary failure and can fail in its own right. Keeping
'   the primary cause in dedicated fields is what stops a cleanup failure from
'   overwriting the reason the operation stopped
'
' INPUTS
'   ErrorNumber
'     Number of the primary failure
'
'   StepName
'     Transaction step that produced it
'
'   ErrorDescription
'     Description of the primary failure
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Stores the three values in the primary-failure observation fields
'
' ERROR POLICY
'   Cannot raise. Assignment to module-level scalars only
'
' DEPENDENCIES
'   mDP_LifecycleLastPrimaryNumber
'   mDP_LifecycleLastPrimaryStep
'   mDP_LifecycleLastPrimaryDescription
'
' NOTES
'   The caller captures Err before any cleanup runs and passes the captured
'   values here. Reading the live Err object after cleanup would report whatever
'   the last suppressed cleanup operation left behind
'
' Author: Daniele Penza
' Updated: 2026-09-05
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' RECORD
'-------------------------------------------------------------------------------
    'Store the captured primary failure
        mDP_LifecycleLastPrimaryNumber = ErrorNumber
        mDP_LifecycleLastPrimaryStep = StepName
        mDP_LifecycleLastPrimaryDescription = ErrorDescription

End Sub

Private Function M_Lifecycle_TryConsumeFault( _
    ByVal StepName As String, _
    ByRef ErrorNumber As Long, _
    ByRef ErrorDescription As String) As Boolean
'
'-------------------------------------------------------------------------------
'                      CONSUME AN INJECTED LIFECYCLE FAULT
'-------------------------------------------------------------------------------
' PURPOSE
'   Reports whether a fault is armed for the named transaction step, and consumes
'   it when it is
'
' WHY THIS EXISTS
'   Startup and shutdown have to be proven to roll back from a failure at every
'   boundary, and none of those boundaries can be made to fail on demand by any
'   ordinary input. Without an injection seam the transaction logic would only
'   ever execute during a real defect
'
' INPUTS
'   StepName
'     Boundary being entered, for example Cleanup.Timer or Lease.Delete
'
'   ErrorNumber
'     Receives the armed error number when the fault fires
'
'   ErrorDescription
'     Receives a description naming the step
'
' RETURNS
'   True when a fault was armed for this step and has now been consumed
'
' BEHAVIOR
'   Matches the armed step name exactly, hands back the armed number, and disarms
'
' ERROR POLICY
'   Cannot raise. Comparison and assignment only
'
' DEPENDENCIES
'   mDP_LifecycleFaultStep
'   mDP_LifecycleFaultNumber
'
' NOTES
'   One-shot by construction: the armed step and number are cleared as the fault
'   is handed back, so an armed fault can never affect a second boundary or leak
'   into a later suite
'
'   The comparison is binary, so a step name that differs only in case does not
'   match. Callers pass literals that must equal the literals the tests arm
'
' Author: Daniele Penza
' Updated: 2026-09-05
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
    'Set safe default outputs
        ErrorNumber = 0
        ErrorDescription = VBA.vbNullString
        M_Lifecycle_TryConsumeFault = False

'-------------------------------------------------------------------------------
' MATCH THE ARMED STEP
'-------------------------------------------------------------------------------
    'Do nothing when no fault is armed
        If mDP_LifecycleFaultNumber = 0 Then Exit Function
    'Do nothing when the fault is armed for another step
        If VBA.StrComp(mDP_LifecycleFaultStep, StepName, vbBinaryCompare) <> 0 Then Exit Function

'-------------------------------------------------------------------------------
' CONSUME THE FAULT
'-------------------------------------------------------------------------------
    'Hand back the armed number and a description naming the step
        ErrorNumber = mDP_LifecycleFaultNumber
        ErrorDescription = "Injected lifecycle fault at " & StepName
    'Disarm, so the fault fires once
        mDP_LifecycleFaultStep = VBA.vbNullString
        mDP_LifecycleFaultNumber = 0
    'Report that the fault fired
        M_Lifecycle_TryConsumeFault = True

End Function

Private Sub M_Lifecycle_RaiseIfFault(ByVal StepName As String)

'
'-------------------------------------------------------------------------------
'                       RAISE AN INJECTED LIFECYCLE FAULT
'-------------------------------------------------------------------------------
' PURPOSE
'   Raises an armed fault outward, for boundaries that report failure by raising
'
' WHY THIS EXISTS
'   The cleanup helpers report failure through a Boolean and ByRef error fields,
'   but the startup steps run under a live error handler and fail by raising.
'   Both shapes need the same seam, so the seam is offered in both forms
'
' INPUTS
'   StepName
'     Boundary being entered
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Consumes a fault armed for the step and raises it. Returns silently when no
'   fault is armed for that step
'
' ERROR POLICY
'   Deliberately raises outward when a fault fires. The caller's own handler
'   decides what that means for the transaction
'
' DEPENDENCIES
'   M_Lifecycle_TryConsumeFault
'
' NOTES
'   The raised Source is M_Lifecycle_TestFault rather than the calling routine,
'   so an injected failure is never mistaken for a real one in a trace
'
' Author: Daniele Penza
' Updated: 2026-09-05
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME         As String = "M_DP_Runtime.M_Lifecycle_RaiseIfFault"

    Dim ErrorNumber         As Long             'Armed error number
    Dim ErrorDescription    As String           'Description naming the step

'-------------------------------------------------------------------------------
' RAISE
'-------------------------------------------------------------------------------
    'Raise the armed fault when one is armed for this step
        If M_Lifecycle_TryConsumeFault(StepName, ErrorNumber, ErrorDescription) Then
            Err.Raise ErrorNumber, "M_Lifecycle_TestFault", ErrorDescription
        End If

End Sub

Private Sub M_Lifecycle_RecordCleanupStep( _
    ByVal StepName As String, _
    ByVal Succeeded As Boolean, _
    ByVal ErrorNumber As Long, _
    ByVal ErrorDescription As String, _
    Optional ByVal CountFailure As Boolean = True)
'
'-------------------------------------------------------------------------------
'                            RECORD ONE CLEANUP STEP
'-------------------------------------------------------------------------------
' PURPOSE
'   Appends one step outcome to the cleanup trace and accounts for its failure
'
' WHY THIS EXISTS
'   Teardown attempts every step even after one fails, so the outcome of a
'   shutdown is a sequence rather than a single verdict. Before this, a
'   suppressed cleanup failure left nothing behind at all and the operation still
'   reported success
'
' INPUTS
'   StepName
'     Cleanup boundary being recorded
'
'   Succeeded
'     True when the step completed
'
'   ErrorNumber
'     Number the step reported, or zero
'
'   ErrorDescription
'     Description the step reported
'
'   CountFailure
'     False to record the step in the trace without counting it as a failure
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Appends StepName=PASS or StepName=FAIL(number) to the trace, increments the
'   failure count unless the caller opted out, and keeps the first failure detail
'
' ERROR POLICY
'   Cannot raise. String building and assignment only
'
' DEPENDENCIES
'   mDP_LifecycleLastTrace
'   mDP_LifecycleLastCleanupDetail
'   mDP_LifecycleLastCleanupFailureCount
'
' NOTES
'   Only the first failure detail is kept. A later failure is visible in the
'   trace but does not overwrite the detail, so the earliest cause stays readable
'
'   CountFailure exists for steps that are recorded for completeness but are not
'   part of the critical set, so an optional step cannot make a clean teardown
'   look incomplete
'
' Author: Daniele Penza
' Updated: 2026-09-05
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME     As String = "M_DP_Runtime.M_Lifecycle_RecordCleanupStep"

    Dim StepText        As String           'Trace entry for this step

'-------------------------------------------------------------------------------
' BUILD THE TRACE ENTRY
'-------------------------------------------------------------------------------
    'Describe the step outcome, with the error number when there is one
        If Succeeded Then
            StepText = StepName & "=PASS"
        Else
            StepText = StepName & "=FAIL"
            If ErrorNumber <> 0 Then StepText = StepText & "(" & VBA.CStr(ErrorNumber) & ")"
        End If

'-------------------------------------------------------------------------------
' APPEND TO THE TRACE
'-------------------------------------------------------------------------------
    'Start the trace or append to it
        If VBA.LenB(mDP_LifecycleLastTrace) = 0 Then
            mDP_LifecycleLastTrace = StepText
        Else
            mDP_LifecycleLastTrace = mDP_LifecycleLastTrace & " > " & StepText
        End If

'-------------------------------------------------------------------------------
' ACCOUNT FOR A FAILURE
'-------------------------------------------------------------------------------
    'Count the failure unless the caller opted out, and keep the first detail
        If Not Succeeded Then
            If CountFailure Then
                mDP_LifecycleLastCleanupFailureCount = _
                    mDP_LifecycleLastCleanupFailureCount + 1
            End If
            If VBA.LenB(mDP_LifecycleLastCleanupDetail) = 0 Then
                mDP_LifecycleLastCleanupDetail = StepName
                If ErrorNumber <> 0 Then
                    mDP_LifecycleLastCleanupDetail = mDP_LifecycleLastCleanupDetail & _
                        " | Error=" & VBA.CStr(ErrorNumber)
                End If
                If VBA.LenB(ErrorDescription) > 0 Then
                    mDP_LifecycleLastCleanupDetail = mDP_LifecycleLastCleanupDetail & _
                        " | " & ErrorDescription
                End If
            End If
        End If

End Sub

Public Sub M_Lifecycle_Test_ArmFault(ByVal StepName As String, ByVal ErrorNumber As Long)

'
'-------------------------------------------------------------------------------
'                             ARM A LIFECYCLE FAULT
'-------------------------------------------------------------------------------
' PURPOSE
'   Arms a one-shot fault for one named transaction boundary
'
' WHY THIS EXISTS
'   The regression matrix has to fail startup and shutdown at every boundary,
'   and none of them can be made to fail by any ordinary input
'
' INPUTS
'   StepName
'     Boundary to fail, for example Cleanup.Timer or Start.AfterManager
'
'   ErrorNumber
'     Error number the boundary reports; zero disarms
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Assigns module-level state only
'
' ERROR POLICY
'   Cannot raise
'
' DEPENDENCIES
'   The mDP_Lifecycle* fields
'
' NOTES
'   Public only because the regression harness is a separate module. It takes an
'   argument, so it does not appear in the macro dialog, and #25 classifies it as
'   internal rather than supported API
'
' Author: Daniele Penza
' Updated: 2026-09-05
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' ARM
'-------------------------------------------------------------------------------
    'Arm the named step with the error number to raise there
        mDP_LifecycleFaultStep = VBA.Trim$(StepName)
        mDP_LifecycleFaultNumber = ErrorNumber

End Sub

Public Sub M_Lifecycle_Test_Reset(ByVal ResetState As Boolean)

'
'-------------------------------------------------------------------------------
'                          RESET LIFECYCLE TEST STATE
'-------------------------------------------------------------------------------
' PURPOSE
'   Disarms any armed fault and clears the observation fields
'
' WHY THIS EXISTS
'   A fault or an observation left behind would be read by the next suite as
'   though it belonged to that suite's own operation
'
' INPUTS
'   ResetState
'     False makes the call a no-op, so a suite can reset conditionally without
'     branching at the call site
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Assigns module-level state only
'
' ERROR POLICY
'   Cannot raise
'
' DEPENDENCIES
'   The mDP_Lifecycle* fields
'
' NOTES
'   Public only because the regression harness is a separate module. It takes an
'   argument, so it does not appear in the macro dialog, and #25 classifies it as
'   internal rather than supported API
'
' Author: Daniele Penza
' Updated: 2026-09-05
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' VALIDATE INPUTS
'-------------------------------------------------------------------------------
    'Do nothing unless the caller asks for a reset
        If Not ResetState Then Exit Sub

'-------------------------------------------------------------------------------
' RESET
'-------------------------------------------------------------------------------
    'Disarm any armed fault
        mDP_LifecycleFaultStep = VBA.vbNullString
        mDP_LifecycleFaultNumber = 0
    'Clear the observation of the last lifecycle call
        M_Lifecycle_ResetObservation

End Sub

Public Function M_Lifecycle_Test_LastTrace() As String

'
'-------------------------------------------------------------------------------
'                                READ LAST TRACE
'-------------------------------------------------------------------------------
' PURPOSE
'   Reports the step-by-step trace of the last operation
'
' WHY THIS EXISTS
'   Every cleanup step appends PASS or FAIL(number) here, so a shutdown that
'   failed halfway is readable as a sequence rather than a single verdict
'
' INPUTS
'   None
'
' RETURNS
'   The recorded value
'
' BEHAVIOR
'   Reads one observation field. Free of side effects
'
' ERROR POLICY
'   Cannot raise
'
' DEPENDENCIES
'   The mDP_Lifecycle* fields
'
' NOTES
'   Public only because the regression harness is a separate module. Functions do
'   not appear in the macro dialog, and #25 classifies this as internal rather
'   than supported API
'
' Author: Daniele Penza
' Updated: 2026-09-05
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' RETURN VALUE
'-------------------------------------------------------------------------------
    'Return the trace of the last lifecycle call
        M_Lifecycle_Test_LastTrace = mDP_LifecycleLastTrace

End Function

Public Function M_Lifecycle_Test_LastCleanupDetail() As String

'
'-------------------------------------------------------------------------------
'                           READ LAST CLEANUP DETAIL
'-------------------------------------------------------------------------------
' PURPOSE
'   Reports the first cleanup failure detail of the last operation
'
' WHY THIS EXISTS
'   The first failure is the actionable one. Later failures stay visible in the
'   trace without displacing it
'
' INPUTS
'   None
'
' RETURNS
'   The recorded value
'
' BEHAVIOR
'   Reads one observation field. Free of side effects
'
' ERROR POLICY
'   Cannot raise
'
' DEPENDENCIES
'   The mDP_Lifecycle* fields
'
' NOTES
'   Public only because the regression harness is a separate module. Functions do
'   not appear in the macro dialog, and #25 classifies this as internal rather
'   than supported API
'
' Author: Daniele Penza
' Updated: 2026-09-05
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' RETURN VALUE
'-------------------------------------------------------------------------------
    'Return the first cleanup failure detail of the last lifecycle call
        M_Lifecycle_Test_LastCleanupDetail = mDP_LifecycleLastCleanupDetail

End Function

Public Function M_Lifecycle_Test_LastCriticalClean() As Boolean

'
'-------------------------------------------------------------------------------
'                           READ LAST CRITICAL CLEAN
'-------------------------------------------------------------------------------
' PURPOSE
'   Reports whether every critical cleanup step succeeded
'
' WHY THIS EXISTS
'   This is the conjunction that authorises releasing the provider lease, so a
'   test has to be able to read it independently of the operation result
'
' INPUTS
'   None
'
' RETURNS
'   The recorded value
'
' BEHAVIOR
'   Reads one observation field. Free of side effects
'
' ERROR POLICY
'   Cannot raise
'
' DEPENDENCIES
'   The mDP_Lifecycle* fields
'
' NOTES
'   Public only because the regression harness is a separate module. Functions do
'   not appear in the macro dialog, and #25 classifies this as internal rather
'   than supported API
'
' Author: Daniele Penza
' Updated: 2026-09-05
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' RETURN VALUE
'-------------------------------------------------------------------------------
    'Return the critical-clean verdict of the last lifecycle call
        M_Lifecycle_Test_LastCriticalClean = mDP_LifecycleLastCriticalClean

End Function

Public Function M_Lifecycle_Test_LastLeaseReleased() As Boolean

'
'-------------------------------------------------------------------------------
'                           READ LAST LEASE RELEASED
'-------------------------------------------------------------------------------
' PURPOSE
'   Reports whether the provider lease was actually released
'
' WHY THIS EXISTS
'   Release is conditional on critical cleanliness. Attempting it and achieving
'   it are different facts and are reported separately
'
' INPUTS
'   None
'
' RETURNS
'   The recorded value
'
' BEHAVIOR
'   Reads one observation field. Free of side effects
'
' ERROR POLICY
'   Cannot raise
'
' DEPENDENCIES
'   The mDP_Lifecycle* fields
'
' NOTES
'   Public only because the regression harness is a separate module. Functions do
'   not appear in the macro dialog, and #25 classifies this as internal rather
'   than supported API
'
' Author: Daniele Penza
' Updated: 2026-09-05
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' RETURN VALUE
'-------------------------------------------------------------------------------
    'Return the lease-release verdict of the last lifecycle call
        M_Lifecycle_Test_LastLeaseReleased = mDP_LifecycleLastLeaseReleased

End Function

Public Function M_Lifecycle_Test_HasLocalOwnerToken() As Boolean

'
'-------------------------------------------------------------------------------
'                          READ HAS LOCAL OWNER TOKEN
'-------------------------------------------------------------------------------
' PURPOSE
'   Reports whether this project still holds its lease ownership token
'
' WHY THIS EXISTS
'   The #50 defect was discarding this token while the lease survived. A test
'   must be able to prove the token was retained when release failed
'
' INPUTS
'   None
'
' RETURNS
'   The recorded value
'
' BEHAVIOR
'   Reads the local token through M_Lease_LocalOwnerId. Free of side effects
'
' ERROR POLICY
'   Cannot raise
'
' DEPENDENCIES
'   M_Lease_LocalOwnerId
'
' NOTES
'   Public only because the regression harness is a separate module. Functions do
'   not appear in the macro dialog, and #25 classifies this as internal rather
'   than supported API
'
' Author: Daniele Penza
' Updated: 2026-12-04
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' RETURN VALUE
'-------------------------------------------------------------------------------
    'Report whether this project holds a lease token
        M_Lifecycle_Test_HasLocalOwnerToken = (VBA.LenB(M_Lease_LocalOwnerId()) > 0)

End Function

Public Function M_Lifecycle_Test_LastPrimaryNumber() As Long

'
'-------------------------------------------------------------------------------
'                           READ LAST PRIMARY NUMBER
'-------------------------------------------------------------------------------
' PURPOSE
'   Reports the error number that stopped the last operation
'
' WHY THIS EXISTS
'   Cleanup runs after the primary failure and can fail in its own right. The
'   primary cause is reported separately so cleanup cannot displace it
'
' INPUTS
'   None
'
' RETURNS
'   The recorded value
'
' BEHAVIOR
'   Reads one observation field. Free of side effects
'
' ERROR POLICY
'   Cannot raise
'
' DEPENDENCIES
'   The mDP_Lifecycle* fields
'
' NOTES
'   Public only because the regression harness is a separate module. Functions do
'   not appear in the macro dialog, and #25 classifies this as internal rather
'   than supported API
'
' Author: Daniele Penza
' Updated: 2026-09-05
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' RETURN VALUE
'-------------------------------------------------------------------------------
    'Return the primary failure number of the last lifecycle call
        M_Lifecycle_Test_LastPrimaryNumber = mDP_LifecycleLastPrimaryNumber

End Function

Public Function M_Lifecycle_Test_LastPrimaryStep() As String

'
'-------------------------------------------------------------------------------
'                            READ LAST PRIMARY STEP
'-------------------------------------------------------------------------------
' PURPOSE
'   Reports the transaction step that produced the primary failure
'
' WHY THIS EXISTS
'   Knowing a startup failed is not enough to prove rollback covered the right
'   steps; the boundary it failed at is what the matrix asserts against
'
' INPUTS
'   None
'
' RETURNS
'   The recorded value
'
' BEHAVIOR
'   Reads one observation field. Free of side effects
'
' ERROR POLICY
'   Cannot raise
'
' DEPENDENCIES
'   The mDP_Lifecycle* fields
'
' NOTES
'   Public only because the regression harness is a separate module. Functions do
'   not appear in the macro dialog, and #25 classifies this as internal rather
'   than supported API
'
' Author: Daniele Penza
' Updated: 2026-09-05
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' RETURN VALUE
'-------------------------------------------------------------------------------
    'Return the primary failure step of the last lifecycle call
        M_Lifecycle_Test_LastPrimaryStep = mDP_LifecycleLastPrimaryStep

End Function

Public Function M_Lifecycle_Test_LastPrimaryDescription() As String

'
'-------------------------------------------------------------------------------
'                         READ LAST PRIMARY DESCRIPTION
'-------------------------------------------------------------------------------
' PURPOSE
'   Reports the description of the primary failure
'
' WHY THIS EXISTS
'   Preserving the description across cleanup is the same contract #48 imposed
'   on the write-back handlers
'
' INPUTS
'   None
'
' RETURNS
'   The recorded value
'
' BEHAVIOR
'   Reads one observation field. Free of side effects
'
' ERROR POLICY
'   Cannot raise
'
' DEPENDENCIES
'   The mDP_Lifecycle* fields
'
' NOTES
'   Public only because the regression harness is a separate module. Functions do
'   not appear in the macro dialog, and #25 classifies this as internal rather
'   than supported API
'
' Author: Daniele Penza
' Updated: 2026-09-05
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' RETURN VALUE
'-------------------------------------------------------------------------------
    'Return the primary failure description of the last lifecycle call
        M_Lifecycle_Test_LastPrimaryDescription = mDP_LifecycleLastPrimaryDescription

End Function

Public Function M_Lifecycle_Test_LastOperation() As String

'
'-------------------------------------------------------------------------------
'                              READ LAST OPERATION
'-------------------------------------------------------------------------------
' PURPOSE
'   Reports the name of the last lifecycle operation attempted
'
' WHY THIS EXISTS
'   Start, stop and repair share the observation fields, so a test reading them
'   must be able to confirm which operation wrote them
'
' INPUTS
'   None
'
' RETURNS
'   The recorded value
'
' BEHAVIOR
'   Reads one observation field. Free of side effects
'
' ERROR POLICY
'   Cannot raise
'
' DEPENDENCIES
'   The mDP_Lifecycle* fields
'
' NOTES
'   Public only because the regression harness is a separate module. Functions do
'   not appear in the macro dialog, and #25 classifies this as internal rather
'   than supported API
'
' Author: Daniele Penza
' Updated: 2026-09-05
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' RETURN VALUE
'-------------------------------------------------------------------------------
    'Return the operation name of the last lifecycle call
        M_Lifecycle_Test_LastOperation = mDP_LifecycleLastOperation

End Function

Public Function M_Lifecycle_Test_LastSucceeded() As Boolean

'
'-------------------------------------------------------------------------------
'                              READ LAST SUCCEEDED
'-------------------------------------------------------------------------------
' PURPOSE
'   Reports whether the last lifecycle operation succeeded
'
' WHY THIS EXISTS
'   The operation result is deliberately distinct from critical cleanliness. A
'   refused call fails without any cleanup having been attempted at all
'
' INPUTS
'   None
'
' RETURNS
'   The recorded value
'
' BEHAVIOR
'   Reads one observation field. Free of side effects
'
' ERROR POLICY
'   Cannot raise
'
' DEPENDENCIES
'   The mDP_Lifecycle* fields
'
' NOTES
'   Public only because the regression harness is a separate module. Functions do
'   not appear in the macro dialog, and #25 classifies this as internal rather
'   than supported API
'
' Author: Daniele Penza
' Updated: 2026-09-05
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' RETURN VALUE
'-------------------------------------------------------------------------------
    'Return the operation outcome of the last lifecycle call
        M_Lifecycle_Test_LastSucceeded = mDP_LifecycleLastSucceeded

End Function

Public Function M_Lifecycle_Test_LastCleanupAttempted() As Boolean

'
'-------------------------------------------------------------------------------
'                          READ LAST CLEANUP ATTEMPTED
'-------------------------------------------------------------------------------
' PURPOSE
'   Reports whether a cleanup transaction ran at all
'
' WHY THIS EXISTS
'   A refused operation and a failed cleanup both report failure. Only this
'   distinguishes them, and they need different fixes
'
' INPUTS
'   None
'
' RETURNS
'   The recorded value
'
' BEHAVIOR
'   Reads one observation field. Free of side effects
'
' ERROR POLICY
'   Cannot raise
'
' DEPENDENCIES
'   The mDP_Lifecycle* fields
'
' NOTES
'   Public only because the regression harness is a separate module. Functions do
'   not appear in the macro dialog, and #25 classifies this as internal rather
'   than supported API
'
' Author: Daniele Penza
' Updated: 2026-09-05
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' RETURN VALUE
'-------------------------------------------------------------------------------
    'Return the cleanup-attempted flag of the last lifecycle call
        M_Lifecycle_Test_LastCleanupAttempted = mDP_LifecycleLastCleanupAttempted

End Function

Public Function M_Lifecycle_Test_LastCleanupFailureCount() As Long

'
'-------------------------------------------------------------------------------
'                        READ LAST CLEANUP FAILURE COUNT
'-------------------------------------------------------------------------------
' PURPOSE
'   Reports how many cleanup steps failed
'
' WHY THIS EXISTS
'   Teardown attempts every step, so the count is the difference between one
'   bad boundary and a comprehensively failed shutdown
'
' INPUTS
'   None
'
' RETURNS
'   The recorded value
'
' BEHAVIOR
'   Reads one observation field. Free of side effects
'
' ERROR POLICY
'   Cannot raise
'
' DEPENDENCIES
'   The mDP_Lifecycle* fields
'
' NOTES
'   Public only because the regression harness is a separate module. Functions do
'   not appear in the macro dialog, and #25 classifies this as internal rather
'   than supported API
'
' Author: Daniele Penza
' Updated: 2026-09-05
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' RETURN VALUE
'-------------------------------------------------------------------------------
    'Return the cleanup failure count of the last lifecycle call
        M_Lifecycle_Test_LastCleanupFailureCount = mDP_LifecycleLastCleanupFailureCount

End Function

Public Function M_Lifecycle_Test_LastLeaseWasAlreadyOwned() As Boolean

'
'-------------------------------------------------------------------------------
'                       READ LAST LEASE WAS ALREADY OWNED
'-------------------------------------------------------------------------------
' PURPOSE
'   Reports whether the lease pre-existed the last operation
'
' WHY THIS EXISTS
'   A repeated start must never release a lease it did not take. This is the
'   fact that distinguishes a fresh start from a repeat
'
' INPUTS
'   None
'
' RETURNS
'   The recorded value
'
' BEHAVIOR
'   Reads one observation field. Free of side effects
'
' ERROR POLICY
'   Cannot raise
'
' DEPENDENCIES
'   The mDP_Lifecycle* fields
'
' NOTES
'   Public only because the regression harness is a separate module. Functions do
'   not appear in the macro dialog, and #25 classifies this as internal rather
'   than supported API
'
' Author: Daniele Penza
' Updated: 2026-09-05
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' RETURN VALUE
'-------------------------------------------------------------------------------
    'Return the pre-owned lease flag of the last lifecycle call
        M_Lifecycle_Test_LastLeaseWasAlreadyOwned = mDP_LifecycleLastLeaseWasAlreadyOwned

End Function

Public Function M_Lifecycle_Test_LastLeaseAcquiredThisCall() As Boolean

'
'-------------------------------------------------------------------------------
'                      READ LAST LEASE ACQUIRED THIS CALL
'-------------------------------------------------------------------------------
' PURPOSE
'   Reports whether the last operation acquired the lease itself
'
' WHY THIS EXISTS
'   Rollback releases only a lease this call acquired. Asserting that requires
'   reading the classification the operation made, not inferring it
'
' INPUTS
'   None
'
' RETURNS
'   The recorded value
'
' BEHAVIOR
'   Reads one observation field. Free of side effects
'
' ERROR POLICY
'   Cannot raise
'
' DEPENDENCIES
'   The mDP_Lifecycle* fields
'
' NOTES
'   Public only because the regression harness is a separate module. Functions do
'   not appear in the macro dialog, and #25 classifies this as internal rather
'   than supported API
'
' Author: Daniele Penza
' Updated: 2026-09-05
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' RETURN VALUE
'-------------------------------------------------------------------------------
    'Return the acquired-this-call flag of the last lifecycle call
        M_Lifecycle_Test_LastLeaseAcquiredThisCall = mDP_LifecycleLastLeaseAcquiredThisCall

End Function

Private Function M_Lifecycle_TryReleaseManager( _
    ByRef ErrorNumber As Long, _
    ByRef ErrorDescription As String) As Boolean
'
'-------------------------------------------------------------------------------
'                         RELEASE THE MANAGER, VERIFIED
'-------------------------------------------------------------------------------
' PURPOSE
'   Releases the global manager reference and proves it is gone
'
' WHY THIS EXISTS
'   Setting a reference to Nothing is not evidence that it is Nothing. Every step
'   in this transaction verifies its own outcome rather than assuming the
'   assignment took, because the lease is released only once the critical steps
'   are proven clean
'
' INPUTS
'   ErrorNumber, ErrorDescription
'     Receive the failure when the reference survives or the release raises
'
' RETURNS
'   True when the manager reference is Nothing afterwards
'
' BEHAVIOR
'   Clears gDP_Manager and re-tests it
'
' ERROR POLICY
'   Never raises outward
'
' DEPENDENCIES
'   gDP_Manager
'
' NOTES
'   None
'
' Author: Daniele Penza
' Updated: 2026-09-05
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME As String = "M_DP_Runtime.M_Lifecycle_TryReleaseManager"

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
    'Route failures to the Failed handler
        On Error GoTo Failed
    'Set safe default outputs
        ErrorNumber = 0
        ErrorDescription = VBA.vbNullString

'-------------------------------------------------------------------------------
' RELEASE THE MANAGER
'-------------------------------------------------------------------------------
    'Clear the manager reference
        Set gDP_Manager = Nothing
    'Prove the reference is gone
        M_Lifecycle_TryReleaseManager = (gDP_Manager Is Nothing)
        If Not M_Lifecycle_TryReleaseManager Then
            ErrorNumber = vbObjectError + 2710
            ErrorDescription = "DatePicker manager reference remained live after release"
        End If

'-------------------------------------------------------------------------------
' EXIT PROCEDURE
'-------------------------------------------------------------------------------
    'Leave before the error handler
        Exit Function

'-------------------------------------------------------------------------------
' ERROR HANDLER
'-------------------------------------------------------------------------------
Failed:
    'Capture the error number
        ErrorNumber = Err.Number
    'Capture the error description
        ErrorDescription = Err.Description
    'Report the failure without raising
        Err.Clear
        M_Lifecycle_TryReleaseManager = False

End Function

Private Function M_Lifecycle_TryClosePickerForm( _
    ByRef ErrorNumber As Long, _
    ByRef ErrorDescription As String) As Boolean
'
'-------------------------------------------------------------------------------
'                        CLOSE THE PICKER FORM, VERIFIED
'-------------------------------------------------------------------------------
' PURPOSE
'   Unloads the picker form, clears the initial-date bridge, and proves no form
'   remains loaded
'
' WHY THIS EXISTS
'   Unload can leave an instance behind when initialization raised, and that
'   orphan is unreachable by name. Re-resolving after the unload is the only way
'   to tell an unload that worked from one that only appeared to
'
' INPUTS
'   ErrorNumber, ErrorDescription
'     Receive the failure when a form is still loaded afterwards
'
' RETURNS
'   True when no form resolves after the unload
'
' BEHAVIOR
'   Hides and unloads any loaded form, clears the initial-date bridge state, then
'   re-resolves to confirm
'
' ERROR POLICY
'   Never raises outward
'
' DEPENDENCIES
'   M_FormBridge_GetLoadedForm
'   DP_FORM_NAME
'   M_FormBridge_SetInitialDate
'
' NOTES
'   The bridge state is cleared between the unload and the verification, so a
'   stale initial date cannot survive into the next runtime
'
' Author: Daniele Penza
' Updated: 2026-12-04
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME     As String = "M_DP_Runtime.M_Lifecycle_TryClosePickerForm"

    Dim LoadedForm      As Object           'Loaded DatePicker form, if any

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
    'Route failures to the Failed handler
        On Error GoTo Failed
    'Set safe default outputs
        ErrorNumber = 0
        ErrorDescription = VBA.vbNullString

'-------------------------------------------------------------------------------
' UNLOAD THE FORM
'-------------------------------------------------------------------------------
    'Hide and unload the loaded form, if any
        Set LoadedForm = M_FormBridge_GetLoadedForm(DP_FORM_NAME)
        If Not LoadedForm Is Nothing Then
            LoadedForm.Visible = False
            Unload LoadedForm
        End If
        Set LoadedForm = Nothing

'-------------------------------------------------------------------------------
' CLEAR THE INITIAL DATE
'-------------------------------------------------------------------------------
    'Drop the initial date staged for the next form instance
        M_FormBridge_SetInitialDate 0, False

'-------------------------------------------------------------------------------
' VERIFY
'-------------------------------------------------------------------------------
    'Prove no DatePicker form is still loaded
        Set LoadedForm = M_FormBridge_GetLoadedForm(DP_FORM_NAME)
        M_Lifecycle_TryClosePickerForm = (LoadedForm Is Nothing)
        If Not M_Lifecycle_TryClosePickerForm Then
            ErrorNumber = vbObjectError + 2713
            ErrorDescription = "A DatePicker form remained loaded after unload"
        End If
    'Release the form reference
        Set LoadedForm = Nothing

'-------------------------------------------------------------------------------
' EXIT PROCEDURE
'-------------------------------------------------------------------------------
    'Leave before the error handler
        Exit Function

'-------------------------------------------------------------------------------
' ERROR HANDLER
'-------------------------------------------------------------------------------
Failed:
    'Capture the error number
        ErrorNumber = Err.Number
    'Capture the error description
        ErrorDescription = Err.Description
    'Release the form reference and report the failure without raising
        Set LoadedForm = Nothing
        Err.Clear
        M_Lifecycle_TryClosePickerForm = False

End Function

Private Function M_Lifecycle_TryRestoreEnableEvents( _
    ByVal DesiredValue As Boolean, _
    ByRef ErrorNumber As Long, _
    ByRef ErrorDescription As String) As Boolean
'
'-------------------------------------------------------------------------------
'                     RESTORE APPLICATION EVENTS, VERIFIED
'-------------------------------------------------------------------------------
' PURPOSE
'   Restores Application.EnableEvents to a caller-chosen value and proves it took
'
' WHY THIS EXISTS
'   The component must leave the caller's event state as it found it. A business
'   macro that deliberately suppressed events has to still have them suppressed
'   when the DatePicker is done
'
' INPUTS
'   DesiredValue
'     State to restore, captured by the caller before the operation began
'
'   ErrorNumber, ErrorDescription
'     Receive the failure when the value does not read back
'
' RETURNS
'   True when Application.EnableEvents reads back as DesiredValue
'
' BEHAVIOR
'   Assigns the value and re-reads it
'
' ERROR POLICY
'   Never raises outward
'
' DEPENDENCIES
'   Excel.Application.EnableEvents
'
' NOTES
'   DP_RepairRuntime is the documented exception to caller preservation: it
'   forces events on deliberately, because a caller that left them off is the
'   condition repair exists to fix. That decision belongs to the caller, which is
'   why the desired value is a parameter here rather than a policy
'
' Author: Daniele Penza
' Updated: 2026-09-05
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME As String = "M_DP_Runtime.M_Lifecycle_TryRestoreEnableEvents"

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
    'Route failures to the Failed handler
        On Error GoTo Failed
    'Set safe default outputs
        ErrorNumber = 0
        ErrorDescription = VBA.vbNullString

'-------------------------------------------------------------------------------
' RESTORE EVENTS
'-------------------------------------------------------------------------------
    'Assign the requested state and prove it reads back
        Excel.Application.EnableEvents = DesiredValue
        If Excel.Application.EnableEvents <> DesiredValue Then
            ErrorNumber = vbObjectError + 2722
            ErrorDescription = "Application.EnableEvents did not restore to the caller state"
            Exit Function
        End If

'-------------------------------------------------------------------------------
' RETURN VALUE
'-------------------------------------------------------------------------------
    'Report the verified restore
        M_Lifecycle_TryRestoreEnableEvents = True

'-------------------------------------------------------------------------------
' EXIT PROCEDURE
'-------------------------------------------------------------------------------
    'Leave before the error handler
        Exit Function

'-------------------------------------------------------------------------------
' ERROR HANDLER
'-------------------------------------------------------------------------------
Failed:
    'Capture the error number
        ErrorNumber = Err.Number
    'Capture the error description
        ErrorDescription = Err.Description
    'Report the failure without raising
        Err.Clear
        M_Lifecycle_TryRestoreEnableEvents = False

End Function

Private Function M_Lifecycle_TryReleaseLease( _
    ByRef ErrorNumber As Long, _
    ByRef ErrorDescription As String) As Boolean
'
'-------------------------------------------------------------------------------
'                     RELEASE THE PROVIDER LEASE, VERIFIED
'-------------------------------------------------------------------------------
' PURPOSE
'   Releases the provider lease through the verified release, after the
'   Lease.Delete fault seam
'
' WHY THIS EXISTS
'   The shutdown transaction needs a deterministic way to fail the lease
'   deletion in a test, and the lease module must stay the only writer of the
'   owner token (#59)
'
' INPUTS
'   ErrorNumber, ErrorDescription
'     Receive the failure when release cannot be verified
'
' RETURNS
'   True only when the lease is verified free, was already free, or this
'   project never held it
'
' BEHAVIOR
'   When this project owns the lease and a test armed the Lease.Delete step,
'   reports the injected fault and deletes nothing. Otherwise delegates to
'   M_Lease_TryRelease
'
' ERROR POLICY
'   Never raises outward
'
' DEPENDENCIES
'   M_Lease_IsOwner
'   M_Lease_TryRelease
'   M_Lifecycle_TryConsumeFault
'
' NOTES
'   The fault applies only where the old in-line release reached it: a held
'   lease whose marker still carries this project's token. Every other case is
'   classified by M_Lease_TryRelease exactly as before
'
' Author: Daniele Penza
' Updated: 2026-12-04
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME             As String = "M_DP_Runtime.M_Lifecycle_TryReleaseLease"

    Dim FaultErrNumber          As Long             'Injected fault number
    Dim FaultErrDescription     As String           'Injected fault description

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
    'Set safe default outputs
        ErrorNumber = 0
        ErrorDescription = VBA.vbNullString

'-------------------------------------------------------------------------------
' APPLY AN INJECTED FAULT
'-------------------------------------------------------------------------------
    'Fail here when this project owns the lease and a test armed Lease.Delete
        If M_Lease_IsOwner() Then
            If M_Lifecycle_TryConsumeFault("Lease.Delete", FaultErrNumber, FaultErrDescription) Then
                ErrorNumber = FaultErrNumber
                ErrorDescription = FaultErrDescription
                Exit Function
            End If
        End If

'-------------------------------------------------------------------------------
' RELEASE
'-------------------------------------------------------------------------------
    'Delegate the verified release to the lease module
        M_Lifecycle_TryReleaseLease = M_Lease_TryRelease(ErrorNumber, ErrorDescription)

End Function

Private Function M_Lifecycle_Cleanup( _
    ByVal ReleaseLease As Boolean, _
    ByVal EntryPoint As String, _
    Optional ByVal RestoreApplicationEvents As Boolean = False, _
    Optional ByVal DesiredEnableEvents As Boolean = True) As Boolean
'
'-------------------------------------------------------------------------------
'                       THE SHUTDOWN CLEANUP TRANSACTION
'-------------------------------------------------------------------------------
' PURPOSE
'   Runs every teardown boundary, records each outcome, and releases the provider
'   lease only when the critical steps are proven clean
'
' WHY THIS EXISTS
'   Teardown used to suppress its own errors and release the lease regardless, so
'   a shutdown that failed halfway reported success and freed ownership while
'   application-wide state survived. A new provider could then start on top of it
'
' INPUTS
'   ReleaseLease
'     True to attempt lease release once the critical steps are evaluated
'
'   EntryPoint
'     Operation this cleanup belongs to, for diagnostics
'
'   RestoreApplicationEvents
'     True to restore Application.EnableEvents as part of the transaction
'
'   DesiredEnableEvents
'     Value to restore when RestoreApplicationEvents is True
'
' RETURNS
'   True when every critical step succeeded and, where requested, the lease was
'   verifiably released
'
' BEHAVIOR
'   Resets the observation fields, then attempts manager, timer, form, grid,
'   context-menu and keyboard cleanup in that order. Every step is attempted
'   regardless of earlier failures and each outcome is appended to the trace.
'   Critical cleanliness is the conjunction of the critical step results, and the
'   lease is released only after that is known
'
' ERROR POLICY
'   Never raises outward. Each step reports through its own return value, and the
'   per-step fault seam is consulted before each one
'
' DEPENDENCIES
'   M_Lifecycle_ResetObservation
'   M_Lifecycle_TryConsumeFault
'   M_Lifecycle_RecordCleanupStep
'   the M_Lifecycle_Try* cleanup helpers
'
' NOTES
'   Attempting every step even after one fails is the point. Stopping at the
'   first failure would leave the remaining application-wide state registered
'   with no owner able to remove it
'
'   Order matters. The timer is stopped before the form is unloaded so a pending
'   tick cannot fire against a form that is going away, and the lease is last
'   because it is the ownership that authorises all of it
'
'   The keyboard step contributes to critical cleanliness but cannot verify its
'   own outcome; see M_KeyboardShortcut_TryRemove
'
' Author: Daniele Penza
' Updated: 2026-09-05
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME         As String = "M_DP_Runtime.M_Lifecycle_Cleanup"

    Dim StepSucceeded       As Boolean  'Outcome of the current step
    Dim StepErrNumber       As Long     'Error number of the current step
    Dim StepErrDescription  As String   'Error description of the current step
    Dim CriticalClean       As Boolean  'True while every critical step succeeded

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
    'Reset the observation fields for this transaction
        mDP_LifecycleLastTrace = VBA.vbNullString
        mDP_LifecycleLastCleanupDetail = VBA.vbNullString
        mDP_LifecycleLastCriticalClean = False
        mDP_LifecycleLastLeaseReleased = False
        mDP_LifecycleLastCleanupAttempted = True
        mDP_LifecycleLastCleanupFailureCount = 0
    'Assume clean until a critical step fails
        CriticalClean = True

'-------------------------------------------------------------------------------
' RELEASE THE MANAGER
'-------------------------------------------------------------------------------
    'Attempt the step unless a test armed a fault for it
        StepErrNumber = 0
        StepErrDescription = VBA.vbNullString
        If M_Lifecycle_TryConsumeFault("Cleanup.Manager", StepErrNumber, StepErrDescription) Then
            StepSucceeded = False
        Else
            StepSucceeded = M_Lifecycle_TryReleaseManager(StepErrNumber, StepErrDescription)
        End If
    'Trace the outcome and fold it into critical cleanliness
        M_Lifecycle_RecordCleanupStep "Manager", StepSucceeded, StepErrNumber, StepErrDescription
        CriticalClean = CriticalClean And StepSucceeded

'-------------------------------------------------------------------------------
' STOP THE TIMER
'-------------------------------------------------------------------------------
    'Attempt the step unless a test armed a fault for it
        StepErrNumber = 0
        StepErrDescription = VBA.vbNullString
        If M_Lifecycle_TryConsumeFault("Cleanup.Timer", StepErrNumber, StepErrDescription) Then
            StepSucceeded = False
        Else
            StepSucceeded = M_Timer_TryStop(StepErrNumber, StepErrDescription)
        End If
    'Trace the outcome and fold it into critical cleanliness
        M_Lifecycle_RecordCleanupStep "Timer", StepSucceeded, StepErrNumber, StepErrDescription
        CriticalClean = CriticalClean And StepSucceeded

'-------------------------------------------------------------------------------
' UNLOAD THE FORM
'-------------------------------------------------------------------------------
    'Attempt the step unless a test armed a fault for it
        StepErrNumber = 0
        StepErrDescription = VBA.vbNullString
        If M_Lifecycle_TryConsumeFault("Cleanup.Form", StepErrNumber, StepErrDescription) Then
            StepSucceeded = False
        Else
            StepSucceeded = M_Lifecycle_TryClosePickerForm(StepErrNumber, StepErrDescription)
        End If
    'Trace the outcome and fold it into critical cleanliness
        M_Lifecycle_RecordCleanupStep "Form", StepSucceeded, StepErrNumber, StepErrDescription
        CriticalClean = CriticalClean And StepSucceeded

'-------------------------------------------------------------------------------
' PURGE THE GRID ICONS
'-------------------------------------------------------------------------------
    'Attempt the step unless a test armed a fault for it
        StepErrNumber = 0
        StepErrDescription = VBA.vbNullString
        If M_Lifecycle_TryConsumeFault("Cleanup.Grid", StepErrNumber, StepErrDescription) Then
            StepSucceeded = False
        Else
            StepSucceeded = M_GridIcon_TryPurgeAll(StepErrNumber, StepErrDescription)
        End If
    'Trace the outcome and fold it into critical cleanliness
        M_Lifecycle_RecordCleanupStep "Grid", StepSucceeded, StepErrNumber, StepErrDescription
        CriticalClean = CriticalClean And StepSucceeded

'-------------------------------------------------------------------------------
' REMOVE THE CONTEXT MENU
'-------------------------------------------------------------------------------
    'Attempt the step unless a test armed a fault for it
        StepErrNumber = 0
        StepErrDescription = VBA.vbNullString
        If M_Lifecycle_TryConsumeFault("Cleanup.ContextMenu", StepErrNumber, StepErrDescription) Then
            StepSucceeded = False
        Else
            StepSucceeded = M_ContextMenu_TryRemove(StepErrNumber, StepErrDescription)
        End If
    'Trace the outcome and fold it into critical cleanliness
        M_Lifecycle_RecordCleanupStep "ContextMenu", StepSucceeded, StepErrNumber, StepErrDescription
        CriticalClean = CriticalClean And StepSucceeded

'-------------------------------------------------------------------------------
' REMOVE THE KEYBOARD SHORTCUT
'-------------------------------------------------------------------------------
    'Attempt the step unless a test armed a fault for it
        StepErrNumber = 0
        StepErrDescription = VBA.vbNullString
        If M_Lifecycle_TryConsumeFault("Cleanup.Keyboard", StepErrNumber, StepErrDescription) Then
            StepSucceeded = False
        Else
            StepSucceeded = M_KeyboardShortcut_TryRemove(StepErrNumber, StepErrDescription)
        End If
    'Trace the outcome and fold it into critical cleanliness
        M_Lifecycle_RecordCleanupStep "Keyboard", StepSucceeded, StepErrNumber, StepErrDescription
        CriticalClean = CriticalClean And StepSucceeded

'-------------------------------------------------------------------------------
' CLEAR THE CALLBACK CACHE
'-------------------------------------------------------------------------------
    'Clear the cache and capture any error without raising
        On Error Resume Next
        Err.Clear
        M_GetQualifiedMacroName_ClearCache
        StepErrNumber = Err.Number
        StepErrDescription = Err.Description
        Err.Clear
        On Error GoTo 0
    'Trace the outcome; the cache is not a critical step
        StepSucceeded = (StepErrNumber = 0)
        M_Lifecycle_RecordCleanupStep "CallbackCache", StepSucceeded, StepErrNumber, StepErrDescription

'-------------------------------------------------------------------------------
' RESTORE EVENTS
'-------------------------------------------------------------------------------
    'Restore Application.EnableEvents only when the caller asked for it
        If RestoreApplicationEvents Then
            StepErrNumber = 0
            StepErrDescription = VBA.vbNullString
            If M_Lifecycle_TryConsumeFault("Cleanup.EnableEvents", StepErrNumber, StepErrDescription) Then
                StepSucceeded = False
            Else
                StepSucceeded = M_Lifecycle_TryRestoreEnableEvents( _
                    DesiredEnableEvents, StepErrNumber, StepErrDescription)
            End If
            M_Lifecycle_RecordCleanupStep "EnableEvents", StepSucceeded, StepErrNumber, StepErrDescription
            CriticalClean = CriticalClean And StepSucceeded
        End If

'-------------------------------------------------------------------------------
' RELEASE THE LEASE
'-------------------------------------------------------------------------------
    'Publish critical cleanliness before deciding on the lease
        mDP_LifecycleLastCriticalClean = CriticalClean
    'Release the lease only over a clean runtime; otherwise record why it stays
        If ReleaseLease Then
            If CriticalClean Then
                StepErrNumber = 0
                StepErrDescription = VBA.vbNullString
                If M_Lifecycle_TryConsumeFault("Cleanup.Lease", StepErrNumber, StepErrDescription) Then
                    StepSucceeded = False
                Else
                    StepSucceeded = M_Lifecycle_TryReleaseLease(StepErrNumber, StepErrDescription)
                End If
                M_Lifecycle_RecordCleanupStep "Lease", StepSucceeded, StepErrNumber, StepErrDescription
                mDP_LifecycleLastLeaseReleased = StepSucceeded
            Else
                M_Lifecycle_RecordCleanupStep "Lease", False, _
                    vbObjectError + 2720, "Lease retained because critical cleanup is incomplete", _
                    CountFailure:=False
                mDP_LifecycleLastLeaseReleased = False
            End If
        Else
            If VBA.LenB(mDP_LifecycleLastTrace) > 0 Then
                mDP_LifecycleLastTrace = mDP_LifecycleLastTrace & " > Lease=RETAINED"
            Else
                mDP_LifecycleLastTrace = "Lease=RETAINED"
            End If
        End If

'-------------------------------------------------------------------------------
' RETURN VALUE
'-------------------------------------------------------------------------------
    'Report success only when the critical steps and any requested release succeeded
        M_Lifecycle_Cleanup = CriticalClean
        If ReleaseLease Then M_Lifecycle_Cleanup = (CriticalClean And mDP_LifecycleLastLeaseReleased)

'-------------------------------------------------------------------------------
' REPORT AN INCOMPLETE CLEANUP
'-------------------------------------------------------------------------------
    'Leave a diagnostic line when the transaction did not complete
        If Not M_Lifecycle_Cleanup Then
            Debug.Print EntryPoint & " | Incomplete cleanup | " & _
                mDP_LifecycleLastTrace & " | " & mDP_LifecycleLastCleanupDetail
        End If

End Function

Public Sub M_Lifecycle_GetLastOutcome( _
    ByRef Operation As String, _
    ByRef Succeeded As Boolean)
'
'-------------------------------------------------------------------------------
'                        READ THE LAST LIFECYCLE OUTCOME
'-------------------------------------------------------------------------------
' PURPOSE
'   Reports which lifecycle entry point ran last and whether it succeeded
'
' WHY THIS EXISTS
'   The Ribbon reset callback must tell a refusal from a success after it ran
'   start or repair, without reading the lifecycle state directly (#59)
'
' INPUTS
'   Operation
'     Receives the name of the last lifecycle entry point
'
'   Succeeded
'     Receives True only when that entry point completed its contract
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Copies the two observation fields to the outputs. Free of side effects
'
' ERROR POLICY
'   Cannot raise
'
' DEPENDENCIES
'   mDP_LifecycleLastOperation
'   mDP_LifecycleLastSucceeded
'
' NOTES
'   Production counterpart of M_Lifecycle_Test_LastOperation and _LastSucceeded
'
' Author: Daniele Penza
' Updated: 2026-12-04
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' RETURN VALUE
'-------------------------------------------------------------------------------
    'Report the last lifecycle operation and its outcome
        Operation = mDP_LifecycleLastOperation
        Succeeded = mDP_LifecycleLastSucceeded

End Sub

Public Sub DP_Start_Impl()

'
'-------------------------------------------------------------------------------
'                               START DATEPICKER
'-------------------------------------------------------------------------------
' PURPOSE
'   Implements the supported entry point M_DatePicker.DP_Start
'
' WHY THIS EXISTS
'   The facade keeps the supported name and signature; the implementation
'   lives in this private module so internal code never calls the facade
'
' INPUTS
'   As documented on M_DatePicker.DP_Start
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   As documented on M_DatePicker.DP_Start
'
' ERROR POLICY
'   As documented on M_DatePicker.DP_Start. PROC_NAME keeps the supported name, so the
'   error source a caller sees is unchanged
'
' DEPENDENCIES
'   M_Lease_EnsureAdmitted
'   M_Picker_EnsureManager
'   M_ContextMenu_Update
'   M_KeyboardShortcut_Update
'   M_GridIcon_PreCreateHidden
'   M_Lifecycle_Cleanup
'   M_Lifecycle_RaiseIfFault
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
    Const PROC_NAME             As String = "DP_Start"

    Dim HandlerStep             As String   'Step reported when a failure occurs
    Dim ErrorNumber             As Long     'Captured error number
    Dim ErrorDescription        As String   'Captured error description
    Dim ErrorSource             As String   'Captured error source
    Dim CallerEnableEvents      As Boolean  'Caller Application.EnableEvents state
    Dim HasCallerEnableEvents   As Boolean  'True once the caller state was captured
    Dim PreOwned                As Boolean  'True when this project held the lease on entry
    Dim AcquiredThisCall        As Boolean  'True when this call acquired the lease

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
    'Route failures to the error handler
        On Error GoTo ErrorHandler
    'Start a fresh lifecycle observation for this operation
        M_Lifecycle_ResetObservation
        mDP_LifecycleLastOperation = PROC_NAME

'-------------------------------------------------------------------------------
' CAPTURE CALLER STATE
'-------------------------------------------------------------------------------
    'Remember the caller event state so it can be restored
        HandlerStep = "Capture caller event state"
        CallerEnableEvents = Excel.Application.EnableEvents
        HasCallerEnableEvents = True

'-------------------------------------------------------------------------------
' ACQUIRE THE PROVIDER LEASE
'-------------------------------------------------------------------------------
    'Classify the lease before admission
        HandlerStep = "Classify existing provider lease"
        PreOwned = M_Lease_IsOwner()
        mDP_LifecycleLastLeaseWasAlreadyOwned = PreOwned
    'Stop quietly when admission is refused
        HandlerStep = "Acquire provider lease"
        If Not M_Lease_EnsureAdmitted(PROC_NAME) Then GoTo CleanExit
    'Record whether this call is the one that acquired the lease
        AcquiredThisCall = (Not PreOwned And M_Lease_IsOwner())
        mDP_LifecycleLastLeaseAcquiredThisCall = AcquiredThisCall
        HandlerStep = "After provider admission"
        M_Lifecycle_RaiseIfFault "Start.AfterAdmission"

'-------------------------------------------------------------------------------
' BUILD THE RUNTIME
'-------------------------------------------------------------------------------
    'Create the manager
        HandlerStep = "Ensure manager"
        M_Picker_EnsureManager
        M_Lifecycle_RaiseIfFault "Start.AfterManager"
    'Synchronize the right-click menu
        HandlerStep = "Synchronize right-click menu"
        M_ContextMenu_Update
        M_Lifecycle_RaiseIfFault "Start.AfterContextMenu"
    'Synchronize the keyboard shortcut
        HandlerStep = "Synchronize keyboard shortcut"
        M_KeyboardShortcut_Update
        M_Lifecycle_RaiseIfFault "Start.AfterKeyboard"
    'Pre-create the hidden grid icon
        HandlerStep = "Pre-create hidden grid icon"
        M_GridIcon_PreCreateHidden
        M_Lifecycle_RaiseIfFault "Start.AfterGrid"
    'Refresh the context for the current selection
        HandlerStep = "Refresh current selection context"
        gDP_Manager.Handle_SelectionChange
        M_Lifecycle_RaiseIfFault "Start.AfterRefresh"

'-------------------------------------------------------------------------------
' EXIT PROCEDURE
'-------------------------------------------------------------------------------
CleanExit:
    'Restore the caller event state
        HandlerStep = "Restore caller event state"
        If HasCallerEnableEvents Then Excel.Application.EnableEvents = CallerEnableEvents
    'Report success only while this project owns the runtime
        mDP_LifecycleLastSucceeded = M_Lease_IsOwner()
        Exit Sub

'-------------------------------------------------------------------------------
' ERROR HANDLER
'-------------------------------------------------------------------------------
ErrorHandler:
    'Capture the error number
        ErrorNumber = Err.Number
    'Capture the error description
        ErrorDescription = Err.Description
    'Capture the error source
        ErrorSource = Err.Source
    'Record the primary failure and the failed outcome
        M_Lifecycle_SetPrimaryFailure ErrorNumber, HandlerStep, ErrorDescription
        mDP_LifecycleLastSucceeded = False
    'Suppress rollback errors
        On Error Resume Next
    'Roll back a runtime this call acquired; preserve one it found already owned
        If AcquiredThisCall Then
            M_Lifecycle_Cleanup True, PROC_NAME & ".Rollback", _
                HasCallerEnableEvents, CallerEnableEvents
        ElseIf PreOwned Then
            mDP_LifecycleLastTrace = "PreOwnedRuntime=PRESERVED"
            mDP_LifecycleLastCriticalClean = True
            mDP_LifecycleLastLeaseReleased = False
        End If
    'Restore the caller event state when the rollback did not
        If Not AcquiredThisCall Then
            If HasCallerEnableEvents Then Excel.Application.EnableEvents = CallerEnableEvents
        End If
    'Restore normal error handling
        Err.Clear
        On Error GoTo 0
    'Raise a descriptive error
        Err.Raise ErrorNumber, _
            PROC_NAME & " | Step=" & HandlerStep & " | Source=" & ErrorSource, _
            "DatePicker startup failed: " & ErrorDescription

End Sub

Public Sub DP_RepairRuntime_Impl()

'
'-------------------------------------------------------------------------------
'                           REPAIR DATEPICKER RUNTIME
'-------------------------------------------------------------------------------
' PURPOSE
'   Implements the supported entry point M_DatePicker.DP_RepairRuntime
'
' WHY THIS EXISTS
'   The facade keeps the supported name and signature; the implementation
'   lives in this private module so internal code never calls the facade
'
' INPUTS
'   As documented on M_DatePicker.DP_RepairRuntime
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   As documented on M_DatePicker.DP_RepairRuntime
'
' ERROR POLICY
'   As documented on M_DatePicker.DP_RepairRuntime. PROC_NAME keeps the supported name, so the
'   error source a caller sees is unchanged
'
' DEPENDENCIES
'   M_Lease_RemoveDeadEntries
'   M_Lifecycle_Cleanup
'   M_Picker_EnsureManager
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
    Const PROC_NAME         As String = "DP_RepairRuntime"

    Dim HandlerStep         As String   'Step reported when a failure occurs
    Dim ErrorNumber         As Long     'Captured error number
    Dim ErrorDescription    As String   'Captured error description
    Dim ErrorSource         As String   'Captured error source

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
    'Route failures to the error handler
        On Error GoTo ErrorHandler
    'Start a fresh lifecycle observation for this operation
        M_Lifecycle_ResetObservation
        mDP_LifecycleLastOperation = PROC_NAME
        mDP_LifecycleLastLeaseWasAlreadyOwned = M_Lease_IsOwner()
        mDP_LifecycleLastLeaseAcquiredThisCall = False

'-------------------------------------------------------------------------------
' VERIFY OWNERSHIP
'-------------------------------------------------------------------------------
    'Refuse to repair a runtime this project does not own
        HandlerStep = "Verify provider ownership"
        If Not M_Lease_IsOwner() Then
            M_Lease_ReportRefusal PROC_NAME
            Exit Sub
        End If

'-------------------------------------------------------------------------------
' CLEAN THE EXISTING RUNTIME
'-------------------------------------------------------------------------------
    'Re-enable Excel events
        HandlerStep = "Re-enable Excel events"
        Excel.Application.EnableEvents = True
    'Drop the copies whose workbook closed, so that the cleanup can take what
    'they left. Other running copies stay as they are
        HandlerStep = "Remove closed copies"
        M_Lease_RemoveDeadEntries
    'Refuse to rebuild over an incomplete cleanup
        HandlerStep = "Clean existing runtime"
        If Not M_Lifecycle_Cleanup(False, PROC_NAME & ".Prepare") Then
            Err.Raise vbObjectError + 2721, PROC_NAME, _
                "DatePicker runtime repair refused to rebuild over incomplete cleanup: " & _
                mDP_LifecycleLastCleanupDetail
        End If

'-------------------------------------------------------------------------------
' REBUILD THE RUNTIME
'-------------------------------------------------------------------------------
    'Recreate the manager
        HandlerStep = "Recreate manager"
        M_Picker_EnsureManager
        M_Lifecycle_RaiseIfFault "Repair.AfterManager"
    'Synchronize the right-click menu
        HandlerStep = "Synchronize right-click menu"
        M_ContextMenu_Update
        M_Lifecycle_RaiseIfFault "Repair.AfterContextMenu"
    'Synchronize the keyboard shortcut
        HandlerStep = "Synchronize keyboard shortcut"
        M_KeyboardShortcut_Update
        M_Lifecycle_RaiseIfFault "Repair.AfterKeyboard"
    'Refresh the context for the current selection
        HandlerStep = "Refresh current selection context"
        If Not gDP_Manager Is Nothing Then gDP_Manager.Handle_SelectionChange
        M_Lifecycle_RaiseIfFault "Repair.AfterRefresh"

'-------------------------------------------------------------------------------
' RECORD SUCCESS
'-------------------------------------------------------------------------------
    'Report the completed repair
        mDP_LifecycleLastSucceeded = True

'-------------------------------------------------------------------------------
' EXIT PROCEDURE
'-------------------------------------------------------------------------------
    'Leave before the error handler
        Exit Sub

'-------------------------------------------------------------------------------
' ERROR HANDLER
'-------------------------------------------------------------------------------
ErrorHandler:
    'Capture the error number
        ErrorNumber = Err.Number
    'Capture the error description
        ErrorDescription = Err.Description
    'Capture the error source
        ErrorSource = Err.Source
    'Record the primary failure and the failed outcome
        M_Lifecycle_SetPrimaryFailure ErrorNumber, HandlerStep, ErrorDescription
        mDP_LifecycleLastSucceeded = False
    'Suppress rollback errors
        On Error Resume Next
    'Roll back a partial rebuild, unless the cleanup itself is what failed
        If M_Lease_IsOwner() Then
            If VBA.StrComp(HandlerStep, "Clean existing runtime", vbBinaryCompare) <> 0 Then
                M_Lifecycle_Cleanup False, PROC_NAME & ".Rollback"
            End If
        End If
    'Leave Excel events enabled
        Excel.Application.EnableEvents = True
    'Restore normal error handling
        Err.Clear
        On Error GoTo 0
    'Raise a descriptive error
        Err.Raise ErrorNumber, _
            PROC_NAME & " | Step=" & HandlerStep & " | Source=" & ErrorSource, _
            "DatePicker runtime repair failed: " & ErrorDescription

End Sub

Public Sub DP_Stop_Impl()

'
'-------------------------------------------------------------------------------
'                                STOP DATEPICKER
'-------------------------------------------------------------------------------
' PURPOSE
'   Implements the supported entry point M_DatePicker.DP_Stop
'
' WHY THIS EXISTS
'   The facade keeps the supported name and signature; the implementation
'   lives in this private module so internal code never calls the facade
'
' INPUTS
'   As documented on M_DatePicker.DP_Stop
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   As documented on M_DatePicker.DP_Stop
'
' ERROR POLICY
'   As documented on M_DatePicker.DP_Stop. PROC_NAME keeps the supported name, so the
'   error source a caller sees is unchanged
'
' DEPENDENCIES
'   M_Lease_IsOwner
'   M_Lease_TryReclaimVanished
'   M_Lifecycle_Cleanup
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
    Const PROC_NAME             As String = "DP_Stop"

    Dim CallerEnableEvents      As Boolean  'Caller Application.EnableEvents state
    Dim HasCallerEnableEvents   As Boolean  'True when the caller state was captured
    Dim OwnedOnEntry            As Boolean  'True when this project can prove ownership

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
    'Stop never raises: suppress every error
        On Error Resume Next
    'Start a fresh lifecycle observation for this operation
        M_Lifecycle_ResetObservation
        mDP_LifecycleLastOperation = "DP_Stop"

'-------------------------------------------------------------------------------
' CAPTURE CALLER STATE
'-------------------------------------------------------------------------------
    'Remember the caller event state so cleanup can restore it
        CallerEnableEvents = Excel.Application.EnableEvents
        HasCallerEnableEvents = (Err.Number = 0)
        Err.Clear

'-------------------------------------------------------------------------------
' ESTABLISH OWNERSHIP
'-------------------------------------------------------------------------------
    'Classify the lease on entry
        OwnedOnEntry = M_Lease_IsOwner()
        mDP_LifecycleLastLeaseWasAlreadyOwned = OwnedOnEntry
        mDP_LifecycleLastLeaseAcquiredThisCall = False
    'Reclaim a lease whose owner has vanished
        If Not OwnedOnEntry Then
            OwnedOnEntry = M_Lease_TryReclaimVanished("DP_Stop")
            mDP_LifecycleLastLeaseAcquiredThisCall = OwnedOnEntry
        End If
    'Touch nothing without proven ownership
        If Not OwnedOnEntry Then
            Debug.Print "DP_Stop | Skipped | This copy cannot prove runtime ownership, " & _
                "so it touches nothing"
            mDP_LifecycleLastSucceeded = False
            GoTo CleanExit
        End If

'-------------------------------------------------------------------------------
' CLEAN UP
'-------------------------------------------------------------------------------
    'Run the shutdown transaction and release the lease
        mDP_LifecycleLastSucceeded = M_Lifecycle_Cleanup( _
            True, "DP_Stop", HasCallerEnableEvents, CallerEnableEvents)

'-------------------------------------------------------------------------------
' EXIT PROCEDURE
'-------------------------------------------------------------------------------
CleanExit:
    'Clear any suppressed error and restore normal error handling
        Err.Clear
        On Error GoTo 0

End Sub
