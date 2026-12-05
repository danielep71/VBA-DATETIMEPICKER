Attribute VB_Name = "M_DP_Core"

Option Explicit
Option Private Module

'
'------------------------------------------------------------------------------
' MODULE: M_DP_Core
'------------------------------------------------------------------------------
' PURPOSE
'   Holds the DatePicker implementation behind the M_DatePicker facade
'
' WHY THIS EXISTS
'   Option Private Module keeps the implementation out of the Alt+F8 macro
'   dialog and out of other projects, while the facade keeps the supported
'   names stable. This module is transitional: #56 to #59 split it into the
'   M_DP_* responsibility modules. #56 moved captions, date policy, qualified
'   macro names and native window services out; #57 moved the timer, context
'   menu, keyboard shortcut, grid icon and grid-icon asset; #58 moved settings
'   and the write-back engine
'
' INPUTS
'   None at module level
'
' RETURNS
'   Nothing at module level
'
' BEHAVIOR
'   Manages:
'     - runtime state and the manager object
'     - form show / close and initial-date bridge
'     - date-only calendar selection and the Today and Now commands, which
'       write through M_DP_WriteBack
'     - provider lease and runtime lifecycle, which calls the verified
'       teardown of each integration module
'
' ERROR POLICY
'   Public routines raise descriptive runtime errors unless explicitly documented
'   as best-effort or safe-default routines
'
' DEPENDENCIES
'   Excel object model
'   Office CommandBars object model
'   MSForms / VBA.UserForms
'   M_DatePicker (public enums and types only)
'   M_DP_Captions
'   M_DP_DatePolicy
'   M_DP_MacroNames
'   M_DP_Window
'   M_DP_Timer
'   M_DP_ContextMenu
'   M_DP_Keyboard
'   M_DP_GridIcon
'   M_DP_Settings
'   M_DP_WriteBack
'   cDatePickerManager
'   UF_DatePicker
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
' UPDATED
'   2026-12-04
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' PRIVATE CONSTANTS
'------------------------------------------------------------------------------
    Private Const DP_DEMO_SHEET_NAME               As String = "DATE PICKER DEMO"        'Demo worksheet name
    Private Const DP_DEMO_START_SHEET_NAME         As String = "Start"                   'First sheet of a workbook created for the demo

'------------------------------------------------------------------------------
' PUBLIC CONSTANTS
'------------------------------------------------------------------------------
    Public Const DP_FORM_NAME                      As String = "UF_DatePicker"           'DatePicker UserForm name

    Public Const DP_MIN_YEAR                       As Long = 100                         'Minimum supported DatePicker year
    Public Const DP_MAX_YEAR                       As Long = 9999                        'Maximum supported DatePicker year

    Private Const DP_LEASE_BAR_NAME                As String = "__VBA_DATETIMEPICKER_RUNTIME_PROVIDER_LEASE__"  'Application-wide provider lease
    Private Const DP_LEASE_MARKER_TAG              As String = "VBA_DATETIMEPICKER_RUNTIME_LEASE_OWNER"         'Identifies the lease marker control
    Private Const DP_LEASE_AMBIGUOUS               As String = "?"                       'Sentinel for a lease that cannot be read
    Public Const DP_MSGBOX_TITLE                   As String = "Date / Time Picker"      'Message-box title

    Public Const DP_KEYBOARD_SHORTCUT_TEXT         As String = "Ctrl + Shift + D"        'Displayed keyboard shortcut

'------------------------------------------------------------------------------
' PUBLIC THEME CONSTANTS
'------------------------------------------------------------------------------

    Public Const DP_THEME_COLOR_HEADER             As Long = 9985057                     'Header background
    Public Const DP_THEME_COLOR_HEADER_FORE        As Long = vbWhite                     'Header foreground
    Public Const DP_THEME_COLOR_FORM_BACK          As Long = vbWhite                     'Form background
    Public Const DP_THEME_COLOR_TEXT               As Long = vbButtonText                'Primary text
    Public Const DP_THEME_COLOR_TEXT_MUTED         As Long = &H808080                    'Muted text
    Public Const DP_THEME_COLOR_BORDER_LIGHT       As Long = &HE6E6E6                    'Light border
    Public Const DP_THEME_COLOR_HOVER              As Long = &HF2F2F2                    'Hover background
    Public Const DP_THEME_COLOR_FOOTER             As Long = &HF7F7F7                    'Footer background
    Public Const DP_THEME_COLOR_SELECTED_BACK      As Long = 9985057                     'Selected background
    Public Const DP_THEME_COLOR_SELECTED_FORE      As Long = vbWhite                     'Selected foreground
    Public Const DP_THEME_COLOR_TODAY_BACK         As Long = &HF2F7FC                    'Today background
    Public Const DP_THEME_COLOR_HOLIDAY_FORE       As Long = &H8080FF                    'Holiday foreground

'------------------------------------------------------------------------------
' PUBLIC STATE
'------------------------------------------------------------------------------
    Public gDP_Manager                  As cDatePickerManager   'DatePicker manager/controller

    Public gDP_InitialDate              As Date                 'Initial date for next form instance
    Public gDP_HasInitialDate           As Boolean              'True when initial date is available
    Public gDP_SelectedDate             As Date                 'Currently selected date
    Public gDP_HasSelectedDate          As Boolean              'True when selected date is available

'------------------------------------------------------------------------------
' PRIVATE STATE
'------------------------------------------------------------------------------
    Private mDP_RuntimeOwnerId          As String               'Ephemeral lease token, non-empty only while this project owns the lease
    Private mDP_LeaseRefusalSilenced    As Boolean              'Test-only: suppress the modal refusal report so entry paths stay drivable
    Private mDP_LeaseRefusalCount       As Long                 'Test-only: refusal reports raised while silenced

    'Issue #50 lifecycle transaction / deterministic fault state
    Private mDP_LifecycleFaultStep          As String           'One-shot lifecycle fault step, blank when disarmed
    Private mDP_LifecycleFaultNumber        As Long             'One-shot lifecycle fault number
    Private mDP_LifecycleLastTrace          As String           'Ordered cleanup trace from the last lifecycle transaction
    Private mDP_LifecycleLastCleanupDetail  As String           'First cleanup failure from the last lifecycle transaction
    Private mDP_LifecycleLastCriticalClean  As Boolean          'True when every critical cleanup step proved clean
    Private mDP_LifecycleLastLeaseReleased  As Boolean          'True when the last transaction verified lease release
    Private mDP_LifecycleLastPrimaryNumber  As Long             'Primary lifecycle failure number preserved across cleanup
    Private mDP_LifecycleLastPrimaryStep    As String           'Primary lifecycle failure step preserved across cleanup
    Private mDP_LifecycleLastPrimaryDescription As String       'Primary lifecycle failure description preserved across cleanup
    Private mDP_LifecycleLastOperation      As String           'Lifecycle entry point represented by the current diagnostic state
    Private mDP_LifecycleLastSucceeded      As Boolean          'True only when the lifecycle entry point completed its contract
    Private mDP_LifecycleLastCleanupAttempted As Boolean        'True once the lifecycle cleanup transaction was entered
    Private mDP_LifecycleLastCleanupFailureCount As Long        'Number of cleanup steps that actually failed
    Private mDP_LifecycleLastLeaseWasAlreadyOwned As Boolean    'True when the provider lease pre-dated the lifecycle call
    Private mDP_LifecycleLastLeaseAcquiredThisCall As Boolean   'True when the lifecycle call acquired the provider lease


'
'------------------------------------------------------------------------------
'
'                     PICKER, PROVIDER LEASE AND LIFECYCLE
'
'------------------------------------------------------------------------------
'

Public Sub M_Picker_EnsureManager()

'
'------------------------------------------------------------------------------
'                          ENSURE DATEPICKER MANAGER
'------------------------------------------------------------------------------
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
' UPDATED
'   2026-09-03 - Restored a parameterless Excel macro entry point.
'   2026-08-21
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME             As String = "M_Picker_EnsureManager"

    Dim ManagerNeedsCreate      As Boolean      'True when manager must be created
    Dim ManagerNeedsRecreate    As Boolean      'True when manager exists but is not hooked
    Dim ErrorNumber             As Long         'Captured error number
    Dim ErrorDescription        As String       'Captured error description

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
        On Error GoTo ErrorHandler

'------------------------------------------------------------------------------
' VERIFY RUNTIME ADMISSION
'------------------------------------------------------------------------------
    'Prove ownership before any side effect. This is the backstop for direct
    'calls to this technically public bootstrapper: supported entry paths admit
    'themselves first and exit quietly, so reaching here unadmitted means the
    'guard was bypassed rather than a user action being refused
        If Not M_Lease_TryAcquire() Then
            Err.Raise vbObjectError + 515, PROC_NAME, _
                "DatePicker manager admission refused: another provider owns " & _
                "this Excel session, or ownership could not be verified"
        End If

'------------------------------------------------------------------------------
' LOAD SETTINGS
'------------------------------------------------------------------------------
    'Ensure persisted DatePicker settings are available before manager startup
        M_Settings_EnsureLoaded

'------------------------------------------------------------------------------
' RESOLVE MANAGER STATE
'------------------------------------------------------------------------------
    'Detect missing manager
        ManagerNeedsCreate = (gDP_Manager Is Nothing)
    'Check hook state only when a manager already exists
        If Not ManagerNeedsCreate Then
            ManagerNeedsRecreate = Not gDP_Manager.Is_Hooked
        End If

'------------------------------------------------------------------------------
' RECREATE STALE MANAGER IF NEEDED
'------------------------------------------------------------------------------
    'Release stale manager when the Application event hook is not active
        If ManagerNeedsRecreate Then
            Set gDP_Manager = Nothing
            ManagerNeedsCreate = True
        End If

'------------------------------------------------------------------------------
' ENSURE MANAGER
'------------------------------------------------------------------------------
    'Instantiate the manager when missing or after stale-manager release
        If ManagerNeedsCreate Then
            Set gDP_Manager = New cDatePickerManager
        End If

'------------------------------------------------------------------------------
' VALIDATE MANAGER
'------------------------------------------------------------------------------
    'Reject failed manager creation
        If gDP_Manager Is Nothing Then
            Err.Raise vbObjectError + 513, PROC_NAME, "DatePicker manager was not created"
        End If
    'Reject manager creation without Application event hook
        If Not gDP_Manager.Is_Hooked Then
            Err.Raise vbObjectError + 514, PROC_NAME, "DatePicker manager was created but Application events are not hooked"
        End If

'------------------------------------------------------------------------------
' EXIT PROCEDURE
'------------------------------------------------------------------------------
        Exit Sub

'------------------------------------------------------------------------------
' ERROR HANDLER
'------------------------------------------------------------------------------
ErrorHandler:
        ErrorNumber = Err.Number

        ErrorDescription = Err.Description

        Err.Raise ErrorNumber, PROC_NAME, _
            "DatePicker manager initialization failed: " & ErrorDescription

End Sub

Public Sub DP_Preload_Impl()

'
'------------------------------------------------------------------------------
'                           PRELOAD DATEPICKER
'------------------------------------------------------------------------------
' PURPOSE
'   Implements the supported entry point M_DatePicker.DP_Preload
'
' WHY THIS EXISTS
'   The facade keeps the supported name and signature; the implementation
'   lives in this private module so internal code never calls the facade
'
' INPUTS
'   As documented on M_DatePicker.DP_Preload
'
' RETURNS
'   As documented on M_DatePicker.DP_Preload
'
' BEHAVIOR
'   As documented on M_DatePicker.DP_Preload
'
' ERROR POLICY
'   As documented on M_DatePicker.DP_Preload. PROC_NAME keeps the supported name, so the
'   error source a caller sees is unchanged
'
' DEPENDENCIES
'   M_Picker_EnsureManager
'   M_FormBridge_GetLoadedForm
'   M_Timer_Stop
'   UF_DatePicker
'   DP_FORM_NAME
'
' NOTES
'   Internal code calls this procedure, never the facade wrapper
'
' UPDATED
'   2026-11-21
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME     As String = "DP_Preload"

    Dim LoadedForm      As Object       'Already-loaded DatePicker form instance
    Dim ErrorNumber     As Long         'Captured preload error number
    Dim ErrorDescription As String      'Captured preload error description

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Suppress preload failures through the fail-safe path
        On Error GoTo FailSafe

'------------------------------------------------------------------------------
' ADMIT THIS PROVIDER
'------------------------------------------------------------------------------
    'Prove ownership before loading a hidden form. Preload is a background
    'optimization, so a refused copy declines silently rather than interrupting
    'workbook open with a second message box after DP_Start already reported
        If Not M_Lease_EnsureAdmitted(PROC_NAME, ReportToUser:=False) Then
            GoTo CleanExit
        End If

'------------------------------------------------------------------------------
' ENSURE RUNTIME
'------------------------------------------------------------------------------
    'Ensure settings and manager infrastructure are available
        M_Picker_EnsureManager

'------------------------------------------------------------------------------
' EXIT IF ALREADY LOADED
'------------------------------------------------------------------------------
    'Resolve an already-loaded DatePicker form without creating a new instance
        Set LoadedForm = M_FormBridge_GetLoadedForm(DP_FORM_NAME)
    'Exit when the DatePicker form is already loaded
        If Not LoadedForm Is Nothing Then GoTo CleanExit

'------------------------------------------------------------------------------
' INITIALIZE BRIDGE STATE
'------------------------------------------------------------------------------
    'Use today as the preload display date
        gDP_InitialDate = VBA.Date
    'Mark the preload initial date as available
        gDP_HasInitialDate = True
    'Clear selected-date state during preload
        gDP_SelectedDate = 0
    'Mark selected-date state as unavailable during preload
        gDP_HasSelectedDate = False

'------------------------------------------------------------------------------
' LOAD FORM HIDDEN
'------------------------------------------------------------------------------
    'Load the DatePicker form while keeping it hidden
        Load UF_DatePicker
    'Resolve the loaded form after initialization
        Set LoadedForm = M_FormBridge_GetLoadedForm(DP_FORM_NAME)
    'Hide the form defensively when it was loaded successfully
        If Not LoadedForm Is Nothing Then LoadedForm.Hide

'------------------------------------------------------------------------------
' STOP HIDDEN TIMER
'------------------------------------------------------------------------------
    'Stop timer activity after preload because the form is not visible yet
        M_Timer_Stop

'------------------------------------------------------------------------------
' CLEAN EXIT
'------------------------------------------------------------------------------
CleanExit:
    'Release local object reference
        Set LoadedForm = Nothing
    'Clear non-fatal preload errors
        Err.Clear
    'Restore normal error handling
        On Error GoTo 0
    'Exit the procedure
        Exit Sub

'------------------------------------------------------------------------------
' FAIL-SAFE
'------------------------------------------------------------------------------
FailSafe:
    'Capture the preload error number
        ErrorNumber = Err.Number
    'Capture the preload error description
        ErrorDescription = Err.Description
    'Suppress cleanup errors
        On Error Resume Next
    'Stop timer activity if preload partially initialized it
        M_Timer_Stop
    'Release local object reference
        Set LoadedForm = Nothing
    'Write preload diagnostics without blocking workbook open
        Debug.Print PROC_NAME & _
            " | Error=" & VBA.CStr(ErrorNumber) & _
            " | " & ErrorDescription
    'Clear the handled preload error
        Err.Clear
    'Restore normal error handling
        On Error GoTo 0

End Sub

Public Sub DP_ForceReleaseProviderLease_Impl()

'
'------------------------------------------------------------------------------
'                     FORCE RELEASE PROVIDER LEASE
'------------------------------------------------------------------------------
' PURPOSE
'   Implements the supported entry point M_DatePicker.DP_ForceReleaseProviderLease
'
' WHY THIS EXISTS
'   The facade keeps the supported name and signature; the implementation
'   lives in this private module so internal code never calls the facade
'
' INPUTS
'   As documented on M_DatePicker.DP_ForceReleaseProviderLease
'
' RETURNS
'   As documented on M_DatePicker.DP_ForceReleaseProviderLease
'
' BEHAVIOR
'   As documented on M_DatePicker.DP_ForceReleaseProviderLease
'
' ERROR POLICY
'   As documented on M_DatePicker.DP_ForceReleaseProviderLease. PROC_NAME keeps the supported name, so the
'   error source a caller sees is unchanged
'
' DEPENDENCIES
'   M_Lease_GetBar
'
' NOTES
'   Internal code calls this procedure, never the facade wrapper
'
' UPDATED
'   2026-11-21
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME     As String = "DP_ForceReleaseProviderLease"

    Dim LeaseBar        As Object       'Lease command bar

'------------------------------------------------------------------------------
' FORCE RELEASE
'------------------------------------------------------------------------------
    'Never let a recovery action raise
        On Error Resume Next
    'Delete the lease whoever owns it
        Set LeaseBar = M_Lease_GetBar()
        If Not LeaseBar Is Nothing Then
            LeaseBar.Delete
            Debug.Print PROC_NAME & " | Provider lease released by operator request"
        Else
            Debug.Print PROC_NAME & " | No provider lease was present"
        End If
    'Drop this project's claim as well
        mDP_RuntimeOwnerId = VBA.vbNullString
    'Release object references
        Set LeaseBar = Nothing
    'Clear any suppressed release error
        Err.Clear

End Sub

Public Sub M_Lease_Test_ClearOwnerToken()

'
'==============================================================================
'                     CLEAR LOCAL OWNER TOKEN (TEST)
'==============================================================================
'   Drops this project's lease token without touching the lease itself.
'
'   THIS IS INTERNAL TEST INFRASTRUCTURE. It is not supported DatePicker API and
'   is classified internal in src/public-surface.json.
'
'   It exists because a regression suite cannot load a second VBA project. This
'   reproduces exactly the state a second provider sees, and the state a VBA
'   project reset leaves behind:
'
'       the lease survives, the local token does not
'
'   It never deletes, creates or rewrites a lease. Clearing a token can only ever
'   make this project less privileged, so a stray call cannot seize ownership or
'   destroy another provider's registrations.
'==============================================================================

'------------------------------------------------------------------------------
' CLEAR
'------------------------------------------------------------------------------
    'Drop this project's claim, leaving the lease untouched
        mDP_RuntimeOwnerId = VBA.vbNullString

End Sub

Public Sub M_Lease_Test_SilenceRefusalReport(ByVal Silence As Boolean)

'
'==============================================================================
'                   SILENCE THE REFUSAL REPORT (TEST)
'==============================================================================
'   Suppresses the operator-facing refusal message box and counts refusals
'   instead.
'
'   THIS IS INTERNAL TEST INFRASTRUCTURE. It is not supported DatePicker API and
'   is classified internal in src/public-surface.json.
'
'   It exists because #37 requires automated coverage of the real entry points
'   under a refused lease. Those paths report refusal through a modal MsgBox,
'   and Application.DisplayAlerts does not suppress VBA.MsgBox, so an unattended
'   regression run would block forever waiting for a click.
'
'   Silencing only affects reporting. Admission itself is unchanged: a refused
'   provider is still refused, and no shared state is mutated either way.
'
'   Enabling resets the counter so each suite measures its own refusals. A run
'   that leaves this True would hide genuine conflicts from the operator, so the
'   suite restores it in its exit path.
'==============================================================================

'------------------------------------------------------------------------------
' SET
'------------------------------------------------------------------------------
    'Apply the requested reporting mode
        mDP_LeaseRefusalSilenced = Silence
    'Reset the counter so each measurement window starts at zero
        mDP_LeaseRefusalCount = 0

End Sub

Public Function M_Lease_Test_RefusalReportCount() As Long

'
'==============================================================================
'                   READ THE REFUSAL COUNT (TEST)
'==============================================================================
'   Reports how many refusals were raised since reporting was silenced.
'
'   THIS IS INTERNAL TEST INFRASTRUCTURE. It is not supported DatePicker API and
'   is classified internal in src/public-surface.json.
'
'   A refusal that is silently skipped and a refusal that never happened look
'   identical from outside. This lets a suite prove the entry path actually
'   refused, rather than merely proving that nothing visible occurred.
'==============================================================================

'------------------------------------------------------------------------------
' READ
'------------------------------------------------------------------------------
    'Report refusals observed while silenced
        M_Lease_Test_RefusalReportCount = mDP_LeaseRefusalCount

End Function

Private Sub M_Lease_ReportRefusal(ByVal EntryPoint As String)

'
'==============================================================================
'                          REPORT LEASE REFUSAL
'==============================================================================
'   Tells the operator why a DatePicker entry point declined to act.
'
'   A refused provider produces no visible change, so without this it would look
'   like the DatePicker simply failed to start.
'==============================================================================

'------------------------------------------------------------------------------
' REPORT
'------------------------------------------------------------------------------
    'Never let reporting raise into a refusal
        On Error Resume Next
    'Record the refusal for diagnostics
        Debug.Print EntryPoint & " | Refused | Another DatePicker provider owns " & _
            "this Excel session, or ownership could not be verified"
    'Count and return without the modal when a regression run has silenced
    'reporting. An automated suite has to drive the real entry points, and a
    'modal message box would block the run waiting for a human
        If mDP_LeaseRefusalSilenced Then
            mDP_LeaseRefusalCount = mDP_LeaseRefusalCount + 1
            Err.Clear
            Exit Sub
        End If
    'Tell the operator, because nothing else in the session will
        MsgBox _
            "Another copy of the Date / Time Picker is already active in this Excel " & _
            "session, or its ownership could not be verified." & VBA.vbCrLf & VBA.vbCrLf & _
            "Running two copies at once is not supported: they share the same " & _
            "keyboard shortcut, right-click entry and grid icons, and either " & _
            "one's shutdown would remove the other's." & VBA.vbCrLf & VBA.vbCrLf & _
            "Close the other copy and restart Excel." & VBA.vbCrLf & VBA.vbCrLf & _
            "If you are certain no other copy is running - for example after " & _
            "resetting the VBA project - run:" & VBA.vbCrLf & VBA.vbCrLf & _
            "    DP_ForceReleaseProviderLease", _
            vbExclamation Or vbOKOnly, _
            DP_MSGBOX_TITLE
    'Clear any suppressed reporting error
        Err.Clear

End Sub

Public Sub M_Lease_ReportSettingNotApplied(ByVal EntryPoint As String)

'
'------------------------------------------------------------------------------
'                          REPORT SETTING NOT APPLIED
'------------------------------------------------------------------------------
' PURPOSE
'   Explains why a settings setter saved its value but left the shared Excel
'   registration it controls untouched
'
' WHY THIS EXISTS
'   The keyboard shortcut, right-click and grid-icon setters change
'   application-wide Excel state. Only the copy that owns the provider lease
'   may do that, so a setter in any other copy saves the value and stops (#194).
'   Whoever called it still needs to know whether that was a conflict with
'   another copy or a runtime that has not been started yet
'
' INPUTS
'   EntryPoint
'     Name of the calling setter, for the report and diagnostics
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Reads the lease. When a lease exists - held by another copy, or unreadable -
'   reports through M_Lease_ReportRefusal, exactly as a refused entry point
'   does. When no lease exists, writes one line to the Immediate Window and
'   shows nothing
'
' ERROR POLICY
'   Does not raise. The setting has already been saved, and reporting must not
'   turn that into a failure
'
' DEPENDENCIES
'   M_Lease_ReadOwner
'   M_Lease_ReportRefusal
'
' NOTES
'   Call it only after M_Lease_IsOwner returned False. It never acquires,
'   reclaims or releases a lease: a setter is not a start path
'
'   No lease is the ordinary state before DP_Start, for example in a host that
'   sets its integration preferences in Workbook_Open and then starts the
'   runtime. That is not a conflict, so it shows no message box. DP_Start reads
'   the saved value and applies it
'
'   A copy whose lease bar vanished while it held its token (#113) also sees no
'   lease here. The setter does not reclaim it; the right-click re-ensure and
'   DP_Stop do
'
' UPDATED
'   2026-11-14
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME     As String = "M_DP_Core.M_Lease_ReportSettingNotApplied"

    Dim LeaseOwner      As String       'Lease owner as read now

'------------------------------------------------------------------------------
' CLASSIFY
'------------------------------------------------------------------------------
    'Never let reporting raise into a setter that has already saved its value
        On Error Resume Next
    'Read the lease. No bar is the only free answer; an unreadable lease is held
        LeaseOwner = M_Lease_ReadOwner()

'------------------------------------------------------------------------------
' REPORT
'------------------------------------------------------------------------------
    'Another copy holds the lease, or ownership cannot be verified: refuse
    'visibly, through the same report the entry points use
        If VBA.LenB(LeaseOwner) > 0 Then
            M_Lease_ReportRefusal EntryPoint
    'No copy runs the DatePicker yet: note it without interrupting the caller
        Else
            Debug.Print EntryPoint & " | Not applied | Setting saved; no copy " & _
                "holds the provider lease, so the copy that runs DP_Start " & _
                "applies it"
        End If
    'Clear any suppressed reporting error
        Err.Clear

End Sub

Private Function M_Lease_EnsureAdmitted( _
    ByVal EntryPoint As String, _
    Optional ByVal ReportToUser As Boolean = True) As Boolean

'
'==============================================================================
'                            ENSURE RUNTIME ADMISSION
'==============================================================================
' PURPOSE
'   Single admission gate for every runtime entry path. Proves this project owns
'   the provider lease before any manager creation, form load or application-wide
'   registration is attempted
'
' WHY THIS EXISTS
'   The lease primitive already refuses correctly, but at v1.2.0 only DP_Start
'   consulted it. DP_Show and DP_Preload reached M_Picker_EnsureManager without
'   proving ownership, so a refused second copy could create a manager, load
'   settings, register Application.OnKey, hook Application events and later
'   remove the true owner's registrations during its own teardown
'
' INPUTS
'   EntryPoint
'       Diagnostic name of the calling entry path
'
'   ReportToUser
'       True to show the operator-facing refusal message. False for best-effort
'       background paths that must stay silent
'
' RETURNS
'   True when this project owns the lease, including when it already did
'
'   False when another provider owns it, or ownership cannot be verified
'
' BEHAVIOR
'   Delegates to M_Lease_TryAcquire, which is idempotent for the current owner
'   and fails closed for a foreign or unverifiable lease. Reports refusal once
'   at the refusing entry point
'
' ERROR POLICY
'   Does not raise. Refusal is an ordinary answer the caller acts on
'
' DEPENDENCIES
'   M_Lease_TryAcquire
'   M_Lease_ReportRefusal
'
' NOTES
'   Refusal performs no shared-state mutation. M_Lease_TryAcquire only creates
'   the lease bar on the free-lease path, so a refused copy leaves the owner's
'   registrations and the caller's Application.EnableEvents state untouched
'
'   Delegating entry points must not call this a second time. DP_Click and
'   Ribbon_ShowPicker reach DP_Show, which is the shared boundary, so a single
'   refusal produces a single report
'
' UPDATED
'   2026-08-25
'==============================================================================

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME     As String = "M_Lease_EnsureAdmitted"

'------------------------------------------------------------------------------
' ADMIT
'------------------------------------------------------------------------------
    'Acquire the lease, or confirm this project already holds it
        If M_Lease_TryAcquire() Then
            M_Lease_EnsureAdmitted = True
            Exit Function
        End If

'------------------------------------------------------------------------------
' REFUSE
'------------------------------------------------------------------------------
    'Refusal is fail-closed and leaves no shared state changed
        M_Lease_EnsureAdmitted = False
    'Tell the operator unless this is a silent background path
        If ReportToUser Then
            M_Lease_ReportRefusal EntryPoint
        Else
            'Record the silent refusal so diagnostics still show the cause
                On Error Resume Next
                Debug.Print EntryPoint & _
                    " | Refused | Provider lease not held; entry path declined"
                Err.Clear
        End If

End Function

Public Function M_Lease_NewOwnerId() As String

'
'------------------------------------------------------------------------------
'                          NEW RUNTIME OWNER ID
'------------------------------------------------------------------------------
' PURPOSE
'   Generates the ephemeral token that identifies this provider while it holds
'   the runtime lease
'
' WHY THIS EXISTS
'   The lease has to distinguish "I own this" from "someone else owns this", and
'   the answer must not survive the VBA project that produced it
'
' INPUTS
'   None
'
' RETURNS
'   A token for this acquisition attempt
'
' BEHAVIOR
'   Combines the clock, the sub-second timer and a random component
'
' ERROR POLICY
'   Does not raise
'
' DEPENDENCIES
'   None
'
' NOTES
'   The token deliberately carries no workbook identity. ThisWorkbook.Name and
'   FullName change on rename, move and save-as, and none of those should alter
'   ownership during a live Excel session
'
'   A GUID would be stronger, but CoCreateGuid is WinAPI and the lease must work
'   with WinAPI disabled by setting or by platform. Two providers starting within
'   the same millisecond would need the random component to collide as well,
'   and a collision fails closed: the second provider reads a marker equal to its
'   own token, believes it already owns the lease, and stops. It does not seize
'   anything
'
'   Public only so M_DP_GridIcon can mint its icon owner token from the same
'   generator; Option Private Module keeps it inside the project (#57)
'
' UPDATED
'   2026-11-21
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' GENERATE
'------------------------------------------------------------------------------
    'Never let token generation raise
        On Error Resume Next
    'Seed from the system timer so two projects do not share a sequence
        Randomize
    'Combine clock, sub-second timer and a random component
        M_Lease_NewOwnerId = VBA.Format$(VBA.Now, "yyyymmddhhnnss") & "-" & _
            VBA.Format$(VBA.Timer * 1000, "00000000") & "-" & _
            VBA.Hex$(VBA.Int(VBA.Rnd() * 2147483647#))
    'Clear any suppressed generation error
        Err.Clear

End Function

Public Function M_Lease_LocalOwnerId() As String

'
'------------------------------------------------------------------------------
'                          GET LOCAL OWNER ID
'------------------------------------------------------------------------------
' PURPOSE
'   Returns the lease token this project holds, or an empty string
'
' WHY THIS EXISTS
'   M_DP_GridIcon stamps its icons with the live lease token when there is
'   one. Reading it through this function keeps the lease state owned by
'   M_DP_Core (#57)
'
' INPUTS
'   None
'
' RETURNS
'   The local owner token, or vbNullString when this project holds no lease
'
' BEHAVIOR
'   Returns mDP_RuntimeOwnerId unchanged
'
' ERROR POLICY
'   Does not raise
'
' DEPENDENCIES
'   mDP_RuntimeOwnerId
'
' NOTES
'   A non-empty token is the local record only; M_Lease_IsOwner is what proves
'   ownership against the lease marker
'
' UPDATED
'   2026-11-21
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'Return the local owner token
        M_Lease_LocalOwnerId = mDP_RuntimeOwnerId

End Function

Private Function M_Lease_GetBar() As Object

'
'==============================================================================
'                            GET LEASE BAR
'==============================================================================
'   Returns the lease command bar, or Nothing when no bar of that name exists.
'
'   Resolving by name never creates anything: absence is an ordinary answer.
'==============================================================================

'------------------------------------------------------------------------------
' RESOLVE
'------------------------------------------------------------------------------
    'Suppress the error raised when the bar does not exist
        On Error Resume Next
    'Set safe default result
        Set M_Lease_GetBar = Nothing
    'Attempt to resolve the lease bar
        Set M_Lease_GetBar = Excel.Application.CommandBars(DP_LEASE_BAR_NAME)
    'Clear any suppressed lookup error
        Err.Clear

End Function

Private Function M_Lease_ReadOwner() As String

'
'------------------------------------------------------------------------------
'                          READ LEASE OWNER
'------------------------------------------------------------------------------
' PURPOSE
'   Reports which provider currently holds the runtime lease
'
' WHY THIS EXISTS
'   Every ownership decision, on acquisition and on release, needs one answer to
'   this question, and it must distinguish "free" from "held by someone" from
'   "cannot tell"
'
' INPUTS
'   None
'
' RETURNS
'   An empty string when no lease exists
'
'   The owner token when exactly one well-formed marker is present
'
'   DP_LEASE_AMBIGUOUS when a bar exists whose marker is missing, malformed or
'   duplicated
'
' BEHAVIOR
'   Scans the lease bar for controls carrying the marker tag and reports what it
'   finds
'
' ERROR POLICY
'   Does not raise. An unreadable lease is reported as ambiguous, never as free
'
' DEPENDENCIES
'   M_Lease_GetBar
'
' NOTES
'   Ambiguous is not the same as free, and the difference is the whole safety
'   property. A bar this component cannot interpret belongs to something, and
'   treating it as garbage to clear would be exactly the destruction #37 exists
'   to prevent
'
'   Two markers mean two writers, which is unverifiable rather than resolvable
'
' UPDATED
'   2026-08-23
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim LeaseBar        As Object       'Resolved lease command bar
    Dim Ctl             As Object       'Current control while scanning
    Dim FoundToken      As String       'Token read from the marker
    Dim FoundCount      As Long         'Markers found

'------------------------------------------------------------------------------
' READ
'------------------------------------------------------------------------------
    'Never let a lease read raise into a caller
        On Error Resume Next
    'Set safe default result
        M_Lease_ReadOwner = VBA.vbNullString
    'Resolve the lease bar
        Set LeaseBar = M_Lease_GetBar()
    'No bar means no lease, which is the only "free" answer
        If LeaseBar Is Nothing Then
            Err.Clear
            Exit Function
        End If
    'Count the marker controls and capture the token
        For Each Ctl In LeaseBar.Controls
            If VBA.StrComp(Ctl.Tag, DP_LEASE_MARKER_TAG, vbBinaryCompare) = 0 Then
                FoundCount = FoundCount + 1
                FoundToken = Ctl.Parameter
            End If
        Next Ctl
        Set Ctl = Nothing
    'A bar exists, so something owns it. Anything but one readable marker is
    'unverifiable rather than free
        If Err.Number <> 0 Then
            M_Lease_ReadOwner = DP_LEASE_AMBIGUOUS
        ElseIf FoundCount <> 1 Then
            M_Lease_ReadOwner = DP_LEASE_AMBIGUOUS
        ElseIf VBA.LenB(FoundToken) = 0 Then
            M_Lease_ReadOwner = DP_LEASE_AMBIGUOUS
        Else
            M_Lease_ReadOwner = FoundToken
        End If
    'Release object references
        Set LeaseBar = Nothing
    'Clear any suppressed read error
        Err.Clear

End Function

Public Function M_Lease_TryReclaimVanished(ByVal EntryPoint As String) As Boolean

'
'------------------------------------------------------------------------------
'                       RECLAIM A VANISHED PROVIDER LEASE
'------------------------------------------------------------------------------
' PURPOSE
'   Restores ownership for a project whose lease bar disappeared while it still
'   held its owner token
'
' WHY THIS EXISTS
'   The lease is a temporary command bar. Loaded from Excel's alternate startup
'   folder, the add-in started and acquired it, yet the bar was gone shortly
'   after, together with the right-click entry, while the token remained (#113).
'   Without this, the owner could neither restore its menu nor stop cleanly
'
' INPUTS
'   EntryPoint
'     Name of the calling entry point, for diagnostics
'
' RETURNS
'   True when the lease was free and is now held by this project
'
' BEHAVIOR
'   Does nothing unless this project holds a token and no lease exists at all.
'   It then acquires the free lease through the silent admission path. A lease
'   held by another provider, or unreadable, is never taken
'
' ERROR POLICY
'   Never raises. Returns False on any failure
'
' DEPENDENCIES
'   mDP_RuntimeOwnerId
'   M_Lease_ReadOwner
'   M_Lease_EnsureAdmitted
'
' NOTES
'   This is the acquisition any copy may make of a free lease, restricted to
'   the copy that last held it. A copy that never held a token never claims
'   one here, so a right-click or a shutdown cannot start a copy that was never
'   started
'
'   Public only so M_DP_ContextMenu can reclaim at right-click; Option
'   Private Module keeps it inside the project (#57)
'
' UPDATED
'   2026-11-21
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECIDE
'------------------------------------------------------------------------------
    'Never let a reclaim raise into a caller
        On Error Resume Next
    'Set safe default result
        M_Lease_TryReclaimVanished = False
    'Only a project that held the lease may reclaim it
        If VBA.LenB(mDP_RuntimeOwnerId) = 0 Then Exit Function
    'Only a lease that is absent is free; held or unreadable leases are not
        If VBA.LenB(M_Lease_ReadOwner()) > 0 Then
            Err.Clear
            Exit Function
        End If

'------------------------------------------------------------------------------
' RECLAIM
'------------------------------------------------------------------------------
    'Acquire the free lease without any user-facing report
        If M_Lease_EnsureAdmitted(EntryPoint, False) Then
            M_Lease_TryReclaimVanished = True
            Debug.Print EntryPoint & " | Reclaimed a vanished provider lease"
        End If
    'Clear any suppressed error
        Err.Clear

End Function

Public Function M_Lease_IsOwner() As Boolean

'
'==============================================================================
'                              IS LEASE OWNER
'==============================================================================
'   Reports whether this VBA project currently holds the runtime lease.
'
'   Both halves must agree: this project must hold a token, and the lease must
'   still carry that same token. A project reset clears the first, and another
'   provider's lease fails the second.
'==============================================================================

'------------------------------------------------------------------------------
' COMPARE
'------------------------------------------------------------------------------
    'Never let an ownership check raise into a caller
        On Error Resume Next
    'Set safe default result
        M_Lease_IsOwner = False
    'A project holding no token cannot be the owner
        If VBA.LenB(mDP_RuntimeOwnerId) = 0 Then
            Err.Clear
            Exit Function
        End If
    'The lease must still carry this project's token
        M_Lease_IsOwner = (VBA.StrComp(M_Lease_ReadOwner(), mDP_RuntimeOwnerId, _
            vbBinaryCompare) = 0)
    'Clear any suppressed comparison error
        Err.Clear

End Function

Public Function M_Lease_TryAcquire() As Boolean

'
'------------------------------------------------------------------------------
'                          ACQUIRE PROVIDER LEASE
'------------------------------------------------------------------------------
' PURPOSE
'   Claims the one-provider runtime lease, or reports that another provider holds
'   it
'
' WHY THIS EXISTS
'   Two DatePicker copies in one Excel process register the same application-wide
'   resources under the same fixed identifiers, and either one's teardown removes
'   the other's. Detection has to happen before the first shared registration
'
' INPUTS
'   None
'
' RETURNS
'   True when this project owns the lease, including when it already did
'
'   False when another provider owns it, or when ownership cannot be verified
'
' BEHAVIOR
'   Reads the lease, and when it is free creates the bar, writes the marker, then
'   re-reads to confirm the marker is this project's before claiming ownership
'
' ERROR POLICY
'   Does not raise. Refusal is an ordinary answer that the caller reports
'
'   Fails closed: an unverifiable lease refuses rather than assuming it is free
'
' DEPENDENCIES
'   M_Lease_ReadOwner
'   M_Lease_GetBar
'   M_Lease_NewOwnerId
'
' NOTES
'   The bar and its control are Temporary, so Excel deletes them when it closes.
'   The lease therefore cannot survive into the next Excel process, which is what
'   makes a registry-backed lease the wrong shape: that one would outlive the
'   process and block startup permanently
'
'   A VBA project reset clears mDP_RuntimeOwnerId while the bar survives, so the
'   former owner can no longer prove ownership and startup refuses. That is the
'   specified policy: fail closed, and restart Excel to recover. Automatic
'   reclamation of a stale lease belongs to #14
'
'   The bar name is fixed rather than carrying the token, which gives the object
'   model a uniqueness point during acquisition. Owner identity lives on the
'   control
'
'   Creation is verified by re-reading. If something appeared between the lookup
'   and the create, the re-read classifies it rather than the code retrying
'
'   A CommandBar is not indestructible: other VBA in the process can delete
'   custom bars, and published examples do exactly that while sweeping invisible
'   ones. That is external tampering. What this component guarantees is that it
'   never deletes a lease it cannot prove it owns
'
' UPDATED
'   2026-08-23
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME     As String = "M_Lease_TryAcquire"

    Dim CurrentOwner    As String       'Owner token currently on the lease
    Dim Candidate       As String       'Token this attempt would claim
    Dim LeaseBar        As Object       'Lease command bar
    Dim Marker          As Object       'Marker control
    Dim CreatedBar      As Boolean      'True when this attempt created the bar

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Never let acquisition raise into startup
        On Error Resume Next
    'Set safe default result
        M_Lease_TryAcquire = False

'------------------------------------------------------------------------------
' CLASSIFY THE EXISTING LEASE
'------------------------------------------------------------------------------
    'Read what currently holds the lease
        CurrentOwner = M_Lease_ReadOwner()
    'An existing lease carrying this project's token is an idempotent success
        If VBA.LenB(mDP_RuntimeOwnerId) > 0 Then
            If VBA.StrComp(CurrentOwner, mDP_RuntimeOwnerId, vbBinaryCompare) = 0 Then
                M_Lease_TryAcquire = True
                Err.Clear
                Exit Function
            End If
        End If
    'A lease held by anyone else refuses this provider
        If VBA.LenB(CurrentOwner) > 0 Then
            Debug.Print PROC_NAME & _
                " | Refused | Lease held by " & _
                VBA.IIf(CurrentOwner = DP_LEASE_AMBIGUOUS, _
                    "an unverifiable owner", "another provider")
            Err.Clear
            Exit Function
        End If

'------------------------------------------------------------------------------
' CREATE THE LEASE
'------------------------------------------------------------------------------
    'Generate the token this attempt will claim
        Candidate = M_Lease_NewOwnerId()
    'Create a temporary, hidden, application-wide bar
        Err.Clear
        Set LeaseBar = Excel.Application.CommandBars.Add( _
            Name:=DP_LEASE_BAR_NAME, Temporary:=True)
    'Something may have created the lease between the read and this call
        If Err.Number <> 0 Or LeaseBar Is Nothing Then
            Err.Clear
            Debug.Print PROC_NAME & " | Refused | Lease appeared during acquisition"
            Set LeaseBar = Nothing
            Exit Function
        End If
        CreatedBar = True
    'Keep the lease invisible. A new custom bar is hidden by default; this is
    'explicit so a later change cannot surface it
        LeaseBar.Visible = False

'------------------------------------------------------------------------------
' WRITE THE MARKER
'------------------------------------------------------------------------------
    'Add one hidden temporary control to carry ownership
        Set Marker = LeaseBar.Controls.Add(Temporary:=True)
        If Not Marker Is Nothing Then
            Marker.Tag = DP_LEASE_MARKER_TAG
            Marker.Parameter = Candidate
            Marker.Visible = False
        End If
        Set Marker = Nothing

'------------------------------------------------------------------------------
' VERIFY BEFORE CLAIMING
'------------------------------------------------------------------------------
    'Re-read rather than trusting the writes above
        Err.Clear
        If VBA.StrComp(M_Lease_ReadOwner(), Candidate, vbBinaryCompare) = 0 Then
            mDP_RuntimeOwnerId = Candidate
            M_Lease_TryAcquire = True
        Else
            'Remove only the bar this attempt created, and only when it is still
            'the object this attempt created
                If CreatedBar Then
                    If Not LeaseBar Is Nothing Then
                        LeaseBar.Delete
                    End If
                End If
                mDP_RuntimeOwnerId = VBA.vbNullString
                Debug.Print PROC_NAME & " | Refused | Lease could not be verified after creation"
        End If

'------------------------------------------------------------------------------
' CLEAN EXIT
'------------------------------------------------------------------------------
    'Release object references
        Set LeaseBar = Nothing
    'Clear any suppressed acquisition error
        Err.Clear

End Function

Private Sub M_Lifecycle_ResetObservation()

'
'------------------------------------------------------------------------------
'                        RESET LIFECYCLE OBSERVATION
'------------------------------------------------------------------------------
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
' UPDATED
'   2026-09-05
'------------------------------------------------------------------------------

    mDP_LifecycleLastTrace = VBA.vbNullString
    mDP_LifecycleLastCleanupDetail = VBA.vbNullString
    mDP_LifecycleLastCriticalClean = False
    mDP_LifecycleLastLeaseReleased = False
    mDP_LifecycleLastPrimaryNumber = 0
    mDP_LifecycleLastPrimaryStep = VBA.vbNullString
    mDP_LifecycleLastPrimaryDescription = VBA.vbNullString

    mDP_LifecycleLastOperation = VBA.vbNullString
    mDP_LifecycleLastSucceeded = False
    mDP_LifecycleLastCleanupAttempted = False
    mDP_LifecycleLastCleanupFailureCount = 0
    mDP_LifecycleLastLeaseWasAlreadyOwned = False
    mDP_LifecycleLastLeaseAcquiredThisCall = False
End Sub

Private Sub M_Lifecycle_SetPrimaryFailure( _
    ByVal ErrorNumber As Long, _
    ByVal StepName As String, _
    ByVal ErrorDescription As String)

'
'------------------------------------------------------------------------------
'                        RECORD THE PRIMARY FAILURE
'------------------------------------------------------------------------------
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
' UPDATED
'   2026-09-05
'------------------------------------------------------------------------------

    mDP_LifecycleLastPrimaryNumber = ErrorNumber
    mDP_LifecycleLastPrimaryStep = StepName
    mDP_LifecycleLastPrimaryDescription = ErrorDescription

End Sub

Private Function M_Lifecycle_TryConsumeFault( _
    ByVal StepName As String, _
    ByRef ErrorNumber As Long, _
    ByRef ErrorDescription As String) As Boolean

'
'------------------------------------------------------------------------------
'                       CONSUME AN INJECTED LIFECYCLE FAULT
'------------------------------------------------------------------------------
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
' UPDATED
'   2026-09-05
'------------------------------------------------------------------------------

    ErrorNumber = 0
    ErrorDescription = VBA.vbNullString
    M_Lifecycle_TryConsumeFault = False

    If mDP_LifecycleFaultNumber = 0 Then Exit Function
    If VBA.StrComp(mDP_LifecycleFaultStep, StepName, vbBinaryCompare) <> 0 Then Exit Function

    ErrorNumber = mDP_LifecycleFaultNumber
    ErrorDescription = "Injected lifecycle fault at " & StepName
    mDP_LifecycleFaultStep = VBA.vbNullString
    mDP_LifecycleFaultNumber = 0
    M_Lifecycle_TryConsumeFault = True

End Function

Private Sub M_Lifecycle_RaiseIfFault(ByVal StepName As String)

'
'------------------------------------------------------------------------------
'                        RAISE AN INJECTED LIFECYCLE FAULT
'------------------------------------------------------------------------------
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
' UPDATED
'   2026-09-05
'------------------------------------------------------------------------------

    Dim ErrorNumber As Long
    Dim ErrorDescription As String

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
'------------------------------------------------------------------------------
'                          RECORD ONE CLEANUP STEP
'------------------------------------------------------------------------------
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
' UPDATED
'   2026-09-05
'------------------------------------------------------------------------------

    Dim StepText As String

    If Succeeded Then
        StepText = StepName & "=PASS"
    Else
        StepText = StepName & "=FAIL"
        If ErrorNumber <> 0 Then StepText = StepText & "(" & VBA.CStr(ErrorNumber) & ")"
    End If

    If VBA.LenB(mDP_LifecycleLastTrace) = 0 Then
        mDP_LifecycleLastTrace = StepText
    Else
        mDP_LifecycleLastTrace = mDP_LifecycleLastTrace & " > " & StepText
    End If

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
'------------------------------------------------------------------------------
'                            ARM A LIFECYCLE FAULT
'------------------------------------------------------------------------------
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
' UPDATED
'   2026-09-05
'------------------------------------------------------------------------------

    mDP_LifecycleFaultStep = VBA.Trim$(StepName)
    mDP_LifecycleFaultNumber = ErrorNumber

End Sub

Public Sub M_Lifecycle_Test_Reset(ByVal ResetState As Boolean)

'
'------------------------------------------------------------------------------
'                          RESET LIFECYCLE TEST STATE
'------------------------------------------------------------------------------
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
' UPDATED
'   2026-09-05
'------------------------------------------------------------------------------

    If Not ResetState Then Exit Sub

    mDP_LifecycleFaultStep = VBA.vbNullString
    mDP_LifecycleFaultNumber = 0
    M_Lifecycle_ResetObservation

End Sub

Public Function M_Lifecycle_Test_LastTrace() As String

'
'------------------------------------------------------------------------------
'                               READ LAST TRACE
'------------------------------------------------------------------------------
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
' UPDATED
'   2026-09-05
'------------------------------------------------------------------------------

    M_Lifecycle_Test_LastTrace = mDP_LifecycleLastTrace

End Function

Public Function M_Lifecycle_Test_LastCleanupDetail() As String

'
'------------------------------------------------------------------------------
'                           READ LAST CLEANUP DETAIL
'------------------------------------------------------------------------------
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
' UPDATED
'   2026-09-05
'------------------------------------------------------------------------------

    M_Lifecycle_Test_LastCleanupDetail = mDP_LifecycleLastCleanupDetail

End Function

Public Function M_Lifecycle_Test_LastCriticalClean() As Boolean

'
'------------------------------------------------------------------------------
'                           READ LAST CRITICAL CLEAN
'------------------------------------------------------------------------------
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
' UPDATED
'   2026-09-05
'------------------------------------------------------------------------------

    M_Lifecycle_Test_LastCriticalClean = mDP_LifecycleLastCriticalClean

End Function

Public Function M_Lifecycle_Test_LastLeaseReleased() As Boolean

'
'------------------------------------------------------------------------------
'                           READ LAST LEASE RELEASED
'------------------------------------------------------------------------------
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
' UPDATED
'   2026-09-05
'------------------------------------------------------------------------------

    M_Lifecycle_Test_LastLeaseReleased = mDP_LifecycleLastLeaseReleased

End Function

Public Function M_Lifecycle_Test_HasLocalOwnerToken() As Boolean

'
'------------------------------------------------------------------------------
'                          READ HAS LOCAL OWNER TOKEN
'------------------------------------------------------------------------------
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
' UPDATED
'   2026-09-05
'------------------------------------------------------------------------------

    M_Lifecycle_Test_HasLocalOwnerToken = (VBA.LenB(mDP_RuntimeOwnerId) > 0)

End Function

Public Function M_Lifecycle_Test_LastPrimaryNumber() As Long

'
'------------------------------------------------------------------------------
'                           READ LAST PRIMARY NUMBER
'------------------------------------------------------------------------------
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
' UPDATED
'   2026-09-05
'------------------------------------------------------------------------------

    M_Lifecycle_Test_LastPrimaryNumber = mDP_LifecycleLastPrimaryNumber

End Function

Public Function M_Lifecycle_Test_LastPrimaryStep() As String

'
'------------------------------------------------------------------------------
'                            READ LAST PRIMARY STEP
'------------------------------------------------------------------------------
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
' UPDATED
'   2026-09-05
'------------------------------------------------------------------------------

    M_Lifecycle_Test_LastPrimaryStep = mDP_LifecycleLastPrimaryStep

End Function

Public Function M_Lifecycle_Test_LastPrimaryDescription() As String

'
'------------------------------------------------------------------------------
'                        READ LAST PRIMARY DESCRIPTION
'------------------------------------------------------------------------------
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
' UPDATED
'   2026-09-05
'------------------------------------------------------------------------------

    M_Lifecycle_Test_LastPrimaryDescription = mDP_LifecycleLastPrimaryDescription

End Function

Public Function M_Lifecycle_Test_LastOperation() As String

'
'------------------------------------------------------------------------------
'                             READ LAST OPERATION
'------------------------------------------------------------------------------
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
' UPDATED
'   2026-09-05
'------------------------------------------------------------------------------

    M_Lifecycle_Test_LastOperation = mDP_LifecycleLastOperation

End Function

Public Function M_Lifecycle_Test_LastSucceeded() As Boolean

'
'------------------------------------------------------------------------------
'                             READ LAST SUCCEEDED
'------------------------------------------------------------------------------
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
' UPDATED
'   2026-09-05
'------------------------------------------------------------------------------

    M_Lifecycle_Test_LastSucceeded = mDP_LifecycleLastSucceeded

End Function

Public Function M_Lifecycle_Test_LastCleanupAttempted() As Boolean

'
'------------------------------------------------------------------------------
'                         READ LAST CLEANUP ATTEMPTED
'------------------------------------------------------------------------------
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
' UPDATED
'   2026-09-05
'------------------------------------------------------------------------------

    M_Lifecycle_Test_LastCleanupAttempted = mDP_LifecycleLastCleanupAttempted

End Function

Public Function M_Lifecycle_Test_LastCleanupFailureCount() As Long

'
'------------------------------------------------------------------------------
'                       READ LAST CLEANUP FAILURE COUNT
'------------------------------------------------------------------------------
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
' UPDATED
'   2026-09-05
'------------------------------------------------------------------------------

    M_Lifecycle_Test_LastCleanupFailureCount = mDP_LifecycleLastCleanupFailureCount

End Function

Public Function M_Lifecycle_Test_LastLeaseWasAlreadyOwned() As Boolean

'
'------------------------------------------------------------------------------
'                      READ LAST LEASE WAS ALREADY OWNED
'------------------------------------------------------------------------------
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
' UPDATED
'   2026-09-05
'------------------------------------------------------------------------------

    M_Lifecycle_Test_LastLeaseWasAlreadyOwned = mDP_LifecycleLastLeaseWasAlreadyOwned

End Function

Public Function M_Lifecycle_Test_LastLeaseAcquiredThisCall() As Boolean

'
'------------------------------------------------------------------------------
'                      READ LAST LEASE ACQUIRED THIS CALL
'------------------------------------------------------------------------------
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
' UPDATED
'   2026-09-05
'------------------------------------------------------------------------------

    M_Lifecycle_Test_LastLeaseAcquiredThisCall = mDP_LifecycleLastLeaseAcquiredThisCall

End Function

Private Function M_Lifecycle_TryReleaseManager( _
    ByRef ErrorNumber As Long, _
    ByRef ErrorDescription As String) As Boolean

'
'------------------------------------------------------------------------------
'                        RELEASE THE MANAGER, VERIFIED
'------------------------------------------------------------------------------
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
' UPDATED
'   2026-09-05
'------------------------------------------------------------------------------

    On Error GoTo Failed
    ErrorNumber = 0
    ErrorDescription = VBA.vbNullString

    Set gDP_Manager = Nothing
    M_Lifecycle_TryReleaseManager = (gDP_Manager Is Nothing)
    If Not M_Lifecycle_TryReleaseManager Then
        ErrorNumber = vbObjectError + 2710
        ErrorDescription = "DatePicker manager reference remained live after release"
    End If
    Exit Function

Failed:
    ErrorNumber = Err.Number
    ErrorDescription = Err.Description
    Err.Clear
    M_Lifecycle_TryReleaseManager = False

End Function

Private Function M_Lifecycle_TryClosePickerForm( _
    ByRef ErrorNumber As Long, _
    ByRef ErrorDescription As String) As Boolean

'
'------------------------------------------------------------------------------
'                       CLOSE THE PICKER FORM, VERIFIED
'------------------------------------------------------------------------------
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
'   gDP_InitialDate
'   gDP_HasInitialDate
'
' NOTES
'   The bridge state is cleared between the unload and the verification, so a
'   stale initial date cannot survive into the next runtime
' UPDATED
'   2026-09-05
'------------------------------------------------------------------------------

    Dim LoadedForm As Object

    On Error GoTo Failed
    ErrorNumber = 0
    ErrorDescription = VBA.vbNullString

    Set LoadedForm = M_FormBridge_GetLoadedForm(DP_FORM_NAME)
    If Not LoadedForm Is Nothing Then
        LoadedForm.Visible = False
        Unload LoadedForm
    End If
    Set LoadedForm = Nothing

    gDP_InitialDate = 0
    gDP_HasInitialDate = False

    Set LoadedForm = M_FormBridge_GetLoadedForm(DP_FORM_NAME)
    M_Lifecycle_TryClosePickerForm = (LoadedForm Is Nothing)
    If Not M_Lifecycle_TryClosePickerForm Then
        ErrorNumber = vbObjectError + 2713
        ErrorDescription = "A DatePicker form remained loaded after unload"
    End If
    Set LoadedForm = Nothing
    Exit Function

Failed:
    ErrorNumber = Err.Number
    ErrorDescription = Err.Description
    Set LoadedForm = Nothing
    Err.Clear
    M_Lifecycle_TryClosePickerForm = False

End Function

Private Function M_Lifecycle_TryRestoreEnableEvents( _
    ByVal DesiredValue As Boolean, _
    ByRef ErrorNumber As Long, _
    ByRef ErrorDescription As String) As Boolean

'
'------------------------------------------------------------------------------
'                     RESTORE APPLICATION EVENTS, VERIFIED
'------------------------------------------------------------------------------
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
' UPDATED
'   2026-09-05
'------------------------------------------------------------------------------

    On Error GoTo Failed
    ErrorNumber = 0
    ErrorDescription = VBA.vbNullString

    Excel.Application.EnableEvents = DesiredValue
    If Excel.Application.EnableEvents <> DesiredValue Then
        ErrorNumber = vbObjectError + 2722
        ErrorDescription = "Application.EnableEvents did not restore to the caller state"
        Exit Function
    End If

    M_Lifecycle_TryRestoreEnableEvents = True
    Exit Function

Failed:
    ErrorNumber = Err.Number
    ErrorDescription = Err.Description
    Err.Clear
    M_Lifecycle_TryRestoreEnableEvents = False

End Function

Private Function M_Lifecycle_TryReleaseLease( _
    ByRef ErrorNumber As Long, _
    ByRef ErrorDescription As String) As Boolean

'
'------------------------------------------------------------------------------
'                     RELEASE THE PROVIDER LEASE, VERIFIED
'------------------------------------------------------------------------------
' PURPOSE
'   Releases the provider lease only when its deletion can be verified, and
'   retains the local ownership token whenever it cannot
'
' WHY THIS EXISTS
'   This is the defect #50 was filed for. Release cleared the local token whether
'   or not the lease bar was actually deleted, so a failed teardown surrendered
'   the proof of ownership while the lease survived. No project could then
'   release it, and every guarded entry point refused
'
' INPUTS
'   ErrorNumber, ErrorDescription
'     Receive the failure when release cannot be verified
'
' RETURNS
'   True only when the lease is verified free, was already free, or this project
'   never held it
'
' BEHAVIOR
'   Treats a missing local token and an already-free lease as released. Refuses
'   when the current owner no longer matches the retained token. Otherwise
'   deletes the bar and re-reads the owner, clearing the local token only once
'   the lease reads as free
'
' ERROR POLICY
'   Never raises outward
'
' DEPENDENCIES
'   M_Lease_ReadOwner
'   M_Lease_GetBar
'   mDP_RuntimeOwnerId
'
' NOTES
'   The ambiguous-owner refusal matters as much as the verification. A lease
'   whose owner token has changed belongs to someone else, and deleting it would
'   be the same class of defect as deleting an unowned grid-icon shape
'
'   Every failure path leaves mDP_RuntimeOwnerId intact, so a later retry still
'   has the proof it needs
' UPDATED
'   2026-09-05
'------------------------------------------------------------------------------

    Dim CurrentOwner As String
    Dim LeaseBar As Object
    Dim FaultErrNumber As Long
    Dim FaultErrDescription As String

    On Error GoTo Failed
    ErrorNumber = 0
    ErrorDescription = VBA.vbNullString

    If VBA.LenB(mDP_RuntimeOwnerId) = 0 Then
        M_Lifecycle_TryReleaseLease = True
        Exit Function
    End If

    CurrentOwner = M_Lease_ReadOwner()
    If VBA.LenB(CurrentOwner) = 0 Then
        mDP_RuntimeOwnerId = VBA.vbNullString
        M_Lifecycle_TryReleaseLease = True
        Exit Function
    End If

    If VBA.StrComp(CurrentOwner, mDP_RuntimeOwnerId, vbBinaryCompare) <> 0 Then
        ErrorNumber = vbObjectError + 2717
        ErrorDescription = "Provider lease owner is ambiguous or no longer matches the retained local token"
        Exit Function
    End If

    If M_Lifecycle_TryConsumeFault("Lease.Delete", FaultErrNumber, FaultErrDescription) Then
        ErrorNumber = FaultErrNumber
        ErrorDescription = FaultErrDescription
        Exit Function
    End If

    Set LeaseBar = M_Lease_GetBar()
    If LeaseBar Is Nothing Then
        CurrentOwner = M_Lease_ReadOwner()
        If VBA.LenB(CurrentOwner) = 0 Then
            mDP_RuntimeOwnerId = VBA.vbNullString
            M_Lifecycle_TryReleaseLease = True
        Else
            ErrorNumber = vbObjectError + 2718
            ErrorDescription = "Provider lease could not be resolved for verified deletion"
        End If
        Exit Function
    End If

    LeaseBar.Delete
    Set LeaseBar = Nothing

    CurrentOwner = M_Lease_ReadOwner()
    If VBA.LenB(CurrentOwner) = 0 Then
        mDP_RuntimeOwnerId = VBA.vbNullString
        M_Lifecycle_TryReleaseLease = True
    Else
        ErrorNumber = vbObjectError + 2719
        ErrorDescription = "Provider lease deletion did not produce a verified free lease"
    End If
    Exit Function

Failed:
    ErrorNumber = Err.Number
    ErrorDescription = Err.Description
    Set LeaseBar = Nothing
    Err.Clear
    M_Lifecycle_TryReleaseLease = False

End Function

Private Function M_Lifecycle_Cleanup( _
    ByVal ReleaseLease As Boolean, _
    ByVal EntryPoint As String, _
    Optional ByVal RestoreApplicationEvents As Boolean = False, _
    Optional ByVal DesiredEnableEvents As Boolean = True) As Boolean

'
'------------------------------------------------------------------------------
'                       THE SHUTDOWN CLEANUP TRANSACTION
'------------------------------------------------------------------------------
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
' UPDATED
'   2026-09-05
'------------------------------------------------------------------------------

    Dim StepSucceeded As Boolean
    Dim StepErrNumber As Long
    Dim StepErrDescription As String
    Dim CriticalClean As Boolean

    mDP_LifecycleLastTrace = VBA.vbNullString
    mDP_LifecycleLastCleanupDetail = VBA.vbNullString
    mDP_LifecycleLastCriticalClean = False
    mDP_LifecycleLastLeaseReleased = False
    mDP_LifecycleLastCleanupAttempted = True
    mDP_LifecycleLastCleanupFailureCount = 0
    CriticalClean = True

    StepErrNumber = 0
    StepErrDescription = VBA.vbNullString
    If M_Lifecycle_TryConsumeFault("Cleanup.Manager", StepErrNumber, StepErrDescription) Then
        StepSucceeded = False
    Else
        StepSucceeded = M_Lifecycle_TryReleaseManager(StepErrNumber, StepErrDescription)
    End If
    M_Lifecycle_RecordCleanupStep "Manager", StepSucceeded, StepErrNumber, StepErrDescription
    CriticalClean = CriticalClean And StepSucceeded

    StepErrNumber = 0
    StepErrDescription = VBA.vbNullString
    If M_Lifecycle_TryConsumeFault("Cleanup.Timer", StepErrNumber, StepErrDescription) Then
        StepSucceeded = False
    Else
        StepSucceeded = M_Timer_TryStop(StepErrNumber, StepErrDescription)
    End If
    M_Lifecycle_RecordCleanupStep "Timer", StepSucceeded, StepErrNumber, StepErrDescription
    CriticalClean = CriticalClean And StepSucceeded

    StepErrNumber = 0
    StepErrDescription = VBA.vbNullString
    If M_Lifecycle_TryConsumeFault("Cleanup.Form", StepErrNumber, StepErrDescription) Then
        StepSucceeded = False
    Else
        StepSucceeded = M_Lifecycle_TryClosePickerForm(StepErrNumber, StepErrDescription)
    End If
    M_Lifecycle_RecordCleanupStep "Form", StepSucceeded, StepErrNumber, StepErrDescription
    CriticalClean = CriticalClean And StepSucceeded

    StepErrNumber = 0
    StepErrDescription = VBA.vbNullString
    If M_Lifecycle_TryConsumeFault("Cleanup.Grid", StepErrNumber, StepErrDescription) Then
        StepSucceeded = False
    Else
        StepSucceeded = M_GridIcon_TryPurgeAll(StepErrNumber, StepErrDescription)
    End If
    M_Lifecycle_RecordCleanupStep "Grid", StepSucceeded, StepErrNumber, StepErrDescription
    CriticalClean = CriticalClean And StepSucceeded

    StepErrNumber = 0
    StepErrDescription = VBA.vbNullString
    If M_Lifecycle_TryConsumeFault("Cleanup.ContextMenu", StepErrNumber, StepErrDescription) Then
        StepSucceeded = False
    Else
        StepSucceeded = M_ContextMenu_TryRemove(StepErrNumber, StepErrDescription)
    End If
    M_Lifecycle_RecordCleanupStep "ContextMenu", StepSucceeded, StepErrNumber, StepErrDescription
    CriticalClean = CriticalClean And StepSucceeded

    StepErrNumber = 0
    StepErrDescription = VBA.vbNullString
    If M_Lifecycle_TryConsumeFault("Cleanup.Keyboard", StepErrNumber, StepErrDescription) Then
        StepSucceeded = False
    Else
        StepSucceeded = M_KeyboardShortcut_TryRemove(StepErrNumber, StepErrDescription)
    End If
    M_Lifecycle_RecordCleanupStep "Keyboard", StepSucceeded, StepErrNumber, StepErrDescription
    CriticalClean = CriticalClean And StepSucceeded

    On Error Resume Next
    Err.Clear
    M_GetQualifiedMacroName_ClearCache
    StepErrNumber = Err.Number
    StepErrDescription = Err.Description
    Err.Clear
    On Error GoTo 0
    StepSucceeded = (StepErrNumber = 0)
    M_Lifecycle_RecordCleanupStep "CallbackCache", StepSucceeded, StepErrNumber, StepErrDescription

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

    mDP_LifecycleLastCriticalClean = CriticalClean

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

    M_Lifecycle_Cleanup = CriticalClean
    If ReleaseLease Then M_Lifecycle_Cleanup = (CriticalClean And mDP_LifecycleLastLeaseReleased)

    If Not M_Lifecycle_Cleanup Then
        Debug.Print EntryPoint & " | Incomplete cleanup | " & _
            mDP_LifecycleLastTrace & " | " & mDP_LifecycleLastCleanupDetail
    End If

End Function

Public Sub M_Lease_Release()

'
'------------------------------------------------------------------------------
'                          RELEASE THE PROVIDER LEASE
'------------------------------------------------------------------------------
' PURPOSE
'   Supported wrapper that attempts to release the provider lease
'
' WHY THIS EXISTS
'   The lease release is part of the shutdown transaction, but the operation is
'   also reachable on its own. This keeps the supported name while delegating the
'   verified release to the transaction helper
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Delegates to M_Lifecycle_TryReleaseLease and writes a diagnostic when the
'   lease is retained rather than released
'
' ERROR POLICY
'   Never raises outward
'
' DEPENDENCIES
'   M_Lifecycle_TryReleaseLease
'
' NOTES
'   Retention is not failure. A lease that could not be verifiably deleted is
'   deliberately kept, along with the local ownership token, so a later retry
'   still has the proof it needs. Before #50 this cleared the token regardless,
'   which stranded the lease beyond any project's reach
'
'   The outcome is observable through M_Lifecycle_Test_HasLocalOwnerToken rather
'   than from this routine, which reports nothing to its caller
' UPDATED
'   2026-09-05
'------------------------------------------------------------------------------

    Dim ErrorNumber As Long
    Dim ErrorDescription As String

    If Not M_Lifecycle_TryReleaseLease(ErrorNumber, ErrorDescription) Then
        Debug.Print "M_Lease_Release | Retained | Error=" & _
            VBA.CStr(ErrorNumber) & " | " & ErrorDescription
    End If

End Sub

Public Sub DP_Start_Impl()

'
'------------------------------------------------------------------------------
'                               START DATEPICKER
'------------------------------------------------------------------------------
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
'   As documented on M_DatePicker.DP_Start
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
' UPDATED
'   2026-11-21
'------------------------------------------------------------------------------

    Const PROC_NAME As String = "DP_Start"

    Dim HandlerStep As String
    Dim ErrorNumber As Long
    Dim ErrorDescription As String
    Dim ErrorSource As String
    Dim CallerEnableEvents As Boolean
    Dim HasCallerEnableEvents As Boolean
    Dim PreOwned As Boolean
    Dim AcquiredThisCall As Boolean

    On Error GoTo ErrorHandler
    M_Lifecycle_ResetObservation

    mDP_LifecycleLastOperation = PROC_NAME
    HandlerStep = "Capture caller event state"
    CallerEnableEvents = Excel.Application.EnableEvents
    HasCallerEnableEvents = True

    HandlerStep = "Classify existing provider lease"
    PreOwned = M_Lease_IsOwner()

    mDP_LifecycleLastLeaseWasAlreadyOwned = PreOwned
    HandlerStep = "Acquire provider lease"
    If Not M_Lease_EnsureAdmitted(PROC_NAME) Then GoTo CleanExit
    AcquiredThisCall = (Not PreOwned And M_Lease_IsOwner())

    mDP_LifecycleLastLeaseAcquiredThisCall = AcquiredThisCall
    HandlerStep = "After provider admission"
    M_Lifecycle_RaiseIfFault "Start.AfterAdmission"

    HandlerStep = "Ensure manager"
    M_Picker_EnsureManager
    M_Lifecycle_RaiseIfFault "Start.AfterManager"

    HandlerStep = "Synchronize right-click menu"
    M_ContextMenu_Update
    M_Lifecycle_RaiseIfFault "Start.AfterContextMenu"

    HandlerStep = "Synchronize keyboard shortcut"
    M_KeyboardShortcut_Update
    M_Lifecycle_RaiseIfFault "Start.AfterKeyboard"

    HandlerStep = "Pre-create hidden grid icon"
    M_GridIcon_PreCreateHidden
    M_Lifecycle_RaiseIfFault "Start.AfterGrid"

    HandlerStep = "Refresh current selection context"
    gDP_Manager.Handle_SelectionChange
    M_Lifecycle_RaiseIfFault "Start.AfterRefresh"

CleanExit:
    HandlerStep = "Restore caller event state"
    If HasCallerEnableEvents Then Excel.Application.EnableEvents = CallerEnableEvents
    mDP_LifecycleLastSucceeded = M_Lease_IsOwner()
    Exit Sub

ErrorHandler:
    ErrorNumber = Err.Number
    ErrorDescription = Err.Description
    ErrorSource = Err.Source
    M_Lifecycle_SetPrimaryFailure ErrorNumber, HandlerStep, ErrorDescription

    mDP_LifecycleLastSucceeded = False
    On Error Resume Next
    If AcquiredThisCall Then
        M_Lifecycle_Cleanup True, PROC_NAME & ".Rollback", _
            HasCallerEnableEvents, CallerEnableEvents
    ElseIf PreOwned Then
        mDP_LifecycleLastTrace = "PreOwnedRuntime=PRESERVED"
        mDP_LifecycleLastCriticalClean = True
        mDP_LifecycleLastLeaseReleased = False
    End If
    If Not AcquiredThisCall Then
        If HasCallerEnableEvents Then Excel.Application.EnableEvents = CallerEnableEvents
    End If
    Err.Clear
    On Error GoTo 0

    Err.Raise ErrorNumber, _
        PROC_NAME & " | Step=" & HandlerStep & " | Source=" & ErrorSource, _
        "DatePicker startup failed: " & ErrorDescription

End Sub

Public Sub DP_Show_Impl()

'
'------------------------------------------------------------------------------
'                           SHOW DATEPICKER
'------------------------------------------------------------------------------
' PURPOSE
'   Implements the supported entry point M_DatePicker.DP_Show
'
' WHY THIS EXISTS
'   The facade keeps the supported name and signature; the implementation
'   lives in this private module so internal code never calls the facade
'
' INPUTS
'   As documented on M_DatePicker.DP_Show
'
' RETURNS
'   As documented on M_DatePicker.DP_Show
'
' BEHAVIOR
'   As documented on M_DatePicker.DP_Show
'
' ERROR POLICY
'   As documented on M_DatePicker.DP_Show. PROC_NAME keeps the supported name, so the
'   error source a caller sees is unchanged
'
' DEPENDENCIES
'   M_Lease_EnsureAdmitted
'   M_Picker_EnsureManager
'   M_FormBridge_TryReuseLoadedPickerFromActiveCell
'   M_FormBridge_GetLoadedForm
'   M_Timer_ApplyClockMode
'   M_Window_MoveFormToMouse
'   UF_DatePicker
'
' NOTES
'   Internal code calls this procedure, never the facade wrapper
'
' UPDATED
'   2026-11-21
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME                 As String = "DP_Show"    'Current procedure name

    Const FORM_MOUSE_OFFSET_XPX     As Long = 10             'Mouse-position X offset in pixels
    Const FORM_MOUSE_OFFSET_YPX     As Long = 0              'Mouse-position Y offset in pixels
    Const FORM_CENTER_ON_MOUSE      As Boolean = False       'True to center form on mouse

    Dim CellValue                   As Variant               'ActiveCell value snapshot
    Dim InitialDate                 As Date                  'Resolved initial display date
    Dim HasCellDate                 As Boolean               'True when ActiveCell contains a usable date
    Dim HasActiveCellValue          As Boolean               'True when ActiveCell value was read successfully
    Dim LoadedForm                  As Object                'Loaded DatePicker form instance
    Dim StepName                    As String                'Current diagnostic step
    Dim ErrorNumber                 As Long                  'Captured error number
    Dim ErrorSource                 As String                'Captured error source
    Dim ErrorDescription            As String                'Captured error description

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Enable controlled error handling
        On Error GoTo ErrorHandler
    'Track the current step
        StepName = "Admit this provider"

'------------------------------------------------------------------------------
' ADMIT THIS PROVIDER
'------------------------------------------------------------------------------
    'This is the shared admission boundary for every interactive open path.
    'DP_Click, DP_OpenForActiveCell and Ribbon_ShowPicker all delegate here, so
    'admitting once refuses once and reports once. Nothing above this point has
    'touched the manager, the form or any application-wide registration
        If Not M_Lease_EnsureAdmitted(PROC_NAME) Then
            Exit Sub
        End If

'------------------------------------------------------------------------------
' ENSURE DATEPICKER INFRASTRUCTURE
'------------------------------------------------------------------------------
    'Track the current step
        StepName = "Ensure manager"
    'Ensure DatePicker settings and manager infrastructure are available
        M_Picker_EnsureManager

'------------------------------------------------------------------------------
' REUSE EXISTING VISIBLE FORM
'------------------------------------------------------------------------------
    'Reuse the already-visible DatePicker form when possible
        If M_FormBridge_TryReuseLoadedPickerFromActiveCell( _
            FORM_MOUSE_OFFSET_XPX, _
            FORM_MOUSE_OFFSET_YPX, _
            FORM_CENTER_ON_MOUSE) Then
            'Exit because the visible picker was refreshed instead of rebuilt
                Exit Sub
        End If
    'Default the initial date to today
        InitialDate = VBA.Date
    'Default selected-date availability to False
        HasCellDate = False
    'Default ActiveCell value availability to False
        HasActiveCellValue = False

'------------------------------------------------------------------------------
' READ ACTIVE CELL VALUE
'------------------------------------------------------------------------------
    'Track the current step
        StepName = "Read ActiveCell value"
    'Suppress ActiveCell access errors
        On Error Resume Next
    'Read ActiveCell value safely
        CellValue = Excel.Application.ActiveCell.Value
    'Store whether ActiveCell value was read successfully
        HasActiveCellValue = (Err.Number = 0)
    'Clear any suppressed ActiveCell access error
        Err.Clear
    'Restore controlled error handling
        On Error GoTo ErrorHandler

'------------------------------------------------------------------------------
' RESOLVE INITIAL DATE FROM ACTIVE CELL
'------------------------------------------------------------------------------
    'Track the current step
        StepName = "Resolve initial date"
    'Use ActiveCell only when a value was read successfully
        If HasActiveCellValue Then
            'Ignore Excel error values
                If Not VBA.IsError(CellValue) Then
                    'Evaluate only date-like values
                        If VBA.IsDate(CellValue) Then
                            'Suppress conversion errors for unusual date-like values
                                On Error Resume Next
                            'Resolve the ActiveCell date without time
                                InitialDate = VBA.DateValue(VBA.CDate(CellValue))
                            'Store whether the conversion succeeded
                                HasCellDate = (Err.Number = 0)
                            'Clear any suppressed conversion error
                                Err.Clear
                            'Restore controlled error handling
                                On Error GoTo ErrorHandler
                        End If
                End If
        End If
    'Restore the default initial date when no valid ActiveCell date was resolved
        If Not HasCellDate Then InitialDate = VBA.Date

'------------------------------------------------------------------------------
' RESOLVE EXISTING FORM INSTANCE
'------------------------------------------------------------------------------
    'Track the current step
        StepName = "Resolve existing DatePicker form"
    'Resolve an already-loaded DatePicker form without forcing default-instance creation
        Set LoadedForm = M_FormBridge_GetLoadedForm(DP_FORM_NAME)

'------------------------------------------------------------------------------
' STORE FORM BRIDGE STATE
'------------------------------------------------------------------------------
    'Track the current step
        StepName = "Store bridge state"
    'Store the initial date for the next refresh or form instance
        gDP_InitialDate = InitialDate
    'Mark the initial date as available
        gDP_HasInitialDate = True
    'Store selected-date state when ActiveCell contains a valid date
        If HasCellDate Then
            gDP_SelectedDate = InitialDate
            gDP_HasSelectedDate = True
        Else
            gDP_SelectedDate = 0
            gDP_HasSelectedDate = False
        End If

'------------------------------------------------------------------------------
' LOAD FORM ONLY WHEN NEEDED
'------------------------------------------------------------------------------
    'Load the DatePicker form only when no reusable instance exists
        If LoadedForm Is Nothing Then
            'Track the current step
                StepName = "Load UF_DatePicker"
            'Load the DatePicker form while it is still hidden
                Load UF_DatePicker
            'Track the current step
                StepName = "Resolve loaded DatePicker form"
            'Resolve the loaded DatePicker form instance
                Set LoadedForm = M_FormBridge_GetLoadedForm(DP_FORM_NAME)
            'Fallback to the default instance if the bridge did not resolve it
                If LoadedForm Is Nothing Then Set LoadedForm = UF_DatePicker
            'Reject unresolved DatePicker form instance
                If LoadedForm Is Nothing Then
                    Err.Raise vbObjectError + 513, PROC_NAME, _
                        "Unable to resolve loaded DatePicker form instance"
                End If
        Else
            'Track the current step
                StepName = "Refresh reused DatePicker form"
            'Refresh the already-loaded form from the current ActiveCell context
                LoadedForm.UF_DP_RefreshFromExternalSelection InitialDate, HasCellDate
        End If

'------------------------------------------------------------------------------
' SHOW FORM
'------------------------------------------------------------------------------
    'Track the current step
        StepName = "Show modeless form"
    'Show the loaded DatePicker form modelessly
        LoadedForm.Show vbModeless

'------------------------------------------------------------------------------
' APPLY CLOCK MODE
'------------------------------------------------------------------------------
    'Apply the configured clock mode after the form is loaded and visible
        M_Timer_ApplyClockMode

'------------------------------------------------------------------------------
' FINAL POSITION CORRECTION
'------------------------------------------------------------------------------
    'Track the current step
        StepName = "Final position correction"
    'Suppress best-effort post-show positioning errors
        On Error Resume Next
    'Apply one final position correction after the native UserForm window is visible
        M_Window_MoveFormToMouse _
            LoadedForm, _
            FORM_MOUSE_OFFSET_XPX, _
            FORM_MOUSE_OFFSET_YPX, _
            FORM_CENTER_ON_MOUSE
    'Clear any suppressed positioning error
        Err.Clear
    'Restore controlled error handling
        On Error GoTo ErrorHandler

'------------------------------------------------------------------------------
' EXIT PROCEDURE
'------------------------------------------------------------------------------
    'Exit before the error handler
        Exit Sub

'------------------------------------------------------------------------------
' ERROR HANDLER
'------------------------------------------------------------------------------
ErrorHandler:
    'Capture the error number
        ErrorNumber = Err.Number
    'Capture the error source
        ErrorSource = Err.Source
    'Capture the error description
        ErrorDescription = Err.Description
    'Write a detailed diagnostic before re-raising
        Debug.Print PROC_NAME & _
            " | Step=" & StepName & _
            " | Error=" & VBA.CStr(ErrorNumber) & _
            " | Source=" & ErrorSource & _
            " | " & ErrorDescription
    'Raise a descriptive error to the caller
        Err.Raise ErrorNumber, PROC_NAME, _
            "DatePicker show failed" & _
            " | Step=" & StepName & _
            " | Source=" & ErrorSource & _
            " | Error=" & VBA.CStr(ErrorNumber) & _
            " | " & ErrorDescription

End Sub

Public Sub DP_Click_Impl()

'
'------------------------------------------------------------------------------
'                       DATEPICKER CLICK ENTRY POINT
'------------------------------------------------------------------------------
' PURPOSE
'   Implements the supported entry point M_DatePicker.DP_Click
'
' WHY THIS EXISTS
'   The facade keeps the supported name and signature; the implementation
'   lives in this private module so internal code never calls the facade
'
' INPUTS
'   As documented on M_DatePicker.DP_Click
'
' RETURNS
'   As documented on M_DatePicker.DP_Click
'
' BEHAVIOR
'   As documented on M_DatePicker.DP_Click
'
' ERROR POLICY
'   As documented on M_DatePicker.DP_Click. PROC_NAME keeps the supported name, so the
'   error source a caller sees is unchanged
'
' DEPENDENCIES
'   DP_OpenForActiveCell
'
' NOTES
'   Internal code calls this procedure, never the facade wrapper
'
' UPDATED
'   2026-11-21
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME     As String = "DP_Click"

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Enable controlled error handling
        On Error GoTo ErrorHandler

'------------------------------------------------------------------------------
' OPEN DATEPICKER
'------------------------------------------------------------------------------
    'Open the DatePicker for the current ActiveCell
        DP_OpenForActiveCell_Impl

'------------------------------------------------------------------------------
' EXIT PROCEDURE
'------------------------------------------------------------------------------
    'Exit before the error handler
        Exit Sub

'------------------------------------------------------------------------------
' ERROR HANDLER
'------------------------------------------------------------------------------
ErrorHandler:
    'Raise a descriptive error to the caller
        Err.Raise Err.Number, PROC_NAME, "DatePicker click entry point failed: " _
            & Err.Description

End Sub

Public Sub DP_OpenForActiveCell_Impl()

'
'------------------------------------------------------------------------------
'                       OPEN DATEPICKER FOR ACTIVE CELL
'------------------------------------------------------------------------------
' PURPOSE
'   Implements the supported entry point M_DatePicker.DP_OpenForActiveCell
'
' WHY THIS EXISTS
'   The facade keeps the supported name and signature; the implementation
'   lives in this private module so internal code never calls the facade
'
' INPUTS
'   As documented on M_DatePicker.DP_OpenForActiveCell
'
' RETURNS
'   As documented on M_DatePicker.DP_OpenForActiveCell
'
' BEHAVIOR
'   As documented on M_DatePicker.DP_OpenForActiveCell
'
' ERROR POLICY
'   As documented on M_DatePicker.DP_OpenForActiveCell. PROC_NAME keeps the supported name, so the
'   error source a caller sees is unchanged
'
' DEPENDENCIES
'   DP_Show
'
' NOTES
'   Internal code calls this procedure, never the facade wrapper
'
' UPDATED
'   2026-11-21
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME     As String = "DP_OpenForActiveCell"

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Enable controlled error handling
        On Error GoTo ErrorHandler

'------------------------------------------------------------------------------
' OPEN PICKER
'------------------------------------------------------------------------------
    'Show the DatePicker for the current ActiveCell
        DP_Show_Impl

'------------------------------------------------------------------------------
' EXIT PROCEDURE
'------------------------------------------------------------------------------
    'Exit before the error handler
        Exit Sub

'------------------------------------------------------------------------------
' ERROR HANDLER
'------------------------------------------------------------------------------
ErrorHandler:
    'Raise a descriptive error to the caller
        Err.Raise Err.Number, PROC_NAME, _
            "DatePicker open-for-active-cell failed: " & Err.Description

End Sub

Public Sub DP_RepairRuntime_Impl()

'
'------------------------------------------------------------------------------
'                          REPAIR DATEPICKER RUNTIME
'------------------------------------------------------------------------------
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
'   As documented on M_DatePicker.DP_RepairRuntime
'
' BEHAVIOR
'   As documented on M_DatePicker.DP_RepairRuntime
'
' ERROR POLICY
'   As documented on M_DatePicker.DP_RepairRuntime. PROC_NAME keeps the supported name, so the
'   error source a caller sees is unchanged
'
' DEPENDENCIES
'   M_Lifecycle_Cleanup
'   M_Picker_EnsureManager
'
' NOTES
'   Internal code calls this procedure, never the facade wrapper
'
' UPDATED
'   2026-11-21
'------------------------------------------------------------------------------

    Const PROC_NAME As String = "DP_RepairRuntime"

    Dim HandlerStep As String
    Dim ErrorNumber As Long
    Dim ErrorDescription As String
    Dim ErrorSource As String

    On Error GoTo ErrorHandler
    M_Lifecycle_ResetObservation

    mDP_LifecycleLastOperation = PROC_NAME
    mDP_LifecycleLastLeaseWasAlreadyOwned = M_Lease_IsOwner()
    mDP_LifecycleLastLeaseAcquiredThisCall = False
    HandlerStep = "Verify provider ownership"
    If Not M_Lease_IsOwner() Then
        M_Lease_ReportRefusal PROC_NAME
        Exit Sub
    End If

    HandlerStep = "Re-enable Excel events"
    Excel.Application.EnableEvents = True

    HandlerStep = "Clean existing runtime"
    If Not M_Lifecycle_Cleanup(False, PROC_NAME & ".Prepare") Then
        Err.Raise vbObjectError + 2721, PROC_NAME, _
            "DatePicker runtime repair refused to rebuild over incomplete cleanup: " & _
            mDP_LifecycleLastCleanupDetail
    End If

    HandlerStep = "Recreate manager"
    M_Picker_EnsureManager
    M_Lifecycle_RaiseIfFault "Repair.AfterManager"

    HandlerStep = "Synchronize right-click menu"
    M_ContextMenu_Update
    M_Lifecycle_RaiseIfFault "Repair.AfterContextMenu"

    HandlerStep = "Synchronize keyboard shortcut"
    M_KeyboardShortcut_Update
    M_Lifecycle_RaiseIfFault "Repair.AfterKeyboard"

    HandlerStep = "Refresh current selection context"
    If Not gDP_Manager Is Nothing Then gDP_Manager.Handle_SelectionChange
    M_Lifecycle_RaiseIfFault "Repair.AfterRefresh"


    mDP_LifecycleLastSucceeded = True
    Exit Sub

ErrorHandler:
    ErrorNumber = Err.Number
    ErrorDescription = Err.Description
    ErrorSource = Err.Source
    M_Lifecycle_SetPrimaryFailure ErrorNumber, HandlerStep, ErrorDescription

    mDP_LifecycleLastSucceeded = False
    On Error Resume Next
    If M_Lease_IsOwner() Then
        If VBA.StrComp(HandlerStep, "Clean existing runtime", vbBinaryCompare) <> 0 Then
            M_Lifecycle_Cleanup False, PROC_NAME & ".Rollback"
        End If
    End If
    Excel.Application.EnableEvents = True
    Err.Clear
    On Error GoTo 0

    Err.Raise ErrorNumber, _
        PROC_NAME & " | Step=" & HandlerStep & " | Source=" & ErrorSource, _
        "DatePicker runtime repair failed: " & ErrorDescription

End Sub

Public Sub DP_Close_Impl()

'
'------------------------------------------------------------------------------
'                           CLOSE DATEPICKER
'------------------------------------------------------------------------------
' PURPOSE
'   Implements the supported entry point M_DatePicker.DP_Close
'
' WHY THIS EXISTS
'   The facade keeps the supported name and signature; the implementation
'   lives in this private module so internal code never calls the facade
'
' INPUTS
'   As documented on M_DatePicker.DP_Close
'
' RETURNS
'   As documented on M_DatePicker.DP_Close
'
' BEHAVIOR
'   As documented on M_DatePicker.DP_Close
'
' ERROR POLICY
'   As documented on M_DatePicker.DP_Close. PROC_NAME keeps the supported name, so the
'   error source a caller sees is unchanged
'
' DEPENDENCIES
'   M_Timer_Stop
'   M_FormBridge_GetLoadedForm
'   DP_FORM_NAME
'
' NOTES
'   Internal code calls this procedure, never the facade wrapper
'
' UPDATED
'   2026-11-21
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim LoadedForm      As Object        'Loaded DatePicker form instance

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Suppress cleanup errors
        On Error Resume Next

'------------------------------------------------------------------------------
' STOP TIMER
'------------------------------------------------------------------------------
    'Stop any active live clock timer
        M_Timer_Stop

'------------------------------------------------------------------------------
' UNLOAD FORM
'------------------------------------------------------------------------------
    'Retrieve the loaded DatePicker form instance without forcing default-instance creation
        Set LoadedForm = M_FormBridge_GetLoadedForm(DP_FORM_NAME)
    'Hide and unload the loaded form when present
        If Not LoadedForm Is Nothing Then
            'Hide the form before unloading to reduce visible teardown artifacts
                LoadedForm.Visible = False
            'Unload the loaded form instance
                Unload LoadedForm
        End If

'------------------------------------------------------------------------------
' CLEAR TRANSIENT BRIDGE STATE
'------------------------------------------------------------------------------
    'Clear the initial-date bridge value
        gDP_InitialDate = 0
    'Clear initial-date bridge availability
        gDP_HasInitialDate = False

'------------------------------------------------------------------------------
' RELEASE LOCAL REFERENCES
'------------------------------------------------------------------------------
    'Release the local loaded-form reference
        Set LoadedForm = Nothing

'------------------------------------------------------------------------------
' EXIT
'------------------------------------------------------------------------------
    'Clear any suppressed cleanup error
        Err.Clear
    'Restore normal error handling
        On Error GoTo 0

End Sub

Public Sub DP_Hide_Impl()

'
'------------------------------------------------------------------------------
'                           HIDE DATEPICKER
'------------------------------------------------------------------------------
' PURPOSE
'   Implements the supported entry point M_DatePicker.DP_Hide
'
' WHY THIS EXISTS
'   The facade keeps the supported name and signature; the implementation
'   lives in this private module so internal code never calls the facade
'
' INPUTS
'   As documented on M_DatePicker.DP_Hide
'
' RETURNS
'   As documented on M_DatePicker.DP_Hide
'
' BEHAVIOR
'   As documented on M_DatePicker.DP_Hide
'
' ERROR POLICY
'   As documented on M_DatePicker.DP_Hide. PROC_NAME keeps the supported name, so the
'   error source a caller sees is unchanged
'
' DEPENDENCIES
'   M_Timer_Stop
'   M_FormBridge_GetLoadedForm
'   DP_FORM_NAME
'
' NOTES
'   Internal code calls this procedure, never the facade wrapper
'
' UPDATED
'   2026-11-21
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim LoadedForm      As Object        'Loaded DatePicker form instance

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Suppress hide errors
        On Error Resume Next

'------------------------------------------------------------------------------
' STOP TIMER
'------------------------------------------------------------------------------
    'Stop live-clock timer while the form is hidden
        M_Timer_Stop

'------------------------------------------------------------------------------
' HIDE FORM
'------------------------------------------------------------------------------
    'Retrieve the loaded DatePicker form instance
        Set LoadedForm = M_FormBridge_GetLoadedForm(DP_FORM_NAME)
    'Hide the form when it is loaded
        If Not LoadedForm Is Nothing Then LoadedForm.Hide

'------------------------------------------------------------------------------
' RELEASE REFERENCES
'------------------------------------------------------------------------------
    'Release the local loaded-form reference
        Set LoadedForm = Nothing

'------------------------------------------------------------------------------
' EXIT
'------------------------------------------------------------------------------
    'Clear any suppressed hide error
        Err.Clear
    'Restore normal error handling
        On Error GoTo 0

End Sub

Public Sub DP_Stop_Impl()

'
'------------------------------------------------------------------------------
'                               STOP DATEPICKER
'------------------------------------------------------------------------------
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
'   As documented on M_DatePicker.DP_Stop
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
' UPDATED
'   2026-11-21
'------------------------------------------------------------------------------

    Dim CallerEnableEvents As Boolean
    Dim HasCallerEnableEvents As Boolean
    Dim OwnedOnEntry As Boolean

    On Error Resume Next
    M_Lifecycle_ResetObservation
    mDP_LifecycleLastOperation = "DP_Stop"

    CallerEnableEvents = Excel.Application.EnableEvents
    HasCallerEnableEvents = (Err.Number = 0)
    Err.Clear

    OwnedOnEntry = M_Lease_IsOwner()
    mDP_LifecycleLastLeaseWasAlreadyOwned = OwnedOnEntry
    mDP_LifecycleLastLeaseAcquiredThisCall = False
    If Not OwnedOnEntry Then
        OwnedOnEntry = M_Lease_TryReclaimVanished("DP_Stop")
        mDP_LifecycleLastLeaseAcquiredThisCall = OwnedOnEntry
    End If

    If Not OwnedOnEntry Then
        Debug.Print "DP_Stop | Skipped | This copy cannot prove runtime ownership, " & _
            "so it touches nothing"
        mDP_LifecycleLastSucceeded = False
        GoTo CleanExit
    End If

    mDP_LifecycleLastSucceeded = M_Lifecycle_Cleanup( _
        True, "DP_Stop", HasCallerEnableEvents, CallerEnableEvents)

CleanExit:
    Err.Clear
    On Error GoTo 0

End Sub

Public Function M_FormBridge_ConsumeInitialDate(ByRef InitialDate As Date) As Boolean

'
'------------------------------------------------------------------------------
'                         CONSUME FORM INITIAL DATE
'------------------------------------------------------------------------------
' PURPOSE
'   Supplies the initial date to UF_DatePicker during initialization
'
' WHY THIS EXISTS
'   DP_Show resolves the initial date from ActiveCell before the form is shown.
'   UF_DatePicker then consumes that value during UserForm_Initialize
'
' INPUTS
'   InitialDate
'     Output date consumed by UF_DatePicker
'
' RETURNS
'   True if an initial date was available; otherwise False
'
' BEHAVIOR
'   Returns the pending initial date once and clears the availability flag
'
' ERROR POLICY
'   Does not raise errors directly
'
' DEPENDENCIES
'   gDP_InitialDate
'   gDP_HasInitialDate
'
' NOTES
'   This routine is intentionally consumed once per form initialization
'
' UPDATED
'   2026-04-28
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' RETURN INITIAL DATE
'------------------------------------------------------------------------------
    'Return the pending initial date if available
        If gDP_HasInitialDate Then
            InitialDate = gDP_InitialDate
            M_FormBridge_ConsumeInitialDate = True
        Else
            InitialDate = VBA.Date
            M_FormBridge_ConsumeInitialDate = False
        End If

'------------------------------------------------------------------------------
' CLEAR INITIAL DATE FLAG
'------------------------------------------------------------------------------
    'Clear the bridge flag after consumption
        gDP_HasInitialDate = False

End Function

Public Sub M_Picker_SelectDate( _
    ByVal SelectedDate As Date, _
    Optional ByVal NoTableGrow As Boolean = True)
'
'------------------------------------------------------------------------------
'                                 SELECT DATE
'------------------------------------------------------------------------------
' PURPOSE
'   Stores the selected DatePicker date, writes it to the current Excel target,
'   and applies the configured DatePicker lifecycle behavior
'
' WHY THIS EXISTS
'   Day-label click handling in UF_DatePicker should delegate write-back to the
'   companion module so single-cell, multi-cell, and table-column write-back
'   behavior remains centralized
'
'   The selected-date state should represent a date that was successfully written
'   to Excel, not merely a date that was clicked in the UI
'
' INPUTS
'   SelectedDate
'     Date selected by the user
'
'   NoTableGrow
'     True to prevent single table-cell selections from expanding to the full
'     table column
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Ensures settings are loaded, captures the previous transient selection state,
'   normalizes the selected date to a date-only value, writes it to the
'   current Excel target by passing it to M_WriteBack_Apply, stores the selected-date state
'   only after successful write-back, and then closes or refreshes the picker
'   according to gDP_CloseAfterSelection
'
' ERROR POLICY
'   Raises a descriptive runtime error if the selected date is invalid, if
'   settings cannot be loaded, or if write-back fails
'
'   Restores the previous selected-date state if write-back fails
'
'   Post-write-back form close / refresh is best-effort so a successful Excel
'   write-back is not converted into a user-facing error by a visual refresh
'   issue
'
' DEPENDENCIES
'   M_Settings_EnsureLoaded
'   M_WriteBack_Apply
'   M_WriteBack_ReportShortfall
'   DP_Close
'   M_FormBridge_AfterSuccessfulSelection
'
' NOTES
'   Calendar day selection is intentionally date-only
'
'   SelectedDate is normalized once and the normalized value is reused for
'   write-back, selected-state storage, and optional open-form refresh
'
'   This is an interactive entry point, so it reports a partial write once, after
'   the whole operation. The write engine collects the facts and displays nothing
'
' UPDATED
'   2026-12-04
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME         As String = "M_Picker_SelectDate"

    Dim SelectedDateOnly    As Date             'Selected date without time
    Dim WriteResult         As DP_WriteResult   'Structured write-back outcome
    Dim OldSelectedDate     As Date             'Previous selected date
    Dim OldHasSelectedDate  As Boolean          'Previous selected-date availability
    Dim StateCaptured       As Boolean          'True when rollback state is available
    Dim ErrorNumber         As Long             'Captured runtime error number
    Dim ErrorDescription    As String           'Captured runtime error description

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Enable controlled error handling
        On Error GoTo ErrorHandler

'------------------------------------------------------------------------------
' LOAD SETTINGS
'------------------------------------------------------------------------------
    'Ensure DatePicker settings are available before lifecycle behavior is evaluated
        M_Settings_EnsureLoaded

'------------------------------------------------------------------------------
' CAPTURE PREVIOUS STATE
'------------------------------------------------------------------------------
    'Capture the previous selected date
        OldSelectedDate = gDP_SelectedDate
    'Capture previous selected-date availability
        OldHasSelectedDate = gDP_HasSelectedDate
    'Mark rollback state as available
        StateCaptured = True

'------------------------------------------------------------------------------
' NORMALIZE SELECTED DATE
'------------------------------------------------------------------------------
    'Normalize the selected date to a date-only value
        SelectedDateOnly = VBA.DateValue(SelectedDate)

'------------------------------------------------------------------------------
' VALIDATE SELECTED DATE
'------------------------------------------------------------------------------
    'Reject an empty date value
        If SelectedDateOnly = 0 Then
            Err.Raise vbObjectError + 513, PROC_NAME, "SelectedDate cannot be zero"
        End If

'------------------------------------------------------------------------------
' WRITE TO EXCEL
'------------------------------------------------------------------------------
    'Write the selected date to the current Excel target
        WriteResult = M_WriteBack_Apply(DP_WriteAction_DatePicker, SelectedDateOnly, NoTableGrow)

'------------------------------------------------------------------------------
' STORE SELECTED DATE AFTER SUCCESSFUL WRITE-BACK
'------------------------------------------------------------------------------
    'Store the selected date only when at least one cell actually received it.
    'Before #21 a zero-write raised out of the engine and never reached here, so
    'the guard preserves that contract now that a zero-write returns a complete
    'result instead of an exception
        If WriteResult.WrittenCount > 0 Then
            'Store the selected date
            gDP_SelectedDate = SelectedDateOnly
            'Mark the selected date as available
            gDP_HasSelectedDate = True
        End If

'------------------------------------------------------------------------------
' CLOSE OR REFRESH FORM
'------------------------------------------------------------------------------
    'Suppress post-write-back visual lifecycle errors
        On Error Resume Next
    'Close the DatePicker after successful selection when configured
        If gDP_CloseAfterSelection Then
            'Hide the DatePicker form
            DP_Hide_Impl
        Else
            'Refresh the open DatePicker form after successful selection
            M_FormBridge_AfterSuccessfulSelection SelectedDateOnly
        End If
    'Clear any suppressed visual lifecycle error
        Err.Clear
    'Restore controlled error handling
        On Error GoTo ErrorHandler

'------------------------------------------------------------------------------
' REPORT PARTIAL WRITE
'------------------------------------------------------------------------------
    'Report once for the whole operation when some cells were not written
        M_WriteBack_ReportShortfall WriteResult

'------------------------------------------------------------------------------
' EXIT PROCEDURE
'------------------------------------------------------------------------------
    'Exit before the error handler
        Exit Sub

'------------------------------------------------------------------------------
' ERROR HANDLER
'------------------------------------------------------------------------------
ErrorHandler:
    'Capture the original error number
        ErrorNumber = Err.Number
    'Capture the original error description
        ErrorDescription = Err.Description
    'Restore previous transient state when available
        If StateCaptured Then
            'Suppress rollback errors
            On Error Resume Next
            'Restore the previous selected date
            gDP_SelectedDate = OldSelectedDate
            'Restore previous selected-date availability
            gDP_HasSelectedDate = OldHasSelectedDate
            'Restore normal error handling
            On Error GoTo 0
        End If
    'Raise a descriptive error to the caller
        Err.Raise ErrorNumber, PROC_NAME, "DatePicker date selection failed: " & ErrorDescription

End Sub

Public Sub DP_Today_Impl()

'
'------------------------------------------------------------------------------
'                                 WRITE TODAY
'------------------------------------------------------------------------------
' PURPOSE
'   Implements the supported entry point M_DatePicker.DP_Today
'
' WHY THIS EXISTS
'   The facade keeps the supported name and signature; the implementation
'   lives in this private module so internal code never calls the facade
'
' INPUTS
'   As documented on M_DatePicker.DP_Today
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   As documented on M_DatePicker.DP_Today
'
' ERROR POLICY
'   As documented on M_DatePicker.DP_Today. PROC_NAME keeps the supported name, so the
'   error source a caller sees is unchanged
'
' DEPENDENCIES
'   M_Picker_SelectDate
'
' NOTES
'   Internal code calls this procedure, never the facade wrapper
'
' UPDATED
'   2026-11-21
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME     As String = "DP_Today"

    Dim TodayDate       As Date     'Current system date without time

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Enable controlled error handling
        On Error GoTo ErrorHandler

'------------------------------------------------------------------------------
' RESOLVE TODAY
'------------------------------------------------------------------------------
    'Store the current system date once for consistent write-back and refresh state
        TodayDate = VBA.Date

'------------------------------------------------------------------------------
' WRITE TODAY
'------------------------------------------------------------------------------
    'Delegate date-only write-back to the canonical DatePicker selection routine.
    'NoTableGrow is deliberately omitted so Today inherits the safe single-cell
    'default rather than opting into table-column expansion
        M_Picker_SelectDate TodayDate

'------------------------------------------------------------------------------
' EXIT PROCEDURE
'------------------------------------------------------------------------------
    'Exit before the error handler
        Exit Sub

'------------------------------------------------------------------------------
' ERROR HANDLER
'------------------------------------------------------------------------------
ErrorHandler:
    'Raise a descriptive error to the caller
        Err.Raise Err.Number, PROC_NAME, "DatePicker Today command failed: " & Err.Description

End Sub

Public Sub DP_Now_Impl()

'
'------------------------------------------------------------------------------
'                                  WRITE NOW
'------------------------------------------------------------------------------
' PURPOSE
'   Implements the supported entry point M_DatePicker.DP_Now
'
' WHY THIS EXISTS
'   The facade keeps the supported name and signature; the implementation
'   lives in this private module so internal code never calls the facade
'
' INPUTS
'   As documented on M_DatePicker.DP_Now
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   As documented on M_DatePicker.DP_Now
'
' ERROR POLICY
'   As documented on M_DatePicker.DP_Now. PROC_NAME keeps the supported name, so the
'   error source a caller sees is unchanged
'
' DEPENDENCIES
'   M_Settings_EnsureLoaded
'   M_WriteBack_Apply
'   M_WriteBack_ReportShortfall
'   DP_Close
'   M_FormBridge_AfterSuccessfulSelection
'
' NOTES
'   Internal code calls this procedure, never the facade wrapper
'
' UPDATED
'   2026-12-04
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME         As String = "DP_Now"

    Dim NowValue            As Date                 'Current system date-time
    Dim NowDate             As Date                 'Date-only part of current timestamp
    Dim WriteResult         As DP_WriteResult       'Structured write-back outcome
    Dim OldSelectedDate     As Date                 'Previous selected date
    Dim OldHasSelectedDate  As Boolean              'Previous selected-date availability
    Dim StateCaptured       As Boolean              'True when rollback state is available
    Dim ErrorNumber         As Long                 'Captured runtime error number
    Dim ErrorDescription    As String               'Captured runtime error description

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Enable controlled error handling
        On Error GoTo ErrorHandler

'------------------------------------------------------------------------------
' LOAD SETTINGS
'------------------------------------------------------------------------------
    'Ensure DatePicker settings are available before lifecycle behavior is evaluated
        M_Settings_EnsureLoaded

'------------------------------------------------------------------------------
' CAPTURE PREVIOUS STATE
'------------------------------------------------------------------------------
    'Capture the previous selected date
        OldSelectedDate = gDP_SelectedDate
    'Capture previous selected-date availability
        OldHasSelectedDate = gDP_HasSelectedDate
    'Mark rollback state as available
        StateCaptured = True

'------------------------------------------------------------------------------
' RESOLVE CURRENT TIMESTAMP
'------------------------------------------------------------------------------
    'Store the current system timestamp once for consistent write-back and refresh state
        NowValue = VBA.Now
    'Resolve the date-only part of the current timestamp
        NowDate = VBA.DateValue(NowValue)

'------------------------------------------------------------------------------
' WRITE TO EXCEL
'------------------------------------------------------------------------------
    'Write the date-time value to the current Excel target. NoTableGrow is
    'deliberately omitted so Now inherits the safe single-cell default rather
    'than opting into table-column expansion
        WriteResult = M_WriteBack_Apply(DP_WriteAction_DatePicker, NowValue)

'------------------------------------------------------------------------------
' STORE SELECTED DATE AFTER SUCCESSFUL WRITE-BACK
'------------------------------------------------------------------------------
    'Store the date only when at least one cell actually received it. Before #21
    'a zero-write raised out of the engine and never reached here, so the guard
    'preserves that contract now that a zero-write returns a complete result
        If WriteResult.WrittenCount > 0 Then
            'Store the date-only part as the active selected date
            gDP_SelectedDate = NowDate
            'Mark selected-date state as available
            gDP_HasSelectedDate = True
        End If

'------------------------------------------------------------------------------
' CLOSE OR REFRESH FORM
'------------------------------------------------------------------------------
    'Suppress post-write-back visual lifecycle errors
        On Error Resume Next
    'Close the DatePicker after successful write-back when configured
        If gDP_CloseAfterSelection Then
            'Hide the DatePicker form
            DP_Hide_Impl
        Else
            'Refresh the open DatePicker form using the date-only part
            M_FormBridge_AfterSuccessfulSelection NowDate
        End If
    'Clear any suppressed visual lifecycle error
        Err.Clear
    'Restore controlled error handling
        On Error GoTo ErrorHandler

'------------------------------------------------------------------------------
' REPORT PARTIAL WRITE
'------------------------------------------------------------------------------
    'Report once for the whole operation when some cells were not written
        M_WriteBack_ReportShortfall WriteResult

'------------------------------------------------------------------------------
' EXIT PROCEDURE
'------------------------------------------------------------------------------
    'Exit before the error handler
        Exit Sub

'------------------------------------------------------------------------------
' ERROR HANDLER
'------------------------------------------------------------------------------
ErrorHandler:
    'Capture the original error number
        ErrorNumber = Err.Number
    'Capture the original error description
        ErrorDescription = Err.Description
    'Restore previous transient state when available
        If StateCaptured Then
            'Suppress rollback errors
            On Error Resume Next
            'Restore the previous selected date
            gDP_SelectedDate = OldSelectedDate
            'Restore previous selected-date availability
            gDP_HasSelectedDate = OldHasSelectedDate
            'Restore normal error handling
            On Error GoTo 0
        End If
    'Raise a descriptive error to the caller
        Err.Raise ErrorNumber, PROC_NAME, "DatePicker Now command failed: " & ErrorDescription

End Sub


'
'------------------------------------------------------------------------------
'
'                             LOADED FORM HELPERS
'
'------------------------------------------------------------------------------

Public Function M_FormBridge_GetLoadedForm(ByVal UserFormName As String) As Object

'
'------------------------------------------------------------------------------
'                         FORM BRIDGE GET LOADED FORM
'------------------------------------------------------------------------------
' PURPOSE
'   Returns an already-loaded UserForm instance by class name or runtime name
'
' WHY THIS EXISTS
'   Direct references to a UserForm default instance can instantiate it
'
'   This helper scans only the currently loaded VBA.UserForms collection so the
'   lookup does not create a new default UserForm instance as a side effect
'
' INPUTS
'   UserFormName
'     UserForm class name or runtime name to locate
'
' RETURNS
'   Matching loaded UserForm object
'
'   Nothing when no matching form is currently loaded
'
' BEHAVIOR
'   Trims the requested form name
'   Returns Nothing when the requested form name is blank
'   Scans only currently loaded UserForms
'   Compares both TypeName and the runtime Name property case-insensitively
'   Prefers a visible matching instance
'   Falls back to the first hidden matching instance when no visible match exists
'
' ERROR POLICY
'   Safe-default lookup
'   Returns Nothing on error
'   Suppresses metadata-read errors while inspecting each loaded form
'
' DEPENDENCIES
'   VBA.UserForms
'   VBA.TypeName
'
' NOTES
'   TypeName is preferred because the runtime Name property can theoretically be
'   changed
'
'   The runtime Name property is still checked as a practical fallback for
'   callers that identify a form by its current instance name
'
'   Public only so M_DP_Timer can reach the loaded picker; Option Private
'   Module keeps it inside the project (#57)
'
' UPDATED
'   2026-11-21
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim LoadedForm             As Object       'Loaded UserForm instance
    Dim HiddenMatch            As Object       'First hidden matching UserForm
    Dim NormalizedFormName     As String       'Trimmed requested form name
    Dim FormTypeName           As String       'Loaded form class name
    Dim FormRuntimeName        As String       'Loaded form runtime name

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Set the safe default
        Set M_FormBridge_GetLoadedForm = Nothing
    'Enable safe-default lookup handling
        On Error GoTo FailSafe
    'Normalize the requested form name
        NormalizedFormName = VBA.Trim$(UserFormName)

'------------------------------------------------------------------------------
' VALIDATE INPUT
'------------------------------------------------------------------------------
    'Exit when no form name was supplied
        If VBA.Len(NormalizedFormName) = 0 Then GoTo ExitProcedure

'------------------------------------------------------------------------------
' SCAN LOADED FORMS
'------------------------------------------------------------------------------
    'Loop through loaded UserForms without instantiating default instances
        For Each LoadedForm In VBA.UserForms
            'Reset current metadata
                FormTypeName = vbNullString
            'Reset current metadata
                FormRuntimeName = vbNullString
            'Suppress metadata-read errors for unusual transient form states
                On Error Resume Next
            'Capture the loaded form class name
                FormTypeName = VBA.TypeName(LoadedForm)
            'Capture the loaded form runtime name
                FormRuntimeName = VBA.CStr(LoadedForm.Name)
            'Clear any suppressed metadata-read error
                Err.Clear
            'Restore safe-default lookup handling
                On Error GoTo FailSafe
            'Check whether this loaded form matches the requested name
                If VBA.StrComp(FormTypeName, NormalizedFormName, vbTextCompare) = 0 Or _
                   VBA.StrComp(FormRuntimeName, NormalizedFormName, vbTextCompare) = 0 Then
                    'Return immediately when a visible match is found
                        If VBA.CBool(LoadedForm.Visible) Then
                            Set M_FormBridge_GetLoadedForm = LoadedForm
                            GoTo ExitProcedure
                        End If
                    'Keep the first hidden match as a fallback
                        If HiddenMatch Is Nothing Then
                            Set HiddenMatch = LoadedForm
                        End If
                End If
        Next LoadedForm

'------------------------------------------------------------------------------
' RETURN HIDDEN FALLBACK
'------------------------------------------------------------------------------
    'Return the first hidden match when no visible match was found
        If Not HiddenMatch Is Nothing Then
            Set M_FormBridge_GetLoadedForm = HiddenMatch
        End If

'------------------------------------------------------------------------------
' EXIT PROCEDURE
'------------------------------------------------------------------------------
ExitProcedure:
    'Restore normal error handling
        On Error GoTo 0
    'Exit before the fail-safe handler
        Exit Function

'------------------------------------------------------------------------------
' FAIL-SAFE
'------------------------------------------------------------------------------
FailSafe:
    'Return the safe default
        Set M_FormBridge_GetLoadedForm = Nothing
    'Restore normal error handling
        On Error GoTo 0

End Function

Private Function M_FormBridge_TryReuseLoadedPickerFromActiveCell( _
    ByVal OffsetXPx As Long, _
    ByVal OffsetYPx As Long, _
    ByVal CenterOnMouse As Boolean) As Boolean

'
'------------------------------------------------------------------------------
'               FORM BRIDGE TRY REUSE LOADED PICKER FROM ACTIVE CELL
'------------------------------------------------------------------------------
' PURPOSE
'   Attempts to reuse an already-visible DatePicker form instead of unloading and
'   rebuilding it
'
' WHY THIS EXISTS
'   Before this reuse path, DP_Show unloaded and rebuilt the UserForm on every
'   call. That was robust, but slower than necessary when the picker is already
'   visible.
'
'   Reusing the visible form avoids rebuilding runtime labels, hooks, panels,
'   fonts, settings controls, and day-grid infrastructure.
'
' INPUTS
'   OffsetXPx
'     Horizontal mouse-position offset in pixels
'
'   OffsetYPx
'     Vertical mouse-position offset in pixels
'
'   CenterOnMouse
'     True to center the form on the mouse position before applying offsets
'
' RETURNS
'   True when an already-visible picker was refreshed and reused
'
'   False when no reusable visible picker exists or when reuse failed
'
' BEHAVIOR
'   Resolves an already-loaded DatePicker form without creating a default
'   instance, exits when no visible picker exists, refreshes the visible picker
'   from the current ActiveCell when available, reapplies clock mode, repositions
'   the form near the mouse, and returns True
'
' ERROR POLICY
'   Safe fallback helper
'
'   Does not raise outward. If reuse fails, returns False so DP_Show can continue
'   through the existing unload / load path
'
' DEPENDENCIES
'   DP_FORM_NAME
'   M_FormBridge_GetLoadedForm
'   M_FormBridge_RefreshFromCell
'   M_Timer_ApplyClockMode
'   M_Window_MoveFormToMouse
'
' NOTES
'   This helper deliberately avoids direct UF_DatePicker references
'
'   The existing DP_Show cold-load path remains the fallback
'
' UPDATED
'   2026-05-17
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME         As String = "M_FormBridge_TryReuseLoadedPickerFromActiveCell"

    Dim LoadedForm          As Object           'Already-loaded DatePicker form instance
    Dim ActiveCellRef       As Excel.Range      'Current ActiveCell reference
    Dim HandlerStep         As String           'Current handler step for diagnostics
    Dim ErrorNumber         As Long             'Captured runtime error number
    Dim ErrorDescription    As String           'Captured runtime error description

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Set safe fallback result
        M_FormBridge_TryReuseLoadedPickerFromActiveCell = False
    'Enable controlled error handling
        On Error GoTo ErrorHandler
    'Initialize diagnostic step
        HandlerStep = "Initialize"

'------------------------------------------------------------------------------
' RESOLVE LOADED FORM
'------------------------------------------------------------------------------
    'Track the current handler step
        HandlerStep = "Resolve loaded DatePicker form"
    'Resolve the already-loaded DatePicker form without creating a default instance
        Set LoadedForm = M_FormBridge_GetLoadedForm(DP_FORM_NAME)
    'Exit when no DatePicker form is currently loaded
        If LoadedForm Is Nothing Then GoTo CleanExit
    'Exit when the DatePicker form is loaded but not visible
        If Not VBA.CBool(LoadedForm.Visible) Then GoTo CleanExit

'------------------------------------------------------------------------------
' RESOLVE ACTIVE CELL
'------------------------------------------------------------------------------
    'Track the current handler step
        HandlerStep = "Resolve ActiveCell"
    'Suppress ActiveCell resolution errors
        On Error Resume Next
    'Resolve the current ActiveCell
        Set ActiveCellRef = Excel.Application.ActiveCell
    'Clear any suppressed ActiveCell error
        Err.Clear
    'Restore controlled error handling
        On Error GoTo ErrorHandler

'------------------------------------------------------------------------------
' REFRESH VISIBLE FORM
'------------------------------------------------------------------------------
    'Track the current handler step
        HandlerStep = "Refresh visible picker from ActiveCell"
    'Refresh the visible picker from the current ActiveCell when available
        If Not ActiveCellRef Is Nothing Then
            M_FormBridge_RefreshFromCell ActiveCellRef
        End If

'------------------------------------------------------------------------------
' REAPPLY CLOCK MODE
'------------------------------------------------------------------------------
    'Track the current handler step
        HandlerStep = "Apply clock mode"
    'Reapply clock mode in case timer state was stale or reset
        M_Timer_ApplyClockMode

'------------------------------------------------------------------------------
' REPOSITION FORM
'------------------------------------------------------------------------------
    'Track the current handler step
        HandlerStep = "Move visible picker to mouse"
    'Suppress best-effort positioning errors
        On Error Resume Next
    'Move the visible picker close to the current mouse position
        M_Window_MoveFormToMouse _
            LoadedForm, _
            OffsetXPx, _
            OffsetYPx, _
            CenterOnMouse
    'Clear any suppressed positioning error
        Err.Clear
    'Restore controlled error handling
        On Error GoTo ErrorHandler

'------------------------------------------------------------------------------
' RETURN SUCCESS
'------------------------------------------------------------------------------
    'Return success because the existing visible picker was reused
        M_FormBridge_TryReuseLoadedPickerFromActiveCell = True

'------------------------------------------------------------------------------
' CLEAN EXIT
'------------------------------------------------------------------------------
CleanExit:
    'Suppress cleanup errors
        On Error Resume Next
    'Release the ActiveCell reference
        Set ActiveCellRef = Nothing
    'Release the loaded form reference
        Set LoadedForm = Nothing
    'Clear any suppressed cleanup error
        Err.Clear
    'Restore normal error handling
        On Error GoTo 0
    'Exit the function
        Exit Function

'------------------------------------------------------------------------------
' ERROR HANDLER
'------------------------------------------------------------------------------
ErrorHandler:
    'Capture the original error number
        ErrorNumber = Err.Number
    'Capture the original error description
        ErrorDescription = Err.Description
    'Return False so DP_Show can use the cold-load fallback path
        M_FormBridge_TryReuseLoadedPickerFromActiveCell = False
    'Write diagnostics without interrupting DP_Show
        Debug.Print PROC_NAME & _
            " | Step=" & HandlerStep & _
            " | Error=" & VBA.CStr(ErrorNumber) & _
            " | " & ErrorDescription
    'Continue through cleanup
        Resume CleanExit

End Function

Public Sub M_FormBridge_RefreshFromCell(ByVal TargetCell As Excel.Range)

'
'------------------------------------------------------------------------------
'                           FORM BRIDGE REFRESH FROM CELL
'------------------------------------------------------------------------------
' PURPOSE
'   Refreshes the visible DatePicker form from an explicit worksheet cell
'
' WHY THIS EXISTS
'   The manager already resolves the authoritative target cell
'
'   The form bridge must therefore refresh from that same cell instead of
'   independently reading Excel.Application.ActiveCell
'
' INPUTS
'   TargetCell
'     Explicit worksheet cell to use as the DatePicker context
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Exits when no target cell is supplied
'   Normalizes the target to one physical cell
'   Normalizes merged cells to the top-left cell of the merge area
'   Captures workbook, worksheet, and target-address diagnostics
'   Resolves a selected date only from non-error date-like values
'   Locates the already-loaded DatePicker form
'   Exits when the DatePicker form is not loaded
'   Exits when the DatePicker form is loaded but not visible
'   Delegates the refresh to UF_DP_RefreshFromExternalSelection
'
' ERROR POLICY
'   Best-effort bridge routine
'   Does not raise errors outward
'   Writes diagnostics to the Immediate Window when refresh fails
'   Releases local object references before exit
'
' DEPENDENCIES
'   DP_FORM_NAME
'   M_FormBridge_GetLoadedForm
'   UF_DatePicker.UF_DP_RefreshFromExternalSelection
'   Excel Range / Worksheet / Workbook object model
'
' NOTES
'   This routine deliberately avoids Excel.Application.ActiveCell
'
'   This routine does not create or show the DatePicker form
'
'   If no visible DatePicker form is already loaded, the refresh is a safe no-op
'
' UPDATED
'   2026-05-06
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME            As String = "M_FormBridge_RefreshFromCell" 'Current procedure name

    Dim EffectiveCell          As Excel.Range  'Normalized explicit target cell
    Dim LoadedForm             As Object       'Loaded DatePicker form instance
    Dim CellValue              As Variant      'Target cell value snapshot
    Dim SelectedDate           As Date         'Resolved selected date
    Dim HasSelectedDate        As Boolean      'True when target contains a date-like value
    Dim WorkbookName           As String       'Diagnostic workbook name
    Dim WorksheetName          As String       'Diagnostic worksheet name
    Dim TargetAddress          As String       'Diagnostic target address
    Dim ErrorNumber            As Long         'Captured error number
    Dim ErrorDescription       As String       'Captured error description

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Protect caller from bridge failures
        On Error GoTo ErrorHandler

'------------------------------------------------------------------------------
' VALIDATE INPUT
'------------------------------------------------------------------------------
    'Exit when no target cell was supplied
        If TargetCell Is Nothing Then GoTo ExitProcedure

'------------------------------------------------------------------------------
' NORMALIZE TARGET
'------------------------------------------------------------------------------
    'Use the first physical cell defensively
        Set EffectiveCell = TargetCell.Cells(1, 1)
    'Normalize merged cells to the top-left cell of the merge area
        If EffectiveCell.MergeCells Then
            Set EffectiveCell = EffectiveCell.MergeArea.Cells(1, 1)
        End If

'------------------------------------------------------------------------------
' SNAPSHOT DIAGNOSTIC CONTEXT
'------------------------------------------------------------------------------
    'Capture workbook name for diagnostics
        WorkbookName = VBA.CStr(EffectiveCell.Worksheet.Parent.Name)
    'Capture worksheet name for diagnostics
        WorksheetName = VBA.CStr(EffectiveCell.Worksheet.Name)
    'Capture target address for diagnostics
        TargetAddress = VBA.CStr(EffectiveCell.Address(External:=True))

'------------------------------------------------------------------------------
' RESOLVE TARGET DATE STATE
'------------------------------------------------------------------------------
    'Capture the target cell value once
        CellValue = EffectiveCell.Value
    'Default to no selected date
        HasSelectedDate = False
    'Resolve a date only from non-error date-like values
        If Not VBA.IsError(CellValue) Then
            If VBA.IsDate(CellValue) Then
                SelectedDate = VBA.DateValue(VBA.CDate(CellValue))
                HasSelectedDate = True
            End If
        End If

'------------------------------------------------------------------------------
' RESOLVE LOADED FORM
'------------------------------------------------------------------------------
    'Resolve the already-loaded DatePicker form instance
        Set LoadedForm = M_FormBridge_GetLoadedForm(DP_FORM_NAME)
    'Exit when the picker is not loaded
        If LoadedForm Is Nothing Then GoTo ExitProcedure
    'Exit when the picker is loaded but not visible
        If Not VBA.CBool(LoadedForm.Visible) Then GoTo ExitProcedure

'------------------------------------------------------------------------------
' REFRESH FORM
'------------------------------------------------------------------------------
    'Refresh the visible picker from the explicit target-cell date state
        LoadedForm.UF_DP_RefreshFromExternalSelection SelectedDate, HasSelectedDate

'------------------------------------------------------------------------------
' EXIT PROCEDURE
'------------------------------------------------------------------------------
ExitProcedure:
    'Release object references
        Set EffectiveCell = Nothing
    'Release object references
        Set LoadedForm = Nothing
    'Restore normal error handling
        On Error GoTo 0
    'Exit before the error handler
        Exit Sub

'------------------------------------------------------------------------------
' ERROR HANDLER
'------------------------------------------------------------------------------
ErrorHandler:
    'Capture the error number
        ErrorNumber = Err.Number
    'Capture the error description
        ErrorDescription = Err.Description
    'Suppress diagnostic and cleanup errors
        On Error Resume Next
    'Write bridge diagnostics without interrupting caller flow
        Debug.Print PROC_NAME & _
            " | Workbook=" & WorkbookName & _
            " | Worksheet=" & WorksheetName & _
            " | Target=" & TargetAddress & _
            " | Error=" & VBA.CStr(ErrorNumber) & _
            " | " & ErrorDescription
    'Release object references
        Set EffectiveCell = Nothing
    'Release object references
        Set LoadedForm = Nothing
    'Clear the suppressed bridge error
        Err.Clear
    'Restore normal error handling
        On Error GoTo 0

End Sub

Private Sub M_FormBridge_AfterSuccessfulSelection(ByVal SelectedDate As Date)

'
'------------------------------------------------------------------------------
'                     FORM BRIDGE AFTER SUCCESSFUL SELECTION
'------------------------------------------------------------------------------
' PURPOSE
'   Notifies the already-loaded DatePicker UserForm after a date has been
'   successfully selected
'
' WHY THIS EXISTS
'   The companion module owns write-back, settings, and integration flow
'
'   The UserForm owns rendering and post-selection UI state
'
'   This bridge lets the companion module notify the loaded form without
'   directly referencing the default UserForm instance and accidentally
'   instantiating it
'
' INPUTS
'   SelectedDate
'     Date selected by the user
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Resolves the already-loaded DatePicker form instance
'   Calls UF_DP_AfterSuccessfulSelection when a loaded form is available
'   Performs no action when the DatePicker form is not loaded
'   Does not create, show, or activate the DatePicker form
'
' ERROR POLICY
'   Raises a descriptive runtime error to the caller when notification fails
'   Preserves the original error number and description
'
' DEPENDENCIES
'   DP_FORM_NAME
'   M_FormBridge_GetLoadedForm
'   UF_DatePicker.UF_DP_AfterSuccessfulSelection
'
' NOTES
'   Keep this routine aligned with the DatePicker companion-module API
'   This routine intentionally relies on M_FormBridge_GetLoadedForm to avoid
'   default-instance creation
'
' UPDATED
'   2026-05-06
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME            As String = "M_FormBridge_AfterSuccessfulSelection" 'Current procedure name

    Dim LoadedForm             As Object       'Loaded DatePicker form instance
    Dim ErrorNumber            As Long         'Captured error number
    Dim ErrorDescription       As String       'Captured error description

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Enable controlled error handling
        On Error GoTo ErrorHandler

'------------------------------------------------------------------------------
' RESOLVE LOADED FORM
'------------------------------------------------------------------------------
    'Retrieve the loaded DatePicker form instance
        Set LoadedForm = M_FormBridge_GetLoadedForm(DP_FORM_NAME)

'------------------------------------------------------------------------------
' NOTIFY FORM
'------------------------------------------------------------------------------
    'Notify the loaded form after successful selection
        If Not LoadedForm Is Nothing Then
            LoadedForm.UF_DP_AfterSuccessfulSelection SelectedDate
        End If

'------------------------------------------------------------------------------
' EXIT PROCEDURE
'------------------------------------------------------------------------------
    'Release object references
        Set LoadedForm = Nothing
    'Exit before the error handler
        Exit Sub

'------------------------------------------------------------------------------
' ERROR HANDLER
'------------------------------------------------------------------------------
ErrorHandler:
    'Capture the original error number
        ErrorNumber = Err.Number
    'Capture the original error description
        ErrorDescription = Err.Description
    'Release object references
        Set LoadedForm = Nothing
    'Raise a descriptive error to the caller
        Err.Raise ErrorNumber, PROC_NAME, ErrorDescription

End Sub

Public Sub M_FormBridge_RefreshSettings()

'
'------------------------------------------------------------------------------
'                         FORM BRIDGE REFRESH SETTINGS
'------------------------------------------------------------------------------
' PURPOSE
'   Refreshes settings-dependent state on an already-loaded DatePicker UserForm
'
' WHY THIS EXISTS
'   The companion module owns write-back, settings, and integration flow
'
'   The UserForm owns rendering and settings-dependent UI state
'
'   This bridge lets the companion module notify the loaded form without
'   directly referencing the default UserForm instance and accidentally
'   instantiating it
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Resolves the already-loaded DatePicker form through the shared form bridge
'   Performs no action when the DatePicker form is not loaded
'   Calls UF_DP_RefreshSettings when a loaded form is available
'   Does not create, show, activate, or otherwise instantiate the DatePicker form
'
' ERROR POLICY
'   Raises a descriptive runtime error to the caller when refresh fails
'   Preserves the original error number and description
'
' DEPENDENCIES
'   DP_FORM_NAME
'   M_FormBridge_GetLoadedForm
'   UF_DatePicker.UF_DP_RefreshSettings
'
' NOTES
'   Keep this routine aligned with the DatePicker companion-module API
'   This routine intentionally relies on M_FormBridge_GetLoadedForm so all form
'   bridge routines use the same loaded-form lookup policy
'
'   M_FormBridge_GetLoadedForm checks both TypeName and runtime Name, prefers a
'   visible matching instance, and falls back to a hidden matching instance
'
' UPDATED
'   2026-05-06
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME            As String = "M_FormBridge_RefreshSettings"

    Dim LoadedForm             As Object       'Loaded DatePicker form instance
    Dim ErrorNumber            As Long         'Captured error number
    Dim ErrorDescription       As String       'Captured error description

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Enable controlled error handling
        On Error GoTo ErrorHandler

'------------------------------------------------------------------------------
' RESOLVE LOADED FORM
'------------------------------------------------------------------------------
    'Resolve the already-loaded DatePicker form instance
        Set LoadedForm = M_FormBridge_GetLoadedForm(DP_FORM_NAME)

'------------------------------------------------------------------------------
' REFRESH SETTINGS
'------------------------------------------------------------------------------
    'Refresh the DatePicker form when it is loaded
        If Not LoadedForm Is Nothing Then
            LoadedForm.UF_DP_RefreshSettings
        End If

'------------------------------------------------------------------------------
' EXIT PROCEDURE
'------------------------------------------------------------------------------
    'Release object references
        Set LoadedForm = Nothing
    'Exit before the error handler
        Exit Sub

'------------------------------------------------------------------------------
' ERROR HANDLER
'------------------------------------------------------------------------------
ErrorHandler:
    'Capture the original error number
        ErrorNumber = Err.Number
    'Capture the original error description
        ErrorDescription = Err.Description
    'Release object references
        Set LoadedForm = Nothing
    'Raise a descriptive error to the caller
        Err.Raise ErrorNumber, PROC_NAME, ErrorDescription

End Sub

Private Sub M_FormBridge_UnloadLoadedPicker()

'
'------------------------------------------------------------------------------
'                       FORM BRIDGE UNLOAD LOADED PICKER
'------------------------------------------------------------------------------
' PURPOSE
'   Unloads any already-loaded DatePicker UserForm instance
'
'   CURRENTLY UNUSED. Nothing in this project calls it. DP_Show, which it was
'   written for, now reuses or refreshes a loaded form instead of unloading it,
'   and the routine is Private, so nothing outside this module can reach it
'
' WHY THIS EXISTS
'   DP_Show used to rely on UserForm_Initialize to rebuild the runtime UI and
'   consume the pending initial-date bridge state, so a previously loaded
'   instance had to be removed before a new one was loaded
'
'   The helper must avoid direct references to the DatePicker default instance
'   because such references can instantiate the form accidentally
'
'   It is kept unchanged while its removal is open in #182
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Scans the currently loaded VBA.UserForms collection
'   Collects loaded DatePicker instances by class name or runtime name
'   Separates the scan phase from the unload phase
'   Stops any active or stale DatePicker timer after the loaded-form scan
'   Exits after timer cleanup when no DatePicker instance is loaded
'   Hides each collected picker before unload to reduce visual flicker
'   Unloads collected picker instances in reverse collection order
'   Writes non-fatal diagnostics to the Immediate Window
'   Does not create, show, activate, or instantiate the DatePicker form
'
' ERROR POLICY
'   Best-effort cleanup
'   Does not raise errors outward
'   Suppresses metadata-read, timer-stop, hide, and unload failures where needed
'   Continues through cleanup after unexpected helper failures
'
' DEPENDENCIES
'   DP_FORM_NAME
'   M_Timer_Stop
'   VBA.UserForms
'   VBA.TypeName
'
' NOTES
'   This routine deliberately avoids direct references to UF_DatePicker
'
'   The scan and unload phases are separated because unloading a form changes
'   the VBA.UserForms collection
'
'   A caller must not fail just because an old transient form instance or stale
'   timer cannot be cleaned up fully
'
' UPDATED
'   2026-11-09
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME            As String = "M_FormBridge_UnloadLoadedPicker"

    Dim CurForm                As Object       'Current loaded UserForm instance
    Dim LoadedForm             As Object       'DatePicker form selected for unload
    Dim FormsToUnload          As Collection   'Matching DatePicker forms to unload
    Dim Index                  As Long         'Collection reverse-loop index
    Dim FormTypeName           As String       'Loaded form class name
    Dim FormRuntimeName        As String       'Loaded form runtime name
    Dim FormMatchesPicker      As Boolean      'True when loaded form is a DatePicker instance
    Dim StepName               As String       'Current diagnostic step
    Dim StepErrNumber          As Long         'Captured non-fatal cleanup error number
    Dim StepErrDescription     As String       'Captured non-fatal cleanup error description

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Protect DP_Show from all unload helper failures
        On Error GoTo FailSafe
    'Create the collection used to decouple scan and unload phases
        Set FormsToUnload = New Collection

'------------------------------------------------------------------------------
' SCAN LOADED USERFORMS
'------------------------------------------------------------------------------
    'Track the current step
        StepName = "Scan loaded UserForms"
    'Loop through currently loaded UserForms without unloading during enumeration
        For Each CurForm In VBA.UserForms
            'Reset form metadata
                FormTypeName = vbNullString
            'Reset form metadata
                FormRuntimeName = vbNullString
            'Reset match state
                FormMatchesPicker = False
            'Reset captured step error
                StepErrNumber = 0
            'Reset captured step error
                StepErrDescription = vbNullString
            'Suppress metadata-read errors for unusual transient form states
                On Error Resume Next
            'Capture the loaded form class name
                FormTypeName = VBA.TypeName(CurForm)
            'Capture the loaded form runtime name
                FormRuntimeName = VBA.CStr(CurForm.Name)
            'Capture metadata-read failure if any
                StepErrNumber = Err.Number
            'Capture metadata-read failure if any
                StepErrDescription = Err.Description
            'Clear any suppressed metadata error
                Err.Clear
            'Restore fail-safe handling
                On Error GoTo FailSafe
            'Write metadata diagnostics only when a read failed
                If StepErrNumber <> 0 Then
                    Debug.Print PROC_NAME & _
                        " | Step=" & StepName & _
                        " | Error=" & VBA.CStr(StepErrNumber) & _
                        " | " & StepErrDescription
                End If
            'Evaluate whether the loaded form is a DatePicker instance
                FormMatchesPicker = _
                    (VBA.StrComp(FormTypeName, DP_FORM_NAME, vbTextCompare) = 0 Or _
                     VBA.StrComp(FormRuntimeName, DP_FORM_NAME, vbTextCompare) = 0)
            'Collect matching DatePicker forms by class name or runtime name
                If FormMatchesPicker Then
                    FormsToUnload.Add CurForm
                End If
        Next CurForm

'------------------------------------------------------------------------------
' STOP TIMER
'------------------------------------------------------------------------------
    'Track the current step
        StepName = "Stop timer"
    'Reset captured step error
        StepErrNumber = 0
    'Reset captured step error
        StepErrDescription = vbNullString
    'Suppress timer-stop errors because Application.OnTime cancellation can fail
        On Error Resume Next
    'Stop any active or stale DatePicker timer before continuing
        M_Timer_Stop
    'Capture timer-stop failure if any
        StepErrNumber = Err.Number
    'Capture timer-stop failure if any
        StepErrDescription = Err.Description
    'Clear any suppressed timer-stop error
        Err.Clear
    'Restore fail-safe handling
        On Error GoTo FailSafe

    'Write timer-stop diagnostics only when stop failed
        If StepErrNumber <> 0 Then
            Debug.Print PROC_NAME & _
                " | Step=" & StepName & _
                " | Error=" & VBA.CStr(StepErrNumber) & _
                " | " & StepErrDescription
        End If

'------------------------------------------------------------------------------
' EXIT WHEN NO PICKER IS LOADED
'------------------------------------------------------------------------------
    'Exit cleanly after stale-timer cleanup when there is no loaded DatePicker form
        If FormsToUnload.Count = 0 Then GoTo CleanExit

'------------------------------------------------------------------------------
' UNLOAD MATCHING FORMS
'------------------------------------------------------------------------------
    'Track the current step
        StepName = "Unload DatePicker forms"
    'Unload collected DatePicker forms in reverse order
        For Index = FormsToUnload.Count To 1 Step -1
            'Resolve the collected form reference
                Set LoadedForm = FormsToUnload.Item(Index)
            'Reset captured step error
                StepErrNumber = 0
            'Reset captured step error
                StepErrDescription = vbNullString
            'Suppress individual hide and unload errors
                On Error Resume Next
            'Hide the form first to reduce visual flicker
                LoadedForm.Hide
            'Clear any non-fatal hide error
                Err.Clear
            'Unload the DatePicker form
                Unload LoadedForm
            'Capture unload failure if any
                StepErrNumber = Err.Number
            'Capture unload failure if any
                StepErrDescription = Err.Description
            'Clear any suppressed unload error
                Err.Clear
            'Restore fail-safe handling
                On Error GoTo FailSafe
            'Write unload diagnostics only when unload failed
                If StepErrNumber <> 0 Then
                    Debug.Print PROC_NAME & _
                        " | Step=" & StepName & _
                        " | Index=" & VBA.CStr(Index) & _
                        " | Error=" & VBA.CStr(StepErrNumber) & _
                        " | " & StepErrDescription
                End If
            'Release the loop form reference
                Set LoadedForm = Nothing
        Next Index

'------------------------------------------------------------------------------
' CLEAN EXIT
'------------------------------------------------------------------------------
CleanExit:
    'Release the current form reference
        Set CurForm = Nothing
    'Release the loaded form reference
        Set LoadedForm = Nothing
    'Release the collection reference
        Set FormsToUnload = Nothing
    'Clear any suppressed cleanup error
        Err.Clear
    'Restore normal error handling
        On Error GoTo 0
    'Exit the procedure
        Exit Sub

'------------------------------------------------------------------------------
' FAIL-SAFE
'------------------------------------------------------------------------------
FailSafe:
    'Write unload-helper diagnostics without interrupting DP_Show
        Debug.Print PROC_NAME & _
            " | Step=" & StepName & _
            " | Error=" & VBA.CStr(Err.Number) & _
            " | " & Err.Description
    'Continue through clean exit
        Resume CleanExit

End Sub

'
'------------------------------------------------------------------------------
'
'                               RIBBON CALLBACKS
'
'------------------------------------------------------------------------------
'


Public Sub Ribbon_ShowPicker_Impl(ByVal control As IRibbonControl)

'
'------------------------------------------------------------------------------
'                           RIBBON SHOW PICKER
'------------------------------------------------------------------------------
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
'   As documented on M_DatePicker.Ribbon_ShowPicker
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
' UPDATED
'   2026-11-21
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME As String = "Ribbon_ShowPicker"

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Enable controlled error handling
        On Error GoTo ErrorHandler

'------------------------------------------------------------------------------
' SHOW PICKER
'------------------------------------------------------------------------------
    'Open or refresh the Date / Time Picker
        DP_Show_Impl

'------------------------------------------------------------------------------
' EXIT PROCEDURE
'------------------------------------------------------------------------------
    'Exit before the error handler
        Exit Sub

'------------------------------------------------------------------------------
' ERROR HANDLER
'------------------------------------------------------------------------------
ErrorHandler:
    'Report the Ribbon callback failure
        Ribbon_ReportError PROC_NAME, Err.Number, Err.Description

End Sub

Public Sub Ribbon_Reset_Impl(ByVal control As IRibbonControl)

'
'------------------------------------------------------------------------------
'                           RIBBON RESET DATEPICKER
'------------------------------------------------------------------------------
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
'   As documented on M_DatePicker.Ribbon_Reset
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
'   DP_Start
'   DP_RepairRuntime
'   M_Ribbon_ResetShouldStart
'   M_Ribbon_LifecycleSucceeded
'   Ribbon_ReportInfo
'   Ribbon_ReportError
'
' NOTES
'   Internal code calls this procedure, never the facade wrapper
'
' UPDATED
'   2026-11-21
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME As String = "Ribbon_Reset"

    Dim StartInstead    As Boolean      'True to start rather than repair
    Dim OperationName   As String       'Lifecycle operation this callback ran

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Enable controlled error handling
        On Error GoTo ErrorHandler

'------------------------------------------------------------------------------
' START OR REPAIR RUNTIME
'------------------------------------------------------------------------------
    'Start when no provider holds the lease; repair otherwise
        StartInstead = M_Ribbon_ResetShouldStart( _
            M_Lease_IsOwner(), (VBA.LenB(M_Lease_ReadOwner()) = 0))
        If StartInstead Then
            OperationName = "DP_Start"
            DP_Start_Impl
        Else
            OperationName = "DP_RepairRuntime"
            DP_RepairRuntime_Impl
        End If

'------------------------------------------------------------------------------
' CONFIRM SUCCESS
'------------------------------------------------------------------------------
    'Say nothing more after a refusal: it has already been reported
        If Not M_Ribbon_LifecycleSucceeded(OperationName, _
            mDP_LifecycleLastOperation, mDP_LifecycleLastSucceeded) Then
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

'------------------------------------------------------------------------------
' EXIT PROCEDURE
'------------------------------------------------------------------------------
    'Exit before the error handler
        Exit Sub

'------------------------------------------------------------------------------
' ERROR HANDLER
'------------------------------------------------------------------------------
ErrorHandler:
    'Report the Ribbon callback failure
        Ribbon_ReportError PROC_NAME, Err.Number, Err.Description

End Sub

Public Function M_Ribbon_ResetShouldStart( _
    ByVal IsLeaseOwner As Boolean, _
    ByVal LeaseIsFree As Boolean) As Boolean

'
'------------------------------------------------------------------------------
'                  DECIDE WHETHER RIBBON RESET STARTS OR REPAIRS
'------------------------------------------------------------------------------
' PURPOSE
'   Decides whether the Ribbon Reset command starts the runtime or repairs it
'
' WHY THIS EXISTS
'   DP_RepairRuntime refuses unless this project owns the lease, so Reset could
'   not recover a copy that had never started. When no provider holds the lease,
'   starting is exactly what DP_Start would admit anyway (#113)
'
' INPUTS
'   IsLeaseOwner
'     True when this project owns the provider lease
'
'   LeaseIsFree
'     True when no provider lease exists
'
' RETURNS
'   True to start with DP_Start, False to repair with DP_RepairRuntime
'
' BEHAVIOR
'   Starts only when this project is not the owner and the lease is free. An
'   owner repairs. A lease held by anyone else goes to repair, which refuses it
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
' UPDATED
'   2026-10-01
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECIDE
'------------------------------------------------------------------------------
    'Start only a session that no provider holds
        M_Ribbon_ResetShouldStart = (Not IsLeaseOwner) And LeaseIsFree

End Function

Public Function M_Ribbon_LifecycleSucceeded( _
    ByVal ExpectedOperation As String, _
    ByVal ObservedOperation As String, _
    ByVal ObservedSucceeded As Boolean) As Boolean

'
'------------------------------------------------------------------------------
'               DECIDE WHETHER A RIBBON LIFECYCLE ACTION SUCCEEDED
'------------------------------------------------------------------------------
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
' UPDATED
'   2026-10-01
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECIDE
'------------------------------------------------------------------------------
    'A success flag counts only for the operation the caller actually ran
        M_Ribbon_LifecycleSucceeded = ObservedSucceeded And _
            (VBA.StrComp(ObservedOperation, ExpectedOperation, vbBinaryCompare) = 0)

End Function

Public Function M_DemoSheet_ResolveShowOnToggle( _
    ByVal ExistedBefore As Boolean, _
    ByVal VisibleBefore As Boolean) As Boolean

'
'------------------------------------------------------------------------------
'                     RESOLVE THE DEMO SHEET TOGGLE ACTION
'------------------------------------------------------------------------------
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
' UPDATED
'   2026-09-17
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' RESOLVE THE ACTION
'------------------------------------------------------------------------------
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
'------------------------------------------------------------------------------
'                           RIBBON TOGGLE DEMO SHEET
'------------------------------------------------------------------------------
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
'   As documented on M_DatePicker.Ribbon_Demo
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
'   DP_Demo_EnsureDemoSheet
'   DP_DEMO_SHEET_NAME
'   M_DemoSheet_ResolveShowOnToggle
'   DP_DemoSheet_HideVeryHidden
'   Ribbon_ReportError
'
' NOTES
'   Internal code calls this procedure, never the facade wrapper
'
' UPDATED
'   2026-11-21
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME As String = "Ribbon_Demo"

    Dim HostBook    As Excel.Workbook        'Workbook that holds the demo sheet
    Dim DemoSheet   As Excel.Worksheet       'DatePicker demo worksheet
    Dim ExistingSheet As Excel.Worksheet     'Demo sheet as it stood before this command
    Dim ExistedBefore As Boolean             'True when the demo sheet already existed
    Dim VisibleBefore As Boolean             'True when that pre-existing sheet was visible

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Enable controlled error handling
        On Error GoTo ErrorHandler

'------------------------------------------------------------------------------
' RESOLVE HOST WORKBOOK
'------------------------------------------------------------------------------
    'Resolve the workbook that should hold the demo sheet, creating one when the
    'component runs as an add-in and no open workbook already holds it
        Set HostBook = DP_DemoSheet_ResolveHostWorkbook(True)

    'Reject the case where no host workbook could be resolved
        If HostBook Is Nothing Then
            Err.Raise vbObjectError + 540, PROC_NAME, _
                "No workbook is available to hold the demo sheet."
        End If

'------------------------------------------------------------------------------
' RESOLVE DEMO SHEET
'------------------------------------------------------------------------------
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
    'Build the demo sheet on first use, then return it
        Set DemoSheet = DP_Demo_EnsureDemoSheet(HostBook)

'------------------------------------------------------------------------------
' TOGGLE DEMO SHEET
'------------------------------------------------------------------------------
    'Apply the action resolved from the state captured before the sheet was
    'ensured, so a sheet this command just built is shown rather than hidden
        If M_DemoSheet_ResolveShowOnToggle(ExistedBefore, VisibleBefore) Then
            DemoSheet.Visible = xlSheetVisible
            DemoSheet.Activate
        Else
            DP_DemoSheet_HideVeryHidden
        End If

'------------------------------------------------------------------------------
' EXIT PROCEDURE
'------------------------------------------------------------------------------
    'Exit before the error handler
        Exit Sub

'------------------------------------------------------------------------------
' ERROR HANDLER
'------------------------------------------------------------------------------
ErrorHandler:
    'Report the Ribbon callback failure
        Ribbon_ReportError PROC_NAME, Err.Number, Err.Description

End Sub

Private Sub Ribbon_ReportError( _
    ByVal ProcedureName As String, _
    ByVal ErrorNumber As Long, _
    ByVal ErrorDescription As String)

'
'------------------------------------------------------------------------------
'                           REPORT RIBBON ERROR
'------------------------------------------------------------------------------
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
' UPDATED
'   2026-05-15
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim MessageText As String       'User-facing diagnostic message

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Suppress secondary reporting errors
        On Error Resume Next

'------------------------------------------------------------------------------
' BUILD MESSAGE
'------------------------------------------------------------------------------
    'Build the diagnostic message
        MessageText = _
            "Date / Time Picker Ribbon action failed." & VBA.vbCrLf & VBA.vbCrLf & _
            "Procedure: " & ProcedureName & VBA.vbCrLf & _
            "Error: " & VBA.CStr(ErrorNumber) & VBA.vbCrLf & _
            "Description: " & ErrorDescription

'------------------------------------------------------------------------------
' REPORT MESSAGE
'------------------------------------------------------------------------------
    'Write the diagnostic message to the Immediate Window
        Debug.Print MessageText

    'Display the diagnostic message to the user
        VBA.MsgBox MessageText, vbExclamation, DP_MSGBOX_TITLE

'------------------------------------------------------------------------------
' EXIT
'------------------------------------------------------------------------------
    'Clear any suppressed reporting error
        Err.Clear

    'Restore normal error handling
        On Error GoTo 0

End Sub

Public Sub DP_DemoSheet_HideVeryHidden()

'
'------------------------------------------------------------------------------
'                       HIDE DEMO SHEET VERY HIDDEN
'------------------------------------------------------------------------------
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
' UPDATED
'   2026-08-22
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim HostBook        As Excel.Workbook        'Workbook that holds the demo sheet
    Dim DemoSheet       As Excel.Worksheet       'DatePicker demo worksheet
    Dim SafeSheet       As Excel.Worksheet       'Visible non-demo worksheet

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Suppress lifecycle cleanup errors
        On Error Resume Next

'------------------------------------------------------------------------------
' RESOLVE DEMO SHEET
'------------------------------------------------------------------------------
    'Resolve the workbook that holds the demo sheet
        Set HostBook = DP_DemoSheet_ResolveHostWorkbook(False)

    'Exit if no open workbook holds a demo sheet
        If HostBook Is Nothing Then GoTo CleanExit

    'Retrieve the demo worksheet from the resolved workbook
        Set DemoSheet = HostBook.Worksheets(DP_DEMO_SHEET_NAME)

    'Exit if the demo worksheet is not available
        If DemoSheet Is Nothing Then GoTo CleanExit

'------------------------------------------------------------------------------
' EXIT IF ALREADY VERY HIDDEN
'------------------------------------------------------------------------------
    'Exit if the demo worksheet is already very hidden
        If DemoSheet.Visible = xlSheetVeryHidden Then GoTo CleanExit

'------------------------------------------------------------------------------
' HANDLE NON-VISIBLE DEMO SHEET
'------------------------------------------------------------------------------
    'Convert ordinary hidden state to very hidden without changing active sheet
        If DemoSheet.Visible <> xlSheetVisible Then
            DemoSheet.Visible = xlSheetVeryHidden
            GoTo CleanExit
        End If

'------------------------------------------------------------------------------
' RESOLVE SAFE VISIBLE SHEET
'------------------------------------------------------------------------------
    'Find a visible non-demo worksheet before hiding the demo worksheet
        Set SafeSheet = DP_DemoSheet_GetSafeVisibleSheet(DemoSheet)

    'Exit if no safe visible worksheet exists
        If SafeSheet Is Nothing Then GoTo CleanExit

'------------------------------------------------------------------------------
' MOVE ACTIVE SHEET WHEN NEEDED
'------------------------------------------------------------------------------
    'Activate the safe sheet when the demo sheet is currently active
        If Excel.Application.ActiveSheet Is DemoSheet Then SafeSheet.Activate

'------------------------------------------------------------------------------
' HIDE DEMO SHEET
'------------------------------------------------------------------------------
    'Set the demo worksheet to very hidden
        DemoSheet.Visible = xlSheetVeryHidden

'------------------------------------------------------------------------------
' CLEAN EXIT
'------------------------------------------------------------------------------
CleanExit:
    'Clear any suppressed lifecycle error
        Err.Clear

    'Restore normal error handling
        On Error GoTo 0

End Sub

Public Function M_DemoSheet_CreateHostWorkbook() As Excel.Workbook

'
'------------------------------------------------------------------------------
'                         CREATE A DEMO HOST WORKBOOK
'------------------------------------------------------------------------------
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
' UPDATED
'   2026-12-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME         As String = "M_DP_Core.M_DemoSheet_CreateHostWorkbook"

    Dim NewBook             As Excel.Workbook       'Workbook created for the demo
    Dim StartSheet          As Excel.Worksheet      'Its only worksheet
    Dim ErrorNumber         As Long                 'Captured error number
    Dim ErrorDescription    As String               'Captured error description

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Route failures to the error handler
        On Error GoTo ErrorHandler

'------------------------------------------------------------------------------
' CREATE THE WORKBOOK
'------------------------------------------------------------------------------
    'Start from the single-worksheet template, whatever Excel's default sheet count
        Set NewBook = Excel.Application.Workbooks.Add(xlWBATWorksheet)
        Set StartSheet = NewBook.Worksheets(1)

'------------------------------------------------------------------------------
' PREPARE THE START SHEET
'------------------------------------------------------------------------------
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

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'Return the prepared workbook
        Set M_DemoSheet_CreateHostWorkbook = NewBook

'------------------------------------------------------------------------------
' EXIT PROCEDURE
'------------------------------------------------------------------------------
    'Release object references
        Set StartSheet = Nothing
        Set NewBook = Nothing
        Exit Function

'------------------------------------------------------------------------------
' ERROR HANDLER
'------------------------------------------------------------------------------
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

Private Function DP_DemoSheet_ResolveHostWorkbook( _
    ByVal CreateWhenMissing As Boolean) As Excel.Workbook
'
'------------------------------------------------------------------------------
'                          RESOLVE DEMO HOST WORKBOOK
'------------------------------------------------------------------------------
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
' UPDATED
'   2026-12-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME     As String = "M_DP_Core.DP_DemoSheet_ResolveHostWorkbook"

    Dim CandidateBook   As Excel.Workbook       'Workbook scan variable
    Dim ProbeSheet      As Excel.Worksheet      'Demo sheet probe

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Return the safe default unless a workbook can be resolved
        Set DP_DemoSheet_ResolveHostWorkbook = Nothing
    'Suppress resolution errors through the local fail-safe path
        On Error GoTo FailSafe

'------------------------------------------------------------------------------
' EMBEDDED DEPLOYMENT
'------------------------------------------------------------------------------
    'Use the host workbook when the component is embedded in one
        If Not ThisWorkbook.IsAddin Then
            Set DP_DemoSheet_ResolveHostWorkbook = ThisWorkbook
            Exit Function
        End If

'------------------------------------------------------------------------------
' REUSE AN OPEN DEMO WORKBOOK
'------------------------------------------------------------------------------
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

'------------------------------------------------------------------------------
' CREATE A DEMO WORKBOOK
'------------------------------------------------------------------------------
    'Exit with the safe default when the caller does not want one created
        If Not CreateWhenMissing Then Exit Function

    'Add a workbook to hold the demo rather than writing into the user's own
        Set DP_DemoSheet_ResolveHostWorkbook = M_DemoSheet_CreateHostWorkbook()

'------------------------------------------------------------------------------
' EXIT PROCEDURE
'------------------------------------------------------------------------------
    'Exit before the fail-safe handler
        Exit Function

'------------------------------------------------------------------------------
' FAIL-SAFE
'------------------------------------------------------------------------------
FailSafe:
    'Return the safe default
        Set DP_DemoSheet_ResolveHostWorkbook = Nothing
    'Clear the suppressed resolution error
        Err.Clear

End Function

Private Function DP_DemoSheet_GetSafeVisibleSheet( _
    ByVal DemoSheet As Excel.Worksheet) As Excel.Worksheet

'
'------------------------------------------------------------------------------
'                       GET SAFE VISIBLE SHEET
'------------------------------------------------------------------------------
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
' UPDATED
'   2026-08-22
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim WS As Excel.Worksheet       'Worksheet scan variable

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Suppress lookup errors
        On Error Resume Next

'------------------------------------------------------------------------------
' FIND SAFE SHEET
'------------------------------------------------------------------------------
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

'------------------------------------------------------------------------------
' FALLBACK
'------------------------------------------------------------------------------
    'Return Nothing when no safe visible sheet is available
        Set DP_DemoSheet_GetSafeVisibleSheet = Nothing

End Function

Private Sub Ribbon_ReportInfo(ByVal MessageText As String)

'
'------------------------------------------------------------------------------
'                           REPORT RIBBON INFO
'------------------------------------------------------------------------------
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
' UPDATED
'   2026-05-15
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Suppress secondary reporting errors
        On Error Resume Next

'------------------------------------------------------------------------------
' REPORT MESSAGE
'------------------------------------------------------------------------------
    'Write the message to the Immediate Window
        Debug.Print MessageText

    'Show the message to the user
        VBA.MsgBox MessageText, vbInformation, DP_MSGBOX_TITLE

'------------------------------------------------------------------------------
' EXIT
'------------------------------------------------------------------------------
    'Clear any suppressed reporting error
        Err.Clear

    'Restore normal error handling
        On Error GoTo 0

End Sub
