Attribute VB_Name = "M_DP_Lease"

Option Explicit
Option Private Module

'
'-------------------------------------------------------------------------------
' MODULE: M_DP_Lease
'-------------------------------------------------------------------------------
' PURPOSE
'   Owns the single-provider runtime lease: the application-wide marker bar,
'   this project's owner token, entry-point admission and refusal reports
'
' WHY THIS EXISTS
'   Two DatePicker providers in one Excel session would share the keyboard
'   shortcut, the right-click entry and the grid icons, and either one's
'   shutdown would remove the other's. The lease was one responsibility of
'   M_DP_Core; one module now owns the token and the bar (#59)
'
' INPUTS
'   None at module level
'
' RETURNS
'   Nothing at module level
'
' BEHAVIOR
'   Provides:
'     - M_Lease_EnsureAdmitted, the one admission boundary every entry path
'       passes before it touches shared Excel state
'     - M_Lease_TryAcquire, M_Lease_IsOwner, M_Lease_ReadOwner and
'       M_Lease_TryReclaimVanished
'     - M_Lease_IsOwnToken, M_Lease_IsHeldByOther and M_Lease_MayRemove, the
'       one rule on whose right-click entry or grid icon this copy may remove
'     - M_Lease_TryRelease, the verified release, with M_Lease_Release and
'       DP_ForceReleaseProviderLease_Impl
'     - the refusal and setting-not-applied reports
'     - the M_Lease_Test_* seams used by the regression harness
'
' ERROR POLICY
'   Each procedure documents its own policy
'
' DEPENDENCIES
'   Office CommandBars object model
'   M_DP_Captions (DP_MSGBOX_TITLE)
'
' NOTES
'   The lease bar name and marker tag are stable identifiers shared with
'   earlier releases; the regression harness duplicates them to read the bar
'
'   Option Private Module keeps every procedure out of other VBA projects
'   and out of the macro dialog. Procedures are Public only where another
'   module of the project calls them
'
' UPDATED
'   2026-12-30
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' PRIVATE CONSTANTS
'-------------------------------------------------------------------------------
    Private Const DP_LEASE_BAR_NAME     As String = "__VBA_DATETIMEPICKER_RUNTIME_PROVIDER_LEASE__" 'Application-wide provider lease
    Private Const DP_LEASE_MARKER_TAG   As String = "VBA_DATETIMEPICKER_RUNTIME_LEASE_OWNER"        'Identifies the lease marker control
    Private Const DP_LEASE_AMBIGUOUS    As String = "?"                                             'Sentinel for a lease that cannot be read

'-------------------------------------------------------------------------------
' PRIVATE STATE
'-------------------------------------------------------------------------------
    Private mDP_RuntimeOwnerId          As String               'Ephemeral lease token, non-empty only while this project owns the lease
    Private mDP_LeaseRefusalSilenced    As Boolean              'Test-only: suppress the modal refusal report so entry paths stay drivable
    Private mDP_LeaseRefusalCount       As Long                 'Test-only: refusal reports raised while silenced


'
'-------------------------------------------------------------------------------
'
'                                PROVIDER LEASE
'
'-------------------------------------------------------------------------------
'

Public Sub DP_ForceReleaseProviderLease_Impl()

'
'-------------------------------------------------------------------------------
'                         FORCE RELEASE PROVIDER LEASE
'-------------------------------------------------------------------------------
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
'   Nothing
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
' Author: Daniele Penza
' Updated: 2026-11-21
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME     As String = "DP_ForceReleaseProviderLease"

    Dim LeaseBar        As Object       'Lease command bar

'-------------------------------------------------------------------------------
' FORCE RELEASE
'-------------------------------------------------------------------------------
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
'-------------------------------------------------------------------------------
'                        CLEAR LOCAL OWNER TOKEN (TEST)
'-------------------------------------------------------------------------------
' PURPOSE
'   Drops this project's lease token without touching the lease itself
'
' WHY THIS EXISTS
'   A regression suite cannot load a second VBA project. This reproduces
'   exactly the state a second provider sees, and the state a VBA project reset
'   leaves behind: the lease survives, the local token does not
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Clears mDP_RuntimeOwnerId
'
' ERROR POLICY
'   Does not raise
'
' DEPENDENCIES
'   mDP_RuntimeOwnerId
'
' NOTES
'   THIS IS INTERNAL TEST INFRASTRUCTURE. It is not supported DatePicker API
'   and is classified internal in src/public-surface.json
'
'   It never deletes, creates or rewrites a lease. Clearing a token can only
'   ever make this project less privileged, so a stray call cannot seize
'   ownership or destroy another provider's registrations
'
' Author: Daniele Penza
' Updated: 2026-09-18
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' CLEAR
'-------------------------------------------------------------------------------
    'Drop this project's claim, leaving the lease untouched
        mDP_RuntimeOwnerId = VBA.vbNullString

End Sub

Public Sub M_Lease_Test_SilenceRefusalReport(ByVal Silence As Boolean)

'
'-------------------------------------------------------------------------------
'                       SILENCE THE REFUSAL REPORT (TEST)
'-------------------------------------------------------------------------------
' PURPOSE
'   Suppresses the operator-facing refusal message box and counts refusals
'   instead
'
' WHY THIS EXISTS
'   #37 requires automated coverage of the real entry points under a refused
'   lease. Those paths report refusal through a modal MsgBox, and
'   Application.DisplayAlerts does not suppress VBA.MsgBox, so an unattended
'   regression run would block forever waiting for a click
'
' INPUTS
'   Silence
'     True to count refusals instead of showing the message box
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Stores the reporting mode and resets the refusal counter, so each suite
'   measures its own refusals
'
' ERROR POLICY
'   Does not raise
'
' DEPENDENCIES
'   mDP_LeaseRefusalSilenced
'   mDP_LeaseRefusalCount
'
' NOTES
'   THIS IS INTERNAL TEST INFRASTRUCTURE. It is not supported DatePicker API
'   and is classified internal in src/public-surface.json
'
'   Silencing only affects reporting. Admission itself is unchanged: a refused
'   provider is still refused, and no shared state is mutated either way
'
'   A run that leaves this True would hide genuine conflicts from the operator,
'   so the suite restores it in its exit path
'
' Author: Daniele Penza
' Updated: 2026-09-18
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' SET
'-------------------------------------------------------------------------------
    'Apply the requested reporting mode
        mDP_LeaseRefusalSilenced = Silence
    'Reset the counter so each measurement window starts at zero
        mDP_LeaseRefusalCount = 0

End Sub

Public Function M_Lease_Test_RefusalReportCount() As Long

'
'-------------------------------------------------------------------------------
'                         READ THE REFUSAL COUNT (TEST)
'-------------------------------------------------------------------------------
' PURPOSE
'   Reports how many refusals were raised since reporting was silenced
'
' WHY THIS EXISTS
'   A refusal that is silently skipped and a refusal that never happened look
'   identical from outside. This lets a suite prove the entry path actually
'   refused, rather than merely proving that nothing visible occurred
'
' INPUTS
'   None
'
' RETURNS
'   The number of refusals counted since the last silence call
'
' BEHAVIOR
'   Returns mDP_LeaseRefusalCount unchanged
'
' ERROR POLICY
'   None
'
' DEPENDENCIES
'   mDP_LeaseRefusalCount
'
' NOTES
'   THIS IS INTERNAL TEST INFRASTRUCTURE. It is not supported DatePicker API
'   and is classified internal in src/public-surface.json
'
' Author: Daniele Penza
' Updated: 2026-09-18
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' READ
'-------------------------------------------------------------------------------
    'Report refusals observed while silenced
        M_Lease_Test_RefusalReportCount = mDP_LeaseRefusalCount

End Function

Public Sub M_Lease_ReportRefusal(ByVal EntryPoint As String)

'
'-------------------------------------------------------------------------------
'                             REPORT LEASE REFUSAL
'-------------------------------------------------------------------------------
' PURPOSE
'   Tells the operator why a DatePicker entry point declined to act
'
' WHY THIS EXISTS
'   A refused provider produces no visible change, so without this it would
'   look like the DatePicker simply failed to start
'
' INPUTS
'   EntryPoint
'     Name of the refused entry point, for diagnostics
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Writes a line to the Immediate Window. When reporting is silenced, counts
'   the refusal and returns; otherwise shows a modal message box explaining the
'   conflict and how to recover
'
' ERROR POLICY
'   Does not raise. Reporting errors are suppressed
'
' DEPENDENCIES
'   DP_MSGBOX_TITLE
'   mDP_LeaseRefusalSilenced
'   mDP_LeaseRefusalCount
'
' NOTES
'   An automated suite has to drive the real entry points, and a modal message
'   box would block the run waiting for a human; see
'   M_Lease_Test_SilenceRefusalReport
'
' Author: Daniele Penza
' Updated: 2026-09-18
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' REPORT
'-------------------------------------------------------------------------------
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
'-------------------------------------------------------------------------------
'                          REPORT SETTING NOT APPLIED
'-------------------------------------------------------------------------------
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
' Author: Daniele Penza
' Updated: 2026-11-14
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME     As String = "M_DP_Lease.M_Lease_ReportSettingNotApplied"

    Dim LeaseOwner      As String       'Lease owner as read now

'-------------------------------------------------------------------------------
' CLASSIFY
'-------------------------------------------------------------------------------
    'Never let reporting raise into a setter that has already saved its value
        On Error Resume Next
    'Read the lease. No bar is the only free answer; an unreadable lease is held
        LeaseOwner = M_Lease_ReadOwner()

'-------------------------------------------------------------------------------
' REPORT
'-------------------------------------------------------------------------------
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

Public Function M_Lease_EnsureAdmitted( _
    ByVal EntryPoint As String, _
    Optional ByVal ReportToUser As Boolean = True) As Boolean
'
'-------------------------------------------------------------------------------
'                           ENSURE RUNTIME ADMISSION
'-------------------------------------------------------------------------------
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
' Author: Daniele Penza
' Updated: 2026-08-25
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME     As String = "M_Lease_EnsureAdmitted"

'-------------------------------------------------------------------------------
' ADMIT
'-------------------------------------------------------------------------------
    'Acquire the lease, or confirm this project already holds it
        If M_Lease_TryAcquire() Then
            M_Lease_EnsureAdmitted = True
            Exit Function
        End If

'-------------------------------------------------------------------------------
' REFUSE
'-------------------------------------------------------------------------------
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

Private Function M_Lease_NewOwnerId() As String

'
'-------------------------------------------------------------------------------
'                             NEW RUNTIME OWNER ID
'-------------------------------------------------------------------------------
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
' Author: Daniele Penza
' Updated: 2026-12-30
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' GENERATE
'-------------------------------------------------------------------------------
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
'-------------------------------------------------------------------------------
'                              GET LOCAL OWNER ID
'-------------------------------------------------------------------------------
' PURPOSE
'   Returns the lease token this project holds, or an empty string
'
' WHY THIS EXISTS
'   M_DP_GridIcon and M_DP_ContextMenu stamp their icons and entries with the
'   lease token. Reading it through this function keeps the lease state owned
'   by this module (#57, #59)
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
' Author: Daniele Penza
' Updated: 2026-11-21
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' RETURN VALUE
'-------------------------------------------------------------------------------
    'Return the local owner token
        M_Lease_LocalOwnerId = mDP_RuntimeOwnerId

End Function

Private Function M_Lease_GetBar() As Object

'
'-------------------------------------------------------------------------------
'                                 GET LEASE BAR
'-------------------------------------------------------------------------------
' PURPOSE
'   Returns the lease command bar, or Nothing when no bar of that name exists
'
' WHY THIS EXISTS
'   Every lease read and release starts from the bar, and resolving it by name
'   raises when it does not exist
'
' INPUTS
'   None
'
' RETURNS
'   The lease command bar
'
'   Nothing when no bar named DP_LEASE_BAR_NAME exists
'
' BEHAVIOR
'   Resolves the bar by name and suppresses the lookup error
'
' ERROR POLICY
'   Does not raise
'
' DEPENDENCIES
'   Excel.Application.CommandBars
'   DP_LEASE_BAR_NAME
'
' NOTES
'   Resolving by name never creates anything: absence is an ordinary answer
'
' Author: Daniele Penza
' Updated: 2026-09-18
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' RESOLVE
'-------------------------------------------------------------------------------
    'Suppress the error raised when the bar does not exist
        On Error Resume Next
    'Set safe default result
        Set M_Lease_GetBar = Nothing
    'Attempt to resolve the lease bar
        Set M_Lease_GetBar = Excel.Application.CommandBars(DP_LEASE_BAR_NAME)
    'Clear any suppressed lookup error
        Err.Clear

End Function

Public Function M_Lease_ReadOwner() As String

'
'-------------------------------------------------------------------------------
'                               READ LEASE OWNER
'-------------------------------------------------------------------------------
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
' Author: Daniele Penza
' Updated: 2026-08-23
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME     As String = "M_DP_Lease.M_Lease_ReadOwner"

    Dim LeaseBar        As Object       'Resolved lease command bar
    Dim Ctl             As Object       'Current control while scanning
    Dim FoundToken      As String       'Token read from the marker
    Dim FoundCount      As Long         'Markers found

'-------------------------------------------------------------------------------
' READ
'-------------------------------------------------------------------------------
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
'-------------------------------------------------------------------------------
'                       RECLAIM A VANISHED PROVIDER LEASE
'-------------------------------------------------------------------------------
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
'   It then acquires the free lease, with the token it already holds, through
'   the silent admission path. A lease held by another provider, or unreadable,
'   is never taken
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
' Author: Daniele Penza
' Updated: 2026-11-21
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECIDE
'-------------------------------------------------------------------------------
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

'-------------------------------------------------------------------------------
' RECLAIM
'-------------------------------------------------------------------------------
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
'-------------------------------------------------------------------------------
'                                IS LEASE OWNER
'-------------------------------------------------------------------------------
' PURPOSE
'   Reports whether this VBA project currently holds the runtime lease
'
' WHY THIS EXISTS
'   Holding a local token is not proof of ownership. A project reset clears the
'   token, and another provider's lease carries a different one
'
' INPUTS
'   None
'
' RETURNS
'   True when this project holds a token and the lease carries that same token
'
'   False otherwise, including when the lease cannot be read
'
' BEHAVIOR
'   Returns False when no local token exists; otherwise compares the token with
'   the owner read from the lease
'
' ERROR POLICY
'   Does not raise
'
' DEPENDENCIES
'   mDP_RuntimeOwnerId
'   M_Lease_ReadOwner
'
' NOTES
'   Both halves must agree: this project must hold a token, and the lease must
'   still carry that same token
'
' Author: Daniele Penza
' Updated: 2026-09-18
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' COMPARE
'-------------------------------------------------------------------------------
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

Public Function M_Lease_IsOwnToken(ByVal OwnerToken As String) As Boolean

'
'-------------------------------------------------------------------------------
'                           IS THIS COPY'S OWN TOKEN
'-------------------------------------------------------------------------------
' PURPOSE
'   Returns whether an owner token is the one this copy holds
'
' WHY THIS EXISTS
'   A project that holds no token owns nothing. Comparing two empty strings
'   would make every entry or icon without a token look like its own
'
' INPUTS
'   OwnerToken
'     Token read from a right-click entry or a grid icon
'
' RETURNS
'   True when this copy holds a token and the given one is the same
'
' BEHAVIOR
'   Compares the given token with the local owner token
'
' ERROR POLICY
'   Does not raise
'
' DEPENDENCIES
'   mDP_RuntimeOwnerId
'
' NOTES
'   Reads no command bar, so high-frequency paths can call it
'
' Author: Daniele Penza
' Updated: 2026-12-30
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' COMPARE
'-------------------------------------------------------------------------------
    'Without a token of its own this copy owns nothing
        If VBA.LenB(mDP_RuntimeOwnerId) = 0 Then Exit Function
    'Compare the given token with it
        M_Lease_IsOwnToken = _
            (VBA.StrComp(OwnerToken, mDP_RuntimeOwnerId, vbBinaryCompare) = 0)

End Function

Public Function M_Lease_IsHeldByOther() As Boolean

'
'-------------------------------------------------------------------------------
'                       IS THE LEASE HELD BY ANOTHER COPY
'-------------------------------------------------------------------------------
' PURPOSE
'   Returns whether a copy other than this one holds the runtime lease
'
' WHY THIS EXISTS
'   Only one copy at a time is admitted to the runtime. What an unknown token
'   marks is a leftover while nobody else runs, and may be in use while
'   somebody does, so every removal rule starts from this answer (#14)
'
' INPUTS
'   None
'
' RETURNS
'   True when the lease carries another token, or cannot be read
'   False when this copy holds the lease, or no lease exists
'
' BEHAVIOR
'   Reads the lease owner once and compares it with the local token
'
' ERROR POLICY
'   Does not raise
'
' DEPENDENCIES
'   M_Lease_ReadOwner
'   M_Lease_IsOwnToken
'
' NOTES
'   An unreadable lease counts as held by another copy, so callers fail closed
'
' Author: Daniele Penza
' Updated: 2026-12-30
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME As String = "M_DP_Lease.M_Lease_IsHeldByOther"    'Current procedure name

    Dim CurrentOwner            As String   'Owner token the lease carries now

'-------------------------------------------------------------------------------
' COMPARE
'-------------------------------------------------------------------------------
    'No lease means that nobody holds it
        CurrentOwner = M_Lease_ReadOwner()
        If VBA.LenB(CurrentOwner) = 0 Then Exit Function
    'A lease this copy cannot prove its own belongs to another
        M_Lease_IsHeldByOther = Not M_Lease_IsOwnToken(CurrentOwner)

End Function

Public Function M_Lease_MayRemove(ByVal OwnerToken As String) As Boolean

'
'-------------------------------------------------------------------------------
'                       MAY THIS COPY REMOVE THE RESOURCE
'-------------------------------------------------------------------------------
' PURPOSE
'   Returns whether this copy may remove a right-click entry or a grid icon that
'   carries the given owner token
'
' WHY THIS EXISTS
'   The entry tag and the icon name identify the product, not the copy. Removing
'   by them alone deletes what belongs to whichever copy is running, so the
'   token decides (#14)
'
' INPUTS
'   OwnerToken
'     Token read from the entry or the icon. Empty for one created by a release
'     without tokens
'
' RETURNS
'   True when the token is this copy's own, or when no other copy holds the
'   runtime lease
'   False when another copy holds the lease, or the lease cannot be read
'
' BEHAVIOR
'   Allows this copy's own token at any time, without reading the lease. Allows
'   any other token when this copy owns the lease or no lease exists
'
' ERROR POLICY
'   Does not raise
'
' DEPENDENCIES
'   M_Lease_IsOwnToken
'   M_Lease_IsHeldByOther
'
' NOTES
'   While this copy holds the lease, or nobody does, another token or none was
'   left by a copy that no longer runs, so it marks a leftover
'
'   Under the lease of another copy everything that is not this copy's own
'   stays, including what has no token: the lease holder can be an earlier
'   release, whose live right-click entry has none
'
' Author: Daniele Penza
' Updated: 2026-12-30
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECIDE
'-------------------------------------------------------------------------------
    'What this copy created can always be removed
        If M_Lease_IsOwnToken(OwnerToken) Then
            M_Lease_MayRemove = True
    'Anything else is a leftover only while no other copy runs
        Else
            M_Lease_MayRemove = Not M_Lease_IsHeldByOther()
        End If

End Function

Public Function M_Lease_TryAcquire() As Boolean

'
'-------------------------------------------------------------------------------
'                            ACQUIRE PROVIDER LEASE
'-------------------------------------------------------------------------------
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
'   A project that still holds a token claims the lease with that token. A
'   project without one generates a new token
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
'   A retained token is reused because the right-click entries and grid icons of
'   this project carry it. The lease bar exists per window, so it can be absent
'   from the active window while the project still runs; a new token there would
'   make the project's own icons, and its lease in the other windows, look like
'   another copy's (#14)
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
' Author: Daniele Penza
' Updated: 2026-12-30
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME     As String = "M_DP_Lease.M_Lease_TryAcquire"

    Dim CurrentOwner    As String       'Owner token currently on the lease
    Dim Candidate       As String       'Token this attempt would claim
    Dim LeaseBar        As Object       'Lease command bar
    Dim Marker          As Object       'Marker control
    Dim CreatedBar      As Boolean      'True when this attempt created the bar

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
    'Never let acquisition raise into startup
        On Error Resume Next
    'Set safe default result
        M_Lease_TryAcquire = False

'-------------------------------------------------------------------------------
' CLASSIFY THE EXISTING LEASE
'-------------------------------------------------------------------------------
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

'-------------------------------------------------------------------------------
' CREATE THE LEASE
'-------------------------------------------------------------------------------
    'Claim with the token this project still holds, or with a new one
        Candidate = mDP_RuntimeOwnerId
        If VBA.LenB(Candidate) = 0 Then Candidate = M_Lease_NewOwnerId()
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

'-------------------------------------------------------------------------------
' WRITE THE MARKER
'-------------------------------------------------------------------------------
    'Add one hidden temporary control to carry ownership
        Set Marker = LeaseBar.Controls.Add(Temporary:=True)
        If Not Marker Is Nothing Then
            Marker.Tag = DP_LEASE_MARKER_TAG
            Marker.Parameter = Candidate
            Marker.Visible = False
        End If
        Set Marker = Nothing

'-------------------------------------------------------------------------------
' VERIFY BEFORE CLAIMING
'-------------------------------------------------------------------------------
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

'-------------------------------------------------------------------------------
' EXIT PROCEDURE
'-------------------------------------------------------------------------------
    'Release object references
        Set Marker = Nothing
        Set LeaseBar = Nothing
    'Clear any suppressed acquisition error
        Err.Clear

End Function

Public Function M_Lease_TryRelease( _
    ByRef ErrorNumber As Long, _
    ByRef ErrorDescription As String) As Boolean
'
'-------------------------------------------------------------------------------
'                     RELEASE THE PROVIDER LEASE, VERIFIED
'-------------------------------------------------------------------------------
' PURPOSE
'   Releases the provider lease only when its deletion can be verified, and
'   retains the local ownership token whenever it cannot
'
' WHY THIS EXISTS
'   This is the defect #50 was filed for. Release cleared the local token
'   whether or not the lease bar was actually deleted, so a failed teardown
'   surrendered the proof of ownership while the lease survived. No project
'   could then release it, and every guarded entry point refused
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
'   Treats a missing local token and an already-free lease as released.
'   Refuses when the current owner no longer matches the retained token.
'   Otherwise deletes the bar and re-reads the owner, clearing the local token
'   only once the lease reads as free
'
' ERROR POLICY
'   Never raises outward
'
' DEPENDENCIES
'   mDP_RuntimeOwnerId
'   M_Lease_ReadOwner
'   M_Lease_GetBar
'
' NOTES
'   The ambiguous-owner refusal matters as much as the verification. A lease
'   whose owner token has changed belongs to someone else, and deleting it
'   would be the same class of defect as deleting an unowned grid-icon shape
'
'   Every failure path leaves mDP_RuntimeOwnerId intact, so a later retry still
'   has the proof it needs
'
'   Moved from M_DP_Runtime.M_Lifecycle_TryReleaseLease so the token is
'   written only here (#59). The lifecycle keeps its Lease.Delete fault seam
'   in front of this call
'
' Author: Daniele Penza
' Updated: 2026-12-04
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME     As String = "M_DP_Lease.M_Lease_TryRelease"

    Dim CurrentOwner    As String       'Owner token the lease carries now
    Dim LeaseBar        As Object       'Lease command bar

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
    'Route failures to the Failed handler
        On Error GoTo Failed
    'Set safe default outputs
        ErrorNumber = 0
        ErrorDescription = VBA.vbNullString

'-------------------------------------------------------------------------------
' CLASSIFY THE LEASE
'-------------------------------------------------------------------------------
    'Nothing to release when this project holds no token
        If VBA.LenB(mDP_RuntimeOwnerId) = 0 Then
            M_Lease_TryRelease = True
            Exit Function
        End If
    'A lease that is already gone only needs the local token cleared
        CurrentOwner = M_Lease_ReadOwner()
        If VBA.LenB(CurrentOwner) = 0 Then
            mDP_RuntimeOwnerId = VBA.vbNullString
            M_Lease_TryRelease = True
            Exit Function
        End If
    'Never delete a lease that carries another token
        If VBA.StrComp(CurrentOwner, mDP_RuntimeOwnerId, vbBinaryCompare) <> 0 Then
            ErrorNumber = vbObjectError + 2717
            ErrorDescription = "Provider lease owner is ambiguous or no longer matches the retained local token"
            Exit Function
        End If

'-------------------------------------------------------------------------------
' RESOLVE THE LEASE BAR
'-------------------------------------------------------------------------------
    'A bar that cannot be resolved is released only when the lease reads as free
        Set LeaseBar = M_Lease_GetBar()
        If LeaseBar Is Nothing Then
            CurrentOwner = M_Lease_ReadOwner()
            If VBA.LenB(CurrentOwner) = 0 Then
                mDP_RuntimeOwnerId = VBA.vbNullString
                M_Lease_TryRelease = True
            Else
                ErrorNumber = vbObjectError + 2718
                ErrorDescription = "Provider lease could not be resolved for verified deletion"
            End If
            Exit Function
        End If

'-------------------------------------------------------------------------------
' DELETE AND VERIFY
'-------------------------------------------------------------------------------
    'Delete the bar
        LeaseBar.Delete
        Set LeaseBar = Nothing
    'Clear the token only once the lease reads as free
        CurrentOwner = M_Lease_ReadOwner()
        If VBA.LenB(CurrentOwner) = 0 Then
            mDP_RuntimeOwnerId = VBA.vbNullString
            M_Lease_TryRelease = True
        Else
            ErrorNumber = vbObjectError + 2719
            ErrorDescription = "Provider lease deletion did not produce a verified free lease"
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
    'Release the bar reference and report the failure without raising
        Set LeaseBar = Nothing
        Err.Clear
        M_Lease_TryRelease = False

End Function

Public Sub M_Lease_Release()

'
'-------------------------------------------------------------------------------
'                          RELEASE THE PROVIDER LEASE
'-------------------------------------------------------------------------------
' PURPOSE
'   Attempts the verified release of the provider lease and logs a retained
'   lease
'
' WHY THIS EXISTS
'   The lease release is part of the shutdown transaction, but the operation is
'   also reachable on its own, for example from the regression harness
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Delegates to M_Lease_TryRelease and writes a diagnostic when the lease is
'   retained rather than released
'
' ERROR POLICY
'   Never raises outward
'
' DEPENDENCIES
'   M_Lease_TryRelease
'
' NOTES
'   Retention is not failure. A lease that could not be verifiably deleted is
'   deliberately kept, along with the local ownership token, so a later retry
'   still has the proof it needs. Before #50 this cleared the token regardless,
'   which stranded the lease beyond any project's reach
'
'   The outcome is observable through M_Lifecycle_Test_HasLocalOwnerToken rather
'   than from this routine, which reports nothing to its caller
'
'   It calls M_Lease_TryRelease directly, so the lifecycle Lease.Delete fault
'   seam does not apply here; only the shutdown transaction consults it (#59)
'
' Author: Daniele Penza
' Updated: 2026-12-04
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME         As String = "M_DP_Lease.M_Lease_Release"

    Dim ErrorNumber         As Long             'Release error number
    Dim ErrorDescription    As String           'Release error description

'-------------------------------------------------------------------------------
' RELEASE
'-------------------------------------------------------------------------------
    'Attempt the verified release and log a retained lease
        If Not M_Lease_TryRelease(ErrorNumber, ErrorDescription) Then
            Debug.Print "M_Lease_Release | Retained | Error=" & _
                VBA.CStr(ErrorNumber) & " | " & ErrorDescription
        End If

End Sub
