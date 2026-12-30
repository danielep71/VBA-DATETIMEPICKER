Attribute VB_Name = "M_DP_Lease"

Option Explicit
Option Private Module

'
'-------------------------------------------------------------------------------
' MODULE: M_DP_Lease
'-------------------------------------------------------------------------------
' PURPOSE
'   Owns this project's runtime lease: its owner token, its entry in the list of
'   running copies, entry-point admission, refusal reports, and the rules on
'   what this copy may serve, bind or remove
'
' WHY THIS EXISTS
'   Several copies of the DatePicker can run in one Excel session. They share
'   the keyboard shortcut, the right-click menus and the worksheets, so each
'   one has to know which workbook it serves and what belongs to another copy
'   (#14). One module owns the token and every rule on it (#59)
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
'     - M_Lease_TryAcquire, M_Lease_IsOwner, M_Lease_IsBlocked and
'       M_Lease_TryReclaimVanished
'     - M_Lease_ServesWorkbook and M_Lease_ServesActiveWorkbook, the one rule
'       on which copy reacts in a workbook
'     - M_Lease_ShortcutHolder and M_Lease_TrySetShortcutHolder, the record of
'       the copy that bound the shortcut key
'     - M_Lease_IsOwnToken and M_Lease_MayRemove, the one rule on whose
'       registration this copy may remove
'     - M_Lease_RemoveDeadEntries, which drops the copies that closed
'     - M_Lease_RefreshHostName, which keeps the entry valid after the workbook
'       is saved under another name
'     - M_Lease_TryRelease, the verified release, with M_Lease_Release and
'       DP_ForceReleaseProviderLease_Impl
'     - the refusal and setting-not-applied reports
'     - the M_Lease_Test_* seams used by the regression harness
'
' ERROR POLICY
'   Each procedure documents its own policy
'
' DEPENDENCIES
'   M_DP_Registry, which stores the entries of all copies
'   M_DP_Captions (DP_MSGBOX_TITLE)
'
' NOTES
'   A copy holds the lease while it has an entry in the registry, and several
'   copies can hold one at the same time (#14). A copy is refused only while a
'   release before v1.4.0 shows its lease, or when the registry cannot be
'   interpreted. On the Mac a second copy is still refused
'
'   An entry names the workbook that contains the copy. Two open workbooks
'   cannot have the same name, so the entry with this workbook's name is this
'   copy's own, even after a VBA reset cleared the token. That is how a copy
'   finds its lease again
'
'   Option Private Module keeps every procedure out of other VBA projects
'   and out of the macro dialog. Procedures are Public only where another
'   module of the project calls them
'
' UPDATED
'   2027-01-01
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' PRIVATE STATE
'-------------------------------------------------------------------------------
    Private mDP_RuntimeOwnerId          As String               'Ephemeral lease token, non-empty only while this project owns the lease
    Private mDP_LeaseRefusalSilenced    As Boolean              'Test-only: suppress the modal refusal report so entry paths stay drivable
    Private mDP_LeaseRefusalCount       As Long                 'Test-only: refusal reports raised while silenced
    Private mDP_LeaseTestHostName       As String               'Test-only: workbook name this project identifies itself by, empty for the real one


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
'   M_Registry_Delete
'
' NOTES
'   Internal code calls this procedure, never the facade wrapper
'
' Author: Daniele Penza
' Updated: 2026-12-31
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME     As String = "DP_ForceReleaseProviderLease"

'-------------------------------------------------------------------------------
' FORCE RELEASE
'-------------------------------------------------------------------------------
    'Never let a recovery action raise
        On Error Resume Next
    'Delete every entry whoever owns it, and the marker
        If M_Registry_Delete() Then
            Debug.Print PROC_NAME & " | Provider lease released by operator request"
        Else
            Debug.Print PROC_NAME & " | No provider lease was present"
        End If
    'Drop this project's claim as well
        mDP_RuntimeOwnerId = VBA.vbNullString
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
'   A regression suite cannot reset its own VBA project. This reproduces the
'   state a reset leaves behind: the lease survives, the local token does not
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
'   It never deletes, creates or rewrites a lease. A project with an entry of
'   its own finds the token again there, as it does after a real reset. To stand
'   in for a second copy, combine it with M_Lease_Test_SetHostName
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

Public Sub M_Lease_Test_SetHostName(ByVal HostName As String)

'
'-------------------------------------------------------------------------------
'                           SET THE HOST NAME (TEST)
'-------------------------------------------------------------------------------
' PURPOSE
'   Makes this project identify itself by another workbook name
'
' WHY THIS EXISTS
'   A regression suite cannot load a second VBA project. With another name, and
'   without its token, this project is refused exactly as a second copy is: the
'   entry it registered before belongs to a workbook that is open and is not its
'   own
'
' INPUTS
'   HostName
'     Workbook name to use. Empty returns to the name of this workbook
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Stores the name M_Lease_HostName returns
'
' ERROR POLICY
'   Does not raise
'
' DEPENDENCIES
'   mDP_LeaseTestHostName
'
' NOTES
'   THIS IS INTERNAL TEST INFRASTRUCTURE. It is not supported DatePicker API and
'   is classified internal in src/public-surface.json
'
'   It writes nothing to the registry. A name set and forgotten lasts until the
'   VBA project is reset
'
' Author: Daniele Penza
' Updated: 2026-12-31
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' APPLY
'-------------------------------------------------------------------------------
    'Use the given name, or return to the real one
        mDP_LeaseTestHostName = HostName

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
'   the refusal and returns; otherwise shows a modal message box
'
'   The message depends on the reason: a session this copy cannot join, or a
'   copy that is simply not running
'
' ERROR POLICY
'   Does not raise. Reporting errors are suppressed
'
' DEPENDENCIES
'   M_Lease_IsBlocked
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
' Updated: 2027-01-01
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' REPORT
'-------------------------------------------------------------------------------
    'Never let reporting raise into a refusal
        On Error Resume Next
    'Record the refusal for diagnostics
        Debug.Print EntryPoint & " | Refused | This copy is not running, or " & _
            "cannot join the copies of this Excel session"
    'Count and return without the modal when a regression run has silenced
    'reporting. An automated suite has to drive the real entry points, and a
    'modal message box would block the run waiting for a human
        If mDP_LeaseRefusalSilenced Then
            mDP_LeaseRefusalCount = mDP_LeaseRefusalCount + 1
            Err.Clear
            Exit Sub
        End If
    'Say why this copy cannot join the session
        If M_Lease_IsBlocked() Then
            MsgBox _
                "This copy of the Date / Time Picker cannot run together with another " & _
                "copy that is active in this Excel session, or the list of running " & _
                "copies could not be read." & VBA.vbCrLf & VBA.vbCrLf & _
                "Copies from version 1.4.0 on can run together. An earlier version " & _
                "must run alone." & VBA.vbCrLf & VBA.vbCrLf & _
                "Close the workbook or add-in that contains the earlier version, then " & _
                "try again." & VBA.vbCrLf & VBA.vbCrLf & _
                "If you are certain no other copy is running, restart Excel or run:" & _
                VBA.vbCrLf & VBA.vbCrLf & _
                "    DP_ForceReleaseProviderLease", _
                vbExclamation Or vbOKOnly, _
                DP_MSGBOX_TITLE
    'Nothing stops this copy; it was not started, or could not be registered
        Else
            MsgBox _
                "This copy of the Date / Time Picker is not running." & _
                VBA.vbCrLf & VBA.vbCrLf & _
                "Run DP_Start and try again. If this message comes back, restart Excel.", _
                vbExclamation Or vbOKOnly, _
                DP_MSGBOX_TITLE
        End If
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
'   application-wide Excel state. Only a copy that is running may do that, so a
'   setter in any other copy saves the value and stops (#194). Whoever called it
'   still needs to know whether this copy cannot run at all or has not been
'   started yet
'
' INPUTS
'   EntryPoint
'     Name of the calling setter, for the report and diagnostics
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   When this copy cannot join the session, reports through
'   M_Lease_ReportRefusal, exactly as a refused entry point does. Otherwise
'   writes one line to the Immediate Window and shows nothing
'
' ERROR POLICY
'   Does not raise. The setting has already been saved, and reporting must not
'   turn that into a failure
'
' DEPENDENCIES
'   M_Lease_IsBlocked
'   M_Lease_ReportRefusal
'
' NOTES
'   Call it only after M_Lease_IsOwner returned False. It never acquires,
'   reclaims or releases a lease: a setter is not a start path
'
'   Not being started is the ordinary state before DP_Start, for example in a
'   host that sets its integration preferences in Workbook_Open and then starts
'   the runtime. That is not a conflict, whatever other copies are running, so
'   it shows no message box. DP_Start reads the saved value and applies it
'
'   A copy whose entry was deleted while it held its token (#113) also sees no
'   lease here. The setter does not reclaim it; the next workbook or selection
'   event does
'
' Author: Daniele Penza
' Updated: 2027-01-01
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' REPORT
'-------------------------------------------------------------------------------
    'Never let reporting raise into a setter that has already saved its value
        On Error Resume Next
    'This copy cannot run here: refuse visibly, as the entry points do
        If M_Lease_IsBlocked() Then
            M_Lease_ReportRefusal EntryPoint
    'This copy is not running: note it without interrupting the caller
        Else
            Debug.Print EntryPoint & " | Not applied | Setting saved; this copy is " & _
                "not running, so its next DP_Start applies it"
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
'   False when this copy cannot join the session: a release before v1.4.0 shows
'   its lease, or the registry cannot be interpreted or written
'
' BEHAVIOR
'   Delegates to M_Lease_TryAcquire, which is idempotent for a running copy and
'   admits others beside it. Reports refusal once at the refusing entry point
'
' ERROR POLICY
'   Does not raise. Refusal is an ordinary answer the caller acts on
'
' DEPENDENCIES
'   M_Lease_TryAcquire
'   M_Lease_ReportRefusal
'
' NOTES
'   Refusal performs no shared-state mutation. M_Lease_TryAcquire only writes
'   the registry when it admits this project, so a refused copy leaves the
'   registrations of other copies and the caller's Application.EnableEvents
'   state untouched
'
'   Delegating entry points must not call this a second time. DP_Click and
'   Ribbon_ShowPicker reach DP_Show, which is the shared boundary, so a single
'   refusal produces a single report
'
' Author: Daniele Penza
' Updated: 2027-01-01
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

Private Function M_Lease_HostName() As String

'
'-------------------------------------------------------------------------------
'                              HOST WORKBOOK NAME
'-------------------------------------------------------------------------------
' PURPOSE
'   Returns the workbook name this project identifies itself by
'
' WHY THIS EXISTS
'   The name decides which entry of the registry is this project's own
'
' INPUTS
'   None
'
' RETURNS
'   ThisWorkbook.Name, or the name a regression suite has set
'
' BEHAVIOR
'   Returns the test name when there is one
'
' ERROR POLICY
'   Has no handler. Reading the name does not raise
'
' DEPENDENCIES
'   mDP_LeaseTestHostName
'   ThisWorkbook
'
' NOTES
'   None
'
' Author: Daniele Penza
' Updated: 2026-12-31
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' RETURN VALUE
'-------------------------------------------------------------------------------
    'Prefer the name a regression suite has set
        If VBA.LenB(mDP_LeaseTestHostName) > 0 Then
            M_Lease_HostName = mDP_LeaseTestHostName
        Else
            M_Lease_HostName = ThisWorkbook.Name
        End If

End Function

Private Function M_Lease_HostKind() As String

'
'-------------------------------------------------------------------------------
'                              HOST WORKBOOK KIND
'-------------------------------------------------------------------------------
' PURPOSE
'   Returns whether this project lives in an add-in or in a workbook
'
' WHY THIS EXISTS
'   The registry keeps the kind of every copy, so that a later rule can prefer
'   the add-in
'
' INPUTS
'   None
'
' RETURNS
'   DP_REGISTRY_KIND_ADDIN or DP_REGISTRY_KIND_WORKBOOK
'
' BEHAVIOR
'   Reads the IsAddin property of the host workbook
'
' ERROR POLICY
'   Has no handler. Reading the property does not raise
'
' DEPENDENCIES
'   ThisWorkbook
'   M_DP_Registry (DP_REGISTRY_KIND_ADDIN, DP_REGISTRY_KIND_WORKBOOK)
'
' NOTES
'   None
'
' Author: Daniele Penza
' Updated: 2026-12-31
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' RETURN VALUE
'-------------------------------------------------------------------------------
    'An add-in serves workbooks other than its own
        If ThisWorkbook.IsAddin Then
            M_Lease_HostKind = DP_REGISTRY_KIND_ADDIN
        Else
            M_Lease_HostKind = DP_REGISTRY_KIND_WORKBOOK
        End If

End Function

Private Function M_Lease_FindOwnEntry(ByRef State As DP_RegistryState) As Long

'
'-------------------------------------------------------------------------------
'                          FIND THIS COPY'S OWN ENTRY
'-------------------------------------------------------------------------------
' PURPOSE
'   Returns the position of this project's entry in the registry
'
' WHY THIS EXISTS
'   A VBA reset clears the token while the entry stays. Without a way back, the
'   project that wrote the entry was refused by it until Excel was restarted,
'   and its grid icon stayed on the sheet (#14)
'
' INPUTS
'   State
'     Registry state that was read. Read again when the entry was rewritten
'
' RETURNS
'   The position, from 1, or 0 when this project has no entry
'
' BEHAVIOR
'   Looks for the token this project holds, and brings the entry up to date when
'   the workbook has another name by now. Failing that, looks for the entry with
'   this workbook's name and takes its token over
'
' ERROR POLICY
'   Has no handler: an error reaches the caller
'
' DEPENDENCIES
'   mDP_RuntimeOwnerId
'   M_Lease_HostName
'   M_Lease_RefreshHostName
'   M_Registry_Read
'   M_Registry_IndexOfToken
'   M_Registry_IndexOfHost
'
' NOTES
'   Two open workbooks cannot have the same name. An entry with this workbook's
'   name was therefore written by this project before a reset, or by an earlier
'   session of the same workbook that closed without DP_Stop. Both are this
'   project's to continue
'
'   With the token come the right-click entry and the grid icons that carry it
'
'   A state that is not verified has no entries, so it is never adopted
'
' Author: Daniele Penza
' Updated: 2026-12-31
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME     As String = "M_DP_Lease.M_Lease_FindOwnEntry"   'Current procedure name

    Dim EntryIndex      As Long         'Position of this project's entry

'-------------------------------------------------------------------------------
' FIND
'-------------------------------------------------------------------------------
    'The token identifies the entry while this project remembers it
        If VBA.LenB(mDP_RuntimeOwnerId) > 0 Then
            EntryIndex = M_Registry_IndexOfToken(State, mDP_RuntimeOwnerId)
        End If
    'A rename that raised no save event is caught here (#14)
        If EntryIndex > 0 Then
            If VBA.StrComp( _
                State.Hosts(EntryIndex), M_Lease_HostName(), vbBinaryCompare) <> 0 Then
                M_Lease_RefreshHostName
                M_Registry_Read State
                EntryIndex = M_Registry_IndexOfToken(State, mDP_RuntimeOwnerId)
            End If
        End If
    'The workbook name identifies it after a reset; the token comes back with it
        If EntryIndex = 0 Then
            EntryIndex = M_Registry_IndexOfHost(State, M_Lease_HostName())
            If EntryIndex > 0 Then
                mDP_RuntimeOwnerId = State.Tokens(EntryIndex)
                Debug.Print PROC_NAME & " | This copy found its own lease again"
            End If
        End If

'-------------------------------------------------------------------------------
' RETURN VALUE
'-------------------------------------------------------------------------------
    'Return the position, or 0
        M_Lease_FindOwnEntry = EntryIndex

End Function

Public Function M_Lease_IsBlocked() As Boolean

'
'-------------------------------------------------------------------------------
'                             IS THIS COPY KEPT OUT
'-------------------------------------------------------------------------------
' PURPOSE
'   Reports whether something in this Excel session keeps this copy from running
'
' WHY THIS EXISTS
'   Not running and not allowed to run are different answers. The first is cured
'   by DP_Start; the second needs the operator, and only it deserves a message
'   box
'
' INPUTS
'   None
'
' RETURNS
'   True when the registry cannot be interpreted, or when a release before
'   v1.4.0 shows its lease in the active window and this copy has no entry
'
'   False while this copy runs, and when nothing keeps it from starting
'
' BEHAVIOR
'   Reads the registry and looks for this copy's own entry first. Only a copy
'   without one looks for the lease of an earlier release
'
' ERROR POLICY
'   Does not raise. What cannot be read counts as a reason to stay out
'
' DEPENDENCIES
'   M_Lease_FindOwnEntry
'   M_Registry_Read
'   M_Registry_RemoveDeadEntries
'   M_Registry_IsLegacyLeaseVisible
'
' NOTES
'   A registry this component cannot interpret belongs to something, and
'   treating it as free would be exactly the destruction #37 exists to prevent
'
'   On the Mac the registry is kept on a command bar, which is not the same in
'   every window. Several copies cannot rely on it, so there another running
'   copy also keeps this one out
'
'   Reading changes no entry but this copy's own, whose workbook name it brings
'   up to date. It can restore this copy's token after a VBA reset; see
'   M_Lease_FindOwnEntry
'
' Author: Daniele Penza
' Updated: 2027-01-01
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME     As String = "M_DP_Lease.M_Lease_IsBlocked"  'Current procedure name

    Dim State           As DP_RegistryState     'Registered copies

'-------------------------------------------------------------------------------
' DECIDE
'-------------------------------------------------------------------------------
    'A registry that cannot be interpreted admits nobody
        M_Registry_Read State
        If Not State.IsVerified Then
            M_Lease_IsBlocked = True
            Exit Function
        End If
    'A copy that is registered is already in
        If M_Lease_FindOwnEntry(State) > 0 Then Exit Function
    'An earlier release is not in the registry; its lease bar is
        M_Lease_IsBlocked = M_Registry_IsLegacyLeaseVisible()

'-------------------------------------------------------------------------------
' KEEP THE MAC TO ONE COPY
'-------------------------------------------------------------------------------
    #If Mac Then
        'Without a list that every window shares, copies still take turns
            M_Registry_RemoveDeadEntries State, VBA.vbNullString
            If State.EntryCount > 0 Then M_Lease_IsBlocked = True
    #End If

End Function

Public Function M_Lease_TryReclaimVanished(ByVal EntryPoint As String) As Boolean

'
'-------------------------------------------------------------------------------
'                       RECLAIM A VANISHED PROVIDER LEASE
'-------------------------------------------------------------------------------
' PURPOSE
'   Restores ownership for a project whose entry disappeared from the registry
'   while it still held its owner token
'
' WHY THIS EXISTS
'   Through v1.3.0 the lease was a command bar, which could be missing from the
'   window in front while its owner still ran (#113). In the registry an entry
'   disappears only when DP_ForceReleaseProviderLease deletes it. Without this,
'   its owner could then neither restore its menu nor stop cleanly
'
' INPUTS
'   EntryPoint
'     Name of the calling entry point, for diagnostics
'
' RETURNS
'   True when this project had lost its entry and has it back
'
' BEHAVIOR
'   Does nothing unless this project holds a token and has no entry. It then
'   registers again, with the token it already holds, through the silent
'   admission path. Other copies that are registered stay as they are
'
'   Does nothing either while this copy is kept out of the session
'
' ERROR POLICY
'   Never raises. Returns False on any failure
'
' DEPENDENCIES
'   mDP_RuntimeOwnerId
'   M_Lease_IsOwner
'   M_Lease_IsBlocked
'   M_Lease_EnsureAdmitted
'
' NOTES
'   This is the admission any copy may ask for, restricted to one that already
'   had it. A copy that never held a token never claims one here, so a
'   right-click or a shutdown cannot start a copy that was never started
'
'   Public only so M_DP_ContextMenu can reclaim at right-click and M_DP_Runtime
'   at a reconciliation; Option Private Module keeps it inside the project (#57)
'
' Author: Daniele Penza
' Updated: 2027-01-01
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
    'An entry that is still there has not vanished
        If M_Lease_IsOwner() Then Exit Function
    'Stay out of a session this copy cannot join, without a diagnostic each time
        If M_Lease_IsBlocked() Then Exit Function

'-------------------------------------------------------------------------------
' RECLAIM
'-------------------------------------------------------------------------------
    'Register again without any user-facing report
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
'   Holding a local token is not proof of ownership. The entry can have been
'   deleted, and a VBA reset clears the token while the entry stays
'
' INPUTS
'   None
'
' RETURNS
'   True when the registry has an entry of this project
'
'   False otherwise, including when the registry cannot be interpreted
'
' BEHAVIOR
'   Reads the registry and looks for this project's own entry
'
' ERROR POLICY
'   Does not raise
'
' DEPENDENCIES
'   M_Lease_FindOwnEntry
'   M_Registry_Read
'
' NOTES
'   After a VBA reset the first call finds the entry by the workbook name and
'   restores the token, so DP_Stop and DP_RepairRuntime work again without
'   DP_ForceReleaseProviderLease (#14)
'
' Author: Daniele Penza
' Updated: 2026-12-31
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME     As String = "M_DP_Lease.M_Lease_IsOwner"    'Current procedure name

    Dim State           As DP_RegistryState     'Registry as it is stored now

'-------------------------------------------------------------------------------
' COMPARE
'-------------------------------------------------------------------------------
    'A registry that cannot be interpreted proves nothing
        M_Registry_Read State
        If Not State.IsVerified Then Exit Function
    'This project owns the lease while it has an entry
        M_Lease_IsOwner = (M_Lease_FindOwnEntry(State) > 0)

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

Public Function M_Lease_MayRemove(ByVal OwnerToken As String) As Boolean

'
'-------------------------------------------------------------------------------
'                       MAY THIS COPY REMOVE THE RESOURCE
'-------------------------------------------------------------------------------
' PURPOSE
'   Returns whether this copy may remove a right-click entry, a grid icon or a
'   shortcut binding that carries the given owner token
'
' WHY THIS EXISTS
'   The entry tag, the icon name and the shortcut key identify the product, not
'   the copy. Removing by them alone takes away what belongs to another running
'   copy, so the token decides (#14)
'
' INPUTS
'   OwnerToken
'     Token read from the resource. Empty for one created by a release without
'     tokens
'
' RETURNS
'   True when the token is this copy's own, or when no running copy has it
'
'   False when a running copy has it, when the registry cannot be read, or while
'   a release before v1.4.0 keeps this copy out
'
' BEHAVIOR
'   Allows this copy's own token at any time, without reading the registry.
'   Allows any other token, or none, when no entry of an open workbook has it
'
' ERROR POLICY
'   Does not raise
'
' DEPENDENCIES
'   M_Lease_IsOwnToken
'   M_Lease_FindOwnEntry
'   M_DP_Registry
'
' NOTES
'   What a token of no running copy marks was left behind, and anyone may clear
'   it
'
'   The live right-click entry and icon of an earlier release have no token of
'   the registry. A copy without an entry of its own therefore looks for the
'   lease of an earlier release before it takes such a resource for a leftover
'
' Author: Daniele Penza
' Updated: 2027-01-01
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME     As String = "M_DP_Lease.M_Lease_MayRemove"  'Current procedure name

    Dim State           As DP_RegistryState     'Registered copies

'-------------------------------------------------------------------------------
' DECIDE
'-------------------------------------------------------------------------------
    'What this copy created can always be removed
        If M_Lease_IsOwnToken(OwnerToken) Then
            M_Lease_MayRemove = True
            Exit Function
        End If
    'A registry that cannot be interpreted proves nothing
        M_Registry_Read State
        If Not State.IsVerified Then Exit Function
    'It can belong to an earlier release that is running
        If M_Lease_FindOwnEntry(State) = 0 Then
            If M_Registry_IsLegacyLeaseVisible() Then Exit Function
        End If
    'After a VBA reset the token is known again only now
        If M_Lease_IsOwnToken(OwnerToken) Then
            M_Lease_MayRemove = True
            Exit Function
        End If
    'Anything else is a leftover unless a running copy has the token
        M_Registry_RemoveDeadEntries State, mDP_RuntimeOwnerId
        M_Lease_MayRemove = (M_Registry_IndexOfToken(State, OwnerToken) = 0)

End Function

Public Function M_Lease_ServesWorkbook(ByVal WorkbookName As String) As Boolean

'
'-------------------------------------------------------------------------------
'                       DOES THIS COPY SERVE THE WORKBOOK
'-------------------------------------------------------------------------------
' PURPOSE
'   Returns whether this copy is the one that reacts in a workbook
'
' WHY THIS EXISTS
'   Every running copy receives the events of every workbook. Without one rule
'   two icons and two right-click entries would appear for the same cell (#14)
'
' INPUTS
'   WorkbookName
'     Name of the workbook, or an empty string when none is active
'
' RETURNS
'   True when this copy serves the workbook
'
'   False when another copy does, when this copy is not running, or when the
'   registry cannot be interpreted
'
' BEHAVIOR
'   Reads the registry, leaves out the copies whose workbook closed, and applies
'   the rule of M_Registry_IndexOfServing
'
' ERROR POLICY
'   Does not raise
'
' DEPENDENCIES
'   M_Lease_FindOwnEntry
'   M_DP_Registry
'
' NOTES
'   The rule covers what appears or reacts by itself: the shortcut, the
'   right-click entry and the grid icon. A call of DP_Show, a Ribbon button or a
'   macro always runs in the copy that was called
'
'   A copy that runs alone serves every workbook. Its own entry is never looked
'   up among the open workbooks, so that ordinary case costs one read of the
'   registry
'
' Author: Daniele Penza
' Updated: 2027-01-01
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME     As String = "M_DP_Lease.M_Lease_ServesWorkbook"     'Current procedure name

    Dim State           As DP_RegistryState     'Registered copies

'-------------------------------------------------------------------------------
' DECIDE
'-------------------------------------------------------------------------------
    'Only a registered copy serves anything
        M_Registry_Read State
        If Not State.IsVerified Then Exit Function
        If M_Lease_FindOwnEntry(State) = 0 Then Exit Function
    'Choose among the copies that are still open
        M_Registry_RemoveDeadEntries State, mDP_RuntimeOwnerId
        M_Lease_ServesWorkbook = (M_Registry_IndexOfServing(State, WorkbookName) = _
            M_Registry_IndexOfToken(State, mDP_RuntimeOwnerId))

End Function

Public Function M_Lease_ServesActiveWorkbook() As Boolean

'
'-------------------------------------------------------------------------------
'                   DOES THIS COPY SERVE THE ACTIVE WORKBOOK
'-------------------------------------------------------------------------------
' PURPOSE
'   Returns whether this copy is the one that reacts in the active workbook
'
' WHY THIS EXISTS
'   The shortcut and the right-click menus act on whatever workbook is in front
'
' INPUTS
'   None
'
' RETURNS
'   True when this copy serves the active workbook
'
' BEHAVIOR
'   Asks M_Lease_ServesWorkbook with the name of the active workbook, or with an
'   empty name when there is none
'
' ERROR POLICY
'   Does not raise
'
' DEPENDENCIES
'   Excel.Application.ActiveWorkbook
'   M_Lease_ServesWorkbook
'
' NOTES
'   A window in Protected View has no active workbook. The add-in, or the first
'   copy, answers there
'
' Author: Daniele Penza
' Updated: 2027-01-01
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME     As String = "M_DP_Lease.M_Lease_ServesActiveWorkbook"   'Current procedure name

    Dim WorkbookName    As String               'Name of the active workbook, or empty

'-------------------------------------------------------------------------------
' DECIDE
'-------------------------------------------------------------------------------
    'Read the name, when a workbook is active
        If Not Excel.Application.ActiveWorkbook Is Nothing Then
            WorkbookName = Excel.Application.ActiveWorkbook.Name
        End If
    'Apply the rule
        M_Lease_ServesActiveWorkbook = M_Lease_ServesWorkbook(WorkbookName)

End Function

Public Function M_Lease_ShortcutHolder() As String

'
'-------------------------------------------------------------------------------
'                           READ THE SHORTCUT HOLDER
'-------------------------------------------------------------------------------
' PURPOSE
'   Returns the token of the copy that bound the shortcut key
'
' WHY THIS EXISTS
'   Application.OnKey has one binding for each key and cannot be read. Without a
'   record no copy could tell its own binding from another copy's (#14)
'
' INPUTS
'   None
'
' RETURNS
'   The token, or an empty string when no copy has bound the key or the registry
'   cannot be interpreted
'
' BEHAVIOR
'   Reads the registry
'
' ERROR POLICY
'   Does not raise
'
' DEPENDENCIES
'   M_Registry_Read
'
' NOTES
'   The token can name a copy that closed without releasing the key
'
' Author: Daniele Penza
' Updated: 2027-01-01
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME     As String = "M_DP_Lease.M_Lease_ShortcutHolder"     'Current procedure name

    Dim State           As DP_RegistryState     'Registered copies

'-------------------------------------------------------------------------------
' RETURN VALUE
'-------------------------------------------------------------------------------
    'Return the recorded token; a registry that is not verified has none
        M_Registry_Read State
        M_Lease_ShortcutHolder = State.ShortcutHolder

End Function

Public Function M_Lease_TrySetShortcutHolder(ByVal HolderToken As String) As Boolean

'
'-------------------------------------------------------------------------------
'                          RECORD THE SHORTCUT HOLDER
'-------------------------------------------------------------------------------
' PURPOSE
'   Records which copy bound the shortcut key, or that none did
'
' WHY THIS EXISTS
'   The record must follow every change of the key, because the key itself
'   cannot be read
'
' INPUTS
'   HolderToken
'     Token of the copy that bound the key, or an empty string
'
' RETURNS
'   True when the registry holds the given value
'
' BEHAVIOR
'   Changes nothing when the value is already there. Otherwise stores the
'   registry and reads it back
'
' ERROR POLICY
'   Does not raise. A registry that cannot be interpreted, or has no entry, is
'   left as it is
'
' DEPENDENCIES
'   M_Registry_Read
'   M_Registry_TryWrite
'
' NOTES
'   A registry without entries is not stored at all, so there is nothing to
'   record a holder in
'
' Author: Daniele Penza
' Updated: 2027-01-01
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME     As String = "M_DP_Lease.M_Lease_TrySetShortcutHolder"   'Current procedure name

    Dim State           As DP_RegistryState     'Registered copies

'-------------------------------------------------------------------------------
' STORE
'-------------------------------------------------------------------------------
    'Leave a registry alone that cannot carry the value
        M_Registry_Read State
        If Not State.IsVerified Or State.EntryCount = 0 Then Exit Function
    'Write nothing while the value is right
        If VBA.StrComp(State.ShortcutHolder, HolderToken, vbBinaryCompare) = 0 Then
            M_Lease_TrySetShortcutHolder = True
            Exit Function
        End If
    'Store the value and trust only what is read back
        State.ShortcutHolder = HolderToken
        M_Lease_TrySetShortcutHolder = M_Registry_TryWrite(State)
        If Not M_Lease_TrySetShortcutHolder Then
            Debug.Print PROC_NAME & " | The shortcut holder could not be verified after writing"
        End If

End Function

Public Sub M_Lease_RemoveDeadEntries()

'
'-------------------------------------------------------------------------------
'                         REMOVE THE COPIES THAT CLOSED
'-------------------------------------------------------------------------------
' PURPOSE
'   Removes from the registry the copies whose workbook is no longer open
'
' WHY THIS EXISTS
'   A workbook that closes without DP_Stop leaves its entry behind, and nobody
'   else could ever release it (#14)
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Does nothing unless this copy is registered. Writes the registry only when
'   an entry was removed
'
' ERROR POLICY
'   Does not raise. A failed write is reported in the Immediate Window
'
' DEPENDENCIES
'   M_Lease_FindOwnEntry
'   M_DP_Registry
'
' NOTES
'   What those copies left on the menus and worksheets becomes removable at
'   once, because no entry has their token any more. The shortcut key is taken
'   over or cleared by the copy that serves the active workbook
'
' Author: Daniele Penza
' Updated: 2027-01-01
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME     As String = "M_DP_Lease.M_Lease_RemoveDeadEntries"  'Current procedure name

    Dim State           As DP_RegistryState     'Registered copies
    Dim CountBefore     As Long                 'Number of copies before the removal

'-------------------------------------------------------------------------------
' REMOVE
'-------------------------------------------------------------------------------
    'Only a registered copy may change the list
        M_Registry_Read State
        If Not State.IsVerified Then Exit Sub
        If M_Lease_FindOwnEntry(State) = 0 Then Exit Sub
    'Drop the copies whose workbook closed
        CountBefore = State.EntryCount
        M_Registry_RemoveDeadEntries State, mDP_RuntimeOwnerId
        If State.EntryCount = CountBefore Then Exit Sub
    'Store the shorter list
        If Not M_Registry_TryWrite(State) Then
            Debug.Print PROC_NAME & " | The removal could not be verified after writing"
        End If

End Sub

Public Function M_Lease_TryAcquire() As Boolean

'
'-------------------------------------------------------------------------------
'                            ACQUIRE PROVIDER LEASE
'-------------------------------------------------------------------------------
' PURPOSE
'   Registers this copy among the running copies, or reports that it cannot
'   join them
'
' WHY THIS EXISTS
'   Copies in one Excel process share application-wide resources with fixed
'   identifiers. Each one has to be registered before it creates the first of
'   them, so that the others can tell what belongs to it
'
' INPUTS
'   None
'
' RETURNS
'   True when this project owns the lease, including when it already did
'
'   False when a release before v1.4.0 shows its lease, or when the registry
'   cannot be interpreted or written
'
' BEHAVIOR
'   Reads the registry. An entry of this project is an idempotent success, after
'   its workbook name is brought up to date
'
'   Otherwise removes the entries of workbooks that are no longer open, adds its
'   own after those that are left, stores the list and reads it back before
'   claiming ownership
'
'   A project that still holds a token claims the lease with that token. A
'   project without one generates a new token
'
' ERROR POLICY
'   Does not raise. Refusal is an ordinary answer that the caller reports
'
'   Fails closed: a registry that cannot be interpreted refuses rather than
'   assuming it is free, and is left as it is. An unexpected error refuses too
'
'   A token this project already held survives a refusal, so a later attempt can
'   still prove what it created
'
' DEPENDENCIES
'   M_DP_Registry
'   M_Lease_FindOwnEntry
'   M_Lease_IsBlocked
'   M_Lease_RefreshHostName
'   M_Lease_NewOwnerId
'   M_Lease_HostKind
'   M_Lease_HostName
'
' NOTES
'   The order of the entries is the order in which the copies started, and the
'   rule on who serves a workbook depends on it
'
'   The registry ends with the Excel process, so a lease cannot survive into the
'   next one and block its startup
'
'   A retained token is reused because the right-click entries and grid icons of
'   this project carry it (#14)
'
'   The entry of a closed workbook is replaced without asking. Its project is
'   gone, and what it left behind becomes removable once the entry is
'
'   The marker for earlier releases is added after admission, also when this
'   project already owned the lease, because the active window may not have it
'
' Author: Daniele Penza
' Updated: 2027-01-01
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME     As String = "M_DP_Lease.M_Lease_TryAcquire" 'Current procedure name

    Dim State           As DP_RegistryState     'Registry as it is stored now
    Dim EntryIndex      As Long                 'Position of this project's entry
    Dim Candidate       As String               'Token this attempt claims
    Dim ErrorNumber     As Long                 'Captured error number
    Dim ErrorText       As String               'Captured error description

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
    'Never let acquisition raise into startup, and refuse on any error
        On Error GoTo Failed

'-------------------------------------------------------------------------------
' READ THE REGISTRY
'-------------------------------------------------------------------------------
    'Refuse when it cannot be interpreted, and leave it as it is
        M_Registry_Read State
        If Not State.IsVerified Then
            Debug.Print PROC_NAME & " | Refused | Lease held by an unverifiable owner"
            GoTo CleanExit
        End If
    'An entry of this project is an idempotent success
        EntryIndex = M_Lease_FindOwnEntry(State)
        If EntryIndex > 0 Then
            M_Lease_RefreshHostName
            M_Registry_EnsureMarker mDP_RuntimeOwnerId
            M_Lease_TryAcquire = True
            GoTo CleanExit
        End If

'-------------------------------------------------------------------------------
' REFUSE UNDER ANOTHER COPY
'-------------------------------------------------------------------------------
    'An earlier release must run alone
        If M_Lease_IsBlocked() Then
            Debug.Print PROC_NAME & " | Refused | Lease held by a copy that must run alone"
            GoTo CleanExit
        End If
    'Drop the copies whose workbook closed
        M_Registry_RemoveDeadEntries State, VBA.vbNullString

'-------------------------------------------------------------------------------
' CREATE AND VERIFY
'-------------------------------------------------------------------------------
    'Claim with the token this project still holds, or with a new one
        Candidate = mDP_RuntimeOwnerId
        If VBA.LenB(Candidate) = 0 Then Candidate = M_Lease_NewOwnerId()
    'Store the entry and trust only the value read back
        M_Registry_AddEntry State, Candidate, M_Lease_HostKind(), M_Lease_HostName()
        If M_Registry_TryWrite(State) Then
            mDP_RuntimeOwnerId = Candidate
            M_Registry_EnsureMarker Candidate
            M_Lease_TryAcquire = True
        Else
            Debug.Print PROC_NAME & " | Refused | Lease could not be verified after creation"
        End If

'-------------------------------------------------------------------------------
' EXIT PROCEDURE
'-------------------------------------------------------------------------------
CleanExit:
    'Exit before the error handler
        Exit Function

'-------------------------------------------------------------------------------
' ERROR HANDLER
'-------------------------------------------------------------------------------
Failed:
    'Capture the error number
        ErrorNumber = Err.Number
    'Capture the error description
        ErrorText = Err.Description
    'Refuse, and write the diagnostic
        Err.Clear
        M_Lease_TryAcquire = False
        Debug.Print PROC_NAME & " | Refused | Error=" & VBA.CStr(ErrorNumber) & " | " & ErrorText

End Function

Public Sub M_Lease_RefreshHostName()

'
'-------------------------------------------------------------------------------
'                             REFRESH THE HOST NAME
'-------------------------------------------------------------------------------
' PURPOSE
'   Brings this copy's entry up to date with the name of its workbook
'
' WHY THIS EXISTS
'   Another copy recognizes a running one by its workbook name. After Save As
'   the entry would name a workbook that is no longer open, and look dead (#14)
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Does nothing unless this project holds a token with an entry whose workbook
'   name or kind differs from the current one. It then rewrites the entry, after
'   removing a leftover entry that already has the new name
'
' ERROR POLICY
'   Has no handler. The registry procedures it calls do not raise
'
' DEPENDENCIES
'   mDP_RuntimeOwnerId
'   M_Lease_HostName
'   M_Lease_HostKind
'   M_DP_Registry
'
' NOTES
'   The token never contains the workbook name, so a rename does not change who
'   owns the right-click entry and the grid icons
'
'   An entry of another copy with the new name can only be a leftover: two open
'   workbooks cannot have the same name
'
'   The save, workbook-activation and selection events call it, and so does
'   every reading of the lease. A copy renamed by a macro that turned events off
'   is unprotected only until the first of these
'
' Author: Daniele Penza
' Updated: 2026-12-31
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME     As String = "M_DP_Lease.M_Lease_RefreshHostName"    'Current procedure name

    Dim State           As DP_RegistryState     'Registry as it is stored now
    Dim EntryIndex      As Long                 'Position of this copy's entry
    Dim LeftoverIndex   As Long                 'Position of an entry that already has the new name
    Dim HostName        As String               'Current workbook name
    Dim HostKind        As String               'Current workbook kind

'-------------------------------------------------------------------------------
' FIND THE ENTRY
'-------------------------------------------------------------------------------
    'Only a project that holds a token has an entry to refresh
        If VBA.LenB(mDP_RuntimeOwnerId) = 0 Then Exit Sub
        M_Registry_Read State
        If Not State.IsVerified Then Exit Sub
        EntryIndex = M_Registry_IndexOfToken(State, mDP_RuntimeOwnerId)
        If EntryIndex = 0 Then Exit Sub
    'Write nothing while the entry is up to date
        HostName = M_Lease_HostName()
        HostKind = M_Lease_HostKind()
        If VBA.StrComp(State.Hosts(EntryIndex), HostName, vbBinaryCompare) = 0 And _
            VBA.StrComp(State.Kinds(EntryIndex), HostKind, vbBinaryCompare) = 0 Then Exit Sub

'-------------------------------------------------------------------------------
' REWRITE THE ENTRY
'-------------------------------------------------------------------------------
    'Remove a leftover that already has the new name
        LeftoverIndex = M_Registry_IndexOfHost(State, HostName)
        If LeftoverIndex > 0 And LeftoverIndex <> EntryIndex Then
            M_Registry_RemoveEntry State, LeftoverIndex
            EntryIndex = M_Registry_IndexOfToken(State, mDP_RuntimeOwnerId)
        End If
    'Store the current name and kind
        State.Hosts(EntryIndex) = HostName
        State.Kinds(EntryIndex) = HostKind
        If Not M_Registry_TryWrite(State) Then
            Debug.Print PROC_NAME & " | The workbook name could not be verified after writing"
        End If

End Sub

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
'   whether or not the lease was actually released, so a failed teardown
'   surrendered the proof of ownership while the lease survived. No project
'   could then release it, and every guarded entry point refused
'
' INPUTS
'   ErrorNumber, ErrorDescription
'     Receive the failure when release cannot be verified
'
' RETURNS
'   True only when this project verifiably has no entry any more, or never had
'   one
'
' BEHAVIOR
'   Treats a missing local token and a missing entry as released. Refuses when
'   the registry cannot be interpreted. Otherwise removes this project's entry
'   and those of closed workbooks, stores the registry and reads it back,
'   clearing the local token only once the entry is gone
'
'   Deletes the marker for earlier releases with the last entry, but not a
'   lease that an earlier release wrote itself
'
' ERROR POLICY
'   Never raises outward
'
' DEPENDENCIES
'   mDP_RuntimeOwnerId
'   M_DP_Registry
'
' NOTES
'   The entries of other running copies stay as they are, and so does the marker
'   for earlier releases while one of them runs
'
'   Every failure path leaves mDP_RuntimeOwnerId intact, so a later retry still
'   has the proof it needs
'
'   Moved from M_DP_Runtime.M_Lifecycle_TryReleaseLease so the token is
'   written only here (#59). The lifecycle keeps its Lease.Delete fault seam
'   in front of this call
'
' Author: Daniele Penza
' Updated: 2027-01-01
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME     As String = "M_DP_Lease.M_Lease_TryRelease"

    Dim State           As DP_RegistryState     'Registry as it is stored now
    Dim EntryIndex      As Long                 'Position of this project's entry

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
    'Never change a registry that cannot be interpreted
        M_Registry_Read State
        If Not State.IsVerified Then
            ErrorNumber = vbObjectError + 2718
            ErrorDescription = "Provider registry could not be interpreted, so nothing was released"
            Exit Function
        End If
    'An entry that is already gone only needs the local token cleared
        EntryIndex = M_Registry_IndexOfToken(State, mDP_RuntimeOwnerId)
        If EntryIndex = 0 Then
            mDP_RuntimeOwnerId = VBA.vbNullString
            M_Lease_TryRelease = True
            Exit Function
        End If

'-------------------------------------------------------------------------------
' REMOVE AND VERIFY
'-------------------------------------------------------------------------------
    'Remove this project's entry, and those that nobody can release any more
        M_Registry_RemoveEntry State, EntryIndex
        M_Registry_RemoveDeadEntries State, VBA.vbNullString
    'Trust only the value read back
        If Not M_Registry_TryWrite(State) Then
            ErrorNumber = vbObjectError + 2719
            ErrorDescription = "Provider lease removal could not be verified in the registry"
            Exit Function
        End If
    'The last copy also takes the marker for earlier releases away
        If State.EntryCount = 0 And Not M_Registry_IsLegacyLeaseVisible() Then
            M_Registry_DeleteMarker
        End If
    'Clear the token only now that the entry is gone
        mDP_RuntimeOwnerId = VBA.vbNullString
        M_Lease_TryRelease = True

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
