Attribute VB_Name = "M_DP_Keyboard"

Option Explicit
Option Private Module

'
'-------------------------------------------------------------------------------
' MODULE: M_DP_Keyboard
'-------------------------------------------------------------------------------
' PURPOSE
'   Registers and removes the Ctrl+Shift+D shortcut through
'   Application.OnKey
'
' WHY THIS EXISTS
'   OnKey is application-wide and has no getter. One module owns the key
'   and every registration and removal of it (#57). Several copies of the
'   DatePicker can run, and the key belongs to the one that serves the active
'   workbook (#14)
'
' INPUTS
'   None at module level
'
' RETURNS
'   Nothing at module level
'
' BEHAVIOR
'   Provides:
'     - M_KeyboardShortcut_Update, which applies the setting
'     - M_KeyboardShortcut_Reconcile, which takes the key over when this copy
'       starts to serve the active workbook
'     - M_KeyboardShortcut_Remove, best-effort release of the key
'     - M_KeyboardShortcut_TryRemove, the removal used by lifecycle
'       cleanup, which reports a failure instead of hiding it
'
' ERROR POLICY
'   Each procedure documents its own policy
'
' DEPENDENCIES
'   Application.OnKey
'   M_DP_MacroNames (M_GetQualifiedMacroName)
'   M_DP_Settings (gDP_EnableKeyboardShortcut, M_Settings_EnsureLoaded)
'   M_DP_Lease (M_Lease_ServesActiveWorkbook, M_Lease_ShortcutHolder,
'     M_Lease_TrySetShortcutHolder, M_Lease_IsOwnToken,
'     M_Lease_LocalOwnerId, M_Lease_MayRemove)
'
' NOTES
'   The shortcut runs the facade callback DP_OpenForActiveCell
'
'   Every binding is recorded in the registry of copies as the shortcut holder.
'   A copy releases the key only when the record names it, or names a copy that
'   closed
'
'   Option Private Module keeps every procedure out of other VBA projects
'   and out of the macro dialog. Procedures are Public only where another
'   module of the project calls them
'
' UPDATED
'   2027-01-01
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' PRIVATE CONSTANTS
'-------------------------------------------------------------------------------
    Private Const DP_KEYBOARD_SHORTCUT_KEY As String = "^+d"    'Ctrl + Shift + D

'-------------------------------------------------------------------------------
' PRIVATE STATE
'-------------------------------------------------------------------------------
    Private mDP_BoundShortcutMacro         As String            'Callback this project bound to the key, empty when it holds none


'
'-------------------------------------------------------------------------------
'
'                               KEYBOARD SHORTCUT
'
'-------------------------------------------------------------------------------
'

Public Sub M_KeyboardShortcut_Update()

'
'-------------------------------------------------------------------------------
'                           UPDATE KEYBOARD SHORTCUT
'-------------------------------------------------------------------------------
' PURPOSE
'   Registers or removes the DatePicker keyboard shortcut according to settings
'
' WHY THIS EXISTS
'   The keyboard shortcut is one of three interactive entry points, alongside
'   the in-grid icon and the right-click menu. Disabling the other two no longer
'   enables it: Application.OnKey is a session-wide binding, and the component
'   does not take it on behalf of a user who did not ask for it
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Loads settings if needed. While this copy serves the active workbook,
'   registers Ctrl + Shift + D when enabled, and gives the key back to Excel
'   when disabled
'
'   While another copy serves it, changes nothing except that a disabled
'   shortcut is released if this copy still holds the key
'
' ERROR POLICY
'   Raises a descriptive runtime error if shortcut synchronization fails
'
' DEPENDENCIES
'   M_Settings_EnsureLoaded
'   M_Lease_ServesActiveWorkbook
'   M_KeyboardShortcut_Register
'   M_KeyboardShortcut_Remove
'   M_KeyboardShortcut_Reconcile
'   gDP_EnableKeyboardShortcut
'
' NOTES
'   Binds the key again even when this copy already holds it. The binding cannot
'   be read, so an explicit update is the way to repair one that other code
'   replaced
'
'   Application.OnKey is application-wide for the current Excel session, so it
'   must be removed during teardown
'
' Author: Daniele Penza
' Updated: 2027-01-01
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME             As String = "M_DP_Keyboard.M_KeyboardShortcut_Update"   'Current procedure name

    Dim HandlerStep             As String           'Current handler step for diagnostics
    Dim ErrorNumber             As Long             'Captured error number
    Dim ErrorDescription        As String           'Captured error description

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
    'Enable controlled error handling
        On Error GoTo ErrorHandler

'-------------------------------------------------------------------------------
' LOAD SETTINGS
'-------------------------------------------------------------------------------
    'Track the current handler step
        HandlerStep = "Ensure settings loaded"
    'Ensure settings are available before reading the keyboard shortcut flag
        M_Settings_EnsureLoaded

'-------------------------------------------------------------------------------
' SYNCHRONIZE SHORTCUT
'-------------------------------------------------------------------------------
    'Track the current handler step
        HandlerStep = "Synchronize keyboard shortcut"
    'Bind the key for the workbook in front
        If gDP_EnableKeyboardShortcut Then
            If M_Lease_ServesActiveWorkbook() Then M_KeyboardShortcut_Register
    'Release this copy's binding, then one the serving copy does not want
        Else
            M_KeyboardShortcut_Remove
            M_KeyboardShortcut_Reconcile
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
    'Capture the original error number
        ErrorNumber = Err.Number
    'Capture the original error description
        ErrorDescription = Err.Description
    'Raise a descriptive error to the caller
        Err.Raise ErrorNumber, _
            PROC_NAME & " | Step=" & HandlerStep, _
            "Keyboard shortcut synchronization failed: " & ErrorDescription

End Sub

Public Sub M_KeyboardShortcut_Reconcile()

'
'-------------------------------------------------------------------------------
'                          RECONCILE KEYBOARD SHORTCUT
'-------------------------------------------------------------------------------
' PURPOSE
'   Brings the shortcut key in line with the copy that serves the active
'   workbook
'
' WHY THIS EXISTS
'   The key has one binding for the whole Excel session. When another workbook
'   comes to the front, or another copy starts or stops, the key has to follow
'   (#14)
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Does nothing while another copy serves the active workbook, so exactly one
'   copy touches the key
'
'   With the shortcut enabled, binds the key unless this copy already holds it
'   with the same callback. With the shortcut disabled, gives the key back to
'   Excel when any copy holds it: the setting of the serving copy wins
'
' ERROR POLICY
'   Best-effort. A failure is written to the Immediate Window, because the
'   caller is an Excel event
'
' DEPENDENCIES
'   M_Settings_EnsureLoaded
'   M_Lease_ShortcutHolder
'   M_Lease_IsOwnToken
'   M_Lease_ServesActiveWorkbook
'   M_GetQualifiedMacroName
'   M_KeyboardShortcut_Register
'   M_KeyboardShortcut_Release
'   gDP_EnableKeyboardShortcut
'
' NOTES
'   The previous holder does nothing when its workbook leaves the front. The new
'   one replaces the binding, so there is no moment in which one copy clears a
'   key that another has just bound
'
'   The callback contains the workbook name. After Save As it differs from the
'   bound one, and the key is bound again
'
'   A binding that code outside the DatePicker replaced is not noticed, because
'   Excel cannot report it
'
' Author: Daniele Penza
' Updated: 2027-01-01
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME             As String = "M_DP_Keyboard.M_KeyboardShortcut_Reconcile"    'Current procedure name

    Dim HolderToken             As String           'Copy that bound the key, or empty
    Dim HoldsKey                As Boolean          'True when that copy is this one
    Dim BindingIsCurrent        As Boolean          'True when this copy holds the key with today's callback
    Dim ErrorNumber             As Long             'Captured error number
    Dim ErrorDescription        As String           'Captured error description

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
    'Protect the calling Excel event
        On Error GoTo ErrorHandler
    'Ensure settings are available before reading the keyboard shortcut flag
        M_Settings_EnsureLoaded

'-------------------------------------------------------------------------------
' READ THE HOLDER
'-------------------------------------------------------------------------------
    'Find out which copy bound the key
        HolderToken = M_Lease_ShortcutHolder()
        HoldsKey = M_Lease_IsOwnToken(HolderToken)
    'Forget a binding that another copy has replaced
        If VBA.LenB(HolderToken) > 0 And Not HoldsKey Then
            mDP_BoundShortcutMacro = VBA.vbNullString
        End If

'-------------------------------------------------------------------------------
' FOLLOW THE ACTIVE WORKBOOK
'-------------------------------------------------------------------------------
    'Only the copy that serves it touches the key
        If Not M_Lease_ServesActiveWorkbook() Then Exit Sub
    'Give the key back to Excel, whichever copy bound it
        If Not gDP_EnableKeyboardShortcut Then
            If VBA.LenB(HolderToken) > 0 Or VBA.LenB(mDP_BoundShortcutMacro) > 0 Then
                M_KeyboardShortcut_Release
            End If
            Exit Sub
        End If
    'Bind the key unless this copy's binding is still the right one
        BindingIsCurrent = HoldsKey And (VBA.StrComp(mDP_BoundShortcutMacro, _
            M_GetQualifiedMacroName("DP_OpenForActiveCell"), vbBinaryCompare) = 0)
        If Not BindingIsCurrent Then M_KeyboardShortcut_Register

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

Private Sub M_KeyboardShortcut_Register()

'
'-------------------------------------------------------------------------------
'                          REGISTER KEYBOARD SHORTCUT
'-------------------------------------------------------------------------------
' PURPOSE
'   Registers the DatePicker keyboard shortcut for the current Excel session
'
' WHY THIS EXISTS
'   Registration happens only when the user enabled the shortcut. Nothing else
'   turns it on, because taking a session-wide key binding is not a decision the
'   component makes on the user's behalf
'
'   Excel exposes no getter for Application.OnKey, so a binding this displaces
'   cannot be captured and cannot be restored. That limitation is documented
'   rather than worked around
'
'   Application.OnKey requires an explicit public macro callback and the
'   assignment is not persisted by Excel across sessions
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Assigns Ctrl + Shift + D to the workbook-qualified DP_OpenForActiveCell
'   callback, replacing the binding of any other copy, then records this copy as
'   the holder of the key
'
' ERROR POLICY
'   Raises a descriptive runtime error if the shortcut cannot be registered
'
' DEPENDENCIES
'   Application.OnKey
'   M_GetQualifiedMacroName
'   M_Lease_LocalOwnerId
'   M_Lease_TrySetShortcutHolder
'   DP_OpenForActiveCell
'   DP_KEYBOARD_SHORTCUT_KEY
'
' NOTES
'   The caller has checked that this copy serves the active workbook
'
'   The callback is workbook-qualified so the shortcut resolves to this project
'
'   Application.OnKey is application-wide for the current Excel session
'
'   The shortcut should be removed during teardown through
'   M_KeyboardShortcut_Remove
'
' Author: Daniele Penza
' Updated: 2027-01-01
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME             As String = "M_DP_Keyboard.M_KeyboardShortcut_Register"  'Current procedure name

    Dim CallbackMacroName       As String       'Workbook-qualified callback macro name
    Dim HandlerStep             As String       'Current handler step for diagnostics
    Dim ErrorNumber             As Long         'Captured error number
    Dim ErrorDescription        As String       'Captured error description

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
    'Enable controlled error handling
        On Error GoTo ErrorHandler
    'Initialize diagnostic step
        HandlerStep = "Initialize"

'-------------------------------------------------------------------------------
' RESOLVE CALLBACK MACRO NAME
'-------------------------------------------------------------------------------
    'Track the current handler step
        HandlerStep = "Resolve callback macro name"
    'Build the workbook-qualified DatePicker launcher macro name
        CallbackMacroName = M_GetQualifiedMacroName("DP_OpenForActiveCell")

'-------------------------------------------------------------------------------
' REGISTER SHORTCUT
'-------------------------------------------------------------------------------
    'Track the current handler step
        HandlerStep = "Register keyboard shortcut"
    'Assign Ctrl + Shift + D to the DatePicker public launcher
        Excel.Application.OnKey DP_KEYBOARD_SHORTCUT_KEY, CallbackMacroName
        mDP_BoundShortcutMacro = CallbackMacroName
    'Record this copy as the holder, so that no other one releases the key
        M_Lease_TrySetShortcutHolder M_Lease_LocalOwnerId()

'-------------------------------------------------------------------------------
' EXIT PROCEDURE
'-------------------------------------------------------------------------------
    'Exit before the error handler
        Exit Sub

'-------------------------------------------------------------------------------
' ERROR HANDLER
'-------------------------------------------------------------------------------
ErrorHandler:
    'Capture the original error number
        ErrorNumber = Err.Number
    'Capture the original error description
        ErrorDescription = Err.Description
    'Raise a descriptive error to the caller
        Err.Raise ErrorNumber, _
            PROC_NAME & " | Step=" & HandlerStep, _
            "Keyboard shortcut registration failed: " & ErrorDescription

End Sub

Public Sub M_KeyboardShortcut_Remove()

'
'-------------------------------------------------------------------------------
'                           REMOVE KEYBOARD SHORTCUT
'-------------------------------------------------------------------------------
' PURPOSE
'   Gives the shortcut key back to Excel when this copy, or a copy that closed,
'   holds it
'
' WHY THIS EXISTS
'   Application.OnKey assignments are application-wide. If the workbook or
'   add-in is closed, reset, or unloaded, the shortcut must not remain bound to
'   a macro that may no longer exist
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Runs M_KeyboardShortcut_TryRemove and reports a failure in the Immediate
'   Window
'
' ERROR POLICY
'   Best-effort cleanup. Does not raise outward
'
' DEPENDENCIES
'   M_KeyboardShortcut_TryRemove
'
' NOTES
'   This restores Excel's default handling rather than any binding the
'   DatePicker displaced. Excel exposes no getter for Application.OnKey, so the
'   displaced assignment cannot be captured and cannot be put back. Of the three
'   possible teardown behaviors this is the least damaging: binding the key to
'   an empty macro swallows it, and leaving the DatePicker callback in place
'   points it at a project that may be unloading
'
' Author: Daniele Penza
' Updated: 2027-01-01
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME             As String = "M_DP_Keyboard.M_KeyboardShortcut_Remove"   'Current procedure name

    Dim RemoveErrNumber         As Long             'Captured shortcut-removal error number
    Dim RemoveErrDescription    As String           'Captured shortcut-removal error description

'-------------------------------------------------------------------------------
' REMOVE
'-------------------------------------------------------------------------------
    'Release the key and report only a failure
        If Not M_KeyboardShortcut_TryRemove(RemoveErrNumber, RemoveErrDescription) Then
            Debug.Print PROC_NAME & _
                " | Step=Application.OnKey" & _
                " | Key=" & DP_KEYBOARD_SHORTCUT_KEY & _
                " | Error=" & VBA.CStr(RemoveErrNumber) & _
                " | " & RemoveErrDescription
        End If

End Sub

Private Sub M_KeyboardShortcut_Release()

'
'-------------------------------------------------------------------------------
'                           RELEASE THE SHORTCUT KEY
'-------------------------------------------------------------------------------
' PURPOSE
'   Gives the shortcut key back to Excel and clears the record of its holder
'
' WHY THIS EXISTS
'   The key and its record must change together, in one place
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Calls Application.OnKey with the key and no procedure, which restores
'   Excel's own handling. Then forgets this project's binding and clears the
'   holder in the registry
'
' ERROR POLICY
'   Has no handler: an error of Application.OnKey reaches the caller, and the
'   record then stays
'
' DEPENDENCIES
'   Excel.Application.OnKey
'   M_Lease_TrySetShortcutHolder
'   DP_KEYBOARD_SHORTCUT_KEY
'
' NOTES
'   The caller has decided that the key may be released
'
'   A holder that cannot be cleared does no harm. The copy that serves the
'   active workbook takes the key over at its next reconciliation
'
' Author: Daniele Penza
' Updated: 2027-01-01
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' RELEASE
'-------------------------------------------------------------------------------
    'Restore the default handling of the key
        Excel.Application.OnKey DP_KEYBOARD_SHORTCUT_KEY
    'Record that no copy holds it
        mDP_BoundShortcutMacro = VBA.vbNullString
        M_Lease_TrySetShortcutHolder VBA.vbNullString

End Sub

'
'-------------------------------------------------------------------------------
'
'                               VERIFIED TEARDOWN
'
'-------------------------------------------------------------------------------
'

Public Function M_KeyboardShortcut_TryRemove( _
    ByRef ErrorNumber As Long, _
    ByRef ErrorDescription As String) As Boolean
'
'-------------------------------------------------------------------------------
'                         REMOVE THE KEYBOARD SHORTCUT
'-------------------------------------------------------------------------------
' PURPOSE
'   Restores Excel's default handling of the DatePicker shortcut key when this
'   copy, or a copy that closed, holds it
'
' WHY THIS EXISTS
'   The shortcut is an application-wide Application.OnKey binding and must not
'   outlive the runtime that registered it. It must not be taken from another
'   copy that is running either (#14)
'
' INPUTS
'   ErrorNumber, ErrorDescription
'     Receive the failure when the OnKey call raises
'
' RETURNS
'   True when the OnKey call completed, or when there is nothing to release
'
' BEHAVIOR
'   Releases the key when the registry names this copy or a closed one as the
'   holder. When the registry names nobody, releases a binding this project
'   remembers. Otherwise changes nothing
'
' ERROR POLICY
'   Never raises outward
'
' DEPENDENCIES
'   M_KeyboardShortcut_Release
'   M_Lease_ShortcutHolder
'   M_Lease_MayRemove
'
' NOTES
'   This is the one cleanup step that cannot verify its own outcome. Excel
'   exposes no getter for Application.OnKey, so success here means only that the
'   call did not raise, not that the binding is gone. Every other step in this
'   transaction reads its result back
'
'   That is the same limitation #42 recorded for the registration side, and it is
'   why the keyboard shortcut is covered by manual validation rather than by a
'   harness assertion
'
'   Moved from M_DP_Core by #57, where it was named
'   M_Lifecycle_TryRemoveKeyboardShortcut, so the module that owns this
'   integration's state also verifies its teardown
'
'   Public only so the lifecycle cleanup in M_DP_Runtime can call it
'
' Author: Daniele Penza
' Updated: 2027-01-01
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME     As String = "M_DP_Keyboard.M_KeyboardShortcut_TryRemove"    'Current procedure name

    Dim HolderToken     As String           'Copy that bound the key, or empty
    Dim MayRelease      As Boolean          'True when this copy may release the key

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
    'Report any failure through the out parameters
        On Error GoTo Failed
    'Start with no reported failure
        ErrorNumber = 0
        ErrorDescription = VBA.vbNullString
    'Find out whether the binding is this copy's to release. The registry can have
    'been deleted while this project's binding is still in place
        HolderToken = M_Lease_ShortcutHolder()
        If VBA.LenB(HolderToken) > 0 Then
            MayRelease = M_Lease_MayRemove(HolderToken)
        Else
            MayRelease = (VBA.LenB(mDP_BoundShortcutMacro) > 0)
        End If

'-------------------------------------------------------------------------------
' REMOVE SHORTCUT
'-------------------------------------------------------------------------------
    'Remove the shortcut binding and report success
        If MayRelease Then M_KeyboardShortcut_Release
        M_KeyboardShortcut_TryRemove = True

'-------------------------------------------------------------------------------
' EXIT PROCEDURE
'-------------------------------------------------------------------------------
    'Exit before the error handler
        Exit Function

'-------------------------------------------------------------------------------
' ERROR HANDLER
'-------------------------------------------------------------------------------
Failed:
    'Report the failure through the out parameters
        ErrorNumber = Err.Number
        ErrorDescription = Err.Description
    'Clear the error and report the removal as failed
        Err.Clear
        M_KeyboardShortcut_TryRemove = False

End Function
