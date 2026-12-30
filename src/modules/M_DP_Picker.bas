Attribute VB_Name = "M_DP_Picker"

Option Explicit
Option Private Module

'
'-------------------------------------------------------------------------------
' MODULE: M_DP_Picker
'-------------------------------------------------------------------------------
' PURPOSE
'   Orchestrates the picker: preload, show, click and active-cell entry
'   points, close, hide, calendar selection and the Today and Now commands
'
' WHY THIS EXISTS
'   The picker entry points were one responsibility of M_DP_Core. One
'   module now holds them, and it reaches the form only through
'   M_DP_FormBridge (#59)
'
' INPUTS
'   None at module level
'
' RETURNS
'   Nothing at module level
'
' BEHAVIOR
'   Provides:
'     - DP_Preload_Impl, DP_Show_Impl, DP_Click_Impl and
'       DP_OpenForActiveCell_Impl, which pass M_Lease_EnsureAdmitted first
'     - DP_Close_Impl and DP_Hide_Impl
'     - M_Picker_SelectDate, DP_Today_Impl and DP_Now_Impl, which write through
'       M_DP_WriteBack, or return the date to an open DP_TryPickDate
'
' ERROR POLICY
'   Each procedure documents its own policy
'
' DEPENDENCIES
'   Excel object model
'   M_DatePicker (DP_WriteResult)
'   M_DP_Lease (M_Lease_EnsureAdmitted)
'   M_DP_Runtime (M_Picker_EnsureManager)
'   M_DP_FormBridge (DP_FORM_NAME, the loaded-form helpers,
'     M_FormBridge_SetInitialDate, M_FormBridge_SetSelectedDate and the
'     selected-date state it reads)
'   M_DP_ModalPick (M_ModalPick_IsActive, M_ModalPick_Choose,
'     M_ModalPick_ChooseNow, M_ModalPick_Close)
'   M_DP_Settings (M_Settings_EnsureLoaded, gDP_CloseAfterSelection)
'   M_DP_WriteBack (M_WriteBack_Apply, M_WriteBack_ReportShortfall)
'   M_DP_Timer (M_Timer_ApplyClockMode, M_Timer_Stop)
'   M_DP_Window (M_Window_MoveFormToMouse)
'   UF_DatePicker
'
' NOTES
'   The module keeps no state of its own
'
'   Option Private Module keeps every procedure out of other VBA projects
'   and out of the macro dialog. Procedures are Public only where another
'   module of the project calls them
'
' UPDATED
'   2027-01-03
'-------------------------------------------------------------------------------


'
'-------------------------------------------------------------------------------
'
'                                    PICKER
'
'-------------------------------------------------------------------------------
'

Public Sub DP_Preload_Impl()

'
'-------------------------------------------------------------------------------
'                              PRELOAD DATEPICKER
'-------------------------------------------------------------------------------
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
'   Nothing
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
' Author: Daniele Penza
' Updated: 2026-12-04
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME         As String = "DP_Preload"

    Dim LoadedForm          As Object           'Already-loaded DatePicker form instance
    Dim ErrorNumber         As Long             'Captured preload error number
    Dim ErrorDescription    As String           'Captured preload error description

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
    'Suppress preload failures through the fail-safe path
        On Error GoTo FailSafe

'-------------------------------------------------------------------------------
' ADMIT THIS PROVIDER
'-------------------------------------------------------------------------------
    'Prove ownership before loading a hidden form. Preload is a background
    'optimization, so a refused copy declines silently rather than interrupting
    'workbook open with a second message box after DP_Start already reported
        If Not M_Lease_EnsureAdmitted(PROC_NAME, ReportToUser:=False) Then
            GoTo CleanExit
        End If

'-------------------------------------------------------------------------------
' ENSURE RUNTIME
'-------------------------------------------------------------------------------
    'Ensure settings and manager infrastructure are available
        M_Picker_EnsureManager

'-------------------------------------------------------------------------------
' EXIT IF ALREADY LOADED
'-------------------------------------------------------------------------------
    'Resolve an already-loaded DatePicker form without creating a new instance
        Set LoadedForm = M_FormBridge_GetLoadedForm(DP_FORM_NAME)
    'Exit when the DatePicker form is already loaded
        If Not LoadedForm Is Nothing Then GoTo CleanExit

'-------------------------------------------------------------------------------
' INITIALIZE BRIDGE STATE
'-------------------------------------------------------------------------------
    'Use today as the preload display date
        M_FormBridge_SetInitialDate VBA.Date, True
    'Clear selected-date state during preload
        M_FormBridge_SetSelectedDate 0, False

'-------------------------------------------------------------------------------
' LOAD FORM HIDDEN
'-------------------------------------------------------------------------------
    'Load the DatePicker form while keeping it hidden
        Load UF_DatePicker
    'Resolve the loaded form after initialization
        Set LoadedForm = M_FormBridge_GetLoadedForm(DP_FORM_NAME)
    'Hide the form defensively when it was loaded successfully
        If Not LoadedForm Is Nothing Then LoadedForm.Hide

'-------------------------------------------------------------------------------
' STOP HIDDEN TIMER
'-------------------------------------------------------------------------------
    'Stop timer activity after preload because the form is not visible yet
        M_Timer_Stop

'-------------------------------------------------------------------------------
' EXIT PROCEDURE
'-------------------------------------------------------------------------------
CleanExit:
    'Release local object reference
        Set LoadedForm = Nothing
    'Clear non-fatal preload errors
        Err.Clear
    'Restore normal error handling
        On Error GoTo 0
    'Exit the procedure
        Exit Sub

'-------------------------------------------------------------------------------
' ERROR HANDLER
'-------------------------------------------------------------------------------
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

Public Sub DP_Show_Impl()

'
'-------------------------------------------------------------------------------
'                                SHOW DATEPICKER
'-------------------------------------------------------------------------------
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
'   Nothing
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
' Author: Daniele Penza
' Updated: 2026-12-04
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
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

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
    'Enable controlled error handling
        On Error GoTo ErrorHandler
    'Track the current step
        StepName = "Admit this provider"

'-------------------------------------------------------------------------------
' ADMIT THIS PROVIDER
'-------------------------------------------------------------------------------
    'This is the shared admission boundary for every interactive open path.
    'DP_Click, DP_OpenForActiveCell and Ribbon_ShowPicker all delegate here, so
    'admitting once refuses once and reports once. Nothing above this point has
    'touched the manager, the form or any application-wide registration
        If Not M_Lease_EnsureAdmitted(PROC_NAME) Then
            Exit Sub
        End If

'-------------------------------------------------------------------------------
' ENSURE DATEPICKER INFRASTRUCTURE
'-------------------------------------------------------------------------------
    'Track the current step
        StepName = "Ensure manager"
    'Ensure DatePicker settings and manager infrastructure are available
        M_Picker_EnsureManager

'-------------------------------------------------------------------------------
' REUSE EXISTING VISIBLE FORM
'-------------------------------------------------------------------------------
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

'-------------------------------------------------------------------------------
' READ ACTIVE CELL VALUE
'-------------------------------------------------------------------------------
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

'-------------------------------------------------------------------------------
' RESOLVE INITIAL DATE FROM ACTIVE CELL
'-------------------------------------------------------------------------------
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

'-------------------------------------------------------------------------------
' RESOLVE EXISTING FORM INSTANCE
'-------------------------------------------------------------------------------
    'Track the current step
        StepName = "Resolve existing DatePicker form"
    'Resolve an already-loaded DatePicker form without forcing default-instance creation
        Set LoadedForm = M_FormBridge_GetLoadedForm(DP_FORM_NAME)

'-------------------------------------------------------------------------------
' STORE FORM BRIDGE STATE
'-------------------------------------------------------------------------------
    'Track the current step
        StepName = "Store bridge state"
    'Store the initial date for the next refresh or form instance
        M_FormBridge_SetInitialDate InitialDate, True
    'Store selected-date state when ActiveCell contains a valid date
        If HasCellDate Then
            M_FormBridge_SetSelectedDate InitialDate, True
        Else
            M_FormBridge_SetSelectedDate 0, False
        End If

'-------------------------------------------------------------------------------
' LOAD FORM ONLY WHEN NEEDED
'-------------------------------------------------------------------------------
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

'-------------------------------------------------------------------------------
' SHOW FORM
'-------------------------------------------------------------------------------
    'Track the current step
        StepName = "Show modeless form"
    'Show the loaded DatePicker form modelessly
        LoadedForm.Show vbModeless

'-------------------------------------------------------------------------------
' APPLY CLOCK MODE
'-------------------------------------------------------------------------------
    'Apply the configured clock mode after the form is loaded and visible
        M_Timer_ApplyClockMode

'-------------------------------------------------------------------------------
' FINAL POSITION CORRECTION
'-------------------------------------------------------------------------------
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
'-------------------------------------------------------------------------------
'                         DATEPICKER CLICK ENTRY POINT
'-------------------------------------------------------------------------------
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
'   Nothing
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
' Author: Daniele Penza
' Updated: 2026-11-21
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME     As String = "DP_Click"

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
    'Enable controlled error handling
        On Error GoTo ErrorHandler

'-------------------------------------------------------------------------------
' OPEN DATEPICKER
'-------------------------------------------------------------------------------
    'Open the DatePicker for the current ActiveCell
        DP_OpenForActiveCell_Impl

'-------------------------------------------------------------------------------
' EXIT PROCEDURE
'-------------------------------------------------------------------------------
    'Exit before the error handler
        Exit Sub

'-------------------------------------------------------------------------------
' ERROR HANDLER
'-------------------------------------------------------------------------------
ErrorHandler:
    'Raise a descriptive error to the caller
        Err.Raise Err.Number, PROC_NAME, "DatePicker click entry point failed: " _
            & Err.Description

End Sub

Public Sub DP_OpenForActiveCell_Impl()

'
'-------------------------------------------------------------------------------
'                        OPEN DATEPICKER FOR ACTIVE CELL
'-------------------------------------------------------------------------------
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
'   Nothing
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
' Author: Daniele Penza
' Updated: 2026-11-21
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME     As String = "DP_OpenForActiveCell"

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
    'Enable controlled error handling
        On Error GoTo ErrorHandler

'-------------------------------------------------------------------------------
' OPEN PICKER
'-------------------------------------------------------------------------------
    'Show the DatePicker for the current ActiveCell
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
    'Raise a descriptive error to the caller
        Err.Raise Err.Number, PROC_NAME, _
            "DatePicker open-for-active-cell failed: " & Err.Description

End Sub

Public Sub DP_Close_Impl()

'
'-------------------------------------------------------------------------------
'                               CLOSE DATEPICKER
'-------------------------------------------------------------------------------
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
'   Nothing
'
' BEHAVIOR
'   As documented on M_DatePicker.DP_Close. While DP_TryPickDate waits for a date,
'   closes its form only
'
' ERROR POLICY
'   As documented on M_DatePicker.DP_Close. PROC_NAME keeps the supported name, so the
'   error source a caller sees is unchanged
'
' DEPENDENCIES
'   M_ModalPick_IsActive
'   M_ModalPick_Close
'   M_Timer_Stop
'   M_FormBridge_GetLoadedForm
'   DP_FORM_NAME
'
' NOTES
'   Internal code calls this procedure, never the facade wrapper
'
' Author: Daniele Penza
' Updated: 2027-01-03
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME     As String = "DP_Close"

    Dim LoadedForm      As Object       'Loaded DatePicker form instance

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
    'Suppress cleanup errors
        On Error Resume Next

'-------------------------------------------------------------------------------
' CLOSE A MODAL PICK
'-------------------------------------------------------------------------------
    'While DP_TryPickDate waits, close its form only; an open picker and its
    'clock stay as they are
        If M_ModalPick_IsActive() Then
            M_ModalPick_Close
            Exit Sub
        End If

'-------------------------------------------------------------------------------
' STOP TIMER
'-------------------------------------------------------------------------------
    'Stop any active live clock timer
        M_Timer_Stop

'-------------------------------------------------------------------------------
' UNLOAD FORM
'-------------------------------------------------------------------------------
    'Retrieve the loaded DatePicker form instance without forcing default-instance creation
        Set LoadedForm = M_FormBridge_GetLoadedForm(DP_FORM_NAME)
    'Hide and unload the loaded form when present
        If Not LoadedForm Is Nothing Then
            'Hide the form before unloading to reduce visible teardown artifacts
            LoadedForm.Visible = False
            'Unload the loaded form instance
            Unload LoadedForm
        End If

'-------------------------------------------------------------------------------
' CLEAR TRANSIENT BRIDGE STATE
'-------------------------------------------------------------------------------
    'Clear the initial-date bridge value
        M_FormBridge_SetInitialDate 0, False

'-------------------------------------------------------------------------------
' RELEASE LOCAL REFERENCES
'-------------------------------------------------------------------------------
    'Release the local loaded-form reference
        Set LoadedForm = Nothing

'-------------------------------------------------------------------------------
' EXIT
'-------------------------------------------------------------------------------
    'Clear any suppressed cleanup error
        Err.Clear
    'Restore normal error handling
        On Error GoTo 0

End Sub

Public Sub DP_Hide_Impl()

'
'-------------------------------------------------------------------------------
'                                HIDE DATEPICKER
'-------------------------------------------------------------------------------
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
'   Nothing
'
' BEHAVIOR
'   As documented on M_DatePicker.DP_Hide. While DP_TryPickDate waits for a date,
'   closes its form only
'
' ERROR POLICY
'   As documented on M_DatePicker.DP_Hide. PROC_NAME keeps the supported name, so the
'   error source a caller sees is unchanged
'
' DEPENDENCIES
'   M_ModalPick_IsActive
'   M_ModalPick_Close
'   M_Timer_Stop
'   M_FormBridge_GetLoadedForm
'   DP_FORM_NAME
'
' NOTES
'   Internal code calls this procedure, never the facade wrapper
'
' Author: Daniele Penza
' Updated: 2027-01-03
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME     As String = "DP_Hide"

    Dim LoadedForm      As Object       'Loaded DatePicker form instance

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
    'Suppress hide errors
        On Error Resume Next

'-------------------------------------------------------------------------------
' CLOSE A MODAL PICK
'-------------------------------------------------------------------------------
    'While DP_TryPickDate waits, close its form only; an open picker and its
    'clock stay as they are
        If M_ModalPick_IsActive() Then
            M_ModalPick_Close
            Exit Sub
        End If

'-------------------------------------------------------------------------------
' STOP TIMER
'-------------------------------------------------------------------------------
    'Stop live-clock timer while the form is hidden
        M_Timer_Stop

'-------------------------------------------------------------------------------
' HIDE FORM
'-------------------------------------------------------------------------------
    'Retrieve the loaded DatePicker form instance
        Set LoadedForm = M_FormBridge_GetLoadedForm(DP_FORM_NAME)
    'Hide the form when it is loaded
        If Not LoadedForm Is Nothing Then LoadedForm.Hide

'-------------------------------------------------------------------------------
' RELEASE REFERENCES
'-------------------------------------------------------------------------------
    'Release the local loaded-form reference
        Set LoadedForm = Nothing

'-------------------------------------------------------------------------------
' EXIT
'-------------------------------------------------------------------------------
    'Clear any suppressed hide error
        Err.Clear
    'Restore normal error handling
        On Error GoTo 0

End Sub

Public Sub M_Picker_SelectDate( _
    ByVal SelectedDate As Date, _
    Optional ByVal NoTableGrow As Boolean = True)
'
'-------------------------------------------------------------------------------
'                                  SELECT DATE
'-------------------------------------------------------------------------------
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
'   While DP_TryPickDate waits for a date, returns the day to it and does nothing
'   else
'
'   Otherwise ensures settings are loaded, captures the previous transient
'   selection state, normalizes the selected date to a date-only value, writes it
'   to the current Excel target by passing it to M_WriteBack_Apply, stores the
'   selected-date state only after successful write-back, and then closes or
'   refreshes the picker according to gDP_CloseAfterSelection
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
'   M_ModalPick_IsActive
'   M_ModalPick_Choose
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
' Author: Daniele Penza
' Updated: 2027-01-03
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME         As String = "M_Picker_SelectDate"

    Dim SelectedDateOnly    As Date             'Selected date without time
    Dim WriteResult         As DP_WriteResult   'Structured write-back outcome
    Dim OldSelectedDate     As Date             'Previous selected date
    Dim OldHasSelectedDate  As Boolean          'Previous selected-date availability
    Dim StateCaptured       As Boolean          'True when rollback state is available
    Dim ErrorNumber         As Long             'Captured runtime error number
    Dim ErrorDescription    As String           'Captured runtime error description

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
    'Enable controlled error handling
        On Error GoTo ErrorHandler

'-------------------------------------------------------------------------------
' RETURN THE DATE TO A MODAL PICK
'-------------------------------------------------------------------------------
    'While DP_TryPickDate waits, hand it the day and leave the worksheet alone
        If M_ModalPick_IsActive() Then
            M_ModalPick_Choose SelectedDate
            Exit Sub
        End If

'-------------------------------------------------------------------------------
' LOAD SETTINGS
'-------------------------------------------------------------------------------
    'Ensure DatePicker settings are available before lifecycle behavior is evaluated
        M_Settings_EnsureLoaded

'-------------------------------------------------------------------------------
' CAPTURE PREVIOUS STATE
'-------------------------------------------------------------------------------
    'Capture the previous selected date
        OldSelectedDate = gDP_SelectedDate
    'Capture previous selected-date availability
        OldHasSelectedDate = gDP_HasSelectedDate
    'Mark rollback state as available
        StateCaptured = True

'-------------------------------------------------------------------------------
' NORMALIZE SELECTED DATE
'-------------------------------------------------------------------------------
    'Normalize the selected date to a date-only value
        SelectedDateOnly = VBA.DateValue(SelectedDate)

'-------------------------------------------------------------------------------
' VALIDATE SELECTED DATE
'-------------------------------------------------------------------------------
    'Reject an empty date value
        If SelectedDateOnly = 0 Then
            Err.Raise vbObjectError + 513, PROC_NAME, "SelectedDate cannot be zero"
        End If

'-------------------------------------------------------------------------------
' WRITE TO EXCEL
'-------------------------------------------------------------------------------
    'Write the selected date to the current Excel target
        WriteResult = M_WriteBack_Apply(DP_WriteAction_DatePicker, SelectedDateOnly, NoTableGrow)

'-------------------------------------------------------------------------------
' STORE SELECTED DATE AFTER SUCCESSFUL WRITE-BACK
'-------------------------------------------------------------------------------
    'Store the selected date only when at least one cell actually received it.
    'Before #21 a zero-write raised out of the engine and never reached here, so
    'the guard preserves that contract now that a zero-write returns a complete
    'result instead of an exception
        If WriteResult.WrittenCount > 0 Then
            'Store the selected date
            M_FormBridge_SetSelectedDate SelectedDateOnly, True
        End If

'-------------------------------------------------------------------------------
' CLOSE OR REFRESH FORM
'-------------------------------------------------------------------------------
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

'-------------------------------------------------------------------------------
' REPORT PARTIAL WRITE
'-------------------------------------------------------------------------------
    'Report once for the whole operation when some cells were not written
        M_WriteBack_ReportShortfall WriteResult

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
    'Restore previous transient state when available
        If StateCaptured Then
            'Suppress rollback errors
            On Error Resume Next
            'Restore the previous selected date and its availability
            M_FormBridge_SetSelectedDate OldSelectedDate, OldHasSelectedDate
            'Restore normal error handling
            On Error GoTo 0
        End If
    'Raise a descriptive error to the caller
        Err.Raise ErrorNumber, PROC_NAME, "DatePicker date selection failed: " & ErrorDescription

End Sub

Public Sub DP_Today_Impl()

'
'-------------------------------------------------------------------------------
'                                  WRITE TODAY
'-------------------------------------------------------------------------------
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
' Author: Daniele Penza
' Updated: 2026-11-21
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME     As String = "DP_Today"

    Dim TodayDate       As Date     'Current system date without time

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
    'Enable controlled error handling
        On Error GoTo ErrorHandler

'-------------------------------------------------------------------------------
' RESOLVE TODAY
'-------------------------------------------------------------------------------
    'Store the current system date once for consistent write-back and refresh state
        TodayDate = VBA.Date

'-------------------------------------------------------------------------------
' WRITE TODAY
'-------------------------------------------------------------------------------
    'Delegate date-only write-back to the canonical DatePicker selection routine.
    'NoTableGrow is deliberately omitted so Today inherits the safe single-cell
    'default rather than opting into table-column expansion
        M_Picker_SelectDate TodayDate

'-------------------------------------------------------------------------------
' EXIT PROCEDURE
'-------------------------------------------------------------------------------
    'Exit before the error handler
        Exit Sub

'-------------------------------------------------------------------------------
' ERROR HANDLER
'-------------------------------------------------------------------------------
ErrorHandler:
    'Raise a descriptive error to the caller
        Err.Raise Err.Number, PROC_NAME, "DatePicker Today command failed: " & Err.Description

End Sub

Public Sub DP_Now_Impl()

'
'-------------------------------------------------------------------------------
'                                   WRITE NOW
'-------------------------------------------------------------------------------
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
'   As documented on M_DatePicker.DP_Now. While DP_TryPickDate waits for a date,
'   returns this moment to it and writes nothing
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
'   M_ModalPick_IsActive
'   M_ModalPick_ChooseNow
'   M_FormBridge_AfterSuccessfulSelection
'
' NOTES
'   Internal code calls this procedure, never the facade wrapper
'
' Author: Daniele Penza
' Updated: 2027-01-03
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME         As String = "DP_Now"

    Dim NowValue            As Date                 'Current system date-time
    Dim NowDate             As Date                 'Date-only part of current timestamp
    Dim WriteResult         As DP_WriteResult       'Structured write-back outcome
    Dim OldSelectedDate     As Date                 'Previous selected date
    Dim OldHasSelectedDate  As Boolean              'Previous selected-date availability
    Dim StateCaptured       As Boolean              'True when rollback state is available
    Dim ErrorNumber         As Long                 'Captured runtime error number
    Dim ErrorDescription    As String               'Captured runtime error description

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
    'Enable controlled error handling
        On Error GoTo ErrorHandler

'-------------------------------------------------------------------------------
' RETURN THE DATE TO A MODAL PICK
'-------------------------------------------------------------------------------
    'While DP_TryPickDate waits, hand it this moment and leave the worksheet alone
        If M_ModalPick_IsActive() Then
            M_ModalPick_ChooseNow
            Exit Sub
        End If

'-------------------------------------------------------------------------------
' LOAD SETTINGS
'-------------------------------------------------------------------------------
    'Ensure DatePicker settings are available before lifecycle behavior is evaluated
        M_Settings_EnsureLoaded

'-------------------------------------------------------------------------------
' CAPTURE PREVIOUS STATE
'-------------------------------------------------------------------------------
    'Capture the previous selected date
        OldSelectedDate = gDP_SelectedDate
    'Capture previous selected-date availability
        OldHasSelectedDate = gDP_HasSelectedDate
    'Mark rollback state as available
        StateCaptured = True

'-------------------------------------------------------------------------------
' RESOLVE CURRENT TIMESTAMP
'-------------------------------------------------------------------------------
    'Store the current system timestamp once for consistent write-back and refresh state
        NowValue = VBA.Now
    'Resolve the date-only part of the current timestamp
        NowDate = VBA.DateValue(NowValue)

'-------------------------------------------------------------------------------
' WRITE TO EXCEL
'-------------------------------------------------------------------------------
    'Write the date-time value to the current Excel target. NoTableGrow is
    'deliberately omitted so Now inherits the safe single-cell default rather
    'than opting into table-column expansion
        WriteResult = M_WriteBack_Apply(DP_WriteAction_DatePicker, NowValue)

'-------------------------------------------------------------------------------
' STORE SELECTED DATE AFTER SUCCESSFUL WRITE-BACK
'-------------------------------------------------------------------------------
    'Store the date only when at least one cell actually received it. Before #21
    'a zero-write raised out of the engine and never reached here, so the guard
    'preserves that contract now that a zero-write returns a complete result
        If WriteResult.WrittenCount > 0 Then
            'Store the date-only part as the active selected date
            M_FormBridge_SetSelectedDate NowDate, True
        End If

'-------------------------------------------------------------------------------
' CLOSE OR REFRESH FORM
'-------------------------------------------------------------------------------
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

'-------------------------------------------------------------------------------
' REPORT PARTIAL WRITE
'-------------------------------------------------------------------------------
    'Report once for the whole operation when some cells were not written
        M_WriteBack_ReportShortfall WriteResult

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
    'Restore previous transient state when available
        If StateCaptured Then
            'Suppress rollback errors
            On Error Resume Next
            'Restore the previous selected date and its availability
            M_FormBridge_SetSelectedDate OldSelectedDate, OldHasSelectedDate
            'Restore normal error handling
            On Error GoTo 0
        End If
    'Raise a descriptive error to the caller
        Err.Raise ErrorNumber, PROC_NAME, "DatePicker Now command failed: " & ErrorDescription

End Sub
