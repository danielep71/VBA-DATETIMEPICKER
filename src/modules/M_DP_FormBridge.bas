Attribute VB_Name = "M_DP_FormBridge"

Option Explicit
Option Private Module

'
'-------------------------------------------------------------------------------
' MODULE: M_DP_FormBridge
'-------------------------------------------------------------------------------
' PURPOSE
'   Bridges the picker and the loaded UF_DatePicker form: the initial and
'   selected-date state, refresh and unload
'
' WHY THIS EXISTS
'   The form reads its initial date and the current selection from shared
'   state that the picker, the lifecycle and the form itself update. The
'   bridge was one responsibility of M_DP_Core; one module now owns that
'   state and the form lookup (#59)
'
' INPUTS
'   None at module level
'
' RETURNS
'   Nothing at module level
'
' BEHAVIOR
'   Provides:
'     - M_FormBridge_ConsumeInitialDate, read once by the form on load
'     - M_FormBridge_SetInitialDate and M_FormBridge_SetSelectedDate, the only
'       production writers of the initial and selected-date state
'     - M_FormBridge_RefreshFromCell, M_FormBridge_RefreshSettings and
'       M_FormBridge_AfterSuccessfulSelection
'     - M_FormBridge_TryReuseLoadedPickerFromActiveCell and
'       M_FormBridge_UnloadLoadedPicker
'     - M_FormBridge_IsKnownClickHandler and M_FormBridge_IsKnownLabelAction,
'       the label action contract cDatePickerLabelHook checks when it binds a
'       label (#28)
'
' ERROR POLICY
'   Each procedure documents its own policy
'
' DEPENDENCIES
'   M_DP_Shared (DP_FORM_NAME, M_FormBridge_GetLoadedForm)
'   M_DP_FormLayout (DP_DAY_LABEL_COUNT, DP_PICKER_ITEM_COUNT)
'   M_DP_Timer (M_Timer_ApplyClockMode, M_Timer_Stop)
'   M_DP_Window (M_Window_MoveFormToMouse)
'   UF_DatePicker
'
' NOTES
'   Option Private Module keeps every procedure out of other VBA projects
'   and out of the macro dialog. Procedures are Public only where another
'   module of the project calls them
'
'   The date state stays Public so the form can read it and the regression
'   harness can arrange it; other modules write it only through the setters
'
' UPDATED
'   2026-12-13
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' PRIVATE CONSTANTS
'-------------------------------------------------------------------------------
    'Label action contract: the click handler of UF_DatePicker and the prefixes
    'of its indexed actions, as UF_PickerPanel_HandleAction reads them
    Private Const DP_LABEL_CLICK_HANDLER    As String = "UF_PickerPanel_HandleAction"   'Form click router
    Private Const DP_LABEL_ACTION_DAY       As String = "DAY_PICKED_"                   'Day-cell action prefix
    Private Const DP_LABEL_ACTION_PICKER    As String = "PICKER_ITEM_"                  'Picker-item action prefix

'-------------------------------------------------------------------------------
' PUBLIC STATE
'-------------------------------------------------------------------------------
    Public gDP_InitialDate              As Date                 'Initial date for next form instance
    Public gDP_HasInitialDate           As Boolean              'True when initial date is available
    Public gDP_SelectedDate             As Date                 'Currently selected date
    Public gDP_HasSelectedDate          As Boolean              'True when selected date is available


'
'-------------------------------------------------------------------------------
'
'                                  FORM BRIDGE
'
'-------------------------------------------------------------------------------
'

Public Function M_FormBridge_ConsumeInitialDate(ByRef InitialDate As Date) As Boolean

'
'-------------------------------------------------------------------------------
'                           CONSUME FORM INITIAL DATE
'-------------------------------------------------------------------------------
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
' Author: Daniele Penza
' Updated: 2026-04-28
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' RETURN INITIAL DATE
'-------------------------------------------------------------------------------
    'Return the pending initial date if available
        If gDP_HasInitialDate Then
            InitialDate = gDP_InitialDate
            M_FormBridge_ConsumeInitialDate = True
        Else
            InitialDate = VBA.Date
            M_FormBridge_ConsumeInitialDate = False
        End If

'-------------------------------------------------------------------------------
' CLEAR INITIAL DATE FLAG
'-------------------------------------------------------------------------------
    'Clear the bridge flag after consumption
        gDP_HasInitialDate = False

End Function

Public Sub M_FormBridge_SetInitialDate( _
    ByVal InitialDate As Date, _
    ByVal HasInitialDate As Boolean)
'
'-------------------------------------------------------------------------------
'                            STORE THE INITIAL DATE
'-------------------------------------------------------------------------------
' PURPOSE
'   Stores the initial date staged for the next form instance and whether it is available
'
' WHY THIS EXISTS
'   The initial date staged for the next form instance is form-bridge state. Other modules change it only through
'   this procedure, so the state has one owner (#59)
'
' INPUTS
'   InitialDate
'     Date the next form instance opens on; 0 when cleared
'
'   HasInitialDate
'     True when InitialDate holds a date
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Assigns gDP_InitialDate and gDP_HasInitialDate
'
' ERROR POLICY
'   Cannot raise
'
' DEPENDENCIES
'   gDP_InitialDate
'   gDP_HasInitialDate
'
' NOTES
'   Called by M_DP_Picker (DP_Preload_Impl, DP_Show_Impl, DP_Close_Impl) and
'   M_DP_Runtime (M_Lifecycle_TryClosePickerForm)
'
'   The regression harness may still assign the state directly
'
' Author: Daniele Penza
' Updated: 2026-12-04
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' STORE
'-------------------------------------------------------------------------------
    'Store the date and its availability
        gDP_InitialDate = InitialDate
        gDP_HasInitialDate = HasInitialDate

End Sub

Public Sub M_FormBridge_SetSelectedDate( _
    ByVal SelectedDate As Date, _
    ByVal HasSelectedDate As Boolean)
'
'-------------------------------------------------------------------------------
'                            STORE THE SELECTED DATE
'-------------------------------------------------------------------------------
' PURPOSE
'   Stores the selected date and whether it is available
'
' WHY THIS EXISTS
'   The selected date is form-bridge state. Other modules change it only through
'   this procedure, so the state has one owner (#59)
'
' INPUTS
'   SelectedDate
'     Date the picker shows as selected; 0 when cleared
'
'   HasSelectedDate
'     True when SelectedDate holds a date
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Assigns gDP_SelectedDate and gDP_HasSelectedDate
'
' ERROR POLICY
'   Cannot raise
'
' DEPENDENCIES
'   gDP_SelectedDate
'   gDP_HasSelectedDate
'
' NOTES
'   Called by M_DP_Picker (DP_Preload_Impl, DP_Show_Impl, M_Picker_SelectDate,
'   DP_Now_Impl) and UF_DatePicker (UF_DP_RefreshFromExternalSelection)
'
'   The regression harness may still assign the state directly
'
' Author: Daniele Penza
' Updated: 2026-12-04
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' STORE
'-------------------------------------------------------------------------------
    'Store the date and its availability
        gDP_SelectedDate = SelectedDate
        gDP_HasSelectedDate = HasSelectedDate

End Sub

Public Function M_FormBridge_TryReuseLoadedPickerFromActiveCell( _
    ByVal OffsetXPx As Long, _
    ByVal OffsetYPx As Long, _
    ByVal CenterOnMouse As Boolean) As Boolean
'
'-------------------------------------------------------------------------------
'             FORM BRIDGE TRY REUSE LOADED PICKER FROM ACTIVE CELL
'-------------------------------------------------------------------------------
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
' Author: Daniele Penza
' Updated: 2026-05-17
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME         As String = "M_FormBridge_TryReuseLoadedPickerFromActiveCell"

    Dim LoadedForm          As Object           'Already-loaded DatePicker form instance
    Dim ActiveCellRef       As Excel.Range      'Current ActiveCell reference
    Dim HandlerStep         As String           'Current handler step for diagnostics
    Dim ErrorNumber         As Long             'Captured runtime error number
    Dim ErrorDescription    As String           'Captured runtime error description

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
    'Set safe fallback result
        M_FormBridge_TryReuseLoadedPickerFromActiveCell = False
    'Enable controlled error handling
        On Error GoTo ErrorHandler
    'Initialize diagnostic step
        HandlerStep = "Initialize"

'-------------------------------------------------------------------------------
' RESOLVE LOADED FORM
'-------------------------------------------------------------------------------
    'Track the current handler step
        HandlerStep = "Resolve loaded DatePicker form"
    'Resolve the already-loaded DatePicker form without creating a default instance
        Set LoadedForm = M_FormBridge_GetLoadedForm(DP_FORM_NAME)
    'Exit when no DatePicker form is currently loaded
        If LoadedForm Is Nothing Then GoTo CleanExit
    'Exit when the DatePicker form is loaded but not visible
        If Not VBA.CBool(LoadedForm.Visible) Then GoTo CleanExit

'-------------------------------------------------------------------------------
' RESOLVE ACTIVE CELL
'-------------------------------------------------------------------------------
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

'-------------------------------------------------------------------------------
' REFRESH VISIBLE FORM
'-------------------------------------------------------------------------------
    'Track the current handler step
        HandlerStep = "Refresh visible picker from ActiveCell"
    'Refresh the visible picker from the current ActiveCell when available
        If Not ActiveCellRef Is Nothing Then
            M_FormBridge_RefreshFromCell ActiveCellRef
        End If

'-------------------------------------------------------------------------------
' REAPPLY CLOCK MODE
'-------------------------------------------------------------------------------
    'Track the current handler step
        HandlerStep = "Apply clock mode"
    'Reapply clock mode in case timer state was stale or reset
        M_Timer_ApplyClockMode

'-------------------------------------------------------------------------------
' REPOSITION FORM
'-------------------------------------------------------------------------------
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

'-------------------------------------------------------------------------------
' RETURN SUCCESS
'-------------------------------------------------------------------------------
    'Return success because the existing visible picker was reused
        M_FormBridge_TryReuseLoadedPickerFromActiveCell = True

'-------------------------------------------------------------------------------
' EXIT PROCEDURE
'-------------------------------------------------------------------------------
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

'-------------------------------------------------------------------------------
' ERROR HANDLER
'-------------------------------------------------------------------------------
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
'-------------------------------------------------------------------------------
'                         FORM BRIDGE REFRESH FROM CELL
'-------------------------------------------------------------------------------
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
' Author: Daniele Penza
' Updated: 2026-05-06
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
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

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
    'Protect caller from bridge failures
        On Error GoTo ErrorHandler

'-------------------------------------------------------------------------------
' VALIDATE INPUT
'-------------------------------------------------------------------------------
    'Exit when no target cell was supplied
        If TargetCell Is Nothing Then GoTo ExitProcedure

'-------------------------------------------------------------------------------
' NORMALIZE TARGET
'-------------------------------------------------------------------------------
    'Use the first physical cell defensively
        Set EffectiveCell = TargetCell.Cells(1, 1)
    'Normalize merged cells to the top-left cell of the merge area
        If EffectiveCell.MergeCells Then
            Set EffectiveCell = EffectiveCell.MergeArea.Cells(1, 1)
        End If

'-------------------------------------------------------------------------------
' SNAPSHOT DIAGNOSTIC CONTEXT
'-------------------------------------------------------------------------------
    'Capture workbook name for diagnostics
        WorkbookName = VBA.CStr(EffectiveCell.Worksheet.Parent.Name)
    'Capture worksheet name for diagnostics
        WorksheetName = VBA.CStr(EffectiveCell.Worksheet.Name)
    'Capture target address for diagnostics
        TargetAddress = VBA.CStr(EffectiveCell.Address(External:=True))

'-------------------------------------------------------------------------------
' RESOLVE TARGET DATE STATE
'-------------------------------------------------------------------------------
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

'-------------------------------------------------------------------------------
' RESOLVE LOADED FORM
'-------------------------------------------------------------------------------
    'Resolve the already-loaded DatePicker form instance
        Set LoadedForm = M_FormBridge_GetLoadedForm(DP_FORM_NAME)
    'Exit when the picker is not loaded
        If LoadedForm Is Nothing Then GoTo ExitProcedure
    'Exit when the picker is loaded but not visible
        If Not VBA.CBool(LoadedForm.Visible) Then GoTo ExitProcedure

'-------------------------------------------------------------------------------
' REFRESH FORM
'-------------------------------------------------------------------------------
    'Refresh the visible picker from the explicit target-cell date state
        LoadedForm.UF_DP_RefreshFromExternalSelection SelectedDate, HasSelectedDate

'-------------------------------------------------------------------------------
' EXIT PROCEDURE
'-------------------------------------------------------------------------------
ExitProcedure:
    'Release object references
        Set EffectiveCell = Nothing
    'Release object references
        Set LoadedForm = Nothing
    'Restore normal error handling
        On Error GoTo 0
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

Public Sub M_FormBridge_AfterSuccessfulSelection(ByVal SelectedDate As Date)

'
'-------------------------------------------------------------------------------
'                    FORM BRIDGE AFTER SUCCESSFUL SELECTION
'-------------------------------------------------------------------------------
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
' Author: Daniele Penza
' Updated: 2026-05-06
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME            As String = "M_FormBridge_AfterSuccessfulSelection" 'Current procedure name

    Dim LoadedForm             As Object       'Loaded DatePicker form instance
    Dim ErrorNumber            As Long         'Captured error number
    Dim ErrorDescription       As String       'Captured error description

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
    'Enable controlled error handling
        On Error GoTo ErrorHandler

'-------------------------------------------------------------------------------
' RESOLVE LOADED FORM
'-------------------------------------------------------------------------------
    'Retrieve the loaded DatePicker form instance
        Set LoadedForm = M_FormBridge_GetLoadedForm(DP_FORM_NAME)

'-------------------------------------------------------------------------------
' NOTIFY FORM
'-------------------------------------------------------------------------------
    'Notify the loaded form after successful selection
        If Not LoadedForm Is Nothing Then
            LoadedForm.UF_DP_AfterSuccessfulSelection SelectedDate
        End If

'-------------------------------------------------------------------------------
' EXIT PROCEDURE
'-------------------------------------------------------------------------------
    'Release object references
        Set LoadedForm = Nothing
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
    'Release object references
        Set LoadedForm = Nothing
    'Raise a descriptive error to the caller
        Err.Raise ErrorNumber, PROC_NAME, ErrorDescription

End Sub

Public Sub M_FormBridge_RefreshSettings()

'
'-------------------------------------------------------------------------------
'                         FORM BRIDGE REFRESH SETTINGS
'-------------------------------------------------------------------------------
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
' Author: Daniele Penza
' Updated: 2026-05-06
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME            As String = "M_FormBridge_RefreshSettings"

    Dim LoadedForm             As Object       'Loaded DatePicker form instance
    Dim ErrorNumber            As Long         'Captured error number
    Dim ErrorDescription       As String       'Captured error description

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
    'Enable controlled error handling
        On Error GoTo ErrorHandler

'-------------------------------------------------------------------------------
' RESOLVE LOADED FORM
'-------------------------------------------------------------------------------
    'Resolve the already-loaded DatePicker form instance
        Set LoadedForm = M_FormBridge_GetLoadedForm(DP_FORM_NAME)

'-------------------------------------------------------------------------------
' REFRESH SETTINGS
'-------------------------------------------------------------------------------
    'Refresh the DatePicker form when it is loaded
        If Not LoadedForm Is Nothing Then
            LoadedForm.UF_DP_RefreshSettings
        End If

'-------------------------------------------------------------------------------
' EXIT PROCEDURE
'-------------------------------------------------------------------------------
    'Release object references
        Set LoadedForm = Nothing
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
    'Release object references
        Set LoadedForm = Nothing
    'Raise a descriptive error to the caller
        Err.Raise ErrorNumber, PROC_NAME, ErrorDescription

End Sub

Private Sub M_FormBridge_UnloadLoadedPicker()

'
'-------------------------------------------------------------------------------
'                       FORM BRIDGE UNLOAD LOADED PICKER
'-------------------------------------------------------------------------------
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
' Author: Daniele Penza
' Updated: 2026-11-09
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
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

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
    'Protect DP_Show from all unload helper failures
        On Error GoTo FailSafe
    'Create the collection used to decouple scan and unload phases
        Set FormsToUnload = New Collection

'-------------------------------------------------------------------------------
' SCAN LOADED USERFORMS
'-------------------------------------------------------------------------------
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

'-------------------------------------------------------------------------------
' STOP TIMER
'-------------------------------------------------------------------------------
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

'-------------------------------------------------------------------------------
' EXIT WHEN NO PICKER IS LOADED
'-------------------------------------------------------------------------------
    'Exit cleanly after stale-timer cleanup when there is no loaded DatePicker form
        If FormsToUnload.Count = 0 Then GoTo CleanExit

'-------------------------------------------------------------------------------
' UNLOAD MATCHING FORMS
'-------------------------------------------------------------------------------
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

'-------------------------------------------------------------------------------
' EXIT PROCEDURE
'-------------------------------------------------------------------------------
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

'-------------------------------------------------------------------------------
' ERROR HANDLER
'-------------------------------------------------------------------------------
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
'-------------------------------------------------------------------------------
'
'                             LABEL ACTION CONTRACT
'
'-------------------------------------------------------------------------------
'

Public Function M_FormBridge_IsKnownClickHandler( _
    ByVal HandlerName As String) _
    As Boolean
'
'-------------------------------------------------------------------------------
'                        RECOGNIZE A LABEL CLICK HANDLER
'-------------------------------------------------------------------------------
' PURPOSE
'   Tells whether a method name is a click handler UF_DatePicker exposes for
'   its runtime labels
'
' WHY THIS EXISTS
'   cDatePickerLabelHook reaches the click handler by name through CallByName,
'   so a misspelled name used to fail only when the user clicked. VBA cannot
'   ask a UserForm whether it has a method without calling it, so the hook
'   checks the name against this registry when it binds the label (#28)
'
' INPUTS
'   HandlerName
'     Method name the hook would call on its owner form
'
' RETURNS
'   True when HandlerName names a registered click handler, compared without
'   regard to case or surrounding spaces, as CallByName resolves it; otherwise
'   False
'
' BEHAVIOR
'   Compares the trimmed name with the registered handler,
'   UF_PickerPanel_HandleAction
'
' ERROR POLICY
'   None. Never raises
'
' DEPENDENCIES
'   DP_LABEL_CLICK_HANDLER
'
' NOTES
'   Side-effect free: it never touches the form. tools/check_source.py checks
'   that UF_DatePicker declares every registered handler as a public method
'   taking the action name
'
' Author: Daniele Penza
' Updated: 2026-12-13
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' COMPARE WITH THE REGISTRY
'-------------------------------------------------------------------------------
    'Accept the registered click router of UF_DatePicker
        M_FormBridge_IsKnownClickHandler = _
            (VBA.StrComp(VBA.Trim$(HandlerName), DP_LABEL_CLICK_HANDLER, vbTextCompare) = 0)

End Function

Public Function M_FormBridge_IsKnownLabelAction( _
    ByVal ActionName As String) _
    As Boolean
'
'-------------------------------------------------------------------------------
'                         RECOGNIZE A LABEL ACTION NAME
'-------------------------------------------------------------------------------
' PURPOSE
'   Tells whether UF_PickerPanel_HandleAction routes an action name, without
'   running the action
'
' WHY THIS EXISTS
'   A label bound to an action the router does not know used to fail only
'   when the user clicked it. cDatePickerLabelHook checks the action against
'   this registry when it binds the label, so a wrong name fails while the
'   form is built (#28)
'
' INPUTS
'   ActionName
'     Action name a label would pass to the click handler
'
' RETURNS
'   True for a direct action the router handles, for DAY_PICKED_<n> with n from
'   1 to DP_DAY_LABEL_COUNT, and for PICKER_ITEM_<n> with n from 1 to
'   DP_PICKER_ITEM_COUNT. False for anything else, a blank name included
'
' BEHAVIOR
'   Normalizes the name as the router does (trimmed, upper case), accepts the
'   direct actions, then checks the index of a day-cell or picker-item action:
'   digits only and inside the grid or the panel
'
' ERROR POLICY
'   None. Never raises: an index too long to be a cell or an item is rejected
'   before it is converted
'
' DEPENDENCIES
'   DP_DAY_LABEL_COUNT, DP_PICKER_ITEM_COUNT (M_DP_FormLayout)
'   DP_LABEL_ACTION_DAY, DP_LABEL_ACTION_PICKER
'
' NOTES
'   Side-effect free. Whether a day cell holds a date is form state at click
'   time, not part of the binding, so the router still checks it.
'   tools/check_source.py checks that the direct actions listed here are the
'   ones UF_PickerPanel_HandleAction routes, with the same two prefixes
'
' Author: Daniele Penza
' Updated: 2026-12-13
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME As String = "M_DP_FormBridge.M_FormBridge_IsKnownLabelAction"

    Dim RoutedAction    As String       'Trimmed, upper-case action name
    Dim RawIndex        As String       'Index text after an action prefix
    Dim MaxIndex        As Long         'Highest index the prefix allows

'-------------------------------------------------------------------------------
' NORMALIZE INPUT
'-------------------------------------------------------------------------------
    'Normalize the action name the way the router does
        RoutedAction = VBA.UCase$(VBA.Trim$(ActionName))

'-------------------------------------------------------------------------------
' ACCEPT DIRECT ACTIONS
'-------------------------------------------------------------------------------
    'Accept the actions the router handles by name
        Select Case RoutedAction
            Case "PREV_MONTH", "NEXT_MONTH", "PREV_YEAR", "NEXT_YEAR", _
                "SHOW_MONTH_PANEL", "SHOW_YEAR_PANEL", "WRITE_NOW", "WRITE_TODAY", _
                "SHOW_SETTINGS", "HIDE_SETTINGS", "SAVE_SETTINGS", _
                "SHOW_SETTINGS_DISPLAY", "SHOW_SETTINGS_BEHAVIOR", _
                "SHOW_SETTINGS_INTEGRATION", "CLOSE_PICKER", "CLOSE"
                M_FormBridge_IsKnownLabelAction = True
                Exit Function
            Case Else
                M_FormBridge_IsKnownLabelAction = False
        End Select

'-------------------------------------------------------------------------------
' SPLIT AN INDEXED ACTION
'-------------------------------------------------------------------------------
    'Take the index and bound of a day-cell action
        If VBA.Left$(RoutedAction, VBA.Len(DP_LABEL_ACTION_DAY)) = DP_LABEL_ACTION_DAY Then
            RawIndex = VBA.Mid$(RoutedAction, VBA.Len(DP_LABEL_ACTION_DAY) + 1)
            MaxIndex = DP_DAY_LABEL_COUNT
    'Take the index and bound of a picker-item action
        ElseIf VBA.Left$(RoutedAction, VBA.Len(DP_LABEL_ACTION_PICKER)) = DP_LABEL_ACTION_PICKER Then
            RawIndex = VBA.Mid$(RoutedAction, VBA.Len(DP_LABEL_ACTION_PICKER) + 1)
            MaxIndex = DP_PICKER_ITEM_COUNT
    'Reject any other name
        Else
            Exit Function
        End If

'-------------------------------------------------------------------------------
' VALIDATE INDEX
'-------------------------------------------------------------------------------
    'Reject an empty, overlong or non-digit index before converting it
        If VBA.Len(RawIndex) = 0 Or VBA.Len(RawIndex) > 9 Then Exit Function
        If RawIndex Like "*[!0-9]*" Then Exit Function
    'Accept an index inside the grid or the panel
        M_FormBridge_IsKnownLabelAction = _
            (VBA.CLng(RawIndex) >= 1 And VBA.CLng(RawIndex) <= MaxIndex)

End Function
