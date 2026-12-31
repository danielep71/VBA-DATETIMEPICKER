Attribute VB_Name = "M_DP_SettingsApply"

Option Explicit
Option Private Module

'
'-------------------------------------------------------------------------------
' MODULE: M_DP_SettingsApply
'-------------------------------------------------------------------------------
' PURPOSE
'   Implements the supported setting setters: validate, store, persist, then
'   apply each change to the loaded form and the Excel integrations
'
' WHY THIS EXISTS
'   A setter changes a setting and then refreshes the form, the timer, the
'   right-click menu, the keyboard shortcut or the grid icon. Those services
'   read the settings from M_DP_Settings, so the setters cannot live there
'   without a dependency cycle between standard modules. They moved here
'   unchanged in behavior; M_DP_Settings keeps the state and its persistence
'   (#24)
'
' INPUTS
'   None at module level
'
' RETURNS
'   Nothing at module level
'
' BEHAVIOR
'   Provides the M_Settings_Set*_Impl implementations of the supported setters
'   and M_Settings_UseLocalNames_Impl, the compatibility wrapper. Each one:
'     - loads the settings when needed and exits when nothing changes
'     - validates the requested value
'     - stores it through the M_Settings_Store* procedures of M_DP_Settings
'     - persists it with M_Settings_Save and restores the previous value when
'       persistence fails
'     - refreshes the loaded form or the Excel integrations it affects
'
' ERROR POLICY
'   Each procedure documents its own policy. PROC_NAME keeps the supported
'   name, so the error source a caller sees is unchanged by the move
'
' DEPENDENCIES
'   M_DatePicker (DP_ClockMode, DP_SizeMode)
'   M_DP_Settings (state, M_Settings_Store*, M_Settings_Save, validation)
'   M_DP_Lease (M_Lease_IsOwner, M_Lease_ReportSettingNotApplied)
'   M_DP_FormBridge (M_FormBridge_RefreshSettings)
'   M_DP_Timer, M_DP_ContextMenu, M_DP_Keyboard, M_DP_GridIcon
'
' NOTES
'   Option Private Module keeps every procedure out of other VBA projects and
'   out of the macro dialog. Procedures are Public only because the facade
'   calls them
'
'   tools/check_module_deps.py keeps the standard modules free of dependency
'   cycles and keeps each setting variable written only by M_DP_Settings
'
' UPDATED
'   2027-01-04
'-------------------------------------------------------------------------------


'
'-------------------------------------------------------------------------------
'
'                                SETTING SETTERS
'
'-------------------------------------------------------------------------------
'

Public Sub M_Settings_SetFirstDayOfWeek_Impl(ByVal FirstDayOfWeek As Long)

'
'-------------------------------------------------------------------------------
'                             SET FIRST DAY OF WEEK
'-------------------------------------------------------------------------------
' PURPOSE
'   Implements the supported entry point M_DatePicker.M_Settings_SetFirstDayOfWeek
'
' WHY THIS EXISTS
'   The facade keeps the supported name and signature; the implementation
'   lives in this private module so internal code never calls the facade
'
' INPUTS
'   As documented on M_DatePicker.M_Settings_SetFirstDayOfWeek
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   As documented on M_DatePicker.M_Settings_SetFirstDayOfWeek
'
' ERROR POLICY
'   As documented on M_DatePicker.M_Settings_SetFirstDayOfWeek. PROC_NAME keeps the supported name, so the
'   error source a caller sees is unchanged
'
' DEPENDENCIES
'   M_Settings_EnsureLoaded
'   M_Settings_IsValidFirstDayOfWeek
'   M_Settings_Save
'   M_FormBridge_RefreshSettings
'   M_Settings_StoreFirstDayOfWeek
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
    Const PROC_NAME            As String = "M_Settings_SetFirstDayOfWeek"

    Dim OldFirstDay            As Long                  'Previous first-day setting
    Dim SettingChanged         As Boolean               'True when the requested value differs
    Dim SettingMutated         As Boolean               'True after in-memory state is changed
    Dim SettingPersisted       As Boolean               'True after settings are saved successfully
    Dim ErrorNumber            As Long                  'Captured error number
    Dim ErrorDescription       As String                'Captured error description

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
    'Enable controlled error handling
        On Error GoTo ErrorHandler

'-------------------------------------------------------------------------------
' VALIDATE INPUT
'-------------------------------------------------------------------------------
    'Reject unsupported first-day settings
        If Not M_Settings_IsValidFirstDayOfWeek(FirstDayOfWeek) Then
            Err.Raise vbObjectError + 513, PROC_NAME, _
                "FirstDayOfWeek must be vbSunday or vbMonday"
        End If

'-------------------------------------------------------------------------------
' LOAD CURRENT SETTINGS
'-------------------------------------------------------------------------------
    'Ensure existing settings are loaded before changing one value
        M_Settings_EnsureLoaded

'-------------------------------------------------------------------------------
' CAPTURE CURRENT SETTING
'-------------------------------------------------------------------------------
    'Capture the current first-day setting
        OldFirstDay = gDP_FirstDayOfWeek
    'Resolve whether the requested setting is different
        SettingChanged = (FirstDayOfWeek <> OldFirstDay)

'-------------------------------------------------------------------------------
' EXIT IF UNCHANGED
'-------------------------------------------------------------------------------
    'Exit when no setting change is required
        If Not SettingChanged Then Exit Sub

'-------------------------------------------------------------------------------
' UPDATE IN-MEMORY SETTING
'-------------------------------------------------------------------------------
    'Store the requested first-day setting
        M_Settings_StoreFirstDayOfWeek FirstDayOfWeek
    'Mark the in-memory setting as mutated
        SettingMutated = True

'-------------------------------------------------------------------------------
' PERSIST SETTING
'-------------------------------------------------------------------------------
    'Persist the updated settings
        M_Settings_Save
    'Mark the setting as persisted
        SettingPersisted = True

'-------------------------------------------------------------------------------
' REFRESH FORM
'-------------------------------------------------------------------------------
    'Refresh settings-dependent captions if the form is loaded
        M_FormBridge_RefreshSettings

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
    'Restore the previous in-memory setting when persistence failed after mutation
        If SettingMutated And Not SettingPersisted Then
            On Error Resume Next
            M_Settings_StoreFirstDayOfWeek OldFirstDay
            On Error GoTo 0
        End If
    'Raise a descriptive error to the caller
        Err.Raise ErrorNumber, PROC_NAME, _
            "First-day-of-week update failed: " & ErrorDescription

End Sub

Public Sub M_Settings_SetFirstDayOfWeekText_Impl(ByVal FirstDayOfWeekText As String)

'
'-------------------------------------------------------------------------------
'                        SET FIRST DAY OF WEEK FROM TEXT
'-------------------------------------------------------------------------------
' PURPOSE
'   Implements the supported entry point M_DatePicker.M_Settings_SetFirstDayOfWeekText
'
' WHY THIS EXISTS
'   The facade keeps the supported name and signature; the implementation
'   lives in this private module so internal code never calls the facade
'
' INPUTS
'   As documented on M_DatePicker.M_Settings_SetFirstDayOfWeekText
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   As documented on M_DatePicker.M_Settings_SetFirstDayOfWeekText
'
' ERROR POLICY
'   As documented on M_DatePicker.M_Settings_SetFirstDayOfWeekText. PROC_NAME keeps the supported name, so the
'   error source a caller sees is unchanged
'
' DEPENDENCIES
'   M_Settings_TryParseFirstDayOfWeek
'   M_Settings_SetFirstDayOfWeek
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
    Const PROC_NAME         As String = "M_Settings_SetFirstDayOfWeekText"

    Dim EffectiveText       As String           'Normalized input text
    Dim ParsedValue         As Long             'Parsed first-day value

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
    'Enable controlled error handling
        On Error GoTo ErrorHandler

'-------------------------------------------------------------------------------
' NORMALIZE INPUT
'-------------------------------------------------------------------------------
    'Normalize the supplied first-day text
        EffectiveText = Trim$(FirstDayOfWeekText)
    'Reject blank first-day text
        If Len(EffectiveText) = 0 Then
            Err.Raise vbObjectError + 513, PROC_NAME, _
                "FirstDayOfWeekText cannot be blank"
        End If

'-------------------------------------------------------------------------------
' PARSE INPUT
'-------------------------------------------------------------------------------
    'Parse the supplied first-day text
        If Not M_Settings_TryParseFirstDayOfWeek(EffectiveText, ParsedValue) Then
            Err.Raise vbObjectError + 514, PROC_NAME, _
                "FirstDayOfWeekText must resolve to vbSunday or vbMonday"
        End If

'-------------------------------------------------------------------------------
' SAVE SETTING
'-------------------------------------------------------------------------------
    'Save the parsed first-day setting through the canonical setter
        M_Settings_SetFirstDayOfWeek_Impl ParsedValue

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
            "First-day-of-week text update failed: " & Err.Description

End Sub

Public Sub M_Settings_SetUseLocalNames_Impl(ByVal UseLocalDayNames As Boolean)

'
'-------------------------------------------------------------------------------
'                              SET USE LOCAL NAMES
'-------------------------------------------------------------------------------
' PURPOSE
'   Implements the supported entry point M_DatePicker.M_Settings_SetUseLocalNames
'
' WHY THIS EXISTS
'   The facade keeps the supported name and signature; the implementation
'   lives in this private module so internal code never calls the facade
'
' INPUTS
'   As documented on M_DatePicker.M_Settings_SetUseLocalNames
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   As documented on M_DatePicker.M_Settings_SetUseLocalNames
'
' ERROR POLICY
'   As documented on M_DatePicker.M_Settings_SetUseLocalNames. PROC_NAME keeps the supported name, so the
'   error source a caller sees is unchanged
'
' DEPENDENCIES
'   M_Settings_EnsureLoaded
'   M_Settings_Save
'   M_FormBridge_RefreshSettings
'   M_Settings_StoreUseLocalNames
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
    Const PROC_NAME         As String = "M_Settings_SetUseLocalNames"

    Dim OldUseLocalNames    As Boolean          'Previous local-name setting
    Dim SettingsMutated     As Boolean          'True after in-memory setting is changed
    Dim SettingsPersisted   As Boolean          'True after settings are saved successfully
    Dim ErrorNumber         As Long             'Captured error number
    Dim ErrorDescription    As String           'Captured error description

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
    'Enable controlled error handling
        On Error GoTo ErrorHandler

'-------------------------------------------------------------------------------
' LOAD CURRENT SETTINGS
'-------------------------------------------------------------------------------
    'Ensure existing settings are loaded before changing one value
        M_Settings_EnsureLoaded

'-------------------------------------------------------------------------------
' EXIT IF UNCHANGED
'-------------------------------------------------------------------------------
    'Exit when the requested setting is already active
        If gDP_UseLocalNames = UseLocalDayNames Then Exit Sub

'-------------------------------------------------------------------------------
' CAPTURE CURRENT SETTING
'-------------------------------------------------------------------------------
    'Capture the current local-name setting for rollback
        OldUseLocalNames = gDP_UseLocalNames

'-------------------------------------------------------------------------------
' UPDATE IN-MEMORY SETTING
'-------------------------------------------------------------------------------
    'Store the requested local-name setting
        M_Settings_StoreUseLocalNames UseLocalDayNames
    'Mark settings as mutated
        SettingsMutated = True

'-------------------------------------------------------------------------------
' PERSIST SETTING
'-------------------------------------------------------------------------------
    'Persist the updated settings
        M_Settings_Save
    'Mark settings as persisted
        SettingsPersisted = True

'-------------------------------------------------------------------------------
' REFRESH FORM
'-------------------------------------------------------------------------------
    'Refresh settings-dependent captions if the form is loaded
        M_FormBridge_RefreshSettings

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
    'Restore the previous in-memory setting if persistence failed after mutation
        If SettingsMutated And Not SettingsPersisted Then
            On Error Resume Next
            M_Settings_StoreUseLocalNames OldUseLocalNames
            On Error GoTo 0
        End If
    'Raise a descriptive error to the caller
        Err.Raise ErrorNumber, PROC_NAME, _
            "Use-local-names setting update failed: " & ErrorDescription

End Sub

Public Sub M_Settings_SetEnableKeyboardShortcut_Impl(ByVal EnableKeyboardShortcut As Boolean)

'
'-------------------------------------------------------------------------------
'                         SET ENABLE KEYBOARD SHORTCUT
'-------------------------------------------------------------------------------
' PURPOSE
'   Implements the supported entry point M_DatePicker.M_Settings_SetEnableKeyboardShortcut
'
' WHY THIS EXISTS
'   The facade keeps the supported name and signature; the implementation
'   lives in this private module so internal code never calls the facade
'
' INPUTS
'   As documented on M_DatePicker.M_Settings_SetEnableKeyboardShortcut
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   As documented on M_DatePicker.M_Settings_SetEnableKeyboardShortcut
'
' ERROR POLICY
'   As documented on M_DatePicker.M_Settings_SetEnableKeyboardShortcut. PROC_NAME keeps the supported name, so the
'   error source a caller sees is unchanged
'
' DEPENDENCIES
'   M_Settings_EnsureLoaded
'   M_Settings_Save
'   M_Lease_IsOwner
'   M_Lease_ReportSettingNotApplied
'   M_KeyboardShortcut_Update
'   gDP_EnableKeyboardShortcut
'   M_Settings_StoreEnableKeyboardShortcut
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
    Const PROC_NAME             As String = "M_Settings_SetEnableKeyboardShortcut"

    Dim OldEnableKeyboard       As Boolean      'Previous keyboard shortcut setting
    Dim NewEnableKeyboard       As Boolean      'Resolved keyboard shortcut setting
    Dim SettingsChanged         As Boolean      'True when the resolved setting differs
    Dim OwnsRuntime             As Boolean      'True when this copy owns the provider lease
    Dim SettingsMutated         As Boolean      'True after in-memory settings are changed
    Dim SettingsPersisted       As Boolean      'True after settings are saved successfully
    Dim ErrorNumber             As Long         'Captured error number
    Dim ErrorDescription        As String       'Captured error description
    Dim HandlerStep             As String       'Current handler step for diagnostics

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
    'Enable controlled error handling
        On Error GoTo ErrorHandler
    'Initialize diagnostic step
        HandlerStep = "Initialize"

'-------------------------------------------------------------------------------
' LOAD CURRENT SETTINGS
'-------------------------------------------------------------------------------
    'Track the current handler step
        HandlerStep = "Ensure settings loaded"
    'Ensure existing settings are loaded before changing one value
        M_Settings_EnsureLoaded

'-------------------------------------------------------------------------------
' CAPTURE CURRENT SETTING
'-------------------------------------------------------------------------------
    'Track the current handler step
        HandlerStep = "Capture current setting"
    'Capture the current keyboard shortcut setting
        OldEnableKeyboard = gDP_EnableKeyboardShortcut
    'Initialize the resolved keyboard shortcut setting from the requested value
        NewEnableKeyboard = EnableKeyboardShortcut

'-------------------------------------------------------------------------------
' PROTECT MANUAL ACCESS PATH
'-------------------------------------------------------------------------------
    'Deliberately empty. An earlier design forced the keyboard shortcut back on
    'when right-click and the grid icon were both disabled. Zero built-in entry
    'paths is a valid configuration, so the resolved value above is carried
    'forward unchanged. Do not reintroduce a fallback here: see #42

'-------------------------------------------------------------------------------
' RESOLVE CHANGE FLAG
'-------------------------------------------------------------------------------
    'Track the current handler step
        HandlerStep = "Resolve change flag"
    'Resolve whether the final keyboard shortcut setting changed
        SettingsChanged = (NewEnableKeyboard <> OldEnableKeyboard)

'-------------------------------------------------------------------------------
' RESOLVE PROVIDER OWNERSHIP
'-------------------------------------------------------------------------------
    'Track the current handler step
        HandlerStep = "Resolve provider ownership"
    'Only the copy that owns the provider lease may touch Application.OnKey (#194)
        OwnsRuntime = M_Lease_IsOwner()

'-------------------------------------------------------------------------------
' SYNCHRONIZE ONLY WHEN SETTING IS UNCHANGED
'-------------------------------------------------------------------------------
    'Synchronize Application.OnKey and exit when no persisted setting changed
        If Not SettingsChanged Then
            'Leave the shared binding to the owning copy and report why
            If Not OwnsRuntime Then
                HandlerStep = "Report setting not applied"
                M_Lease_ReportSettingNotApplied PROC_NAME
                Exit Sub
            End If
            'Track the current handler step
            HandlerStep = "Synchronize keyboard shortcut"
            'Synchronize keyboard shortcut integration with the current setting
            M_KeyboardShortcut_Update
            'Exit because no registry write is required
            Exit Sub
        End If

'-------------------------------------------------------------------------------
' UPDATE IN-MEMORY SETTING
'-------------------------------------------------------------------------------
    'Track the current handler step
        HandlerStep = "Update in-memory setting"
    'Store the resolved keyboard shortcut setting
        M_Settings_StoreEnableKeyboardShortcut NewEnableKeyboard
    'Mark settings as mutated
        SettingsMutated = True

'-------------------------------------------------------------------------------
' PERSIST SETTING
'-------------------------------------------------------------------------------
    'Track the current handler step
        HandlerStep = "Persist setting"
    'Persist the updated settings
        M_Settings_Save
    'Mark settings as persisted
        SettingsPersisted = True

'-------------------------------------------------------------------------------
' DEFER TO THE OWNING COPY
'-------------------------------------------------------------------------------
    'Leave the shared binding to the owning copy and report why. The saved value
    'is applied by that copy, at the latest when DP_Start reads it
        If Not OwnsRuntime Then
            HandlerStep = "Report setting not applied"
            M_Lease_ReportSettingNotApplied PROC_NAME
            Exit Sub
        End If

'-------------------------------------------------------------------------------
' SYNCHRONIZE KEYBOARD SHORTCUT
'-------------------------------------------------------------------------------
    'Track the current handler step
        HandlerStep = "Synchronize keyboard shortcut"
    'Synchronize keyboard shortcut integration with the saved setting
        M_KeyboardShortcut_Update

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
    'Restore the previous in-memory setting when persistence failed after mutation
        If SettingsMutated And Not SettingsPersisted Then
            'Suppress rollback errors
            On Error Resume Next
            'Restore the previous keyboard shortcut setting
            M_Settings_StoreEnableKeyboardShortcut OldEnableKeyboard
            'Restore normal error handling
            On Error GoTo 0
        End If
    'Raise a descriptive error to the caller
        Err.Raise ErrorNumber, _
            PROC_NAME & " | Step=" & HandlerStep, _
            "Keyboard shortcut setting update failed: " & ErrorDescription

End Sub

Public Sub M_Settings_SetOpenOnDoubleClick_Impl(ByVal OpenOnDoubleClick As Boolean)

'
'-------------------------------------------------------------------------------
'                           SET OPEN ON DOUBLE-CLICK
'-------------------------------------------------------------------------------
' PURPOSE
'   Implements the supported entry point M_DatePicker.M_Settings_SetOpenOnDoubleClick
'
' WHY THIS EXISTS
'   The facade keeps the supported name and signature; the implementation
'   lives in this private module so internal code never calls the facade
'
' INPUTS
'   As documented on M_DatePicker.M_Settings_SetOpenOnDoubleClick
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   As documented on M_DatePicker.M_Settings_SetOpenOnDoubleClick
'
' ERROR POLICY
'   As documented on M_DatePicker.M_Settings_SetOpenOnDoubleClick. PROC_NAME keeps the supported name, so the
'   error source a caller sees is unchanged
'
' DEPENDENCIES
'   M_Settings_EnsureLoaded
'   M_Settings_Save
'   M_Settings_StoreOpenOnDoubleClick
'
' NOTES
'   Internal code calls this procedure, never the facade wrapper
'
' Author: Daniele Penza
' Updated: 2027-01-04
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME         As String = "M_Settings_SetOpenOnDoubleClick"

    Dim OldDoubleClick      As Boolean      'Previous double-click setting
    Dim SettingsMutated     As Boolean      'True after in-memory setting is changed
    Dim SettingsPersisted   As Boolean      'True after settings are saved successfully
    Dim ErrorNumber         As Long         'Captured error number
    Dim ErrorDescription    As String       'Captured error description

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
    'Enable controlled error handling
        On Error GoTo ErrorHandler

'-------------------------------------------------------------------------------
' LOAD CURRENT SETTINGS
'-------------------------------------------------------------------------------
    'Ensure existing settings are loaded before changing one value
        M_Settings_EnsureLoaded

'-------------------------------------------------------------------------------
' EXIT IF UNCHANGED
'-------------------------------------------------------------------------------
    'Exit when the requested setting is already active
        If gDP_OpenOnDoubleClick = OpenOnDoubleClick Then Exit Sub

'-------------------------------------------------------------------------------
' CAPTURE CURRENT SETTING
'-------------------------------------------------------------------------------
    'Capture the current setting for rollback
        OldDoubleClick = gDP_OpenOnDoubleClick

'-------------------------------------------------------------------------------
' UPDATE IN-MEMORY SETTING
'-------------------------------------------------------------------------------
    'Store the requested double-click setting
        M_Settings_StoreOpenOnDoubleClick OpenOnDoubleClick
    'Mark settings as mutated
        SettingsMutated = True

'-------------------------------------------------------------------------------
' PERSIST SETTING
'-------------------------------------------------------------------------------
    'Persist the updated settings
        M_Settings_Save
    'Mark settings as persisted
        SettingsPersisted = True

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
    'Restore the previous in-memory setting if persistence failed after mutation
        If SettingsMutated And Not SettingsPersisted Then
            On Error Resume Next
            M_Settings_StoreOpenOnDoubleClick OldDoubleClick
            On Error GoTo 0
        End If
    'Raise a descriptive error to the caller
        Err.Raise ErrorNumber, PROC_NAME, _
            "Double-click setting update failed: " & ErrorDescription

End Sub

Public Sub M_Settings_SetUseWinAPI_Impl(ByVal UseWinAPI As Boolean)

'
'-------------------------------------------------------------------------------
'                                SET USE WINAPI
'-------------------------------------------------------------------------------
' PURPOSE
'   Implements the supported entry point M_DatePicker.M_Settings_SetUseWinAPI
'
' WHY THIS EXISTS
'   The facade keeps the supported name and signature; the implementation
'   lives in this private module so internal code never calls the facade
'
' INPUTS
'   As documented on M_DatePicker.M_Settings_SetUseWinAPI
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   As documented on M_DatePicker.M_Settings_SetUseWinAPI
'
' ERROR POLICY
'   As documented on M_DatePicker.M_Settings_SetUseWinAPI. PROC_NAME keeps the supported name, so the
'   error source a caller sees is unchanged
'
' DEPENDENCIES
'   M_Settings_EnsureLoaded
'   M_Settings_Save
'   M_Platform_CanUseWinAPI
'   gDP_UseWinAPI
'   M_Settings_StoreUseWinAPI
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
    Const PROC_NAME             As String = "M_Settings_SetUseWinAPI"

    Dim OldUseWinAPI            As Boolean      'Previous WinAPI setting
    Dim NewUseWinAPI            As Boolean      'Resolved WinAPI setting
    Dim PlatformCanUseWinAPI    As Boolean      'True when WinAPI helpers are supported
    Dim SettingsChanged         As Boolean      'True when the resolved setting differs
    Dim SettingsMutated         As Boolean      'True after in-memory setting is changed
    Dim SettingsPersisted       As Boolean      'True after settings are saved successfully
    Dim ErrorNumber             As Long         'Captured error number
    Dim ErrorDescription        As String       'Captured error description
    Dim HandlerStep             As String       'Current handler step for diagnostics

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
    'Enable controlled error handling
        On Error GoTo ErrorHandler
    'Initialize diagnostic step
        HandlerStep = "Initialize"

'-------------------------------------------------------------------------------
' LOAD CURRENT SETTINGS
'-------------------------------------------------------------------------------
    'Track the current handler step
        HandlerStep = "Ensure settings loaded"
    'Ensure existing settings are loaded before changing one value
        M_Settings_EnsureLoaded

'-------------------------------------------------------------------------------
' RESOLVE PLATFORM CAPABILITY
'-------------------------------------------------------------------------------
    'Track the current handler step
        HandlerStep = "Resolve platform capability"
    'Resolve whether WinAPI helpers can be used on the current platform
        PlatformCanUseWinAPI = M_Platform_CanUseWinAPI

'-------------------------------------------------------------------------------
' CAPTURE CURRENT SETTING
'-------------------------------------------------------------------------------
    'Track the current handler step
        HandlerStep = "Capture current setting"
    'Capture the current WinAPI setting
        OldUseWinAPI = gDP_UseWinAPI

'-------------------------------------------------------------------------------
' NORMALIZE REQUESTED SETTING
'-------------------------------------------------------------------------------
    'Track the current handler step
        HandlerStep = "Normalize requested setting"
    'Initialize the resolved WinAPI setting from the requested value
        NewUseWinAPI = UseWinAPI
    'Force WinAPI off when the current platform does not support it
        If Not PlatformCanUseWinAPI Then NewUseWinAPI = False

'-------------------------------------------------------------------------------
' EXIT IF UNCHANGED
'-------------------------------------------------------------------------------
    'Track the current handler step
        HandlerStep = "Resolve change flag"
    'Resolve whether the final WinAPI setting changed
        SettingsChanged = (NewUseWinAPI <> OldUseWinAPI)
    'Exit when no setting change is required
        If Not SettingsChanged Then Exit Sub

'-------------------------------------------------------------------------------
' UPDATE IN-MEMORY SETTING
'-------------------------------------------------------------------------------
    'Track the current handler step
        HandlerStep = "Update in-memory setting"
    'Store the resolved WinAPI setting
        M_Settings_StoreUseWinAPI NewUseWinAPI
    'Mark settings as mutated
        SettingsMutated = True

'-------------------------------------------------------------------------------
' PERSIST SETTING
'-------------------------------------------------------------------------------
    'Track the current handler step
        HandlerStep = "Persist setting"
    'Persist the updated settings
        M_Settings_Save
    'Mark settings as persisted
        SettingsPersisted = True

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
    'Restore the previous in-memory setting when persistence failed after mutation
        If SettingsMutated And Not SettingsPersisted Then
            'Suppress rollback errors
            On Error Resume Next
            'Restore the previous WinAPI setting
            M_Settings_StoreUseWinAPI OldUseWinAPI
            'Restore normal error handling
            On Error GoTo 0
        End If
    'Raise a descriptive error to the caller
        Err.Raise ErrorNumber, _
            PROC_NAME & " | Step=" & HandlerStep, _
            "WinAPI setting update failed: " & ErrorDescription

End Sub

Public Sub M_Settings_SetAllowOutsideMonthSelection_Impl(ByVal AllowOutsideMonthSelection As Boolean)

'
'-------------------------------------------------------------------------------
'                       SET ALLOW OUTSIDE MONTH SELECTION
'-------------------------------------------------------------------------------
' PURPOSE
'   Implements the supported entry point M_DatePicker.M_Settings_SetAllowOutsideMonthSelection
'
' WHY THIS EXISTS
'   The facade keeps the supported name and signature; the implementation
'   lives in this private module so internal code never calls the facade
'
' INPUTS
'   As documented on M_DatePicker.M_Settings_SetAllowOutsideMonthSelection
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   As documented on M_DatePicker.M_Settings_SetAllowOutsideMonthSelection
'
' ERROR POLICY
'   As documented on M_DatePicker.M_Settings_SetAllowOutsideMonthSelection. PROC_NAME keeps the supported name, so the
'   error source a caller sees is unchanged
'
' DEPENDENCIES
'   M_Settings_EnsureLoaded
'   M_Settings_Save
'   M_FormBridge_RefreshSettings
'   M_Settings_StoreAllowOutsideMonthSelection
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
    Const PROC_NAME         As String = "M_Settings_SetAllowOutsideMonthSelection"

    Dim OldAllowOutside     As Boolean      'Previous outside-month setting
    Dim SettingsMutated     As Boolean      'True after in-memory setting is changed
    Dim SettingsPersisted   As Boolean      'True after settings are saved successfully
    Dim ErrorNumber         As Long         'Captured error number
    Dim ErrorDescription    As String       'Captured error description

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
    'Enable controlled error handling
        On Error GoTo ErrorHandler

'-------------------------------------------------------------------------------
' LOAD CURRENT SETTINGS
'-------------------------------------------------------------------------------
    'Ensure existing settings are loaded before changing one value
        M_Settings_EnsureLoaded

'-------------------------------------------------------------------------------
' EXIT IF UNCHANGED
'-------------------------------------------------------------------------------
    'Exit when the requested setting is already active
        If gDP_AllowOutsideMonthSelection = AllowOutsideMonthSelection Then Exit Sub

'-------------------------------------------------------------------------------
' CAPTURE CURRENT SETTING
'-------------------------------------------------------------------------------
    'Capture the current outside-month setting for rollback
        OldAllowOutside = gDP_AllowOutsideMonthSelection

'-------------------------------------------------------------------------------
' UPDATE IN-MEMORY SETTING
'-------------------------------------------------------------------------------
    'Store the requested outside-month setting
        M_Settings_StoreAllowOutsideMonthSelection AllowOutsideMonthSelection
    'Mark settings as mutated
        SettingsMutated = True

'-------------------------------------------------------------------------------
' PERSIST SETTING
'-------------------------------------------------------------------------------
    'Persist the updated settings
        M_Settings_Save
    'Mark settings as persisted
        SettingsPersisted = True

'-------------------------------------------------------------------------------
' REFRESH FORM
'-------------------------------------------------------------------------------
    'Refresh settings-dependent captions if the form is loaded
        M_FormBridge_RefreshSettings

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
    'Restore the previous in-memory setting if persistence failed after mutation
        If SettingsMutated And Not SettingsPersisted Then
            On Error Resume Next
            M_Settings_StoreAllowOutsideMonthSelection OldAllowOutside
            On Error GoTo 0
        End If
    'Raise a descriptive error to the caller
        Err.Raise ErrorNumber, PROC_NAME, _
            "Allow-outside-month-selection setting update failed: " & ErrorDescription

End Sub

Public Sub M_Settings_SetHighlightWeekends_Impl(ByVal HighlightWeekends As Boolean)

'
'-------------------------------------------------------------------------------
'                            SET HIGHLIGHT WEEKENDS
'-------------------------------------------------------------------------------
' PURPOSE
'   Implements the supported entry point M_DatePicker.M_Settings_SetHighlightWeekends
'
' WHY THIS EXISTS
'   The facade keeps the supported name and signature; the implementation
'   lives in this private module so internal code never calls the facade
'
' INPUTS
'   As documented on M_DatePicker.M_Settings_SetHighlightWeekends
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   As documented on M_DatePicker.M_Settings_SetHighlightWeekends
'
' ERROR POLICY
'   As documented on M_DatePicker.M_Settings_SetHighlightWeekends. PROC_NAME keeps the supported name, so the
'   error source a caller sees is unchanged
'
' DEPENDENCIES
'   M_Settings_EnsureLoaded
'   M_Settings_Save
'   M_FormBridge_RefreshSettings
'   UF_DatePicker.UF_DP_RefreshSettings
'   M_Settings_StoreHighlightWeekends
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
    Const PROC_NAME         As String = "M_Settings_SetHighlightWeekends" 'Current procedure name

    Dim OldHighlight        As Boolean      'Previous weekend-highlight setting
    Dim SettingsMutated     As Boolean      'True after in-memory setting is changed
    Dim SettingsPersisted   As Boolean      'True after settings are saved successfully
    Dim ErrorNumber         As Long         'Captured error number
    Dim ErrorDescription    As String       'Captured error description

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
    'Enable controlled error handling
        On Error GoTo ErrorHandler

'-------------------------------------------------------------------------------
' LOAD CURRENT SETTINGS
'-------------------------------------------------------------------------------
    'Ensure existing settings are loaded before changing one value
        M_Settings_EnsureLoaded

'-------------------------------------------------------------------------------
' EXIT IF UNCHANGED
'-------------------------------------------------------------------------------
    'Exit when the requested setting is already active
        If gDP_HighlightWeekends = HighlightWeekends Then Exit Sub

'-------------------------------------------------------------------------------
' CAPTURE CURRENT SETTING
'-------------------------------------------------------------------------------
    'Capture the current weekend-highlight setting for rollback
        OldHighlight = gDP_HighlightWeekends

'-------------------------------------------------------------------------------
' UPDATE IN-MEMORY SETTING
'-------------------------------------------------------------------------------
    'Store the requested weekend-highlight setting
        M_Settings_StoreHighlightWeekends HighlightWeekends
    'Mark settings as mutated
        SettingsMutated = True

'-------------------------------------------------------------------------------
' PERSIST SETTING
'-------------------------------------------------------------------------------
    'Persist the updated settings
        M_Settings_Save
    'Mark settings as persisted
        SettingsPersisted = True

'-------------------------------------------------------------------------------
' SYNCHRONIZE LOADED FORM
'-------------------------------------------------------------------------------
    'Delegate loaded-form synchronization to the form bridge
        M_FormBridge_RefreshSettings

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
    'Restore the previous in-memory setting if persistence failed after mutation
        If SettingsMutated And Not SettingsPersisted Then
            On Error Resume Next
            M_Settings_StoreHighlightWeekends OldHighlight
            On Error GoTo 0
        End If
    'Raise a descriptive error to the caller
        Err.Raise ErrorNumber, PROC_NAME, _
            "Weekend-highlight setting update failed: " & ErrorDescription

End Sub

Public Sub M_Settings_SetCloseAfterSelection_Impl(ByVal CloseAfterSelection As Boolean)

'
'-------------------------------------------------------------------------------
'                           SET CLOSE AFTER SELECTION
'-------------------------------------------------------------------------------
' PURPOSE
'   Implements the supported entry point M_DatePicker.M_Settings_SetCloseAfterSelection
'
' WHY THIS EXISTS
'   The facade keeps the supported name and signature; the implementation
'   lives in this private module so internal code never calls the facade
'
' INPUTS
'   As documented on M_DatePicker.M_Settings_SetCloseAfterSelection
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   As documented on M_DatePicker.M_Settings_SetCloseAfterSelection
'
' ERROR POLICY
'   As documented on M_DatePicker.M_Settings_SetCloseAfterSelection. PROC_NAME keeps the supported name, so the
'   error source a caller sees is unchanged
'
' DEPENDENCIES
'   M_Settings_EnsureLoaded
'   M_Settings_Save
'   M_Settings_StoreCloseAfterSelection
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
    Const PROC_NAME         As String = "M_Settings_SetCloseAfterSelection"

    Dim OldCloseAfter       As Boolean      'Previous close-after-selection setting
    Dim SettingsMutated     As Boolean      'True after in-memory setting is changed
    Dim SettingsPersisted   As Boolean      'True after settings are saved successfully
    Dim ErrorNumber         As Long         'Captured error number
    Dim ErrorDescription    As String       'Captured error description

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
    'Enable controlled error handling
        On Error GoTo ErrorHandler

'-------------------------------------------------------------------------------
' LOAD CURRENT SETTINGS
'-------------------------------------------------------------------------------
    'Ensure existing settings are loaded before changing one value
        M_Settings_EnsureLoaded

'-------------------------------------------------------------------------------
' EXIT IF UNCHANGED
'-------------------------------------------------------------------------------
    'Exit when the requested setting is already active
        If gDP_CloseAfterSelection = CloseAfterSelection Then Exit Sub

'-------------------------------------------------------------------------------
' CAPTURE CURRENT SETTING
'-------------------------------------------------------------------------------
    'Capture the current setting for rollback
        OldCloseAfter = gDP_CloseAfterSelection

'-------------------------------------------------------------------------------
' UPDATE IN-MEMORY SETTING
'-------------------------------------------------------------------------------
    'Store the requested close-after-selection setting
        M_Settings_StoreCloseAfterSelection CloseAfterSelection
    'Mark settings as mutated
        SettingsMutated = True

'-------------------------------------------------------------------------------
' PERSIST SETTING
'-------------------------------------------------------------------------------
    'Persist the updated settings
        M_Settings_Save
    'Mark settings as persisted
        SettingsPersisted = True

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
    'Restore the previous in-memory setting if persistence failed after mutation
        If SettingsMutated And Not SettingsPersisted Then
            On Error Resume Next
            M_Settings_StoreCloseAfterSelection OldCloseAfter
            On Error GoTo 0
        End If
    'Raise a descriptive error to the caller
        Err.Raise ErrorNumber, PROC_NAME, _
            "Close-after-selection setting update failed: " & ErrorDescription

End Sub

Public Sub M_Settings_SetClockMode_Impl(ByVal ClockMode As DP_ClockMode)

'
'-------------------------------------------------------------------------------
'                                SET CLOCK MODE
'-------------------------------------------------------------------------------
' PURPOSE
'   Implements the supported entry point M_DatePicker.M_Settings_SetClockMode
'
' WHY THIS EXISTS
'   The facade keeps the supported name and signature; the implementation
'   lives in this private module so internal code never calls the facade
'
' INPUTS
'   As documented on M_DatePicker.M_Settings_SetClockMode
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   As documented on M_DatePicker.M_Settings_SetClockMode
'
' ERROR POLICY
'   As documented on M_DatePicker.M_Settings_SetClockMode. PROC_NAME keeps the supported name, so the
'   error source a caller sees is unchanged
'
' DEPENDENCIES
'   M_Settings_IsValidClockMode
'   M_Settings_EnsureLoaded
'   M_Settings_Save
'   M_Timer_ApplyClockMode
'   M_Settings_StoreClockMode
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
    Const PROC_NAME         As String = "M_Settings_SetClockMode"

    Dim OldClockMode        As DP_ClockMode     'Previous clock-mode setting
    Dim SettingsMutated     As Boolean          'True after in-memory setting is changed
    Dim SettingsPersisted   As Boolean          'True after settings are saved successfully
    Dim ErrorNumber         As Long             'Captured error number
    Dim ErrorDescription    As String           'Captured error description
    Dim HandlerStep         As String           'Current handler step for diagnostics

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
    'Enable controlled error handling
        On Error GoTo ErrorHandler
    'Initialize diagnostic step
        HandlerStep = "Initialize"

'-------------------------------------------------------------------------------
' VALIDATE INPUT
'-------------------------------------------------------------------------------
    'Track the current handler step
        HandlerStep = "Validate clock mode"

    'Reject unsupported clock modes
        If Not M_Settings_IsValidClockMode(ClockMode) Then
            Err.Raise vbObjectError + 513, PROC_NAME, "ClockMode is unsupported"
        End If

'-------------------------------------------------------------------------------
' LOAD CURRENT SETTINGS
'-------------------------------------------------------------------------------
    'Track the current handler step
        HandlerStep = "Ensure settings loaded"

    'Ensure existing settings are loaded before changing one value
        M_Settings_EnsureLoaded

'-------------------------------------------------------------------------------
' EXIT IF SETTING IS UNCHANGED
'-------------------------------------------------------------------------------
    'Synchronize the timer and exit when the requested clock mode is already active
        If gDP_ClockMode = ClockMode Then
            M_Timer_ApplyClockMode
            Exit Sub
        End If

'-------------------------------------------------------------------------------
' CAPTURE CURRENT SETTING
'-------------------------------------------------------------------------------
    'Track the current handler step
        HandlerStep = "Capture current setting"

    'Capture the current clock mode for rollback
        OldClockMode = gDP_ClockMode

'-------------------------------------------------------------------------------
' UPDATE IN-MEMORY SETTING
'-------------------------------------------------------------------------------
    'Track the current handler step
        HandlerStep = "Update in-memory setting"

    'Store the requested clock mode
        M_Settings_StoreClockMode ClockMode
    'Mark settings as mutated
        SettingsMutated = True

'-------------------------------------------------------------------------------
' PERSIST SETTING
'-------------------------------------------------------------------------------
    'Track the current handler step
        HandlerStep = "Persist setting"

    'Persist the updated settings
        M_Settings_Save
    'Mark settings as persisted
        SettingsPersisted = True

'-------------------------------------------------------------------------------
' APPLY TIMER SIDE EFFECT
'-------------------------------------------------------------------------------
    'Track the current handler step
        HandlerStep = "Apply clock mode"

    'Start or stop the live-clock timer according to the active mode
        M_Timer_ApplyClockMode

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
    'Restore the previous in-memory setting if persistence failed after mutation
        If SettingsMutated And Not SettingsPersisted Then
            On Error Resume Next
            M_Settings_StoreClockMode OldClockMode
            On Error GoTo 0
        End If
    'Raise a descriptive error to the caller
        Err.Raise ErrorNumber, _
            PROC_NAME & " | Step=" & HandlerStep, _
            "Clock-mode setting update failed: " & ErrorDescription

End Sub

Public Sub M_Settings_SetSizeMode_Impl(ByVal SizeMode As DP_SizeMode)

'
'-------------------------------------------------------------------------------
'                                 SET SIZE MODE
'-------------------------------------------------------------------------------
' PURPOSE
'   Implements the supported entry point M_DatePicker.M_Settings_SetSizeMode
'
' WHY THIS EXISTS
'   The facade keeps the supported name and signature; the implementation
'   lives in this private module so internal code never calls the facade
'
' INPUTS
'   As documented on M_DatePicker.M_Settings_SetSizeMode
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   As documented on M_DatePicker.M_Settings_SetSizeMode
'
' ERROR POLICY
'   As documented on M_DatePicker.M_Settings_SetSizeMode. PROC_NAME keeps the supported name, so the
'   error source a caller sees is unchanged
'
' DEPENDENCIES
'   M_Settings_IsValidSizeMode
'   M_Settings_EnsureLoaded
'   M_Settings_Save
'   M_FormBridge_RefreshSettings
'   UF_DatePicker.UF_DP_RefreshSettings
'   M_Settings_StoreSizeMode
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
    Const PROC_NAME         As String = "M_Settings_SetSizeMode"

    Dim OldSizeMode         As DP_SizeMode      'Previous size-mode setting
    Dim SettingsMutated     As Boolean          'True after in-memory setting is changed
    Dim SettingsPersisted   As Boolean          'True after settings are saved successfully
    Dim ErrorNumber         As Long             'Captured error number
    Dim ErrorDescription    As String           'Captured error description
    Dim HandlerStep         As String           'Current handler step for diagnostics

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
    'Enable controlled error handling
        On Error GoTo ErrorHandler
    'Initialize diagnostic step
        HandlerStep = "Initialize"

'-------------------------------------------------------------------------------
' VALIDATE INPUT
'-------------------------------------------------------------------------------
    'Track the current handler step
        HandlerStep = "Validate size mode"
    'Reject unsupported size modes
        If Not M_Settings_IsValidSizeMode(SizeMode) Then
            Err.Raise vbObjectError + 513, PROC_NAME, "SizeMode is unsupported"
        End If

'-------------------------------------------------------------------------------
' LOAD CURRENT SETTINGS
'-------------------------------------------------------------------------------
    'Track the current handler step
        HandlerStep = "Ensure settings loaded"
    'Ensure existing settings are loaded before changing one value
        M_Settings_EnsureLoaded

'-------------------------------------------------------------------------------
' EXIT IF SETTING IS UNCHANGED
'-------------------------------------------------------------------------------
    'Exit when the requested size mode is already active
        If gDP_SizeMode = SizeMode Then Exit Sub

'-------------------------------------------------------------------------------
' CAPTURE CURRENT SETTING
'-------------------------------------------------------------------------------
    'Track the current handler step
        HandlerStep = "Capture current setting"
    'Capture the current size mode for rollback
        OldSizeMode = gDP_SizeMode

'-------------------------------------------------------------------------------
' UPDATE IN-MEMORY SETTING
'-------------------------------------------------------------------------------
    'Track the current handler step
        HandlerStep = "Update in-memory setting"
    'Store the requested size mode
        M_Settings_StoreSizeMode SizeMode
    'Mark settings as mutated
        SettingsMutated = True

'-------------------------------------------------------------------------------
' PERSIST SETTING
'-------------------------------------------------------------------------------
    'Track the current handler step
        HandlerStep = "Persist setting"
    'Persist the updated settings
        M_Settings_Save
    'Mark settings as persisted
        SettingsPersisted = True

'-------------------------------------------------------------------------------
' SYNCHRONIZE LOADED FORM
'-------------------------------------------------------------------------------
    'Track the current handler step
        HandlerStep = "Synchronize loaded DatePicker form"
    'Delegate loaded-form synchronization to the form bridge
        M_FormBridge_RefreshSettings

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
    'Restore the previous in-memory setting if persistence failed after mutation
        If SettingsMutated And Not SettingsPersisted Then
            On Error Resume Next
            M_Settings_StoreSizeMode OldSizeMode
            On Error GoTo 0
        End If
    'Raise a descriptive error to the caller
        Err.Raise ErrorNumber, _
            PROC_NAME & " | Step=" & HandlerStep, _
            "Size-mode setting update failed: " & ErrorDescription

End Sub

Public Sub M_Settings_SetHolidayCallback_Impl(ByVal HolidayCallbackName As String)

'
'-------------------------------------------------------------------------------
'                             SET HOLIDAY CALLBACK
'-------------------------------------------------------------------------------
' PURPOSE
'   Implements the supported entry point M_DatePicker.M_Settings_SetHolidayCallback
'
' WHY THIS EXISTS
'   The facade keeps the supported name and signature; the implementation
'   lives in this private module so internal code never calls the facade
'
' INPUTS
'   As documented on M_DatePicker.M_Settings_SetHolidayCallback
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   As documented on M_DatePicker.M_Settings_SetHolidayCallback
'
' ERROR POLICY
'   As documented on M_DatePicker.M_Settings_SetHolidayCallback. PROC_NAME keeps the supported name, so the
'   error source a caller sees is unchanged
'
' DEPENDENCIES
'   M_Settings_EnsureLoaded
'   M_Settings_Save
'   M_FormBridge_RefreshSettings
'   M_Settings_StoreHolidayCallbackName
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
    Const PROC_NAME             As String = "M_Settings_SetHolidayCallback"

    Dim NewCallbackName         As String       'Normalized requested callback name
    Dim OldCallbackName         As String       'Previous callback name
    Dim SettingsMutated         As Boolean      'True after in-memory setting is changed
    Dim SettingsPersisted       As Boolean      'True after settings are saved successfully
    Dim ErrorNumber             As Long         'Captured error number
    Dim ErrorDescription        As String       'Captured error description
    Dim HandlerStep             As String       'Current handler step for diagnostics

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
    'Enable controlled error handling
        On Error GoTo ErrorHandler

    'Initialize diagnostic step
        HandlerStep = "Initialize"

'-------------------------------------------------------------------------------
' NORMALIZE INPUT
'-------------------------------------------------------------------------------
    'Track the current handler step
        HandlerStep = "Normalize callback name"

    'Normalize the supplied callback name
        NewCallbackName = VBA.Trim$(HolidayCallbackName)

'-------------------------------------------------------------------------------
' LOAD CURRENT SETTINGS
'-------------------------------------------------------------------------------
    'Track the current handler step
        HandlerStep = "Ensure settings loaded"

    'Ensure existing settings are loaded before changing one value
        M_Settings_EnsureLoaded

'-------------------------------------------------------------------------------
' EXIT IF SETTING IS UNCHANGED
'-------------------------------------------------------------------------------
    'Exit when the requested callback name is already active
        If VBA.StrComp(gDP_HolidayCallbackName, NewCallbackName, vbBinaryCompare) = 0 Then Exit Sub

'-------------------------------------------------------------------------------
' CAPTURE CURRENT SETTING
'-------------------------------------------------------------------------------
    'Track the current handler step
        HandlerStep = "Capture current setting"

    'Capture the current callback name for rollback
        OldCallbackName = gDP_HolidayCallbackName

'-------------------------------------------------------------------------------
' UPDATE IN-MEMORY SETTING
'-------------------------------------------------------------------------------
    'Track the current handler step
        HandlerStep = "Update in-memory setting"

    'Store the normalized callback name
        M_Settings_StoreHolidayCallbackName NewCallbackName
    'Mark settings as mutated
        SettingsMutated = True

'-------------------------------------------------------------------------------
' PERSIST SETTING
'-------------------------------------------------------------------------------
    'Track the current handler step
        HandlerStep = "Persist setting"

    'Persist the updated settings
        M_Settings_Save
    'Mark settings as persisted
        SettingsPersisted = True

'-------------------------------------------------------------------------------
' REFRESH LOADED FORM
'-------------------------------------------------------------------------------
    'Track the current handler step
        HandlerStep = "Refresh loaded DatePicker form"

    'Refresh settings-dependent DatePicker state when the form is loaded
        M_FormBridge_RefreshSettings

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
    'Restore the previous in-memory setting if persistence failed after mutation
        If SettingsMutated And Not SettingsPersisted Then
            'Suppress rollback errors
            On Error Resume Next
            'Restore the previous callback name
            M_Settings_StoreHolidayCallbackName OldCallbackName
            'Restore normal error handling
            On Error GoTo 0
        End If
    'Raise a descriptive error to the caller
        Err.Raise ErrorNumber, _
            PROC_NAME & " | Step=" & HandlerStep, _
            "Holiday-callback setting update failed: " & ErrorDescription

End Sub

Public Sub M_Settings_SetShowRightClick_Impl(ByVal ShowRightClick As Boolean)

'
'-------------------------------------------------------------------------------
'                             SET SHOW RIGHT-CLICK
'-------------------------------------------------------------------------------
' PURPOSE
'   Implements the supported entry point M_DatePicker.M_Settings_SetShowRightClick
'
' WHY THIS EXISTS
'   The facade keeps the supported name and signature; the implementation
'   lives in this private module so internal code never calls the facade
'
' INPUTS
'   As documented on M_DatePicker.M_Settings_SetShowRightClick
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   As documented on M_DatePicker.M_Settings_SetShowRightClick
'
' ERROR POLICY
'   As documented on M_DatePicker.M_Settings_SetShowRightClick. PROC_NAME keeps the supported name, so the
'   error source a caller sees is unchanged
'
' DEPENDENCIES
'   M_Settings_EnsureLoaded
'   M_Settings_Save
'   M_Lease_IsOwner
'   M_Lease_ReportSettingNotApplied
'   M_ContextMenu_Update
'   M_KeyboardShortcut_Update
'   M_Settings_StoreShowRightClick
'   M_Settings_StoreEnableKeyboardShortcut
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
    Const PROC_NAME             As String = "M_Settings_SetShowRightClick"

    Dim OldShowRightClick       As Boolean      'Previous right-click menu setting
    Dim OldEnableKeyboard       As Boolean      'Previous keyboard shortcut setting
    Dim NewEnableKeyboard       As Boolean      'Resolved keyboard shortcut setting

    Dim RightClickChanged       As Boolean      'True when right-click menu setting changed
    Dim KeyboardChanged         As Boolean      'True when the keyboard shortcut setting changed
    Dim OwnsRuntime             As Boolean      'True when this copy owns the provider lease
    Dim SettingsMutated         As Boolean      'True after in-memory settings are changed
    Dim SettingsPersisted       As Boolean      'True after settings are saved successfully

    Dim ErrorNumber             As Long         'Captured error number
    Dim ErrorDescription        As String       'Captured error description
    Dim HandlerStep             As String       'Current handler step for diagnostics

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
    'Enable controlled error handling
        On Error GoTo ErrorHandler

    'Initialize diagnostic step
        HandlerStep = "Initialize"

'-------------------------------------------------------------------------------
' LOAD CURRENT SETTINGS
'-------------------------------------------------------------------------------
    'Track the current handler step
        HandlerStep = "Ensure settings loaded"

    'Ensure existing settings are loaded before changing one value
        M_Settings_EnsureLoaded

'-------------------------------------------------------------------------------
' CAPTURE CURRENT SETTINGS
'-------------------------------------------------------------------------------
    'Track the current handler step
        HandlerStep = "Capture current settings"

    'Capture the current right-click menu setting
        OldShowRightClick = gDP_ShowRightClick
    'Capture the current keyboard shortcut setting
        OldEnableKeyboard = gDP_EnableKeyboardShortcut
    'Initialize the resolved keyboard shortcut setting
        NewEnableKeyboard = gDP_EnableKeyboardShortcut

'-------------------------------------------------------------------------------
' PROTECT MANUAL ACCESS PATH
'-------------------------------------------------------------------------------
    'Deliberately empty. An earlier design forced the keyboard shortcut back on
    'when right-click and the grid icon were both disabled. Zero built-in entry
    'paths is a valid configuration, so the resolved value above is carried
    'forward unchanged. Do not reintroduce a fallback here: see #42

'-------------------------------------------------------------------------------
' RESOLVE CHANGE FLAGS
'-------------------------------------------------------------------------------
    'Track the current handler step
        HandlerStep = "Resolve change flags"

    'Resolve whether the right-click menu setting changed
        RightClickChanged = (ShowRightClick <> OldShowRightClick)
    'Resolve whether the keyboard shortcut setting changed
        KeyboardChanged = (NewEnableKeyboard <> OldEnableKeyboard)

'-------------------------------------------------------------------------------
' RESOLVE PROVIDER OWNERSHIP
'-------------------------------------------------------------------------------
    'Track the current handler step
        HandlerStep = "Resolve provider ownership"

    'Only the copy that owns the provider lease may touch the shared menus (#194)
        OwnsRuntime = M_Lease_IsOwner()

'-------------------------------------------------------------------------------
' SYNCHRONIZE ONLY WHEN SETTINGS ARE UNCHANGED
'-------------------------------------------------------------------------------
    'Synchronize the right-click menu and exit when no persisted setting changed
        If Not RightClickChanged Then
            If Not KeyboardChanged Then
                'Leave the shared menus to the owning copy and report why
                If Not OwnsRuntime Then
                    HandlerStep = "Report setting not applied"
                    M_Lease_ReportSettingNotApplied PROC_NAME
                    Exit Sub
                End If
                'Track the current handler step
                HandlerStep = "Synchronize right-click menu"
                'Synchronize right-click menus with the current setting
                M_ContextMenu_Update
                'Exit because no registry write is required
                Exit Sub
            End If
        End If

'-------------------------------------------------------------------------------
' UPDATE IN-MEMORY SETTINGS
'-------------------------------------------------------------------------------
    'Track the current handler step
        HandlerStep = "Update in-memory settings"

    'Store the requested right-click menu setting
        M_Settings_StoreShowRightClick ShowRightClick
    'Store the resolved keyboard shortcut setting
        M_Settings_StoreEnableKeyboardShortcut NewEnableKeyboard
    'Mark settings as mutated
        SettingsMutated = True

'-------------------------------------------------------------------------------
' PERSIST SETTINGS
'-------------------------------------------------------------------------------
    'Track the current handler step
        HandlerStep = "Persist settings"

    'Persist the updated settings
        M_Settings_Save
    'Mark settings as persisted
        SettingsPersisted = True

'-------------------------------------------------------------------------------
' DEFER TO THE OWNING COPY
'-------------------------------------------------------------------------------
    'Leave the shared menus and binding to the owning copy and report why. The
    'saved value is applied by that copy, at the latest when DP_Start reads it
        If Not OwnsRuntime Then
            HandlerStep = "Report setting not applied"
            M_Lease_ReportSettingNotApplied PROC_NAME
            Exit Sub
        End If

'-------------------------------------------------------------------------------
' SYNCHRONIZE RIGHT-CLICK MENU
'-------------------------------------------------------------------------------
    'Track the current handler step
        HandlerStep = "Synchronize right-click menu"

    'Synchronize right-click menus with the saved setting
        M_ContextMenu_Update

'-------------------------------------------------------------------------------
' SYNCHRONIZE KEYBOARD SHORTCUT
'-------------------------------------------------------------------------------
    'Track the current handler step
        HandlerStep = "Synchronize keyboard shortcut"

    'Synchronize keyboard shortcut integration only when the fallback changed
        If KeyboardChanged Then
            M_KeyboardShortcut_Update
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
    'Restore previous in-memory settings when persistence failed after mutation
        If SettingsMutated And Not SettingsPersisted Then
            'Suppress rollback errors
            On Error Resume Next
            'Restore the previous right-click menu setting
            M_Settings_StoreShowRightClick OldShowRightClick
            'Restore the previous keyboard shortcut setting
            M_Settings_StoreEnableKeyboardShortcut OldEnableKeyboard
            'Restore normal error handling
            On Error GoTo 0
        End If
    'Raise a descriptive error to the caller
        Err.Raise ErrorNumber, _
            PROC_NAME & " | Step=" & HandlerStep, _
            "Right-click menu setting update failed: " & ErrorDescription

End Sub

Public Sub M_Settings_SetShowGridIcon_Impl(ByVal ShowGridIcon As Boolean)

'
'-------------------------------------------------------------------------------
'                              SET SHOW GRID ICON
'-------------------------------------------------------------------------------
' PURPOSE
'   Implements the supported entry point M_DatePicker.M_Settings_SetShowGridIcon
'
' WHY THIS EXISTS
'   The facade keeps the supported name and signature; the implementation
'   lives in this private module so internal code never calls the facade
'
' INPUTS
'   As documented on M_DatePicker.M_Settings_SetShowGridIcon
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   As documented on M_DatePicker.M_Settings_SetShowGridIcon
'
' ERROR POLICY
'   As documented on M_DatePicker.M_Settings_SetShowGridIcon. PROC_NAME keeps the supported name, so the
'   error source a caller sees is unchanged
'
' DEPENDENCIES
'   M_Settings_EnsureLoaded
'   M_Settings_Save
'   M_Lease_IsOwner
'   M_Lease_ReportSettingNotApplied
'   M_KeyboardShortcut_Update
'   M_GridIcon_Remove
'   M_Settings_StoreShowGridIcon
'   M_Settings_StoreEnableKeyboardShortcut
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
    Const PROC_NAME             As String = "M_Settings_SetShowGridIcon"

    Dim OldShowGridIcon         As Boolean      'Previous in-grid icon setting
    Dim OldEnableKeyboard       As Boolean      'Previous keyboard shortcut setting
    Dim NewEnableKeyboard       As Boolean      'Resolved keyboard shortcut setting

    Dim GridIconChanged         As Boolean      'True when in-grid icon setting changed
    Dim KeyboardChanged         As Boolean      'True when the keyboard shortcut setting changed
    Dim OwnsRuntime             As Boolean      'True when this copy owns the provider lease
    Dim SettingsMutated         As Boolean      'True after in-memory settings are changed
    Dim SettingsPersisted       As Boolean      'True after settings are saved successfully

    Dim ErrorNumber             As Long         'Captured error number
    Dim ErrorDescription        As String       'Captured error description
    Dim HandlerStep             As String       'Current handler step for diagnostics

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
    'Enable controlled error handling
        On Error GoTo ErrorHandler

    'Initialize diagnostic step
        HandlerStep = "Initialize"

'-------------------------------------------------------------------------------
' LOAD CURRENT SETTINGS
'-------------------------------------------------------------------------------
    'Track the current handler step
        HandlerStep = "Ensure settings loaded"

    'Ensure existing settings are loaded before changing one value
        M_Settings_EnsureLoaded

'-------------------------------------------------------------------------------
' CAPTURE CURRENT SETTINGS
'-------------------------------------------------------------------------------
    'Track the current handler step
        HandlerStep = "Capture current settings"

    'Capture the current in-grid icon setting
        OldShowGridIcon = gDP_ShowGridIcon
    'Capture the current keyboard shortcut setting
        OldEnableKeyboard = gDP_EnableKeyboardShortcut
    'Initialize the resolved keyboard shortcut setting
        NewEnableKeyboard = gDP_EnableKeyboardShortcut

'-------------------------------------------------------------------------------
' PROTECT MANUAL ACCESS PATH
'-------------------------------------------------------------------------------
    'Deliberately empty. An earlier design forced the keyboard shortcut back on
    'when right-click and the grid icon were both disabled. Zero built-in entry
    'paths is a valid configuration, so the resolved value above is carried
    'forward unchanged. Do not reintroduce a fallback here: see #42

'-------------------------------------------------------------------------------
' RESOLVE CHANGE FLAGS
'-------------------------------------------------------------------------------
    'Track the current handler step
        HandlerStep = "Resolve change flags"

    'Resolve whether the in-grid icon setting changed
        GridIconChanged = (ShowGridIcon <> OldShowGridIcon)
    'Resolve whether the keyboard shortcut setting changed
        KeyboardChanged = (NewEnableKeyboard <> OldEnableKeyboard)

'-------------------------------------------------------------------------------
' RESOLVE PROVIDER OWNERSHIP
'-------------------------------------------------------------------------------
    'Track the current handler step
        HandlerStep = "Resolve provider ownership"

    'Only the copy that owns the provider lease may touch the grid icons (#194)
        OwnsRuntime = M_Lease_IsOwner()

'-------------------------------------------------------------------------------
' CLEAN UP ONLY WHEN SETTINGS ARE UNCHANGED
'-------------------------------------------------------------------------------
    'Remove stale grid icon and exit when no persisted setting changed
        If Not GridIconChanged Then
            If Not KeyboardChanged Then
                'Leave the grid icons to the owning copy and report why
                If Not OwnsRuntime Then
                    HandlerStep = "Report setting not applied"
                    M_Lease_ReportSettingNotApplied PROC_NAME
                    Exit Sub
                End If
                'Remove any stale in-grid icon when the feature is disabled
                If Not ShowGridIcon Then M_GridIcon_Remove
                'Exit because no registry write is required
                Exit Sub
            End If
        End If

'-------------------------------------------------------------------------------
' UPDATE IN-MEMORY SETTINGS
'-------------------------------------------------------------------------------
    'Track the current handler step
        HandlerStep = "Update in-memory settings"

    'Store the requested in-grid icon setting
        M_Settings_StoreShowGridIcon ShowGridIcon
    'Store the resolved keyboard shortcut setting
        M_Settings_StoreEnableKeyboardShortcut NewEnableKeyboard
    'Mark settings as mutated
        SettingsMutated = True

'-------------------------------------------------------------------------------
' PERSIST SETTINGS
'-------------------------------------------------------------------------------
    'Track the current handler step
        HandlerStep = "Persist settings"
    'Persist the updated settings
        M_Settings_Save
    'Mark settings as persisted
        SettingsPersisted = True

'-------------------------------------------------------------------------------
' DEFER TO THE OWNING COPY
'-------------------------------------------------------------------------------
    'Leave the grid icons and binding to the owning copy and report why. The
    'saved value is applied by that copy, at the latest when DP_Start reads it
        If Not OwnsRuntime Then
            HandlerStep = "Report setting not applied"
            M_Lease_ReportSettingNotApplied PROC_NAME
            Exit Sub
        End If

'-------------------------------------------------------------------------------
' SYNCHRONIZE KEYBOARD SHORTCUT
'-------------------------------------------------------------------------------
    'Track the current handler step
        HandlerStep = "Synchronize keyboard shortcut"
    'Synchronize keyboard shortcut integration only when the fallback changed
        If KeyboardChanged Then M_KeyboardShortcut_Update

'-------------------------------------------------------------------------------
' REMOVE STALE GRID ICON
'-------------------------------------------------------------------------------
    'Track the current handler step
        HandlerStep = "Remove stale grid icon"
    'Remove any stale in-grid icon when the feature is disabled
        If Not gDP_ShowGridIcon Then M_GridIcon_Remove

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
    'Restore previous in-memory settings when persistence failed after mutation
        If SettingsMutated And Not SettingsPersisted Then
            'Suppress rollback errors
            On Error Resume Next
            'Restore the previous in-grid icon setting
            M_Settings_StoreShowGridIcon OldShowGridIcon
            'Restore the previous keyboard shortcut setting
            M_Settings_StoreEnableKeyboardShortcut OldEnableKeyboard
            'Restore normal error handling
            On Error GoTo 0
        End If
    'Raise a descriptive error to the caller
        Err.Raise ErrorNumber, _
            PROC_NAME & " | Step=" & HandlerStep, _
            "In-grid icon setting update failed: " & ErrorDescription

End Sub

'
'-------------------------------------------------------------------------------
'
'                            COMPATIBILITY WRAPPERS
'
'-------------------------------------------------------------------------------
'

Public Sub M_Settings_UseLocalNames_Impl(ByVal UseLocalDayNames As Boolean)

'
'-------------------------------------------------------------------------------
'                           SETTINGS USE LOCAL NAMES
'-------------------------------------------------------------------------------
' PURPOSE
'   Implements the supported entry point M_DatePicker.M_Settings_UseLocalNames
'
' WHY THIS EXISTS
'   The facade keeps the supported name and signature; the implementation
'   lives in this private module so internal code never calls the facade
'
' INPUTS
'   As documented on M_DatePicker.M_Settings_UseLocalNames
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   As documented on M_DatePicker.M_Settings_UseLocalNames
'
' ERROR POLICY
'   As documented on M_DatePicker.M_Settings_UseLocalNames. PROC_NAME keeps the supported name, so the
'   error source a caller sees is unchanged
'
' DEPENDENCIES
'   M_Settings_SetUseLocalNames
'
' NOTES
'   Internal code calls this procedure, never the facade wrapper
'
' Author: Daniele Penza
' Updated: 2026-12-06
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DELEGATE SETTING UPDATE
'-------------------------------------------------------------------------------
    'Delegate to the preferred setting routine
        M_Settings_SetUseLocalNames_Impl UseLocalDayNames

End Sub
