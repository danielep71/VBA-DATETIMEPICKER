Attribute VB_Name = "M_DP_SettingsPanel"

Option Explicit
Option Private Module

'
'-------------------------------------------------------------------------------
' MODULE: M_DP_SettingsPanel
'-------------------------------------------------------------------------------
' PURPOSE
'   Saves the values of the in-form settings panel as one transaction and
'   applies their effects on Excel integrations
'
' WHY THIS EXISTS
'   UF_SettingsPanel_Save read the panel's controls, resolved the values,
'   changed the settings state, persisted it, rolled it back on failure and
'   refreshed the integrations in one procedure. Only reading the controls
'   needs the form, so the rest lives here, where the harness can run a real
'   save without clicking through the panel (#60)
'
' INPUTS
'   None at module level
'
' RETURNS
'   Nothing at module level
'
' BEHAVIOR
'   Provides:
'     - DP_SettingsPanelValues, the values the panel collects
'     - DP_SettingsPanelChanges, which settings a save changed
'     - M_SettingsPanel_ResolveFirstDay, which turns the first-day
'       ComboBox into vbSunday or vbMonday
'     - M_SettingsPanel_Commit, which stores and persists the values and
'       restores the previous state when persisting fails
'     - M_SettingsPanel_ApplyIntegrations, which refreshes the right-click
'       entry, the shortcut, the grid icon and the clock after a save
'
' ERROR POLICY
'   Each procedure documents its own policy
'
' DEPENDENCIES
'   M_DP_Settings (gDP_* settings state, read only; M_Settings_Store*,
'   M_Settings_Save, M_Settings_IsValidFirstDayOfWeek,
'   M_Settings_ResolveKeyboardShortcutOnSave)
'   M_DP_ContextMenu (M_ContextMenu_Update)
'   M_DP_Keyboard (M_KeyboardShortcut_Update)
'   M_DP_GridIcon (M_GridIcon_Hide)
'   M_DP_Timer (M_Timer_ApplyClockMode)
'   M_DatePicker (DP_ClockMode, DP_SizeMode)
'
' NOTES
'   The settings globals are read here and written only through the
'   M_Settings_Store* procedures of M_DP_Settings, their single owner (#24)
'
'   Option Private Module keeps these helpers out of other VBA projects and
'   out of the macro dialog. The form still owns its controls: it builds a
'   DP_SettingsPanelValues from them and acts on the returned changes
'
'   M_SettingsPanel_Test_ArmSaveFault lets the regression harness make the
'   next commit fail after the state changed and before it is persisted
'
' UPDATED
'   2027-01-04
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' PUBLIC TYPES
'-------------------------------------------------------------------------------
    Public Type DP_SettingsPanelValues
        FirstDayOfWeek                             As Long                  'vbSunday or vbMonday
        UseLocalNames                              As Boolean               'Use local day and month captions
        ClockMode                                  As DP_ClockMode          'Static or live clock
        SizeMode                                   As DP_SizeMode           'Normal or compact layout
        HighlightWeekends                          As Boolean               'Highlight weekend days
        AllowOutsideMonthSelection                 As Boolean               'Allow outside-month selection
        CloseAfterSelection                        As Boolean               'Close after a successful write-back
        ShowRightClick                             As Boolean               'Show the right-click entry
        ShowGridIcon                               As Boolean               'Show the in-grid icon
        OpenOnDoubleClick                          As Boolean               'Open the picker on a double-click
        UseWinAPI                                  As Boolean               'Allow WinAPI styling
    End Type

    Public Type DP_SettingsPanelChanges
        FirstDayOfWeek                             As Boolean               'First day changed
        UseLocalNames                              As Boolean               'Local-name setting changed
        ClockMode                                  As Boolean               'Clock mode changed
        SizeMode                                   As Boolean               'Size mode changed
        HighlightWeekends                          As Boolean               'Weekend highlight changed
        AllowOutsideMonthSelection                 As Boolean               'Outside-month selection changed
        CloseAfterSelection                        As Boolean               'Close-after-selection changed
        ShowRightClick                             As Boolean               'Right-click entry changed
        ShowGridIcon                               As Boolean               'In-grid icon changed
        OpenOnDoubleClick                          As Boolean               'Double-click setting changed
        UseWinAPI                                  As Boolean               'WinAPI styling changed
        EnableKeyboardShortcut                     As Boolean               'Keyboard shortcut changed
    End Type

'-------------------------------------------------------------------------------
' TEST FAULT INJECTION STATE
'-------------------------------------------------------------------------------
    Private mDP_SettingsPanelSaveFault             As Long                  'Error the next commit raises before persisting; 0 when disarmed


'
'-------------------------------------------------------------------------------
'
'                                 SETTINGS SAVE
'
'-------------------------------------------------------------------------------
'

Public Function M_SettingsPanel_ResolveFirstDay( _
    ByVal ListIndex As Long, _
    ByVal SelectedText As String) As Long
'
'-------------------------------------------------------------------------------
'                               RESOLVE FIRST DAY
'-------------------------------------------------------------------------------
' PURPOSE
'   Turns the first-day ComboBox selection into vbSunday or vbMonday
'
' WHY THIS EXISTS
'   The ComboBox lists Sunday then Monday; its text is the fallback when no
'   item index is selected
'
' INPUTS
'   ListIndex
'     ComboBox ListIndex; 0 is Sunday, 1 is Monday
'
'   SelectedText
'     ComboBox value, read when ListIndex is neither 0 nor 1
'
' RETURNS
'   vbSunday or vbMonday
'
' BEHAVIOR
'   Uses the item index when it is 0 or 1, otherwise matches the trimmed
'   text against Sunday and Monday, ignoring case
'
' ERROR POLICY
'   Raises vbObjectError + 518 when neither identifies a supported day
'
' DEPENDENCIES
'   None
'
' NOTES
'   None
'
' Author: Daniele Penza
' Updated: 2026-12-05
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME As String = "M_DP_SettingsPanel.M_SettingsPanel_ResolveFirstDay"

'-------------------------------------------------------------------------------
' RETURN VALUE
'-------------------------------------------------------------------------------
    'Prefer the item index, then the text
        Select Case ListIndex
            Case 0
                M_SettingsPanel_ResolveFirstDay = vbSunday
            Case 1
                M_SettingsPanel_ResolveFirstDay = vbMonday
            Case Else
                Select Case VBA.UCase$(VBA.Trim$(SelectedText))
                    Case "SUNDAY"
                        M_SettingsPanel_ResolveFirstDay = vbSunday
                    Case "MONDAY"
                        M_SettingsPanel_ResolveFirstDay = vbMonday
                    Case Else
                        Err.Raise vbObjectError + 518, PROC_NAME, _
                            "First-day setting must be Sunday or Monday"
                End Select
        End Select

End Function

Public Function M_SettingsPanel_Commit( _
    ByRef Values As DP_SettingsPanelValues) As DP_SettingsPanelChanges
'
'-------------------------------------------------------------------------------
'                              COMMIT PANEL VALUES
'-------------------------------------------------------------------------------
' PURPOSE
'   Stores the settings panel's values and persists them as one transaction
'
' WHY THIS EXISTS
'   A failed save must not leave the session running on values that were
'   never persisted
'
' INPUTS
'   Values
'     The values read from the settings panel
'
' RETURNS
'   Which settings changed, including the keyboard shortcut, which the save
'   resolves from the current value and the other access paths
'
' BEHAVIOR
'   Validates the first day, resolves the keyboard shortcut, captures the
'   current settings, compares them with the new ones, stores the new ones
'   and persists them with M_Settings_Save
'
' ERROR POLICY
'   Raises vbObjectError + 519 for an invalid first day before anything
'   changes. When persisting fails, restores every captured setting and
'   raises the error again with this procedure as the source
'
' DEPENDENCIES
'   M_Settings_IsValidFirstDayOfWeek
'   M_Settings_ResolveKeyboardShortcutOnSave
'   M_Settings_Save
'   M_Settings_Store* (one per setting the panel changes)
'   gDP_* settings state, read only
'
' NOTES
'   Integrations are refreshed separately by M_SettingsPanel_ApplyIntegrations
'   so a caller can commit without touching Excel's menus, keys or timer
'
'   The new values and the rollback go through M_Settings_Store*, so
'   M_DP_Settings stays the only writer of the settings state (#24)
'
' Author: Daniele Penza
' Updated: 2027-01-04
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME As String = "M_DP_SettingsPanel.M_SettingsPanel_Commit"

    Dim NewEnableKeyboard   As Boolean                  'Resolved keyboard shortcut setting
    Dim OldFirstDay         As Long                     'Previous first day
    Dim OldUseLocalNames    As Boolean                  'Previous local-name setting
    Dim OldClockMode        As DP_ClockMode             'Previous clock mode
    Dim OldSizeMode         As DP_SizeMode              'Previous size mode
    Dim OldHighlight        As Boolean                  'Previous weekend highlight
    Dim OldAllowOutside     As Boolean                  'Previous outside-month selection
    Dim OldCloseAfter       As Boolean                  'Previous close-after-selection
    Dim OldShowRightClick   As Boolean                  'Previous right-click setting
    Dim OldShowGridIcon     As Boolean                  'Previous grid-icon setting
    Dim OldDoubleClick      As Boolean                  'Previous double-click setting
    Dim OldUseWinAPI        As Boolean                  'Previous WinAPI setting
    Dim OldEnableKeyboard   As Boolean                  'Previous keyboard shortcut setting
    Dim Changes             As DP_SettingsPanelChanges  'Result being built
    Dim StateChanged        As Boolean                  'True once the settings state was changed
    Dim FaultNumber         As Long                     'Armed test fault, consumed once
    Dim ErrorNumber         As Long                     'Captured error number
    Dim ErrorDescription    As String                   'Captured error description

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
    'Route failures to the error handler
        On Error GoTo ErrorHandler

'-------------------------------------------------------------------------------
' VALIDATE INPUTS
'-------------------------------------------------------------------------------
    'Reject a first day other than Sunday or Monday
        If Not M_Settings_IsValidFirstDayOfWeek(Values.FirstDayOfWeek) Then
            Err.Raise vbObjectError + 519, PROC_NAME, _
                "FirstDayOfWeek must be vbSunday or vbMonday"
        End If

'-------------------------------------------------------------------------------
' RESOLVE KEYBOARD SHORTCUT
'-------------------------------------------------------------------------------
    'Resolve the shortcut from its current value and the other access paths
        NewEnableKeyboard = M_Settings_ResolveKeyboardShortcutOnSave( _
            gDP_EnableKeyboardShortcut, Values.ShowRightClick, Values.ShowGridIcon)

'-------------------------------------------------------------------------------
' CAPTURE CURRENT SETTINGS
'-------------------------------------------------------------------------------
    'Capture every setting the commit can change
        OldFirstDay = gDP_FirstDayOfWeek
        OldUseLocalNames = gDP_UseLocalNames
        OldClockMode = gDP_ClockMode
        OldSizeMode = gDP_SizeMode
        OldHighlight = gDP_HighlightWeekends
        OldAllowOutside = gDP_AllowOutsideMonthSelection
        OldCloseAfter = gDP_CloseAfterSelection
        OldShowRightClick = gDP_ShowRightClick
        OldShowGridIcon = gDP_ShowGridIcon
        OldDoubleClick = gDP_OpenOnDoubleClick
        OldUseWinAPI = gDP_UseWinAPI
        OldEnableKeyboard = gDP_EnableKeyboardShortcut

'-------------------------------------------------------------------------------
' RESOLVE CHANGES
'-------------------------------------------------------------------------------
    'Compare each new value with the current one
        Changes.FirstDayOfWeek = (Values.FirstDayOfWeek <> OldFirstDay)
        Changes.UseLocalNames = (Values.UseLocalNames <> OldUseLocalNames)
        Changes.ClockMode = (Values.ClockMode <> OldClockMode)
        Changes.SizeMode = (Values.SizeMode <> OldSizeMode)
        Changes.HighlightWeekends = (Values.HighlightWeekends <> OldHighlight)
        Changes.AllowOutsideMonthSelection = (Values.AllowOutsideMonthSelection <> OldAllowOutside)
        Changes.CloseAfterSelection = (Values.CloseAfterSelection <> OldCloseAfter)
        Changes.ShowRightClick = (Values.ShowRightClick <> OldShowRightClick)
        Changes.ShowGridIcon = (Values.ShowGridIcon <> OldShowGridIcon)
        Changes.OpenOnDoubleClick = (Values.OpenOnDoubleClick <> OldDoubleClick)
        Changes.UseWinAPI = (Values.UseWinAPI <> OldUseWinAPI)
        Changes.EnableKeyboardShortcut = (NewEnableKeyboard <> OldEnableKeyboard)

'-------------------------------------------------------------------------------
' STORE NEW SETTINGS
'-------------------------------------------------------------------------------
    'Store every new value
        M_Settings_StoreFirstDayOfWeek Values.FirstDayOfWeek
        M_Settings_StoreUseLocalNames Values.UseLocalNames
        M_Settings_StoreClockMode Values.ClockMode
        M_Settings_StoreSizeMode Values.SizeMode
        M_Settings_StoreHighlightWeekends Values.HighlightWeekends
        M_Settings_StoreAllowOutsideMonthSelection Values.AllowOutsideMonthSelection
        M_Settings_StoreCloseAfterSelection Values.CloseAfterSelection
        M_Settings_StoreShowRightClick Values.ShowRightClick
        M_Settings_StoreShowGridIcon Values.ShowGridIcon
        M_Settings_StoreOpenOnDoubleClick Values.OpenOnDoubleClick
        M_Settings_StoreUseWinAPI Values.UseWinAPI
        M_Settings_StoreEnableKeyboardShortcut NewEnableKeyboard
    'Remember that a failure from here on must restore the captured state
        StateChanged = True

'-------------------------------------------------------------------------------
' PERSIST SETTINGS
'-------------------------------------------------------------------------------
    'Raise the armed test fault once, before persisting
        If mDP_SettingsPanelSaveFault <> 0 Then
            FaultNumber = mDP_SettingsPanelSaveFault
            mDP_SettingsPanelSaveFault = 0
            Err.Raise FaultNumber, PROC_NAME, "Injected settings save fault"
        End If
    'Persist the new settings
        M_Settings_Save

'-------------------------------------------------------------------------------
' RETURN VALUE
'-------------------------------------------------------------------------------
    'Return which settings changed
        M_SettingsPanel_Commit = Changes

'-------------------------------------------------------------------------------
' EXIT PROCEDURE
'-------------------------------------------------------------------------------
    'Exit after a persisted commit
        Exit Function

'-------------------------------------------------------------------------------
' ERROR HANDLER
'-------------------------------------------------------------------------------
ErrorHandler:
    'Capture the error number
        ErrorNumber = Err.Number
    'Capture the error description
        ErrorDescription = Err.Description
    'Suppress rollback errors so the original error is raised
        On Error Resume Next
    'Restore the captured settings when the state was changed
        If StateChanged Then
            M_Settings_StoreFirstDayOfWeek OldFirstDay
            M_Settings_StoreUseLocalNames OldUseLocalNames
            M_Settings_StoreClockMode OldClockMode
            M_Settings_StoreSizeMode OldSizeMode
            M_Settings_StoreHighlightWeekends OldHighlight
            M_Settings_StoreAllowOutsideMonthSelection OldAllowOutside
            M_Settings_StoreCloseAfterSelection OldCloseAfter
            M_Settings_StoreShowRightClick OldShowRightClick
            M_Settings_StoreShowGridIcon OldShowGridIcon
            M_Settings_StoreOpenOnDoubleClick OldDoubleClick
            M_Settings_StoreUseWinAPI OldUseWinAPI
            M_Settings_StoreEnableKeyboardShortcut OldEnableKeyboard
        End If
    'Restore normal error handling
        On Error GoTo 0
    'Raise the original error with this procedure as the source
        Err.Raise ErrorNumber, PROC_NAME, ErrorDescription

End Function

Public Sub M_SettingsPanel_ApplyIntegrations( _
    ByRef Changes As DP_SettingsPanelChanges)
'
'-------------------------------------------------------------------------------
'                              APPLY INTEGRATIONS
'-------------------------------------------------------------------------------
' PURPOSE
'   Refreshes the Excel integrations a committed save affects
'
' WHY THIS EXISTS
'   The right-click entry, the keyboard shortcut, the in-grid icon and the
'   live clock follow the settings but are not part of the form
'
' INPUTS
'   Changes
'     The result of M_SettingsPanel_Commit
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Updates the right-click entry when it changed, the keyboard shortcut
'   when it changed, hides the in-grid icon when it was turned off and
'   applies the clock mode when it changed
'
' ERROR POLICY
'   Errors propagate to the caller. The settings are already persisted, so
'   nothing is rolled back
'
' DEPENDENCIES
'   M_ContextMenu_Update
'   M_KeyboardShortcut_Update
'   M_GridIcon_Hide
'   M_Timer_ApplyClockMode
'   gDP_ShowGridIcon
'
' NOTES
'   The double-click setting registers nothing in Excel: the manager reads it at
'   the next double-click, so there is nothing to refresh for it (#99)
'
' Author: Daniele Penza
' Updated: 2027-01-04
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' APPLY INTEGRATIONS
'-------------------------------------------------------------------------------
    'Refresh the right-click entry
        If Changes.ShowRightClick Then M_ContextMenu_Update
    'Refresh the keyboard shortcut
        If Changes.EnableKeyboardShortcut Then M_KeyboardShortcut_Update
    'Hide the in-grid icon when it was turned off
        If Changes.ShowGridIcon Then
            If Not gDP_ShowGridIcon Then M_GridIcon_Hide
        End If
    'Apply the clock mode
        If Changes.ClockMode Then M_Timer_ApplyClockMode

End Sub

'
'-------------------------------------------------------------------------------
'
'                                 TEST SUPPORT
'
'-------------------------------------------------------------------------------
'

Public Sub M_SettingsPanel_Test_ArmSaveFault(ByVal ErrorNumber As Long)

'
'-------------------------------------------------------------------------------
'                                ARM SAVE FAULT
'-------------------------------------------------------------------------------
' PURPOSE
'   Makes the next M_SettingsPanel_Commit fail before it persists
'
' WHY THIS EXISTS
'   The rollback path cannot be reached otherwise without breaking the
'   settings storage
'
' INPUTS
'   ErrorNumber
'     Error the next commit raises; 0 disarms the fault
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Stores the error number. The next commit raises it once, after the new
'   values are stored, and clears it
'
' ERROR POLICY
'   None
'
' DEPENDENCIES
'   None
'
' NOTES
'   Test harness only
'
' Author: Daniele Penza
' Updated: 2026-12-05
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' ARM FAULT
'-------------------------------------------------------------------------------
    'Store the error to raise
        mDP_SettingsPanelSaveFault = ErrorNumber

End Sub
