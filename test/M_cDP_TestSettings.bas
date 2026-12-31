Attribute VB_Name = "M_cDP_TestSettings"

Option Explicit
Option Private Module

'
'-------------------------------------------------------------------------------
' MODULE: M_cDP_TestSettings
'-------------------------------------------------------------------------------
' PURPOSE
'   Holds the environment, settings, settings-namespace, date-policy,
'   holiday-policy and caption regression suites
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
'   M_DP_Core
'   M_DP_Settings
'   M_DP_DatePolicy
'   M_DP_Captions
'   cDatePickerManager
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
'   2027-01-04
'-------------------------------------------------------------------------------


'
'-------------------------------------------------------------------------------
'
'                                SETTINGS SUITES
'
'-------------------------------------------------------------------------------
'

Public Sub TST_DP_RunSuite_Environment()

'
'-------------------------------------------------------------------------------
'                               ENVIRONMENT SUITE
'-------------------------------------------------------------------------------
' PURPOSE
'   Validates basic DatePicker infrastructure startup and platform helpers
'
' WHY THIS EXISTS
'   Later suites assume settings can be loaded, the manager can be created, and
'   platform helpers return deterministic results
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Calls M_Settings_EnsureLoaded and M_Picker_EnsureManager and asserts that
'   the global manager is instantiated, not busy after startup, and that
'   platform helpers return Boolean values
'
' ERROR POLICY
'   Records suite-level failures and continues
'
' DEPENDENCIES
'   M_Settings_EnsureLoaded
'   M_Picker_EnsureManager
'   M_Platform_CanUseWinAPI
'   M_Platform_ShouldUseWinAPI
'   gDP_Manager
'
' NOTES
'   The manager Is_Hooked check may report False when Excel is in a transient
'   state; the assertion records the result without failing on that condition
'
' Author: Daniele Penza
' Updated: 2026-05-14
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME     As String = "M_cDP_TestSettings.TST_DP_RunSuite_Environment"    'Current procedure name

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
    'Set the current suite name
        gTST_DP_CurrentSuite = "Environment"
    'Enable suite-level error handling
        On Error GoTo SuiteFail

'-------------------------------------------------------------------------------
' SETTINGS LOAD
'-------------------------------------------------------------------------------
    'Ensure settings load without raising
        M_Settings_EnsureLoaded
    'Record successful settings load
        TST_DP_RecordPass "M_Settings_EnsureLoaded does not raise", vbNullString

'-------------------------------------------------------------------------------
' MANAGER CREATION
'-------------------------------------------------------------------------------
    'Ensure the global manager can be created
        M_Picker_EnsureManager

    'Assert that the global manager reference is populated
        TST_DP_AssertTrue "Global manager is instantiated", _
            Not (gDP_Manager Is Nothing)

    'Assert that the manager is not busy after startup
        TST_DP_AssertFalse "Manager is not busy after startup", _
            gDP_Manager.Is_Busy

'-------------------------------------------------------------------------------
' PLATFORM HELPERS
'-------------------------------------------------------------------------------
    'Assert that the platform capability helper returns a Boolean result
        TST_DP_AssertBooleanResult "M_Platform_CanUseWinAPI returns Boolean", _
            M_Platform_CanUseWinAPI

    'Assert that the effective WinAPI policy helper returns a Boolean result
        TST_DP_AssertBooleanResult "M_Platform_ShouldUseWinAPI returns Boolean", _
            M_Platform_ShouldUseWinAPI

'-------------------------------------------------------------------------------
' EXIT PROCEDURE
'-------------------------------------------------------------------------------
    'Exit after the suite completes
        Exit Sub

'-------------------------------------------------------------------------------
' ERROR HANDLER
'-------------------------------------------------------------------------------
SuiteFail:
    'Record the suite-level failure and clear the error
        TST_DP_RecordFail "Environment suite failed", _
            "Error " & VBA.CStr(Err.Number) & " - " & Err.Description
        Err.Clear

End Sub

Public Sub TST_DP_RunSuite_Settings()

'
'-------------------------------------------------------------------------------
'                                SETTINGS SUITE
'-------------------------------------------------------------------------------
' PURPOSE
'   Validates public DatePicker settings accessors and setters
'
' WHY THIS EXISTS
'   Settings drive form rendering, manager behavior, shortcut integration,
'   context-menu availability, grid-icon availability, and date selection rules
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Exercises valid settings, invalid setting rejection, text parsing, access
'   path dead-configuration fallback, WinAPI normalization, enum setting round
'   trips, and holiday callback trimming
'
' ERROR POLICY
'   Records suite-level failures and continues
'
' DEPENDENCIES
'   M_Settings_* public API
'
' NOTES
'   Settings are restored by the outer harness cleanup path
'
' Author: Daniele Penza
' Updated: 2027-01-04
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME     As String = "M_cDP_TestSettings.TST_DP_RunSuite_Settings"   'Current procedure name

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
    'Set the current suite name
        gTST_DP_CurrentSuite = "Settings"
    'Enable suite-level error handling
        On Error GoTo SuiteFail

'-------------------------------------------------------------------------------
' FIRST-DAY VALIDATION
'-------------------------------------------------------------------------------
    'Assert vbSunday is a supported first-day value
        TST_DP_AssertTrue "vbSunday is a valid first-day setting", _
            M_Settings_IsValidFirstDayOfWeek(vbSunday)

    'Assert vbMonday is a supported first-day value
        TST_DP_AssertTrue "vbMonday is a valid first-day setting", _
            M_Settings_IsValidFirstDayOfWeek(vbMonday)

    'Assert zero is not a supported first-day value
        TST_DP_AssertFalse "0 is not a valid first-day setting", _
            M_Settings_IsValidFirstDayOfWeek(0)

    'Assert Tuesday-style value is not a supported first-day value
        TST_DP_AssertFalse "3 is not a valid first-day setting", _
            M_Settings_IsValidFirstDayOfWeek(3)

    'Assert vbSunday converts to the expected text label
        TST_DP_AssertEqualsString "vbSunday converts to text", _
            "vbSunday", _
            M_Settings_FirstDayOfWeekToText(vbSunday)

    'Assert vbMonday converts to the expected text label
        TST_DP_AssertEqualsString "vbMonday converts to text", _
            "vbMonday", _
            M_Settings_FirstDayOfWeekToText(vbMonday)

    'Assert invalid first-day conversion raises a runtime error
        TST_DP_ExpectError_FirstDayToTextInvalid

'-------------------------------------------------------------------------------
' FIRST-DAY SETTERS
'-------------------------------------------------------------------------------
    'Set Sunday as the first day
        M_Settings_SetFirstDayOfWeek vbSunday

    'Assert the Sunday setting was stored
        TST_DP_AssertEqualsLong "SetFirstDayOfWeek stores vbSunday", _
            vbSunday, _
            M_Settings_GetFirstDayOfWeek()

    'Set Monday through the text parser
        M_Settings_SetFirstDayOfWeekText "Monday"

    'Assert the Monday setting was stored
        TST_DP_AssertEqualsLong "SetFirstDayOfWeekText parses Monday", _
            vbMonday, _
            M_Settings_GetFirstDayOfWeek()

    'Set Sunday through the short text parser
        M_Settings_SetFirstDayOfWeekText "Sun"

    'Assert the Sunday setting was stored
        TST_DP_AssertEqualsLong "SetFirstDayOfWeekText parses Sun", _
            vbSunday, _
            M_Settings_GetFirstDayOfWeek()

    'Assert blank first-day text raises a runtime error
        TST_DP_ExpectError_SetFirstDayBlank

    'Assert unsupported first-day text raises a runtime error
        TST_DP_ExpectError_SetFirstDayInvalidText

'-------------------------------------------------------------------------------
' BOOLEAN DISPLAY SETTINGS
'-------------------------------------------------------------------------------
    'Enable local names
        M_Settings_SetUseLocalNames True

    'Assert local names setting is on
        TST_DP_AssertTrue "UseLocalNames can be enabled", _
            M_Settings_GetUseLocalNames()

    'Disable local names
        M_Settings_SetUseLocalNames False

    'Assert local names setting is off
        TST_DP_AssertFalse "UseLocalNames can be disabled", _
            M_Settings_GetUseLocalNames()

    'Enable weekend highlighting
        M_Settings_SetHighlightWeekends True

    'Assert weekend highlighting is on
        TST_DP_AssertTrue "HighlightWeekends can be enabled", _
            M_Settings_GetHighlightWeekends()

    'Disable weekend highlighting
        M_Settings_SetHighlightWeekends False

    'Assert weekend highlighting is off
        TST_DP_AssertFalse "HighlightWeekends can be disabled", _
            M_Settings_GetHighlightWeekends()

'-------------------------------------------------------------------------------
' BOOLEAN BEHAVIOR SETTINGS
'-------------------------------------------------------------------------------
    'Enable outside-month selection
        M_Settings_SetAllowOutsideMonthSelection True

    'Assert outside-month selection is on
        TST_DP_AssertTrue "AllowOutsideMonthSelection can be enabled", _
            M_Settings_GetAllowOutsideMonthSelection()

    'Disable outside-month selection
        M_Settings_SetAllowOutsideMonthSelection False

    'Assert outside-month selection is off
        TST_DP_AssertFalse "AllowOutsideMonthSelection can be disabled", _
            M_Settings_GetAllowOutsideMonthSelection()

    'Enable close-after-selection
        M_Settings_SetCloseAfterSelection True

    'Assert close-after-selection is on
        TST_DP_AssertTrue "CloseAfterSelection can be enabled", _
            M_Settings_GetCloseAfterSelection()

    'Disable close-after-selection
        M_Settings_SetCloseAfterSelection False

    'Assert close-after-selection is off
        TST_DP_AssertFalse "CloseAfterSelection can be disabled", _
            M_Settings_GetCloseAfterSelection()

'-------------------------------------------------------------------------------
' FEATURE SETTINGS AND ACCESS-PATH NORMALIZATION
'-------------------------------------------------------------------------------
    'Enable right-click access
        M_Settings_SetShowRightClick True

    'Assert right-click access is enabled
        TST_DP_AssertTrue "ShowRightClick can be enabled", _
            M_Settings_GetShowRightClick()

    'Disable right-click access
        M_Settings_SetShowRightClick False

    'Assert right-click access is disabled
        TST_DP_AssertFalse "ShowRightClick can be disabled", _
            M_Settings_GetShowRightClick()

    'Enable grid-icon access
        M_Settings_SetShowGridIcon True

    'Assert grid-icon access is enabled
        TST_DP_AssertTrue "ShowGridIcon can be enabled", _
            M_Settings_GetShowGridIcon()

    'Disable grid-icon access
        M_Settings_SetShowGridIcon False

    'Assert grid-icon access is disabled
        TST_DP_AssertFalse "ShowGridIcon can be disabled", _
            M_Settings_GetShowGridIcon()

    'Turn the double-click entry on
        M_Settings_SetOpenOnDoubleClick True
        TST_DP_AssertTrue "OpenOnDoubleClick can be enabled", _
            M_Settings_GetOpenOnDoubleClick()
    'Read it back from storage
        M_Settings_Load
        TST_DP_AssertTrue "OpenOnDoubleClick survives a reload", _
            M_Settings_GetOpenOnDoubleClick()
    'Replace the stored value with one no release writes
        SaveSetting DP_SETTINGS_APP_NAME, "Features", "OpenOnDoubleClick", "maybe"
        M_Settings_Load
        TST_DP_AssertFalse "An unknown stored value turns OpenOnDoubleClick off", _
            M_Settings_GetOpenOnDoubleClick()
    'Turn it on again and remove the value, as in settings saved by v1.3.0
        M_Settings_SetOpenOnDoubleClick True
        DeleteSetting DP_SETTINGS_APP_NAME, "Features", "OpenOnDoubleClick"
        M_Settings_Load
        TST_DP_AssertFalse "OpenOnDoubleClick is off when no value is stored", _
            M_Settings_GetOpenOnDoubleClick()
    'Turn it on, then off
        M_Settings_SetOpenOnDoubleClick True
        M_Settings_SetOpenOnDoubleClick False
        TST_DP_AssertFalse "OpenOnDoubleClick can be disabled", _
            M_Settings_GetOpenOnDoubleClick()

    'Enable both contextual access paths before testing keyboard override
        M_Settings_SetShowRightClick True
        M_Settings_SetShowGridIcon True

    'Disable keyboard shortcut while other access paths are enabled
        M_Settings_SetEnableKeyboardShortcut False

    'Assert keyboard shortcut can be disabled when other access paths exist
        TST_DP_AssertFalse "Keyboard shortcut can be disabled when other access paths exist", _
            M_Settings_GetEnableKeyboardShortcut()

    'Re-enable keyboard shortcut
        M_Settings_SetEnableKeyboardShortcut True

    'Assert keyboard shortcut can be enabled
        TST_DP_AssertTrue "Keyboard shortcut can be enabled", _
            M_Settings_GetEnableKeyboardShortcut()

    'Disable the keyboard shortcut, then remove both other access paths
        M_Settings_SetEnableKeyboardShortcut False
        M_Settings_SetShowRightClick False
        M_Settings_SetShowGridIcon False

    'Assert nothing re-enables the shortcut behind the user's back. Taking a
    'session-wide Application.OnKey binding is not a decision the component makes
    'on the user's behalf, even when no other built-in access path remains
        TST_DP_AssertFalse "Disabling other access paths does not re-enable the shortcut", _
            M_Settings_GetEnableKeyboardShortcut()

    'Assert a persisted round trip does not re-enable it either
        M_Settings_Save
        M_Settings_Load
        TST_DP_AssertFalse "Save and reload do not re-enable the shortcut", _
            M_Settings_GetEnableKeyboardShortcut()

    'Assert the picker remains registrable with zero built-in access paths
        TST_DP_AssertTrue "Zero built-in access paths is a permitted configuration", _
            (M_Settings_GetShowRightClick() = False) And _
            (M_Settings_GetShowGridIcon() = False) And _
            (M_Settings_GetOpenOnDoubleClick() = False) And _
            (M_Settings_GetEnableKeyboardShortcut() = False)

    'Restore the shortcut for the following suites
        M_Settings_SetEnableKeyboardShortcut True

'-------------------------------------------------------------------------------
' KEYBOARD SHORTCUT REGISTRATION PATHS
'-------------------------------------------------------------------------------
    'Exercise the registration path an explicitly enabled shortcut takes. Excel
    'exposes no getter for Application.OnKey, so the binding cannot be read back;
    'what is asserted here is that the operation completes, and the resulting key
    'behavior is covered by the documented manual validation
        M_Settings_SetEnableKeyboardShortcut True
        M_KeyboardShortcut_Update
        TST_DP_AssertTrue "Enabled shortcut completes its registration path", _
            M_Settings_GetEnableKeyboardShortcut()

    'Exercise the removal path, which restores Excel default handling
        M_Settings_SetEnableKeyboardShortcut False
        M_KeyboardShortcut_Update
        TST_DP_AssertFalse "Disabled shortcut completes its removal path", _
            M_Settings_GetEnableKeyboardShortcut()

    'Restore the shortcut for the following suites
        M_Settings_SetEnableKeyboardShortcut True
        M_KeyboardShortcut_Update

    'Restore feature settings to working defaults for following suites
        M_Settings_SetShowRightClick True
        M_Settings_SetShowGridIcon True
        M_Settings_SetEnableKeyboardShortcut True

'-------------------------------------------------------------------------------
' WINAPI SETTING
'-------------------------------------------------------------------------------
    'Disable WinAPI styling
        M_Settings_SetUseWinAPI False

    'Assert WinAPI styling can be disabled
        TST_DP_AssertFalse "UseWinAPI can be disabled", _
            M_Settings_GetUseWinAPI()

    'Request WinAPI styling on
        M_Settings_SetUseWinAPI True

    'Assert WinAPI styling is normalized to platform capability
        TST_DP_AssertEqualsLong "UseWinAPI normalizes to platform capability", _
            VBA.CLng(M_Platform_CanUseWinAPI), _
            VBA.CLng(M_Settings_GetUseWinAPI())

'-------------------------------------------------------------------------------
' CLOCK MODE SETTING
'-------------------------------------------------------------------------------
    'Set static clock mode
        M_Settings_SetClockMode DP_ClockMode_Static

    'Assert static clock mode is stored
        TST_DP_AssertEqualsLong "ClockMode can be set to static", _
            DP_ClockMode_Static, _
            M_Settings_GetClockMode()

    'Set live clock mode
        M_Settings_SetClockMode DP_ClockMode_Live

    'Assert live clock mode is stored
        TST_DP_AssertEqualsLong "ClockMode can be set to live", _
            DP_ClockMode_Live, _
            M_Settings_GetClockMode()

    'Assert unsupported clock mode raises a runtime error
        TST_DP_ExpectError_SetInvalidClockMode

'-------------------------------------------------------------------------------
' SIZE MODE SETTING
'-------------------------------------------------------------------------------
    'Set normal size mode
        M_Settings_SetSizeMode DP_SizeMode_Normal

    'Assert normal size mode is stored
        TST_DP_AssertEqualsLong "SizeMode can be set to normal", _
            DP_SizeMode_Normal, _
            M_Settings_GetSizeMode()

    'Set compact size mode
        M_Settings_SetSizeMode DP_SizeMode_Compact

    'Assert compact size mode is stored
        TST_DP_AssertEqualsLong "SizeMode can be set to compact", _
            DP_SizeMode_Compact, _
            M_Settings_GetSizeMode()

    'Assert unsupported size mode raises a runtime error
        TST_DP_ExpectError_SetInvalidSizeMode

'-------------------------------------------------------------------------------
' HOLIDAY CALLBACK SETTING
'-------------------------------------------------------------------------------
    'Set a padded holiday callback name
        M_Settings_SetHolidayCallback "  TST_DP_HolidayCallback  "

    'Assert the callback name is trimmed before storage
        TST_DP_AssertEqualsString "Holiday callback name is trimmed on storage", _
            "TST_DP_HolidayCallback", _
            M_Settings_GetHolidayCallback()

    'Clear the holiday callback name
        M_Settings_SetHolidayCallback vbNullString

    'Assert the callback name can be cleared
        TST_DP_AssertEqualsString "Holiday callback name can be cleared", _
            vbNullString, _
            M_Settings_GetHolidayCallback()

'-------------------------------------------------------------------------------
' EXIT PROCEDURE
'-------------------------------------------------------------------------------
    'Exit after the suite completes
        Exit Sub

'-------------------------------------------------------------------------------
' ERROR HANDLER
'-------------------------------------------------------------------------------
SuiteFail:
    'Record the suite-level failure and clear the error
        TST_DP_RecordFail "Settings suite failed", _
            "Error " & VBA.CStr(Err.Number) & " - " & Err.Description
        Err.Clear

End Sub

Public Sub TST_DP_RunSuite_SettingsSaveResolution()

'
'-------------------------------------------------------------------------------
'                        SETTINGS SAVE RESOLUTION SUITE
'-------------------------------------------------------------------------------
' PURPOSE
'   Proves a settings-panel save preserves an explicitly disabled keyboard
'   shortcut, including when right-click and the grid icon are also disabled
'
' WHY THIS EXISTS
'   #42 was closed at v1.2.0 on the strength of module-setter coverage. The
'   fallback had been removed from M_Settings_SetShowRightClick and
'   M_Settings_SetShowGridIcon but not from the UserForm save path, so the
'   setters passed while the real panel still forced the shortcut back on
'
'   This suite drives M_Settings_ResolveKeyboardShortcutOnSave, which is the
'   same code the UserForm save handler executes, rather than the setters
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Runs these cases in order:
'     - Sweeps all eight inputs of the save resolver and asserts the keyboard
'       setting is preserved
'     - Asserts the former fallback case resolves to False
'     - Disables all three entry paths through the real setters, then asserts a
'       save and a persistence round trip keep them disabled
'     - Asserts M_KeyboardShortcut_Update leaves the shortcut disabled
'     - Asserts an explicit opt-in still enables the shortcut
'
' ERROR POLICY
'   Records a suite-level failure and continues
'
'   On every path, sets right-click, grid icon and keyboard shortcut back to
'   enabled for the suites that follow
'
' DEPENDENCIES
'   M_Settings_ResolveKeyboardShortcutOnSave
'   M_Settings_SetShowRightClick / M_Settings_GetShowRightClick
'   M_Settings_SetShowGridIcon / M_Settings_GetShowGridIcon
'   M_Settings_SetEnableKeyboardShortcut
'   M_Settings_GetEnableKeyboardShortcut
'   M_Settings_Save
'   M_Settings_Load
'   M_KeyboardShortcut_Update
'
' NOTES
'   Application.OnKey has no read-back API and the component tracks no
'   registration flag, so the registration criterion is asserted through the
'   setting that selects the register/remove branch. This is a real limitation
'   of the platform, not of the suite, and the manual matrix covers the rest
'
' Author: Daniele Penza
' Updated: 2026-08-25
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME         As String = "M_cDP_TestSettings.TST_DP_RunSuite_SettingsSaveResolution" 'Current procedure name

    Dim RightClickState     As Boolean      'Swept right-click input
    Dim GridIconState       As Boolean      'Swept grid-icon input
    Dim CurrentState        As Boolean      'Swept current keyboard setting
    Dim Resolved            As Boolean      'Value the save path would persist
    Dim SweepHeld           As Boolean      'True while every combination is invariant
    Dim RightClickIndex     As Long         'Sweep index for right-click
    Dim GridIconIndex       As Long         'Sweep index for grid icon
    Dim CurrentIndex        As Long         'Sweep index for the current setting

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
    'Route failures to the suite handler and name the suite
        On Error GoTo SuiteFail
        gTST_DP_CurrentSuite = "SettingsSaveResolution"

'-------------------------------------------------------------------------------
' THE SEAM IS INVARIANT ACROSS EVERY INTEGRATION COMBINATION
'-------------------------------------------------------------------------------
    'The two integration arguments must never change the answer. Sweeping all
    'eight combinations is what makes a reintroduced fallback fail here
        SweepHeld = True
        For CurrentIndex = 0 To 1
            CurrentState = (CurrentIndex = 1)
            For RightClickIndex = 0 To 1
                RightClickState = (RightClickIndex = 1)
                For GridIconIndex = 0 To 1
                    GridIconState = (GridIconIndex = 1)
                    Resolved = M_Settings_ResolveKeyboardShortcutOnSave( _
                        CurrentState, RightClickState, GridIconState)
                    If Resolved <> CurrentState Then
                        SweepHeld = False
                    End If
                Next GridIconIndex
            Next RightClickIndex
        Next CurrentIndex
        TST_DP_AssertTrue _
            "Save resolution preserves the keyboard setting in all 8 combinations", _
            SweepHeld

'-------------------------------------------------------------------------------
' THE FORMER FALLBACK CASE SPECIFICALLY
'-------------------------------------------------------------------------------
    'This is the exact input triple that was forced to True at v1.2.0
        TST_DP_AssertFalse _
            "All three disabled resolves the shortcut to False, not True", _
            M_Settings_ResolveKeyboardShortcutOnSave(False, False, False)

'-------------------------------------------------------------------------------
' ALL THREE ENTRY PATHS DISABLED IS A VALID PERSISTED CONFIGURATION
'-------------------------------------------------------------------------------
    'Drive the real setters into the state the panel would save
        M_Settings_SetShowRightClick False
        M_Settings_SetShowGridIcon False
        M_Settings_SetEnableKeyboardShortcut False
        TST_DP_AssertFalse "Right-click stays disabled", _
            M_Settings_GetShowRightClick()
        TST_DP_AssertFalse "Grid icon stays disabled", _
            M_Settings_GetShowGridIcon()
        TST_DP_AssertFalse "Keyboard shortcut stays disabled", _
            M_Settings_GetEnableKeyboardShortcut()

'-------------------------------------------------------------------------------
' A SAVE IN THAT STATE CHANGES NOTHING
'-------------------------------------------------------------------------------
    'Resolve exactly as the panel save would, then apply it
        Resolved = M_Settings_ResolveKeyboardShortcutOnSave( _
            M_Settings_GetEnableKeyboardShortcut(), _
            M_Settings_GetShowRightClick(), _
            M_Settings_GetShowGridIcon())
        M_Settings_SetEnableKeyboardShortcut Resolved
        TST_DP_AssertFalse _
            "Saving the panel does not re-enable the keyboard shortcut", _
            M_Settings_GetEnableKeyboardShortcut()

'-------------------------------------------------------------------------------
' THE SETTING SURVIVES A PERSISTENCE ROUND TRIP
'-------------------------------------------------------------------------------
    'Reload from persisted storage and confirm the disabled value came back
        M_Settings_Save
        M_Settings_Load
        TST_DP_AssertFalse _
            "Persisted settings reload with the keyboard shortcut disabled", _
            M_Settings_GetEnableKeyboardShortcut()
        TST_DP_AssertFalse "Persisted right-click reloads disabled", _
            M_Settings_GetShowRightClick()
        TST_DP_AssertFalse "Persisted grid icon reloads disabled", _
            M_Settings_GetShowGridIcon()

'-------------------------------------------------------------------------------
' UPDATE FOLLOWS THE REMOVAL BRANCH IN THIS STATE
'-------------------------------------------------------------------------------
    'Application.OnKey cannot be read back, so assert the setting that selects
    'the branch rather than claiming to observe the registration itself
        M_KeyboardShortcut_Update
        TST_DP_AssertFalse _
            "Update leaves the shortcut disabled with zero entry paths", _
            M_Settings_GetEnableKeyboardShortcut()

'-------------------------------------------------------------------------------
' EXPLICIT OPT-IN STILL WORKS
'-------------------------------------------------------------------------------
    'Removing the fallback must not make the shortcut unreachable
        M_Settings_SetEnableKeyboardShortcut True
        TST_DP_AssertTrue "Explicit opt-in still enables the shortcut", _
            M_Settings_GetEnableKeyboardShortcut()
        TST_DP_AssertTrue _
            "Opt-in survives a save with both integrations disabled", _
            M_Settings_ResolveKeyboardShortcutOnSave( _
                M_Settings_GetEnableKeyboardShortcut(), False, False)

'-------------------------------------------------------------------------------
' EXIT PROCEDURE
'-------------------------------------------------------------------------------
SuiteExit:
    'Restore working defaults for the suites that follow
        M_Settings_SetShowRightClick True
        M_Settings_SetShowGridIcon True
        M_Settings_SetEnableKeyboardShortcut True
        M_KeyboardShortcut_Update
    'Exit after the suite completes
        Exit Sub

'-------------------------------------------------------------------------------
' ERROR HANDLER
'-------------------------------------------------------------------------------
SuiteFail:
    'Record the failure and clear the error
        TST_DP_RecordFail "Settings save resolution suite", _
            "Error " & VBA.CStr(Err.Number) & " - " & Err.Description
        Err.Clear
    'Restore settings regardless
        Resume SuiteExit

End Sub

Public Sub TST_DP_RunSuite_SettingsNamespace()

'
'-------------------------------------------------------------------------------
'                           SUITE: SETTINGS NAMESPACE
'-------------------------------------------------------------------------------
' PURPOSE
'   Proves that an explicit settings namespace isolates persisted configuration,
'   and that the default namespace still resolves exactly where it always did
'
' WHY THIS EXISTS
'   Persistence is scoped to the Windows user, not the deployment. Two workbooks
'   that never run at the same time can still overwrite each other's preferences,
'   and loading is itself a write boundary because M_Settings_Load persists the
'   values it normalizes
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Writes distinct values under two temporary namespaces, reads each back, and
'   confirms neither disturbed the other or the legacy default
'
' ERROR POLICY
'   Records suite-level failures and continues
'
' DEPENDENCIES
'   M_Settings_SetNamespace
'   M_Settings_GetNamespace
'   DP_SETTINGS_APP_NAME
'
' NOTES
'   The suite never writes to the operator's real VBA_DATETIMEPICKER settings.
'   It writes through GetSetting/SaveSetting directly under temporary namespaces
'   it creates and deletes, so proving isolation costs the operator nothing
'
'   The namespace cannot be reconfigured once settings have loaded, and settings
'   are loaded long before this suite runs. The lock is therefore asserted rather
'   than worked around: the suite proves the refusal instead of trying to defeat
'   it, and exercises isolation through the same registry API the resolver uses
'
'   Temporary registry keys are removed on every path, including a failed
'   assertion. A leftover key is reported as a cleanup failure rather than left
'   for the next run to find
'
' Author: Daniele Penza
' Updated: 2026-08-27
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME As String = "M_cDP_TestSettings.TST_DP_RunSuite_SettingsNamespace"  'Current procedure name

    Const SECTION_NAME  As String = "Display"               'Section used for the probe
    Const KEY_NAME      As String = "TST_DP_NamespaceProbe" 'Key used for the probe

    Dim AppNameA        As String       'Effective application name for namespace A
    Dim AppNameB        As String       'Effective application name for namespace B
    Dim LegacyValue     As String       'Legacy-namespace probe value, if any
    Dim ReadBackA       As String       'Value read back from namespace A
    Dim ReadBackB       As String       'Value read back from namespace B
    Dim LegacyAfter     As String       'Legacy value after both namespace writes
    Dim RefusedLate     As Boolean      'True when a late namespace change was refused
    Dim RefusedInvalid  As Boolean      'True when an invalid namespace was refused

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
    'Route failures to the suite handler and name the suite
        On Error GoTo SuiteFail
        gTST_DP_CurrentSuite = "SettingsNamespace"
        AppNameA = DP_SETTINGS_APP_NAME & "__TST_DP_NS_A"
        AppNameB = DP_SETTINGS_APP_NAME & "__TST_DP_NS_B"

'-------------------------------------------------------------------------------
' ASSERT THE DEFAULT RESOLVES TO THE LEGACY NAME
'-------------------------------------------------------------------------------
    'An installation that configures nothing must read and write exactly where
    'earlier releases did
        TST_DP_AssertEqualsString "Default namespace is empty", _
            VBA.vbNullString, M_Settings_GetNamespace()
    'Record whatever the legacy namespace holds so the suite can prove it is
    'left alone
        LegacyValue = GetSetting(DP_SETTINGS_APP_NAME, SECTION_NAME, KEY_NAME, "<absent>")

'-------------------------------------------------------------------------------
' WRITE TWO ISOLATED NAMESPACES
'-------------------------------------------------------------------------------
    'Persist a distinct value under each temporary namespace
        SaveSetting AppNameA, SECTION_NAME, KEY_NAME, "value-A"
        SaveSetting AppNameB, SECTION_NAME, KEY_NAME, "value-B"
    'Read each back
        ReadBackA = GetSetting(AppNameA, SECTION_NAME, KEY_NAME, "<absent>")
        ReadBackB = GetSetting(AppNameB, SECTION_NAME, KEY_NAME, "<absent>")

'-------------------------------------------------------------------------------
' ASSERT ISOLATION
'-------------------------------------------------------------------------------
    'Each namespace returns its own value
        TST_DP_AssertEqualsString "Namespace A returns its own value", _
            "value-A", ReadBackA
        TST_DP_AssertEqualsString "Namespace B returns its own value", _
            "value-B", ReadBackB
    'Neither write disturbed the other
        TST_DP_AssertTrue "Namespace A and B are isolated", ReadBackA <> ReadBackB
    'Neither write reached the legacy default
        LegacyAfter = GetSetting(DP_SETTINGS_APP_NAME, SECTION_NAME, KEY_NAME, "<absent>")
        TST_DP_AssertEqualsString "Legacy namespace is unaffected", _
            LegacyValue, LegacyAfter

'-------------------------------------------------------------------------------
' ASSERT THE TIMING LOCK
'-------------------------------------------------------------------------------
    'Settings are loaded by the time any suite runs, so reconfiguring must be
    'refused rather than silently repointing values already in memory
        On Error Resume Next
        Err.Clear
        M_Settings_SetNamespace "TooLate"
        RefusedLate = (Err.Number <> 0)
        Err.Clear
    'This procedure changed its own error mode above, so it must restore its
    'own handler before relying on it again
        On Error GoTo SuiteFail
        TST_DP_AssertTrue "Namespace change after settings load is refused", _
            RefusedLate
    'The refusal must not have altered the configured namespace
        TST_DP_AssertEqualsString "Refused change leaves the namespace unchanged", _
            VBA.vbNullString, M_Settings_GetNamespace()

'-------------------------------------------------------------------------------
' ASSERT VALIDATION
'-------------------------------------------------------------------------------
    'A namespace containing a path separator would make the registry location
    'ambiguous. The lock above fires first, so this asserts only that an invalid
    'namespace is never accepted silently
        On Error Resume Next
        Err.Clear
        M_Settings_SetNamespace "bad\namespace"
        RefusedInvalid = (Err.Number <> 0)
        Err.Clear
    'Restore this procedure's own handler after its own error-mode change
        On Error GoTo SuiteFail
        TST_DP_AssertTrue "Invalid namespace is refused", RefusedInvalid

'-------------------------------------------------------------------------------
' EXIT PROCEDURE
'-------------------------------------------------------------------------------
SuiteExit:
    'Remove the temporary registry keys this suite created
        TST_DP_DeleteNamespaceProbe AppNameA, SECTION_NAME
        TST_DP_DeleteNamespaceProbe AppNameB, SECTION_NAME
    'Exit after the suite completes
        Exit Sub

'-------------------------------------------------------------------------------
' ERROR HANDLER
'-------------------------------------------------------------------------------
SuiteFail:
    'Record the failure and clear the error
        TST_DP_RecordFail "Settings namespace suite", _
            "Error " & VBA.CStr(Err.Number) & " - " & Err.Description
        Err.Clear
    'Never leave temporary registry keys behind
        Resume SuiteExit

End Sub

Private Function TST_DP_RegistryAppExists( _
    ByVal ApplicationName As String) As Boolean
'
'-------------------------------------------------------------------------------
'                          REGISTRY APPLICATION EXISTS
'-------------------------------------------------------------------------------
' PURPOSE
'   Reports whether a VBA registry application key still exists.
'
' WHY THIS EXISTS
'   GetAllSettings returns an unassigned Variant when the application key is
'   absent, and an array when it exists, so it detects an empty leftover key that
'   a value lookup cannot.
'
' INPUTS
'   ApplicationName
'     VBA registry application name to probe
'
' RETURNS
'   True when GetAllSettings returns a value for the Display section of
'   ApplicationName. False when it returns Empty, or when the probe fails
'
' BEHAVIOR
'   Sets the result to False, reads GetAllSettings(ApplicationName, "Display")
'   with errors suppressed, and reports whether the result is not Empty
'
' ERROR POLICY
'   Never raises. Probe errors are suppressed and cleared
'
' DEPENDENCIES
'   VBA GetAllSettings
'
' NOTES
'   "Display" is the section TST_DP_RunSuite_SettingsNamespace writes its probe
'   values to (its SECTION_NAME)
'
' Author: Daniele Penza
' Updated: 2026-09-18
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Dim Sections        As Variant      'Sections under the application key

'-------------------------------------------------------------------------------
' PROBE
'-------------------------------------------------------------------------------
    'Never let a cleanup probe raise
        On Error Resume Next
    'Set safe default result
        TST_DP_RegistryAppExists = False
    'Read the sections, which is empty when the application key is absent
        Sections = GetAllSettings(ApplicationName, "Display")
    'An assigned result means something is still there
        TST_DP_RegistryAppExists = Not VBA.IsEmpty(Sections)
    'Clear any suppressed probe error
        Err.Clear

End Function

Private Sub TST_DP_DeleteNamespaceProbe( _
    ByVal ApplicationName As String, _
    ByVal SectionName As String)
'
'-------------------------------------------------------------------------------
'                          DELETE NAMESPACE PROBE KEY
'-------------------------------------------------------------------------------
' PURPOSE
'   Removes a temporary registry namespace the suite created.
'
' WHY THIS EXISTS
'   DeleteSetting is called with the application name alone. Passing a section as
'   well deletes only that section and leaves an empty application key behind,
'   which is a leak the old check could not see: it looked for the value, and the
'   value was gone.
'
' INPUTS
'   ApplicationName
'     Temporary registry application name the suite created
'
'   SectionName
'     Section the suite wrote under ApplicationName. Not used by the delete,
'     which removes the whole application key
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Deletes the application key with errors suppressed, then probes it with
'   TST_DP_RegistryAppExists. When the key is still there, increments
'   gTST_DP_CleanupFails and records a FAIL result under Cleanup
'
' ERROR POLICY
'   A leftover key is counted as a cleanup failure rather than left for the next
'   run, because the suite's whole point is that persisted state does not leak
'   between deployments.
'
' DEPENDENCIES
'   VBA DeleteSetting, TST_DP_RegistryAppExists, TST_DP_RecordResult,
'   gTST_DP_CleanupFails
'
' NOTES
'   Called from the exit path of TST_DP_RunSuite_SettingsNamespace, once for
'   each of its two temporary namespaces
'
' Author: Daniele Penza
' Updated: 2026-09-18
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DELETE
'-------------------------------------------------------------------------------
    'Suppress the error raised when the key was never created
        On Error Resume Next
        Err.Clear
    'Remove the whole temporary application key, not just one section
        DeleteSetting ApplicationName
        Err.Clear
    'Verify the application key is gone rather than trusting the delete. A section
    'delete leaves an empty application key that a value lookup cannot detect
        If TST_DP_RegistryAppExists(ApplicationName) Then
            gTST_DP_CleanupFails = gTST_DP_CleanupFails + 1
            TST_DP_RecordResult TST_DP_FAIL_TEXT, "Cleanup", "Namespace probe", _
                "Temporary registry namespace " & ApplicationName & _
                " could not be removed"
        End If
    'Clear any suppressed cleanup error
        Err.Clear

End Sub

Public Sub TST_DP_RunSuite_DatePolicy()

'
'-------------------------------------------------------------------------------
'                               DATE POLICY SUITE
'-------------------------------------------------------------------------------
' PURPOSE
'   Validates DatePicker date-selection policy behavior
'
' WHY THIS EXISTS
'   The form grid, hover logic, keyboard navigation, and click handling must all
'   agree on whether a given calendar date can be selected
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Tests inside-month selection, outside-month allow and reject behavior, and
'   invalid displayed period rejection
'
' ERROR POLICY
'   Records suite-level failures and continues
'
' DEPENDENCIES
'   M_DatePolicy_CanSelectDate
'   gDP_AllowOutsideMonthSelection
'
' NOTES
'   Settings are restored by the outer harness cleanup path
'
' Author: Daniele Penza
' Updated: 2026-05-14
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME     As String = "M_cDP_TestSettings.TST_DP_RunSuite_DatePolicy" 'Current procedure name

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
    'Set the current suite name
        gTST_DP_CurrentSuite = "DatePolicy"
    'Enable suite-level error handling
        On Error GoTo SuiteFail

'-------------------------------------------------------------------------------
' OUTSIDE-MONTH SELECTION ENABLED
'-------------------------------------------------------------------------------
    'Enable outside-month selection for the first policy branch
        gDP_AllowOutsideMonthSelection = True

    'Assert a current-month date can be selected when outside-month is enabled
        TST_DP_AssertTrue "Current-month date is selectable when outside-month is enabled", _
            M_DatePolicy_CanSelectDate(VBA.DateSerial(2026, 5, 3), 2026, 5)

    'Assert an outside-month date can be selected when outside-month is enabled
        TST_DP_AssertTrue "Outside-month date is selectable when outside-month is enabled", _
            M_DatePolicy_CanSelectDate(VBA.DateSerial(2026, 4, 30), 2026, 5)

'-------------------------------------------------------------------------------
' OUTSIDE-MONTH SELECTION DISABLED
'-------------------------------------------------------------------------------
    'Disable outside-month selection for the second policy branch
        gDP_AllowOutsideMonthSelection = False

    'Assert a current-month date can still be selected
        TST_DP_AssertTrue "Current-month date is selectable when outside-month is disabled", _
            M_DatePolicy_CanSelectDate(VBA.DateSerial(2026, 5, 3), 2026, 5)

    'Assert an outside-month date is rejected
        TST_DP_AssertFalse "Outside-month date is rejected when outside-month is disabled", _
            M_DatePolicy_CanSelectDate(VBA.DateSerial(2026, 4, 30), 2026, 5)

'-------------------------------------------------------------------------------
' INVALID DISPLAY PERIODS
'-------------------------------------------------------------------------------
    'Assert month zero is rejected as an invalid display period
        TST_DP_AssertFalse "Display month 0 is rejected", _
            M_DatePolicy_CanSelectDate(VBA.DateSerial(2026, 5, 3), 2026, 0)

    'Assert month 13 is rejected as an invalid display period
        TST_DP_AssertFalse "Display month 13 is rejected", _
            M_DatePolicy_CanSelectDate(VBA.DateSerial(2026, 5, 3), 2026, 13)

    'Assert year 99 is rejected as an invalid display period
        TST_DP_AssertFalse "Display year 99 is rejected", _
            M_DatePolicy_CanSelectDate(VBA.DateSerial(2026, 5, 3), 99, 5)

'-------------------------------------------------------------------------------
' EXIT PROCEDURE
'-------------------------------------------------------------------------------
    'Exit after the suite completes
        Exit Sub

'-------------------------------------------------------------------------------
' ERROR HANDLER
'-------------------------------------------------------------------------------
SuiteFail:
    'Record the suite-level failure and clear the error
        TST_DP_RecordFail "DatePolicy suite failed", _
            "Error " & VBA.CStr(Err.Number) & " - " & Err.Description
        Err.Clear

End Sub

Public Sub TST_DP_RunSuite_HolidayPolicy()

'
'-------------------------------------------------------------------------------
'                             HOLIDAY POLICY SUITE
'-------------------------------------------------------------------------------
' PURPOSE
'   Validates optional holiday callback dispatch and fail-safe behavior
'
' WHY THIS EXISTS
'   Holiday rendering is high-frequency UI behavior and must not be destabilized
'   by missing, failing, or incorrectly typed callbacks
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Tests blank callback, Boolean callback, non-Boolean callback result
'   rejection, missing callback fail-safe, and Excel error callback result
'   rejection
'
' ERROR POLICY
'   Records suite-level failures and continues
'
' DEPENDENCIES
'   M_HolidayPolicy_IsHolidayDate
'   TST_DP_QualifiedMacroName
'   gDP_HolidayCallbackName
'
' NOTES
'   The callback name is assigned directly to gDP_HolidayCallbackName to avoid
'   persisting test callback names through the settings setter
'
' Author: Daniele Penza
' Updated: 2026-05-14
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME     As String = "M_cDP_TestSettings.TST_DP_RunSuite_HolidayPolicy"  'Current procedure name

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
    'Set the current suite name
        gTST_DP_CurrentSuite = "HolidayPolicy"
    'Enable suite-level error handling
        On Error GoTo SuiteFail

'-------------------------------------------------------------------------------
' BLANK CALLBACK
'-------------------------------------------------------------------------------
    'Clear the holiday callback name
        gDP_HolidayCallbackName = vbNullString

    'Assert a blank callback returns False without raising
        TST_DP_AssertFalse "Blank holiday callback returns False", _
            M_HolidayPolicy_IsHolidayDate(VBA.DateSerial(2026, 1, 1))

'-------------------------------------------------------------------------------
' BOOLEAN CALLBACK
'-------------------------------------------------------------------------------
    'Set the deterministic Boolean callback
        gDP_HolidayCallbackName = TST_DP_QualifiedMacroName("TST_DP_HolidayCallback")

    'Assert the holiday date returns True
        TST_DP_AssertTrue "Boolean callback can return True for the holiday date", _
            M_HolidayPolicy_IsHolidayDate(VBA.DateSerial(2026, 1, 1))

    'Assert a non-holiday date returns False
        TST_DP_AssertFalse "Boolean callback can return False for a non-holiday date", _
            M_HolidayPolicy_IsHolidayDate(VBA.DateSerial(2026, 1, 2))

'-------------------------------------------------------------------------------
' NON-BOOLEAN CALLBACK RESULT
'-------------------------------------------------------------------------------
    'Set the non-Boolean callback
        gDP_HolidayCallbackName = TST_DP_QualifiedMacroName("TST_DP_HolidayCallbackNonBoolean")

    'Assert a non-Boolean callback result is ignored and returns False
        TST_DP_AssertFalse "Non-Boolean holiday callback result is ignored", _
            M_HolidayPolicy_IsHolidayDate(VBA.DateSerial(2026, 1, 1))

'-------------------------------------------------------------------------------
' MISSING CALLBACK FAIL-SAFE
'-------------------------------------------------------------------------------
    'Set a callback name that does not resolve to any public procedure
        gDP_HolidayCallbackName = "TST_DP_MissingHolidayCallback_DoesNotExist"

    'Assert a missing callback is fail-safe and returns False
        TST_DP_AssertFalse "Missing holiday callback returns False", _
            M_HolidayPolicy_IsHolidayDate(VBA.DateSerial(2026, 1, 1))

'-------------------------------------------------------------------------------
' EXCEL ERROR VALUE CALLBACK RESULT
'-------------------------------------------------------------------------------
    'Set the Excel error value callback
        gDP_HolidayCallbackName = TST_DP_QualifiedMacroName("TST_DP_HolidayCallbackError")

    'Assert an Excel error callback result is ignored and returns False
        TST_DP_AssertFalse "Excel error holiday callback result is ignored", _
            M_HolidayPolicy_IsHolidayDate(VBA.DateSerial(2026, 1, 1))

'-------------------------------------------------------------------------------
' EXIT PROCEDURE
'-------------------------------------------------------------------------------
    'Exit after the suite completes
        Exit Sub

'-------------------------------------------------------------------------------
' ERROR HANDLER
'-------------------------------------------------------------------------------
SuiteFail:
    'Record the suite-level failure and clear the error
        TST_DP_RecordFail "HolidayPolicy suite failed", _
            "Error " & VBA.CStr(Err.Number) & " - " & Err.Description
        Err.Clear

End Sub

Public Sub TST_DP_RunSuite_Captions()

'
'-------------------------------------------------------------------------------
'                                CAPTIONS SUITE
'-------------------------------------------------------------------------------
' PURPOSE
'   Validates month and date caption helpers
'
' WHY THIS EXISTS
'   Captions are visible UI output and are sensitive to localization changes
'   and helper refactoring
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Tests fixed-English month short and full captions, fixed-English date
'   captions, fixed-English weekday captions for Sunday and Monday weeks,
'   local-name non-empty output, and invalid month and weekday rejection
'
' ERROR POLICY
'   Records suite-level failures and continues
'
' DEPENDENCIES
'   M_Caption_GetEnglishMonthShort
'   M_Caption_GetEnglishMonthFull
'   M_Caption_GetMonth
'   M_Caption_GetDate
'   M_Caption_GetWeekday
'   M_Caption_GetEnglishWeekdayShort
'   TST_DP_FormServiceError
'
' NOTES
'   Localized month and date captions are not asserted against a specific
'   language because their output depends on the host Office and Windows locale
'
' Author: Daniele Penza
' Updated: 2026-12-05
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME     As String = "M_cDP_TestSettings.TST_DP_RunSuite_Captions"   'Current procedure name

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
    'Set the current suite name
        gTST_DP_CurrentSuite = "Captions"
    'Enable suite-level error handling
        On Error GoTo SuiteFail

'-------------------------------------------------------------------------------
' ENGLISH SHORT MONTH CAPTIONS
'-------------------------------------------------------------------------------
    'Assert the short English January caption
        TST_DP_AssertEqualsString "English short month 1 is JAN", _
            "JAN", _
            M_Caption_GetEnglishMonthShort(1)

    'Assert the short English December caption
        TST_DP_AssertEqualsString "English short month 12 is DEC", _
            "DEC", _
            M_Caption_GetEnglishMonthShort(12)

    'Assert an invalid short English month raises a runtime error
        TST_DP_ExpectError_EnglishMonthShortInvalid

'-------------------------------------------------------------------------------
' ENGLISH FULL MONTH CAPTIONS
'-------------------------------------------------------------------------------
    'Assert the full English January caption
        TST_DP_AssertEqualsString "English full month 1 is JANUARY", _
            "JANUARY", _
            M_Caption_GetEnglishMonthFull(1)

    'Assert the full English December caption
        TST_DP_AssertEqualsString "English full month 12 is DECEMBER", _
            "DECEMBER", _
            M_Caption_GetEnglishMonthFull(12)

    'Assert an invalid full English month raises a runtime error
        TST_DP_ExpectError_EnglishMonthFullInvalid

'-------------------------------------------------------------------------------
' GETMONTH CAPTIONS
'-------------------------------------------------------------------------------
    'Assert fixed-English GetMonth returns the expected uppercase full month
        TST_DP_AssertEqualsString "GetMonth fixed-English returns uppercase full month", _
            "MAY", _
            M_Caption_GetMonth(5, False)

    'Assert local-name GetMonth returns a non-empty result
        TST_DP_AssertTrue "GetMonth local caption is non-empty", _
            VBA.Len(M_Caption_GetMonth(5, True)) > 0

    'Assert an invalid GetMonth input raises a runtime error
        TST_DP_ExpectError_GetMonthInvalid

'-------------------------------------------------------------------------------
' GETDATE CAPTIONS
'-------------------------------------------------------------------------------
    'Assert fixed-English GetDate returns the expected dd-MMM-yyyy format
        TST_DP_AssertEqualsString "GetDate fixed-English returns dd-MMM-yyyy", _
            "03-MAY-2026", _
            M_Caption_GetDate(VBA.DateSerial(2026, 5, 3), False)

    'Assert local-name GetDate returns a non-empty result
        TST_DP_AssertTrue "GetDate local caption is non-empty", _
            VBA.Len(M_Caption_GetDate(VBA.DateSerial(2026, 5, 3), True)) > 0

'-------------------------------------------------------------------------------
' WEEKDAY CAPTIONS
'-------------------------------------------------------------------------------
    'Assert the fixed-English weekday row of a Sunday week
        TST_DP_AssertEqualsString "Sunday week column 1 is SUN", _
            "SUN", _
            M_Caption_GetWeekday(1, vbSunday, False)
        TST_DP_AssertEqualsString "Sunday week column 7 is SAT", _
            "SAT", _
            M_Caption_GetWeekday(7, vbSunday, False)

    'Assert the fixed-English weekday row of a Monday week
        TST_DP_AssertEqualsString "Monday week column 1 is MON", _
            "MON", _
            M_Caption_GetWeekday(1, vbMonday, False)
        TST_DP_AssertEqualsString "Monday week column 7 is SUN", _
            "SUN", _
            M_Caption_GetWeekday(7, vbMonday, False)

    'Assert local-name GetWeekday returns a non-empty result
        TST_DP_AssertTrue "GetWeekday local caption is non-empty", _
            VBA.Len(M_Caption_GetWeekday(1, vbMonday, True)) > 0

    'Assert the fixed-English Wednesday abbreviation
        TST_DP_AssertEqualsString "English short weekday 4 is WED", _
            "WED", _
            M_Caption_GetEnglishWeekdayShort(vbWednesday)

    'Assert invalid weekday inputs raise runtime errors
        TST_DP_AssertEqualsLong "Weekday column 0 raises 513", _
            vbObjectError + 513, TST_DP_FormServiceError("WeekdayIndex0")
        TST_DP_AssertEqualsLong "Weekday column 8 raises 513", _
            vbObjectError + 513, TST_DP_FormServiceError("WeekdayIndex8")
        TST_DP_AssertEqualsLong "A Tuesday week raises 514", _
            vbObjectError + 514, TST_DP_FormServiceError("WeekdayTuesdayWeek")
        TST_DP_AssertEqualsLong "English short weekday 0 raises 513", _
            vbObjectError + 513, TST_DP_FormServiceError("EnglishWeekdayShort0")

'-------------------------------------------------------------------------------
' EXIT PROCEDURE
'-------------------------------------------------------------------------------
    'Exit after the suite completes
        Exit Sub

'-------------------------------------------------------------------------------
' ERROR HANDLER
'-------------------------------------------------------------------------------
SuiteFail:
    'Record the suite-level failure and clear the error
        TST_DP_RecordFail "Captions suite failed", _
            "Error " & VBA.CStr(Err.Number) & " - " & Err.Description
        Err.Clear

End Sub

'
'-------------------------------------------------------------------------------
'
'                            EXPECTED-ERROR HELPERS
'
'-------------------------------------------------------------------------------
'

Private Sub TST_DP_ExpectError_FirstDayToTextInvalid()

'
'-------------------------------------------------------------------------------
'                EXPECT ERROR: FIRST-DAY TEXT CONVERSION INVALID
'-------------------------------------------------------------------------------
' PURPOSE
'   Asserts that M_Settings_FirstDayOfWeekToText raises for an invalid
'   first-day value. A missing error is recorded as a failure
'
' WHY THIS EXISTS
'   The expected error is raised inside a procedure with its own handler, so it
'   never reaches the SuiteFail handler of the calling suite
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Calls M_Settings_FirstDayOfWeekToText with 0. Records a FAIL when the call
'   returns, and a PASS with the error description when it raises
'
' ERROR POLICY
'   The expected error is caught by ExpectedError and cleared
'
' DEPENDENCIES
'   M_Settings_FirstDayOfWeekToText, TST_DP_RecordPass, TST_DP_RecordFail
'
' NOTES
'   Called by TST_DP_RunSuite_Settings
'
' Author: Daniele Penza
' Updated: 2026-09-18
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
    'Route the expected error to its handler
        On Error GoTo ExpectedError

'-------------------------------------------------------------------------------
' INVOKE EXPECTED ERROR
'-------------------------------------------------------------------------------
    'Call with an invalid first-day value to trigger the expected error
        M_Settings_FirstDayOfWeekToText 0

'-------------------------------------------------------------------------------
' RECORD MISSING ERROR
'-------------------------------------------------------------------------------
    'Record a failure when no error was raised
        TST_DP_RecordFail "Invalid first-day conversion raises", "No error was raised"
        Exit Sub

'-------------------------------------------------------------------------------
' EXPECTED ERROR
'-------------------------------------------------------------------------------
ExpectedError:
    'Record the expected error as a pass
        TST_DP_RecordPass "Invalid first-day conversion raises", Err.Description
        Err.Clear

End Sub

Private Sub TST_DP_ExpectError_SetFirstDayBlank()

'
'-------------------------------------------------------------------------------
'                    EXPECT ERROR: SET FIRST DAY BLANK TEXT
'-------------------------------------------------------------------------------
' PURPOSE
'   Asserts that M_Settings_SetFirstDayOfWeekText raises for blank text. A
'   missing error is recorded as a failure
'
' WHY THIS EXISTS
'   The expected error is raised inside a procedure with its own handler, so it
'   never reaches the SuiteFail handler of the calling suite
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Calls M_Settings_SetFirstDayOfWeekText with vbNullString. Records a FAIL
'   when the call returns, and a PASS with the error description when it raises
'
' ERROR POLICY
'   The expected error is caught by ExpectedError and cleared
'
' DEPENDENCIES
'   M_Settings_SetFirstDayOfWeekText, TST_DP_RecordPass, TST_DP_RecordFail
'
' NOTES
'   Called by TST_DP_RunSuite_Settings
'
' Author: Daniele Penza
' Updated: 2026-09-18
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
    'Route the expected error to its handler
        On Error GoTo ExpectedError

'-------------------------------------------------------------------------------
' INVOKE EXPECTED ERROR
'-------------------------------------------------------------------------------
    'Call with a blank first-day text to trigger the expected error
        M_Settings_SetFirstDayOfWeekText vbNullString

'-------------------------------------------------------------------------------
' RECORD MISSING ERROR
'-------------------------------------------------------------------------------
    'Record a failure when no error was raised
        TST_DP_RecordFail "Blank first-day text raises", "No error was raised"
        Exit Sub

'-------------------------------------------------------------------------------
' EXPECTED ERROR
'-------------------------------------------------------------------------------
ExpectedError:
    'Record the expected error as a pass
        TST_DP_RecordPass "Blank first-day text raises", Err.Description
        Err.Clear

End Sub

Private Sub TST_DP_ExpectError_SetFirstDayInvalidText()

'
'-------------------------------------------------------------------------------
'                 EXPECT ERROR: SET FIRST DAY UNSUPPORTED TEXT
'-------------------------------------------------------------------------------
' PURPOSE
'   Asserts that M_Settings_SetFirstDayOfWeekText raises for an unsupported day
'   name. A missing error is recorded as a failure
'
' WHY THIS EXISTS
'   The expected error is raised inside a procedure with its own handler, so it
'   never reaches the SuiteFail handler of the calling suite
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Calls M_Settings_SetFirstDayOfWeekText with "Wednesday". Records a FAIL
'   when the call returns, and a PASS with the error description when it raises
'
' ERROR POLICY
'   The expected error is caught by ExpectedError and cleared
'
' DEPENDENCIES
'   M_Settings_SetFirstDayOfWeekText, TST_DP_RecordPass, TST_DP_RecordFail
'
' NOTES
'   Called by TST_DP_RunSuite_Settings
'
' Author: Daniele Penza
' Updated: 2026-09-18
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
    'Route the expected error to its handler
        On Error GoTo ExpectedError

'-------------------------------------------------------------------------------
' INVOKE EXPECTED ERROR
'-------------------------------------------------------------------------------
    'Call with an unsupported day name to trigger the expected error
        M_Settings_SetFirstDayOfWeekText "Wednesday"

'-------------------------------------------------------------------------------
' RECORD MISSING ERROR
'-------------------------------------------------------------------------------
    'Record a failure when no error was raised
        TST_DP_RecordFail "Unsupported first-day text raises", "No error was raised"
        Exit Sub

'-------------------------------------------------------------------------------
' EXPECTED ERROR
'-------------------------------------------------------------------------------
ExpectedError:
    'Record the expected error as a pass
        TST_DP_RecordPass "Unsupported first-day text raises", Err.Description
        Err.Clear

End Sub

Private Sub TST_DP_ExpectError_SetInvalidClockMode()

'
'-------------------------------------------------------------------------------
'                       EXPECT ERROR: INVALID CLOCK MODE
'-------------------------------------------------------------------------------
' PURPOSE
'   Asserts that M_Settings_SetClockMode raises for an unsupported clock mode.
'   A missing error is recorded as a failure
'
' WHY THIS EXISTS
'   The expected error is raised inside a procedure with its own handler, so it
'   never reaches the SuiteFail handler of the calling suite
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Calls M_Settings_SetClockMode with 99. Records a FAIL when the call
'   returns, and a PASS with the error description when it raises
'
' ERROR POLICY
'   The expected error is caught by ExpectedError and cleared
'
' DEPENDENCIES
'   M_Settings_SetClockMode, TST_DP_RecordPass, TST_DP_RecordFail
'
' NOTES
'   Called by TST_DP_RunSuite_Settings
'
' Author: Daniele Penza
' Updated: 2026-09-18
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
    'Route the expected error to its handler
        On Error GoTo ExpectedError

'-------------------------------------------------------------------------------
' INVOKE EXPECTED ERROR
'-------------------------------------------------------------------------------
    'Call with an unsupported clock mode value to trigger the expected error
        M_Settings_SetClockMode 99

'-------------------------------------------------------------------------------
' RECORD MISSING ERROR
'-------------------------------------------------------------------------------
    'Record a failure when no error was raised
        TST_DP_RecordFail "Unsupported clock mode raises", "No error was raised"
        Exit Sub

'-------------------------------------------------------------------------------
' EXPECTED ERROR
'-------------------------------------------------------------------------------
ExpectedError:
    'Record the expected error as a pass
        TST_DP_RecordPass "Unsupported clock mode raises", Err.Description
        Err.Clear

End Sub

Private Sub TST_DP_ExpectError_SetInvalidSizeMode()

'
'-------------------------------------------------------------------------------
'                        EXPECT ERROR: INVALID SIZE MODE
'-------------------------------------------------------------------------------
' PURPOSE
'   Asserts that M_Settings_SetSizeMode raises for an unsupported size mode. A
'   missing error is recorded as a failure
'
' WHY THIS EXISTS
'   The expected error is raised inside a procedure with its own handler, so it
'   never reaches the SuiteFail handler of the calling suite
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Calls M_Settings_SetSizeMode with 99. Records a FAIL when the call returns,
'   and a PASS with the error description when it raises
'
' ERROR POLICY
'   The expected error is caught by ExpectedError and cleared
'
' DEPENDENCIES
'   M_Settings_SetSizeMode, TST_DP_RecordPass, TST_DP_RecordFail
'
' NOTES
'   Called by TST_DP_RunSuite_Settings
'
' Author: Daniele Penza
' Updated: 2026-09-18
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
    'Route the expected error to its handler
        On Error GoTo ExpectedError

'-------------------------------------------------------------------------------
' INVOKE EXPECTED ERROR
'-------------------------------------------------------------------------------
    'Call with an unsupported size mode value to trigger the expected error
        M_Settings_SetSizeMode 99

'-------------------------------------------------------------------------------
' RECORD MISSING ERROR
'-------------------------------------------------------------------------------
    'Record a failure when no error was raised
        TST_DP_RecordFail "Unsupported size mode raises", "No error was raised"
        Exit Sub

'-------------------------------------------------------------------------------
' EXPECTED ERROR
'-------------------------------------------------------------------------------
ExpectedError:
    'Record the expected error as a pass
        TST_DP_RecordPass "Unsupported size mode raises", Err.Description
        Err.Clear

End Sub

Private Sub TST_DP_ExpectError_EnglishMonthShortInvalid()

'
'-------------------------------------------------------------------------------
'                   EXPECT ERROR: ENGLISH MONTH SHORT INVALID
'-------------------------------------------------------------------------------
' PURPOSE
'   Asserts that M_Caption_GetEnglishMonthShort raises for month 13. A missing
'   error is recorded as a failure
'
' WHY THIS EXISTS
'   The expected error is raised inside a procedure with its own handler, so it
'   never reaches the SuiteFail handler of the calling suite
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Calls M_Caption_GetEnglishMonthShort with 13. Records a FAIL when the call
'   returns, and a PASS with the error description when it raises
'
' ERROR POLICY
'   The expected error is caught by ExpectedError and cleared
'
' DEPENDENCIES
'   M_Caption_GetEnglishMonthShort, TST_DP_RecordPass, TST_DP_RecordFail
'
' NOTES
'   Called by TST_DP_RunSuite_Captions
'
' Author: Daniele Penza
' Updated: 2026-09-18
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
    'Route the expected error to its handler
        On Error GoTo ExpectedError

'-------------------------------------------------------------------------------
' INVOKE EXPECTED ERROR
'-------------------------------------------------------------------------------
    'Call with month 13 to trigger the expected error
        M_Caption_GetEnglishMonthShort 13

'-------------------------------------------------------------------------------
' RECORD MISSING ERROR
'-------------------------------------------------------------------------------
    'Record a failure when no error was raised
        TST_DP_RecordFail "Invalid short English month raises", "No error was raised"
        Exit Sub

'-------------------------------------------------------------------------------
' EXPECTED ERROR
'-------------------------------------------------------------------------------
ExpectedError:
    'Record the expected error as a pass
        TST_DP_RecordPass "Invalid short English month raises", Err.Description
        Err.Clear

End Sub

Private Sub TST_DP_ExpectError_EnglishMonthFullInvalid()

'
'-------------------------------------------------------------------------------
'                   EXPECT ERROR: ENGLISH MONTH FULL INVALID
'-------------------------------------------------------------------------------
' PURPOSE
'   Asserts that M_Caption_GetEnglishMonthFull raises for month 0. A missing
'   error is recorded as a failure
'
' WHY THIS EXISTS
'   The expected error is raised inside a procedure with its own handler, so it
'   never reaches the SuiteFail handler of the calling suite
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Calls M_Caption_GetEnglishMonthFull with 0. Records a FAIL when the call
'   returns, and a PASS with the error description when it raises
'
' ERROR POLICY
'   The expected error is caught by ExpectedError and cleared
'
' DEPENDENCIES
'   M_Caption_GetEnglishMonthFull, TST_DP_RecordPass, TST_DP_RecordFail
'
' NOTES
'   Called by TST_DP_RunSuite_Captions
'
' Author: Daniele Penza
' Updated: 2026-09-18
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
    'Route the expected error to its handler
        On Error GoTo ExpectedError

'-------------------------------------------------------------------------------
' INVOKE EXPECTED ERROR
'-------------------------------------------------------------------------------
    'Call with month 0 to trigger the expected error
        M_Caption_GetEnglishMonthFull 0

'-------------------------------------------------------------------------------
' RECORD MISSING ERROR
'-------------------------------------------------------------------------------
    'Record a failure when no error was raised
        TST_DP_RecordFail "Invalid full English month raises", "No error was raised"
        Exit Sub

'-------------------------------------------------------------------------------
' EXPECTED ERROR
'-------------------------------------------------------------------------------
ExpectedError:
    'Record the expected error as a pass
        TST_DP_RecordPass "Invalid full English month raises", Err.Description
        Err.Clear

End Sub

Private Sub TST_DP_ExpectError_GetMonthInvalid()

'
'-------------------------------------------------------------------------------
'                     EXPECT ERROR: GETMONTH INVALID INPUT
'-------------------------------------------------------------------------------
' PURPOSE
'   Asserts that M_Caption_GetMonth raises for month 99. A missing error is
'   recorded as a failure
'
' WHY THIS EXISTS
'   The expected error is raised inside a procedure with its own handler, so it
'   never reaches the SuiteFail handler of the calling suite
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Calls M_Caption_GetMonth with 99 and False. Records a FAIL when the call
'   returns, and a PASS with the error description when it raises
'
' ERROR POLICY
'   The expected error is caught by ExpectedError and cleared
'
' DEPENDENCIES
'   M_Caption_GetMonth, TST_DP_RecordPass, TST_DP_RecordFail
'
' NOTES
'   Called by TST_DP_RunSuite_Captions
'
' Author: Daniele Penza
' Updated: 2026-09-18
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
    'Route the expected error to its handler
        On Error GoTo ExpectedError

'-------------------------------------------------------------------------------
' INVOKE EXPECTED ERROR
'-------------------------------------------------------------------------------
    'Call with month 99 to trigger the expected error
        M_Caption_GetMonth 99, False

'-------------------------------------------------------------------------------
' RECORD MISSING ERROR
'-------------------------------------------------------------------------------
    'Record a failure when no error was raised
        TST_DP_RecordFail "Invalid GetMonth input raises", "No error was raised"
        Exit Sub

'-------------------------------------------------------------------------------
' EXPECTED ERROR
'-------------------------------------------------------------------------------
ExpectedError:
    'Record the expected error as a pass
        TST_DP_RecordPass "Invalid GetMonth input raises", Err.Description
        Err.Clear

End Sub
