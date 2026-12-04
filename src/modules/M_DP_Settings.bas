Attribute VB_Name = "M_DP_Settings"

Option Explicit
Option Private Module

'
'------------------------------------------------------------------------------
' MODULE: M_DP_Settings
'------------------------------------------------------------------------------
' PURPOSE
'   Owns the DatePicker settings: defaults, persistence namespace, registry
'   load and save, parsing, validation and the effective setting state
'
' WHY THIS EXISTS
'   Settings were one responsibility of M_DP_Core. One module now owns the
'   stored values, their defaults and the rules that validate them (#58)
'
' INPUTS
'   None at module level
'
' RETURNS
'   Nothing at module level
'
' BEHAVIOR
'   Provides:
'     - the optional persistence namespace and the registry application name
'     - M_Settings_Load, M_Settings_Save and M_Settings_EnsureLoaded
'     - the M_Settings_Set*_Impl and M_Settings_Get*_Impl implementations of
'       the supported setting API
'     - parsing and validation helpers for stored values
'
' ERROR POLICY
'   Each procedure documents its own policy
'
' DEPENDENCIES
'   VBA GetSetting / SaveSetting (HKCU registry)
'   M_DatePicker (DP_ClockMode, DP_SizeMode)
'   M_DP_Core (M_Lease_IsOwner, M_Lease_ReportSettingNotApplied,
'     M_FormBridge_RefreshSettings)
'   M_DP_Window (M_Platform_CanUseWinAPI)
'   M_DP_Timer, M_DP_ContextMenu, M_DP_Keyboard, M_DP_GridIcon
'
' NOTES
'   Registry names keep VBA_DATETIMEPICKER as a stable legacy identifier
'
'   Option Private Module keeps every procedure out of other VBA projects
'   and out of the macro dialog. Procedures are Public only where another
'   module of the project calls them
'
' UPDATED
'   2026-12-04
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' PRIVATE CONSTANTS
'------------------------------------------------------------------------------
    Private Const DP_SETTINGS_SECTION_DISPLAY      As String = "Display"                 'Display settings section
    Private Const DP_SETTINGS_SECTION_BEHAVIOR     As String = "Behavior"                'Behavior settings section
    Private Const DP_SETTINGS_SECTION_FEATURES     As String = "Features"                'Feature settings section
    Private Const DP_SETTINGS_SECTION_ADVANCED     As String = "Advanced"                'Advanced settings section

    Private Const DP_SETTING_FIRST_DAY_OF_WEEK     As String = "FirstDayOfWeek"          'First-day setting key
    Private Const DP_SETTING_USE_LOCAL_NAMES       As String = "UseLocalNames"           'Local names setting key
    Private Const DP_SETTING_ALLOW_OUTSIDE_MONTH_SELECTION   As String = "AllowOutsideMonth"       'Outside-month setting key
    Private Const DP_SETTING_HIGHLIGHT_WEEKENDS    As String = "HighlightWeekends"       'Highlight weekends setting key
    Private Const DP_SETTING_CLOSE_AFTER_SELECTION As String = "CloseAfterSelection"     'Close-after-selection setting key
    Private Const DP_SETTING_CLOCK_MODE            As String = "ClockMode"               'Clock mode setting key
    Private Const DP_SETTING_SIZE_MODE             As String = "SizeMode"                'Size mode setting key
    Private Const DP_SETTING_SHOW_RIGHT_CLICK      As String = "ShowRightClick"          'Right-click setting key
    Private Const DP_SETTING_SHOW_GRID_ICON        As String = "ShowGridIcon"            'Grid-icon setting key
    Private Const DP_SETTING_ENABLE_KEYBOARD       As String = "EnableKeyboardShortcut"  'Keyboard shortcut setting key
    Private Const DP_SETTING_USE_WINAPI            As String = "UseWinAPI"               'WinAPI setting key
    Private Const DP_SETTING_HOLIDAY_CALLBACK      As String = "HolidayCallback"         'Holiday callback setting key

    Private Const DP_SETTINGS_NAMESPACE_SEPARATOR  As String = "__"                      'Separates the legacy name from an optional namespace

'------------------------------------------------------------------------------
' PUBLIC CONSTANTS
'------------------------------------------------------------------------------
    Public Const DP_SETTINGS_APP_NAME              As String = "VBA_DATETIMEPICKER"      'Legacy registry application name

    Public Const DP_DEFAULT_FIRST_DAY_OF_WEEK      As Long = vbMonday                    'Default first day of week
    Public Const DP_DEFAULT_USE_LOCAL_NAMES        As Boolean = True                     'Default local names flag
    Public Const DP_DEFAULT_ALLOW_OUTSIDE_MONTH_SELECTION    As Boolean = True           'Default outside-month selection flag
    Public Const DP_DEFAULT_HIGHLIGHT_WEEKENDS     As Boolean = True                     'Default weekend highlight flag
    Public Const DP_DEFAULT_CLOSE_AFTER_SELECTION  As Boolean = True                     'Default close-after-selection flag
    Public Const DP_DEFAULT_SHOW_RIGHT_CLICK       As Boolean = True                     'Default right-click feature flag
    Public Const DP_DEFAULT_SHOW_GRID_ICON         As Boolean = True                     'Default grid-icon feature flag
    Public Const DP_DEFAULT_ENABLE_KEYBOARD        As Boolean = True                     'Default keyboard shortcut feature flag
    Public Const DP_DEFAULT_HOLIDAY_CALLBACK       As String = vbNullString              'Default holiday callback name

'------------------------------------------------------------------------------
' PUBLIC STATE
'------------------------------------------------------------------------------
    Public gDP_ShowRightClick           As Boolean              'Show right-click menu entry
    Public gDP_ShowGridIcon             As Boolean              'Show in-grid icon
    Public gDP_FirstDayOfWeek           As Long                 'vbSunday or vbMonday
    Public gDP_UseLocalNames            As Boolean              'Use local day/month captions
    Public gDP_ClockMode                As DP_ClockMode         'Static or live clock
    Public gDP_SizeMode                 As DP_SizeMode          'Normal or compact layout
    Public gDP_HighlightWeekends        As Boolean              'Highlight weekend days
    Public gDP_AllowOutsideMonthSelection As Boolean            'Allow outside-month day selection
    Public gDP_CloseAfterSelection      As Boolean              'Close picker after successful write-back
    Public gDP_UseWinAPI                As Boolean              'Allow optional WinAPI-dependent native behavior
    Public gDP_EnableKeyboardShortcut   As Boolean              'Ctrl+Shift+D shortcut enabled
    Public gDP_HolidayCallbackName      As String               'Optional holiday callback name

'------------------------------------------------------------------------------
' PRIVATE STATE
'------------------------------------------------------------------------------
    Private mSettingsLoaded             As Boolean              'Settings loaded flag
    Private mDP_SettingsNamespace       As String               'Optional persistence namespace, empty for the legacy default


'
'------------------------------------------------------------------------------
'
'                                   SETTINGS
'
'------------------------------------------------------------------------------
'

Private Function M_Settings_GetEffectiveAppName() As String

'
'------------------------------------------------------------------------------
'                     RESOLVE EFFECTIVE APPLICATION NAME
'------------------------------------------------------------------------------
' PURPOSE
'   Returns the VBA registry application name every settings read and write uses
'
' WHY THIS EXISTS
'   Every deployment persisted to one application name, so two workbooks that
'   never ran at the same time could still overwrite each other's preferences.
'   Loading is itself a write boundary here, because M_Settings_Load persists the
'   normalized values it just read
'
'   Resolution is centralized so no call site constructs the name itself. A
'   namespace applied at 28 call sites would be wrong at one of them eventually
'
' INPUTS
'   None
'
' RETURNS
'   The legacy application name when no namespace is configured
'
'   The namespaced application name otherwise
'
' BEHAVIOR
'   Appends the configured namespace to the legacy identifier
'
' ERROR POLICY
'   Does not raise. The namespace was validated when it was configured
'
' DEPENDENCIES
'   DP_SETTINGS_APP_NAME
'   mDP_SettingsNamespace
'
' NOTES
'   DP_SETTINGS_APP_NAME is unchanged and still means the default application
'   name. An installation that configures no namespace reads and writes exactly
'   where earlier releases did
'
'   The separator is a double underscore, which the namespace validator rejects
'   inside a namespace, so two different namespaces cannot resolve to one
'   effective name
'
' UPDATED
'   2026-08-23
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' RESOLVE
'------------------------------------------------------------------------------
    'Use the legacy application name when nothing is configured
        If VBA.LenB(mDP_SettingsNamespace) = 0 Then
            M_Settings_GetEffectiveAppName = DP_SETTINGS_APP_NAME
        Else
            M_Settings_GetEffectiveAppName = DP_SETTINGS_APP_NAME & _
                DP_SETTINGS_NAMESPACE_SEPARATOR & mDP_SettingsNamespace
        End If

End Function

Public Sub M_Settings_SetNamespace_Impl(ByVal NamespaceName As String)

'
'------------------------------------------------------------------------------
'                        SET SETTINGS NAMESPACE
'------------------------------------------------------------------------------
' PURPOSE
'   Implements the supported entry point M_DatePicker.M_Settings_SetNamespace
'
' WHY THIS EXISTS
'   The facade keeps the supported name and signature; the implementation
'   lives in this private module so internal code never calls the facade
'
' INPUTS
'   As documented on M_DatePicker.M_Settings_SetNamespace
'
' RETURNS
'   As documented on M_DatePicker.M_Settings_SetNamespace
'
' BEHAVIOR
'   As documented on M_DatePicker.M_Settings_SetNamespace
'
' ERROR POLICY
'   As documented on M_DatePicker.M_Settings_SetNamespace. PROC_NAME keeps the supported name, so the
'   error source a caller sees is unchanged
'
' DEPENDENCIES
'   mSettingsLoaded
'   M_Settings_ValidateNamespace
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
    Const PROC_NAME     As String = "M_Settings_SetNamespace"

    Dim Normalized      As String       'Validated namespace

'------------------------------------------------------------------------------
' REJECT A LATE CHANGE
'------------------------------------------------------------------------------
    'Settings already in memory came from the current namespace. Repointing now
    'would write them into a different one
        If mSettingsLoaded Then
            Err.Raise vbObjectError + 2601, PROC_NAME, _
                "The settings namespace cannot be changed after settings have " & _
                "been loaded. Configure it before any DatePicker entry point runs."
        End If

'------------------------------------------------------------------------------
' VALIDATE
'------------------------------------------------------------------------------
    'Resolve the namespace this deployment will persist under
        Normalized = M_Settings_ValidateNamespace(NamespaceName)

'------------------------------------------------------------------------------
' STORE
'------------------------------------------------------------------------------
    'Apply the validated namespace to every later read and write
        mDP_SettingsNamespace = Normalized

End Sub

Public Function M_Settings_GetNamespace_Impl() As String

'
'------------------------------------------------------------------------------
'                        GET SETTINGS NAMESPACE
'------------------------------------------------------------------------------
' PURPOSE
'   Implements the supported entry point M_DatePicker.M_Settings_GetNamespace
'
' WHY THIS EXISTS
'   The facade keeps the supported name and signature; the implementation
'   lives in this private module so internal code never calls the facade
'
' INPUTS
'   As documented on M_DatePicker.M_Settings_GetNamespace
'
' RETURNS
'   As documented on M_DatePicker.M_Settings_GetNamespace
'
' BEHAVIOR
'   As documented on M_DatePicker.M_Settings_GetNamespace
'
' ERROR POLICY
'   As documented on M_DatePicker.M_Settings_GetNamespace. PROC_NAME keeps the supported name, so the
'   error source a caller sees is unchanged
'
' DEPENDENCIES
'   mDP_SettingsNamespace
'
' NOTES
'   Internal code calls this procedure, never the facade wrapper
'
' UPDATED
'   2026-11-21
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' RETURN NAMESPACE
'------------------------------------------------------------------------------
    'Report the configured namespace
        M_Settings_GetNamespace_Impl = mDP_SettingsNamespace

End Function

Private Function M_Settings_ValidateNamespace( _
    ByVal NamespaceName As String) As String

'
'------------------------------------------------------------------------------
'                       VALIDATE SETTINGS NAMESPACE
'------------------------------------------------------------------------------
' PURPOSE
'   Normalizes a caller-supplied namespace and rejects one that cannot be used
'
' WHY THIS EXISTS
'   The namespace becomes part of a registry application name. A value containing
'   a path separator, a control character or the reserved separator would either
'   fail unpredictably or let two different namespaces resolve to the same
'   effective name, which would defeat the isolation entirely
'
' INPUTS
'   NamespaceName
'     Caller-supplied namespace
'
' RETURNS
'   The normalized namespace
'
'   An empty string when the caller supplied only whitespace or nothing, which
'   selects the legacy default
'
' BEHAVIOR
'   Trims surrounding whitespace, then rejects a value that is too long or
'   contains a character that would make the effective name ambiguous
'
' ERROR POLICY
'   Raises a descriptive error naming the offending condition
'
' DEPENDENCIES
'   DP_SETTINGS_NAMESPACE_SEPARATOR
'
' NOTES
'   Validation is deterministic: the same input always resolves to the same
'   namespace, and two different valid namespaces never resolve to one effective
'   application name
'
'   An empty namespace is not an error. It is how a caller returns to the legacy
'   default before settings load
'
' UPDATED
'   2026-08-23
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME         As String = "M_Settings_ValidateNamespace"
    Const MAX_LENGTH        As Long = 64            'Longest supported namespace

    Dim Normalized          As String       'Trimmed namespace
    Dim CharIndex           As Long         'Current character position
    Dim CharCode            As Long         'Current character code

'------------------------------------------------------------------------------
' NORMALIZE
'------------------------------------------------------------------------------
    'Trim surrounding whitespace so " Books " and "Books" are one namespace
        Normalized = VBA.Trim$(NamespaceName)
    'An empty namespace selects the legacy default and is not an error
        If VBA.LenB(Normalized) = 0 Then
            M_Settings_ValidateNamespace = VBA.vbNullString
            Exit Function
        End If

'------------------------------------------------------------------------------
' VALIDATE
'------------------------------------------------------------------------------
    'Bound the length so the effective application name stays usable
        If VBA.Len(Normalized) > MAX_LENGTH Then
            Err.Raise vbObjectError + 2602, PROC_NAME, _
                "The settings namespace cannot exceed " & VBA.CStr(MAX_LENGTH) & _
                " characters."
        End If
    'Reject the reserved separator, which would let two namespaces collide
        If VBA.InStr(1, Normalized, DP_SETTINGS_NAMESPACE_SEPARATOR, vbBinaryCompare) > 0 Then
            Err.Raise vbObjectError + 2603, PROC_NAME, _
                "The settings namespace cannot contain " & _
                DP_SETTINGS_NAMESPACE_SEPARATOR & "."
        End If
    'Reject characters that would make the registry location ambiguous
        For CharIndex = 1 To VBA.Len(Normalized)
            CharCode = VBA.Asc(VBA.Mid$(Normalized, CharIndex, 1))
            If CharCode < 32 Then
                Err.Raise vbObjectError + 2604, PROC_NAME, _
                    "The settings namespace cannot contain control characters."
            End If
            Select Case VBA.Mid$(Normalized, CharIndex, 1)
                Case "\", "/", ":", "*", "?", """", "<", ">", "|"
                    Err.Raise vbObjectError + 2605, PROC_NAME, _
                        "The settings namespace cannot contain the character " & _
                        VBA.Mid$(Normalized, CharIndex, 1) & "."
            End Select
        Next CharIndex

'------------------------------------------------------------------------------
' RETURN NORMALIZED NAMESPACE
'------------------------------------------------------------------------------
    'Return the validated namespace
        M_Settings_ValidateNamespace = Normalized

End Function

Public Sub M_Settings_Load()

'
'------------------------------------------------------------------------------
'                           LOAD DATEPICKER SETTINGS
'------------------------------------------------------------------------------
' PURPOSE
'   Loads persisted DatePicker settings into public project state
'
' WHY THIS EXISTS
'   User preferences should persist across Excel sessions and should be available
'   before the DatePicker form, manager, context menu, grid icon, or keyboard
'   shortcut infrastructure is initialized
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Loads Display, Behavior, Feature, and Advanced DatePicker settings from the
'   current user's registry hive
'
'   Falls back to legacy Display-section keys for settings that were moved to
'   the Behavior section in later builds
'
'   Parses all Boolean settings from stable storage values, normalizes invalid
'   or unsupported values to defaults, and saves the normalized state back to
'   the registry. Valid access-path settings are kept as stored, even when no
'   built-in entry point remains enabled (see NOTES)
'
' ERROR POLICY
'   Raises a descriptive runtime error if settings cannot be loaded, normalized,
'   or saved
'
' DEPENDENCIES
'   GetSetting
'   M_Settings_Save
'   M_Settings_TryParseFirstDayOfWeek
'   M_Settings_TryParseBoolean
'   M_Settings_TryParseLong
'   M_Settings_IsValidClockMode
'   M_Settings_IsValidSizeMode
'   M_Settings_BooleanToStorageValue
'   M_Platform_CanUseWinAPI
'
' NOTES
'   Boolean values are parsed from stable 1 / 0 strings and common textual forms
'
'   Behavior settings are read from the Behavior section first and from the
'   legacy Display section second, so existing user preferences are preserved
'   after upgrading from earlier DatePicker builds
'
'   Settings are saved after load so invalid, missing, legacy, or unsupported
'   values are normalized in persistent storage
'
'   Access-path settings reflect explicit configuration. Disabling right-click
'   and in-grid icon access no longer re-enables the keyboard shortcut, because
'   Application.OnKey is a session-wide binding and the DatePicker must not take
'   it on behalf of a user who did not choose it
'
'   Zero built-in interactive access paths is a permitted configuration. The
'   picker is then opened through DP_Show, a Ribbon integration, or a
'   caller-supplied entry point
'
' UPDATED
'   2026-11-09
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME             As String = "M_Settings_Load"

    Dim RawValue                As String           'Raw setting value read from storage
    Dim ParsedLong              As Long             'Parsed numeric setting value
    Dim ParsedBoolean           As Boolean          'Parsed Boolean setting value
    Dim PlatformCanUseWinAPI    As Boolean          'True when WinAPI helpers are supported
    Dim HandlerStep             As String           'Current handler step for diagnostics

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Enable controlled error handling
        On Error GoTo ErrorHandler
    'Initialize diagnostic step
        HandlerStep = "Initialize"

    'Resolve platform support once for this load pass
        PlatformCanUseWinAPI = M_Platform_CanUseWinAPI

'------------------------------------------------------------------------------
' LOAD DISPLAY SETTINGS
'------------------------------------------------------------------------------
    'Track the current handler step
        HandlerStep = "Load first-day-of-week setting"

    'Read the first-day-of-week setting
        RawValue = GetSetting( _
            M_Settings_GetEffectiveAppName(), _
            DP_SETTINGS_SECTION_DISPLAY, _
            DP_SETTING_FIRST_DAY_OF_WEEK, _
            VBA.CStr(DP_DEFAULT_FIRST_DAY_OF_WEEK))
    'Store the parsed first-day setting or its default
        If M_Settings_TryParseFirstDayOfWeek(RawValue, ParsedLong) Then
            gDP_FirstDayOfWeek = ParsedLong
        Else
            gDP_FirstDayOfWeek = DP_DEFAULT_FIRST_DAY_OF_WEEK
        End If

    'Track the current handler step
        HandlerStep = "Load local-name setting"
    'Read the local-name setting
        RawValue = GetSetting( _
            M_Settings_GetEffectiveAppName(), _
            DP_SETTINGS_SECTION_DISPLAY, _
            DP_SETTING_USE_LOCAL_NAMES, _
            M_Settings_BooleanToStorageValue(DP_DEFAULT_USE_LOCAL_NAMES))
    'Store the parsed local-name setting or its default
        If M_Settings_TryParseBoolean(RawValue, ParsedBoolean) Then
            gDP_UseLocalNames = ParsedBoolean
        Else
            gDP_UseLocalNames = DP_DEFAULT_USE_LOCAL_NAMES
        End If

    'Track the current handler step
        HandlerStep = "Load weekend-highlight setting"

    'Read the weekend-highlight setting
        RawValue = GetSetting( _
            M_Settings_GetEffectiveAppName(), _
            DP_SETTINGS_SECTION_DISPLAY, _
            DP_SETTING_HIGHLIGHT_WEEKENDS, _
            M_Settings_BooleanToStorageValue(DP_DEFAULT_HIGHLIGHT_WEEKENDS))
    'Store the parsed weekend-highlight setting or its default
        If M_Settings_TryParseBoolean(RawValue, ParsedBoolean) Then
            gDP_HighlightWeekends = ParsedBoolean
        Else
            gDP_HighlightWeekends = DP_DEFAULT_HIGHLIGHT_WEEKENDS
        End If

'------------------------------------------------------------------------------
' LOAD BEHAVIOR SETTINGS
'------------------------------------------------------------------------------
    'Track the current handler step
        HandlerStep = "Load outside-month selection setting"

    'Read the outside-month setting from the Behavior section
        RawValue = GetSetting( _
            M_Settings_GetEffectiveAppName(), _
            DP_SETTINGS_SECTION_BEHAVIOR, _
            DP_SETTING_ALLOW_OUTSIDE_MONTH_SELECTION, _
            VBA.vbNullString)
    'Fall back to the legacy Display section when needed
        If VBA.LenB(RawValue) = 0 Then
            RawValue = GetSetting( _
                M_Settings_GetEffectiveAppName(), _
                DP_SETTINGS_SECTION_DISPLAY, _
                DP_SETTING_ALLOW_OUTSIDE_MONTH_SELECTION, _
                M_Settings_BooleanToStorageValue(DP_DEFAULT_ALLOW_OUTSIDE_MONTH_SELECTION))
        End If
    'Store the parsed outside-month setting or its default
        If M_Settings_TryParseBoolean(RawValue, ParsedBoolean) Then
            gDP_AllowOutsideMonthSelection = ParsedBoolean
        Else
            gDP_AllowOutsideMonthSelection = DP_DEFAULT_ALLOW_OUTSIDE_MONTH_SELECTION
        End If

    'Track the current handler step
        HandlerStep = "Load close-after-selection setting"

    'Read the close-after-selection setting from the Behavior section
        RawValue = GetSetting( _
            M_Settings_GetEffectiveAppName(), _
            DP_SETTINGS_SECTION_BEHAVIOR, _
            DP_SETTING_CLOSE_AFTER_SELECTION, _
            VBA.vbNullString)
    'Fall back to the legacy Display section when needed
        If VBA.LenB(RawValue) = 0 Then
            RawValue = GetSetting( _
                M_Settings_GetEffectiveAppName(), _
                DP_SETTINGS_SECTION_DISPLAY, _
                DP_SETTING_CLOSE_AFTER_SELECTION, _
                M_Settings_BooleanToStorageValue(DP_DEFAULT_CLOSE_AFTER_SELECTION))
        End If
    'Store the parsed close-after-selection setting or its default
        If M_Settings_TryParseBoolean(RawValue, ParsedBoolean) Then
            gDP_CloseAfterSelection = ParsedBoolean
        Else
            gDP_CloseAfterSelection = DP_DEFAULT_CLOSE_AFTER_SELECTION
        End If

    'Track the current handler step
        HandlerStep = "Load clock-mode setting"

    'Read the clock mode setting from the Behavior section
        RawValue = GetSetting( _
            M_Settings_GetEffectiveAppName(), _
            DP_SETTINGS_SECTION_BEHAVIOR, _
            DP_SETTING_CLOCK_MODE, _
            VBA.vbNullString)
    'Fall back to the legacy Display section when needed
        If VBA.LenB(RawValue) = 0 Then
            RawValue = GetSetting( _
                M_Settings_GetEffectiveAppName(), _
                DP_SETTINGS_SECTION_DISPLAY, _
                DP_SETTING_CLOCK_MODE, _
                VBA.CStr(VBA.CLng(DP_ClockMode_Static)))
        End If
    'Store the parsed clock mode or its default
        If M_Settings_TryParseLong(RawValue, ParsedLong) Then
            If M_Settings_IsValidClockMode(ParsedLong) Then
                gDP_ClockMode = ParsedLong
            Else
                gDP_ClockMode = DP_ClockMode_Static
            End If
        Else
            gDP_ClockMode = DP_ClockMode_Static
        End If

    'Track the current handler step
        HandlerStep = "Load size-mode setting"

    'Read the size mode setting from the Behavior section
        RawValue = GetSetting( _
            M_Settings_GetEffectiveAppName(), _
            DP_SETTINGS_SECTION_BEHAVIOR, _
            DP_SETTING_SIZE_MODE, _
            VBA.vbNullString)

    'Fall back to the legacy Display section when needed
        If VBA.LenB(RawValue) = 0 Then
            RawValue = GetSetting( _
                M_Settings_GetEffectiveAppName(), _
                DP_SETTINGS_SECTION_DISPLAY, _
                DP_SETTING_SIZE_MODE, _
                VBA.CStr(VBA.CLng(DP_SizeMode_Normal)))
        End If
    'Store the parsed size mode or its default
        If M_Settings_TryParseLong(RawValue, ParsedLong) Then
            If M_Settings_IsValidSizeMode(ParsedLong) Then
                gDP_SizeMode = ParsedLong
            Else
                gDP_SizeMode = DP_SizeMode_Normal
            End If
        Else
            gDP_SizeMode = DP_SizeMode_Normal
        End If

'------------------------------------------------------------------------------
' LOAD FEATURE SETTINGS
'------------------------------------------------------------------------------
    'Track the current handler step
        HandlerStep = "Load right-click integration setting"

    'Read the right-click setting
        RawValue = GetSetting( _
            M_Settings_GetEffectiveAppName(), _
            DP_SETTINGS_SECTION_FEATURES, _
            DP_SETTING_SHOW_RIGHT_CLICK, _
            M_Settings_BooleanToStorageValue(DP_DEFAULT_SHOW_RIGHT_CLICK))
    'Store the parsed right-click setting or its default
        If M_Settings_TryParseBoolean(RawValue, ParsedBoolean) Then
            gDP_ShowRightClick = ParsedBoolean
        Else
            gDP_ShowRightClick = DP_DEFAULT_SHOW_RIGHT_CLICK
        End If

    'Track the current handler step
        HandlerStep = "Load in-grid icon setting"

    'Read the grid-icon setting
        RawValue = GetSetting( _
            M_Settings_GetEffectiveAppName(), _
            DP_SETTINGS_SECTION_FEATURES, _
            DP_SETTING_SHOW_GRID_ICON, _
            M_Settings_BooleanToStorageValue(DP_DEFAULT_SHOW_GRID_ICON))
    'Store the parsed grid-icon setting or its default
        If M_Settings_TryParseBoolean(RawValue, ParsedBoolean) Then
            gDP_ShowGridIcon = ParsedBoolean
        Else
            gDP_ShowGridIcon = DP_DEFAULT_SHOW_GRID_ICON
        End If

    'Track the current handler step
        HandlerStep = "Load keyboard shortcut setting"

    'Read the keyboard shortcut setting
        RawValue = GetSetting( _
            M_Settings_GetEffectiveAppName(), _
            DP_SETTINGS_SECTION_FEATURES, _
            DP_SETTING_ENABLE_KEYBOARD, _
            M_Settings_BooleanToStorageValue(DP_DEFAULT_ENABLE_KEYBOARD))
    'Store the parsed keyboard shortcut setting or its default
        If M_Settings_TryParseBoolean(RawValue, ParsedBoolean) Then
            gDP_EnableKeyboardShortcut = ParsedBoolean
        Else
            gDP_EnableKeyboardShortcut = DP_DEFAULT_ENABLE_KEYBOARD
        End If

'------------------------------------------------------------------------------
' LOAD ADVANCED SETTINGS
'------------------------------------------------------------------------------
    'Track the current handler step
        HandlerStep = "Load WinAPI setting"

    'Read the WinAPI setting
        RawValue = GetSetting( _
            M_Settings_GetEffectiveAppName(), _
            DP_SETTINGS_SECTION_ADVANCED, _
            DP_SETTING_USE_WINAPI, _
            M_Settings_BooleanToStorageValue(PlatformCanUseWinAPI))
    'Store the parsed WinAPI setting or its platform default
        If M_Settings_TryParseBoolean(RawValue, ParsedBoolean) Then
            gDP_UseWinAPI = CBool(ParsedBoolean And PlatformCanUseWinAPI)
        Else
            gDP_UseWinAPI = PlatformCanUseWinAPI
        End If

    'Track the current handler step
        HandlerStep = "Load holiday callback setting"

    'Read the holiday callback setting
        gDP_HolidayCallbackName = VBA.Trim$(GetSetting( _
            M_Settings_GetEffectiveAppName(), _
            DP_SETTINGS_SECTION_ADVANCED, _
            DP_SETTING_HOLIDAY_CALLBACK, _
            DP_DEFAULT_HOLIDAY_CALLBACK))

'------------------------------------------------------------------------------
' FINALIZE SETTINGS LOAD
'------------------------------------------------------------------------------
    'Track the current handler step
        HandlerStep = "Finalize settings load"

    'Mark settings as loaded before saving normalized values
        mSettingsLoaded = True
    'Track the current handler step
        HandlerStep = "Save normalized settings"
    'Save normalized settings back to the registry
        M_Settings_Save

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
        Err.Raise Err.Number, _
            PROC_NAME & " | Step=" & HandlerStep, _
            "DatePicker settings load failed: " & Err.Description

End Sub

Public Sub M_Settings_Save()

'
'------------------------------------------------------------------------------
'                           SAVE DATEPICKER SETTINGS
'------------------------------------------------------------------------------
' PURPOSE
'   Saves current DatePicker settings for the current Windows user
'
' WHY THIS EXISTS
'   User preferences should persist between DatePicker sessions and should be
'   stored in one canonical settings layout after load-time migration and
'   normalization have been applied
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Initializes default settings when no in-memory settings state is available,
'   validates current DatePicker settings, normalizes settings that must remain
'   safe or platform-compatible, and persists the canonical Display, Behavior,
'   Feature, and Advanced registry sections
'
' ERROR POLICY
'   Raises a descriptive runtime error if settings are invalid, cannot be
'   normalized, or cannot be saved
'
' DEPENDENCIES
'   SaveSetting
'   M_Settings_InitializeDefaults
'   M_Settings_IsValidFirstDayOfWeek
'   M_Settings_IsValidClockMode
'   M_Settings_IsValidSizeMode
'   M_Settings_BooleanToStorageValue
'   M_Platform_CanUseWinAPI
'
' NOTES
'   Boolean values are saved as 1 / 0 for stable parsing
'
'   Behavior settings are persisted under the Behavior section. The load path
'   still supports the previous Display-section location for migration purposes
'
'   Access-path settings reflect explicit configuration. Disabling right-click
'   and in-grid icon access no longer re-enables the keyboard shortcut, because
'   Application.OnKey is a session-wide binding and the DatePicker must not take
'   it on behalf of a user who did not choose it
'
'   Zero built-in interactive access paths is a permitted configuration. The
'   picker is then opened through DP_Show, a Ribbon integration, or a
'   caller-supplied entry point
'
'   WinAPI styling is saved as disabled when the current platform does not
'   support WinAPI helpers
'
' UPDATED
'   2026-08-23
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME             As String = "M_Settings_Save"

    Dim PlatformCanUseWinAPI    As Boolean      'True when WinAPI helpers are supported
    Dim HandlerStep             As String       'Current handler step for diagnostics

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Enable controlled error handling
        On Error GoTo ErrorHandler
    'Initialize diagnostic step
        HandlerStep = "Initialize"

'------------------------------------------------------------------------------
' INITIALIZE DEFAULTS IF NEEDED
'------------------------------------------------------------------------------
    'Track the current handler step
        HandlerStep = "Initialize defaults if needed"

    'Initialize default settings if settings have not yet been loaded
        If Not mSettingsLoaded Then
            M_Settings_InitializeDefaults
        End If

'------------------------------------------------------------------------------
' NORMALIZE PLATFORM SETTINGS
'------------------------------------------------------------------------------
    'Track the current handler step
        HandlerStep = "Normalize platform settings"

    'Resolve platform support once for this save pass
        PlatformCanUseWinAPI = M_Platform_CanUseWinAPI
    'Disable WinAPI styling when the current platform does not support it
        If Not PlatformCanUseWinAPI Then
            gDP_UseWinAPI = False
        End If

'------------------------------------------------------------------------------
' NORMALIZE TEXT SETTINGS
'------------------------------------------------------------------------------
    'Track the current handler step
        HandlerStep = "Normalize text settings"

    'Normalize the holiday callback name before persistence
        gDP_HolidayCallbackName = VBA.Trim$(gDP_HolidayCallbackName)

'------------------------------------------------------------------------------
' VALIDATE SETTINGS
'------------------------------------------------------------------------------
    'Track the current handler step
        HandlerStep = "Validate first-day setting"

    'Reject unsupported first-day settings
        If Not M_Settings_IsValidFirstDayOfWeek(gDP_FirstDayOfWeek) Then
            Err.Raise vbObjectError + 513, PROC_NAME, _
                "gDP_FirstDayOfWeek must be vbSunday or vbMonday"
        End If

    'Track the current handler step
        HandlerStep = "Validate clock mode"

    'Reject unsupported clock modes
        If Not M_Settings_IsValidClockMode(gDP_ClockMode) Then
            Err.Raise vbObjectError + 514, PROC_NAME, _
                "gDP_ClockMode is unsupported"
        End If

    'Track the current handler step
        HandlerStep = "Validate size mode"

    'Reject unsupported size modes
        If Not M_Settings_IsValidSizeMode(gDP_SizeMode) Then
            Err.Raise vbObjectError + 515, PROC_NAME, _
                "gDP_SizeMode is unsupported"
        End If

'------------------------------------------------------------------------------
' SAVE DISPLAY SETTINGS
'------------------------------------------------------------------------------
    'Track the current handler step
        HandlerStep = "Save first-day-of-week setting"

    'Save the first-day-of-week setting
        SaveSetting _
            M_Settings_GetEffectiveAppName(), _
            DP_SETTINGS_SECTION_DISPLAY, _
            DP_SETTING_FIRST_DAY_OF_WEEK, _
            VBA.CStr(gDP_FirstDayOfWeek)

    'Track the current handler step
        HandlerStep = "Save local-name setting"

    'Save the local-name setting
        SaveSetting _
            M_Settings_GetEffectiveAppName(), _
            DP_SETTINGS_SECTION_DISPLAY, _
            DP_SETTING_USE_LOCAL_NAMES, _
            M_Settings_BooleanToStorageValue(gDP_UseLocalNames)

    'Track the current handler step
        HandlerStep = "Save weekend-highlight setting"

    'Save the weekend-highlight setting
        SaveSetting _
            M_Settings_GetEffectiveAppName(), _
            DP_SETTINGS_SECTION_DISPLAY, _
            DP_SETTING_HIGHLIGHT_WEEKENDS, _
            M_Settings_BooleanToStorageValue(gDP_HighlightWeekends)

'------------------------------------------------------------------------------
' SAVE BEHAVIOR SETTINGS
'------------------------------------------------------------------------------
    'Track the current handler step
        HandlerStep = "Save outside-month selection setting"

    'Save the outside-month setting
        SaveSetting _
            M_Settings_GetEffectiveAppName(), _
            DP_SETTINGS_SECTION_BEHAVIOR, _
            DP_SETTING_ALLOW_OUTSIDE_MONTH_SELECTION, _
            M_Settings_BooleanToStorageValue(gDP_AllowOutsideMonthSelection)

    'Track the current handler step
        HandlerStep = "Save close-after-selection setting"

    'Save the close-after-selection setting
        SaveSetting _
            M_Settings_GetEffectiveAppName(), _
            DP_SETTINGS_SECTION_BEHAVIOR, _
            DP_SETTING_CLOSE_AFTER_SELECTION, _
            M_Settings_BooleanToStorageValue(gDP_CloseAfterSelection)

    'Track the current handler step
        HandlerStep = "Save clock-mode setting"

    'Save the clock mode setting
        SaveSetting _
            M_Settings_GetEffectiveAppName(), _
            DP_SETTINGS_SECTION_BEHAVIOR, _
            DP_SETTING_CLOCK_MODE, _
            VBA.CStr(VBA.CLng(gDP_ClockMode))

    'Track the current handler step
        HandlerStep = "Save size-mode setting"

    'Save the size mode setting
        SaveSetting _
            M_Settings_GetEffectiveAppName(), _
            DP_SETTINGS_SECTION_BEHAVIOR, _
            DP_SETTING_SIZE_MODE, _
            VBA.CStr(VBA.CLng(gDP_SizeMode))

'------------------------------------------------------------------------------
' SAVE FEATURE SETTINGS
'------------------------------------------------------------------------------
    'Track the current handler step
        HandlerStep = "Save right-click integration setting"

    'Save the right-click setting
        SaveSetting _
            M_Settings_GetEffectiveAppName(), _
            DP_SETTINGS_SECTION_FEATURES, _
            DP_SETTING_SHOW_RIGHT_CLICK, _
            M_Settings_BooleanToStorageValue(gDP_ShowRightClick)

    'Track the current handler step
        HandlerStep = "Save in-grid icon setting"

    'Save the grid-icon setting
        SaveSetting _
            M_Settings_GetEffectiveAppName(), _
            DP_SETTINGS_SECTION_FEATURES, _
            DP_SETTING_SHOW_GRID_ICON, _
            M_Settings_BooleanToStorageValue(gDP_ShowGridIcon)

    'Track the current handler step
        HandlerStep = "Save keyboard shortcut setting"

    'Save the keyboard shortcut setting
        SaveSetting _
            M_Settings_GetEffectiveAppName(), _
            DP_SETTINGS_SECTION_FEATURES, _
            DP_SETTING_ENABLE_KEYBOARD, _
            M_Settings_BooleanToStorageValue(gDP_EnableKeyboardShortcut)

'------------------------------------------------------------------------------
' SAVE ADVANCED SETTINGS
'------------------------------------------------------------------------------
    'Track the current handler step
        HandlerStep = "Save WinAPI setting"

    'Save the WinAPI setting
        SaveSetting _
            M_Settings_GetEffectiveAppName(), _
            DP_SETTINGS_SECTION_ADVANCED, _
            DP_SETTING_USE_WINAPI, _
            M_Settings_BooleanToStorageValue(gDP_UseWinAPI)

    'Track the current handler step
        HandlerStep = "Save holiday callback setting"

    'Save the holiday callback setting
        SaveSetting _
            M_Settings_GetEffectiveAppName(), _
            DP_SETTINGS_SECTION_ADVANCED, _
            DP_SETTING_HOLIDAY_CALLBACK, _
            gDP_HolidayCallbackName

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
        Err.Raise Err.Number, _
            PROC_NAME & " | Step=" & HandlerStep, _
            "DatePicker settings save failed: " & Err.Description

End Sub

Private Sub M_Settings_InitializeDefaults()

'
'------------------------------------------------------------------------------
'                           INITIALIZE DEFAULT SETTINGS
'------------------------------------------------------------------------------
' PURPOSE
'   Initializes DatePicker settings to module defaults
'
' WHY THIS EXISTS
'   M_Settings_Save may be called before settings have been loaded from the
'   registry. Defaults must be applied before validation and save
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Assigns default values to all persisted settings and applies safe platform
'   defaults. Access-path settings take their defaults and are not adjusted to
'   keep an entry point available (see NOTES)
'
' ERROR POLICY
'   Best-effort initialization
'
'   If platform capability detection fails, WinAPI styling is initialized as
'   disabled because native MSForms rendering is the safest fallback
'
' DEPENDENCIES
'   M_Platform_CanUseWinAPI
'
' NOTES
'   This routine changes in-memory settings only
'
'   Access-path settings reflect explicit configuration. Disabling right-click
'   and in-grid icon access no longer re-enables the keyboard shortcut, because
'   Application.OnKey is a session-wide binding and the DatePicker must not take
'   it on behalf of a user who did not choose it
'
'   Zero built-in interactive access paths is a permitted configuration. The
'   picker is then opened through DP_Show, a Ribbon integration, or a
'   caller-supplied entry point
'
' UPDATED
'   2026-11-09
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim PlatformCanUseWinAPI    As Boolean      'True when WinAPI helpers are supported

'------------------------------------------------------------------------------
' INITIALIZE PLATFORM DEFAULTS
'------------------------------------------------------------------------------
    'Suppress platform-detection errors
        On Error Resume Next
    'Resolve whether WinAPI helpers can be used on the current platform
        PlatformCanUseWinAPI = M_Platform_CanUseWinAPI
    'Clear any suppressed platform-detection error
        Err.Clear
    'Restore normal error handling
        On Error GoTo 0

'------------------------------------------------------------------------------
' INITIALIZE DISPLAY SETTINGS
'------------------------------------------------------------------------------
    'Initialize the first-day setting
        gDP_FirstDayOfWeek = DP_DEFAULT_FIRST_DAY_OF_WEEK
    'Initialize the local-name setting
        gDP_UseLocalNames = DP_DEFAULT_USE_LOCAL_NAMES
    'Initialize the weekend-highlight setting
        gDP_HighlightWeekends = DP_DEFAULT_HIGHLIGHT_WEEKENDS

'------------------------------------------------------------------------------
' INITIALIZE BEHAVIOR SETTINGS
'------------------------------------------------------------------------------
    'Initialize the outside-month setting
        gDP_AllowOutsideMonthSelection = DP_DEFAULT_ALLOW_OUTSIDE_MONTH_SELECTION
    'Initialize the close-after-selection setting
        gDP_CloseAfterSelection = DP_DEFAULT_CLOSE_AFTER_SELECTION
    'Initialize the clock mode
        gDP_ClockMode = DP_ClockMode_Static
    'Initialize the size mode
        gDP_SizeMode = DP_SizeMode_Normal

'------------------------------------------------------------------------------
' INITIALIZE FEATURE SETTINGS
'------------------------------------------------------------------------------
    'Initialize the right-click feature setting
        gDP_ShowRightClick = DP_DEFAULT_SHOW_RIGHT_CLICK
    'Initialize the grid-icon feature setting
        gDP_ShowGridIcon = DP_DEFAULT_SHOW_GRID_ICON
    'Initialize the keyboard shortcut feature setting
        gDP_EnableKeyboardShortcut = DP_DEFAULT_ENABLE_KEYBOARD

'------------------------------------------------------------------------------
' INITIALIZE ADVANCED SETTINGS
'------------------------------------------------------------------------------
    'Initialize the WinAPI styling setting from the safe platform capability result
        gDP_UseWinAPI = PlatformCanUseWinAPI
    'Initialize the holiday callback name
        gDP_HolidayCallbackName = VBA.Trim$(DP_DEFAULT_HOLIDAY_CALLBACK)

'------------------------------------------------------------------------------
' FINALIZE
'------------------------------------------------------------------------------
    'Mark settings as loaded
        mSettingsLoaded = True

End Sub

Public Sub M_Settings_EnsureLoaded()

'
'------------------------------------------------------------------------------
'                           ENSURE SETTINGS LOADED
'------------------------------------------------------------------------------
' PURPOSE
'   Ensures DatePicker settings have been loaded before they are read or changed
'
' WHY THIS EXISTS
'   Public callers, form lifecycle routines, demo sheets, and settings panels
'   should be safe to call before settings have been explicitly loaded
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Exits immediately when settings are already loaded
'
'   Loads settings from the persisted settings store only when they have not
'   already been initialized
'
' ERROR POLICY
'   Raises a descriptive runtime error if settings cannot be loaded
'
' DEPENDENCIES
'   M_Settings_Load
'
' NOTES
'   This helper avoids overwriting persisted settings with default values
'
'   The routine is Public because it is intentionally used by UF_DatePicker and
'   other project modules
'
' UPDATED
'   2026-05-03
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME     As String = "M_Settings_EnsureLoaded"

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Enable controlled error handling
        On Error GoTo ErrorHandler

'------------------------------------------------------------------------------
' EXIT IF ALREADY LOADED
'------------------------------------------------------------------------------
    'Exit when settings have already been initialized
        If mSettingsLoaded Then Exit Sub

'------------------------------------------------------------------------------
' LOAD SETTINGS
'------------------------------------------------------------------------------
    'Load persisted settings into project state
        M_Settings_Load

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
        Err.Raise Err.Number, PROC_NAME, "Settings load check failed: " & Err.Description

End Sub

Public Sub M_Settings_SetFirstDayOfWeek_Impl(ByVal FirstDayOfWeek As Long)

'
'------------------------------------------------------------------------------
'                           SET FIRST DAY OF WEEK
'------------------------------------------------------------------------------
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
'   As documented on M_DatePicker.M_Settings_SetFirstDayOfWeek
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
    Const PROC_NAME            As String = "M_Settings_SetFirstDayOfWeek"

    Dim OldFirstDay            As Long                  'Previous first-day setting
    Dim SettingChanged         As Boolean               'True when the requested value differs
    Dim SettingMutated         As Boolean               'True after in-memory state is changed
    Dim SettingPersisted       As Boolean               'True after settings are saved successfully
    Dim ErrorNumber            As Long                  'Captured error number
    Dim ErrorDescription       As String                'Captured error description

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Enable controlled error handling
        On Error GoTo ErrorHandler

'------------------------------------------------------------------------------
' VALIDATE INPUT
'------------------------------------------------------------------------------
    'Reject unsupported first-day settings
        If Not M_Settings_IsValidFirstDayOfWeek(FirstDayOfWeek) Then
            Err.Raise vbObjectError + 513, PROC_NAME, _
                "FirstDayOfWeek must be vbSunday or vbMonday"
        End If

'------------------------------------------------------------------------------
' LOAD CURRENT SETTINGS
'------------------------------------------------------------------------------
    'Ensure existing settings are loaded before changing one value
        M_Settings_EnsureLoaded

'------------------------------------------------------------------------------
' CAPTURE CURRENT SETTING
'------------------------------------------------------------------------------
    'Capture the current first-day setting
        OldFirstDay = gDP_FirstDayOfWeek
    'Resolve whether the requested setting is different
        SettingChanged = (FirstDayOfWeek <> OldFirstDay)

'------------------------------------------------------------------------------
' EXIT IF UNCHANGED
'------------------------------------------------------------------------------
    'Exit when no setting change is required
        If Not SettingChanged Then Exit Sub

'------------------------------------------------------------------------------
' UPDATE IN-MEMORY SETTING
'------------------------------------------------------------------------------
    'Store the requested first-day setting
        gDP_FirstDayOfWeek = FirstDayOfWeek
    'Mark the in-memory setting as mutated
        SettingMutated = True

'------------------------------------------------------------------------------
' PERSIST SETTING
'------------------------------------------------------------------------------
    'Persist the updated settings
        M_Settings_Save
    'Mark the setting as persisted
        SettingPersisted = True

'------------------------------------------------------------------------------
' REFRESH FORM
'------------------------------------------------------------------------------
    'Refresh settings-dependent captions if the form is loaded
        M_FormBridge_RefreshSettings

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
    'Restore the previous in-memory setting when persistence failed after mutation
        If SettingMutated And Not SettingPersisted Then
            On Error Resume Next
            gDP_FirstDayOfWeek = OldFirstDay
            On Error GoTo 0
        End If
    'Raise a descriptive error to the caller
        Err.Raise ErrorNumber, PROC_NAME, _
            "First-day-of-week update failed: " & ErrorDescription

End Sub

Public Sub M_Settings_SetFirstDayOfWeekText_Impl(ByVal FirstDayOfWeekText As String)

'
'------------------------------------------------------------------------------
'                       SET FIRST DAY OF WEEK FROM TEXT
'------------------------------------------------------------------------------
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
'   As documented on M_DatePicker.M_Settings_SetFirstDayOfWeekText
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
' UPDATED
'   2026-11-21
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME         As String = "M_Settings_SetFirstDayOfWeekText"

    Dim EffectiveText       As String           'Normalized input text
    Dim ParsedValue         As Long             'Parsed first-day value

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Enable controlled error handling
        On Error GoTo ErrorHandler

'------------------------------------------------------------------------------
' NORMALIZE INPUT
'------------------------------------------------------------------------------
    'Normalize the supplied first-day text
        EffectiveText = Trim$(FirstDayOfWeekText)
    'Reject blank first-day text
        If Len(EffectiveText) = 0 Then
            Err.Raise vbObjectError + 513, PROC_NAME, _
                "FirstDayOfWeekText cannot be blank"
        End If

'------------------------------------------------------------------------------
' PARSE INPUT
'------------------------------------------------------------------------------
    'Parse the supplied first-day text
        If Not M_Settings_TryParseFirstDayOfWeek(EffectiveText, ParsedValue) Then
            Err.Raise vbObjectError + 514, PROC_NAME, _
                "FirstDayOfWeekText must resolve to vbSunday or vbMonday"
        End If

'------------------------------------------------------------------------------
' SAVE SETTING
'------------------------------------------------------------------------------
    'Save the parsed first-day setting through the canonical setter
        M_Settings_SetFirstDayOfWeek_Impl ParsedValue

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
            "First-day-of-week text update failed: " & Err.Description

End Sub

Public Sub M_Settings_SetUseLocalNames_Impl(ByVal UseLocalDayNames As Boolean)

'
'------------------------------------------------------------------------------
'                           SET USE LOCAL NAMES
'------------------------------------------------------------------------------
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
'   As documented on M_DatePicker.M_Settings_SetUseLocalNames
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
    Const PROC_NAME         As String = "M_Settings_SetUseLocalNames"

    Dim OldUseLocalNames    As Boolean          'Previous local-name setting
    Dim SettingsMutated     As Boolean          'True after in-memory setting is changed
    Dim SettingsPersisted   As Boolean          'True after settings are saved successfully
    Dim ErrorNumber         As Long             'Captured error number
    Dim ErrorDescription    As String           'Captured error description

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Enable controlled error handling
        On Error GoTo ErrorHandler

'------------------------------------------------------------------------------
' LOAD CURRENT SETTINGS
'------------------------------------------------------------------------------
    'Ensure existing settings are loaded before changing one value
        M_Settings_EnsureLoaded

'------------------------------------------------------------------------------
' EXIT IF UNCHANGED
'------------------------------------------------------------------------------
    'Exit when the requested setting is already active
        If gDP_UseLocalNames = UseLocalDayNames Then Exit Sub

'------------------------------------------------------------------------------
' CAPTURE CURRENT SETTING
'------------------------------------------------------------------------------
    'Capture the current local-name setting for rollback
        OldUseLocalNames = gDP_UseLocalNames

'------------------------------------------------------------------------------
' UPDATE IN-MEMORY SETTING
'------------------------------------------------------------------------------
    'Store the requested local-name setting
        gDP_UseLocalNames = UseLocalDayNames
    'Mark settings as mutated
        SettingsMutated = True

'------------------------------------------------------------------------------
' PERSIST SETTING
'------------------------------------------------------------------------------
    'Persist the updated settings
        M_Settings_Save
    'Mark settings as persisted
        SettingsPersisted = True

'------------------------------------------------------------------------------
' REFRESH FORM
'------------------------------------------------------------------------------
    'Refresh settings-dependent captions if the form is loaded
        M_FormBridge_RefreshSettings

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
    'Restore the previous in-memory setting if persistence failed after mutation
        If SettingsMutated And Not SettingsPersisted Then
            On Error Resume Next
            gDP_UseLocalNames = OldUseLocalNames
            On Error GoTo 0
        End If
    'Raise a descriptive error to the caller
        Err.Raise ErrorNumber, PROC_NAME, _
            "Use-local-names setting update failed: " & ErrorDescription

End Sub

Public Function M_Settings_ResolveKeyboardShortcutOnSave( _
    ByVal CurrentEnableKeyboard As Boolean, _
    ByVal ResolvedShowRightClick As Boolean, _
    ByVal ResolvedShowGridIcon As Boolean) As Boolean

'
'==============================================================================
'                 RESOLVE KEYBOARD SHORTCUT ON SETTINGS SAVE
'==============================================================================
' PURPOSE
'   Resolves the keyboard shortcut setting a settings save should persist
'
' WHY THIS EXISTS
'   The settings panel has no keyboard checkbox. The shortcut is set through
'   M_Settings_SetEnableKeyboardShortcut, and a panel save must carry the
'   current value forward untouched
'
'   At v1.2.0 the UserForm save path instead forced the value back to True
'   whenever right-click and the grid icon were both disabled, then persisted it
'   and registered Application.OnKey. A user who had deliberately disabled all
'   three built-in entry points could not keep that configuration
'
'   The equivalent block was already removed from M_Settings_SetShowRightClick
'   and M_Settings_SetShowGridIcon, which is why those setters still carry an
'   empty PROTECT MANUAL ACCESS PATH banner. The UserForm copy was missed
'
' INPUTS
'   CurrentEnableKeyboard
'       The keyboard shortcut setting as currently resolved
'
'   ResolvedShowRightClick
'       The right-click setting the save is about to persist
'
'   ResolvedShowGridIcon
'       The grid-icon setting the save is about to persist
'
' RETURNS
'   CurrentEnableKeyboard, unchanged, for every combination of the other two
'
' BEHAVIOR
'   Zero built-in entry paths is a valid configuration. The DatePicker remains
'   reachable through DP_Show, DP_Click and the Ribbon, so no combination of
'   integration settings justifies overriding an explicit user choice
'
' ERROR POLICY
'   Pure. Does not raise, read global state or mutate anything
'
' NOTES
'   The two integration arguments are accepted deliberately even though they do
'   not affect the result. They are the exact inputs the removed fallback
'   consulted, so this signature states the contract that they must never affect
'   it, and lets a regression sweep every combination
'
'   This is the seam the settings-save regression drives. It is the same code
'   the real UserForm save handler executes, not a module-level setter standing
'   in for it. It is classified internal in src/public-surface.json
'
' UPDATED
'   2026-08-25
'==============================================================================

'------------------------------------------------------------------------------
' RESOLVE
'------------------------------------------------------------------------------
    'Preserve the explicitly resolved setting exactly as the user chose it
        M_Settings_ResolveKeyboardShortcutOnSave = CurrentEnableKeyboard

End Function

Public Sub M_Settings_SetEnableKeyboardShortcut_Impl(ByVal EnableKeyboardShortcut As Boolean)

'
'------------------------------------------------------------------------------
'                       SET ENABLE KEYBOARD SHORTCUT
'------------------------------------------------------------------------------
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
'   As documented on M_DatePicker.M_Settings_SetEnableKeyboardShortcut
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

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Enable controlled error handling
        On Error GoTo ErrorHandler
    'Initialize diagnostic step
        HandlerStep = "Initialize"

'------------------------------------------------------------------------------
' LOAD CURRENT SETTINGS
'------------------------------------------------------------------------------
    'Track the current handler step
        HandlerStep = "Ensure settings loaded"
    'Ensure existing settings are loaded before changing one value
        M_Settings_EnsureLoaded

'------------------------------------------------------------------------------
' CAPTURE CURRENT SETTING
'------------------------------------------------------------------------------
    'Track the current handler step
        HandlerStep = "Capture current setting"
    'Capture the current keyboard shortcut setting
        OldEnableKeyboard = gDP_EnableKeyboardShortcut
    'Initialize the resolved keyboard shortcut setting from the requested value
        NewEnableKeyboard = EnableKeyboardShortcut

'------------------------------------------------------------------------------
' PROTECT MANUAL ACCESS PATH
'------------------------------------------------------------------------------
    'Deliberately empty. An earlier design forced the keyboard shortcut back on
    'when right-click and the grid icon were both disabled. Zero built-in entry
    'paths is a valid configuration, so the resolved value above is carried
    'forward unchanged. Do not reintroduce a fallback here: see #42
'------------------------------------------------------------------------------
' RESOLVE CHANGE FLAG
'------------------------------------------------------------------------------
    'Track the current handler step
        HandlerStep = "Resolve change flag"
    'Resolve whether the final keyboard shortcut setting changed
        SettingsChanged = (NewEnableKeyboard <> OldEnableKeyboard)

'------------------------------------------------------------------------------
' RESOLVE PROVIDER OWNERSHIP
'------------------------------------------------------------------------------
    'Track the current handler step
        HandlerStep = "Resolve provider ownership"
    'Only the copy that owns the provider lease may touch Application.OnKey (#194)
        OwnsRuntime = M_Lease_IsOwner()

'------------------------------------------------------------------------------
' SYNCHRONIZE ONLY WHEN SETTING IS UNCHANGED
'------------------------------------------------------------------------------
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

'------------------------------------------------------------------------------
' UPDATE IN-MEMORY SETTING
'------------------------------------------------------------------------------
    'Track the current handler step
        HandlerStep = "Update in-memory setting"
    'Store the resolved keyboard shortcut setting
        gDP_EnableKeyboardShortcut = NewEnableKeyboard
    'Mark settings as mutated
        SettingsMutated = True

'------------------------------------------------------------------------------
' PERSIST SETTING
'------------------------------------------------------------------------------
    'Track the current handler step
        HandlerStep = "Persist setting"
    'Persist the updated settings
        M_Settings_Save
    'Mark settings as persisted
        SettingsPersisted = True

'------------------------------------------------------------------------------
' DEFER TO THE OWNING COPY
'------------------------------------------------------------------------------
    'Leave the shared binding to the owning copy and report why. The saved value
    'is applied by that copy, at the latest when DP_Start reads it
        If Not OwnsRuntime Then
            HandlerStep = "Report setting not applied"
            M_Lease_ReportSettingNotApplied PROC_NAME
            Exit Sub
        End If

'------------------------------------------------------------------------------
' SYNCHRONIZE KEYBOARD SHORTCUT
'------------------------------------------------------------------------------
    'Track the current handler step
        HandlerStep = "Synchronize keyboard shortcut"
    'Synchronize keyboard shortcut integration with the saved setting
        M_KeyboardShortcut_Update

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
    'Restore the previous in-memory setting when persistence failed after mutation
        If SettingsMutated And Not SettingsPersisted Then
            'Suppress rollback errors
                On Error Resume Next
            'Restore the previous keyboard shortcut setting
                gDP_EnableKeyboardShortcut = OldEnableKeyboard
            'Restore normal error handling
                On Error GoTo 0
        End If
    'Raise a descriptive error to the caller
        Err.Raise ErrorNumber, _
            PROC_NAME & " | Step=" & HandlerStep, _
            "Keyboard shortcut setting update failed: " & ErrorDescription

End Sub

Public Sub M_Settings_SetUseWinAPI_Impl(ByVal UseWinAPI As Boolean)

'
'------------------------------------------------------------------------------
'                           SET USE WINAPI
'------------------------------------------------------------------------------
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
'   As documented on M_DatePicker.M_Settings_SetUseWinAPI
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

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Enable controlled error handling
        On Error GoTo ErrorHandler
    'Initialize diagnostic step
        HandlerStep = "Initialize"

'------------------------------------------------------------------------------
' LOAD CURRENT SETTINGS
'------------------------------------------------------------------------------
    'Track the current handler step
        HandlerStep = "Ensure settings loaded"
    'Ensure existing settings are loaded before changing one value
        M_Settings_EnsureLoaded

'------------------------------------------------------------------------------
' RESOLVE PLATFORM CAPABILITY
'------------------------------------------------------------------------------
    'Track the current handler step
        HandlerStep = "Resolve platform capability"
    'Resolve whether WinAPI helpers can be used on the current platform
        PlatformCanUseWinAPI = M_Platform_CanUseWinAPI

'------------------------------------------------------------------------------
' CAPTURE CURRENT SETTING
'------------------------------------------------------------------------------
    'Track the current handler step
        HandlerStep = "Capture current setting"
    'Capture the current WinAPI setting
        OldUseWinAPI = gDP_UseWinAPI

'------------------------------------------------------------------------------
' NORMALIZE REQUESTED SETTING
'------------------------------------------------------------------------------
    'Track the current handler step
        HandlerStep = "Normalize requested setting"
    'Initialize the resolved WinAPI setting from the requested value
        NewUseWinAPI = UseWinAPI
    'Force WinAPI off when the current platform does not support it
        If Not PlatformCanUseWinAPI Then NewUseWinAPI = False

'------------------------------------------------------------------------------
' EXIT IF UNCHANGED
'------------------------------------------------------------------------------
    'Track the current handler step
        HandlerStep = "Resolve change flag"
    'Resolve whether the final WinAPI setting changed
        SettingsChanged = (NewUseWinAPI <> OldUseWinAPI)
    'Exit when no setting change is required
        If Not SettingsChanged Then Exit Sub

'------------------------------------------------------------------------------
' UPDATE IN-MEMORY SETTING
'------------------------------------------------------------------------------
    'Track the current handler step
        HandlerStep = "Update in-memory setting"
    'Store the resolved WinAPI setting
        gDP_UseWinAPI = NewUseWinAPI
    'Mark settings as mutated
        SettingsMutated = True

'------------------------------------------------------------------------------
' PERSIST SETTING
'------------------------------------------------------------------------------
    'Track the current handler step
        HandlerStep = "Persist setting"
    'Persist the updated settings
        M_Settings_Save
    'Mark settings as persisted
        SettingsPersisted = True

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
    'Restore the previous in-memory setting when persistence failed after mutation
        If SettingsMutated And Not SettingsPersisted Then
            'Suppress rollback errors
                On Error Resume Next
            'Restore the previous WinAPI setting
                gDP_UseWinAPI = OldUseWinAPI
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
'------------------------------------------------------------------------------
'                       SET ALLOW OUTSIDE MONTH SELECTION
'------------------------------------------------------------------------------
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
'   As documented on M_DatePicker.M_Settings_SetAllowOutsideMonthSelection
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
    Const PROC_NAME         As String = "M_Settings_SetAllowOutsideMonthSelection"

    Dim OldAllowOutside     As Boolean      'Previous outside-month setting
    Dim SettingsMutated     As Boolean      'True after in-memory setting is changed
    Dim SettingsPersisted   As Boolean      'True after settings are saved successfully
    Dim ErrorNumber         As Long         'Captured error number
    Dim ErrorDescription    As String       'Captured error description

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Enable controlled error handling
        On Error GoTo ErrorHandler

'------------------------------------------------------------------------------
' LOAD CURRENT SETTINGS
'------------------------------------------------------------------------------
    'Ensure existing settings are loaded before changing one value
        M_Settings_EnsureLoaded

'------------------------------------------------------------------------------
' EXIT IF UNCHANGED
'------------------------------------------------------------------------------
    'Exit when the requested setting is already active
        If gDP_AllowOutsideMonthSelection = AllowOutsideMonthSelection Then Exit Sub

'------------------------------------------------------------------------------
' CAPTURE CURRENT SETTING
'------------------------------------------------------------------------------
    'Capture the current outside-month setting for rollback
        OldAllowOutside = gDP_AllowOutsideMonthSelection

'------------------------------------------------------------------------------
' UPDATE IN-MEMORY SETTING
'------------------------------------------------------------------------------
    'Store the requested outside-month setting
        gDP_AllowOutsideMonthSelection = AllowOutsideMonthSelection
    'Mark settings as mutated
        SettingsMutated = True

'------------------------------------------------------------------------------
' PERSIST SETTING
'------------------------------------------------------------------------------
    'Persist the updated settings
        M_Settings_Save
    'Mark settings as persisted
        SettingsPersisted = True

'------------------------------------------------------------------------------
' REFRESH FORM
'------------------------------------------------------------------------------
    'Refresh settings-dependent captions if the form is loaded
        M_FormBridge_RefreshSettings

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
    'Restore the previous in-memory setting if persistence failed after mutation
        If SettingsMutated And Not SettingsPersisted Then
            On Error Resume Next
            gDP_AllowOutsideMonthSelection = OldAllowOutside
            On Error GoTo 0
        End If
    'Raise a descriptive error to the caller
        Err.Raise ErrorNumber, PROC_NAME, _
            "Allow-outside-month-selection setting update failed: " & ErrorDescription

End Sub

Public Sub M_Settings_SetHighlightWeekends_Impl(ByVal HighlightWeekends As Boolean)

'
'------------------------------------------------------------------------------
'                           SET HIGHLIGHT WEEKENDS
'------------------------------------------------------------------------------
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
'   As documented on M_DatePicker.M_Settings_SetHighlightWeekends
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
    Const PROC_NAME         As String = "M_Settings_SetHighlightWeekends" 'Current procedure name

    Dim OldHighlight        As Boolean      'Previous weekend-highlight setting
    Dim SettingsMutated     As Boolean      'True after in-memory setting is changed
    Dim SettingsPersisted   As Boolean      'True after settings are saved successfully
    Dim ErrorNumber         As Long         'Captured error number
    Dim ErrorDescription    As String       'Captured error description

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Enable controlled error handling
        On Error GoTo ErrorHandler

'------------------------------------------------------------------------------
' LOAD CURRENT SETTINGS
'------------------------------------------------------------------------------
    'Ensure existing settings are loaded before changing one value
        M_Settings_EnsureLoaded

'------------------------------------------------------------------------------
' EXIT IF UNCHANGED
'------------------------------------------------------------------------------
    'Exit when the requested setting is already active
        If gDP_HighlightWeekends = HighlightWeekends Then Exit Sub

'------------------------------------------------------------------------------
' CAPTURE CURRENT SETTING
'------------------------------------------------------------------------------
    'Capture the current weekend-highlight setting for rollback
        OldHighlight = gDP_HighlightWeekends

'------------------------------------------------------------------------------
' UPDATE IN-MEMORY SETTING
'------------------------------------------------------------------------------
    'Store the requested weekend-highlight setting
        gDP_HighlightWeekends = HighlightWeekends
    'Mark settings as mutated
        SettingsMutated = True

'------------------------------------------------------------------------------
' PERSIST SETTING
'------------------------------------------------------------------------------
    'Persist the updated settings
        M_Settings_Save
    'Mark settings as persisted
        SettingsPersisted = True

'------------------------------------------------------------------------------
' SYNCHRONIZE LOADED FORM
'------------------------------------------------------------------------------
    'Delegate loaded-form synchronization to the form bridge
        M_FormBridge_RefreshSettings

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
    'Restore the previous in-memory setting if persistence failed after mutation
        If SettingsMutated And Not SettingsPersisted Then
            On Error Resume Next
            gDP_HighlightWeekends = OldHighlight
            On Error GoTo 0
        End If
    'Raise a descriptive error to the caller
        Err.Raise ErrorNumber, PROC_NAME, _
            "Weekend-highlight setting update failed: " & ErrorDescription

End Sub

Public Sub M_Settings_SetCloseAfterSelection_Impl(ByVal CloseAfterSelection As Boolean)

'
'------------------------------------------------------------------------------
'                           SET CLOSE AFTER SELECTION
'------------------------------------------------------------------------------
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
'   As documented on M_DatePicker.M_Settings_SetCloseAfterSelection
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
    Const PROC_NAME         As String = "M_Settings_SetCloseAfterSelection"

    Dim OldCloseAfter       As Boolean      'Previous close-after-selection setting
    Dim SettingsMutated     As Boolean      'True after in-memory setting is changed
    Dim SettingsPersisted   As Boolean      'True after settings are saved successfully
    Dim ErrorNumber         As Long         'Captured error number
    Dim ErrorDescription    As String       'Captured error description

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Enable controlled error handling
        On Error GoTo ErrorHandler

'------------------------------------------------------------------------------
' LOAD CURRENT SETTINGS
'------------------------------------------------------------------------------
    'Ensure existing settings are loaded before changing one value
        M_Settings_EnsureLoaded

'------------------------------------------------------------------------------
' EXIT IF UNCHANGED
'------------------------------------------------------------------------------
    'Exit when the requested setting is already active
        If gDP_CloseAfterSelection = CloseAfterSelection Then Exit Sub

'------------------------------------------------------------------------------
' CAPTURE CURRENT SETTING
'------------------------------------------------------------------------------
    'Capture the current setting for rollback
        OldCloseAfter = gDP_CloseAfterSelection

'------------------------------------------------------------------------------
' UPDATE IN-MEMORY SETTING
'------------------------------------------------------------------------------
    'Store the requested close-after-selection setting
        gDP_CloseAfterSelection = CloseAfterSelection
    'Mark settings as mutated
        SettingsMutated = True

'------------------------------------------------------------------------------
' PERSIST SETTING
'------------------------------------------------------------------------------
    'Persist the updated settings
        M_Settings_Save
    'Mark settings as persisted
        SettingsPersisted = True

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
    'Restore the previous in-memory setting if persistence failed after mutation
        If SettingsMutated And Not SettingsPersisted Then
            On Error Resume Next
            gDP_CloseAfterSelection = OldCloseAfter
            On Error GoTo 0
        End If
    'Raise a descriptive error to the caller
        Err.Raise ErrorNumber, PROC_NAME, _
            "Close-after-selection setting update failed: " & ErrorDescription

End Sub

Public Sub M_Settings_SetClockMode_Impl(ByVal ClockMode As DP_ClockMode)

'
'------------------------------------------------------------------------------
'                           SET CLOCK MODE
'------------------------------------------------------------------------------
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
'   As documented on M_DatePicker.M_Settings_SetClockMode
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
    Const PROC_NAME         As String = "M_Settings_SetClockMode"

    Dim OldClockMode        As DP_ClockMode     'Previous clock-mode setting
    Dim SettingsMutated     As Boolean          'True after in-memory setting is changed
    Dim SettingsPersisted   As Boolean          'True after settings are saved successfully
    Dim ErrorNumber         As Long             'Captured error number
    Dim ErrorDescription    As String           'Captured error description
    Dim HandlerStep         As String           'Current handler step for diagnostics

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Enable controlled error handling
        On Error GoTo ErrorHandler
    'Initialize diagnostic step
        HandlerStep = "Initialize"

'------------------------------------------------------------------------------
' VALIDATE INPUT
'------------------------------------------------------------------------------
    'Track the current handler step
        HandlerStep = "Validate clock mode"

    'Reject unsupported clock modes
        If Not M_Settings_IsValidClockMode(ClockMode) Then
            Err.Raise vbObjectError + 513, PROC_NAME, "ClockMode is unsupported"
        End If

'------------------------------------------------------------------------------
' LOAD CURRENT SETTINGS
'------------------------------------------------------------------------------
    'Track the current handler step
        HandlerStep = "Ensure settings loaded"

    'Ensure existing settings are loaded before changing one value
        M_Settings_EnsureLoaded

'------------------------------------------------------------------------------
' EXIT IF SETTING IS UNCHANGED
'------------------------------------------------------------------------------
    'Synchronize the timer and exit when the requested clock mode is already active
        If gDP_ClockMode = ClockMode Then
            M_Timer_ApplyClockMode
            Exit Sub
        End If

'------------------------------------------------------------------------------
' CAPTURE CURRENT SETTING
'------------------------------------------------------------------------------
    'Track the current handler step
        HandlerStep = "Capture current setting"

    'Capture the current clock mode for rollback
        OldClockMode = gDP_ClockMode

'------------------------------------------------------------------------------
' UPDATE IN-MEMORY SETTING
'------------------------------------------------------------------------------
    'Track the current handler step
        HandlerStep = "Update in-memory setting"

    'Store the requested clock mode
        gDP_ClockMode = ClockMode
    'Mark settings as mutated
        SettingsMutated = True

'------------------------------------------------------------------------------
' PERSIST SETTING
'------------------------------------------------------------------------------
    'Track the current handler step
        HandlerStep = "Persist setting"

    'Persist the updated settings
        M_Settings_Save
    'Mark settings as persisted
        SettingsPersisted = True

'------------------------------------------------------------------------------
' APPLY TIMER SIDE EFFECT
'------------------------------------------------------------------------------
    'Track the current handler step
        HandlerStep = "Apply clock mode"

    'Start or stop the live-clock timer according to the active mode
        M_Timer_ApplyClockMode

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
    'Restore the previous in-memory setting if persistence failed after mutation
        If SettingsMutated And Not SettingsPersisted Then
            On Error Resume Next
            gDP_ClockMode = OldClockMode
            On Error GoTo 0
        End If
    'Raise a descriptive error to the caller
        Err.Raise ErrorNumber, _
            PROC_NAME & " | Step=" & HandlerStep, _
            "Clock-mode setting update failed: " & ErrorDescription

End Sub

Public Sub M_Settings_SetSizeMode_Impl(ByVal SizeMode As DP_SizeMode)

'
'------------------------------------------------------------------------------
'                           SET SIZE MODE
'------------------------------------------------------------------------------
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
'   As documented on M_DatePicker.M_Settings_SetSizeMode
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
    Const PROC_NAME         As String = "M_Settings_SetSizeMode"

    Dim OldSizeMode         As DP_SizeMode      'Previous size-mode setting
    Dim SettingsMutated     As Boolean          'True after in-memory setting is changed
    Dim SettingsPersisted   As Boolean          'True after settings are saved successfully
    Dim ErrorNumber         As Long             'Captured error number
    Dim ErrorDescription    As String           'Captured error description
    Dim HandlerStep         As String           'Current handler step for diagnostics

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Enable controlled error handling
        On Error GoTo ErrorHandler
    'Initialize diagnostic step
        HandlerStep = "Initialize"

'------------------------------------------------------------------------------
' VALIDATE INPUT
'------------------------------------------------------------------------------
    'Track the current handler step
        HandlerStep = "Validate size mode"
    'Reject unsupported size modes
        If Not M_Settings_IsValidSizeMode(SizeMode) Then
            Err.Raise vbObjectError + 513, PROC_NAME, "SizeMode is unsupported"
        End If

'------------------------------------------------------------------------------
' LOAD CURRENT SETTINGS
'------------------------------------------------------------------------------
    'Track the current handler step
        HandlerStep = "Ensure settings loaded"
    'Ensure existing settings are loaded before changing one value
        M_Settings_EnsureLoaded

'------------------------------------------------------------------------------
' EXIT IF SETTING IS UNCHANGED
'------------------------------------------------------------------------------
    'Exit when the requested size mode is already active
        If gDP_SizeMode = SizeMode Then Exit Sub

'------------------------------------------------------------------------------
' CAPTURE CURRENT SETTING
'------------------------------------------------------------------------------
    'Track the current handler step
        HandlerStep = "Capture current setting"
    'Capture the current size mode for rollback
        OldSizeMode = gDP_SizeMode

'------------------------------------------------------------------------------
' UPDATE IN-MEMORY SETTING
'------------------------------------------------------------------------------
    'Track the current handler step
        HandlerStep = "Update in-memory setting"
    'Store the requested size mode
        gDP_SizeMode = SizeMode
    'Mark settings as mutated
        SettingsMutated = True

'------------------------------------------------------------------------------
' PERSIST SETTING
'------------------------------------------------------------------------------
    'Track the current handler step
        HandlerStep = "Persist setting"
    'Persist the updated settings
        M_Settings_Save
    'Mark settings as persisted
        SettingsPersisted = True

'------------------------------------------------------------------------------
' SYNCHRONIZE LOADED FORM
'------------------------------------------------------------------------------
    'Track the current handler step
        HandlerStep = "Synchronize loaded DatePicker form"
    'Delegate loaded-form synchronization to the form bridge
        M_FormBridge_RefreshSettings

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
    'Restore the previous in-memory setting if persistence failed after mutation
        If SettingsMutated And Not SettingsPersisted Then
            On Error Resume Next
            gDP_SizeMode = OldSizeMode
            On Error GoTo 0
        End If
    'Raise a descriptive error to the caller
        Err.Raise ErrorNumber, _
            PROC_NAME & " | Step=" & HandlerStep, _
            "Size-mode setting update failed: " & ErrorDescription

End Sub

Public Sub M_Settings_SetHolidayCallback_Impl(ByVal HolidayCallbackName As String)

'
'------------------------------------------------------------------------------
'                           SET HOLIDAY CALLBACK
'------------------------------------------------------------------------------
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
'   As documented on M_DatePicker.M_Settings_SetHolidayCallback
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
    Const PROC_NAME             As String = "M_Settings_SetHolidayCallback"

    Dim NewCallbackName         As String       'Normalized requested callback name
    Dim OldCallbackName         As String       'Previous callback name
    Dim SettingsMutated         As Boolean      'True after in-memory setting is changed
    Dim SettingsPersisted       As Boolean      'True after settings are saved successfully
    Dim ErrorNumber             As Long         'Captured error number
    Dim ErrorDescription        As String       'Captured error description
    Dim HandlerStep             As String       'Current handler step for diagnostics

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Enable controlled error handling
        On Error GoTo ErrorHandler

    'Initialize diagnostic step
        HandlerStep = "Initialize"

'------------------------------------------------------------------------------
' NORMALIZE INPUT
'------------------------------------------------------------------------------
    'Track the current handler step
        HandlerStep = "Normalize callback name"

    'Normalize the supplied callback name
        NewCallbackName = VBA.Trim$(HolidayCallbackName)

'------------------------------------------------------------------------------
' LOAD CURRENT SETTINGS
'------------------------------------------------------------------------------
    'Track the current handler step
        HandlerStep = "Ensure settings loaded"

    'Ensure existing settings are loaded before changing one value
        M_Settings_EnsureLoaded

'------------------------------------------------------------------------------
' EXIT IF SETTING IS UNCHANGED
'------------------------------------------------------------------------------
    'Exit when the requested callback name is already active
        If VBA.StrComp(gDP_HolidayCallbackName, NewCallbackName, vbBinaryCompare) = 0 Then Exit Sub

'------------------------------------------------------------------------------
' CAPTURE CURRENT SETTING
'------------------------------------------------------------------------------
    'Track the current handler step
        HandlerStep = "Capture current setting"

    'Capture the current callback name for rollback
        OldCallbackName = gDP_HolidayCallbackName

'------------------------------------------------------------------------------
' UPDATE IN-MEMORY SETTING
'------------------------------------------------------------------------------
    'Track the current handler step
        HandlerStep = "Update in-memory setting"

    'Store the normalized callback name
        gDP_HolidayCallbackName = NewCallbackName
    'Mark settings as mutated
        SettingsMutated = True

'------------------------------------------------------------------------------
' PERSIST SETTING
'------------------------------------------------------------------------------
    'Track the current handler step
        HandlerStep = "Persist setting"

    'Persist the updated settings
        M_Settings_Save
    'Mark settings as persisted
        SettingsPersisted = True

'------------------------------------------------------------------------------
' REFRESH LOADED FORM
'------------------------------------------------------------------------------
    'Track the current handler step
        HandlerStep = "Refresh loaded DatePicker form"

    'Refresh settings-dependent DatePicker state when the form is loaded
        M_FormBridge_RefreshSettings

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
    'Restore the previous in-memory setting if persistence failed after mutation
        If SettingsMutated And Not SettingsPersisted Then
            'Suppress rollback errors
                On Error Resume Next
            'Restore the previous callback name
                gDP_HolidayCallbackName = OldCallbackName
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
'------------------------------------------------------------------------------
'                           SET SHOW RIGHT-CLICK
'------------------------------------------------------------------------------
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
'   As documented on M_DatePicker.M_Settings_SetShowRightClick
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

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Enable controlled error handling
        On Error GoTo ErrorHandler

    'Initialize diagnostic step
        HandlerStep = "Initialize"

'------------------------------------------------------------------------------
' LOAD CURRENT SETTINGS
'------------------------------------------------------------------------------
    'Track the current handler step
        HandlerStep = "Ensure settings loaded"

    'Ensure existing settings are loaded before changing one value
        M_Settings_EnsureLoaded

'------------------------------------------------------------------------------
' CAPTURE CURRENT SETTINGS
'------------------------------------------------------------------------------
    'Track the current handler step
        HandlerStep = "Capture current settings"

    'Capture the current right-click menu setting
        OldShowRightClick = gDP_ShowRightClick
    'Capture the current keyboard shortcut setting
        OldEnableKeyboard = gDP_EnableKeyboardShortcut
    'Initialize the resolved keyboard shortcut setting
        NewEnableKeyboard = gDP_EnableKeyboardShortcut

'------------------------------------------------------------------------------
' PROTECT MANUAL ACCESS PATH
'------------------------------------------------------------------------------
    'Deliberately empty. An earlier design forced the keyboard shortcut back on
    'when right-click and the grid icon were both disabled. Zero built-in entry
    'paths is a valid configuration, so the resolved value above is carried
    'forward unchanged. Do not reintroduce a fallback here: see #42
'------------------------------------------------------------------------------
' RESOLVE CHANGE FLAGS
'------------------------------------------------------------------------------
    'Track the current handler step
        HandlerStep = "Resolve change flags"

    'Resolve whether the right-click menu setting changed
        RightClickChanged = (ShowRightClick <> OldShowRightClick)
    'Resolve whether the keyboard shortcut setting changed
        KeyboardChanged = (NewEnableKeyboard <> OldEnableKeyboard)

'------------------------------------------------------------------------------
' RESOLVE PROVIDER OWNERSHIP
'------------------------------------------------------------------------------
    'Track the current handler step
        HandlerStep = "Resolve provider ownership"

    'Only the copy that owns the provider lease may touch the shared menus (#194)
        OwnsRuntime = M_Lease_IsOwner()

'------------------------------------------------------------------------------
' SYNCHRONIZE ONLY WHEN SETTINGS ARE UNCHANGED
'------------------------------------------------------------------------------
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

'------------------------------------------------------------------------------
' UPDATE IN-MEMORY SETTINGS
'------------------------------------------------------------------------------
    'Track the current handler step
        HandlerStep = "Update in-memory settings"

    'Store the requested right-click menu setting
        gDP_ShowRightClick = ShowRightClick
    'Store the resolved keyboard shortcut setting
        gDP_EnableKeyboardShortcut = NewEnableKeyboard
    'Mark settings as mutated
        SettingsMutated = True

'------------------------------------------------------------------------------
' PERSIST SETTINGS
'------------------------------------------------------------------------------
    'Track the current handler step
        HandlerStep = "Persist settings"

    'Persist the updated settings
        M_Settings_Save
    'Mark settings as persisted
        SettingsPersisted = True

'------------------------------------------------------------------------------
' DEFER TO THE OWNING COPY
'------------------------------------------------------------------------------
    'Leave the shared menus and binding to the owning copy and report why. The
    'saved value is applied by that copy, at the latest when DP_Start reads it
        If Not OwnsRuntime Then
            HandlerStep = "Report setting not applied"
            M_Lease_ReportSettingNotApplied PROC_NAME
            Exit Sub
        End If

'------------------------------------------------------------------------------
' SYNCHRONIZE RIGHT-CLICK MENU
'------------------------------------------------------------------------------
    'Track the current handler step
        HandlerStep = "Synchronize right-click menu"

    'Synchronize right-click menus with the saved setting
        M_ContextMenu_Update

'------------------------------------------------------------------------------
' SYNCHRONIZE KEYBOARD SHORTCUT
'------------------------------------------------------------------------------
    'Track the current handler step
        HandlerStep = "Synchronize keyboard shortcut"

    'Synchronize keyboard shortcut integration only when the fallback changed
        If KeyboardChanged Then
            M_KeyboardShortcut_Update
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
    'Capture the original error number
        ErrorNumber = Err.Number
    'Capture the original error description
        ErrorDescription = Err.Description
    'Restore previous in-memory settings when persistence failed after mutation
        If SettingsMutated And Not SettingsPersisted Then
            'Suppress rollback errors
                On Error Resume Next
            'Restore the previous right-click menu setting
                gDP_ShowRightClick = OldShowRightClick
            'Restore the previous keyboard shortcut setting
                gDP_EnableKeyboardShortcut = OldEnableKeyboard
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
'------------------------------------------------------------------------------
'                           SET SHOW GRID ICON
'------------------------------------------------------------------------------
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
'   As documented on M_DatePicker.M_Settings_SetShowGridIcon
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

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Enable controlled error handling
        On Error GoTo ErrorHandler

    'Initialize diagnostic step
        HandlerStep = "Initialize"

'------------------------------------------------------------------------------
' LOAD CURRENT SETTINGS
'------------------------------------------------------------------------------
    'Track the current handler step
        HandlerStep = "Ensure settings loaded"

    'Ensure existing settings are loaded before changing one value
        M_Settings_EnsureLoaded

'------------------------------------------------------------------------------
' CAPTURE CURRENT SETTINGS
'------------------------------------------------------------------------------
    'Track the current handler step
        HandlerStep = "Capture current settings"

    'Capture the current in-grid icon setting
        OldShowGridIcon = gDP_ShowGridIcon
    'Capture the current keyboard shortcut setting
        OldEnableKeyboard = gDP_EnableKeyboardShortcut
    'Initialize the resolved keyboard shortcut setting
        NewEnableKeyboard = gDP_EnableKeyboardShortcut

'------------------------------------------------------------------------------
' PROTECT MANUAL ACCESS PATH
'------------------------------------------------------------------------------
    'Deliberately empty. An earlier design forced the keyboard shortcut back on
    'when right-click and the grid icon were both disabled. Zero built-in entry
    'paths is a valid configuration, so the resolved value above is carried
    'forward unchanged. Do not reintroduce a fallback here: see #42
'------------------------------------------------------------------------------
' RESOLVE CHANGE FLAGS
'------------------------------------------------------------------------------
    'Track the current handler step
        HandlerStep = "Resolve change flags"

    'Resolve whether the in-grid icon setting changed
        GridIconChanged = (ShowGridIcon <> OldShowGridIcon)
    'Resolve whether the keyboard shortcut setting changed
        KeyboardChanged = (NewEnableKeyboard <> OldEnableKeyboard)

'------------------------------------------------------------------------------
' RESOLVE PROVIDER OWNERSHIP
'------------------------------------------------------------------------------
    'Track the current handler step
        HandlerStep = "Resolve provider ownership"

    'Only the copy that owns the provider lease may touch the grid icons (#194)
        OwnsRuntime = M_Lease_IsOwner()

'------------------------------------------------------------------------------
' CLEAN UP ONLY WHEN SETTINGS ARE UNCHANGED
'------------------------------------------------------------------------------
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

'------------------------------------------------------------------------------
' UPDATE IN-MEMORY SETTINGS
'------------------------------------------------------------------------------
    'Track the current handler step
        HandlerStep = "Update in-memory settings"

    'Store the requested in-grid icon setting
        gDP_ShowGridIcon = ShowGridIcon
    'Store the resolved keyboard shortcut setting
        gDP_EnableKeyboardShortcut = NewEnableKeyboard
    'Mark settings as mutated
        SettingsMutated = True

'------------------------------------------------------------------------------
' PERSIST SETTINGS
'------------------------------------------------------------------------------
    'Track the current handler step
        HandlerStep = "Persist settings"
    'Persist the updated settings
        M_Settings_Save
    'Mark settings as persisted
        SettingsPersisted = True

'------------------------------------------------------------------------------
' DEFER TO THE OWNING COPY
'------------------------------------------------------------------------------
    'Leave the grid icons and binding to the owning copy and report why. The
    'saved value is applied by that copy, at the latest when DP_Start reads it
        If Not OwnsRuntime Then
            HandlerStep = "Report setting not applied"
            M_Lease_ReportSettingNotApplied PROC_NAME
            Exit Sub
        End If

'------------------------------------------------------------------------------
' SYNCHRONIZE KEYBOARD SHORTCUT
'------------------------------------------------------------------------------
    'Track the current handler step
        HandlerStep = "Synchronize keyboard shortcut"
    'Synchronize keyboard shortcut integration only when the fallback changed
        If KeyboardChanged Then M_KeyboardShortcut_Update

'------------------------------------------------------------------------------
' REMOVE STALE GRID ICON
'------------------------------------------------------------------------------
    'Track the current handler step
        HandlerStep = "Remove stale grid icon"
    'Remove any stale in-grid icon when the feature is disabled
        If Not gDP_ShowGridIcon Then M_GridIcon_Remove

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
    'Restore previous in-memory settings when persistence failed after mutation
        If SettingsMutated And Not SettingsPersisted Then
            'Suppress rollback errors
                On Error Resume Next
            'Restore the previous in-grid icon setting
                gDP_ShowGridIcon = OldShowGridIcon
            'Restore the previous keyboard shortcut setting
                gDP_EnableKeyboardShortcut = OldEnableKeyboard
            'Restore normal error handling
                On Error GoTo 0
        End If
    'Raise a descriptive error to the caller
        Err.Raise ErrorNumber, _
            PROC_NAME & " | Step=" & HandlerStep, _
            "In-grid icon setting update failed: " & ErrorDescription

End Sub

Public Function M_Settings_GetFirstDayOfWeek_Impl() As Long

'
'------------------------------------------------------------------------------
'                           GET FIRST DAY OF WEEK
'------------------------------------------------------------------------------
' PURPOSE
'   Implements the supported entry point M_DatePicker.M_Settings_GetFirstDayOfWeek
'
' WHY THIS EXISTS
'   The facade keeps the supported name and signature; the implementation
'   lives in this private module so internal code never calls the facade
'
' INPUTS
'   As documented on M_DatePicker.M_Settings_GetFirstDayOfWeek
'
' RETURNS
'   As documented on M_DatePicker.M_Settings_GetFirstDayOfWeek
'
' BEHAVIOR
'   As documented on M_DatePicker.M_Settings_GetFirstDayOfWeek
'
' ERROR POLICY
'   As documented on M_DatePicker.M_Settings_GetFirstDayOfWeek. PROC_NAME keeps the supported name, so the
'   error source a caller sees is unchanged
'
' DEPENDENCIES
'   M_Settings_EnsureLoaded
'   M_Settings_IsValidFirstDayOfWeek
'   gDP_FirstDayOfWeek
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
    Const PROC_NAME            As String = "M_Settings_GetFirstDayOfWeek"

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Enable controlled error handling
        On Error GoTo ErrorHandler

'------------------------------------------------------------------------------
' LOAD SETTINGS
'------------------------------------------------------------------------------
    'Ensure settings are loaded before reading the current value
        M_Settings_EnsureLoaded

'------------------------------------------------------------------------------
' VALIDATE SETTING
'------------------------------------------------------------------------------
    'Reject unsupported first-day settings
        If Not M_Settings_IsValidFirstDayOfWeek(gDP_FirstDayOfWeek) Then
            Err.Raise vbObjectError + 513, PROC_NAME, _
                "gDP_FirstDayOfWeek must be vbSunday or vbMonday"
        End If

'------------------------------------------------------------------------------
' RETURN SETTING
'------------------------------------------------------------------------------
    'Return the current first-day setting
        M_Settings_GetFirstDayOfWeek_Impl = gDP_FirstDayOfWeek

'------------------------------------------------------------------------------
' EXIT PROCEDURE
'------------------------------------------------------------------------------
    'Exit before the error handler
        Exit Function

'------------------------------------------------------------------------------
' ERROR HANDLER
'------------------------------------------------------------------------------
ErrorHandler:
    'Raise a descriptive error to the caller
        Err.Raise Err.Number, PROC_NAME, _
            "First-day-of-week setting retrieval failed: " & Err.Description

End Function

Public Function M_Settings_GetUseLocalNames_Impl() As Boolean

'
'------------------------------------------------------------------------------
'                           GET USE LOCAL NAMES
'------------------------------------------------------------------------------
' PURPOSE
'   Implements the supported entry point M_DatePicker.M_Settings_GetUseLocalNames
'
' WHY THIS EXISTS
'   The facade keeps the supported name and signature; the implementation
'   lives in this private module so internal code never calls the facade
'
' INPUTS
'   As documented on M_DatePicker.M_Settings_GetUseLocalNames
'
' RETURNS
'   As documented on M_DatePicker.M_Settings_GetUseLocalNames
'
' BEHAVIOR
'   As documented on M_DatePicker.M_Settings_GetUseLocalNames
'
' ERROR POLICY
'   As documented on M_DatePicker.M_Settings_GetUseLocalNames. PROC_NAME keeps the supported name, so the
'   error source a caller sees is unchanged
'
' DEPENDENCIES
'   M_Settings_EnsureLoaded
'   gDP_UseLocalNames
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
    Const PROC_NAME            As String = "M_Settings_GetUseLocalNames"

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Enable controlled error handling
        On Error GoTo ErrorHandler

'------------------------------------------------------------------------------
' LOAD SETTINGS
'------------------------------------------------------------------------------
    'Ensure settings are loaded before reading the current value
        M_Settings_EnsureLoaded

'------------------------------------------------------------------------------
' RETURN SETTING
'------------------------------------------------------------------------------
    'Return the current local-name setting
        M_Settings_GetUseLocalNames_Impl = gDP_UseLocalNames

'------------------------------------------------------------------------------
' EXIT PROCEDURE
'------------------------------------------------------------------------------
    'Exit before the error handler
        Exit Function

'------------------------------------------------------------------------------
' ERROR HANDLER
'------------------------------------------------------------------------------
ErrorHandler:
    'Raise a descriptive error to the caller
        Err.Raise Err.Number, PROC_NAME, _
            "Use-local-day-names setting retrieval failed: " & Err.Description

End Function

Public Function M_Settings_GetAllowOutsideMonthSelection_Impl() As Boolean

'
'------------------------------------------------------------------------------
'                   GET ALLOW OUTSIDE MONTH SELECTION
'------------------------------------------------------------------------------
' PURPOSE
'   Implements the supported entry point M_DatePicker.M_Settings_GetAllowOutsideMonthSelection
'
' WHY THIS EXISTS
'   The facade keeps the supported name and signature; the implementation
'   lives in this private module so internal code never calls the facade
'
' INPUTS
'   As documented on M_DatePicker.M_Settings_GetAllowOutsideMonthSelection
'
' RETURNS
'   As documented on M_DatePicker.M_Settings_GetAllowOutsideMonthSelection
'
' BEHAVIOR
'   As documented on M_DatePicker.M_Settings_GetAllowOutsideMonthSelection
'
' ERROR POLICY
'   As documented on M_DatePicker.M_Settings_GetAllowOutsideMonthSelection. PROC_NAME keeps the supported name, so the
'   error source a caller sees is unchanged
'
' DEPENDENCIES
'   M_Settings_EnsureLoaded
'   gDP_AllowOutsideMonthSelection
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
    Const PROC_NAME     As String = "M_Settings_GetAllowOutsideMonthSelection"

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Enable controlled error handling
        On Error GoTo ErrorHandler

'------------------------------------------------------------------------------
' LOAD SETTINGS
'------------------------------------------------------------------------------
    'Ensure settings are loaded before reading the current value
        M_Settings_EnsureLoaded

'------------------------------------------------------------------------------
' RETURN SETTING
'------------------------------------------------------------------------------
    'Return the current outside-month selection setting
        M_Settings_GetAllowOutsideMonthSelection_Impl = gDP_AllowOutsideMonthSelection

'------------------------------------------------------------------------------
' EXIT PROCEDURE
'------------------------------------------------------------------------------
    'Exit before the error handler
        Exit Function

'------------------------------------------------------------------------------
' ERROR HANDLER
'------------------------------------------------------------------------------
ErrorHandler:
    'Raise a descriptive error to the caller
        Err.Raise Err.Number, PROC_NAME, _
            "Outside-month selection setting retrieval failed: " & Err.Description

End Function

Public Function M_Settings_GetFirstDayOfWeekText_Impl() As String

'
'------------------------------------------------------------------------------
'                       GET FIRST DAY OF WEEK TEXT
'------------------------------------------------------------------------------
' PURPOSE
'   Implements the supported entry point M_DatePicker.M_Settings_GetFirstDayOfWeekText
'
' WHY THIS EXISTS
'   The facade keeps the supported name and signature; the implementation
'   lives in this private module so internal code never calls the facade
'
' INPUTS
'   As documented on M_DatePicker.M_Settings_GetFirstDayOfWeekText
'
' RETURNS
'   As documented on M_DatePicker.M_Settings_GetFirstDayOfWeekText
'
' BEHAVIOR
'   As documented on M_DatePicker.M_Settings_GetFirstDayOfWeekText
'
' ERROR POLICY
'   As documented on M_DatePicker.M_Settings_GetFirstDayOfWeekText. PROC_NAME keeps the supported name, so the
'   error source a caller sees is unchanged
'
' DEPENDENCIES
'   M_Settings_EnsureLoaded
'   M_Settings_IsValidFirstDayOfWeek
'   M_Settings_FirstDayOfWeekToText
'   gDP_FirstDayOfWeek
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
    Const PROC_NAME            As String = "M_Settings_GetFirstDayOfWeekText"

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Enable controlled error handling
        On Error GoTo ErrorHandler

'------------------------------------------------------------------------------
' LOAD SETTINGS
'------------------------------------------------------------------------------
    'Ensure settings are loaded before reading the current value
        M_Settings_EnsureLoaded

'------------------------------------------------------------------------------
' VALIDATE SETTING
'------------------------------------------------------------------------------
    'Reject unsupported first-day settings
        If Not M_Settings_IsValidFirstDayOfWeek(gDP_FirstDayOfWeek) Then
            Err.Raise vbObjectError + 513, PROC_NAME, _
                "gDP_FirstDayOfWeek must be vbSunday or vbMonday"
        End If

'------------------------------------------------------------------------------
' RETURN SETTING
'------------------------------------------------------------------------------
    'Return the current first-day setting as text
        M_Settings_GetFirstDayOfWeekText_Impl = _
            M_Settings_FirstDayOfWeekToText(gDP_FirstDayOfWeek)

'------------------------------------------------------------------------------
' EXIT PROCEDURE
'------------------------------------------------------------------------------
    'Exit before the error handler
        Exit Function

'------------------------------------------------------------------------------
' ERROR HANDLER
'------------------------------------------------------------------------------
ErrorHandler:
    'Raise a descriptive error to the caller
        Err.Raise Err.Number, PROC_NAME, _
            "First-day-of-week text retrieval failed: " & Err.Description

End Function

Public Function M_Settings_GetShowRightClick_Impl() As Boolean

'
'------------------------------------------------------------------------------
'                           GET SHOW RIGHT-CLICK
'------------------------------------------------------------------------------
' PURPOSE
'   Implements the supported entry point M_DatePicker.M_Settings_GetShowRightClick
'
' WHY THIS EXISTS
'   The facade keeps the supported name and signature; the implementation
'   lives in this private module so internal code never calls the facade
'
' INPUTS
'   As documented on M_DatePicker.M_Settings_GetShowRightClick
'
' RETURNS
'   As documented on M_DatePicker.M_Settings_GetShowRightClick
'
' BEHAVIOR
'   As documented on M_DatePicker.M_Settings_GetShowRightClick
'
' ERROR POLICY
'   As documented on M_DatePicker.M_Settings_GetShowRightClick. PROC_NAME keeps the supported name, so the
'   error source a caller sees is unchanged
'
' DEPENDENCIES
'   M_Settings_EnsureLoaded
'   gDP_ShowRightClick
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
    Const PROC_NAME         As String = "M_Settings_GetShowRightClick"

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Enable controlled error handling
        On Error GoTo ErrorHandler

'------------------------------------------------------------------------------
' LOAD SETTINGS
'------------------------------------------------------------------------------
    'Ensure settings are loaded before reading the current value
        M_Settings_EnsureLoaded

'------------------------------------------------------------------------------
' RETURN SETTING
'------------------------------------------------------------------------------
    'Return the current right-click menu setting
        M_Settings_GetShowRightClick_Impl = gDP_ShowRightClick

'------------------------------------------------------------------------------
' EXIT PROCEDURE
'------------------------------------------------------------------------------
    'Exit before the error handler
        Exit Function

'------------------------------------------------------------------------------
' ERROR HANDLER
'------------------------------------------------------------------------------
ErrorHandler:
    'Raise a descriptive error to the caller
        Err.Raise Err.Number, PROC_NAME, _
            "Right-click menu setting retrieval failed: " & Err.Description

End Function

Public Function M_Settings_GetShowGridIcon_Impl() As Boolean

'
'------------------------------------------------------------------------------
'                           GET SHOW GRID ICON
'------------------------------------------------------------------------------
' PURPOSE
'   Implements the supported entry point M_DatePicker.M_Settings_GetShowGridIcon
'
' WHY THIS EXISTS
'   The facade keeps the supported name and signature; the implementation
'   lives in this private module so internal code never calls the facade
'
' INPUTS
'   As documented on M_DatePicker.M_Settings_GetShowGridIcon
'
' RETURNS
'   As documented on M_DatePicker.M_Settings_GetShowGridIcon
'
' BEHAVIOR
'   As documented on M_DatePicker.M_Settings_GetShowGridIcon
'
' ERROR POLICY
'   As documented on M_DatePicker.M_Settings_GetShowGridIcon. PROC_NAME keeps the supported name, so the
'   error source a caller sees is unchanged
'
' DEPENDENCIES
'   M_Settings_EnsureLoaded
'   gDP_ShowGridIcon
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
    Const PROC_NAME         As String = "M_Settings_GetShowGridIcon"

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Enable controlled error handling
        On Error GoTo ErrorHandler

'------------------------------------------------------------------------------
' LOAD SETTINGS
'------------------------------------------------------------------------------
    'Ensure settings are loaded before reading the current value
        M_Settings_EnsureLoaded

'------------------------------------------------------------------------------
' RETURN SETTING
'------------------------------------------------------------------------------
    'Return the current in-grid icon setting
        M_Settings_GetShowGridIcon_Impl = gDP_ShowGridIcon

'------------------------------------------------------------------------------
' EXIT PROCEDURE
'------------------------------------------------------------------------------
    'Exit before the error handler
        Exit Function

'------------------------------------------------------------------------------
' ERROR HANDLER
'------------------------------------------------------------------------------
ErrorHandler:
    'Raise a descriptive error to the caller
        Err.Raise Err.Number, PROC_NAME, _
            "In-grid icon setting retrieval failed: " & Err.Description

End Function

Public Function M_Settings_GetEnableKeyboardShortcut_Impl() As Boolean

'
'------------------------------------------------------------------------------
'                       GET ENABLE KEYBOARD SHORTCUT
'------------------------------------------------------------------------------
' PURPOSE
'   Implements the supported entry point M_DatePicker.M_Settings_GetEnableKeyboardShortcut
'
' WHY THIS EXISTS
'   The facade keeps the supported name and signature; the implementation
'   lives in this private module so internal code never calls the facade
'
' INPUTS
'   As documented on M_DatePicker.M_Settings_GetEnableKeyboardShortcut
'
' RETURNS
'   As documented on M_DatePicker.M_Settings_GetEnableKeyboardShortcut
'
' BEHAVIOR
'   As documented on M_DatePicker.M_Settings_GetEnableKeyboardShortcut
'
' ERROR POLICY
'   As documented on M_DatePicker.M_Settings_GetEnableKeyboardShortcut. PROC_NAME keeps the supported name, so the
'   error source a caller sees is unchanged
'
' DEPENDENCIES
'   M_Settings_EnsureLoaded
'   gDP_EnableKeyboardShortcut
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
    Const PROC_NAME         As String = "M_Settings_GetEnableKeyboardShortcut"

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Enable controlled error handling
        On Error GoTo ErrorHandler

'------------------------------------------------------------------------------
' LOAD SETTINGS
'------------------------------------------------------------------------------
    'Ensure settings are loaded before reading the current value
        M_Settings_EnsureLoaded

'------------------------------------------------------------------------------
' RETURN SETTING
'------------------------------------------------------------------------------
    'Return the current keyboard shortcut setting
        M_Settings_GetEnableKeyboardShortcut_Impl = gDP_EnableKeyboardShortcut

'------------------------------------------------------------------------------
' EXIT PROCEDURE
'------------------------------------------------------------------------------
    'Exit before the error handler
        Exit Function

'------------------------------------------------------------------------------
' ERROR HANDLER
'------------------------------------------------------------------------------
ErrorHandler:
    'Raise a descriptive error to the caller
        Err.Raise Err.Number, PROC_NAME, _
            "Keyboard shortcut setting retrieval failed: " & Err.Description

End Function

Public Function M_Settings_GetUseWinAPI_Impl() As Boolean

'
'------------------------------------------------------------------------------
'                           GET USE WINAPI
'------------------------------------------------------------------------------
' PURPOSE
'   Implements the supported entry point M_DatePicker.M_Settings_GetUseWinAPI
'
' WHY THIS EXISTS
'   The facade keeps the supported name and signature; the implementation
'   lives in this private module so internal code never calls the facade
'
' INPUTS
'   As documented on M_DatePicker.M_Settings_GetUseWinAPI
'
' RETURNS
'   As documented on M_DatePicker.M_Settings_GetUseWinAPI
'
' BEHAVIOR
'   As documented on M_DatePicker.M_Settings_GetUseWinAPI
'
' ERROR POLICY
'   As documented on M_DatePicker.M_Settings_GetUseWinAPI. PROC_NAME keeps the supported name, so the
'   error source a caller sees is unchanged
'
' DEPENDENCIES
'   M_Settings_EnsureLoaded
'   gDP_UseWinAPI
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
    Const PROC_NAME         As String = "M_Settings_GetUseWinAPI"

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Enable controlled error handling
        On Error GoTo ErrorHandler

'------------------------------------------------------------------------------
' LOAD SETTINGS
'------------------------------------------------------------------------------
    'Ensure settings are loaded before reading the current value
        M_Settings_EnsureLoaded

'------------------------------------------------------------------------------
' RETURN SETTING
'------------------------------------------------------------------------------
    'Return the current WinAPI setting
        M_Settings_GetUseWinAPI_Impl = gDP_UseWinAPI

'------------------------------------------------------------------------------
' EXIT PROCEDURE
'------------------------------------------------------------------------------
    'Exit before the error handler
        Exit Function

'------------------------------------------------------------------------------
' ERROR HANDLER
'------------------------------------------------------------------------------
ErrorHandler:
    'Raise a descriptive error to the caller
        Err.Raise Err.Number, PROC_NAME, _
            "WinAPI setting retrieval failed: " & Err.Description

End Function

Public Function M_Settings_GetClockMode_Impl() As DP_ClockMode

'
'------------------------------------------------------------------------------
'                           GET CLOCK MODE
'------------------------------------------------------------------------------
' PURPOSE
'   Implements the supported entry point M_DatePicker.M_Settings_GetClockMode
'
' WHY THIS EXISTS
'   The facade keeps the supported name and signature; the implementation
'   lives in this private module so internal code never calls the facade
'
' INPUTS
'   As documented on M_DatePicker.M_Settings_GetClockMode
'
' RETURNS
'   As documented on M_DatePicker.M_Settings_GetClockMode
'
' BEHAVIOR
'   As documented on M_DatePicker.M_Settings_GetClockMode
'
' ERROR POLICY
'   As documented on M_DatePicker.M_Settings_GetClockMode. PROC_NAME keeps the supported name, so the
'   error source a caller sees is unchanged
'
' DEPENDENCIES
'   M_Settings_EnsureLoaded
'   M_Settings_IsValidClockMode
'   gDP_ClockMode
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
    Const PROC_NAME     As String = "M_Settings_GetClockMode"

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Enable controlled error handling
        On Error GoTo ErrorHandler

'------------------------------------------------------------------------------
' LOAD SETTINGS
'------------------------------------------------------------------------------
    'Ensure settings are loaded before reading the current value
        M_Settings_EnsureLoaded

'------------------------------------------------------------------------------
' VALIDATE SETTING
'------------------------------------------------------------------------------
    'Reject unsupported clock modes
        If Not M_Settings_IsValidClockMode(gDP_ClockMode) Then
            Err.Raise vbObjectError + 513, PROC_NAME, "gDP_ClockMode is unsupported"
        End If

'------------------------------------------------------------------------------
' RETURN SETTING
'------------------------------------------------------------------------------
    'Return the current clock-mode setting
        M_Settings_GetClockMode_Impl = gDP_ClockMode

'------------------------------------------------------------------------------
' EXIT PROCEDURE
'------------------------------------------------------------------------------
    'Exit before the error handler
        Exit Function

'------------------------------------------------------------------------------
' ERROR HANDLER
'------------------------------------------------------------------------------
ErrorHandler:
    'Raise a descriptive error to the caller
        Err.Raise Err.Number, PROC_NAME, _
            "Clock-mode setting retrieval failed: " & Err.Description

End Function

Public Function M_Settings_GetSizeMode_Impl() As DP_SizeMode

'
'------------------------------------------------------------------------------
'                           GET SIZE MODE
'------------------------------------------------------------------------------
' PURPOSE
'   Implements the supported entry point M_DatePicker.M_Settings_GetSizeMode
'
' WHY THIS EXISTS
'   The facade keeps the supported name and signature; the implementation
'   lives in this private module so internal code never calls the facade
'
' INPUTS
'   As documented on M_DatePicker.M_Settings_GetSizeMode
'
' RETURNS
'   As documented on M_DatePicker.M_Settings_GetSizeMode
'
' BEHAVIOR
'   As documented on M_DatePicker.M_Settings_GetSizeMode
'
' ERROR POLICY
'   As documented on M_DatePicker.M_Settings_GetSizeMode. PROC_NAME keeps the supported name, so the
'   error source a caller sees is unchanged
'
' DEPENDENCIES
'   M_Settings_EnsureLoaded
'   M_Settings_IsValidSizeMode
'   gDP_SizeMode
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
    Const PROC_NAME         As String = "M_Settings_GetSizeMode"

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Enable controlled error handling
        On Error GoTo ErrorHandler

'------------------------------------------------------------------------------
' LOAD SETTINGS
'------------------------------------------------------------------------------
    'Ensure settings are loaded before reading the current value
        M_Settings_EnsureLoaded

'------------------------------------------------------------------------------
' VALIDATE SETTING
'------------------------------------------------------------------------------
    'Reject unsupported size modes
        If Not M_Settings_IsValidSizeMode(gDP_SizeMode) Then
            Err.Raise vbObjectError + 513, PROC_NAME, "gDP_SizeMode is unsupported"
        End If

'------------------------------------------------------------------------------
' RETURN SETTING
'------------------------------------------------------------------------------
    'Return the current size-mode setting
        M_Settings_GetSizeMode_Impl = gDP_SizeMode

'------------------------------------------------------------------------------
' EXIT PROCEDURE
'------------------------------------------------------------------------------
    'Exit before the error handler
        Exit Function

'------------------------------------------------------------------------------
' ERROR HANDLER
'------------------------------------------------------------------------------
ErrorHandler:
    'Raise a descriptive error to the caller
        Err.Raise Err.Number, PROC_NAME, _
            "Size-mode setting retrieval failed: " & Err.Description

End Function

Public Function M_Settings_GetHighlightWeekends_Impl() As Boolean

'
'------------------------------------------------------------------------------
'                           GET HIGHLIGHT WEEKENDS
'------------------------------------------------------------------------------
' PURPOSE
'   Implements the supported entry point M_DatePicker.M_Settings_GetHighlightWeekends
'
' WHY THIS EXISTS
'   The facade keeps the supported name and signature; the implementation
'   lives in this private module so internal code never calls the facade
'
' INPUTS
'   As documented on M_DatePicker.M_Settings_GetHighlightWeekends
'
' RETURNS
'   As documented on M_DatePicker.M_Settings_GetHighlightWeekends
'
' BEHAVIOR
'   As documented on M_DatePicker.M_Settings_GetHighlightWeekends
'
' ERROR POLICY
'   As documented on M_DatePicker.M_Settings_GetHighlightWeekends. PROC_NAME keeps the supported name, so the
'   error source a caller sees is unchanged
'
' DEPENDENCIES
'   M_Settings_EnsureLoaded
'   gDP_HighlightWeekends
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
    Const PROC_NAME     As String = "M_Settings_GetHighlightWeekends"

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Enable controlled error handling
        On Error GoTo ErrorHandler

'------------------------------------------------------------------------------
' LOAD SETTINGS
'------------------------------------------------------------------------------
    'Ensure settings are loaded before reading the current value
        M_Settings_EnsureLoaded

'------------------------------------------------------------------------------
' RETURN SETTING
'------------------------------------------------------------------------------
    'Return the current weekend-highlight setting
        M_Settings_GetHighlightWeekends_Impl = gDP_HighlightWeekends

'------------------------------------------------------------------------------
' EXIT PROCEDURE
'------------------------------------------------------------------------------
    'Exit before the error handler
        Exit Function

'------------------------------------------------------------------------------
' ERROR HANDLER
'------------------------------------------------------------------------------
ErrorHandler:
    'Raise a descriptive error to the caller
        Err.Raise Err.Number, PROC_NAME, _
            "Weekend-highlight setting retrieval failed: " & Err.Description

End Function

Public Function M_Settings_GetCloseAfterSelection_Impl() As Boolean

'
'------------------------------------------------------------------------------
'                         GET CLOSE AFTER SELECTION
'------------------------------------------------------------------------------
' PURPOSE
'   Implements the supported entry point M_DatePicker.M_Settings_GetCloseAfterSelection
'
' WHY THIS EXISTS
'   The facade keeps the supported name and signature; the implementation
'   lives in this private module so internal code never calls the facade
'
' INPUTS
'   As documented on M_DatePicker.M_Settings_GetCloseAfterSelection
'
' RETURNS
'   As documented on M_DatePicker.M_Settings_GetCloseAfterSelection
'
' BEHAVIOR
'   As documented on M_DatePicker.M_Settings_GetCloseAfterSelection
'
' ERROR POLICY
'   As documented on M_DatePicker.M_Settings_GetCloseAfterSelection. PROC_NAME keeps the supported name, so the
'   error source a caller sees is unchanged
'
' DEPENDENCIES
'   M_Settings_EnsureLoaded
'   gDP_CloseAfterSelection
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
    Const PROC_NAME     As String = "M_Settings_GetCloseAfterSelection"

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Enable controlled error handling
        On Error GoTo ErrorHandler

'------------------------------------------------------------------------------
' LOAD SETTINGS
'------------------------------------------------------------------------------
    'Ensure settings are loaded before reading the current value
        M_Settings_EnsureLoaded

'------------------------------------------------------------------------------
' RETURN SETTING
'------------------------------------------------------------------------------
    'Return the current close-after-selection setting
        M_Settings_GetCloseAfterSelection_Impl = gDP_CloseAfterSelection

'------------------------------------------------------------------------------
' EXIT PROCEDURE
'------------------------------------------------------------------------------
    'Exit before the error handler
        Exit Function

'------------------------------------------------------------------------------
' ERROR HANDLER
'------------------------------------------------------------------------------
ErrorHandler:
    'Raise a descriptive error to the caller
        Err.Raise Err.Number, PROC_NAME, _
            "Close-after-selection setting retrieval failed: " & Err.Description

End Function

Public Function M_Settings_GetHolidayCallback_Impl() As String

'
'------------------------------------------------------------------------------
'                           GET HOLIDAY CALLBACK
'------------------------------------------------------------------------------
' PURPOSE
'   Implements the supported entry point M_DatePicker.M_Settings_GetHolidayCallback
'
' WHY THIS EXISTS
'   The facade keeps the supported name and signature; the implementation
'   lives in this private module so internal code never calls the facade
'
' INPUTS
'   As documented on M_DatePicker.M_Settings_GetHolidayCallback
'
' RETURNS
'   As documented on M_DatePicker.M_Settings_GetHolidayCallback
'
' BEHAVIOR
'   As documented on M_DatePicker.M_Settings_GetHolidayCallback
'
' ERROR POLICY
'   As documented on M_DatePicker.M_Settings_GetHolidayCallback. PROC_NAME keeps the supported name, so the
'   error source a caller sees is unchanged
'
' DEPENDENCIES
'   M_Settings_EnsureLoaded
'   gDP_HolidayCallbackName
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
    Const PROC_NAME     As String = "M_Settings_GetHolidayCallback"

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Enable controlled error handling
        On Error GoTo ErrorHandler

'------------------------------------------------------------------------------
' LOAD SETTINGS
'------------------------------------------------------------------------------
    'Ensure settings are loaded before reading the current value
        M_Settings_EnsureLoaded

'------------------------------------------------------------------------------
' RETURN SETTING
'------------------------------------------------------------------------------
    'Return the current holiday-callback setting
        M_Settings_GetHolidayCallback_Impl = VBA.Trim$(gDP_HolidayCallbackName)

'------------------------------------------------------------------------------
' EXIT PROCEDURE
'------------------------------------------------------------------------------
    'Exit before the error handler
        Exit Function

'------------------------------------------------------------------------------
' ERROR HANDLER
'------------------------------------------------------------------------------
ErrorHandler:
    'Raise a descriptive error to the caller
        Err.Raise Err.Number, PROC_NAME, _
            "Holiday-callback setting retrieval failed: " & Err.Description

End Function

Public Function M_Settings_FirstDayOfWeekToText(ByVal FirstDayOfWeek As Long) As String

'
'------------------------------------------------------------------------------
'                       CONVERT FIRST DAY OF WEEK TO TEXT
'------------------------------------------------------------------------------
' PURPOSE
'   Converts a supported DatePicker first-day-of-week value to stable text
'
' WHY THIS EXISTS
'   Settings sheets, diagnostics, demos, and public accessors may need a stable
'   textual representation of the first-day setting without relying on numeric
'   VBA weekday constants
'
' INPUTS
'   FirstDayOfWeek
'     First-day-of-week value to convert
'
' RETURNS
'   "vbSunday" when FirstDayOfWeek is vbSunday
'
'   "vbMonday" when FirstDayOfWeek is vbMonday
'
' BEHAVIOR
'   Maps supported first-day values to their canonical text representation
'
' ERROR POLICY
'   Raises a descriptive runtime error if FirstDayOfWeek is unsupported
'
' DEPENDENCIES
'   VBA weekday constants
'
' NOTES
'   This is a pure conversion helper
'
'   This routine does not load settings, save settings, read the registry, or
'   mutate DatePicker state
'
'   Returned values are intentionally aligned with
'   M_Settings_TryParseFirstDayOfWeek
'
' UPDATED
'   2026-05-03
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME         As String = "M_Settings_FirstDayOfWeekToText"

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Enable controlled error handling
        On Error GoTo ErrorHandler

'------------------------------------------------------------------------------
' RETURN TEXT VALUE
'------------------------------------------------------------------------------
    'Return the canonical text value for supported first-day settings
        Select Case FirstDayOfWeek
            Case vbSunday
                M_Settings_FirstDayOfWeekToText = "vbSunday"
            Case vbMonday
                M_Settings_FirstDayOfWeekToText = "vbMonday"
            Case Else
                Err.Raise vbObjectError + 513, PROC_NAME, _
                    "FirstDayOfWeek must be vbSunday or vbMonday"
        End Select

'------------------------------------------------------------------------------
' EXIT PROCEDURE
'------------------------------------------------------------------------------
    'Exit before the error handler
        Exit Function

'------------------------------------------------------------------------------
' ERROR HANDLER
'------------------------------------------------------------------------------
ErrorHandler:
    'Raise a descriptive error to the caller
        Err.Raise Err.Number, PROC_NAME, _
            "First-day-of-week text conversion failed: " & Err.Description

End Function

Public Function M_Settings_IsValidFirstDayOfWeek(ByVal FirstDayOfWeek As Long) As Boolean

'
'------------------------------------------------------------------------------
'                       VALIDATE FIRST DAY OF WEEK
'------------------------------------------------------------------------------
' PURPOSE
'   Returns whether a supplied first-day-of-week value is supported by the
'   DatePicker
'
' WHY THIS EXISTS
'   The DatePicker intentionally supports only two first-day policies:
'     - Sunday-start calendars
'     - Monday-start calendars
'
'   Centralizing the validation keeps settings loading, saving, parsing, and
'   public setter routines aligned to the same policy
'
' INPUTS
'   FirstDayOfWeek
'     First-day-of-week value to validate
'
' RETURNS
'   True when FirstDayOfWeek is vbSunday or vbMonday
'
'   False for all other values
'
' BEHAVIOR
'   Compares the supplied value against the supported VBA weekday constants
'
' ERROR POLICY
'   Does not raise errors
'
'   Unsupported values return False so callers can decide whether to default,
'   reject, or raise a higher-level error
'
' DEPENDENCIES
'   VBA weekday constants
'
' NOTES
'   This is a pure validation helper
'
'   This routine does not load settings, save settings, read the registry, or
'   mutate DatePicker state
'
' UPDATED
'   2026-05-03
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' RETURN VALIDATION RESULT
'------------------------------------------------------------------------------
    'Return whether the first-day value is supported
        Select Case FirstDayOfWeek
            Case vbSunday, vbMonday
                M_Settings_IsValidFirstDayOfWeek = True
            Case Else
                M_Settings_IsValidFirstDayOfWeek = False
        End Select

End Function

Private Function M_Settings_IsValidClockMode(ByVal ClockMode As Long) As Boolean

'
'------------------------------------------------------------------------------
'                           VALIDATE CLOCK MODE
'------------------------------------------------------------------------------
' PURPOSE
'   Returns whether a supplied DatePicker clock mode is supported
'
' WHY THIS EXISTS
'   The DatePicker supports a controlled set of footer-clock behaviors:
'     - static time caption
'     - live time caption
'
'   Centralizing the validation keeps settings loading, saving, parsing, and
'   public setter routines aligned to the same clock-mode policy
'
' INPUTS
'   ClockMode
'     Clock-mode value to validate
'
' RETURNS
'   True when ClockMode is DP_ClockMode_Static or DP_ClockMode_Live
'
'   False for all other values
'
' BEHAVIOR
'   Compares the supplied value against the supported DatePicker clock-mode
'   constants
'
' ERROR POLICY
'   Does not raise errors
'
'   Unsupported values return False so callers can decide whether to default,
'   reject, or raise a higher-level error
'
' DEPENDENCIES
'   DP_ClockMode_Static
'   DP_ClockMode_Live
'
' NOTES
'   This is a pure validation helper
'
'   This routine does not load settings, save settings, read the registry, start
'   timers, stop timers, or mutate DatePicker state
'
' UPDATED
'   2026-05-03
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' RETURN VALIDATION RESULT
'------------------------------------------------------------------------------
    'Return whether the clock mode is supported
        Select Case ClockMode
            Case DP_ClockMode_Static, DP_ClockMode_Live
                M_Settings_IsValidClockMode = True
            Case Else
                M_Settings_IsValidClockMode = False
        End Select

End Function

Private Function M_Settings_IsValidSizeMode(ByVal SizeMode As Long) As Boolean

'
'------------------------------------------------------------------------------
'                           VALIDATE SIZE MODE
'------------------------------------------------------------------------------
' PURPOSE
'   Returns whether a supplied DatePicker size mode is supported
'
' WHY THIS EXISTS
'   The DatePicker supports a controlled set of layout modes:
'     - normal layout
'     - compact layout
'
'   Centralizing the validation keeps settings loading, saving, parsing, and
'   public setter routines aligned to the same size-mode policy
'
' INPUTS
'   SizeMode
'     Size-mode value to validate
'
' RETURNS
'   True when SizeMode is DP_SizeMode_Normal or DP_SizeMode_Compact
'
'   False for all other values
'
' BEHAVIOR
'   Compares the supplied value against the supported DatePicker size-mode
'   constants
'
' ERROR POLICY
'   Does not raise errors
'
'   Unsupported values return False so callers can decide whether to default,
'   reject, or raise a higher-level error
'
' DEPENDENCIES
'   DP_SizeMode_Normal
'   DP_SizeMode_Compact
'
' NOTES
'   This is a pure validation helper
'
'   This routine does not load settings, save settings, read the registry,
'   resize the form, rebuild controls, or mutate DatePicker state
'
' UPDATED
'   2026-05-03
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' RETURN VALIDATION RESULT
'------------------------------------------------------------------------------
    'Return whether the size mode is supported
        Select Case SizeMode
            Case DP_SizeMode_Normal, DP_SizeMode_Compact
                M_Settings_IsValidSizeMode = True
            Case Else
                M_Settings_IsValidSizeMode = False
        End Select

End Function

Private Function M_Settings_TryParseBoolean( _
    ByVal RawValue As String, _
    ByRef ParsedValue As Boolean) As Boolean

'
'------------------------------------------------------------------------------
'                           TRY PARSE BOOLEAN SETTING
'------------------------------------------------------------------------------
' PURPOSE
'   Attempts to parse a persisted Boolean DatePicker setting value
'
' WHY THIS EXISTS
'   Persisted registry values are strings and must be normalized before being
'   trusted as Boolean settings
'
'   A dedicated parser keeps settings load logic clean, defensive, and aligned
'   to one common interpretation of stored Boolean values
'
' INPUTS
'   RawValue
'     Raw string value read from persisted settings
'
'   ParsedValue
'     Output Boolean value populated when parsing succeeds
'
' RETURNS
'   True when RawValue is recognized as a supported Boolean representation
'
'   False when RawValue is blank, unsupported, or cannot be parsed safely
'
' BEHAVIOR
'   Normalizes RawValue, recognizes canonical persisted values and common
'   textual Boolean forms, assigns ParsedValue deterministically, and returns the
'   parse result
'
' ERROR POLICY
'   Does not raise errors
'
'   Any unexpected parsing failure returns False and resets ParsedValue to False
'
' DEPENDENCIES
'   None
'
' NOTES
'   This is a pure parsing helper
'
'   This routine does not load settings, save settings, read the registry, or
'   mutate DatePicker state
'
'   Canonical persisted Boolean values should remain 1 and 0
'
' UPDATED
'   2026-05-03
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim NormalizedValue     As String   'Normalized setting value

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Enable fail-safe parsing
        On Error GoTo ParseFail
    'Initialize the parsed value to a deterministic failure state
        ParsedValue = False
    'Initialize the function result to parsing failure
        M_Settings_TryParseBoolean = False

'------------------------------------------------------------------------------
' NORMALIZE INPUT
'------------------------------------------------------------------------------
    'Normalize the raw setting value
        NormalizedValue = VBA.UCase$(VBA.Trim$(RawValue))
    'Return False for blank values
        If VBA.LenB(NormalizedValue) = 0 Then Exit Function

'------------------------------------------------------------------------------
' PARSE BOOLEAN VALUE
'------------------------------------------------------------------------------
    'Parse the normalized Boolean value
        Select Case NormalizedValue
            Case "1", "-1", "TRUE", "T", "YES", "Y", "ON"
                'Store the parsed Boolean value
                    ParsedValue = True
                'Return successful parsing
                    M_Settings_TryParseBoolean = True

            Case "0", "FALSE", "F", "NO", "N", "OFF"
                'Store the parsed Boolean value
                    ParsedValue = False
                'Return successful parsing
                    M_Settings_TryParseBoolean = True

            Case Else
                'Reset the parsed value to a deterministic failure state
                    ParsedValue = False
                'Return parsing failure
                    M_Settings_TryParseBoolean = False
        End Select

'------------------------------------------------------------------------------
' EXIT PROCEDURE
'------------------------------------------------------------------------------
    'Exit before the fail-safe handler
        Exit Function

'------------------------------------------------------------------------------
' PARSE FAIL
'------------------------------------------------------------------------------
ParseFail:
    'Suppress secondary cleanup errors
        On Error Resume Next
    'Reset the parsed value to a deterministic failure state
        ParsedValue = False
    'Return parsing failure
        M_Settings_TryParseBoolean = False
    'Clear the parsing error
        Err.Clear
    'Restore normal error handling
        On Error GoTo 0

End Function

Private Function M_Settings_TryParseFirstDayOfWeek( _
    ByVal RawValue As String, _
    ByRef ParsedValue As Long) As Boolean

'
'------------------------------------------------------------------------------
'                       TRY PARSE FIRST DAY OF WEEK SETTING
'------------------------------------------------------------------------------
' PURPOSE
'   Attempts to parse a persisted first-day-of-week DatePicker setting value
'
' WHY THIS EXISTS
'   Persisted registry values are strings and must be normalized before being
'   trusted as DatePicker settings
'
'   A dedicated parser keeps settings load logic clean, defensive, and aligned
'   to one common interpretation of supported first-day values
'
' INPUTS
'   RawValue
'     Raw string value read from persisted settings
'
'   ParsedValue
'     Output first-day-of-week value populated when parsing succeeds
'
' RETURNS
'   True when RawValue resolves to vbSunday or vbMonday
'   False when RawValue is blank, unsupported, or cannot be parsed safely
'
' BEHAVIOR
'   Normalizes RawValue, recognizes canonical persisted values, VBA-style
'   constant names, English weekday names, assigns ParsedValue deterministically,
'   and returns the parse result
'
' ERROR POLICY
'   Does not raise errors
'   Any unexpected parsing failure returns False and resets ParsedValue to zero
'
' DEPENDENCIES
'   VBA weekday constants
'
' NOTES
'   This is a pure parsing helper
'
'   This routine does not load settings, save settings, read the registry, or
'   mutate DatePicker state
'
'   Canonical persisted first-day values should remain 1 and 2
'
' UPDATED
'   2026-05-03
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim NormalizedValue     As String   'Normalized first-day setting value

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Enable fail-safe parsing
        On Error GoTo ParseFail
    'Initialize the parsed value to a deterministic failure state
        ParsedValue = 0
    'Initialize the function result to parsing failure
        M_Settings_TryParseFirstDayOfWeek = False

'------------------------------------------------------------------------------
' NORMALIZE INPUT
'------------------------------------------------------------------------------
    'Normalize the raw first-day value
        NormalizedValue = VBA.UCase$(VBA.Trim$(RawValue))
    'Return False for blank values
        If VBA.LenB(NormalizedValue) = 0 Then Exit Function

'------------------------------------------------------------------------------
' PARSE FIRST-DAY VALUE
'------------------------------------------------------------------------------
    'Parse the normalized first-day value
        Select Case NormalizedValue
            Case "1", "VBSUNDAY", "SUNDAY", "SUN"
                'Store the parsed first-day value
                    ParsedValue = vbSunday
                'Return successful parsing
                    M_Settings_TryParseFirstDayOfWeek = True

            Case "2", "VBMONDAY", "MONDAY", "MON"
                'Store the parsed first-day value
                    ParsedValue = vbMonday
                'Return successful parsing
                    M_Settings_TryParseFirstDayOfWeek = True

            Case Else
                'Reset the parsed value to a deterministic failure state
                    ParsedValue = 0
                'Return parsing failure
                    M_Settings_TryParseFirstDayOfWeek = False
        End Select

'------------------------------------------------------------------------------
' EXIT PROCEDURE
'------------------------------------------------------------------------------
    'Exit before the fail-safe handler
        Exit Function

'------------------------------------------------------------------------------
' PARSE FAIL
'------------------------------------------------------------------------------
ParseFail:
    'Suppress secondary cleanup errors
        On Error Resume Next
    'Reset the parsed value to a deterministic failure state
        ParsedValue = 0
    'Return parsing failure
        M_Settings_TryParseFirstDayOfWeek = False
    'Clear the parsing error
        Err.Clear
    'Restore normal error handling
        On Error GoTo 0

End Function

Private Function M_Settings_TryParseLong( _
    ByVal RawValue As String, _
    ByRef ParsedValue As Long) As Boolean

'
'------------------------------------------------------------------------------
'                           TRY PARSE LONG SETTING
'------------------------------------------------------------------------------
' PURPOSE
'   Attempts to parse a persisted Long DatePicker setting value
'
' WHY THIS EXISTS
'   Persisted registry values are strings and must be normalized before being
'   trusted as numeric DatePicker settings
'
'   A dedicated strict parser avoids accepting ambiguous numeric formats such as
'   decimals, currency values, scientific notation, hexadecimal notation, or
'   locale-dependent numeric strings
'
' INPUTS
'   RawValue
'     Raw string value read from persisted settings
'
'   ParsedValue
'     Output Long value populated when parsing succeeds
'
' RETURNS
'   True when RawValue is a strict base-10 integer inside the VBA Long range
'
'   False when RawValue is blank, unsupported, out of range, or cannot be parsed
'   safely
'
' BEHAVIOR
'   Trims RawValue, accepts an optional leading sign, rejects non-digit content,
'   validates the Long range while parsing, assigns ParsedValue deterministically,
'   and returns the parse result
'
' ERROR POLICY
'   Does not raise errors
'
'   Any unexpected parsing failure returns False and resets ParsedValue to zero
'
' DEPENDENCIES
'   None
'
' NOTES
'   This is a pure parsing helper
'
'   This routine does not load settings, save settings, read the registry, or
'   mutate DatePicker state
'
'   This routine intentionally does not use IsNumeric because IsNumeric accepts
'   formats that are not appropriate for persisted integer settings
'
' UPDATED
'   2026-05-03
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const LONG_MAX_VALUE         As Double = 2147483647#    'Maximum VBA Long value
    Const LONG_MIN_ABS_VALUE     As Double = 2147483648#    'Absolute minimum VBA Long value

    Dim NormalizedValue          As String                  'Trimmed raw numeric value
    Dim NumericText              As String                  'Numeric portion without sign
    Dim FirstCharacter           As String                  'First character of the normalized value
    Dim CurrentCharacter         As String                  'Current parsed digit
    Dim CharacterIndex           As Long                    'Character loop index
    Dim SignMultiplier           As Long                    'Parsed sign multiplier
    Dim AccumulatedValue         As Double                  'Accumulated absolute numeric value
    Dim SignedValue              As Double                  'Signed numeric value before Long conversion

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Enable fail-safe parsing
        On Error GoTo ParseFail
    'Initialize the parsed value to a deterministic failure state
        ParsedValue = 0
    'Initialize the function result to parsing failure
        M_Settings_TryParseLong = False

'------------------------------------------------------------------------------
' NORMALIZE INPUT
'------------------------------------------------------------------------------
    'Normalize the raw numeric value
        NormalizedValue = VBA.Trim$(RawValue)
    'Return False for blank values
        If VBA.LenB(NormalizedValue) = 0 Then
            Exit Function
        End If

'------------------------------------------------------------------------------
' RESOLVE SIGN
'------------------------------------------------------------------------------
    'Initialize the sign multiplier
        SignMultiplier = 1
    'Read the first character
        FirstCharacter = VBA.Left$(NormalizedValue, 1)
    'Handle an explicit positive sign
        If FirstCharacter = "+" Then
            NumericText = VBA.Mid$(NormalizedValue, 2)
    'Handle an explicit negative sign
        ElseIf FirstCharacter = "-" Then
            SignMultiplier = -1
            NumericText = VBA.Mid$(NormalizedValue, 2)
    'Use the full value when no explicit sign is supplied
        Else
            NumericText = NormalizedValue
        End If
    'Return False when only a sign was supplied
        If VBA.LenB(NumericText) = 0 Then Exit Function

'------------------------------------------------------------------------------
' VALIDATE DIGITS
'------------------------------------------------------------------------------
    'Reject any non-digit character
        If NumericText Like "*[!0-9]*" Then Exit Function

'------------------------------------------------------------------------------
' PARSE NUMERIC VALUE
'------------------------------------------------------------------------------
    'Loop through the numeric characters
        For CharacterIndex = 1 To VBA.Len(NumericText)
            'Read the current digit
                CurrentCharacter = VBA.Mid$(NumericText, CharacterIndex, 1)
            'Accumulate the absolute numeric value
                AccumulatedValue = (AccumulatedValue * 10#) + VBA.CDbl(CurrentCharacter)
            'Reject positive values outside the Long range
                If SignMultiplier = 1 Then
                    If AccumulatedValue > LONG_MAX_VALUE Then Exit Function
                End If
            'Reject negative values outside the Long range
                If SignMultiplier = -1 Then
                    If AccumulatedValue > LONG_MIN_ABS_VALUE Then Exit Function
                End If
        Next CharacterIndex

'------------------------------------------------------------------------------
' CONVERT TO LONG
'------------------------------------------------------------------------------
    'Apply the parsed sign
        SignedValue = AccumulatedValue * SignMultiplier
    'Store the parsed Long value
        ParsedValue = VBA.CLng(SignedValue)
    'Return successful parsing
        M_Settings_TryParseLong = True

'------------------------------------------------------------------------------
' EXIT PROCEDURE
'------------------------------------------------------------------------------
    'Exit before the fail-safe handler
        Exit Function

'------------------------------------------------------------------------------
' PARSE FAIL
'------------------------------------------------------------------------------
ParseFail:
    'Suppress secondary cleanup errors
        On Error Resume Next
    'Reset the parsed value to a deterministic failure state
        ParsedValue = 0
    'Return parsing failure
        M_Settings_TryParseLong = False
    'Clear the parsing error
        Err.Clear
    'Restore normal error handling
        On Error GoTo 0

End Function

Private Function M_Settings_BooleanToStorageValue(ByVal Value As Boolean) As String

'
'------------------------------------------------------------------------------
'                       CONVERT BOOLEAN TO STORAGE VALUE
'------------------------------------------------------------------------------
' PURPOSE
'   Converts a Boolean DatePicker setting to its canonical persisted string value
'
' WHY THIS EXISTS
'   VBA represents True internally as -1, but persisted settings should use a
'   stable and language-independent representation
'
'   Saving Boolean settings as 1 / 0 keeps registry values compact, predictable,
'   and aligned with M_Settings_TryParseBoolean
'
' INPUTS
'   Value
'     Boolean value to convert
'
' RETURNS
'   "1" when Value is True
'
'   "0" when Value is False
'
' BEHAVIOR
'   Maps the supplied Boolean value to the DatePicker canonical storage format
'
' ERROR POLICY
'   Does not raise errors
'
' DEPENDENCIES
'   None
'
' NOTES
'   This is a pure conversion helper
'
'   This routine does not load settings, save settings, read the registry, or
'   mutate DatePicker state
'
'   Do not replace this with CStr(Value) or CStr(CLng(Value)), because VBA would
'   persist True as "True" or "-1" instead of the canonical "1"
'
' UPDATED
'   2026-05-03
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' RETURN STORAGE VALUE
'------------------------------------------------------------------------------
    'Return the canonical storage value for True
        If Value Then
            M_Settings_BooleanToStorageValue = "1"
    'Return the canonical storage value for False
        Else
            M_Settings_BooleanToStorageValue = "0"
        End If

End Function


'
'------------------------------------------------------------------------------
'
'                            COMPATIBILITY WRAPPERS
'
'------------------------------------------------------------------------------
'

Public Sub M_Settings_UseLocalNames_Impl(ByVal UseLocalDayNames As Boolean)

'
'------------------------------------------------------------------------------
'                           SETTINGS USE LOCAL NAMES
'------------------------------------------------------------------------------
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
'   As documented on M_DatePicker.M_Settings_UseLocalNames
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
' UPDATED
'   2026-11-21
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DELEGATE SETTING UPDATE
'------------------------------------------------------------------------------
    'Delegate to the preferred setting routine
        M_Settings_SetUseLocalNames_Impl UseLocalDayNames

End Sub
