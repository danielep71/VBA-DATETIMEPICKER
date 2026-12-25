Attribute VB_Name = "M_DP_Shared"

Option Explicit
Option Private Module

'
'-------------------------------------------------------------------------------
' MODULE: M_DP_Shared
'-------------------------------------------------------------------------------
' PURPOSE
'   Holds the constants and the dependency-free services that several
'   DatePicker modules share
'
' WHY THIS EXISTS
'   A constant or helper that many modules need must live in a module that
'   needs none of them, or the modules depend on each other in a circle. The
'   year range and theme colors lived in M_DP_Core next to the Ribbon
'   callbacks, the form name and the loaded-form lookup in M_DP_FormBridge,
'   and the platform check in M_DP_Window. Each placement closed a cycle
'   between standard modules (#24)
'
' INPUTS
'   None at module level
'
' RETURNS
'   Nothing at module level
'
' BEHAVIOR
'   Provides:
'     - DP_MIN_YEAR, DP_MAX_YEAR, DP_KEYBOARD_SHORTCUT_TEXT, DP_FORM_NAME and
'       the DP_THEME_COLOR_* constants
'     - M_Platform_CanUseWinAPI, the platform capability check
'     - M_FormBridge_GetLoadedForm, the loaded-form lookup
'
' ERROR POLICY
'   Each procedure documents its own policy
'
' DEPENDENCIES
'   VBA.UserForms
'
' NOTES
'   This module calls no other module of the project. tools/check_module_deps.py
'   keeps the standard modules free of dependency cycles
'
'   Option Private Module keeps every member out of other VBA projects and out
'   of the macro dialog
'
' UPDATED
'   2026-12-06
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' PUBLIC CONSTANTS
'-------------------------------------------------------------------------------
    Public Const DP_MIN_YEAR                       As Long = 100                         'Minimum supported DatePicker year
    Public Const DP_MAX_YEAR                       As Long = 9999                        'Maximum supported DatePicker year

    Public Const DP_KEYBOARD_SHORTCUT_TEXT         As String = "Ctrl + Shift + D"        'Displayed keyboard shortcut
    Public Const DP_FORM_NAME                      As String = "UF_DatePicker"           'DatePicker UserForm name

'-------------------------------------------------------------------------------
' PUBLIC THEME CONSTANTS
'-------------------------------------------------------------------------------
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


'
'-------------------------------------------------------------------------------
'
'                                SHARED SERVICES
'
'-------------------------------------------------------------------------------
'

Public Function M_Platform_CanUseWinAPI() As Boolean

'
'-------------------------------------------------------------------------------
'                            PLATFORM CAN USE WINAPI
'-------------------------------------------------------------------------------
' PURPOSE
'   Returns whether the current platform can use Windows API calls
'
' WHY THIS EXISTS
'   Settings normalization and platform-safe startup logic need to know whether
'   WinAPI calls are technically available before applying user configuration
'
' INPUTS
'   None
'
' RETURNS
'   True when the project is running on Windows
'   False when the project is running on Mac
'
' BEHAVIOR
'   Uses conditional compilation to return a platform-safe Boolean without
'   calling any native API
'
' ERROR POLICY
'   Does not raise errors directly
'
' DEPENDENCIES
'   VBA conditional compilation constant Mac
'
' NOTES
'   This routine answers platform capability only
'
'   It deliberately does not inspect gDP_UseWinAPI
'
'   Runtime policy belongs in M_DP_Window.M_Platform_ShouldUseWinAPI
'
'   It lives in M_DP_Shared so the settings and the window services can both
'   use it without depending on each other (#24)
'
' Author: Daniele Penza
' Updated: 2026-05-06
'-------------------------------------------------------------------------------

#If Mac Then
    'Return False when running on Mac
        M_Platform_CanUseWinAPI = False
#Else
    'Return True when running on Windows
        M_Platform_CanUseWinAPI = True
#End If

End Function

Public Function M_FormBridge_GetLoadedForm(ByVal UserFormName As String) As Object

'
'-------------------------------------------------------------------------------
'                          FORM BRIDGE GET LOADED FORM
'-------------------------------------------------------------------------------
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
'   Public so the timer, the picker, the runtime and the form bridge share one
'   lookup; Option Private Module keeps it inside the project (#57)
'
'   It lives in M_DP_Shared so the timer can find the loaded picker without
'   depending on the form bridge, which drives the timer. The name keeps its
'   historical M_FormBridge_ prefix so no caller changes (#24)
'
' Author: Daniele Penza
' Updated: 2026-11-21
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME            As String = "M_DP_Shared.M_FormBridge_GetLoadedForm"

    Dim LoadedForm             As Object       'Loaded UserForm instance
    Dim HiddenMatch            As Object       'First hidden matching UserForm
    Dim NormalizedFormName     As String       'Trimmed requested form name
    Dim FormTypeName           As String       'Loaded form class name
    Dim FormRuntimeName        As String       'Loaded form runtime name

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
    'Set the safe default
        Set M_FormBridge_GetLoadedForm = Nothing
    'Enable safe-default lookup handling
        On Error GoTo ErrorHandler
    'Normalize the requested form name
        NormalizedFormName = VBA.Trim$(UserFormName)

'-------------------------------------------------------------------------------
' VALIDATE INPUT
'-------------------------------------------------------------------------------
    'Exit when no form name was supplied
        If VBA.Len(NormalizedFormName) = 0 Then GoTo ExitProcedure

'-------------------------------------------------------------------------------
' SCAN LOADED FORMS
'-------------------------------------------------------------------------------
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
            On Error GoTo ErrorHandler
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

'-------------------------------------------------------------------------------
' RETURN HIDDEN FALLBACK
'-------------------------------------------------------------------------------
    'Return the first hidden match when no visible match was found
        If Not HiddenMatch Is Nothing Then
            Set M_FormBridge_GetLoadedForm = HiddenMatch
        End If

'-------------------------------------------------------------------------------
' EXIT PROCEDURE
'-------------------------------------------------------------------------------
ExitProcedure:
    'Restore normal error handling
        On Error GoTo 0
    'Exit before the error handler
        Exit Function

'-------------------------------------------------------------------------------
' ERROR HANDLER
'-------------------------------------------------------------------------------
ErrorHandler:
    'Return the safe default
        Set M_FormBridge_GetLoadedForm = Nothing
    'Restore normal error handling
        On Error GoTo 0

End Function
