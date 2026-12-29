Attribute VB_Name = "M_DP_Window"

Option Explicit
Option Private Module

'
'-------------------------------------------------------------------------------
' MODULE: M_DP_Window
'-------------------------------------------------------------------------------
' PURPOSE
'   Owns the production Windows API declarations and the native window
'   operations of the picker form
'
' WHY THIS EXISTS
'   Native declarations and their 32-bit, 64-bit and Mac variants are the
'   riskiest code in the project. One owner keeps them in a single place
'   and keeps them out of the settings and write-back code (#56)
'
' INPUTS
'   None at module level
'
' RETURNS
'   Nothing at module level
'
' BEHAVIOR
'   Provides:
'     - the platform policy M_Platform_ShouldUseWinAPI, which combines the
'       M_DP_Shared.M_Platform_CanUseWinAPI capability with the setting
'     - borderless styling as one transaction: M_Window_RemoveTitleBar
'     - native drag and positioning near the mouse
'     - M_Window_GetUserFormHwnd, the one lookup of the window that belongs
'       to a form instance
'     - the test-only seams for the styling faults and for the window lookup
'
' ERROR POLICY
'   Each procedure documents its own policy. Native styling reports its
'   outcome through DP_WindowStyleResult instead of raising
'
' DEPENDENCIES
'   user32, kernel32 and shlwapi on Windows
'   M_DatePicker (DP_WindowStyleResult)
'   M_DP_Settings (gDP_UseWinAPI)
'   M_DP_Shared (M_Platform_CanUseWinAPI)
'
' NOTES
'   Every Declare is Private, so no other module calls the API directly. The
'   regression harness keeps its own independent declarations to read real
'   window state
'
'   DP_WindowStyleResult stays in the M_DatePicker facade because #25
'   classifies it as a supported result type
'
'   Option Private Module keeps the helpers out of other VBA projects and out
'   of the macro dialog
'
' UPDATED
'   2026-12-29
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' PRIVATE TYPES
'-------------------------------------------------------------------------------
    Private Type POINTAPI
        X As Long                   'Mouse or screen X position in pixels
        Y As Long                   'Mouse or screen Y position in pixels
    End Type

    Private Type RECT
        Left As Long                'Rectangle left coordinate in pixels
        Top As Long                 'Rectangle top coordinate in pixels
        Right As Long               'Rectangle right coordinate in pixels
        Bottom As Long              'Rectangle bottom coordinate in pixels
    End Type

    Private Type MONITORINFO
        cbSize As Long              'Structure size in bytes
        rcMonitor As RECT           'Full monitor rectangle in pixels
        rcWork As RECT              'Work-area rectangle in pixels
        dwFlags As Long             'Monitor flags
    End Type

'-------------------------------------------------------------------------------
' WINDOWS API DECLARATIONS
'-------------------------------------------------------------------------------
    #If Mac Then
    #Else
        #If VBA7 Then
            Private Declare PtrSafe Function GetCursorPos Lib "user32" ( _
                ByRef lpPoint As POINTAPI) As Long

            Private Declare PtrSafe Function MonitorFromRect Lib "user32" ( _
                ByRef lprc As RECT, _
                ByVal dwFlags As Long) As LongPtr

            Private Declare PtrSafe Function GetMonitorInfo Lib "user32" Alias "GetMonitorInfoA" ( _
                ByVal hMonitor As LongPtr, _
                ByRef lpmi As MONITORINFO) As Long

            Private Declare PtrSafe Function FindWindowEx Lib "user32" Alias "FindWindowExA" ( _
                ByVal hWndParent As LongPtr, _
                ByVal hWndChildAfter As LongPtr, _
                ByVal lpszClass As String, _
                ByVal lpszWindow As String) As LongPtr

            Private Declare PtrSafe Function GetClassName Lib "user32" Alias "GetClassNameA" ( _
                ByVal hWnd As LongPtr, _
                ByVal lpClassName As String, _
                ByVal nMaxCount As Long) As Long

            Private Declare PtrSafe Function GetWindowThreadProcessId Lib "user32" ( _
                ByVal hWnd As LongPtr, _
                ByRef lpdwProcessId As Long) As Long

            Private Declare PtrSafe Function IUnknown_GetWindow Lib "shlwapi" ( _
                ByVal punk As LongPtr, _
                ByRef phwnd As LongPtr) As Long

            Private Declare PtrSafe Function GetWindowRect Lib "user32" ( _
                ByVal hWnd As LongPtr, _
                ByRef lpRect As RECT) As Long

            Private Declare PtrSafe Function SetWindowPos Lib "user32" ( _
                ByVal hWnd As LongPtr, _
                ByVal hWndInsertAfter As LongPtr, _
                ByVal X As Long, _
                ByVal Y As Long, _
                ByVal cx As Long, _
                ByVal cy As Long, _
                ByVal uFlags As Long) As Long

            Private Declare PtrSafe Function DrawMenuBar Lib "user32" ( _
                ByVal hWnd As LongPtr) As Long

            Private Declare PtrSafe Function ReleaseCapture Lib "user32" () As Long

            Private Declare PtrSafe Function SendMessage Lib "user32" Alias "SendMessageA" ( _
                ByVal hWnd As LongPtr, _
                ByVal wMsg As Long, _
                ByVal wParam As LongPtr, _
                ByVal lParam As LongPtr) As LongPtr

            #If Win64 Then
                Private Declare PtrSafe Function GetWindowLongPtr Lib "user32" Alias "GetWindowLongPtrA" ( _
                    ByVal hWnd As LongPtr, _
                    ByVal nIndex As Long) As LongPtr

                Private Declare PtrSafe Function SetWindowLongPtr Lib "user32" Alias "SetWindowLongPtrA" ( _
                    ByVal hWnd As LongPtr, _
                    ByVal nIndex As Long, _
                    ByVal dwNewLong As LongPtr) As LongPtr
            #Else
                Private Declare PtrSafe Function GetWindowLongPtr Lib "user32" Alias "GetWindowLongA" ( _
                    ByVal hWnd As LongPtr, _
                    ByVal nIndex As Long) As LongPtr

                Private Declare PtrSafe Function SetWindowLongPtr Lib "user32" Alias "SetWindowLongA" ( _
                    ByVal hWnd As LongPtr, _
                    ByVal nIndex As Long, _
                    ByVal dwNewLong As LongPtr) As LongPtr
            #End If
        #Else
            Private Declare Function GetCursorPos Lib "user32" ( _
                ByRef lpPoint As POINTAPI) As Long

            Private Declare Function MonitorFromRect Lib "user32" ( _
                ByRef lprc As RECT, _
                ByVal dwFlags As Long) As Long

            Private Declare Function GetMonitorInfo Lib "user32" Alias "GetMonitorInfoA" ( _
                ByVal hMonitor As Long, _
                ByRef lpmi As MONITORINFO) As Long

            Private Declare Function FindWindowEx Lib "user32" Alias "FindWindowExA" ( _
                ByVal hWndParent As Long, _
                ByVal hWndChildAfter As Long, _
                ByVal lpszClass As String, _
                ByVal lpszWindow As String) As Long

            Private Declare Function GetClassName Lib "user32" Alias "GetClassNameA" ( _
                ByVal hWnd As Long, _
                ByVal lpClassName As String, _
                ByVal nMaxCount As Long) As Long

            Private Declare Function GetWindowThreadProcessId Lib "user32" ( _
                ByVal hWnd As Long, _
                ByRef lpdwProcessId As Long) As Long

            Private Declare Function IUnknown_GetWindow Lib "shlwapi" ( _
                ByVal punk As Long, _
                ByRef phwnd As Long) As Long

            Private Declare Function GetWindowRect Lib "user32" ( _
                ByVal hWnd As Long, _
                ByRef lpRect As RECT) As Long

            Private Declare Function SetWindowPos Lib "user32" ( _
                ByVal hWnd As Long, _
                ByVal hWndInsertAfter As Long, _
                ByVal X As Long, _
                ByVal Y As Long, _
                ByVal cx As Long, _
                ByVal cy As Long, _
                ByVal uFlags As Long) As Long

            Private Declare Function DrawMenuBar Lib "user32" ( _
                ByVal hWnd As Long) As Long

            Private Declare Function GetWindowLong Lib "user32" Alias "GetWindowLongA" ( _
                ByVal hWnd As Long, _
                ByVal nIndex As Long) As Long

            Private Declare Function SetWindowLong Lib "user32" Alias "SetWindowLongA" ( _
                ByVal hWnd As Long, _
                ByVal nIndex As Long, _
                ByVal dwNewLong As Long) As Long

            Private Declare Function ReleaseCapture Lib "user32" () As Long

            Private Declare Function SendMessage Lib "user32" Alias "SendMessageA" ( _
                ByVal hWnd As Long, _
                ByVal wMsg As Long, _
                ByVal wParam As Long, _
                ByVal lParam As Long) As Long
        #End If
    #End If

    #If Mac Then
    #Else
        #If VBA7 Then

            Private Declare PtrSafe Sub SetLastError Lib "kernel32" ( _
                ByVal dwErrCode As Long)

            Private Declare PtrSafe Function GetCurrentProcessId Lib "kernel32" () As Long
        #Else

            Private Declare Sub SetLastError Lib "kernel32" ( _
                ByVal dwErrCode As Long)

            Private Declare Function GetCurrentProcessId Lib "kernel32" () As Long
        #End If
    #End If

'-------------------------------------------------------------------------------
' PRIVATE CONSTANTS
'-------------------------------------------------------------------------------
    Private Const GWL_STYLE                As Long = -16        'Window style index
    Private Const MONITOR_DEFAULTTONEAREST As Long = 2          'Monitor nearest flag
    Private Const SWP_NOSIZE               As Long = &H1        'SetWindowPos no-size flag
    Private Const SWP_NOMOVE               As Long = &H2        'SetWindowPos no-move flag
    Private Const SWP_NOZORDER             As Long = &H4        'SetWindowPos no-z-order flag
    Private Const SWP_NOACTIVATE           As Long = &H10       'SetWindowPos no-activate flag
    Private Const SWP_FRAMECHANGED         As Long = &H20       'SetWindowPos frame-changed flag
    Private Const SWP_SHOWWINDOW           As Long = &H40       'SetWindowPos show-window flag

    Private Const WS_CAPTION               As Long = &HC00000   'Window caption style flag
    Private Const DP_WM_NCLBUTTONDOWN      As Long = &HA1       'Non-client left-button down message
    Private Const DP_HTCAPTION             As Long = 2          'Title-bar hit-test code

    Private Const DP_FRAME_CLASS_MAIN      As String = "ThunderDFrame"  'UserForm frame window class
    Private Const DP_FRAME_CLASS_ALT       As String = "ThunderXFrame"  'Alternate UserForm frame window class
    Private Const DP_FRAME_CLASS_CHARS     As Long = 64                 'Buffer length for a window class name
    Private Const DP_FRAME_SCAN_LIMIT      As Long = 4096               'Most windows one caption search walks

'-------------------------------------------------------------------------------
' TEST FAULT INJECTION STATE
'-------------------------------------------------------------------------------
    'Armed failure point for the next borderless-styling call, zero when disarmed
    Private mDP_TestWindowPrimaryFailure    As Long
    'Armed rollback failure point for that same call, zero when disarmed
    Private mDP_TestWindowRollbackFailure   As Long
    'True when the next window lookup must skip the form's own answer
    Private mDP_TestWindowSkipDirectLookup  As Boolean


'
'-------------------------------------------------------------------------------
'
'                                WINDOW SERVICES
'
'-------------------------------------------------------------------------------
'

Public Function M_Platform_ShouldUseWinAPI() As Boolean

'
'-------------------------------------------------------------------------------
'                          PLATFORM SHOULD USE WINAPI
'-------------------------------------------------------------------------------
' PURPOSE
'   Returns whether optional DatePicker WinAPI styling should be enabled
'
' WHY THIS EXISTS
'   Some DatePicker visual behavior, especially native title-bar removal, should
'   be controlled by both:
'     - platform capability
'     - user / project configuration
'
'   This helper provides the effective runtime policy for optional WinAPI styling
'   behavior. It is not the general WinAPI capability check.
'
' INPUTS
'   None
'
' RETURNS
'   True when WinAPI is available on the current platform and styling is enabled
'   False otherwise
'
' BEHAVIOR
'   Returns True only when both conditions are satisfied:
'     - the current platform can use WinAPI
'     - gDP_UseWinAPI is True
'
' ERROR POLICY
'   Does not raise errors directly
'
' DEPENDENCIES
'   M_Platform_CanUseWinAPI
'   gDP_UseWinAPI
'
' NOTES
'   Use this helper for optional styling features such as title-bar removal.
'
'   Use M_Platform_CanUseWinAPI for capability-only operations that should remain
'   available on Windows even when optional WinAPI styling is disabled.
'
'   Do not call M_Settings_EnsureLoaded from this helper.
'
'   Settings load / save routines already use M_Platform_CanUseWinAPI to avoid
'   circular policy dependencies while normalizing gDP_UseWinAPI.
'
' Author: Daniele Penza
' Updated: 2026-05-10
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' RETURN POLICY DECISION
'-------------------------------------------------------------------------------
    'Return whether optional WinAPI-dependent behavior should be used
        M_Platform_ShouldUseWinAPI = (M_Platform_CanUseWinAPI And gDP_UseWinAPI)

End Function

#If VBA7 Then
Private Sub M_Window_RollbackStyle(ByVal hWndForm As LongPtr, ByVal OriginalStyle As LongPtr, ByVal FailedStep As String, ByVal FailedApiError As Long, ByVal RollbackFault As Long, ByRef Result As DP_WindowStyleResult)
#Else
Private Sub M_Window_RollbackStyle(ByVal hWndForm As Long, ByVal OriginalStyle As Long, ByVal FailedStep As String, ByVal FailedApiError As Long, ByVal RollbackFault As Long, ByRef Result As DP_WindowStyleResult)
#End If

'
'-------------------------------------------------------------------------------
'                             ROLLBACK WINDOW STYLE
'-------------------------------------------------------------------------------
' PURPOSE
'   Restores the window style captured before a committed change, after a later
'   step in the same operation failed
'
' WHY THIS EXISTS
'   Clearing WS_CAPTION succeeds long before the frame is refreshed. A failure in
'   between leaves a window whose style and frame disagree, which no later call
'   detects and nothing repairs
'
' INPUTS
'   hWndForm
'     Native window handle being restored
'
'   OriginalStyle
'     Style read before the change
'
'   FailedStep
'     Step whose failure triggered this rollback
'
'   FailedApiError
'     WinAPI error behind that failure
'
'   RollbackFault
'     Regression fault-injection point, zero in normal use
'
'   Result
'     Outcome to populate, modified in place
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Restores the original style and refreshes the frame
'
'   Reports RolledBack when the window is back as it was found, and
'   RecoveryRequired when it is not
'
' ERROR POLICY
'   Does not raise. A rollback that fails is reported, not thrown, because the
'   caller needs the original failure as well as this one
'
' DEPENDENCIES
'   SetWindowLong / SetWindowLongPtr
'   SetWindowPos
'
' NOTES
'   The original failure is what the caller has to act on, so FailedStep and
'   LastApiError describe that failure and not this rollback. A rollback that
'   fails is reported through RecoveryRequired
'
'   A restored style still needs a frame refresh. Restoring the bits without it
'   reproduces the same half-applied state in the opposite direction
'
' Author: Daniele Penza
' Updated: 2026-08-23
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME             As String = "M_Window_RollbackStyle"

    Const FAULT_ROLLBACK_STYLE  As Long = 1     'Fail the rollback style restore
    Const FAULT_ROLLBACK_FRAME  As Long = 2     'Fail the rollback frame refresh

    #If VBA7 Then
        Dim RestoreResult       As LongPtr       'Previous style returned by the restore
    #Else
        Dim RestoreResult       As Long          'Previous style returned by the restore
    #End If

    Dim WindowFlags             As Long          'SetWindowPos flags
    Dim ApiResult               As Long          'Generic WinAPI Boolean-style result
    Dim LastApiError            As Long          'WinAPI last-error code

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
    'A rollback must never raise into the operation it is recovering
        On Error Resume Next
    'Report the failure that caused the rollback, not the rollback itself
        Result.FailedStep = FailedStep
        Result.LastApiError = FailedApiError

'-------------------------------------------------------------------------------
' RESTORE ORIGINAL STYLE
'-------------------------------------------------------------------------------
    'Clear the WinAPI last-error state before restoring
        SetLastError 0
    'Skip the restore entirely when a regression test has armed this point.
    'Restoring and then reporting failure would leave the window back in its
    'original state while the result claimed it could not be recovered
        If RollbackFault = FAULT_ROLLBACK_STYLE Then
            Debug.Print PROC_NAME & _
                " | Step=Restore original style" & _
                " | Injected failure, native restore skipped"
            Result.RecoveryRequired = True
            Err.Clear
            Exit Sub
        End If
    #If VBA7 Then
    'Restore the style captured before the change
        RestoreResult = SetWindowLongPtr(hWndForm, GWL_STYLE, OriginalStyle)
    #Else
    'Restore the style captured before the change
        RestoreResult = SetWindowLong(hWndForm, GWL_STYLE, OriginalStyle)
    #End If
    'Report an unrecoverable window when the style cannot be put back
        If RestoreResult = 0 Then
            LastApiError = Err.LastDllError
            If LastApiError <> 0 Then
                Debug.Print PROC_NAME & _
                    " | Step=Restore original style" & _
                    " | Api=SetWindowLong" & _
                    " | LastError=" & VBA.CStr(LastApiError)
                Result.RecoveryRequired = True
                Err.Clear
                Exit Sub
            End If
        End If

'-------------------------------------------------------------------------------
' REFRESH RESTORED FRAME
'-------------------------------------------------------------------------------
    'Build non-client refresh flags
        WindowFlags = SWP_NOMOVE Or SWP_NOSIZE Or SWP_NOZORDER Or _
            SWP_NOACTIVATE Or SWP_FRAMECHANGED
    'Clear the WinAPI last-error state before SetWindowPos
        SetLastError 0
    'Skip the refresh entirely when a regression test has armed this point, so the
    'injected state really is a restored style whose frame was never refreshed
        If RollbackFault = FAULT_ROLLBACK_FRAME Then
            ApiResult = 0
        Else
            'Make the restored style visible in the frame
            ApiResult = SetWindowPos(hWndForm, 0, 0, 0, 0, 0, WindowFlags)
        End If
    'Report an unrecoverable window when the restored frame cannot be refreshed
        If ApiResult = 0 Then
            LastApiError = Err.LastDllError
            Debug.Print PROC_NAME & _
                " | Step=Refresh restored frame" & _
                " | Api=SetWindowPos" & _
                " | LastError=" & VBA.CStr(LastApiError)
            Result.RecoveryRequired = True
            Err.Clear
            Exit Sub
        End If

'-------------------------------------------------------------------------------
' REPORT ROLLBACK
'-------------------------------------------------------------------------------
    'The window is back as it was found, so the native title bar is usable
        Result.RolledBack = True
    'Clear any suppressed rollback error
        Err.Clear

End Sub

Public Sub M_Window_Test_SetFaultInjection( _
    ByVal PrimaryFailurePoint As Long, _
    Optional ByVal RollbackFailurePoint As Long = 0)
'
'-------------------------------------------------------------------------------
'                       ARM WINDOW-STYLE FAULT INJECTION
'-------------------------------------------------------------------------------
' PURPOSE
'   Arms a single forced failure inside the next borderless-styling call
'
' WHY THIS EXISTS
'   The failure paths this seam covers cannot be produced on demand. A window
'   that refuses SetWindowPos after accepting a style write is not something a
'   test can arrange, and those are exactly the paths where a partially applied
'   style is possible
'
'   The regression module is a separate VBA module and cannot assign private
'   state in M_DP_Window, so the setter has to be technically Public
'
' INPUTS
'   PrimaryFailurePoint
'     1 style read, 2 style write, 3 frame refresh, 4 redraw. Zero disarms
'
'   RollbackFailurePoint
'     1 rollback style restore, 2 rollback frame refresh. Zero disarms
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Stores the requested failure points for the next call only
'
' ERROR POLICY
'   Does not raise
'
' DEPENDENCIES
'   None
'
' NOTES
'   THIS IS INTERNAL TEST INFRASTRUCTURE. It is not supported DatePicker API,
'   is classified internal under #25, and must not appear in the README public
'   API table
'
'   Injection is one-shot. M_Window_RemoveTitleBar copies these values and
'   clears them before touching the window, so an armed test cannot leak into a
'   later real call
'
'   The required first argument keeps this out of the Alt+F8 macro list
'
'   Failure-point numbers are duplicated as private constants in the regression
'   module rather than shared through a public enum, so this seam does not
'   enlarge the public surface. The two lists must be changed together
'
'   No state is persisted. Nothing is written to the registry, a workbook, or
'   any Excel object
'
' Author: Daniele Penza
' Updated: 2026-08-23
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' ARM INJECTION
'-------------------------------------------------------------------------------
    'Arm the requested primary failure point for the next call only
        mDP_TestWindowPrimaryFailure = PrimaryFailurePoint
    'Arm the requested rollback failure point for the next call only
        mDP_TestWindowRollbackFailure = RollbackFailurePoint

End Sub

Public Sub M_Window_Test_SkipDirectLookup(ByVal SkipNextCall As Boolean)

'
'-------------------------------------------------------------------------------
'                          ARM THE CAPTION-SEARCH SEAM
'-------------------------------------------------------------------------------
' PURPOSE
'   Makes the next window lookup skip the form's own answer and go straight to
'   the caption search
'
' WHY THIS EXISTS
'   M_Window_GetUserFormHwnd reaches the caption search only when the form
'   object gives no window, which a test cannot arrange. The search is the
'   part that must refuse an ambiguous match, so it needs deterministic
'   coverage
'
'   The regression module is a separate VBA module and cannot assign private
'   state in M_DP_Window, so the setter has to be technically Public
'
' INPUTS
'   SkipNextCall
'     True arms the seam for the next lookup. False disarms it
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Stores the request for the next call of M_Window_GetUserFormHwnd only
'
' ERROR POLICY
'   Does not raise
'
' DEPENDENCIES
'   None
'
' NOTES
'   THIS IS INTERNAL TEST INFRASTRUCTURE. It is not supported DatePicker API
'   and must not appear in the README public API table
'
'   The seam is one-shot. M_Window_GetUserFormHwnd copies the value and clears
'   it before any lookup, so an armed test cannot leak into a later real call.
'   Borderless styling, drag and positioning resolve the window too, and any
'   of them consumes an armed seam
'
'   The required argument keeps this out of the Alt+F8 macro list
'
'   No state is persisted. Nothing is written to the registry, a workbook, or
'   any Excel object
'
' Author: Daniele Penza
' Updated: 2026-12-29
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' ARM THE SEAM
'-------------------------------------------------------------------------------
    'Arm or disarm the skip for the next lookup only
        mDP_TestWindowSkipDirectLookup = SkipNextCall

End Sub

Public Function M_Window_RemoveTitleBar(ByVal Frm As Object) As DP_WindowStyleResult

'
'-------------------------------------------------------------------------------
'                           REMOVE USERFORM TITLE BAR
'-------------------------------------------------------------------------------
' PURPOSE
'   Applies the borderless DatePicker window style, as one transaction that
'   either completes or leaves the window as it was found
'
' WHY THIS EXISTS
'   Clearing WS_CAPTION and refreshing the frame are two separate native
'   operations. The first can succeed and the second fail, leaving a window whose
'   style says borderless and whose frame still shows a title bar
'
'   Reporting through Debug.Print alone made that state invisible: complete
'   success, a safe abort before any change, and a half-applied style were
'   indistinguishable to the caller
'
' INPUTS
'   Frm
'     UserForm whose native window should lose its title bar
'
' RETURNS
'   DP_WindowStyleResult describing the outcome
'
'     Attempted           the native style was actually touched
'     Applied             the borderless style is fully in effect
'     Committed           the style write succeeded
'     RolledBack          the original style was restored after a later failure
'     RecoveryRequired    the window is in no known good state
'     FailedStep          the step that failed
'     LastApiError        the WinAPI error behind it
'
' BEHAVIOR
'   Captures the original style, clears WS_CAPTION, and refreshes the frame
'
'   A failure before the style write leaves the window untouched
'
'   A failure after the style write restores the original style and refreshes the
'   frame again, so the form falls back to its native title bar
'
'   A rollback that itself fails reports RecoveryRequired, so the caller can
'   unload and rebuild the form rather than continue against a window in an
'   unknown state
'
' ERROR POLICY
'   Does not raise. Every outcome is reported through the returned result
'
'   Diagnostics are still written to the Immediate Window, naming the failing
'   step and the WinAPI error. They supplement the result, they do not replace it
'
' DEPENDENCIES
'   M_Platform_ShouldUseWinAPI
'   M_Window_GetUserFormHwnd
'   GetWindowLong / SetWindowLong
'   SetWindowPos
'   DrawMenuBar
'
' NOTES
'   The original style is kept in its own variable. The masked value goes
'   somewhere else, because rollback is impossible once the two share storage
'
'   There is deliberately no shortcut for a caption bit that is already clear.
'   The bit being clear proves a previous style write succeeded; it proves
'   nothing about the frame refresh that should have followed. Skipping the
'   refresh on that basis would make a half-applied window permanently
'   unrepairable, because every retry would see the bit clear and report success
'
'   Repeating the refresh on an already-borderless window is harmless, which is
'   what makes a second call a valid recovery
'
'   The SetWindowLong zero return is ambiguous: it also means the previous style
'   was zero. Err.LastDllError disambiguates, and that check is preserved
'
'   This is a Function so callers can inspect the outcome, but bare-call syntax
'   still compiles. Both UF_DatePicker call sites are unchanged
'
'   Fault injection is consumed one-shot at entry. See
'   M_Window_Test_SetFaultInjection
'
'   An injected failure skips the native call it is failing. Performing the call
'   and then overwriting its result would leave the window in the state of a
'   success while the result described a failure, which is the opposite of what
'   these paths exist to reproduce
'
' Author: Daniele Penza
' Updated: 2026-08-23
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME             As String = "M_Window_RemoveTitleBar"

    Const FAULT_STYLE_READ      As Long = 1     'Fail the style read
    Const FAULT_STYLE_WRITE     As Long = 2     'Fail the style write
    Const FAULT_SET_WINDOW_POS  As Long = 3     'Fail the frame refresh after commit
    Const FAULT_DRAW_MENU_BAR   As Long = 4     'Fail the redraw after commit
    Const FAULT_ROLLBACK_STYLE  As Long = 1     'Fail the rollback style restore
    Const FAULT_ROLLBACK_FRAME  As Long = 2     'Fail the rollback frame refresh

    #If VBA7 Then
        Dim FormHwnd            As LongPtr              'UserForm window handle
        Dim OriginalStyle       As LongPtr              'Window style as found
        Dim WindowStyle         As LongPtr              'Window style being written
        Dim SetStyleResult      As LongPtr              'Previous window style returned by SetWindowLongPtr
    #Else
        Dim FormHwnd            As Long                 'UserForm window handle
        Dim OriginalStyle       As Long                 'Window style as found
        Dim WindowStyle         As Long                 'Window style being written
        Dim SetStyleResult      As Long                 'Previous window style returned by SetWindowLong
    #End If

    Dim Result                  As DP_WindowStyleResult 'Structured outcome
    Dim PrimaryFault            As Long                 'Armed primary failure point
    Dim RollbackFault           As Long                 'Armed rollback failure point
    Dim WindowFlags             As Long                 'SetWindowPos flags
    Dim ApiResult               As Long                 'Generic WinAPI Boolean-style result
    Dim LastApiError            As Long                 'WinAPI last-error code
    Dim HandlerStep             As String               'Current handler step for diagnostics
    Dim ErrorNumber             As Long                 'Captured VBA error number
    Dim ErrorDescription        As String               'Captured VBA error description

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
    'Suppress borderless styling errors through the local cleanup path
        On Error GoTo CleanExit
    'Initialize diagnostic step
        HandlerStep = "Initialize"
    'Consume any armed fault injection immediately, so a test call cannot leave
    'this routine poisoned for a later real one
        PrimaryFault = mDP_TestWindowPrimaryFailure
        RollbackFault = mDP_TestWindowRollbackFailure
        mDP_TestWindowPrimaryFailure = 0
        mDP_TestWindowRollbackFailure = 0

'-------------------------------------------------------------------------------
' VALIDATE INPUT
'-------------------------------------------------------------------------------
    'Track the current handler step
        HandlerStep = "Validate input"
    'Exit if no form was supplied
        If Frm Is Nothing Then GoTo CleanExit

'-------------------------------------------------------------------------------
' CHECK WINAPI POLICY
'-------------------------------------------------------------------------------
    'Track the current handler step
        HandlerStep = "Check WinAPI policy"
    'Leave the native title bar in place when WinAPI use is disabled
        If Not M_Platform_ShouldUseWinAPI Then GoTo CleanExit

'-------------------------------------------------------------------------------
' RESOLVE FORM HANDLE
'-------------------------------------------------------------------------------
    'Track the current handler step
        HandlerStep = "Resolve form handle"
    'Resolve the native window behind the UserForm
        FormHwnd = M_Window_GetUserFormHwnd(Frm)
    'Exit when the window cannot be resolved
        If FormHwnd = 0 Then GoTo CleanExit

'-------------------------------------------------------------------------------
' READ WINDOW STYLE
'-------------------------------------------------------------------------------
    'Track the current handler step
        HandlerStep = "Read window style"
    'Clear the WinAPI last-error state before reading
        SetLastError 0
    'Skip the read entirely when a regression test has armed this point, so the
    'injected failure reproduces the native state of a real failure rather than
    'overwriting the result of a call that already succeeded
        If PrimaryFault = FAULT_STYLE_READ Then
            OriginalStyle = 0
        Else
            #If VBA7 Then
            'Read the current window style
            OriginalStyle = GetWindowLongPtr(FormHwnd, GWL_STYLE)
            #Else
            'Read the current window style
            OriginalStyle = GetWindowLong(FormHwnd, GWL_STYLE)
            #End If
        End If
    'Abort before any change when the style cannot be read
        If OriginalStyle = 0 Then
            LastApiError = Err.LastDllError
            Result.FailedStep = HandlerStep
            Result.LastApiError = LastApiError
            Debug.Print PROC_NAME & _
                " | Step=" & HandlerStep & _
                " | Api=GetWindowLong" & _
                " | LastError=" & VBA.CStr(LastApiError)
            GoTo CleanExit
        End If

'-------------------------------------------------------------------------------
' WRITE WINDOW STYLE
'-------------------------------------------------------------------------------
    'Track the current handler step
        HandlerStep = "Write window style"
    'Build the borderless style without losing the original
        WindowStyle = (OriginalStyle And Not WS_CAPTION)
    'Record that the native style path was entered. The write below either takes
    'effect or does not, and Committed is what distinguishes the two
        Result.Attempted = True
    'Clear the WinAPI last-error state before writing
        SetLastError 0
    'Skip the write entirely when a regression test has armed this point. Writing
    'and then reporting failure would leave the window borderless while the result
    'said nothing had happened, and no rollback would run
        If PrimaryFault = FAULT_STYLE_WRITE Then
            SetStyleResult = 0
            Result.FailedStep = HandlerStep
            Result.LastApiError = 0
            Debug.Print PROC_NAME & _
                " | Step=" & HandlerStep & _
                " | Api=SetWindowLong" & _
                " | Injected failure, native write skipped"
            GoTo CleanExit
        End If
    #If VBA7 Then
    'Write the updated window style
        SetStyleResult = SetWindowLongPtr(FormHwnd, GWL_STYLE, WindowStyle)
    #Else
    'Write the updated window style
        SetStyleResult = SetWindowLong(FormHwnd, GWL_STYLE, WindowStyle)
    #End If
    'Diagnose SetWindowLong failure when return is zero and LastError is non-zero
        If SetStyleResult = 0 Then
            LastApiError = Err.LastDllError
            If LastApiError <> 0 Then
                Result.FailedStep = HandlerStep
                Result.LastApiError = LastApiError
                Debug.Print PROC_NAME & _
                    " | Step=" & HandlerStep & _
                    " | Api=SetWindowLong" & _
                    " | LastError=" & VBA.CStr(LastApiError)
                GoTo CleanExit
            End If
        End If
    'The style is now committed. Everything after this point must recover
        Result.Committed = True

'-------------------------------------------------------------------------------
' REFRESH NON-CLIENT FRAME
'-------------------------------------------------------------------------------
    'Track the current handler step
        HandlerStep = "Refresh non-client frame"
    'Build non-client refresh flags
        WindowFlags = SWP_NOMOVE Or SWP_NOSIZE Or SWP_NOZORDER Or _
            SWP_NOACTIVATE Or SWP_FRAMECHANGED
    'Clear the WinAPI last-error state before SetWindowPos
        SetLastError 0
    'Skip the refresh entirely when a regression test has armed this point, so the
    'window really is left with a committed style and an unrefreshed frame
        If PrimaryFault = FAULT_SET_WINDOW_POS Then
            ApiResult = 0
        Else
            'Force Windows to recalculate the frame
            ApiResult = SetWindowPos(FormHwnd, 0, 0, 0, 0, 0, WindowFlags)
        End If
    'Recover when the frame could not be refreshed after the style was committed
        If ApiResult = 0 Then
            LastApiError = Err.LastDllError
            Debug.Print PROC_NAME & _
                " | Step=" & HandlerStep & _
                " | Api=SetWindowPos" & _
                " | LastError=" & VBA.CStr(LastApiError)
            M_Window_RollbackStyle FormHwnd, OriginalStyle, HandlerStep, _
                LastApiError, RollbackFault, Result
            GoTo CleanExit
        End If

'-------------------------------------------------------------------------------
' REDRAW FRAME
'-------------------------------------------------------------------------------
    'Track the current handler step
        HandlerStep = "Redraw frame"
    'Clear the WinAPI last-error state before DrawMenuBar
        SetLastError 0
    'Skip the redraw entirely when a regression test has armed this point
        If PrimaryFault = FAULT_DRAW_MENU_BAR Then
            ApiResult = 0
        Else
            'Redraw menu bar and non-client elements
            ApiResult = DrawMenuBar(FormHwnd)
        End If
    'Recover when the redraw could not be completed after the style was committed
        If ApiResult = 0 Then
            LastApiError = Err.LastDllError
            Debug.Print PROC_NAME & _
                " | Step=" & HandlerStep & _
                " | Api=DrawMenuBar" & _
                " | LastError=" & VBA.CStr(LastApiError)
            M_Window_RollbackStyle FormHwnd, OriginalStyle, HandlerStep, _
                LastApiError, RollbackFault, Result
            GoTo CleanExit
        End If

'-------------------------------------------------------------------------------
' REPORT SUCCESS
'-------------------------------------------------------------------------------
    'The borderless style is fully in effect
        Result.Applied = True

'-------------------------------------------------------------------------------
' CLEAN EXIT
'-------------------------------------------------------------------------------
CleanExit:
    'Capture any suppressed VBA error number
        ErrorNumber = Err.Number
    'Capture any suppressed VBA error description
        ErrorDescription = Err.Description
    'Write diagnostics only when VBA raised during borderless styling
        If ErrorNumber <> 0 Then
            If VBA.LenB(Result.FailedStep) = 0 Then Result.FailedStep = HandlerStep
            Debug.Print PROC_NAME & _
                " | Step=" & HandlerStep & _
                " | Error=" & VBA.CStr(ErrorNumber) & _
                " | " & ErrorDescription
        End If
    'A committed style that was neither applied nor rolled back needs recovery
        If Result.Committed And Not Result.Applied And Not Result.RolledBack Then
            Result.RecoveryRequired = True
        End If
    'Publish the outcome
        M_Window_RemoveTitleBar = Result
    'Clear any suppressed styling error
        Err.Clear
    'Restore normal error handling
        On Error GoTo 0

End Function

Public Sub M_Window_BeginUserFormDrag(ByVal TargetForm As Object)

'
'-------------------------------------------------------------------------------
'                              BEGIN USERFORM DRAG
'-------------------------------------------------------------------------------
' PURPOSE
'   Starts native Windows drag movement for a borderless UserForm
'
' WHY THIS EXISTS
'   Removing the native title bar removes the normal Windows drag surface. This
'   helper lets a runtime label, header banner, or other custom surface behave
'   like the missing title bar
'
' INPUTS
'   TargetForm
'     UserForm instance to move
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Resolves the window of the form instance through the single module
'   resolver, releases current mouse capture, and sends a title-bar drag message
'   to that window
'
' ERROR POLICY
'   Best-effort helper
'
'   Silently exits when WinAPI capability is unavailable, when TargetForm is
'   missing, or when the UserForm window handle cannot be resolved
'
' DEPENDENCIES
'   M_Platform_CanUseWinAPI
'   M_Window_GetUserFormHwnd
'   ReleaseCapture
'   SendMessage
'   DP_WM_NCLBUTTONDOWN
'   DP_HTCAPTION
'
' NOTES
'   The window is the one of the instance supplied, so the drag never moves the
'   form of another copy that has the same caption (#14)
'
'   This routine uses capability only, not the optional styling setting. Mouse
'   movement is safe on Windows even when optional WinAPI styling is disabled
'
' Author: Daniele Penza
' Updated: 2026-12-29
'-------------------------------------------------------------------------------

#If Mac Then
    'Exit because this helper is Windows-only
        Exit Sub
#Else

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME             As String = "M_DP_Window.M_Window_BeginUserFormDrag"

    #If VBA7 Then
        Dim FormHandle          As LongPtr       'Resolved UserForm window handle
    #Else
        Dim FormHandle          As Long          'Resolved UserForm window handle
    #End If

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
    'Suppress drag helper errors
        On Error Resume Next

'-------------------------------------------------------------------------------
' VALIDATE INPUTS
'-------------------------------------------------------------------------------
    'Exit when WinAPI calls are not available
        If Not M_Platform_CanUseWinAPI Then Exit Sub
    'Exit when the target form reference is missing
        If TargetForm Is Nothing Then Exit Sub

'-------------------------------------------------------------------------------
' RESOLVE USERFORM WINDOW
'-------------------------------------------------------------------------------
    'Resolve the handle through the single module resolver
        FormHandle = M_Window_GetUserFormHwnd(TargetForm)
    'Exit when the UserForm window cannot be resolved
        If FormHandle = 0 Then GoTo CleanExit

'-------------------------------------------------------------------------------
' START NATIVE DRAG
'-------------------------------------------------------------------------------
    'Release current mouse capture
        ReleaseCapture
    'Ask Windows to move the form as if the title bar were being dragged
        SendMessage FormHandle, DP_WM_NCLBUTTONDOWN, DP_HTCAPTION, 0

'-------------------------------------------------------------------------------
' CLEAN EXIT
'-------------------------------------------------------------------------------
CleanExit:
    'Clear any suppressed drag error
        Err.Clear
    'Restore normal error handling
        On Error GoTo 0

#End If

End Sub


#If VBA7 Then
Public Function M_Window_GetUserFormHwnd(ByVal Frm As Object) As LongPtr
#Else
Public Function M_Window_GetUserFormHwnd(ByVal Frm As Object) As Long
#End If

'
'-------------------------------------------------------------------------------
'                           WINDOW GET USERFORM HWND
'-------------------------------------------------------------------------------
' PURPOSE
'   Resolves the native window handle of one loaded UserForm instance
'
' WHY THIS EXISTS
'   Borderless styling, native drag and positioning need the native window of
'   the form. The lookup stays in one place so every WinAPI-dependent routine
'   uses the same Mac-safe and fail-safe policy
'
'   The window must be the one of the instance supplied. Two copies of the
'   DatePicker in one Excel session show forms with the same caption, and a
'   lookup by caption alone returns whichever window Windows lists first (#14)
'
' INPUTS
'   Frm
'     UserForm instance whose native window handle should be resolved
'
' RETURNS
'   Native window handle of that instance on Windows
'   Zero on Mac, when WinAPI calls are not available, when no form is supplied,
'   when the window cannot be told apart from another one, or when lookup fails
'
' BEHAVIOR
'   Returns zero on Mac. On Windows:
'     - asks the form object for its own window, which needs no caption and no
'       search
'     - when that gives no UserForm frame, searches the frames of this Excel
'       process that carry the form caption and accepts exactly one match
'     - returns zero when several frames match
'
' ERROR POLICY
'   Safe default. Returns zero on lookup failure and writes diagnostics to the
'   Immediate Window
'
' DEPENDENCIES
'   M_Window_ResolveFromObject
'   M_Window_ResolveFromCaption
'   M_Platform_CanUseWinAPI
'
' NOTES
'   This routine deliberately avoids raising outward because the handle is
'   needed only for optional WinAPI-dependent UI behavior. Every caller treats
'   zero as "no native operation"
'
'   The check is the WinAPI capability, not the styling setting: drag and
'   positioning need the window when borderless styling is turned off too
'
'   The caption is never changed to make a form findable (#3)
'
'   A blank caption disables only the caption search, which would otherwise
'   match every frame without a title
'
'   This is the single handle resolver for the module. Callers must not perform
'   their own window lookup
'
'   M_Window_Test_SkipDirectLookup makes the next call skip the first step, so
'   the regression harness can reach the caption search
'
' Author: Daniele Penza
' Updated: 2026-12-29
'-------------------------------------------------------------------------------

#If Mac Then

'-------------------------------------------------------------------------------
' MAC SAFE DEFAULT
'-------------------------------------------------------------------------------
    'Return zero on Mac
        M_Window_GetUserFormHwnd = 0

#Else

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME             As String = "M_DP_Window.M_Window_GetUserFormHwnd"

    Dim SkipDirectLookup        As Boolean       'True when the armed test seam skips the first step
    Dim FormCaption             As String        'Current form caption
    Dim ErrorNumber             As Long          'Captured error number
    Dim ErrorDescription        As String        'Captured error description

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
    'Return the safe default unless lookup succeeds
        M_Window_GetUserFormHwnd = 0
    'Suppress handle lookup errors through the local fail-safe path
        On Error GoTo FailSafe
    'Consume the armed test seam at once, so a test call cannot leave this
    'routine changed for a later real one
        SkipDirectLookup = mDP_TestWindowSkipDirectLookup
        mDP_TestWindowSkipDirectLookup = False

'-------------------------------------------------------------------------------
' VALIDATE INPUT
'-------------------------------------------------------------------------------
    'Exit if no form was supplied
        If Frm Is Nothing Then Exit Function

'-------------------------------------------------------------------------------
' CHECK WINAPI CAPABILITY
'-------------------------------------------------------------------------------
    'Exit when the current platform cannot use WinAPI calls
        If Not M_Platform_CanUseWinAPI Then Exit Function

'-------------------------------------------------------------------------------
' ASK THE FORM FOR ITS OWN WINDOW
'-------------------------------------------------------------------------------
    'Take the window the form object reports, which is exact for this instance
        If Not SkipDirectLookup Then
            M_Window_GetUserFormHwnd = M_Window_ResolveFromObject(Frm)
        End If
    'Exit when the form answered
        If M_Window_GetUserFormHwnd <> 0 Then Exit Function

'-------------------------------------------------------------------------------
' FALL BACK TO THE CAPTION SEARCH
'-------------------------------------------------------------------------------
    'Read the current form caption
        FormCaption = VBA.CStr(Frm.Caption)
    'Exit if the caption is blank
        If VBA.LenB(FormCaption) = 0 Then Exit Function
    'Accept the only frame of this process with that caption, or none
        M_Window_GetUserFormHwnd = M_Window_ResolveFromCaption(FormCaption)

'-------------------------------------------------------------------------------
' EXIT PROCEDURE
'-------------------------------------------------------------------------------
    'Exit after lookup
        Exit Function

'-------------------------------------------------------------------------------
' ERROR HANDLER
'-------------------------------------------------------------------------------
FailSafe:
    'Capture the lookup error number
        ErrorNumber = Err.Number
    'Capture the lookup error description
        ErrorDescription = Err.Description
    'Return the safe default
        M_Window_GetUserFormHwnd = 0
    'Write diagnostics only when lookup failed with an error
        If ErrorNumber <> 0 Then
            Debug.Print PROC_NAME & _
                " | Error=" & VBA.CStr(ErrorNumber) & _
                " | " & ErrorDescription
        End If
    'Clear the suppressed lookup error
        Err.Clear

#End If

End Function

#If VBA7 Then
Private Function M_Window_ResolveFromObject(ByVal Frm As Object) As LongPtr
#Else
Private Function M_Window_ResolveFromObject(ByVal Frm As Object) As Long
#End If

'
'-------------------------------------------------------------------------------
'                        RESOLVE WINDOW FROM FORM OBJECT
'-------------------------------------------------------------------------------
' PURPOSE
'   Returns the frame window that a UserForm object reports as its own
'
' WHY THIS EXISTS
'   A UserForm does not expose its window through the object model, but the
'   object answers the standard OLE question "which window is yours". That
'   answer belongs to the instance, so it stays right when another form has the
'   same caption
'
' INPUTS
'   Frm
'     Loaded UserForm instance. The caller has already rejected Nothing
'
' RETURNS
'   The frame window of the instance
'   Zero on Mac, when the object reports no window, when the window it reports
'   is not a UserForm frame, or when the call fails
'
' BEHAVIOR
'   Calls IUnknown_GetWindow with the object pointer and accepts the window
'   only when the call succeeds and the window has a UserForm frame class
'
' ERROR POLICY
'   Safe default. Returns zero and writes diagnostics to the Immediate Window,
'   so the caller can still try the caption search
'
' DEPENDENCIES
'   IUnknown_GetWindow (shlwapi)
'   M_Window_IsUserFormFrame
'
' NOTES
'   The pointer is passed by value and is not kept: no reference is added or
'   released
'
'   The class check keeps an unexpected answer, such as an inner window of the
'   form, from reaching the styling and positioning code
'
' Author: Daniele Penza
' Updated: 2026-12-29
'-------------------------------------------------------------------------------

#If Mac Then

'-------------------------------------------------------------------------------
' MAC SAFE DEFAULT
'-------------------------------------------------------------------------------
    'Return zero on Mac
        M_Window_ResolveFromObject = 0

#Else

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME             As String = "M_DP_Window.M_Window_ResolveFromObject"

    #If VBA7 Then
        Dim FormHwnd            As LongPtr       'Window reported by the form object
    #Else
        Dim FormHwnd            As Long          'Window reported by the form object
    #End If

    Dim CallResult              As Long          'HRESULT of the window query, zero on success
    Dim ErrorNumber             As Long          'Captured error number
    Dim ErrorDescription        As String        'Captured error description

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
    'Return the safe default unless the form answers
        M_Window_ResolveFromObject = 0
    'Suppress query errors through the local fail-safe path
        On Error GoTo FailSafe

'-------------------------------------------------------------------------------
' ASK THE OBJECT
'-------------------------------------------------------------------------------
    'Ask the form object for its window
        CallResult = IUnknown_GetWindow(VBA.ObjPtr(Frm), FormHwnd)
    'Exit when the object gave no window
        If CallResult <> 0 Then Exit Function
        If FormHwnd = 0 Then Exit Function

'-------------------------------------------------------------------------------
' ACCEPT ONLY A USERFORM FRAME
'-------------------------------------------------------------------------------
    'Return the window when it is a UserForm frame
        If M_Window_IsUserFormFrame(FormHwnd) Then
            M_Window_ResolveFromObject = FormHwnd
        End If

'-------------------------------------------------------------------------------
' EXIT PROCEDURE
'-------------------------------------------------------------------------------
    'Exit after the query
        Exit Function

'-------------------------------------------------------------------------------
' ERROR HANDLER
'-------------------------------------------------------------------------------
FailSafe:
    'Capture the query error number
        ErrorNumber = Err.Number
    'Capture the query error description
        ErrorDescription = Err.Description
    'Return the safe default
        M_Window_ResolveFromObject = 0
    'Write diagnostics only when the query failed with an error
        If ErrorNumber <> 0 Then
            Debug.Print PROC_NAME & _
                " | Error=" & VBA.CStr(ErrorNumber) & _
                " | " & ErrorDescription
        End If
    'Clear the suppressed query error
        Err.Clear

#End If

End Function

#If VBA7 Then
Private Function M_Window_ResolveFromCaption(ByVal FormCaption As String) As LongPtr
#Else
Private Function M_Window_ResolveFromCaption(ByVal FormCaption As String) As Long
#End If

'
'-------------------------------------------------------------------------------
'                          RESOLVE WINDOW FROM CAPTION
'-------------------------------------------------------------------------------
' PURPOSE
'   Returns the only UserForm frame of this Excel process that carries a given
'   caption
'
' WHY THIS EXISTS
'   This is the fallback of M_Window_GetUserFormHwnd. A caption does not
'   identify a form: another copy of the DatePicker, or another Excel process,
'   can show a frame with the same one. Returning the first match would style
'   or move a window that belongs to someone else
'
' INPUTS
'   FormCaption
'     Caption to look for. The caller has already rejected a blank one
'
' RETURNS
'   The matching frame when exactly one exists in this process
'   Zero on Mac, when none matches, when several match, or when the search
'   walks more windows than DP_FRAME_SCAN_LIMIT
'
' BEHAVIOR
'   Walks the top-level windows of both UserForm frame classes that carry the
'   caption, keeps those of the current process and counts them
'
' ERROR POLICY
'   Does not trap. An error reaches the fail-safe path of the caller
'
' DEPENDENCIES
'   FindWindowEx
'   GetWindowThreadProcessId
'   GetCurrentProcessId
'
' NOTES
'   The walk asks Windows for the next match after the previous one. The scan
'   limit ends it if the window order changes underneath and the walk would
'   not finish
'
'   An ambiguous match is reported in the Immediate Window, because it means
'   the form's own answer was not available and no native operation will run
'
' Author: Daniele Penza
' Updated: 2026-12-29
'-------------------------------------------------------------------------------

#If Mac Then

'-------------------------------------------------------------------------------
' MAC SAFE DEFAULT
'-------------------------------------------------------------------------------
    'Return zero on Mac
        M_Window_ResolveFromCaption = 0

#Else

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME             As String = "M_DP_Window.M_Window_ResolveFromCaption"

    #If VBA7 Then
        Dim Candidate           As LongPtr       'Frame currently examined
        Dim MatchHwnd           As LongPtr       'Last frame of this process with the caption
    #Else
        Dim Candidate           As Long          'Frame currently examined
        Dim MatchHwnd           As Long          'Last frame of this process with the caption
    #End If

    Dim FrameClass              As String        'Frame class currently searched
    Dim ClassIndex              As Long          'Index of the frame class
    Dim OwnProcessId            As Long          'Identifier of this Excel process
    Dim WindowProcessId         As Long          'Identifier of the process that owns the candidate
    Dim MatchCount              As Long          'Frames of this process with the caption
    Dim ScanCount               As Long          'Windows walked so far

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
    'Return the safe default unless exactly one frame matches
        M_Window_ResolveFromCaption = 0
    'Read the identifier of this process
        OwnProcessId = GetCurrentProcessId()

'-------------------------------------------------------------------------------
' COUNT THE FRAMES OF THIS PROCESS
'-------------------------------------------------------------------------------
    'Search both UserForm frame classes
        For ClassIndex = 1 To 2
            'Select the frame class of this pass
            If ClassIndex = 1 Then
                FrameClass = DP_FRAME_CLASS_MAIN
            Else
                FrameClass = DP_FRAME_CLASS_ALT
            End If
            'Start from the first top-level frame with the caption
            Candidate = FindWindowEx(0, 0, FrameClass, FormCaption)
            'Walk every further match
            Do While Candidate <> 0
                'Give up when the walk does not end
                ScanCount = ScanCount + 1
                If ScanCount > DP_FRAME_SCAN_LIMIT Then Exit Function
                'Keep the frame only when this process owns it
                WindowProcessId = 0
                GetWindowThreadProcessId Candidate, WindowProcessId
                If WindowProcessId = OwnProcessId Then
                    MatchCount = MatchCount + 1
                    MatchHwnd = Candidate
                End If
                'Move to the next match
                Candidate = FindWindowEx(0, Candidate, FrameClass, FormCaption)
            Loop
        Next ClassIndex

'-------------------------------------------------------------------------------
' RETURN VALUE
'-------------------------------------------------------------------------------
    'Return the frame only when it is the single match
        If MatchCount = 1 Then
            M_Window_ResolveFromCaption = MatchHwnd
        End If
    'Report an ambiguous match, which leaves the form without native operations
        If MatchCount > 1 Then
            Debug.Print PROC_NAME & _
                " | Ambiguous caption | Frames=" & VBA.CStr(MatchCount)
        End If

#End If

End Function

#If VBA7 Then
Private Function M_Window_IsUserFormFrame(ByVal WindowHandle As LongPtr) As Boolean
#Else
Private Function M_Window_IsUserFormFrame(ByVal WindowHandle As Long) As Boolean
#End If

'
'-------------------------------------------------------------------------------
'                           WINDOW IS USERFORM FRAME
'-------------------------------------------------------------------------------
' PURPOSE
'   Returns whether a window has one of the UserForm frame classes
'
' WHY THIS EXISTS
'   The styling and positioning code changes the frame of the form. A handle
'   that names any other window must not reach it
'
' INPUTS
'   WindowHandle
'     Native window handle to classify
'
' RETURNS
'   True when the window class is the UserForm frame class or its alternate
'   False on Mac, for any other class, or when the class cannot be read
'
' BEHAVIOR
'   Reads the window class name and compares it with both frame class names
'
' ERROR POLICY
'   Does not trap. An error reaches the fail-safe path of the caller
'
' DEPENDENCIES
'   GetClassName
'
' NOTES
'   Windows matches class names without regard to case, so the comparison does
'   the same
'
' Author: Daniele Penza
' Updated: 2026-12-29
'-------------------------------------------------------------------------------

#If Mac Then

'-------------------------------------------------------------------------------
' MAC SAFE DEFAULT
'-------------------------------------------------------------------------------
    'Return False on Mac
        M_Window_IsUserFormFrame = False

#Else

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME             As String = "M_DP_Window.M_Window_IsUserFormFrame"

    Dim ClassBuffer             As String        'Buffer that receives the class name
    Dim ClassLength             As Long          'Characters written to the buffer
    Dim ClassName               As String        'Window class name

'-------------------------------------------------------------------------------
' READ THE WINDOW CLASS
'-------------------------------------------------------------------------------
    'Return the safe default unless the class matches
        M_Window_IsUserFormFrame = False
    'Read the class name of the window
        ClassBuffer = VBA.String$(DP_FRAME_CLASS_CHARS, VBA.vbNullChar)
        ClassLength = GetClassName(WindowHandle, ClassBuffer, DP_FRAME_CLASS_CHARS)
    'Exit when the class cannot be read
        If ClassLength <= 0 Then Exit Function
    'Keep the characters that were written
        ClassName = VBA.Left$(ClassBuffer, ClassLength)

'-------------------------------------------------------------------------------
' RETURN VALUE
'-------------------------------------------------------------------------------
    'Return whether the class is one of the UserForm frame classes
        M_Window_IsUserFormFrame = _
            (VBA.StrComp(ClassName, DP_FRAME_CLASS_MAIN, vbTextCompare) = 0) Or _
            (VBA.StrComp(ClassName, DP_FRAME_CLASS_ALT, vbTextCompare) = 0)

#End If

End Function

Public Sub M_Window_MoveFormToMouse( _
    ByVal Frm As Object, _
    Optional ByVal OffsetXPx As Long = 0, _
    Optional ByVal OffsetYPx As Long = 12, _
    Optional ByVal CenterOnMouse As Boolean = False)
'
'-------------------------------------------------------------------------------
'                           WINDOW MOVE FORM TO MOUSE
'-------------------------------------------------------------------------------
' PURPOSE
'   Moves a DatePicker UserForm near the current mouse position on Windows
'
' WHY THIS EXISTS
'   The DatePicker may be shown as a compact modeless popup. Mouse-based
'   positioning keeps the form close to the user's interaction point while
'   clamping the window inside the active monitor work area
'
' INPUTS
'   Frm
'     UserForm instance to move
'
'   OffsetXPx
'     Horizontal offset in pixels from the mouse position
'
'   OffsetYPx
'     Vertical offset in pixels from the mouse position
'
'   CenterOnMouse
'     True to center the form on the mouse position before applying offsets
'     False to use the mouse position as the top-left anchor before offsets
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Exits safely on Mac, when no form is supplied, when WinAPI is unavailable,
'   when the mouse position cannot be read, when the form handle cannot be
'   resolved, when the form rectangle cannot be read, or when the monitor work
'   area cannot be resolved
'
'   On Windows, calculates the desired form position from the mouse position,
'   applies the requested offsets, clamps the result to the nearest monitor work
'   area, and moves the form without resizing, changing z-order, or activating it
'
' ERROR POLICY
'   Best-effort positioning. Unexpected WinAPI, monitor, or form-positioning
'   errors are suppressed and written to the Immediate Window for diagnostics
'
' DEPENDENCIES
'   M_Platform_CanUseWinAPI
'   M_Window_GetUserFormHwnd
'   GetCursorPos
'   GetWindowRect
'   MonitorFromRect
'   GetMonitorInfo
'   SetWindowPos
'   POINTAPI
'   RECT
'   MONITORINFO
'   MONITOR_DEFAULTTONEAREST
'   SWP_NOSIZE
'   SWP_NOZORDER
'   SWP_NOACTIVATE
'   SWP_SHOWWINDOW
'
' NOTES
'   This routine intentionally does nothing on Mac
'
'   This routine uses M_Platform_CanUseWinAPI, not M_Platform_ShouldUseWinAPI,
'   because mouse positioning is a capability-only behavior. Disabling optional
'   WinAPI styling should disable title-bar removal, not mouse positioning.
'
'   Positioning is pixel-based because WinAPI cursor, window, and monitor APIs
'   operate in screen pixels
'
'   The nearest monitor work area is used so the picker remains visible in
'   multi-monitor setups
'
' Author: Daniele Penza
' Updated: 2026-08-21
'-------------------------------------------------------------------------------

#If Mac Then

'-------------------------------------------------------------------------------
' MAC SAFE EXIT
'-------------------------------------------------------------------------------
    'Do nothing on Mac
        Exit Sub

#Else

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME             As String = "M_Window_MoveFormToMouse"

    Dim CursorPoint             As POINTAPI      'Mouse cursor position
    Dim CursorRect              As RECT          'One-pixel cursor rectangle
    Dim FormRect                As RECT          'Current form window rectangle
    Dim MonitorInfoData         As MONITORINFO   'Nearest monitor information

    #If VBA7 Then
        Dim FormHwnd            As LongPtr       'UserForm window handle
        Dim MonitorHandle       As LongPtr       'Nearest monitor handle
    #Else
        Dim FormHwnd            As Long          'UserForm window handle
        Dim MonitorHandle       As Long          'Nearest monitor handle
    #End If

    Dim FormWidthPx             As Long          'Form width in pixels
    Dim FormHeightPx            As Long          'Form height in pixels
    Dim WorkWidthPx             As Long          'Monitor work-area width in pixels
    Dim WorkHeightPx            As Long          'Monitor work-area height in pixels
    Dim TargetX                 As Long          'Target X position in pixels
    Dim TargetY                 As Long          'Target Y position in pixels

    Dim MoveFlags               As Long          'SetWindowPos movement flags

    Dim ErrorNumber             As Long          'Captured error number
    Dim ErrorDescription        As String        'Captured error description

    Dim ApiResult               As Long          'Generic WinAPI Boolean-style result
    Dim LastApiError            As Long          'WinAPI last-error code

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
    'Suppress positioning errors through the local cleanup path
        On Error GoTo CleanExit

'-------------------------------------------------------------------------------
' VALIDATE INPUT
'-------------------------------------------------------------------------------
    'Exit if no form was supplied
        If Frm Is Nothing Then Exit Sub

'-------------------------------------------------------------------------------
' CHECK WINAPI CAPABILITY
'-------------------------------------------------------------------------------
    'Exit when the current platform cannot use WinAPI calls
        If Not M_Platform_CanUseWinAPI Then Exit Sub

'-------------------------------------------------------------------------------
' READ MOUSE POSITION
'-------------------------------------------------------------------------------
    'Exit if the cursor position cannot be read
        If GetCursorPos(CursorPoint) = 0 Then Exit Sub

'-------------------------------------------------------------------------------
' RESOLVE FORM HANDLE
'-------------------------------------------------------------------------------
    'Resolve the native UserForm window handle
        FormHwnd = M_Window_GetUserFormHwnd(Frm)
    'Exit if the form window handle is unavailable
        If FormHwnd = 0 Then Exit Sub

'-------------------------------------------------------------------------------
' READ FORM RECTANGLE
'-------------------------------------------------------------------------------
    'Exit if the form window rectangle cannot be read
        If GetWindowRect(FormHwnd, FormRect) = 0 Then Exit Sub

'-------------------------------------------------------------------------------
' CALCULATE FORM SIZE
'-------------------------------------------------------------------------------
    'Calculate the form width in pixels
        FormWidthPx = FormRect.Right - FormRect.Left
    'Calculate the form height in pixels
        FormHeightPx = FormRect.Bottom - FormRect.Top
    'Exit if resolved form size is invalid
        If FormWidthPx <= 0 Or FormHeightPx <= 0 Then Exit Sub

'-------------------------------------------------------------------------------
' BUILD CURSOR RECTANGLE
'-------------------------------------------------------------------------------
    'Set cursor rectangle left edge
        CursorRect.Left = CursorPoint.X
    'Set cursor rectangle top edge
        CursorRect.Top = CursorPoint.Y
    'Set cursor rectangle right edge
        CursorRect.Right = CursorPoint.X + 1
    'Set cursor rectangle bottom edge
        CursorRect.Bottom = CursorPoint.Y + 1

'-------------------------------------------------------------------------------
' RESOLVE NEAREST MONITOR
'-------------------------------------------------------------------------------
    'Resolve the nearest monitor handle
        MonitorHandle = MonitorFromRect(CursorRect, MONITOR_DEFAULTTONEAREST)
    'Exit if the monitor handle is unavailable
        If MonitorHandle = 0 Then Exit Sub

'-------------------------------------------------------------------------------
' READ MONITOR WORK AREA
'-------------------------------------------------------------------------------
    'Initialize the monitor-info structure size
        MonitorInfoData.cbSize = Len(MonitorInfoData)
    'Exit if monitor information cannot be read
        If GetMonitorInfo(MonitorHandle, MonitorInfoData) = 0 Then Exit Sub

'-------------------------------------------------------------------------------
' CALCULATE WORK AREA SIZE
'-------------------------------------------------------------------------------
    'Calculate the monitor work-area width
        WorkWidthPx = MonitorInfoData.rcWork.Right - MonitorInfoData.rcWork.Left
    'Calculate the monitor work-area height
        WorkHeightPx = MonitorInfoData.rcWork.Bottom - MonitorInfoData.rcWork.Top
    'Exit if monitor work area is invalid
        If WorkWidthPx <= 0 Or WorkHeightPx <= 0 Then Exit Sub

'-------------------------------------------------------------------------------
' CALCULATE TARGET POSITION
'-------------------------------------------------------------------------------
    'Use the mouse position as the default top-left anchor
        TargetX = CursorPoint.X + OffsetXPx
    'Use the mouse position as the default top-left anchor
        TargetY = CursorPoint.Y + OffsetYPx
    'Center the form on the mouse when requested
        If CenterOnMouse Then
            TargetX = CursorPoint.X - (FormWidthPx \ 2) + OffsetXPx
            TargetY = CursorPoint.Y - (FormHeightPx \ 2) + OffsetYPx
        End If

'-------------------------------------------------------------------------------
' CLAMP TARGET X POSITION
'-------------------------------------------------------------------------------
    'Anchor X to the work-area left edge when the form is wider than the work area
        If FormWidthPx >= WorkWidthPx Then
            TargetX = MonitorInfoData.rcWork.Left
    'Clamp X to the work-area left edge
        ElseIf TargetX < MonitorInfoData.rcWork.Left Then
            TargetX = MonitorInfoData.rcWork.Left
    'Clamp X to the work-area right edge
        ElseIf TargetX + FormWidthPx > MonitorInfoData.rcWork.Right Then
            TargetX = MonitorInfoData.rcWork.Right - FormWidthPx
        End If

'-------------------------------------------------------------------------------
' CLAMP TARGET Y POSITION
'-------------------------------------------------------------------------------
    'Anchor Y to the work-area top edge when the form is taller than the work area
        If FormHeightPx >= WorkHeightPx Then
            TargetY = MonitorInfoData.rcWork.Top
    'Clamp Y to the work-area top edge
        ElseIf TargetY < MonitorInfoData.rcWork.Top Then
            TargetY = MonitorInfoData.rcWork.Top
    'Clamp Y to the work-area bottom edge
        ElseIf TargetY + FormHeightPx > MonitorInfoData.rcWork.Bottom Then
            TargetY = MonitorInfoData.rcWork.Bottom - FormHeightPx
        End If

'-------------------------------------------------------------------------------
' MOVE FORM
'-------------------------------------------------------------------------------
    'Build movement flags
        MoveFlags = SWP_NOSIZE Or SWP_NOZORDER Or SWP_NOACTIVATE Or SWP_SHOWWINDOW
    'Clear the WinAPI last-error state before moving the form
        SetLastError 0
    'Move the form without resizing, changing z-order, or activating it
        ApiResult = SetWindowPos(FormHwnd, 0, TargetX, TargetY, 0, 0, MoveFlags)
    'Diagnose SetWindowPos return-code failure
        If ApiResult = 0 Then
            LastApiError = Err.LastDllError
            Debug.Print PROC_NAME & _
                " | Step=Move form" & _
                " | Api=SetWindowPos" & _
                " | LastError=" & VBA.CStr(LastApiError)
        End If

'-------------------------------------------------------------------------------
' CLEAN EXIT
'-------------------------------------------------------------------------------
CleanExit:
    'Capture any suppressed error number
        ErrorNumber = Err.Number
    'Capture any suppressed error description
        ErrorDescription = Err.Description
    'Write diagnostics only when mouse positioning failed
        If ErrorNumber <> 0 Then
            Debug.Print PROC_NAME & _
                " | Error=" & VBA.CStr(ErrorNumber) & _
                " | " & ErrorDescription
        End If
    'Clear any suppressed positioning error
        Err.Clear
    'Restore normal error handling
        On Error GoTo 0

#End If

End Sub
