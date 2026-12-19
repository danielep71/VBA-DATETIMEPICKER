VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "ThisWorkbook"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = True
Option Explicit

'
'-------------------------------------------------------------------------------
' MODULE: ThisWorkbook (add-in)
'-------------------------------------------------------------------------------
' PURPOSE
'   Workbook lifecycle code of the DATETIMEPICKER add-in package: starts the
'   runtime on open, stops it before close, clears transient UI before
'   printing, keeps the demo workbook's macro notice visible only in saved
'   files, and fits the demo workbook's cover to the window on open.
'
' WHY THIS EXISTS
'   A workbook's document module lives inside the Office package and cannot be
'   imported as a component. Keeping its code here makes the add-in buildable
'   from tracked source only (RELEASING.md section 7, #211).
'
' INPUTS
'   None at module level
'
' RETURNS
'   Nothing at module level
'
' BEHAVIOR
'   Workbook_Open hides the demo sheet and the macro notice, fits the cover to
'   the window, starts the runtime and preloads the picker form. Workbook_BeforeClose hides the demo sheet and
'   stops the runtime. Workbook_BeforePrint closes the picker and removes the
'   grid icons. Workbook_BeforeSave shows the macro notice and
'   Workbook_AfterSave hides it again, so saved files show it (#312)
'
' ERROR POLICY
'   Every handler is best-effort: a failure never blocks opening, closing,
'   printing or saving, and no handler modifies Cancel
'
' DEPENDENCIES
'   DP_DemoSheet_HideVeryHidden
'   M_DemoSheet_SetMacroNotice
'   M_DemoSheet_FitStartSheet
'   DP_Start
'   DP_Preload
'   DP_Stop
'   DP_Close
'   M_GridIcon_PurgeAll
'
' NOTES
'   The macro notice and the cover exist only on the Start sheet of the
'   release demo workbook. In the add-in, and in any other workbook, the notice
'   handlers and the fit do nothing
'
' HOW IT IS USED
'   tools/Build-Addin.ps1 writes everything after the Attribute lines into the
'   new workbook's own ThisWorkbook module. Do not import this file in the VBE:
'   File > Import would create a class module named ThisWorkbook1 instead.
'
' ORIGIN
'   The procedures are those of the published DATETIMEPICKER.v1.2.2.xlam
'   ThisWorkbook module, read with tools/inspect_vba_package.py; only trailing
'   whitespace changed. #312 added the macro notice to Workbook_Open and added
'   Workbook_BeforeSave and Workbook_AfterSave, and the fit of the cover to the
'   window to Workbook_Open.
'
' UPDATED
'   2026-12-19
'-------------------------------------------------------------------------------
'

Private Sub Workbook_Open()

'
'-------------------------------------------------------------------------------
'                                 WORKBOOK OPEN
'-------------------------------------------------------------------------------
' PURPOSE
'   Starts the DatePicker runtime, hides the demo worksheet and the macro
'   notice, and preloads the DatePicker UserForm for immediate later display
'
' WHY THIS EXISTS
'   The DatePicker manager and integrations must be initialized when the
'   workbook opens, while the first UserForm load cost should be paid during
'   startup rather than during the first user click
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Hides the demo sheet on a best-effort basis, hides the Start sheet's macro
'   notice without marking the workbook as changed, zooms the Start sheet so
'   its cover fills the window, starts DatePicker runtime integrations through
'   DP_Start, and preloads the DatePicker form hidden
'
' ERROR POLICY
'   Logs startup failures to the Immediate Window and does not block workbook
'   opening
'
' DEPENDENCIES
'   DP_DemoSheet_HideVeryHidden
'   M_DemoSheet_SetMacroNotice
'   M_DemoSheet_FitStartSheet
'   DP_Start
'   DP_Preload
'
' NOTES
'   Do not duplicate worksheet SelectionChange logic here
'
'   The manager owns Application-level events
'
'   The macro notice says that macros are disabled. This handler runs only
'   when they are enabled, so it hides the notice (#312)
'
'   The fit runs after the notice is hidden, so the zoom is computed for the
'   rows the reader sees
'
' Author: Daniele Penza
' Updated: 2026-12-19
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
    'Enable controlled error handling
        On Error GoTo ErrorHandler

'-------------------------------------------------------------------------------
' HIDE DEMO SHEET
'-------------------------------------------------------------------------------
    'Hide the demo worksheet during normal workbook startup
        DP_DemoSheet_HideVeryHidden

'-------------------------------------------------------------------------------
' HIDE MACRO NOTICE
'-------------------------------------------------------------------------------
    'Hide the Start sheet's macro notice, since macros are running
        M_DemoSheet_SetMacroNotice ThisWorkbook, False

'-------------------------------------------------------------------------------
' FIT COVER TO WINDOW
'-------------------------------------------------------------------------------
    'Zoom the Start sheet so its cover fills this window
        M_DemoSheet_FitStartSheet ThisWorkbook

'-------------------------------------------------------------------------------
' START DATEPICKER
'-------------------------------------------------------------------------------
    'Start DatePicker runtime integrations
        DP_Start

'-------------------------------------------------------------------------------
' PRELOAD DATEPICKER FORM
'-------------------------------------------------------------------------------
    'Preload the DatePicker form hidden for faster first display
        DP_Preload

'-------------------------------------------------------------------------------
' EXIT PROCEDURE
'-------------------------------------------------------------------------------
    'Exit before the error handler
        Exit Sub

'-------------------------------------------------------------------------------
' ERROR HANDLER
'-------------------------------------------------------------------------------
ErrorHandler:
    'Write startup diagnostics without blocking workbook open
        Debug.Print "ThisWorkbook.Workbook_Open" & _
            " | Error=" & VBA.CStr(Err.Number) & _
            " | " & Err.Description

    'Clear the handled startup error
        Err.Clear

End Sub

Private Sub Workbook_BeforeClose(ByRef Cancel As Boolean)

'
'-------------------------------------------------------------------------------
'                             WORKBOOK BEFORE CLOSE
'-------------------------------------------------------------------------------
' PURPOSE
'   Stops the DatePicker runtime and hides the demo worksheet before close
'
' WHY THIS EXISTS
'   DatePicker uses application-wide and transient UI artifacts that should not
'   survive after the workbook project is closed. The demo sheet should also
'   return to its normal very-hidden state
'
' INPUTS
'   Cancel
'     Excel close-cancel flag
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Hides the demo worksheet and delegates DatePicker teardown to DP_Stop
'
' ERROR POLICY
'   Best-effort workbook shutdown. Suppresses teardown failures and does not
'   modify Cancel
'
' DEPENDENCIES
'   DP_DemoSheet_HideVeryHidden
'   DP_Stop
'
' NOTES
'   This routine does not set Cancel
'
' Author: Daniele Penza
' Updated: 2026-05-15
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
    'Suppress shutdown errors
        On Error Resume Next

'-------------------------------------------------------------------------------
' RESPECT EXISTING CANCELLATION
'-------------------------------------------------------------------------------
    'Exit if another process has already cancelled the workbook close
        If Cancel Then Exit Sub

'-------------------------------------------------------------------------------
' HIDE DEMO SHEET
'-------------------------------------------------------------------------------
    'Return the demo worksheet to very hidden state
        DP_DemoSheet_HideVeryHidden

'-------------------------------------------------------------------------------
' STOP DATEPICKER
'-------------------------------------------------------------------------------
    'Stop DatePicker runtime integrations
        DP_Stop

'-------------------------------------------------------------------------------
' EXIT
'-------------------------------------------------------------------------------
    'Clear any suppressed shutdown error
        Err.Clear
    'Restore normal error handling
        On Error GoTo 0

End Sub

Private Sub Workbook_BeforePrint(ByRef Cancel As Boolean)

'
'-------------------------------------------------------------------------------
'                             WORKBOOK BEFORE PRINT
'-------------------------------------------------------------------------------
' PURPOSE
'   Clears transient DatePicker UI before printing
'
' WHY THIS EXISTS
'   Runtime UserForms and worksheet icon shapes should not interfere with print
'   output or page-preview behavior
'
' INPUTS
'   Cancel
'     Excel print-cancel flag
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Closes the DatePicker form and purges grid icons before print
'
' ERROR POLICY
'   Best-effort print cleanup
'
'   Suppresses cleanup failures and does not modify Cancel
'
' DEPENDENCIES
'   DP_Close
'   M_GridIcon_PurgeAll
'
' NOTES
'   cDatePickerManager already handles Application-level WorkbookBeforePrint
'   when the manager is alive. This workbook event is an additional safe fallback
'
' Author: Daniele Penza
' Updated: 2026-05-10
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
    'Suppress print-cleanup errors
        On Error Resume Next

'-------------------------------------------------------------------------------
' RESPECT EXISTING CANCELLATION
'-------------------------------------------------------------------------------
    'Exit if another process has already cancelled the print
        If Cancel Then Exit Sub

'-------------------------------------------------------------------------------
' CLEAR TRANSIENT UI
'-------------------------------------------------------------------------------
    'Close any visible DatePicker form
        DP_Close
    'Purge in-grid icon shapes before print
        M_GridIcon_PurgeAll

'-------------------------------------------------------------------------------
' EXIT
'-------------------------------------------------------------------------------
    'Clear any suppressed cleanup error
        Err.Clear
    'Restore normal error handling
        On Error GoTo 0

End Sub

Private Sub Workbook_BeforeSave(ByVal SaveAsUI As Boolean, ByRef Cancel As Boolean)

'
'-------------------------------------------------------------------------------
'                             WORKBOOK BEFORE SAVE
'-------------------------------------------------------------------------------
' PURPOSE
'   Shows the Start sheet's macro notice before the workbook is saved
'
' WHY THIS EXISTS
'   Workbook_Open hides the notice while macros run. The saved file must still
'   show it, so that a reader who opens the file without macros sees it (#312)
'
' INPUTS
'   SaveAsUI
'     True when Excel shows the Save As dialog. Not used
'
'   Cancel
'     Excel save-cancel flag
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Shows the notice row through M_DemoSheet_SetMacroNotice, unless another
'   handler has already cancelled the save
'
' ERROR POLICY
'   Best-effort. Suppresses errors and does not modify Cancel
'
' DEPENDENCIES
'   M_DemoSheet_SetMacroNotice
'
' NOTES
'   Does nothing in the add-in and in a workbook without the notice.
'   Workbook_AfterSave hides the row again. When the user cancels the Save As
'   dialog, Excel does not run Workbook_AfterSave and the notice stays shown
'   until the workbook is opened again
'
' Author: Daniele Penza
' Updated: 2026-12-19
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
    'Suppress save-preparation errors
        On Error Resume Next

'-------------------------------------------------------------------------------
' RESPECT EXISTING CANCELLATION
'-------------------------------------------------------------------------------
    'Exit if another process has already cancelled the save
        If Cancel Then Exit Sub

'-------------------------------------------------------------------------------
' SHOW MACRO NOTICE
'-------------------------------------------------------------------------------
    'Show the notice, so the saved file carries it
        M_DemoSheet_SetMacroNotice ThisWorkbook, True

'-------------------------------------------------------------------------------
' EXIT
'-------------------------------------------------------------------------------
    'Clear any suppressed error
        Err.Clear
    'Restore normal error handling
        On Error GoTo 0

End Sub

Private Sub Workbook_AfterSave(ByVal Success As Boolean)

'
'-------------------------------------------------------------------------------
'                              WORKBOOK AFTER SAVE
'-------------------------------------------------------------------------------
' PURPOSE
'   Hides the Start sheet's macro notice again after the workbook is saved
'
' WHY THIS EXISTS
'   Workbook_BeforeSave shows the notice for the saved file. Macros are running,
'   so the notice is not true for the open workbook (#312)
'
' INPUTS
'   Success
'     True when the save succeeded
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Hides the notice row through M_DemoSheet_SetMacroNotice, which keeps the
'   saved state: after a successful save the workbook still counts as saved
'
' ERROR POLICY
'   Best-effort. Suppresses errors
'
' DEPENDENCIES
'   M_DemoSheet_SetMacroNotice
'
' NOTES
'   Runs whether or not the save succeeded: the notice is hidden while macros
'   run in either case
'
' Author: Daniele Penza
' Updated: 2026-12-19
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
    'Suppress errors after the save
        On Error Resume Next

'-------------------------------------------------------------------------------
' HIDE MACRO NOTICE
'-------------------------------------------------------------------------------
    'Hide the notice again, keeping the saved state
        M_DemoSheet_SetMacroNotice ThisWorkbook, False

'-------------------------------------------------------------------------------
' EXIT
'-------------------------------------------------------------------------------
    'Clear any suppressed error
        Err.Clear
    'Restore normal error handling
        On Error GoTo 0

End Sub
