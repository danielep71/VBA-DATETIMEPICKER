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
' MODULE: ThisWorkbook (starter workbook)
'-------------------------------------------------------------------------------
' PURPOSE
'   Workbook lifecycle code of the DATETIMEPICKER starter workbook: starts the
'   picker when the workbook opens, stops it before the workbook closes, and
'   clears the picker and its grid icons before saving and printing
'
' WHY THIS EXISTS
'   The starter workbook holds the picker's runtime components and nothing else,
'   so this is the whole code an application needs to run them (#338). It is the
'   start and stop code that README.md documents for an embedded copy
'
' INPUTS
'   None at module level
'
' RETURNS
'   Nothing at module level
'
' BEHAVIOR
'   Workbook_Open starts the runtime. Workbook_BeforeClose stops it.
'   Workbook_BeforeSave and Workbook_BeforePrint close the picker and remove the
'   grid icons, so that neither a saved file nor a printed page contains them
'
' ERROR POLICY
'   Every handler is best-effort: a failure never blocks opening, closing,
'   saving or printing, and no handler modifies Cancel
'
' DEPENDENCIES
'   DP_Start
'   DP_Stop
'   DP_Close
'   M_GridIcon_PurgeAll
'
' NOTES
'   Add your own workbook code to these procedures. A worksheet needs no code:
'   the picker watches the selection of every sheet by itself
'
'   This is ordinary workbook code. In the repository it is kept in
'   src/starter/ThisWorkbook.cls, and tools/Build-Addin.ps1 -Starter writes
'   everything after the Attribute lines into the new workbook's own
'   ThisWorkbook module. Do not import that file in the VBE: File > Import would
'   create a class module named ThisWorkbook1 instead
'
' UPDATED
'   2027-01-01
'-------------------------------------------------------------------------------
'

Private Sub Workbook_Open()

'
'-------------------------------------------------------------------------------
'                                 WORKBOOK OPEN
'-------------------------------------------------------------------------------
' PURPOSE
'   Starts the picker when the workbook opens
'
' WHY THIS EXISTS
'   The right-click entry, the keyboard shortcut and the in-grid icon exist only
'   while the picker's runtime is running
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Calls DP_Start, which loads the settings and starts the integrations
'
' ERROR POLICY
'   Writes a failure to the Immediate Window and does not block opening
'
' DEPENDENCIES
'   DP_Start
'
' NOTES
'   Settings are kept per Windows user and shared by every workbook with the
'   picker. To give this workbook its own, name them before DP_Start, which
'   loads them:
'
'       M_Settings_SetNamespace "MyWorkbook"
'
' Author: Daniele Penza
' Updated: 2027-01-01
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
    'Enable controlled error handling
        On Error GoTo ErrorHandler

'-------------------------------------------------------------------------------
' START THE PICKER
'-------------------------------------------------------------------------------
    'Start the runtime and its integrations
        DP_Start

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
'   Stops the picker before the workbook closes
'
' WHY THIS EXISTS
'   The right-click entry and the keyboard shortcut belong to Excel, not to the
'   workbook, so they would stay behind and call code that is no longer there
'
' INPUTS
'   Cancel
'     Excel close-cancel flag
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Calls DP_Stop, unless another handler has already cancelled the close
'
' ERROR POLICY
'   Best-effort. Suppresses errors and does not modify Cancel
'
' DEPENDENCIES
'   DP_Stop
'
' NOTES
'   Excel asks about unsaved changes after this procedure. When the user cancels
'   there, the workbook stays open with the picker stopped; run DP_Start, or
'   open the workbook again, to start it
'
' Author: Daniele Penza
' Updated: 2027-01-01
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
    'Suppress shutdown errors
        On Error Resume Next

'-------------------------------------------------------------------------------
' RESPECT EXISTING CANCELLATION
'-------------------------------------------------------------------------------
    'Exit if another handler has already cancelled the close
        If Cancel Then Exit Sub

'-------------------------------------------------------------------------------
' STOP THE PICKER
'-------------------------------------------------------------------------------
    'Stop the runtime and remove its registrations
        DP_Stop

'-------------------------------------------------------------------------------
' EXIT
'-------------------------------------------------------------------------------
    'Clear any suppressed error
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
'   Clears the picker and its grid icons before the workbook is saved
'
' WHY THIS EXISTS
'   The in-grid icon is a shape on the worksheet, so it would be saved with it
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
'   Closes the picker and removes the grid icons, unless another handler has
'   already cancelled the save
'
' ERROR POLICY
'   Best-effort. Suppresses errors and does not modify Cancel
'
' DEPENDENCIES
'   DP_Close
'   M_GridIcon_PurgeAll
'
' NOTES
'   The icon comes back at the next selection
'
' Author: Daniele Penza
' Updated: 2027-01-01
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
    'Suppress cleanup errors
        On Error Resume Next

'-------------------------------------------------------------------------------
' RESPECT EXISTING CANCELLATION
'-------------------------------------------------------------------------------
    'Exit if another handler has already cancelled the save
        If Cancel Then Exit Sub

'-------------------------------------------------------------------------------
' CLEAR TRANSIENT UI
'-------------------------------------------------------------------------------
    'Close any visible picker
        DP_Close
    'Remove the in-grid icons
        M_GridIcon_PurgeAll

'-------------------------------------------------------------------------------
' EXIT
'-------------------------------------------------------------------------------
    'Clear any suppressed error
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
'   Clears the picker and its grid icons before the workbook is printed
'
' WHY THIS EXISTS
'   The in-grid icon is a shape on the worksheet, so it would be printed with it
'
' INPUTS
'   Cancel
'     Excel print-cancel flag
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Closes the picker and removes the grid icons, unless another handler has
'   already cancelled the print
'
' ERROR POLICY
'   Best-effort. Suppresses errors and does not modify Cancel
'
' DEPENDENCIES
'   DP_Close
'   M_GridIcon_PurgeAll
'
' NOTES
'   The running picker also does this by itself. This procedure covers a print
'   while it is stopped
'
' Author: Daniele Penza
' Updated: 2027-01-01
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
    'Suppress cleanup errors
        On Error Resume Next

'-------------------------------------------------------------------------------
' RESPECT EXISTING CANCELLATION
'-------------------------------------------------------------------------------
    'Exit if another handler has already cancelled the print
        If Cancel Then Exit Sub

'-------------------------------------------------------------------------------
' CLEAR TRANSIENT UI
'-------------------------------------------------------------------------------
    'Close any visible picker
        DP_Close
    'Remove the in-grid icons
        M_GridIcon_PurgeAll

'-------------------------------------------------------------------------------
' EXIT
'-------------------------------------------------------------------------------
    'Clear any suppressed error
        Err.Clear
    'Restore normal error handling
        On Error GoTo 0

End Sub
