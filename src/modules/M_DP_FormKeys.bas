Attribute VB_Name = "M_DP_FormKeys"

Option Explicit
Option Private Module

'
'-------------------------------------------------------------------------------
' MODULE: M_DP_FormKeys
'-------------------------------------------------------------------------------
' PURPOSE
'   Translates a key pressed in the DatePicker form into one command
'
' WHY THIS EXISTS
'   UserForm_KeyDown mixed key interpretation with the actions themselves.
'   Interpreting the key needs no control, so the rules live here as a
'   table of commands the harness can check without opening the form (#60)
'
' INPUTS
'   None at module level
'
' RETURNS
'   Nothing at module level
'
' BEHAVIOR
'   Provides:
'     - DP_FormKeyCommand, the commands the form can run from the keyboard
'     - M_FormKeys_Resolve, which maps a key, its modifiers and the open
'       panels to a command and its amount
'
' ERROR POLICY
'   None. Unknown keys resolve to DP_FormKey_None
'
' DEPENDENCIES
'   VBA key-code constants (vbKeyEscape, vbKeyLeft, ...)
'
' NOTES
'   Option Private Module keeps these helpers out of other VBA projects and
'   out of the macro dialog. The form runs the command; nothing here reads
'   or changes form state
'
' UPDATED
'   2026-12-05
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' PRIVATE CONSTANTS
'-------------------------------------------------------------------------------
    Private Const DP_FORMKEY_CTRL_MASK             As Integer = 2           'MSForms Ctrl modifier mask
    Private Const DP_FORMKEY_ALT_MASK              As Integer = 4           'MSForms Alt modifier mask
    Private Const DP_FORMKEY_DAYS_PER_WEEK         As Long = 7              'Days moved by Up and Down
    Private Const DP_FORMKEY_MONTHS_PER_YEAR       As Long = 12             'Months moved by Ctrl+PageUp and Ctrl+PageDown

'-------------------------------------------------------------------------------
' PUBLIC ENUMS
'-------------------------------------------------------------------------------
    Public Enum DP_FormKeyCommand
        DP_FormKey_None = 0                     'Not handled; the key is not consumed
        DP_FormKey_HideSettings = 1             'Hide the settings panel
        DP_FormKey_HidePicker = 2               'Hide the month/year picker panel
        DP_FormKey_Close = 3                    'Close the DatePicker
        DP_FormKey_SelectDate = 4               'Select the keyboard date when allowed
        DP_FormKey_MoveDays = 5                 'Move by Amount days
        DP_FormKey_MoveMonths = 6               'Move by Amount months
        DP_FormKey_FirstDayOfMonth = 7          'Move to the first day of the displayed month
        DP_FormKey_LastDayOfMonth = 8           'Move to the last day of the displayed month
        DP_FormKey_ShowMonths = 9               'Open the month picker
        DP_FormKey_ShowYears = 10               'Open the year picker
        DP_FormKey_Today = 11                   'Run the Today action
        DP_FormKey_Now = 12                     'Run the Now action
    End Enum


'
'-------------------------------------------------------------------------------
'
'                                 KEY COMMANDS
'
'-------------------------------------------------------------------------------
'

Public Function M_FormKeys_Resolve( _
    ByVal KeyCode As Long, _
    ByVal Shift As Integer, _
    ByVal SettingsPanelVisible As Boolean, _
    ByVal PickerPanelVisible As Boolean, _
    ByRef Amount As Long) As DP_FormKeyCommand
'
'-------------------------------------------------------------------------------
'                              RESOLVE KEY COMMAND
'-------------------------------------------------------------------------------
' PURPOSE
'   Returns the command a key press runs in the DatePicker form
'
' WHY THIS EXISTS
'   Keeps the keyboard map in one place, separate from the actions
'
' INPUTS
'   KeyCode
'     Key code from UserForm_KeyDown
'
'   Shift
'     Modifier mask from UserForm_KeyDown
'
'   SettingsPanelVisible
'     True when the settings panel is showing
'
'   PickerPanelVisible
'     True when the month/year picker panel is showing
'
'   Amount
'     Receives the days or months to move for DP_FormKey_MoveDays and
'     DP_FormKey_MoveMonths; 0 for every other command
'
' RETURNS
'   The command to run, or DP_FormKey_None when the key is not handled
'
' BEHAVIOR
'   While a panel is showing, only Escape is handled and it hides that
'   panel; the settings panel wins over the picker panel. Otherwise:
'     - Escape closes the picker
'     - Enter and Space select the keyboard date
'     - arrows move one day or one week, unless Alt is pressed
'     - PageUp and PageDown move one month, or one year with Ctrl, unless
'       Alt is pressed
'     - Home and End move to the first and last day of the month, unless
'       Alt is pressed
'     - M, Y, T and N open the month picker, open the year picker, run
'       Today and run Now, only without Ctrl and Alt
'
' ERROR POLICY
'   None
'
' DEPENDENCIES
'   None
'
' NOTES
'   Alt+arrow keys stay unhandled so Excel and Windows keep them
'
' Author: Daniele Penza
' Updated: 2026-12-05
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME         As String = "M_DP_FormKeys.M_FormKeys_Resolve"

    Dim CtrlIsPressed       As Boolean              'True when Ctrl is pressed
    Dim AltIsPressed        As Boolean              'True when Alt is pressed
    Dim LetterAllowed       As Boolean              'True when letter shortcuts may run
    Dim Command             As DP_FormKeyCommand    'Resolved command

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
    'Start with no command and no amount
        Command = DP_FormKey_None
        Amount = 0
    'Read the modifiers
        CtrlIsPressed = ((Shift And DP_FORMKEY_CTRL_MASK) <> 0)
        AltIsPressed = ((Shift And DP_FORMKEY_ALT_MASK) <> 0)
        LetterAllowed = Not CtrlIsPressed And Not AltIsPressed

'-------------------------------------------------------------------------------
' RESOLVE PANEL KEYS
'-------------------------------------------------------------------------------
    'Let a visible panel own the keyboard; only Escape is handled there
        If SettingsPanelVisible Or PickerPanelVisible Then
            If KeyCode = vbKeyEscape Then
                If SettingsPanelVisible Then
                    Command = DP_FormKey_HideSettings
                Else
                    Command = DP_FormKey_HidePicker
                End If
            End If
            M_FormKeys_Resolve = Command
            Exit Function
        End If

'-------------------------------------------------------------------------------
' RESOLVE CALENDAR KEYS
'-------------------------------------------------------------------------------
    'Map the key to a calendar command
        Select Case KeyCode
            Case vbKeyEscape
                Command = DP_FormKey_Close
            Case vbKeyReturn, vbKeySpace
                Command = DP_FormKey_SelectDate
            Case vbKeyLeft, vbKeyRight, vbKeyUp, vbKeyDown
                If Not AltIsPressed Then
                    Command = DP_FormKey_MoveDays
                    Select Case KeyCode
                        Case vbKeyLeft
                            Amount = -1
                        Case vbKeyRight
                            Amount = 1
                        Case vbKeyUp
                            Amount = -DP_FORMKEY_DAYS_PER_WEEK
                        Case Else
                            Amount = DP_FORMKEY_DAYS_PER_WEEK
                    End Select
                End If
            Case vbKeyPageUp, vbKeyPageDown
                If Not AltIsPressed Then
                    Command = DP_FormKey_MoveMonths
                    If CtrlIsPressed Then
                        Amount = DP_FORMKEY_MONTHS_PER_YEAR
                    Else
                        Amount = 1
                    End If
                    If KeyCode = vbKeyPageUp Then Amount = -Amount
                End If
            Case vbKeyHome
                If Not AltIsPressed Then Command = DP_FormKey_FirstDayOfMonth
            Case vbKeyEnd
                If Not AltIsPressed Then Command = DP_FormKey_LastDayOfMonth
            Case vbKeyM
                If LetterAllowed Then Command = DP_FormKey_ShowMonths
            Case vbKeyY
                If LetterAllowed Then Command = DP_FormKey_ShowYears
            Case vbKeyT
                If LetterAllowed Then Command = DP_FormKey_Today
            Case vbKeyN
                If LetterAllowed Then Command = DP_FormKey_Now
            Case Else
                Command = DP_FormKey_None
        End Select

'-------------------------------------------------------------------------------
' RETURN VALUE
'-------------------------------------------------------------------------------
    'Return the command
        M_FormKeys_Resolve = Command

End Function
