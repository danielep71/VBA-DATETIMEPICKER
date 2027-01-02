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
'     - M_FormKeys_GetSettingsFocusName, which returns the next control in the
'       focus order of a settings page
'
' ERROR POLICY
'   None. Unknown keys resolve to DP_FormKey_None
'
' DEPENDENCIES
'   VBA key-code constants (vbKeyEscape, vbKeyLeft, ...)
'   M_DP_FormLayout (DP_PICKER_ITEM_COUNT, DP_PICKER_ITEMS_PER_ROW)
'
' NOTES
'   Option Private Module keeps these helpers out of other VBA projects and
'   out of the macro dialog. The form runs the command; nothing here reads
'   or changes form state
'
' UPDATED
'   2027-01-02
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' PRIVATE CONSTANTS
'-------------------------------------------------------------------------------
    Private Const DP_FORMKEY_SHIFT_MASK            As Integer = 1           'MSForms Shift modifier mask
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
        DP_FormKey_ShowSettings = 13            'Open the settings panel
        DP_FormKey_MovePickerItem = 14          'Move by Amount items in the month/year picker
        DP_FormKey_ChoosePickerItem = 15        'Choose the highlighted month or year
        DP_FormKey_MoveSettingsFocus = 16       'Move the settings focus by Amount controls
        DP_FormKey_MoveSettingsPage = 17        'Move by Amount settings pages
        DP_FormKey_SaveSettings = 18            'Save the settings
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
'     Receives the days, months, items, controls or pages to move for the
'     DP_FormKey_Move* commands; 0 for every other command
'
' RETURNS
'   The command to run, or DP_FormKey_None when the key is not handled
'
' BEHAVIOR
'   While a panel is showing it owns the keyboard, and the settings panel wins
'   over the picker panel.
'
'   Settings panel:
'     - Escape hides it and Enter saves
'     - Tab and Down move to the next control, Shift+Tab and Up to the
'       previous one
'     - Ctrl+PageUp and Ctrl+PageDown change page
'
'   Month/year picker panel:
'     - Escape hides it, Enter and Space choose the highlighted item
'     - arrows move one item or one row
'     - PageUp and PageDown move twelve items, which is one page of years
'
'   Calendar:
'     - Escape closes the picker
'     - Enter and Space select the keyboard date
'     - arrows move one day or one week, unless Alt is pressed
'     - PageUp and PageDown move one month, or one year with Ctrl, unless
'       Alt is pressed
'     - Home and End move to the first and last day of the month, unless
'       Alt is pressed
'     - M, Y, S, T and N open the month picker, the year picker and the
'       settings, run Today and run Now, only without Ctrl and Alt
'
' ERROR POLICY
'   None
'
' DEPENDENCIES
'   DP_PICKER_ITEM_COUNT, DP_PICKER_ITEMS_PER_ROW
'
' NOTES
'   Alt+arrow keys stay unhandled so Excel and Windows keep them; Alt+Down
'   opens the list of a settings ComboBox
'
'   Space stays unhandled in the settings panel, where the focused check box
'   toggles on its own
'
' Author: Daniele Penza
' Updated: 2027-01-02
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME         As String = "M_DP_FormKeys.M_FormKeys_Resolve"

    Dim ShiftIsPressed      As Boolean              'True when Shift is pressed
    Dim CtrlIsPressed       As Boolean              'True when Ctrl is pressed
    Dim AltIsPressed        As Boolean              'True when Alt is pressed
    Dim LetterAllowed       As Boolean              'True without Ctrl and Alt, as letter shortcuts need
    Dim Command             As DP_FormKeyCommand    'Resolved command

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
    'Start with no command and no amount
        Command = DP_FormKey_None
        Amount = 0
    'Read the modifiers
        ShiftIsPressed = ((Shift And DP_FORMKEY_SHIFT_MASK) <> 0)
        CtrlIsPressed = ((Shift And DP_FORMKEY_CTRL_MASK) <> 0)
        AltIsPressed = ((Shift And DP_FORMKEY_ALT_MASK) <> 0)
        LetterAllowed = Not CtrlIsPressed And Not AltIsPressed

'-------------------------------------------------------------------------------
' RESOLVE SETTINGS KEYS
'-------------------------------------------------------------------------------
    'Let a visible settings panel own the keyboard
        If SettingsPanelVisible Then
            Select Case KeyCode
                Case vbKeyEscape
                    Command = DP_FormKey_HideSettings
                Case vbKeyReturn
                    If LetterAllowed Then Command = DP_FormKey_SaveSettings
                Case vbKeyTab
                    If LetterAllowed Then
                        Command = DP_FormKey_MoveSettingsFocus
                        If ShiftIsPressed Then
                            Amount = -1
                        Else
                            Amount = 1
                        End If
                    End If
                Case vbKeyUp, vbKeyDown
                    If LetterAllowed Then
                        Command = DP_FormKey_MoveSettingsFocus
                        If KeyCode = vbKeyUp Then
                            Amount = -1
                        Else
                            Amount = 1
                        End If
                    End If
                Case vbKeyPageUp, vbKeyPageDown
                    If CtrlIsPressed And Not AltIsPressed Then
                        Command = DP_FormKey_MoveSettingsPage
                        If KeyCode = vbKeyPageUp Then
                            Amount = -1
                        Else
                            Amount = 1
                        End If
                    End If
                Case Else
                    Command = DP_FormKey_None
            End Select
            M_FormKeys_Resolve = Command
            Exit Function
        End If

'-------------------------------------------------------------------------------
' RESOLVE PICKER PANEL KEYS
'-------------------------------------------------------------------------------
    'Let a visible month/year picker panel own the keyboard
        If PickerPanelVisible Then
            Select Case KeyCode
                Case vbKeyEscape
                    Command = DP_FormKey_HidePicker
                Case vbKeyReturn, vbKeySpace
                    Command = DP_FormKey_ChoosePickerItem
                Case vbKeyLeft, vbKeyRight, vbKeyUp, vbKeyDown, vbKeyPageUp, vbKeyPageDown
                    If Not AltIsPressed Then
                        Command = DP_FormKey_MovePickerItem
                        Select Case KeyCode
                            Case vbKeyLeft
                                Amount = -1
                            Case vbKeyRight
                                Amount = 1
                            Case vbKeyUp
                                Amount = -DP_PICKER_ITEMS_PER_ROW
                            Case vbKeyDown
                                Amount = DP_PICKER_ITEMS_PER_ROW
                            Case vbKeyPageUp
                                Amount = -DP_PICKER_ITEM_COUNT
                            Case Else
                                Amount = DP_PICKER_ITEM_COUNT
                        End Select
                    End If
                Case Else
                    Command = DP_FormKey_None
            End Select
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
            Case vbKeyS
                If LetterAllowed Then Command = DP_FormKey_ShowSettings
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

Public Function M_FormKeys_GetSettingsFocusName( _
    ByVal PageIndex As Long, _
    ByVal CurrentName As String, _
    ByVal Amount As Long) As String
'
'-------------------------------------------------------------------------------
'                            GET SETTINGS FOCUS NAME
'-------------------------------------------------------------------------------
' PURPOSE
'   Returns the control that takes the focus on a settings page
'
' WHY THIS EXISTS
'   MSForms keeps a tab order per container and cannot focus the labels that
'   stand for tabs and buttons. One list gives the same order on every build
'   and can be checked without opening the form (#29)
'
' INPUTS
'   PageIndex
'     Zero-based settings page: 0 Display, 1 Behavior, 2 Integration
'
'   CurrentName
'     Name of the focused control, or an empty string when none is
'
'   Amount
'     Controls to move, negative to go back
'
' RETURNS
'   The control name, or an empty string for an unknown page
'
' BEHAVIOR
'   Lists the controls of a page from top to bottom and wraps at both ends.
'   When CurrentName is not on the page, returns the first control, or the last
'   one when Amount is negative
'
' ERROR POLICY
'   None
'
' DEPENDENCIES
'   None
'
' NOTES
'   The names are the ones UF_SettingsPanel_Build gives its controls. The
'   UISmoke suite checks that every input control of a page is listed
'
' Author: Daniele Penza
' Updated: 2027-01-02
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME         As String = "M_DP_FormKeys.M_FormKeys_GetSettingsFocusName"

    Dim FocusNames          As Variant              'Control names of the page, in focus order
    Dim ControlCount        As Long                 'Controls on the page
    Dim Position            As Long                 'Zero-based position in the focus order
    Dim Index               As Long                 'Focus-order index

'-------------------------------------------------------------------------------
' RESOLVE FOCUS ORDER
'-------------------------------------------------------------------------------
    'List the controls of the page from top to bottom
        Select Case PageIndex
            Case 0
                FocusNames = Array( _
                    "Cbo_SettingsFirstDay", _
                    "Chk_SettingsUseLocalNames", _
                    "Chk_SettingsLiveClock", _
                    "Chk_SettingsCompactLayout", _
                    "Chk_SettingsHighlightWeekends")
            Case 1
                FocusNames = Array( _
                    "Chk_SettingsAllowOutsideMonth", _
                    "Chk_SettingsCloseAfterSelection")
            Case 2
                FocusNames = Array( _
                    "Chk_SettingsRightClickMenu", _
                    "Chk_SettingsInGridIcon", _
                    "Chk_SettingsOpenOnDoubleClick", _
                    "Chk_SettingsWinAPIStyling")
            Case Else
                M_FormKeys_GetSettingsFocusName = VBA.vbNullString
                Exit Function
        End Select

'-------------------------------------------------------------------------------
' FIND CURRENT CONTROL
'-------------------------------------------------------------------------------
    'Look for the focused control on this page
        ControlCount = UBound(FocusNames) - LBound(FocusNames) + 1
        Position = -1
        For Index = 0 To ControlCount - 1
            If VBA.StrComp(FocusNames(Index), CurrentName, vbTextCompare) = 0 Then
                Position = Index
                Exit For
            End If
        Next Index

'-------------------------------------------------------------------------------
' MOVE
'-------------------------------------------------------------------------------
    'Enter the page at its near end, or move and wrap at both ends
        If Position < 0 Then
            If Amount < 0 Then
                Position = ControlCount - 1
            Else
                Position = 0
            End If
        Else
            Position = (Position + Amount) Mod ControlCount
            If Position < 0 Then Position = Position + ControlCount
        End If

'-------------------------------------------------------------------------------
' RETURN VALUE
'-------------------------------------------------------------------------------
    'Return the control name
        M_FormKeys_GetSettingsFocusName = FocusNames(Position)

End Function
