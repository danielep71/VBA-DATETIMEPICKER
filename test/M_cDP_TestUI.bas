Attribute VB_Name = "M_cDP_TestUI"

Option Explicit
Option Private Module

'
'-------------------------------------------------------------------------------
' MODULE: M_cDP_TestUI
'-------------------------------------------------------------------------------
' PURPOSE
'   Holds the calendar-grid, form-key, form-layout, settings-panel, form-bridge,
'   date-selection and UI smoke regression suites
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
'   M_DP_Picker
'   M_DP_FormBridge
'   M_DP_DateGrid
'   M_DP_FormKeys
'   M_DP_FormLayout
'   M_DP_SettingsPanel
'   UF_DatePicker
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
'   2027-01-05
'-------------------------------------------------------------------------------


'
'-------------------------------------------------------------------------------
'
'                                   UI SUITES
'
'-------------------------------------------------------------------------------
'

Public Sub TST_DP_RunSuite_DateGrid()

'
'-------------------------------------------------------------------------------
'                                DATE GRID SUITE
'-------------------------------------------------------------------------------
' PURPOSE
'   Validates the calendar-grid date rules the form takes from M_DP_DateGrid
'
' WHY THIS EXISTS
'   The display-month range, the month shifts, the first visible date, the
'   highlighted date and the day-cell state decide what the calendar shows.
'   They moved out of UF_DatePicker so they can be checked without opening the
'   form (#60)
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Checks the display-month guard at each edge, month shifts across year
'   boundaries and past the renderable range, the first visible date for
'   Sunday and Monday weeks, the highlighted-date priority and the day-cell
'   flags with and without outside-month selection
'
' ERROR POLICY
'   Records suite-level failures and continues
'
' DEPENDENCIES
'   M_DateGrid_ValidateDisplayMonth
'   M_DateGrid_ShiftDisplayMonth
'   M_DateGrid_GetFirstVisibleDate
'   M_DateGrid_ResolveHighlightedDate
'   M_DateGrid_GetDayCellState
'   TST_DP_FormServiceError
'
' NOTES
'   The suite changes gDP_AllowOutsideMonthSelection and restores it on exit
'
' Author: Daniele Penza
' Updated: 2026-12-05
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME             As String = "M_cDP_TestUI.TST_DP_RunSuite_DateGrid" 'Current procedure name

    Dim DisplayYear             As Long                 'Display year moved by a shift
    Dim DisplayMonth            As Long                 'Display month moved by a shift
    Dim HighlightedDate         As Date                 'Resolved highlighted date
    Dim HasHighlighted          As Boolean              'True when a date is highlighted
    Dim CellState               As DP_DayCellState      'Resolved day-cell state
    Dim OriginalAllowOutside    As Boolean              'Outside-month setting before the suite

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
    'Set the current suite name
        gTST_DP_CurrentSuite = "DateGrid"
    'Enable suite-level error handling
        On Error GoTo SuiteFail
    'Remember the outside-month setting the cell-state checks change
        OriginalAllowOutside = gDP_AllowOutsideMonthSelection

'-------------------------------------------------------------------------------
' DISPLAY-MONTH GUARD
'-------------------------------------------------------------------------------
    'Accept an ordinary month and the first and last complete grids
        TST_DP_AssertEqualsLong "Display month May 2026 is accepted", _
            0, TST_DP_FormServiceError("ValidateMay2026")
        TST_DP_AssertEqualsLong "Display month February 100 is accepted", _
            0, TST_DP_FormServiceError("ValidateFebruary100")
        TST_DP_AssertEqualsLong "Display month November 9999 is accepted", _
            0, TST_DP_FormServiceError("ValidateNovember9999")
    'Reject years and months outside the range
        TST_DP_AssertEqualsLong "Display year 99 raises 513", _
            vbObjectError + 513, TST_DP_FormServiceError("ValidateYear99")
        TST_DP_AssertEqualsLong "Display year 10000 raises 513", _
            vbObjectError + 513, TST_DP_FormServiceError("ValidateYear10000")
        TST_DP_AssertEqualsLong "Display month 0 raises 514", _
            vbObjectError + 514, TST_DP_FormServiceError("ValidateMonth0")
        TST_DP_AssertEqualsLong "Display month 13 raises 514", _
            vbObjectError + 514, TST_DP_FormServiceError("ValidateMonth13")
    'Reject the two months that cannot render a complete grid
        TST_DP_AssertEqualsLong "January 100 raises 515", _
            vbObjectError + 515, TST_DP_FormServiceError("ValidateJanuary100")
        TST_DP_AssertEqualsLong "December 9999 raises 516", _
            vbObjectError + 516, TST_DP_FormServiceError("ValidateDecember9999")

'-------------------------------------------------------------------------------
' MONTH SHIFTS
'-------------------------------------------------------------------------------
    'Move forward across a year boundary
        DisplayYear = 2026
        DisplayMonth = 12
        M_DateGrid_ShiftDisplayMonth DisplayYear, DisplayMonth, 1
        TST_DP_AssertEqualsLong "December 2026 plus one month is in 2027", 2027, DisplayYear
        TST_DP_AssertEqualsLong "December 2026 plus one month is January", 1, DisplayMonth
    'Move back across a year boundary
        DisplayYear = 2026
        DisplayMonth = 1
        M_DateGrid_ShiftDisplayMonth DisplayYear, DisplayMonth, -1
        TST_DP_AssertEqualsLong "January 2026 minus one month is in 2025", 2025, DisplayYear
        TST_DP_AssertEqualsLong "January 2026 minus one month is December", 12, DisplayMonth
    'Move by a whole year
        DisplayYear = 2026
        DisplayMonth = 5
        M_DateGrid_ShiftDisplayMonth DisplayYear, DisplayMonth, 12
        TST_DP_AssertEqualsLong "May 2026 plus twelve months is in 2027", 2027, DisplayYear
        TST_DP_AssertEqualsLong "May 2026 plus twelve months is May", 5, DisplayMonth
    'Move back over more than two years
        DisplayYear = 2026
        DisplayMonth = 5
        M_DateGrid_ShiftDisplayMonth DisplayYear, DisplayMonth, -25
        TST_DP_AssertEqualsLong "May 2026 minus 25 months is in 2024", 2024, DisplayYear
        TST_DP_AssertEqualsLong "May 2026 minus 25 months is April", 4, DisplayMonth
    'Refuse a shift past the last renderable month and keep the period
        DisplayYear = 9999
        DisplayMonth = 11
        TST_DP_AssertEqualsLong "A shift to December 9999 raises 516", _
            vbObjectError + 516, _
            TST_DP_FormServiceError("ShiftForward", DisplayYear, DisplayMonth)
        TST_DP_AssertEqualsLong "A refused forward shift keeps the year", 9999, DisplayYear
        TST_DP_AssertEqualsLong "A refused forward shift keeps the month", 11, DisplayMonth
    'Refuse a shift before the first renderable month and keep the period
        DisplayYear = 100
        DisplayMonth = 2
        TST_DP_AssertEqualsLong "A shift to January 100 raises 515", _
            vbObjectError + 515, _
            TST_DP_FormServiceError("ShiftBack", DisplayYear, DisplayMonth)
        TST_DP_AssertEqualsLong "A refused back shift keeps the year", 100, DisplayYear
        TST_DP_AssertEqualsLong "A refused back shift keeps the month", 2, DisplayMonth

'-------------------------------------------------------------------------------
' FIRST VISIBLE DATE
'-------------------------------------------------------------------------------
    'Start the grid of a month beginning on Friday in the week before
        TST_DP_AssertDateEquals "May 2026 Sunday grid starts on 26 April", _
            VBA.DateSerial(2026, 4, 26), _
            M_DateGrid_GetFirstVisibleDate(2026, 5, vbSunday)
        TST_DP_AssertDateEquals "May 2026 Monday grid starts on 27 April", _
            VBA.DateSerial(2026, 4, 27), _
            M_DateGrid_GetFirstVisibleDate(2026, 5, vbMonday)
    'Start the Sunday grid of a month beginning on Sunday on its first day
        TST_DP_AssertDateEquals "February 2026 Sunday grid starts on 1 February", _
            VBA.DateSerial(2026, 2, 1), _
            M_DateGrid_GetFirstVisibleDate(2026, 2, vbSunday)
        TST_DP_AssertDateEquals "February 2026 Monday grid starts on 26 January", _
            VBA.DateSerial(2026, 1, 26), _
            M_DateGrid_GetFirstVisibleDate(2026, 2, vbMonday)
    'Reject an invalid month and a first day other than Sunday or Monday
        TST_DP_AssertEqualsLong "First visible date of month 13 raises 514", _
            vbObjectError + 514, TST_DP_FormServiceError("FirstVisibleMonth13")
        TST_DP_AssertEqualsLong "First visible date of a Tuesday week raises 517", _
            vbObjectError + 517, TST_DP_FormServiceError("FirstVisibleTuesday")

'-------------------------------------------------------------------------------
' HIGHLIGHTED DATE
'-------------------------------------------------------------------------------
    'Prefer the keyboard date and drop its time
        HasHighlighted = M_DateGrid_ResolveHighlightedDate( _
            True, VBA.DateSerial(2026, 5, 10) + VBA.TimeSerial(14, 30, 0), _
            True, VBA.DateSerial(2026, 5, 20), _
            HighlightedDate)
        TST_DP_AssertTrue "The keyboard date is highlighted", HasHighlighted
        TST_DP_AssertDateEquals "The keyboard date wins without its time", _
            VBA.DateSerial(2026, 5, 10), HighlightedDate
    'Fall back to the selected date
        HasHighlighted = M_DateGrid_ResolveHighlightedDate( _
            False, VBA.DateSerial(2026, 5, 10), _
            True, VBA.DateSerial(2026, 5, 20) + VBA.TimeSerial(8, 0, 0), _
            HighlightedDate)
        TST_DP_AssertTrue "The selected date is highlighted", HasHighlighted
        TST_DP_AssertDateEquals "The selected date is used without its time", _
            VBA.DateSerial(2026, 5, 20), HighlightedDate
    'Highlight nothing without either date
        HasHighlighted = M_DateGrid_ResolveHighlightedDate( _
            False, VBA.DateSerial(2026, 5, 10), _
            False, VBA.DateSerial(2026, 5, 20), _
            HighlightedDate)
        TST_DP_AssertFalse "No keyboard or selected date highlights nothing", HasHighlighted

'-------------------------------------------------------------------------------
' DAY-CELL STATE
'-------------------------------------------------------------------------------
    'Describe a highlighted Sunday inside the displayed month
        gDP_AllowOutsideMonthSelection = False
        CellState = M_DateGrid_GetDayCellState( _
            VBA.DateSerial(2026, 5, 10), 2026, 5, _
            VBA.DateSerial(2026, 5, 15), True, VBA.DateSerial(2026, 5, 10))
        TST_DP_AssertFalse "An in-month cell is not outside the month", CellState.IsOutsideMonth
        TST_DP_AssertFalse "A cell other than today is not today", CellState.IsToday
        TST_DP_AssertTrue "The highlighted cell is selected", CellState.IsSelected
        TST_DP_AssertTrue "An in-month cell is selectable", CellState.IsSelectable
        TST_DP_AssertTrue "A Sunday cell is a weekend", CellState.IsWeekend
    'Describe today's weekday cell
        CellState = M_DateGrid_GetDayCellState( _
            VBA.DateSerial(2026, 5, 15), 2026, 5, _
            VBA.DateSerial(2026, 5, 15), True, VBA.DateSerial(2026, 5, 10))
        TST_DP_AssertTrue "Today's cell is today", CellState.IsToday
        TST_DP_AssertFalse "A cell that is not highlighted is not selected", CellState.IsSelected
        TST_DP_AssertFalse "A Friday cell is not a weekend", CellState.IsWeekend
    'Ignore the highlighted date when nothing is highlighted
        CellState = M_DateGrid_GetDayCellState( _
            VBA.DateSerial(2026, 5, 10), 2026, 5, _
            VBA.DateSerial(2026, 5, 15), False, VBA.DateSerial(2026, 5, 10))
        TST_DP_AssertFalse "Without a highlighted date no cell is selected", CellState.IsSelected
    'Block an outside-month cell unless outside-month selection is allowed
        CellState = M_DateGrid_GetDayCellState( _
            VBA.DateSerial(2026, 4, 30), 2026, 5, _
            VBA.DateSerial(2026, 5, 15), False, VBA.DateSerial(2026, 5, 10))
        TST_DP_AssertTrue "30 April is outside May", CellState.IsOutsideMonth
        TST_DP_AssertFalse "An outside-month cell is blocked by default", CellState.IsSelectable
        gDP_AllowOutsideMonthSelection = True
        CellState = M_DateGrid_GetDayCellState( _
            VBA.DateSerial(2026, 4, 30), 2026, 5, _
            VBA.DateSerial(2026, 5, 15), False, VBA.DateSerial(2026, 5, 10))
        TST_DP_AssertTrue "An outside-month cell is selectable when allowed", CellState.IsSelectable

'-------------------------------------------------------------------------------
' EXIT PROCEDURE
'-------------------------------------------------------------------------------
SuiteExit:
    'Restore the outside-month setting
        gDP_AllowOutsideMonthSelection = OriginalAllowOutside
    'Exit after the suite completes
        Exit Sub

'-------------------------------------------------------------------------------
' ERROR HANDLER
'-------------------------------------------------------------------------------
SuiteFail:
    'Record the suite-level failure and clear the error
        TST_DP_RecordFail "DateGrid suite failed", _
            "Error " & VBA.CStr(Err.Number) & " - " & Err.Description
        Err.Clear
    'Restore the outside-month setting regardless
        Resume SuiteExit

End Sub

Public Sub TST_DP_RunSuite_FormKeys()

'
'-------------------------------------------------------------------------------
'                                FORM KEYS SUITE
'-------------------------------------------------------------------------------
' PURPOSE
'   Validates the keyboard map the form takes from M_DP_FormKeys
'
' WHY THIS EXISTS
'   UserForm_KeyDown now runs the command M_FormKeys_Resolve returns. The map,
'   its modifiers and the panel rules are checked here without opening the
'   form (#60). So is the focus order of the settings pages (#29)
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Checks every handled key, the Shift, Ctrl and Alt rules, the panel rules,
'   that an unknown key resolves to no command, and the order, the wrap and the
'   entry of the settings focus
'
' ERROR POLICY
'   Records suite-level failures and continues
'
' DEPENDENCIES
'   TST_DP_AssertFormKey
'   M_FormKeys_GetSettingsFocusName
'
' NOTES
'   MSForms reports Shift as 1, Ctrl as 2 and Alt as 4
'
' Author: Daniele Penza
' Updated: 2027-01-02
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME             As String = "M_cDP_TestUI.TST_DP_RunSuite_FormKeys" 'Current procedure name

    Const NO_MODIFIER           As Integer = 0          'No modifier pressed
    Const SHIFT_MASK            As Integer = 1          'MSForms Shift mask
    Const CTRL_MASK             As Integer = 2          'MSForms Ctrl mask
    Const ALT_MASK              As Integer = 4          'MSForms Alt mask

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
    'Set the current suite name
        gTST_DP_CurrentSuite = "FormKeys"
    'Enable suite-level error handling
        On Error GoTo SuiteFail

'-------------------------------------------------------------------------------
' PANEL KEYS
'-------------------------------------------------------------------------------
    'Let Escape hide the open panel, the settings panel first
        TST_DP_AssertFormKey "Escape hides the settings panel", _
            vbKeyEscape, NO_MODIFIER, True, False, DP_FormKey_HideSettings, 0
        TST_DP_AssertFormKey "Escape hides the settings panel over the picker", _
            vbKeyEscape, NO_MODIFIER, True, True, DP_FormKey_HideSettings, 0
        TST_DP_AssertFormKey "Escape hides the picker panel", _
            vbKeyEscape, NO_MODIFIER, False, True, DP_FormKey_HidePicker, 0
    'Ignore calendar keys while a panel is open
        TST_DP_AssertFormKey "Left is ignored under the settings panel", _
            vbKeyLeft, NO_MODIFIER, True, False, DP_FormKey_None, 0
        TST_DP_AssertFormKey "M is ignored under the picker panel", _
            vbKeyM, NO_MODIFIER, False, True, DP_FormKey_None, 0

'-------------------------------------------------------------------------------
' SETTINGS PANEL KEYS
'-------------------------------------------------------------------------------
    'Save, move the focus and change page
        TST_DP_AssertFormKey "Enter saves the settings", _
            vbKeyReturn, NO_MODIFIER, True, False, DP_FormKey_SaveSettings, 0
        TST_DP_AssertFormKey "Tab moves to the next setting", _
            vbKeyTab, NO_MODIFIER, True, False, DP_FormKey_MoveSettingsFocus, 1
        TST_DP_AssertFormKey "Shift+Tab moves to the previous setting", _
            vbKeyTab, SHIFT_MASK, True, False, DP_FormKey_MoveSettingsFocus, -1
        TST_DP_AssertFormKey "Down moves to the next setting", _
            vbKeyDown, NO_MODIFIER, True, False, DP_FormKey_MoveSettingsFocus, 1
        TST_DP_AssertFormKey "Up moves to the previous setting", _
            vbKeyUp, NO_MODIFIER, True, False, DP_FormKey_MoveSettingsFocus, -1
        TST_DP_AssertFormKey "Ctrl+PageDown opens the next settings page", _
            vbKeyPageDown, CTRL_MASK, True, False, DP_FormKey_MoveSettingsPage, 1
        TST_DP_AssertFormKey "Ctrl+PageUp opens the previous settings page", _
            vbKeyPageUp, CTRL_MASK, True, False, DP_FormKey_MoveSettingsPage, -1
    'Leave Space to the focused check box and Alt+Down to the ComboBox
        TST_DP_AssertFormKey "Space is left to the focused setting", _
            vbKeySpace, NO_MODIFIER, True, False, DP_FormKey_None, 0
        TST_DP_AssertFormKey "Alt+Down is left to the ComboBox", _
            vbKeyDown, ALT_MASK, True, False, DP_FormKey_None, 0
        TST_DP_AssertFormKey "PageDown without Ctrl is ignored in the settings", _
            vbKeyPageDown, NO_MODIFIER, True, False, DP_FormKey_None, 0

'-------------------------------------------------------------------------------
' PICKER PANEL KEYS
'-------------------------------------------------------------------------------
    'Move through the months or the years and choose one
        TST_DP_AssertFormKey "Right moves one picker item", _
            vbKeyRight, NO_MODIFIER, False, True, DP_FormKey_MovePickerItem, 1
        TST_DP_AssertFormKey "Left moves back one picker item", _
            vbKeyLeft, NO_MODIFIER, False, True, DP_FormKey_MovePickerItem, -1
        TST_DP_AssertFormKey "Down moves one picker row", _
            vbKeyDown, NO_MODIFIER, False, True, DP_FormKey_MovePickerItem, 3
        TST_DP_AssertFormKey "Up moves back one picker row", _
            vbKeyUp, NO_MODIFIER, False, True, DP_FormKey_MovePickerItem, -3
        TST_DP_AssertFormKey "PageDown moves one picker page", _
            vbKeyPageDown, NO_MODIFIER, False, True, DP_FormKey_MovePickerItem, 12
        TST_DP_AssertFormKey "PageUp moves back one picker page", _
            vbKeyPageUp, NO_MODIFIER, False, True, DP_FormKey_MovePickerItem, -12
        TST_DP_AssertFormKey "Enter chooses the picker item", _
            vbKeyReturn, NO_MODIFIER, False, True, DP_FormKey_ChoosePickerItem, 0
        TST_DP_AssertFormKey "Space chooses the picker item", _
            vbKeySpace, NO_MODIFIER, False, True, DP_FormKey_ChoosePickerItem, 0
        TST_DP_AssertFormKey "Alt+Right is ignored in the picker panel", _
            vbKeyRight, ALT_MASK, False, True, DP_FormKey_None, 0

'-------------------------------------------------------------------------------
' CLOSE AND SELECT
'-------------------------------------------------------------------------------
    'Close on Escape and select on Enter or Space
        TST_DP_AssertFormKey "Escape closes the picker", _
            vbKeyEscape, NO_MODIFIER, False, False, DP_FormKey_Close, 0
        TST_DP_AssertFormKey "Enter selects the keyboard date", _
            vbKeyReturn, NO_MODIFIER, False, False, DP_FormKey_SelectDate, 0
        TST_DP_AssertFormKey "Space selects the keyboard date", _
            vbKeySpace, NO_MODIFIER, False, False, DP_FormKey_SelectDate, 0

'-------------------------------------------------------------------------------
' DAY MOVES
'-------------------------------------------------------------------------------
    'Move by a day or a week
        TST_DP_AssertFormKey "Left moves back one day", _
            vbKeyLeft, NO_MODIFIER, False, False, DP_FormKey_MoveDays, -1
        TST_DP_AssertFormKey "Right moves forward one day", _
            vbKeyRight, NO_MODIFIER, False, False, DP_FormKey_MoveDays, 1
        TST_DP_AssertFormKey "Up moves back one week", _
            vbKeyUp, NO_MODIFIER, False, False, DP_FormKey_MoveDays, -7
        TST_DP_AssertFormKey "Down moves forward one week", _
            vbKeyDown, NO_MODIFIER, False, False, DP_FormKey_MoveDays, 7
    'Keep Shift harmless and leave Alt+arrow to Excel
        TST_DP_AssertFormKey "Shift+Right still moves one day", _
            vbKeyRight, SHIFT_MASK, False, False, DP_FormKey_MoveDays, 1
        TST_DP_AssertFormKey "Alt+Left is not handled", _
            vbKeyLeft, ALT_MASK, False, False, DP_FormKey_None, 0

'-------------------------------------------------------------------------------
' MONTH MOVES
'-------------------------------------------------------------------------------
    'Move by a month, or a year with Ctrl
        TST_DP_AssertFormKey "PageUp moves back one month", _
            vbKeyPageUp, NO_MODIFIER, False, False, DP_FormKey_MoveMonths, -1
        TST_DP_AssertFormKey "PageDown moves forward one month", _
            vbKeyPageDown, NO_MODIFIER, False, False, DP_FormKey_MoveMonths, 1
        TST_DP_AssertFormKey "Ctrl+PageUp moves back one year", _
            vbKeyPageUp, CTRL_MASK, False, False, DP_FormKey_MoveMonths, -12
        TST_DP_AssertFormKey "Ctrl+PageDown moves forward one year", _
            vbKeyPageDown, CTRL_MASK, False, False, DP_FormKey_MoveMonths, 12
        TST_DP_AssertFormKey "Alt+PageUp is not handled", _
            vbKeyPageUp, ALT_MASK, False, False, DP_FormKey_None, 0

'-------------------------------------------------------------------------------
' MONTH EDGES
'-------------------------------------------------------------------------------
    'Jump to the first or the last day of the month
        TST_DP_AssertFormKey "Home moves to the first day of the month", _
            vbKeyHome, NO_MODIFIER, False, False, DP_FormKey_FirstDayOfMonth, 0
        TST_DP_AssertFormKey "End moves to the last day of the month", _
            vbKeyEnd, NO_MODIFIER, False, False, DP_FormKey_LastDayOfMonth, 0
        TST_DP_AssertFormKey "Alt+End is not handled", _
            vbKeyEnd, ALT_MASK, False, False, DP_FormKey_None, 0

'-------------------------------------------------------------------------------
' LETTER SHORTCUTS
'-------------------------------------------------------------------------------
    'Open the pickers and run Today and Now
        TST_DP_AssertFormKey "M opens the month picker", _
            vbKeyM, NO_MODIFIER, False, False, DP_FormKey_ShowMonths, 0
        TST_DP_AssertFormKey "Y opens the year picker", _
            vbKeyY, NO_MODIFIER, False, False, DP_FormKey_ShowYears, 0
        TST_DP_AssertFormKey "S opens the settings", _
            vbKeyS, NO_MODIFIER, False, False, DP_FormKey_ShowSettings, 0
        TST_DP_AssertFormKey "Ctrl+S is not handled", _
            vbKeyS, CTRL_MASK, False, False, DP_FormKey_None, 0
        TST_DP_AssertFormKey "T runs Today", _
            vbKeyT, NO_MODIFIER, False, False, DP_FormKey_Today, 0
        TST_DP_AssertFormKey "N runs Now", _
            vbKeyN, NO_MODIFIER, False, False, DP_FormKey_Now, 0
    'Accept Shift and refuse Ctrl and Alt on letters
        TST_DP_AssertFormKey "Shift+M still opens the month picker", _
            vbKeyM, SHIFT_MASK, False, False, DP_FormKey_ShowMonths, 0
        TST_DP_AssertFormKey "Ctrl+T is not handled", _
            vbKeyT, CTRL_MASK, False, False, DP_FormKey_None, 0
        TST_DP_AssertFormKey "Alt+N is not handled", _
            vbKeyN, ALT_MASK, False, False, DP_FormKey_None, 0

'-------------------------------------------------------------------------------
' SETTINGS FOCUS ORDER
'-------------------------------------------------------------------------------
    'Enter a page at its near end
        TST_DP_AssertEqualsString "The settings focus starts on the first control", _
            "Cbo_SettingsFirstDay", M_FormKeys_GetSettingsFocusName(0, VBA.vbNullString, 1)
        TST_DP_AssertEqualsString "The settings focus starts on the last control when it goes back", _
            "Chk_SettingsWinAPIStyling", M_FormKeys_GetSettingsFocusName(2, VBA.vbNullString, -1)
        TST_DP_AssertEqualsString "A control of another page starts the order again", _
            "Chk_SettingsAllowOutsideMonth", M_FormKeys_GetSettingsFocusName(1, "Cbo_SettingsFirstDay", 1)
    'Move and wrap at both ends
        TST_DP_AssertEqualsString "The settings focus moves forward", _
            "Chk_SettingsLiveClock", M_FormKeys_GetSettingsFocusName(0, "Chk_SettingsUseLocalNames", 1)
        TST_DP_AssertEqualsString "The settings focus wraps after the last control", _
            "Cbo_SettingsFirstDay", M_FormKeys_GetSettingsFocusName(0, "Chk_SettingsHighlightWeekends", 1)
        TST_DP_AssertEqualsString "The settings focus wraps before the first control", _
            "Chk_SettingsHighlightWeekends", M_FormKeys_GetSettingsFocusName(0, "Cbo_SettingsFirstDay", -1)
    'Return nothing for a page that does not exist
        TST_DP_AssertEqualsString "An unknown settings page has no focus order", _
            VBA.vbNullString, M_FormKeys_GetSettingsFocusName(3, VBA.vbNullString, 1)

'-------------------------------------------------------------------------------
' UNKNOWN KEYS
'-------------------------------------------------------------------------------
    'Leave any other key to Excel
        TST_DP_AssertFormKey "F5 is not handled", _
            vbKeyF5, NO_MODIFIER, False, False, DP_FormKey_None, 0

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
        TST_DP_RecordFail "FormKeys suite failed", _
            "Error " & VBA.CStr(Err.Number) & " - " & Err.Description
        Err.Clear

End Sub

Public Sub TST_DP_RunSuite_FormLayout()

'
'-------------------------------------------------------------------------------
'                               FORM LAYOUT SUITE
'-------------------------------------------------------------------------------
' PURPOSE
'   Validates the calendar-grid geometry the form takes from M_DP_FormLayout
'
' WHY THIS EXISTS
'   The form places its header, footer and panels from the grid constants.
'   The check that the constants describe a valid grid was dead code in the
'   form; it runs here now (#60)
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Runs the grid-constant check and asserts the grid width, the grid bottom
'   and the cell count
'
' ERROR POLICY
'   Records suite-level failures and continues
'
' DEPENDENCIES
'   M_FormLayout_ValidateCalendarGrid
'   M_FormLayout_GetCalendarGridWidth
'   M_FormLayout_GetCalendarGridBottom
'   TST_DP_FormServiceError
'
' NOTES
'   The expected sizes are the ones the form has used since v1.0
'
' Author: Daniele Penza
' Updated: 2026-12-05
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME             As String = "M_cDP_TestUI.TST_DP_RunSuite_FormLayout"   'Current procedure name

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
    'Set the current suite name
        gTST_DP_CurrentSuite = "FormLayout"
    'Enable suite-level error handling
        On Error GoTo SuiteFail

'-------------------------------------------------------------------------------
' GRID CONSTANTS
'-------------------------------------------------------------------------------
    'Accept the shipped grid constants
        TST_DP_AssertEqualsLong "The grid constants describe a valid grid", _
            0, TST_DP_FormServiceError("ValidateCalendarGrid")
    'Keep one cell for every row and column
        TST_DP_AssertEqualsLong "The grid has 42 cells", 42, DP_DAY_LABEL_COUNT
        TST_DP_AssertEqualsLong "The cell count is rows times columns", _
            DP_DAY_GRID_ROWS * DP_DAY_LABELS_PER_ROW, DP_DAY_LABEL_COUNT

'-------------------------------------------------------------------------------
' GRID EDGES
'-------------------------------------------------------------------------------
    'Place the grid's right and bottom edges
        TST_DP_AssertTrue "The grid is 198 points wide", _
            M_FormLayout_GetCalendarGridWidth() = 198
        TST_DP_AssertTrue "The grid ends 200 points from the top", _
            M_FormLayout_GetCalendarGridBottom() = 200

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
        TST_DP_RecordFail "FormLayout suite failed", _
            "Error " & VBA.CStr(Err.Number) & " - " & Err.Description
        Err.Clear

End Sub

Public Sub TST_DP_RunSuite_SettingsPanelSave()

'
'-------------------------------------------------------------------------------
'                           SETTINGS PANEL SAVE SUITE
'-------------------------------------------------------------------------------
' PURPOSE
'   Runs the real settings-panel save without the form
'
' WHY THIS EXISTS
'   The Save icon calls M_SettingsPanel_Commit with the values it reads from
'   its controls. Driving the same procedure here covers the save, its change
'   report and its rollback without clicking the UI (#60)
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Checks the first-day choice, a save that changes nothing, a save that
'   changes every setting and survives a reload, a failed save that restores
'   the previous state, and a save refused for an invalid first day
'
' ERROR POLICY
'   Records suite-level failures and continues. The exit path restores the
'   settings the suite found; an error there reaches TST_DP_RunSuiteSafe
'
' DEPENDENCIES
'   M_SettingsPanel_ResolveFirstDay
'   M_SettingsPanel_Commit
'   M_SettingsPanel_Test_ArmSaveFault
'   M_Settings_EnsureLoaded
'   M_Settings_Load
'   M_Platform_CanUseWinAPI
'   TST_DP_SettingsPanelCurrentValues
'   TST_DP_SettingsPanelValuesEqual
'   TST_DP_SettingsPanelAnyChange
'   TST_DP_SettingsPanelCommitError
'   TST_DP_FormServiceError
'
' NOTES
'   The suite commits settings but never applies the integrations, so the
'   right-click entry, the shortcut, the grid icon and the clock stay as they
'   were. Turning WinAPI styling on is skipped where the platform cannot use it,
'   because loading the settings turns it off there
'
' Author: Daniele Penza
' Updated: 2027-01-04
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME             As String = "M_cDP_TestUI.TST_DP_RunSuite_SettingsPanelSave"    'Current procedure name

    Const SAVE_FAULT            As Long = 4242                  'Offset of the injected save error

    Dim Original                As DP_SettingsPanelValues       'Settings before the suite
    Dim Current                 As DP_SettingsPanelValues       'Settings read back after a step
    Dim Values                  As DP_SettingsPanelValues       'Values a save commits
    Dim Changes                 As DP_SettingsPanelChanges      'Changes a save reports
    Dim OriginalKeyboard        As Boolean                      'Keyboard shortcut before the suite
    Dim ErrorNumber             As Long                         'Error a refused save raised

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
    'Set the current suite name
        gTST_DP_CurrentSuite = "SettingsPanelSave"
    'Enable suite-level error handling
        On Error GoTo SuiteFail
    'Remember the settings the suite changes
        M_Settings_EnsureLoaded
        Original = TST_DP_SettingsPanelCurrentValues()
        OriginalKeyboard = gDP_EnableKeyboardShortcut

'-------------------------------------------------------------------------------
' FIRST-DAY CHOICE
'-------------------------------------------------------------------------------
    'Read the first day from the list position
        TST_DP_AssertEqualsLong "List item 0 is Sunday", _
            vbSunday, M_SettingsPanel_ResolveFirstDay(0, vbNullString)
        TST_DP_AssertEqualsLong "List item 1 is Monday", _
            vbMonday, M_SettingsPanel_ResolveFirstDay(1, vbNullString)
    'Fall back to the typed text
        TST_DP_AssertEqualsLong "Typed ' monday ' is Monday", _
            vbMonday, M_SettingsPanel_ResolveFirstDay(-1, " monday ")
        TST_DP_AssertEqualsLong "Typed 'Sunday' is Sunday", _
            vbSunday, M_SettingsPanel_ResolveFirstDay(-1, "Sunday")
        TST_DP_AssertEqualsLong "Typed 'Tuesday' raises 518", _
            vbObjectError + 518, TST_DP_FormServiceError("ResolveFirstDayTuesday")

'-------------------------------------------------------------------------------
' SAVE WITHOUT CHANGES
'-------------------------------------------------------------------------------
    'Save the values already in use
        Values = Original
        Changes = M_SettingsPanel_Commit(Values)
        TST_DP_AssertFalse "A save of the current values reports no change", _
            TST_DP_SettingsPanelAnyChange(Changes)

'-------------------------------------------------------------------------------
' SAVE CHANGING EVERY SETTING
'-------------------------------------------------------------------------------
    'Flip every setting the panel shows
        Values = Original
        If Original.FirstDayOfWeek = vbSunday Then
            Values.FirstDayOfWeek = vbMonday
        Else
            Values.FirstDayOfWeek = vbSunday
        End If
        If Original.ClockMode = DP_ClockMode_Live Then
            Values.ClockMode = DP_ClockMode_Static
        Else
            Values.ClockMode = DP_ClockMode_Live
        End If
        If Original.SizeMode = DP_SizeMode_Compact Then
            Values.SizeMode = DP_SizeMode_Normal
        Else
            Values.SizeMode = DP_SizeMode_Compact
        End If
        Values.UseLocalNames = Not Original.UseLocalNames
        Values.HighlightWeekends = Not Original.HighlightWeekends
        Values.AllowOutsideMonthSelection = Not Original.AllowOutsideMonthSelection
        Values.CloseAfterSelection = Not Original.CloseAfterSelection
        Values.ShowRightClick = Not Original.ShowRightClick
        Values.ShowGridIcon = Not Original.ShowGridIcon
        Values.OpenOnDoubleClick = Not Original.OpenOnDoubleClick
        Values.UseWinAPI = (Not Original.UseWinAPI) And M_Platform_CanUseWinAPI()
    'Save them and check the change report
        Changes = M_SettingsPanel_Commit(Values)
        TST_DP_AssertTrue "The save reports the first-day change", Changes.FirstDayOfWeek
        TST_DP_AssertTrue "The save reports the local-names change", Changes.UseLocalNames
        TST_DP_AssertTrue "The save reports the clock change", Changes.ClockMode
        TST_DP_AssertTrue "The save reports the size change", Changes.SizeMode
        TST_DP_AssertTrue "The save reports the weekend change", Changes.HighlightWeekends
        TST_DP_AssertTrue "The save reports the outside-month change", _
            Changes.AllowOutsideMonthSelection
        TST_DP_AssertTrue "The save reports the close-after change", Changes.CloseAfterSelection
        TST_DP_AssertTrue "The save reports the right-click change", Changes.ShowRightClick
        TST_DP_AssertTrue "The save reports the grid-icon change", Changes.ShowGridIcon
        TST_DP_AssertTrue "The save reports the double-click change", Changes.OpenOnDoubleClick
        TST_DP_AssertTrue "The save reports the WinAPI change only when it changed", _
            Changes.UseWinAPI = (Values.UseWinAPI <> Original.UseWinAPI)
        TST_DP_AssertFalse "The save keeps the keyboard shortcut", _
            Changes.EnableKeyboardShortcut
    'Check the settings state and a reload from storage
        Current = TST_DP_SettingsPanelCurrentValues()
        TST_DP_AssertTrue "The save stores every value in the settings state", _
            TST_DP_SettingsPanelValuesEqual(Current, Values)
        M_Settings_Load
        Current = TST_DP_SettingsPanelCurrentValues()
        TST_DP_AssertTrue "Every saved value survives a reload", _
            TST_DP_SettingsPanelValuesEqual(Current, Values)
        TST_DP_AssertTrue "The keyboard shortcut survives the save unchanged", _
            gDP_EnableKeyboardShortcut = OriginalKeyboard

'-------------------------------------------------------------------------------
' FAILED SAVE ROLLS BACK
'-------------------------------------------------------------------------------
    'Make the next save fail after the state was changed
        M_SettingsPanel_Test_ArmSaveFault vbObjectError + SAVE_FAULT
        ErrorNumber = TST_DP_SettingsPanelCommitError(Original)
        TST_DP_AssertEqualsLong "A failed save re-raises the save error", _
            vbObjectError + SAVE_FAULT, ErrorNumber
    'Check the previous values are back in the state and in storage
        Current = TST_DP_SettingsPanelCurrentValues()
        TST_DP_AssertTrue "A failed save restores the previous settings state", _
            TST_DP_SettingsPanelValuesEqual(Current, Values)
        M_Settings_Load
        Current = TST_DP_SettingsPanelCurrentValues()
        TST_DP_AssertTrue "A failed save leaves the stored settings unchanged", _
            TST_DP_SettingsPanelValuesEqual(Current, Values)
    'Check the injected fault fires once
        Changes = M_SettingsPanel_Commit(Original)
        Current = TST_DP_SettingsPanelCurrentValues()
        TST_DP_AssertTrue "The next save succeeds after the fault", _
            TST_DP_SettingsPanelValuesEqual(Current, Original)

'-------------------------------------------------------------------------------
' INVALID FIRST DAY IS REFUSED
'-------------------------------------------------------------------------------
    'Refuse a first day other than Sunday or Monday before changing anything
        Values = Original
        Values.FirstDayOfWeek = vbTuesday
        ErrorNumber = TST_DP_SettingsPanelCommitError(Values)
        TST_DP_AssertEqualsLong "A Tuesday first day raises 519", _
            vbObjectError + 519, ErrorNumber
        Current = TST_DP_SettingsPanelCurrentValues()
        TST_DP_AssertTrue "A refused save changes no setting", _
            TST_DP_SettingsPanelValuesEqual(Current, Original)

'-------------------------------------------------------------------------------
' EXIT PROCEDURE
'-------------------------------------------------------------------------------
SuiteExit:
    'Let a restore error reach TST_DP_RunSuiteSafe instead of looping
        On Error GoTo 0
    'Disarm the fault seam and save the settings the suite found
        M_SettingsPanel_Test_ArmSaveFault 0
        Changes = M_SettingsPanel_Commit(Original)
    'Exit after the suite completes
        Exit Sub

'-------------------------------------------------------------------------------
' ERROR HANDLER
'-------------------------------------------------------------------------------
SuiteFail:
    'Record the suite-level failure and clear the error
        TST_DP_RecordFail "SettingsPanelSave suite failed", _
            "Error " & VBA.CStr(Err.Number) & " - " & Err.Description
        Err.Clear
    'Restore the settings regardless
        Resume SuiteExit

End Sub

Public Sub TST_DP_RunSuite_FormBridge()

'
'-------------------------------------------------------------------------------
'                               FORM BRIDGE SUITE
'-------------------------------------------------------------------------------
' PURPOSE
'   Validates non-visual DatePicker form bridge state
'
' WHY THIS EXISTS
'   The form bridge transfers the initial date, refresh commands, and cleanup
'   commands without forcing UF_DatePicker to be loaded unnecessarily
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Tests initial-date consumption including the one-shot flag, second
'   consumption returning False, and safe no-form bridge calls. Then tests the
'   label action contract and the label hook bindings it guards (#28)
'
' ERROR POLICY
'   Records suite-level failures and continues
'
' DEPENDENCIES
'   M_FormBridge_ConsumeInitialDate
'   M_FormBridge_RefreshFromCell
'   DP_Close
'   gDP_InitialDate
'   gDP_HasInitialDate
'   TST_DP_FormBridge_AssertLabelActions
'   TST_DP_FormBridge_AssertLabelHookBindings
'
' NOTES
'   This suite never shows UF_DatePicker. The label hook cases load it hidden
'   and unload every instance before they return
'
' Author: Daniele Penza
' Updated: 2026-12-13
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME     As String = "M_cDP_TestUI.TST_DP_RunSuite_FormBridge"   'Current procedure name

    Dim ConsumedDate    As Date     'Date consumed from the initial-date bridge

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
    'Set the current suite name
        gTST_DP_CurrentSuite = "FormBridge"
    'Enable suite-level error handling
        On Error GoTo SuiteFail

'-------------------------------------------------------------------------------
' INITIAL DATE CONSUMPTION
'-------------------------------------------------------------------------------
    'Prepare the initial-date bridge value
        gDP_InitialDate = VBA.DateSerial(2026, 5, 3)

    'Mark the initial date as available
        gDP_HasInitialDate = True

    'Assert the initial date can be consumed
        TST_DP_AssertTrue "Initial date is consumed when available", _
            M_FormBridge_ConsumeInitialDate(ConsumedDate)

    'Assert the consumed date matches the bridge value
        TST_DP_AssertDateEquals "Consumed initial date matches bridge value", _
            VBA.DateSerial(2026, 5, 3), _
            ConsumedDate

    'Assert the initial-date flag was cleared after consumption
        TST_DP_AssertFalse "Initial date flag is cleared after consumption", _
            gDP_HasInitialDate

    'Assert a second consumption returns False
        TST_DP_AssertFalse "Initial date cannot be consumed twice", _
            M_FormBridge_ConsumeInitialDate(ConsumedDate)

'-------------------------------------------------------------------------------
' NO-FORM BRIDGE CALLS
'-------------------------------------------------------------------------------
    'Close the picker when no form may be loaded
        DP_Close

    'Record successful close with no visible form
        TST_DP_RecordPass "DP_Close is safe with no visible form", vbNullString

    'Refresh from an explicit scratch cell when no form may be loaded
        M_FormBridge_RefreshFromCell gTST_DP_ScratchSheet.Range("C4")

    'Record successful no-form refresh
        TST_DP_RecordPass "M_FormBridge_RefreshFromCell is safe with no visible form", _
            vbNullString

'-------------------------------------------------------------------------------
' LABEL ACTION CONTRACT
'-------------------------------------------------------------------------------
    'Test the registry the label hooks are checked against
        TST_DP_FormBridge_AssertLabelActions
    'Test valid and invalid label hook bindings on a hidden picker form
        TST_DP_FormBridge_AssertLabelHookBindings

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
        TST_DP_RecordFail "FormBridge suite failed", _
            "Error " & VBA.CStr(Err.Number) & " - " & Err.Description
        Err.Clear

End Sub

Public Sub TST_DP_RunSuite_SelectDate()

'
'-------------------------------------------------------------------------------
'                               SELECT DATE SUITE
'-------------------------------------------------------------------------------
' PURPOSE
'   Validates M_Picker_SelectDate write-back, state capture, rollback, and
'   lifecycle behavior
'
' WHY THIS EXISTS
'   M_Picker_SelectDate is the centralized write-back entry point for all
'   day-label clicks. Its correctness directly determines whether dates are
'   written reliably, whether state is stored only after a successful write,
'   whether previous state is restored on failure, and whether the configured
'   CloseAfterSelection behavior is honoured.
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Tests:
'     - successful write-back to a single selected cell
'     - gDP_HasSelectedDate is True only after successful write-back
'     - gDP_SelectedDate matches the written date-only value
'     - the written value carries no time component
'     - repeated write-back to the same cell with a different date
'     - zero date rejection raises a runtime error
'     - NoTableGrow = True path does not expand table-column selection
'     - CloseAfterSelection = True path completes without raising
'     - CloseAfterSelection = False path completes without raising
'
' ERROR POLICY
'   Records suite-level failures and continues.
'
' DEPENDENCIES
'   M_Picker_SelectDate
'   M_Settings_SetCloseAfterSelection
'   M_Settings_GetCloseAfterSelection
'   gDP_HasSelectedDate
'   gDP_SelectedDate
'   gTST_DP_ScratchSheet
'
' NOTES
'   gDP_HasSelectedDate and gDP_SelectedDate are read directly
'   after calls to verify transient state. No public getters exist for these
'   transient fields. Direct reads are the correct approach for these.
'
'   The target cell is selected before each M_Picker_SelectDate call so that
'   M_WriteBack_Apply uses the correct Excel selection as its write target.
'
' Author: Daniele Penza
' Updated: 2026-12-04
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME     As String = "M_cDP_TestUI.TST_DP_RunSuite_SelectDate"   'Current procedure name

    Dim TargetCell      As Excel.Range   'Write-back target cell

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
    'Set the current suite name
        gTST_DP_CurrentSuite = "SelectDate"
    'Enable suite-level error handling
        On Error GoTo SuiteFail
    'Disable events before Activate for the same reason as PreCreateHidden:
    'the manager is live and would fire on sheet switch
        Excel.Application.EnableEvents = False
    'Activate the scratch sheet
        TST_DP_ActivateWorksheetForTest gTST_DP_ScratchSheet

    'Prepare the write-back target cell
        Set TargetCell = gTST_DP_ScratchSheet.Range("K2")
    'Clear any previous value in the target cell
        TargetCell.ClearContents
    'Select the target cell so M_WriteBack_Apply uses it
        TargetCell.Select

    'Clear transient state before the suite
        gDP_HasSelectedDate = False
        gDP_SelectedDate = 0

    'Configure CloseAfterSelection = False via setter so no form lifecycle
    'path attempts to close a form that was never opened
        M_Settings_SetCloseAfterSelection False

'-------------------------------------------------------------------------------
' SUCCESSFUL WRITE-BACK
'-------------------------------------------------------------------------------
    'Select the target cell before the first SelectDate call
        TargetCell.Select
    'Call M_Picker_SelectDate with a valid date
    'M_Picker_SelectDate raises outward on failure; SuiteFail handler survives
        M_Picker_SelectDate VBA.DateSerial(2026, 5, 3)

    'Assert the cell received the date
        TST_DP_AssertCellDateEquals "SelectDate writes the date to the target cell", _
            VBA.DateSerial(2026, 5, 3), TargetCell

    'Assert gDP_HasSelectedDate is True after successful write-back
        TST_DP_AssertTrue "HasSelectedDate is True after SelectDate succeeds", _
            gDP_HasSelectedDate

    'Assert gDP_SelectedDate matches the written date-only value
        TST_DP_AssertDateEquals "gDP_SelectedDate matches the written date", _
            VBA.DateSerial(2026, 5, 3), gDP_SelectedDate

    'Assert the written value carries no time component
        TST_DP_AssertTrue "SelectDate writes a date-only value", _
            (VBA.CDbl(TargetCell.Value2) = VBA.Int(VBA.CDbl(TargetCell.Value2)))

'-------------------------------------------------------------------------------
' REPEATED WRITE-BACK
'-------------------------------------------------------------------------------
    'Select the target cell before the second SelectDate call
        TargetCell.Select
    'Call M_Picker_SelectDate with a different date to verify repeated write-back
    'M_Picker_SelectDate raises outward on failure; SuiteFail handler survives
        M_Picker_SelectDate VBA.DateSerial(2026, 12, 31)

    'Assert the cell was updated with the new date
        TST_DP_AssertCellDateEquals "SelectDate supports repeated write-back", _
            VBA.DateSerial(2026, 12, 31), TargetCell

    'Assert gDP_SelectedDate was updated after the second write-back
        TST_DP_AssertDateEquals "gDP_SelectedDate is updated after repeated write-back", _
            VBA.DateSerial(2026, 12, 31), gDP_SelectedDate

'-------------------------------------------------------------------------------
' ZERO DATE REJECTION
'-------------------------------------------------------------------------------
    'Assert that M_Picker_SelectDate raises when passed a zero date
        TST_DP_ExpectError_SelectDateZero

'-------------------------------------------------------------------------------
' NOTABLEGROW = TRUE PATH
'-------------------------------------------------------------------------------
    'Select the target cell before the NoTableGrow call
        TargetCell.Select
    'Call M_Picker_SelectDate with NoTableGrow = True
    'This verifies the parameter is accepted and write-back still succeeds
    'M_Picker_SelectDate raises outward on failure; SuiteFail handler survives
        M_Picker_SelectDate VBA.DateSerial(2026, 3, 15), True

    'Assert the cell received the date when NoTableGrow = True
        TST_DP_AssertCellDateEquals "SelectDate writes correctly with NoTableGrow = True", _
            VBA.DateSerial(2026, 3, 15), TargetCell

'-------------------------------------------------------------------------------
' CLOSEAFTERSELECTION = TRUE PATH
'-------------------------------------------------------------------------------
    'Set CloseAfterSelection = True via setter
        M_Settings_SetCloseAfterSelection True

    'Assert the setting was stored
        TST_DP_AssertTrue "CloseAfterSelection is True after setter", _
            M_Settings_GetCloseAfterSelection()

    'Select the target cell before the CloseAfterSelection call
        TargetCell.Select
    'Call M_Picker_SelectDate; it will attempt DP_Close after write-back
    'DP_Close is safe to call when no form is loaded
    'M_Picker_SelectDate raises outward on failure; SuiteFail handler survives
        M_Picker_SelectDate VBA.DateSerial(2026, 6, 1)

    'Assert the cell received the date with CloseAfterSelection = True
        TST_DP_AssertCellDateEquals "SelectDate writes correctly with CloseAfterSelection = True", _
            VBA.DateSerial(2026, 6, 1), TargetCell

    'Record that CloseAfterSelection = True path completed without raising
        TST_DP_RecordPass "SelectDate with CloseAfterSelection = True does not raise", _
            vbNullString

'-------------------------------------------------------------------------------
' CLOSEAFTERSELECTION = FALSE PATH
'-------------------------------------------------------------------------------
    'Restore CloseAfterSelection = False via setter
        M_Settings_SetCloseAfterSelection False

    'Select the target cell before the CloseAfterSelection = False call
        TargetCell.Select
    'Call M_Picker_SelectDate; it will call M_FormBridge_AfterSuccessfulSelection
    'which is best-effort and safe to call when no form is loaded
    'M_Picker_SelectDate raises outward on failure; SuiteFail handler survives
        M_Picker_SelectDate VBA.DateSerial(2026, 7, 4)

    'Assert the cell received the date with CloseAfterSelection = False
        TST_DP_AssertCellDateEquals "SelectDate writes correctly with CloseAfterSelection = False", _
            VBA.DateSerial(2026, 7, 4), TargetCell

    'Record that CloseAfterSelection = False path completed without raising
        TST_DP_RecordPass "SelectDate with CloseAfterSelection = False does not raise", _
            vbNullString

'-------------------------------------------------------------------------------
' EXIT PROCEDURE
'-------------------------------------------------------------------------------
    'Release object references
        Set TargetCell = Nothing
    'Exit after the suite completes
        Exit Sub

'-------------------------------------------------------------------------------
' ERROR HANDLER
'-------------------------------------------------------------------------------
SuiteFail:
    'Release object references
        Set TargetCell = Nothing
    'Record the suite-level failure and clear the error
        TST_DP_RecordFail "SelectDate suite failed", _
            "Error " & VBA.CStr(Err.Number) & " - " & Err.Description
        Err.Clear

End Sub

Public Sub TST_DP_RunSuite_UISmoke()

'
'-------------------------------------------------------------------------------
'                                UI SMOKE SUITE
'-------------------------------------------------------------------------------
' PURPOSE
'   Opens and closes UF_DatePicker as a minimal visual lifecycle smoke test
'
' WHY THIS EXISTS
'   Some integration failures only surface when the runtime form is fully loaded
'   and initialized; no other suite opens the form
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Activates a date cell on the scratch sheet, opens the picker through
'   DP_Show, validates loaded and visible predicates, works the open picker from
'   the keyboard and checks its colors (#29), closes the picker through
'   DP_Close, and validates that the picker is no longer visible
'
'   Then opens and hides the picker with DP_Hide and checks that a selection
'   change keeps the hidden form loaded and hidden with no live-clock timer,
'   and that with CloseAfterSelection on a selection change still closes and
'   unloads a visible picker (#243)
'
' ERROR POLICY
'   Records suite-level failures and continues. Attempts DP_Close after any
'   failure to ensure the form is not left open, and restores
'   gDP_CloseAfterSelection when the suite changed it
'
' DEPENDENCIES
'   DP_Show
'   DP_Hide
'   DP_Close
'   M_Picker_EnsureManager
'   M_Timer_Test_IsRunning
'   TST_DP_UISmoke_AssertKeyboard
'   TST_DP_UISmoke_AssertFixedColors
'   gDP_Manager
'   gDP_CloseAfterSelection
'
' NOTES
'   This suite briefly opens UF_DatePicker and should be run manually before a
'   release rather than on every development edit
'
' Author: Daniele Penza
' Updated: 2027-01-02
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME         As String = "M_cDP_TestUI.TST_DP_RunSuite_UISmoke"  'Current procedure name

    Dim PriorCloseAfter     As Boolean              'CloseAfterSelection before the suite
    Dim CloseAfterChanged   As Boolean              'True while the suite overrides it
    Dim ErrorNumber         As Long                 'Captured error number
    Dim ErrorDescription    As String               'Captured error description

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
    'Set the current suite name
        gTST_DP_CurrentSuite = "UISmoke"
    'Enable suite-level error handling
        On Error GoTo SuiteFail
    'Activate the scratch sheet
        TST_DP_ActivateWorksheetForTest gTST_DP_ScratchSheet
    'Prepare the target cell with a deterministic date value
        gTST_DP_ScratchSheet.Range("H2").Value = VBA.DateSerial(2026, 5, 3)
    'Prepare the selection-change target cell with a date value
        gTST_DP_ScratchSheet.Range("H3").Value = VBA.DateSerial(2026, 5, 4)
    'Select the target date cell
        gTST_DP_ScratchSheet.Range("H2").Select
    'Ensure the manager infrastructure is available
        M_Picker_EnsureManager

'-------------------------------------------------------------------------------
' OPEN FORM
'-------------------------------------------------------------------------------
    'Open the DatePicker form
        DP_Show
    'Allow modeless form events to process
        DoEvents
    'Assert the picker was loaded
        TST_DP_AssertTrue "DP_Show loads the picker", _
            gDP_Manager.Is_PickerLoaded
    'Assert the picker is visible
        TST_DP_AssertTrue "DP_Show makes the picker visible", _
            gDP_Manager.PickerVisible

'-------------------------------------------------------------------------------
' KEYBOARD AND COLORS
'-------------------------------------------------------------------------------
    'Choose a month and a year, and walk the settings, without the mouse
        TST_DP_UISmoke_AssertKeyboard
    'Check that no text depends on a Windows color
        TST_DP_UISmoke_AssertFixedColors

'-------------------------------------------------------------------------------
' CLOSE FORM
'-------------------------------------------------------------------------------
    'Close the DatePicker form
        DP_Close
    'Allow modeless form events to process
        DoEvents
    'Assert the picker is no longer visible after close
        TST_DP_AssertFalse "DP_Close hides the picker", _
            gDP_Manager.PickerVisible

'-------------------------------------------------------------------------------
' HIDDEN FORM ACROSS SELECTION CHANGES
'-------------------------------------------------------------------------------
    'Open the picker again
        DP_Show
        DoEvents
    'Hide the picker, which keeps the form loaded for fast reuse
        DP_Hide
        DoEvents
    'Handle a selection change through the live manager
        gDP_Manager.Handle_SelectionChange gTST_DP_ScratchSheet.Range("H3")
        DoEvents
    'Assert the hidden form survives the selection change (#243)
        TST_DP_AssertTrue "A picker hidden by DP_Hide stays loaded after a selection change", _
            gDP_Manager.Is_PickerLoaded
    'Assert the hidden form stays hidden
        TST_DP_AssertFalse "A picker hidden by DP_Hide stays hidden after a selection change", _
            gDP_Manager.PickerVisible
    'Assert no live-clock timer runs for the hidden form
        TST_DP_AssertFalse "No live-clock timer runs for a picker hidden by DP_Hide", _
            M_Timer_Test_IsRunning()

'-------------------------------------------------------------------------------
' VISIBLE FORM CLOSES ON SELECTION CHANGE
'-------------------------------------------------------------------------------
    'Turn CloseAfterSelection on for this check and remember the prior value
        PriorCloseAfter = gDP_CloseAfterSelection
        CloseAfterChanged = True
        gDP_CloseAfterSelection = True
    'Show the hidden form again
        DP_Show
        DoEvents
    'Assert the precondition: the picker is visible
        TST_DP_AssertTrue "DP_Show makes the reused picker visible", _
            gDP_Manager.PickerVisible
    'Handle a selection change through the live manager
        gDP_Manager.Handle_SelectionChange gTST_DP_ScratchSheet.Range("H2")
        DoEvents
    'Assert the visible picker closed, as before
        TST_DP_AssertFalse "A visible picker closes on a selection change with CloseAfterSelection on", _
            gDP_Manager.PickerVisible
    'Assert the visible picker was unloaded, as before
        TST_DP_AssertFalse "A visible picker is unloaded on a selection change with CloseAfterSelection on", _
            gDP_Manager.Is_PickerLoaded
    'Restore the prior CloseAfterSelection value
        gDP_CloseAfterSelection = PriorCloseAfter
        CloseAfterChanged = False

'-------------------------------------------------------------------------------
' EXIT PROCEDURE
'-------------------------------------------------------------------------------
    'Close any picker left loaded by the checks above
        DP_Close
    'Exit after the suite completes
        Exit Sub

'-------------------------------------------------------------------------------
' ERROR HANDLER
'-------------------------------------------------------------------------------
SuiteFail:
    'Capture the escaping error before any On Error statement resets Err
        ErrorNumber = Err.Number
        ErrorDescription = Err.Description
    'Attempt to close the picker after a UI smoke failure
        On Error Resume Next
        DP_Close
    'Restore CloseAfterSelection when the suite changed it
        If CloseAfterChanged Then gDP_CloseAfterSelection = PriorCloseAfter
        Err.Clear
        On Error GoTo 0
    'Record the captured suite-level failure
        TST_DP_RecordFail "UISmoke suite failed", _
            "Error " & VBA.CStr(ErrorNumber) & " - " & ErrorDescription
        Err.Clear

End Sub

Private Sub TST_DP_UISmoke_AssertKeyboard()

'
'-------------------------------------------------------------------------------
'                ASSERT THE OPEN PICKER WORKS FROM THE KEYBOARD
'-------------------------------------------------------------------------------
' PURPOSE
'   Sends keys to the open picker and checks what they do
'
' WHY THIS EXISTS
'   A month, a year and the settings could be reached only with the mouse. The
'   key map is checked without the form; this checks that the form runs it
'   (#29)
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Chooses June from May, then 2029 from 2026, and leaves the year panel with
'   Escape after a page move. Opens the settings, compares the input controls
'   of each page with the focus order, follows the focus, and closes them with
'   Escape. Saves nothing
'
' ERROR POLICY
'   Errors reach the calling suite
'
' DEPENDENCIES
'   UF_DatePicker.UF_Form_HandleKey
'   M_FormBridge_GetLoadedForm
'   M_FormKeys_GetSettingsFocusName
'   M_Caption_GetMonth
'
' NOTES
'   The picker must be open on 3 May 2026. The keys go to the handler that the
'   form and its key hooks call; that Windows delivers a pressed key to them is
'   a manual check
'
' Author: Daniele Penza
' Updated: 2027-01-02
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const CTRL_MASK         As Integer = 2      'MSForms Ctrl mask

    Dim PickerForm          As Object           'Open picker
    Dim SettingsPages       As Object           'Settings MultiPage
    Dim PageControl         As Object           'Control of a settings page
    Dim FocusName           As String           'Control in the focus order
    Dim PageIndex           As Long             'Settings page
    Dim InputCount          As Long             'Input controls on the page
    Dim OrderCount          As Long             'Input controls reached in the focus order

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
    'Get the open picker
        Set PickerForm = M_FormBridge_GetLoadedForm("UF_DatePicker")
        TST_DP_AssertFalse "The open picker is found", PickerForm Is Nothing
        If PickerForm Is Nothing Then Exit Sub

'-------------------------------------------------------------------------------
' CHOOSE A MONTH
'-------------------------------------------------------------------------------
    'Open the month panel, move to June and choose it
        TST_DP_AssertTrue "M is handled", PickerForm.UF_Form_HandleKey(vbKeyM, 0)
        TST_DP_AssertTrue "M shows the month panel", PickerForm.Controls("Fra_PickerPanel").Visible
        PickerForm.UF_Form_HandleKey vbKeyRight, 0
        PickerForm.UF_Form_HandleKey vbKeyReturn, 0
        TST_DP_AssertFalse "Enter closes the month panel", PickerForm.Controls("Fra_PickerPanel").Visible
        TST_DP_AssertEqualsString "Right and Enter choose the next month", _
            M_Caption_GetMonth(6, gDP_UseLocalNames), PickerForm.Controls("Lbl_HeaderMonth").Caption
    'Ignore a move past December
        PickerForm.UF_Form_HandleKey vbKeyM, 0
        PickerForm.UF_Form_HandleKey vbKeyPageDown, 0
        PickerForm.UF_Form_HandleKey vbKeySpace, 0
        TST_DP_AssertEqualsString "A move past December is ignored", _
            M_Caption_GetMonth(6, gDP_UseLocalNames), PickerForm.Controls("Lbl_HeaderMonth").Caption

'-------------------------------------------------------------------------------
' CHOOSE A YEAR
'-------------------------------------------------------------------------------
    'Open the year panel, move down one row and choose 2029
        PickerForm.UF_Form_HandleKey vbKeyY, 0
        PickerForm.UF_Form_HandleKey vbKeyDown, 0
        PickerForm.UF_Form_HandleKey vbKeyReturn, 0
        TST_DP_AssertEqualsString "Down and Enter choose a year", _
            "2029", PickerForm.Controls("Lbl_HeaderYear").Caption
    'Scroll one page of years and choose 2017
        PickerForm.UF_Form_HandleKey vbKeyY, 0
        PickerForm.UF_Form_HandleKey vbKeyPageUp, 0
        PickerForm.UF_Form_HandleKey vbKeyReturn, 0
        TST_DP_AssertEqualsString "PageUp and Enter choose a year of the previous page", _
            "2017", PickerForm.Controls("Lbl_HeaderYear").Caption
    'Leave the panel without a choice
        PickerForm.UF_Form_HandleKey vbKeyY, 0
        PickerForm.UF_Form_HandleKey vbKeyPageDown, 0
        PickerForm.UF_Form_HandleKey vbKeyEscape, 0
        TST_DP_AssertFalse "Escape closes the year panel", PickerForm.Controls("Fra_PickerPanel").Visible
        TST_DP_AssertEqualsString "Escape keeps the year", _
            "2017", PickerForm.Controls("Lbl_HeaderYear").Caption

'-------------------------------------------------------------------------------
' WALK THE SETTINGS
'-------------------------------------------------------------------------------
    'Open the settings
        TST_DP_AssertTrue "S is handled", PickerForm.UF_Form_HandleKey(vbKeyS, 0)
        TST_DP_AssertTrue "S shows the settings panel", PickerForm.Controls("Fra_Settings").Visible
        Set SettingsPages = PickerForm.Controls("Fra_Settings").Controls("Mp_Settings")
        For PageIndex = 0 To SettingsPages.Pages.Count - 1
            TST_DP_AssertEqualsLong "Settings page " & VBA.CStr(PageIndex) & " is open", _
                PageIndex, SettingsPages.Value
        'Count the controls of the page that take input
            InputCount = 0
            For Each PageControl In SettingsPages.Pages(PageIndex).Controls
                Select Case VBA.TypeName(PageControl)
                    Case "CheckBox", "ComboBox"
                        InputCount = InputCount + 1
                    Case Else
                        'Labels take no input
                End Select
            Next PageControl
        'Follow the focus through the whole page and back to its first control
            OrderCount = 0
            FocusName = M_FormKeys_GetSettingsFocusName(PageIndex, VBA.vbNullString, 1)
            Do
                OrderCount = OrderCount + 1
                TST_DP_AssertEqualsString "The focus is on " & FocusName, _
                    FocusName, TST_DP_UISmoke_FocusedSetting(SettingsPages.Pages(PageIndex))
                FocusName = M_FormKeys_GetSettingsFocusName(PageIndex, FocusName, 1)
                PickerForm.UF_Form_HandleKey vbKeyTab, 0
            Loop Until FocusName = M_FormKeys_GetSettingsFocusName(PageIndex, VBA.vbNullString, 1) _
                Or OrderCount > InputCount
            TST_DP_AssertEqualsLong "The focus order has every control of page " & VBA.CStr(PageIndex), _
                InputCount, OrderCount
        'Open the next page
            PickerForm.UF_Form_HandleKey vbKeyPageDown, CTRL_MASK
        Next PageIndex
        TST_DP_AssertEqualsLong "Ctrl+PageDown wraps to the first settings page", 0, SettingsPages.Value
    'Leave the arrows to the ComboBox
        TST_DP_AssertFalse "Down is left to the settings ComboBox", _
            PickerForm.UF_Form_HandleKey(vbKeyDown, 0, "Cbo_SettingsFirstDay")
    'Close the settings without saving, as from a check box that has the focus
        TST_DP_AssertTrue "Escape is handled in a settings check box", _
            PickerForm.UF_Form_HandleKey(vbKeyEscape, 0, "Chk_SettingsLiveClock")
        TST_DP_AssertFalse "Escape closes the settings panel", PickerForm.Controls("Fra_Settings").Visible

End Sub

Private Function TST_DP_UISmoke_FocusedSetting(ByVal SettingsPage As Object) As String

'
'-------------------------------------------------------------------------------
'                            GET THE FOCUSED SETTING
'-------------------------------------------------------------------------------
' PURPOSE
'   Returns the name of the control that has the focus on a settings page
'
' WHY THIS EXISTS
'   ActiveControl raises an error or returns Nothing when no control has the
'   focus; the keyboard check must record that as a failure and go on
'
' INPUTS
'   SettingsPage
'     Page of the settings MultiPage
'
' RETURNS
'   The control name, or (none)
'
' BEHAVIOR
'   Reads ActiveControl of the page
'
' ERROR POLICY
'   Suppresses the lookup error
'
' DEPENDENCIES
'   None
'
' NOTES
'   None
'
' Author: Daniele Penza
' Updated: 2027-01-02
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' READ ACTIVE CONTROL
'-------------------------------------------------------------------------------
    'Return the name of the focused control
        TST_DP_UISmoke_FocusedSetting = "(none)"
        On Error Resume Next
        TST_DP_UISmoke_FocusedSetting = SettingsPage.ActiveControl.Name
        Err.Clear
        On Error GoTo 0

End Function

Private Sub TST_DP_UISmoke_AssertFixedColors()

'
'-------------------------------------------------------------------------------
'                   ASSERT THE PICKER TEXT USES FIXED COLORS
'-------------------------------------------------------------------------------
' PURPOSE
'   Checks that the text of the open picker can be read in any Windows theme
'
' WHY THIS EXISTS
'   A text color taken from Windows turns white in a dark High Contrast theme
'   and disappears on the white calendar. In such a theme Excel also fills a
'   transparent label with its own BackColor, so white text on a label that
'   kept a white BackColor disappears too (#29)
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Reads the text color and the background color of every check box, ComboBox
'   and label with a caption. Records the names of those that use a system
'   color, and of those whose two colors differ too little
'
' ERROR POLICY
'   Errors reach the calling suite
'
' DEPENDENCIES
'   M_FormBridge_GetLoadedForm
'   TST_DP_UISmoke_ContrastRatio
'
' NOTES
'   MSForms marks a system color with the high bit, so its value is negative.
'   The settings panel must have been opened once, which creates its controls.
'   Three to one is the WCAG limit for icons and large text
'
' Author: Daniele Penza
' Updated: 2027-01-02
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const MIN_CONTRAST      As Double = 3       'Lowest accepted contrast ratio

    Dim PickerForm          As Object           'Open picker
    Dim FormControl         As Object           'Control of the picker
    Dim SystemColorNames    As String           'Controls that use a system color
    Dim LowContrastNames    As String           'Controls with too little contrast
    Dim ShowsText           As Boolean          'True when the control shows text
    Dim TextControlCount    As Long             'Controls checked

'-------------------------------------------------------------------------------
' CHECK COLORS
'-------------------------------------------------------------------------------
    'Get the open picker
        Set PickerForm = M_FormBridge_GetLoadedForm("UF_DatePicker")
        If PickerForm Is Nothing Then Exit Sub
    'Check both colors of every control that shows text
        For Each FormControl In PickerForm.Controls
            Select Case VBA.TypeName(FormControl)
                Case "Label", "CheckBox"
                    ShowsText = (VBA.Len(FormControl.Caption) > 0)
                Case "ComboBox"
                    ShowsText = True
                Case Else
                    'Panels show no text of their own
                    ShowsText = False
            End Select
            If ShowsText Then
                TextControlCount = TextControlCount + 1
                If FormControl.ForeColor < 0 Or FormControl.BackColor < 0 Then
                    SystemColorNames = SystemColorNames & " " & FormControl.Name
                ElseIf TST_DP_UISmoke_ContrastRatio(FormControl.ForeColor, FormControl.BackColor) _
                    < MIN_CONTRAST Then
                    LowContrastNames = LowContrastNames & " " & FormControl.Name
                End If
            End If
        Next FormControl

'-------------------------------------------------------------------------------
' ASSERT RESULT
'-------------------------------------------------------------------------------
    'Prove that the controls were visited and that every one can be read
        TST_DP_AssertTrue "The picker text controls are visited", TextControlCount > DP_DAY_LABEL_COUNT
        TST_DP_AssertEqualsString "No picker text depends on a Windows color", _
            VBA.vbNullString, VBA.Trim$(SystemColorNames)
        TST_DP_AssertEqualsString "Every picker text differs from its own background", _
            VBA.vbNullString, VBA.Trim$(LowContrastNames)

End Sub

Private Function TST_DP_UISmoke_ContrastRatio( _
    ByVal FirstColor As Long, _
    ByVal SecondColor As Long) As Double
'
'-------------------------------------------------------------------------------
'                            GET THE CONTRAST RATIO
'-------------------------------------------------------------------------------
' PURPOSE
'   Returns the WCAG 2 contrast ratio of two fixed colors
'
' WHY THIS EXISTS
'   Two colors can differ and still be unreadable together
'
' INPUTS
'   FirstColor, SecondColor
'     RGB colors; not system colors
'
' RETURNS
'   A value from 1, no contrast, to 21, black on white
'
' BEHAVIOR
'   Compares the relative luminance of the two colors
'
' ERROR POLICY
'   Errors reach the caller
'
' DEPENDENCIES
'   TST_DP_UISmoke_Luminance
'
' NOTES
'   None
'
' Author: Daniele Penza
' Updated: 2027-01-02
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Dim FirstLuminance      As Double           'Relative luminance of FirstColor
    Dim SecondLuminance     As Double           'Relative luminance of SecondColor

'-------------------------------------------------------------------------------
' RETURN RATIO
'-------------------------------------------------------------------------------
    'Divide the lighter color by the darker one
        FirstLuminance = TST_DP_UISmoke_Luminance(FirstColor)
        SecondLuminance = TST_DP_UISmoke_Luminance(SecondColor)
        If FirstLuminance >= SecondLuminance Then
            TST_DP_UISmoke_ContrastRatio = (FirstLuminance + 0.05) / (SecondLuminance + 0.05)
        Else
            TST_DP_UISmoke_ContrastRatio = (SecondLuminance + 0.05) / (FirstLuminance + 0.05)
        End If

End Function

Private Function TST_DP_UISmoke_Luminance(ByVal RgbColor As Long) As Double

'
'-------------------------------------------------------------------------------
'                          GET THE RELATIVE LUMINANCE
'-------------------------------------------------------------------------------
' PURPOSE
'   Returns the WCAG 2 relative luminance of one fixed color
'
' WHY THIS EXISTS
'   The contrast ratio is defined on it
'
' INPUTS
'   RgbColor
'     RGB color; not a system color
'
' RETURNS
'   A value from 0, black, to 1, white
'
' BEHAVIOR
'   Converts the red, green and blue parts to linear light and adds them with
'   their weights
'
' ERROR POLICY
'   Errors reach the caller
'
' DEPENDENCIES
'   None
'
' NOTES
'   None
'
' Author: Daniele Penza
' Updated: 2027-01-02
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Dim PartIndex           As Long             '0 red, 1 green, 2 blue
    Dim PartValue           As Double           'Color part from 0 to 1
    Dim Luminance           As Double           'Weighted sum of the parts

'-------------------------------------------------------------------------------
' ADD PARTS
'-------------------------------------------------------------------------------
    'Read red, green and blue from the low byte up
        For PartIndex = 0 To 2
            PartValue = ((RgbColor \ VBA.CLng(256 ^ PartIndex)) Mod 256) / 255
            If PartValue <= 0.03928 Then
                PartValue = PartValue / 12.92
            Else
                PartValue = ((PartValue + 0.055) / 1.055) ^ 2.4
            End If
            Luminance = Luminance + PartValue * VBA.Choose(PartIndex + 1, 0.2126, 0.7152, 0.0722)
        Next PartIndex

'-------------------------------------------------------------------------------
' RETURN VALUE
'-------------------------------------------------------------------------------
    'Return the weighted sum
        TST_DP_UISmoke_Luminance = Luminance

End Function

'
'-------------------------------------------------------------------------------
'
'                             FORM SERVICE HELPERS
'
'-------------------------------------------------------------------------------
'

Private Sub TST_DP_FormBridge_AssertLabelActions()

'
'-------------------------------------------------------------------------------
'                       ASSERT THE LABEL ACTION CONTRACT
'-------------------------------------------------------------------------------
' PURPOSE
'   Tests the registry of click handlers and label actions in M_DP_FormBridge
'
' WHY THIS EXISTS
'   cDatePickerLabelHook rejects a click binding the registry does not list
'   (#28). The registry has to accept every action the form's router handles
'   and reject everything else, including indexes outside the grid or panel
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Asserts the registered click handler, direct actions, day-cell and
'   picker-item actions at their bounds, and a set of names the router rejects
'
' ERROR POLICY
'   Records assertion results. An unexpected error propagates to the calling
'   suite
'
' DEPENDENCIES
'   M_FormBridge_IsKnownClickHandler
'   M_FormBridge_IsKnownLabelAction
'   DP_DAY_LABEL_COUNT
'   DP_PICKER_ITEM_COUNT
'
' NOTES
'   tools/check_source.py keeps the registry equal to the router's Case labels;
'   these cases test the index and normalization rules it cannot read
'
' Author: Daniele Penza
' Updated: 2026-12-13
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' CLICK HANDLER
'-------------------------------------------------------------------------------
    'Accept the form's click router, trimmed and in any case
        TST_DP_AssertTrue "Label contract accepts the click router", _
            M_FormBridge_IsKnownClickHandler("UF_PickerPanel_HandleAction")
        TST_DP_AssertTrue "Label contract accepts the click router in any case", _
            M_FormBridge_IsKnownClickHandler(" uf_pickerpanel_handleaction ")
    'Reject another form member and a blank name
        TST_DP_AssertFalse "Label contract rejects a non-router handler", _
            M_FormBridge_IsKnownClickHandler("UF_Form_BeginDrag")
        TST_DP_AssertFalse "Label contract rejects a blank handler", _
            M_FormBridge_IsKnownClickHandler(vbNullString)

'-------------------------------------------------------------------------------
' DIRECT ACTIONS
'-------------------------------------------------------------------------------
    'Accept direct actions, trimmed and in any case
        TST_DP_AssertTrue "Label contract accepts PREV_MONTH", _
            M_FormBridge_IsKnownLabelAction("PREV_MONTH")
        TST_DP_AssertTrue "Label contract accepts a trimmed lower-case action", _
            M_FormBridge_IsKnownLabelAction(" write_today ")
        TST_DP_AssertTrue "Label contract accepts SHOW_SETTINGS_INTEGRATION", _
            M_FormBridge_IsKnownLabelAction("SHOW_SETTINGS_INTEGRATION")
    'Reject an unknown and a blank action
        TST_DP_AssertFalse "Label contract rejects an unknown action", _
            M_FormBridge_IsKnownLabelAction("UNDO")
        TST_DP_AssertFalse "Label contract rejects a blank action", _
            M_FormBridge_IsKnownLabelAction(vbNullString)

'-------------------------------------------------------------------------------
' INDEXED ACTIONS
'-------------------------------------------------------------------------------
    'Accept day-cell actions inside the grid and reject the ones outside it
        TST_DP_AssertTrue "Label contract accepts the first day cell", _
            M_FormBridge_IsKnownLabelAction("DAY_PICKED_1")
        TST_DP_AssertTrue "Label contract accepts the last day cell", _
            M_FormBridge_IsKnownLabelAction("DAY_PICKED_" & VBA.CStr(DP_DAY_LABEL_COUNT))
        TST_DP_AssertFalse "Label contract rejects day cell 0", _
            M_FormBridge_IsKnownLabelAction("DAY_PICKED_0")
        TST_DP_AssertFalse "Label contract rejects a day cell after the grid", _
            M_FormBridge_IsKnownLabelAction("DAY_PICKED_" & VBA.CStr(DP_DAY_LABEL_COUNT + 1))
    'Accept picker-item actions inside the panel and reject the ones outside it
        TST_DP_AssertTrue "Label contract accepts the last picker item", _
            M_FormBridge_IsKnownLabelAction("PICKER_ITEM_" & VBA.CStr(DP_PICKER_ITEM_COUNT))
        TST_DP_AssertFalse "Label contract rejects a picker item after the panel", _
            M_FormBridge_IsKnownLabelAction("PICKER_ITEM_" & VBA.CStr(DP_PICKER_ITEM_COUNT + 1))
    'Reject a missing, signed, non-digit or overlong index
        TST_DP_AssertFalse "Label contract rejects a prefix without an index", _
            M_FormBridge_IsKnownLabelAction("DAY_PICKED_")
        TST_DP_AssertFalse "Label contract rejects a signed index", _
            M_FormBridge_IsKnownLabelAction("DAY_PICKED_-1")
        TST_DP_AssertFalse "Label contract rejects a non-digit index", _
            M_FormBridge_IsKnownLabelAction("PICKER_ITEM_1A")
        TST_DP_AssertFalse "Label contract rejects an overlong index", _
            M_FormBridge_IsKnownLabelAction("DAY_PICKED_99999999999")

End Sub

Private Sub TST_DP_FormBridge_AssertLabelHookBindings()

'
'-------------------------------------------------------------------------------
'                        ASSERT THE LABEL HOOK BINDINGS
'-------------------------------------------------------------------------------
' PURPOSE
'   Tests that cDatePickerLabelHook binds known click, hover and drag uses and
'   rejects unknown click handlers and actions at initialization
'
' WHY THIS EXISTS
'   Before #28 an invalid handler or action name surfaced only when the user
'   clicked the label. The hook now checks the binding against the registry,
'   and these cases prove which bindings pass and which fail, and that the
'   failure names the event, owner type, label, member and action
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Loads UF_DatePicker hidden, which binds every production label hook, and
'   adds one test label to it. Binds that label with a known action, a
'   hover-only use, a drag-only use and a blank action with an unknown
'   handler; then with an unknown handler, an unknown action and a day index
'   outside the grid. Unloads every picker form instance on exit
'
' ERROR POLICY
'   Records assertion results. An unexpected error unloads every picker form
'   instance and is raised again to the calling suite
'
' DEPENDENCIES
'   UF_DatePicker
'   cDatePickerLabelHook
'   TST_DP_LabelHookBindError
'   TST_DP_IsPickerFormLoadedForTest
'   TST_DP_UnloadAllPickerFormsForTest
'
' NOTES
'   No case clicks, hovers or drags the label: binding never calls the owner
'   form, so no action, write-back or drag runs during these cases
'
' Author: Daniele Penza
' Updated: 2026-12-13
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME         As String = "M_cDP_TestUI.TST_DP_FormBridge_AssertLabelHookBindings"
    Const TEST_LABEL_NAME   As String = "Lbl_TestHookBinding"
    Const ERR_BAD_HANDLER   As Long = 517               'Matches cDatePickerLabelHook
    Const ERR_BAD_ACTION    As Long = 518               'Matches cDatePickerLabelHook

    Dim TestLabel           As MSForms.Label            'Label added to the hidden form
    Dim BindError           As Long                     'Error number of a binding
    Dim BindDescription     As String                   'Error description of a binding
    Dim ErrorNumber         As Long                     'Captured error number
    Dim ErrorDescription    As String                   'Captured error description

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
    'Enable controlled error handling
        On Error GoTo ErrorHandler

'-------------------------------------------------------------------------------
' LOAD THE FORM
'-------------------------------------------------------------------------------
    'Start from no loaded picker form
        TST_DP_UnloadAllPickerFormsForTest
    'Load the form hidden; its initialization binds every production label hook
        Load UF_DatePicker
        TST_DP_AssertTrue "Every production label hook binds when the form loads", _
            TST_DP_IsPickerFormLoadedForTest()
    'Add one hidden label to bind in the cases below
        Set TestLabel = UF_DatePicker.Controls.Add("Forms.Label.1", TEST_LABEL_NAME, False)

'-------------------------------------------------------------------------------
' KNOWN BINDINGS
'-------------------------------------------------------------------------------
    'Bind a known click action with the default click router
        BindError = TST_DP_LabelHookBindError(TestLabel, "PREV_MONTH", "HEADER", _
            "UF_PickerPanel_HandleAction", False, BindDescription)
        TST_DP_AssertEqualsLong "Label hook binds a known click action", 0, BindError
    'Bind a hover-only label with no action
        BindError = TST_DP_LabelHookBindError(TestLabel, vbNullString, "DAY", _
            "UF_PickerPanel_HandleAction", False, BindDescription)
        TST_DP_AssertEqualsLong "Label hook binds a hover-only label", 0, BindError
    'Bind a drag-only label with no action
        BindError = TST_DP_LabelHookBindError(TestLabel, vbNullString, "NONE", _
            "UF_PickerPanel_HandleAction", True, BindDescription)
        TST_DP_AssertEqualsLong "Label hook binds a drag-only label", 0, BindError
    'Leave the handler unchecked when no action is assigned
        BindError = TST_DP_LabelHookBindError(TestLabel, vbNullString, "FOOTER", _
            "UF_NotAHandler", False, BindDescription)
        TST_DP_AssertEqualsLong "Label hook keeps a blank action valid", 0, BindError

'-------------------------------------------------------------------------------
' UNKNOWN BINDINGS
'-------------------------------------------------------------------------------
    'Reject an unknown click handler and name the binding
        BindError = TST_DP_LabelHookBindError(TestLabel, "PREV_MONTH", "HEADER", _
            "UF_NotAHandler", False, BindDescription)
        TST_DP_AssertEqualsLong "Label hook rejects an unknown click handler", _
            vbObjectError + ERR_BAD_HANDLER, BindError
        TST_DP_AssertTrue "Unknown handler error names the event, owner, label and member", _
            VBA.InStr(1, BindDescription, "Event=Click | Owner=UF_DatePicker | Label=" & _
            TEST_LABEL_NAME & " | Member=UF_NotAHandler | Action=PREV_MONTH", _
            vbBinaryCompare) > 0
    'Reject an unknown click action and name the binding
        BindError = TST_DP_LabelHookBindError(TestLabel, "UNDO", "HEADER", _
            "UF_PickerPanel_HandleAction", False, BindDescription)
        TST_DP_AssertEqualsLong "Label hook rejects an unknown click action", _
            vbObjectError + ERR_BAD_ACTION, BindError
        TST_DP_AssertTrue "Unknown action error names the member and the action", _
            VBA.InStr(1, BindDescription, "Member=UF_PickerPanel_HandleAction | Action=UNDO", _
            vbBinaryCompare) > 0
    'Reject a day-cell action outside the grid
        BindError = TST_DP_LabelHookBindError(TestLabel, _
            "DAY_PICKED_" & VBA.CStr(DP_DAY_LABEL_COUNT + 1), "DAY", _
            "UF_PickerPanel_HandleAction", False, BindDescription)
        TST_DP_AssertEqualsLong "Label hook rejects a day cell outside the grid", _
            vbObjectError + ERR_BAD_ACTION, BindError

'-------------------------------------------------------------------------------
' EXIT PROCEDURE
'-------------------------------------------------------------------------------
    'Release the test label
        Set TestLabel = Nothing
    'Unload every picker form instance
        TST_DP_UnloadAllPickerFormsForTest
    'Exit before the error handler
        Exit Sub

'-------------------------------------------------------------------------------
' ERROR HANDLER
'-------------------------------------------------------------------------------
ErrorHandler:
    'Capture the error number
        ErrorNumber = Err.Number
    'Capture the error description
        ErrorDescription = Err.Description
    'Suppress cleanup errors
        On Error Resume Next
    'Release the test label
        Set TestLabel = Nothing
    'Unload every picker form instance
        TST_DP_UnloadAllPickerFormsForTest
    'Restore normal error handling
        On Error GoTo 0
    'Raise a descriptive error
        Err.Raise ErrorNumber, PROC_NAME, "Label hook binding cases failed: " & _
            ErrorDescription

End Sub

Private Function TST_DP_LabelHookBindError( _
    ByVal TestLabel As MSForms.Label, _
    ByVal ActionName As String, _
    ByVal HoverMode As String, _
    ByVal ClickHandlerName As String, _
    ByVal DragEnabled As Boolean, _
    ByRef ErrorDescription As String) As Long
'
'-------------------------------------------------------------------------------
'                  BIND A TEST LABEL HOOK AND RETURN ITS ERROR
'-------------------------------------------------------------------------------
' PURPOSE
'   Initializes a new cDatePickerLabelHook on the loaded UF_DatePicker and
'   returns the error number the binding raised
'
' WHY THIS EXISTS
'   The binding cases compare error numbers and messages; one helper keeps the
'   capture of an expected initialization error in one place
'
' INPUTS
'   TestLabel
'     Label of the loaded UF_DatePicker to bind
'
'   ActionName
'     Click action passed to Initialize; blank for a hover-only or drag-only use
'
'   HoverMode
'     Hover mode passed to Initialize
'
'   ClickHandlerName
'     Click handler name passed to Initialize
'
'   DragEnabled
'     Drag flag passed to Initialize
'
'   ErrorDescription
'     Receives the error description, or vbNullString when the binding passed
'
' RETURNS
'   0 when the binding passed, otherwise the error number Initialize raised
'
' BEHAVIOR
'   Creates a hook, initializes it, captures any error, and releases the hook
'
' ERROR POLICY
'   Captures and returns the initialization error; raises nothing
'
' DEPENDENCIES
'   cDatePickerLabelHook.Initialize
'   UF_DatePicker
'
' NOTES
'   The hook is released before the function returns, so no case leaves a live
'   event subscription on the test label
'
' Author: Daniele Penza
' Updated: 2026-12-13
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Dim LabelHook       As cDatePickerLabelHook     'Hook under test

'-------------------------------------------------------------------------------
' BIND THE HOOK
'-------------------------------------------------------------------------------
    'Create a fresh hook for this case
        Set LabelHook = New cDatePickerLabelHook
    'Initialize it and capture an expected binding error
        On Error Resume Next
        LabelHook.Initialize UF_DatePicker, TestLabel, ActionName, HoverMode, _
            ClickHandlerName, DragEnabled
        TST_DP_LabelHookBindError = Err.Number
        ErrorDescription = Err.Description
        Err.Clear
        On Error GoTo 0

'-------------------------------------------------------------------------------
' EXIT PROCEDURE
'-------------------------------------------------------------------------------
    'Release the hook
        Set LabelHook = Nothing

End Function

Private Sub TST_DP_AssertFormKey( _
    ByVal TestName As String, _
    ByVal KeyCode As Long, _
    ByVal Shift As Integer, _
    ByVal SettingsPanelVisible As Boolean, _
    ByVal PickerPanelVisible As Boolean, _
    ByVal ExpectedCommand As DP_FormKeyCommand, _
    ByVal ExpectedAmount As Long)
'
'-------------------------------------------------------------------------------
'                           ASSERT A FORM KEY COMMAND
'-------------------------------------------------------------------------------
' PURPOSE
'   Resolves one key press and asserts its command and amount
'
' WHY THIS EXISTS
'   Keeps each keyboard-map check of the FormKeys suite on one statement
'
' INPUTS
'   TestName
'     Assertion name; the amount assertion appends " (amount)"
'
'   KeyCode, Shift, SettingsPanelVisible, PickerPanelVisible
'     Arguments passed to M_FormKeys_Resolve
'
'   ExpectedCommand
'     Command the key must resolve to
'
'   ExpectedAmount
'     Amount the key must resolve to
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Starts the amount at 99 so every check also proves the amount is reset,
'   then records two assertions
'
' ERROR POLICY
'   Errors reach the calling suite
'
' DEPENDENCIES
'   M_FormKeys_Resolve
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
    Dim Amount              As Long                 'Amount the key resolves to
    Dim Command             As DP_FormKeyCommand    'Command the key resolves to

'-------------------------------------------------------------------------------
' RESOLVE KEY
'-------------------------------------------------------------------------------
    'Start from a stale amount the resolver must overwrite
        Amount = 99
    'Resolve the key press
        Command = M_FormKeys_Resolve( _
            KeyCode, Shift, SettingsPanelVisible, PickerPanelVisible, Amount)

'-------------------------------------------------------------------------------
' ASSERT RESULT
'-------------------------------------------------------------------------------
    'Assert the command and the amount
        TST_DP_AssertEqualsLong TestName, ExpectedCommand, Command
        TST_DP_AssertEqualsLong TestName & " (amount)", ExpectedAmount, Amount

End Sub

Private Function TST_DP_SettingsPanelCurrentValues() As DP_SettingsPanelValues

'
'-------------------------------------------------------------------------------
'                       READ THE SETTINGS THE PANEL SHOWS
'-------------------------------------------------------------------------------
' PURPOSE
'   Returns the current settings state as the values the panel saves
'
' WHY THIS EXISTS
'   The SettingsPanelSave suite compares the state with what it saved
'
' INPUTS
'   None
'
' RETURNS
'   The eleven settings the panel shows
'
' BEHAVIOR
'   Copies the gDP_* settings field by field
'
' ERROR POLICY
'   None
'
' DEPENDENCIES
'   gDP_* settings state of M_DP_Settings
'
' NOTES
'   None
'
' Author: Daniele Penza
' Updated: 2027-01-04
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Dim Values              As DP_SettingsPanelValues   'Values read from the state

'-------------------------------------------------------------------------------
' READ SETTINGS
'-------------------------------------------------------------------------------
    'Copy every setting the panel shows
        Values.FirstDayOfWeek = gDP_FirstDayOfWeek
        Values.UseLocalNames = gDP_UseLocalNames
        Values.ClockMode = gDP_ClockMode
        Values.SizeMode = gDP_SizeMode
        Values.HighlightWeekends = gDP_HighlightWeekends
        Values.AllowOutsideMonthSelection = gDP_AllowOutsideMonthSelection
        Values.CloseAfterSelection = gDP_CloseAfterSelection
        Values.ShowRightClick = gDP_ShowRightClick
        Values.ShowGridIcon = gDP_ShowGridIcon
        Values.OpenOnDoubleClick = gDP_OpenOnDoubleClick
        Values.UseWinAPI = gDP_UseWinAPI

'-------------------------------------------------------------------------------
' RETURN VALUE
'-------------------------------------------------------------------------------
    'Return the values
        TST_DP_SettingsPanelCurrentValues = Values

End Function

Private Function TST_DP_SettingsPanelValuesEqual( _
    ByRef Actual As DP_SettingsPanelValues, _
    ByRef Expected As DP_SettingsPanelValues) As Boolean
'
'-------------------------------------------------------------------------------
'                         COMPARE SETTINGS-PANEL VALUES
'-------------------------------------------------------------------------------
' PURPOSE
'   Returns True when two sets of panel values match in every field
'
' WHY THIS EXISTS
'   VBA cannot compare user-defined types directly
'
' INPUTS
'   Actual
'     Values read back
'
'   Expected
'     Values expected
'
' RETURNS
'   True when all eleven fields match
'
' BEHAVIOR
'   Compares the fields one by one
'
' ERROR POLICY
'   None
'
' DEPENDENCIES
'   None
'
' NOTES
'   None
'
' Author: Daniele Penza
' Updated: 2027-01-04
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' RETURN VALUE
'-------------------------------------------------------------------------------
    'Return whether every field matches
        TST_DP_SettingsPanelValuesEqual = _
            Actual.FirstDayOfWeek = Expected.FirstDayOfWeek And _
            Actual.UseLocalNames = Expected.UseLocalNames And _
            Actual.ClockMode = Expected.ClockMode And _
            Actual.SizeMode = Expected.SizeMode And _
            Actual.HighlightWeekends = Expected.HighlightWeekends And _
            Actual.AllowOutsideMonthSelection = Expected.AllowOutsideMonthSelection And _
            Actual.CloseAfterSelection = Expected.CloseAfterSelection And _
            Actual.ShowRightClick = Expected.ShowRightClick And _
            Actual.ShowGridIcon = Expected.ShowGridIcon And _
            Actual.OpenOnDoubleClick = Expected.OpenOnDoubleClick And _
            Actual.UseWinAPI = Expected.UseWinAPI

End Function

Private Function TST_DP_SettingsPanelAnyChange(ByRef Changes As DP_SettingsPanelChanges) As Boolean

'
'-------------------------------------------------------------------------------
'                       DETECT ANY SETTINGS-PANEL CHANGE
'-------------------------------------------------------------------------------
' PURPOSE
'   Returns True when a save reported at least one changed setting
'
' WHY THIS EXISTS
'   The SettingsPanelSave suite asserts a save of unchanged values reports
'   nothing
'
' INPUTS
'   Changes
'     Change report returned by M_SettingsPanel_Commit
'
' RETURNS
'   True when any flag is set
'
' BEHAVIOR
'   Combines the twelve flags
'
' ERROR POLICY
'   None
'
' DEPENDENCIES
'   None
'
' NOTES
'   None
'
' Author: Daniele Penza
' Updated: 2027-01-04
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' RETURN VALUE
'-------------------------------------------------------------------------------
    'Return whether any flag is set
        TST_DP_SettingsPanelAnyChange = _
            Changes.FirstDayOfWeek Or _
            Changes.UseLocalNames Or _
            Changes.ClockMode Or _
            Changes.SizeMode Or _
            Changes.HighlightWeekends Or _
            Changes.AllowOutsideMonthSelection Or _
            Changes.CloseAfterSelection Or _
            Changes.ShowRightClick Or _
            Changes.ShowGridIcon Or _
            Changes.OpenOnDoubleClick Or _
            Changes.UseWinAPI Or _
            Changes.EnableKeyboardShortcut

End Function

Private Function TST_DP_SettingsPanelCommitError(ByRef Values As DP_SettingsPanelValues) As Long

'
'-------------------------------------------------------------------------------
'                RUN A SETTINGS-PANEL SAVE AND CAPTURE ITS ERROR
'-------------------------------------------------------------------------------
' PURPOSE
'   Commits panel values and returns the error the save raised, or 0
'
' WHY THIS EXISTS
'   The rollback and refusal checks need the error number and then the state
'
' INPUTS
'   Values
'     Values to commit
'
' RETURNS
'   The error number, or 0 when the save completed
'
' BEHAVIOR
'   Runs M_SettingsPanel_Commit under a local handler
'
' ERROR POLICY
'   Captures every error and clears it
'
' DEPENDENCIES
'   M_SettingsPanel_Commit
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
    Const PROC_NAME           As String = "M_cDP_TestUI.TST_DP_SettingsPanelCommitError"    'Current procedure name

    Dim Changes             As DP_SettingsPanelChanges  'Change report of a completed save

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
    'Capture any error the save raises
        On Error GoTo SaveFailed

'-------------------------------------------------------------------------------
' RUN THE SAVE
'-------------------------------------------------------------------------------
    'Commit the values
        Changes = M_SettingsPanel_Commit(Values)
    'Report a save that completed
        TST_DP_SettingsPanelCommitError = 0

'-------------------------------------------------------------------------------
' EXIT PROCEDURE
'-------------------------------------------------------------------------------
    'Exit before the error handler
        Exit Function

'-------------------------------------------------------------------------------
' ERROR HANDLER
'-------------------------------------------------------------------------------
SaveFailed:
    'Report the error the save raised
        TST_DP_SettingsPanelCommitError = Err.Number
        Err.Clear

End Function

'
'-------------------------------------------------------------------------------
'
'                            EXPECTED-ERROR HELPERS
'
'-------------------------------------------------------------------------------
'

Private Sub TST_DP_ExpectError_SelectDateZero()

'
'-------------------------------------------------------------------------------
'                     EXPECT ERROR: SELECT DATE ZERO VALUE
'-------------------------------------------------------------------------------
' PURPOSE
'   Asserts that M_Picker_SelectDate raises for a zero date. A missing error is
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
'   Calls M_Picker_SelectDate with 0. Records a FAIL when the call returns, and
'   a PASS with the error description when it raises
'
' ERROR POLICY
'   The expected error is caught by ExpectedError and cleared
'
' DEPENDENCIES
'   M_Picker_SelectDate, TST_DP_RecordPass, TST_DP_RecordFail
'
' NOTES
'   Called by TST_DP_RunSuite_SelectDate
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
    'Call M_Picker_SelectDate with a zero date to trigger the expected error
        M_Picker_SelectDate 0

'-------------------------------------------------------------------------------
' RECORD MISSING ERROR
'-------------------------------------------------------------------------------
    'Record a failure when no error was raised
        TST_DP_RecordFail "Zero date raises in M_Picker_SelectDate", "No error was raised"
        Exit Sub

'-------------------------------------------------------------------------------
' EXPECTED ERROR
'-------------------------------------------------------------------------------
ExpectedError:
    'Record the expected error as a pass
        TST_DP_RecordPass "Zero date raises in M_Picker_SelectDate", Err.Description
        Err.Clear

End Sub
