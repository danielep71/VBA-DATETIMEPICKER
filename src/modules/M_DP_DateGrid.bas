Attribute VB_Name = "M_DP_DateGrid"

Option Explicit
Option Private Module

'
'-------------------------------------------------------------------------------
' MODULE: M_DP_DateGrid
'-------------------------------------------------------------------------------
' PURPOSE
'   Computes the calendar-grid values the DatePicker form renders: which
'   months can be displayed, the first date of the 6 x 7 grid, the visual
'   state of each day cell and the month reached by header navigation
'
' WHY THIS EXISTS
'   UF_DatePicker repeated the same display-month checks in six procedures
'   and the same day-cell state rules in four. None of it needs a control,
'   so it lives here, where the regression harness can test it without
'   opening the form (#60)
'
' INPUTS
'   None at module level
'
' RETURNS
'   Nothing at module level
'
' BEHAVIOR
'   Provides:
'     - M_DateGrid_ValidateDisplayMonth, which rejects a month the grid
'       cannot render
'     - M_DateGrid_GetFirstVisibleDate, which returns the date in the
'       grid's first cell
'     - M_DateGrid_ResolveHighlightedDate, which picks the keyboard date
'       or else the selected date as the highlighted cell
'     - M_DateGrid_GetDayCellState, which classifies one day cell
'     - M_DateGrid_ShiftDisplayMonth, which moves the displayed month by
'       a number of months
'
' ERROR POLICY
'   Each procedure documents its own policy. Validation failures raise
'   descriptive runtime errors with the procedure as the source
'
' DEPENDENCIES
'   M_DP_Shared (DP_MIN_YEAR, DP_MAX_YEAR)
'   M_DP_DatePolicy (M_DatePolicy_CanSelectDate)
'   M_DP_Settings (M_Settings_IsValidFirstDayOfWeek)
'
' NOTES
'   Option Private Module keeps these helpers out of other VBA projects and
'   out of the macro dialog. Nothing here reads or changes form state; the
'   form passes every value in and applies the result to its controls
'
' UPDATED
'   2026-12-05
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' PRIVATE CONSTANTS
'-------------------------------------------------------------------------------
    Private Const DP_GRID_FIRST_RENDERABLE_YEAR    As Long = 100            'January of this year has no complete grid
    Private Const DP_GRID_LAST_RENDERABLE_YEAR     As Long = 9999           'December of this year has no complete grid
    Private Const DP_GRID_MONTHS_PER_YEAR          As Long = 12             'Months in a year

'-------------------------------------------------------------------------------
' PUBLIC TYPES
'-------------------------------------------------------------------------------
    Public Type DP_DayCellState
        IsOutsideMonth                             As Boolean               'Cell date is not in the displayed month
        IsToday                                    As Boolean               'Cell date is today
        IsSelected                                 As Boolean               'Cell date is the highlighted date
        IsSelectable                               As Boolean               'Selection policy accepts the cell date
        IsWeekend                                  As Boolean               'Cell date is a Saturday or a Sunday
    End Type


'
'-------------------------------------------------------------------------------
'
'                                 DISPLAY MONTH
'
'-------------------------------------------------------------------------------
'

Public Sub M_DateGrid_ValidateDisplayMonth( _
    ByVal DisplayYear As Long, _
    ByVal DisplayMonth As Long)
'
'-------------------------------------------------------------------------------
'                            VALIDATE DISPLAY MONTH
'-------------------------------------------------------------------------------
' PURPOSE
'   Raises when the calendar grid cannot display the given month
'
' WHY THIS EXISTS
'   The form checked the same four conditions before initializing the
'   display period, moving the keyboard date, navigating the header and
'   populating the grid
'
' INPUTS
'   DisplayYear
'     Year to display
'
'   DisplayMonth
'     Month to display, 1 to 12
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Rejects, in order:
'     - a year outside DP_MIN_YEAR to DP_MAX_YEAR
'     - a month outside 1 to 12
'     - January of the first year, whose grid would start before the
'       earliest VBA date
'     - December of the last year, whose grid would end after the latest
'       VBA date
'
' ERROR POLICY
'   Raises vbObjectError + 513 to 516 with this procedure as the source
'
' DEPENDENCIES
'   DP_MIN_YEAR
'   DP_MAX_YEAR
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
    Const PROC_NAME As String = "M_DP_DateGrid.M_DateGrid_ValidateDisplayMonth"

'-------------------------------------------------------------------------------
' VALIDATE YEAR AND MONTH
'-------------------------------------------------------------------------------
    'Reject a year outside the supported range
        If DisplayYear < DP_MIN_YEAR Or DisplayYear > DP_MAX_YEAR Then
            Err.Raise vbObjectError + 513, PROC_NAME, _
                "Display year must be between " & VBA.CStr(DP_MIN_YEAR) & _
                " and " & VBA.CStr(DP_MAX_YEAR)
        End If
    'Reject a month outside 1 to 12
        If DisplayMonth < 1 Or DisplayMonth > DP_GRID_MONTHS_PER_YEAR Then
            Err.Raise vbObjectError + 514, PROC_NAME, _
                "Display month must be between 1 and 12"
        End If

'-------------------------------------------------------------------------------
' VALIDATE GRID EDGES
'-------------------------------------------------------------------------------
    'Reject the first month, whose leading cells precede the earliest VBA date
        If DisplayYear = DP_GRID_FIRST_RENDERABLE_YEAR And DisplayMonth = 1 Then
            Err.Raise vbObjectError + 515, PROC_NAME, _
                "January " & VBA.CStr(DP_GRID_FIRST_RENDERABLE_YEAR) & _
                " cannot render a complete DatePicker grid"
        End If
    'Reject the last month, whose trailing cells follow the latest VBA date
        If DisplayYear = DP_GRID_LAST_RENDERABLE_YEAR And _
            DisplayMonth = DP_GRID_MONTHS_PER_YEAR Then
            Err.Raise vbObjectError + 516, PROC_NAME, _
                "December " & VBA.CStr(DP_GRID_LAST_RENDERABLE_YEAR) & _
                " cannot render a complete DatePicker grid"
        End If

End Sub

Public Sub M_DateGrid_ShiftDisplayMonth( _
    ByRef DisplayYear As Long, _
    ByRef DisplayMonth As Long, _
    ByVal MonthOffset As Long)
'
'-------------------------------------------------------------------------------
'                              SHIFT DISPLAY MONTH
'-------------------------------------------------------------------------------
' PURPOSE
'   Moves a displayed month forward or backward by a number of months
'
' WHY THIS EXISTS
'   Header month and year navigation both move the displayed month and
'   must stop at the same grid edges
'
' INPUTS
'   DisplayYear
'     Displayed year; receives the new year
'
'   DisplayMonth
'     Displayed month; receives the new month
'
'   MonthOffset
'     Months to move; negative moves backward, 12 moves one year
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Validates the current month, computes the target month with integer
'   arithmetic, validates the target month and only then updates both
'   arguments
'
' ERROR POLICY
'   Raises the M_DateGrid_ValidateDisplayMonth error for an invalid current
'   or target month. The arguments are unchanged when it raises
'
' DEPENDENCIES
'   M_DateGrid_ValidateDisplayMonth
'
' NOTES
'   Integer arithmetic keeps a target before year 100 a validation error;
'   DateSerial would read such a year as a two-digit year
'
' Author: Daniele Penza
' Updated: 2026-12-05
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME As String = "M_DP_DateGrid.M_DateGrid_ShiftDisplayMonth"

    Dim MonthIndex          As Long             'Months since year 0 of the target month
    Dim NewYear             As Long             'Target year
    Dim NewMonth            As Long             'Target month

'-------------------------------------------------------------------------------
' VALIDATE CURRENT MONTH
'-------------------------------------------------------------------------------
    'Reject a current month the grid cannot display
        M_DateGrid_ValidateDisplayMonth DisplayYear, DisplayMonth

'-------------------------------------------------------------------------------
' RESOLVE TARGET MONTH
'-------------------------------------------------------------------------------
    'Count months from year 0 so the offset can cross year boundaries
        MonthIndex = (DisplayYear * DP_GRID_MONTHS_PER_YEAR) + (DisplayMonth - 1) + MonthOffset
    'Split the month count back into a year and a month
        NewYear = MonthIndex \ DP_GRID_MONTHS_PER_YEAR
        NewMonth = (MonthIndex Mod DP_GRID_MONTHS_PER_YEAR) + 1

'-------------------------------------------------------------------------------
' VALIDATE TARGET MONTH
'-------------------------------------------------------------------------------
    'Reject a target month the grid cannot display
        M_DateGrid_ValidateDisplayMonth NewYear, NewMonth

'-------------------------------------------------------------------------------
' RETURN VALUE
'-------------------------------------------------------------------------------
    'Return the target month
        DisplayYear = NewYear
        DisplayMonth = NewMonth

End Sub

'
'-------------------------------------------------------------------------------
'
'                                  GRID CELLS
'
'-------------------------------------------------------------------------------
'

Public Function M_DateGrid_GetFirstVisibleDate( _
    ByVal DisplayYear As Long, _
    ByVal DisplayMonth As Long, _
    ByVal FirstDayOfWeek As Long) As Date
'
'-------------------------------------------------------------------------------
'                            GET FIRST VISIBLE DATE
'-------------------------------------------------------------------------------
' PURPOSE
'   Returns the date shown in the first cell of the calendar grid
'
' WHY THIS EXISTS
'   The grid starts on the configured first day of the week, so its first
'   cell usually belongs to the previous month
'
' INPUTS
'   DisplayYear
'     Displayed year
'
'   DisplayMonth
'     Displayed month
'
'   FirstDayOfWeek
'     vbSunday or vbMonday
'
' RETURNS
'   The last FirstDayOfWeek on or before the first day of the month
'
' BEHAVIOR
'   Validates the month and the first day, then steps back from the first
'   of the month to the first day of its week
'
' ERROR POLICY
'   Raises the M_DateGrid_ValidateDisplayMonth error for an invalid month
'   and vbObjectError + 517 for an invalid first day
'
' DEPENDENCIES
'   M_DateGrid_ValidateDisplayMonth
'   M_Settings_IsValidFirstDayOfWeek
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
    Const PROC_NAME As String = "M_DP_DateGrid.M_DateGrid_GetFirstVisibleDate"

    Dim StartOfMonth        As Date             'First day of the displayed month
    Dim StartOfMonthDay     As Long             'Week position of that day, 1 to 7

'-------------------------------------------------------------------------------
' VALIDATE INPUTS
'-------------------------------------------------------------------------------
    'Reject a month the grid cannot display
        M_DateGrid_ValidateDisplayMonth DisplayYear, DisplayMonth
    'Reject a first day other than Sunday or Monday
        If Not M_Settings_IsValidFirstDayOfWeek(FirstDayOfWeek) Then
            Err.Raise vbObjectError + 517, PROC_NAME, _
                "FirstDayOfWeek must be vbSunday or vbMonday"
        End If

'-------------------------------------------------------------------------------
' RETURN VALUE
'-------------------------------------------------------------------------------
    'Resolve the first day of the displayed month
        StartOfMonth = VBA.DateSerial(DisplayYear, DisplayMonth, 1)
    'Resolve its position in a week that starts on FirstDayOfWeek
        StartOfMonthDay = VBA.Weekday(StartOfMonth, FirstDayOfWeek)
    'Step back to the first day of that week
        M_DateGrid_GetFirstVisibleDate = VBA.DateAdd("d", -StartOfMonthDay + 1, StartOfMonth)

End Function

Public Function M_DateGrid_ResolveHighlightedDate( _
    ByVal HasKeyboardDate As Boolean, _
    ByVal KeyboardDate As Date, _
    ByVal HasSelectedDate As Boolean, _
    ByVal SelectedDate As Date, _
    ByRef HighlightedDate As Date) As Boolean
'
'-------------------------------------------------------------------------------
'                           RESOLVE HIGHLIGHTED DATE
'-------------------------------------------------------------------------------
' PURPOSE
'   Picks the date the grid shows as selected
'
' WHY THIS EXISTS
'   Rendering, single-cell refresh and hover all highlight the keyboard
'   date first and fall back to the last selected date
'
' INPUTS
'   HasKeyboardDate
'     True when the form holds a keyboard date
'
'   KeyboardDate
'     The keyboard date
'
'   HasSelectedDate
'     True when a date was selected before
'
'   SelectedDate
'     The selected date
'
'   HighlightedDate
'     Receives the highlighted date without its time part
'
' RETURNS
'   True when a date is highlighted; False leaves HighlightedDate unchanged
'
' BEHAVIOR
'   Returns the keyboard date when there is one, otherwise the selected
'   date when there is one. DateSerial drops the time part without the
'   string round trip DateValue makes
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
' Updated: 2026-12-05
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' RETURN VALUE
'-------------------------------------------------------------------------------
    'Prefer the keyboard date
        If HasKeyboardDate Then
            HighlightedDate = VBA.DateSerial( _
                VBA.Year(KeyboardDate), VBA.Month(KeyboardDate), VBA.Day(KeyboardDate))
            M_DateGrid_ResolveHighlightedDate = True
    'Fall back to the selected date
        ElseIf HasSelectedDate Then
            HighlightedDate = VBA.DateSerial( _
                VBA.Year(SelectedDate), VBA.Month(SelectedDate), VBA.Day(SelectedDate))
            M_DateGrid_ResolveHighlightedDate = True
        End If

End Function

Public Function M_DateGrid_GetDayCellState( _
    ByVal CellDate As Date, _
    ByVal DisplayYear As Long, _
    ByVal DisplayMonth As Long, _
    ByVal TodayDate As Date, _
    ByVal HasHighlightedDate As Boolean, _
    ByVal HighlightedDate As Date) As DP_DayCellState
'
'-------------------------------------------------------------------------------
'                              GET DAY CELL STATE
'-------------------------------------------------------------------------------
' PURPOSE
'   Classifies one day cell for rendering and hover
'
' WHY THIS EXISTS
'   The form applied the same outside-month, today, selected, selectable
'   and weekend rules in four procedures
'
' INPUTS
'   CellDate
'     Date of the cell, without a time part
'
'   DisplayYear
'     Displayed year
'
'   DisplayMonth
'     Displayed month
'
'   TodayDate
'     Today's date, without a time part
'
'   HasHighlightedDate
'     True when a date is highlighted
'
'   HighlightedDate
'     The highlighted date, without a time part
'
' RETURNS
'   A DP_DayCellState with every flag set
'
' BEHAVIOR
'   Compares the cell date with the displayed month, today and the
'   highlighted date, asks M_DatePolicy_CanSelectDate whether it can be
'   selected and checks whether it falls on a Saturday or a Sunday
'
' ERROR POLICY
'   None. M_DatePolicy_CanSelectDate fails closed
'
' DEPENDENCIES
'   M_DatePolicy_CanSelectDate
'
' NOTES
'   IsWeekend is set whether or not weekends are highlighted; the caller
'   applies the setting
'
' Author: Daniele Penza
' Updated: 2026-12-05
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME As String = "M_DP_DateGrid.M_DateGrid_GetDayCellState"

    Dim State               As DP_DayCellState  'Result being built
    Dim WeekdaySunBasis     As Long             'Weekday with Sunday as 1

'-------------------------------------------------------------------------------
' CLASSIFY CELL
'-------------------------------------------------------------------------------
    'Mark a cell outside the displayed month
        State.IsOutsideMonth = _
            (VBA.Year(CellDate) <> DisplayYear Or VBA.Month(CellDate) <> DisplayMonth)
    'Mark today
        State.IsToday = (CellDate = TodayDate)
    'Mark the highlighted date
        If HasHighlightedDate Then State.IsSelected = (CellDate = HighlightedDate)
    'Ask the selection policy
        State.IsSelectable = M_DatePolicy_CanSelectDate(CellDate, DisplayYear, DisplayMonth)
    'Mark a Saturday or a Sunday
        WeekdaySunBasis = VBA.Weekday(CellDate, vbSunday)
        State.IsWeekend = (WeekdaySunBasis = vbSaturday Or WeekdaySunBasis = vbSunday)

'-------------------------------------------------------------------------------
' RETURN VALUE
'-------------------------------------------------------------------------------
    'Return the classification
        M_DateGrid_GetDayCellState = State

End Function
