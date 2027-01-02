Attribute VB_Name = "M_DP_FormLayout"

Option Explicit
Option Private Module

'
'-------------------------------------------------------------------------------
' MODULE: M_DP_FormLayout
'-------------------------------------------------------------------------------
' PURPOSE
'   Owns the geometry of the DatePicker calendar grid: the weekday row and
'   day-cell constants, the grid's width and bottom edge, and the check that
'   the constants describe a valid grid
'
' WHY THIS EXISTS
'   The form placed the header, footer and panels from these values and
'   carried a layout check nothing could call. Here the check runs in the
'   regression harness without opening the form (#60)
'
' INPUTS
'   None at module level
'
' RETURNS
'   Nothing at module level
'
' BEHAVIOR
'   Provides:
'     - the DP_DOW_* and DP_DAY_* grid constants
'     - M_FormLayout_GetCalendarGridWidth and
'       M_FormLayout_GetCalendarGridBottom, which the form uses to place
'       the footer, the divider and the overlay panels
'     - M_FormLayout_ValidateCalendarGrid, which rejects inconsistent grid
'       constants
'
' ERROR POLICY
'   Each procedure documents its own policy
'
' DEPENDENCIES
'   None
'
' NOTES
'   Option Private Module keeps these members out of other VBA projects and
'   out of the macro dialog. Colors, fonts and the other form sections keep
'   their constants in UF_DatePicker, next to the controls they style
'
' UPDATED
'   2027-01-02
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' PUBLIC CONSTANTS
'-------------------------------------------------------------------------------
    'Weekday row
    Public Const DP_DOW_LABEL_WIDTH                As Single = 30           'Weekday label width
    Public Const DP_DOW_LABEL_HEIGHT               As Single = 16           'Weekday label height
    Public Const DP_DOW_LABEL_HORIZONTAL_STEP      As Single = 30           'Weekday label horizontal step

    'Day grid
    Public Const DP_DAY_GRID_START_LEFT            As Single = 10           'Calendar grid left
    Public Const DP_DAY_GRID_START_TOP             As Single = 60           'Calendar grid first-row top
    Public Const DP_DAY_GRID_ROWS                  As Long = 6              'Calendar grid rows
    Public Const DP_DAY_LABELS_PER_ROW             As Long = 7              'Calendar grid columns
    Public Const DP_DAY_LABEL_COUNT                As Long = 42             'Calendar grid cell count

    'Picker panel
    Public Const DP_PICKER_ITEM_COUNT              As Long = 12             'Month / year picker item count
    Public Const DP_PICKER_ITEMS_PER_ROW           As Long = 3              'Month / year picker items per row

    'Day text labels
    Public Const DP_DAY_LABEL_WIDTH                As Single = 18           'Day text label width
    Public Const DP_DAY_LABEL_HEIGHT               As Single = 15           'Day text label height
    Public Const DP_DAY_LABEL_HORIZONTAL_STEP      As Single = 30           'Day text label horizontal step
    Public Const DP_DAY_LABEL_VERTICAL_STEP        As Single = 25           'Day text label vertical step

    'Day background cells
    Public Const DP_DAY_CELL_WIDTH                 As Single = 24           'Day background cell width
    Public Const DP_DAY_CELL_HEIGHT                As Single = 22           'Day background cell height


'
'-------------------------------------------------------------------------------
'
'                                 CALENDAR GRID
'
'-------------------------------------------------------------------------------
'

Public Function M_FormLayout_GetCalendarGridWidth() As Single

'
'-------------------------------------------------------------------------------
'                            GET CALENDAR GRID WIDTH
'-------------------------------------------------------------------------------
' PURPOSE
'   Returns the width of the day grid, from the first label's left edge to
'   the last label's right edge
'
' WHY THIS EXISTS
'   The footer and the overlay panels are sized and centered on the grid
'
' INPUTS
'   None
'
' RETURNS
'   The grid width in points
'
' BEHAVIOR
'   Adds the label width to the horizontal steps between the first and the
'   last column
'
' ERROR POLICY
'   None
'
' DEPENDENCIES
'   DP_DAY_LABEL_WIDTH
'   DP_DAY_LABEL_HORIZONTAL_STEP
'   DP_DAY_LABELS_PER_ROW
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
    'Return the label width plus the steps between the columns
        M_FormLayout_GetCalendarGridWidth = VBA.CSng( _
            DP_DAY_LABEL_WIDTH + _
            (DP_DAY_LABEL_HORIZONTAL_STEP * (DP_DAY_LABELS_PER_ROW - 1)))

End Function

Public Function M_FormLayout_GetCalendarGridBottom() As Single

'
'-------------------------------------------------------------------------------
'                           GET CALENDAR GRID BOTTOM
'-------------------------------------------------------------------------------
' PURPOSE
'   Returns the bottom edge of the last row of day labels
'
' WHY THIS EXISTS
'   The divider and the footer start below the grid
'
' INPUTS
'   None
'
' RETURNS
'   The bottom edge in points from the top of the form
'
' BEHAVIOR
'   Adds the vertical steps between the first and the last row and the
'   label height to the grid top
'
' ERROR POLICY
'   None
'
' DEPENDENCIES
'   DP_DAY_GRID_START_TOP
'   DP_DAY_LABEL_VERTICAL_STEP
'   DP_DAY_GRID_ROWS
'   DP_DAY_LABEL_HEIGHT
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
    'Return the grid top plus the row steps and one label height
        M_FormLayout_GetCalendarGridBottom = VBA.CSng( _
            DP_DAY_GRID_START_TOP + _
            (DP_DAY_LABEL_VERTICAL_STEP * (DP_DAY_GRID_ROWS - 1)) + _
            DP_DAY_LABEL_HEIGHT)

End Function

Public Sub M_FormLayout_ValidateCalendarGrid()

'
'-------------------------------------------------------------------------------
'                            VALIDATE CALENDAR GRID
'-------------------------------------------------------------------------------
' PURPOSE
'   Raises when the grid constants cannot describe a valid calendar grid
'
' WHY THIS EXISTS
'   The constants are developer-owned and never validated at run time; the
'   regression harness runs this check instead
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Requires every size, step and count to be positive and the cell count
'   to equal rows times columns
'
' ERROR POLICY
'   Raises vbObjectError + 513 to 525 with this procedure as the source
'
' DEPENDENCIES
'   DP_DOW_* and DP_DAY_* constants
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
    Const PROC_NAME As String = "M_DP_FormLayout.M_FormLayout_ValidateCalendarGrid"

'-------------------------------------------------------------------------------
' VALIDATE DAY LABELS
'-------------------------------------------------------------------------------
    'Require positive day-label sizes and steps
        If DP_DAY_LABEL_WIDTH <= 0 Then
            Err.Raise vbObjectError + 513, PROC_NAME, "DP_DAY_LABEL_WIDTH must be greater than zero"
        End If
        If DP_DAY_LABEL_HEIGHT <= 0 Then
            Err.Raise vbObjectError + 514, PROC_NAME, "DP_DAY_LABEL_HEIGHT must be greater than zero"
        End If
        If DP_DAY_LABEL_HORIZONTAL_STEP <= 0 Then
            Err.Raise vbObjectError + 515, PROC_NAME, _
                "DP_DAY_LABEL_HORIZONTAL_STEP must be greater than zero"
        End If
        If DP_DAY_LABEL_VERTICAL_STEP <= 0 Then
            Err.Raise vbObjectError + 516, PROC_NAME, _
                "DP_DAY_LABEL_VERTICAL_STEP must be greater than zero"
        End If

'-------------------------------------------------------------------------------
' VALIDATE WEEKDAY LABELS
'-------------------------------------------------------------------------------
    'Require positive weekday-label sizes and steps
        If DP_DOW_LABEL_WIDTH <= 0 Then
            Err.Raise vbObjectError + 517, PROC_NAME, "DP_DOW_LABEL_WIDTH must be greater than zero"
        End If
        If DP_DOW_LABEL_HEIGHT <= 0 Then
            Err.Raise vbObjectError + 518, PROC_NAME, "DP_DOW_LABEL_HEIGHT must be greater than zero"
        End If
        If DP_DOW_LABEL_HORIZONTAL_STEP <= 0 Then
            Err.Raise vbObjectError + 519, PROC_NAME, _
                "DP_DOW_LABEL_HORIZONTAL_STEP must be greater than zero"
        End If

'-------------------------------------------------------------------------------
' VALIDATE GRID SHAPE
'-------------------------------------------------------------------------------
    'Require positive row, column and cell counts
        If DP_DAY_GRID_ROWS <= 0 Then
            Err.Raise vbObjectError + 520, PROC_NAME, "DP_DAY_GRID_ROWS must be greater than zero"
        End If
        If DP_DAY_LABELS_PER_ROW <= 0 Then
            Err.Raise vbObjectError + 521, PROC_NAME, "DP_DAY_LABELS_PER_ROW must be greater than zero"
        End If
        If DP_DAY_LABEL_COUNT <= 0 Then
            Err.Raise vbObjectError + 522, PROC_NAME, "DP_DAY_LABEL_COUNT must be greater than zero"
        End If
    'Require one cell for every row and column
        If DP_DAY_GRID_ROWS * DP_DAY_LABELS_PER_ROW <> DP_DAY_LABEL_COUNT Then
            Err.Raise vbObjectError + 523, PROC_NAME, _
                "DP_DAY_LABEL_COUNT must equal DP_DAY_GRID_ROWS * DP_DAY_LABELS_PER_ROW"
        End If

'-------------------------------------------------------------------------------
' VALIDATE DAY CELLS
'-------------------------------------------------------------------------------
    'Require positive background-cell sizes
        If DP_DAY_CELL_WIDTH <= 0 Then
            Err.Raise vbObjectError + 524, PROC_NAME, "DP_DAY_CELL_WIDTH must be greater than zero"
        End If
        If DP_DAY_CELL_HEIGHT <= 0 Then
            Err.Raise vbObjectError + 525, PROC_NAME, "DP_DAY_CELL_HEIGHT must be greater than zero"
        End If

End Sub
