Attribute VB_Name = "M_DEMO_FORMAT"

Option Explicit
Option Private Module

'
'-------------------------------------------------------------------------------
' MODULE: M_DEMO_FORMAT
'-------------------------------------------------------------------------------
' PURPOSE
'   Formatting and layout primitives of the demo sheets: borders, label,
'   input and output cells, band headers, and the range checks the other
'   builder modules share.
'
' WHY THIS EXISTS
'   Every demo sheet draws its cells with the same tokens. Keeping the
'   primitives in one module keeps the look consistent across sheets.
'
' INPUTS
'   None at module level
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   - formatting: DEMO_SetRangeBorder, DEMO_Format_*, DEMO_Write_BandHeader
'   - range helpers: DEMO_RangeBelongsToWorksheet, DEMO_IsSingleRowRange
'
' ERROR POLICY
'   Public helpers validate their arguments and raise vbObjectError-based
'   errors with "M_DEMO_FORMAT.<procedure>" as the source.
'
' DEPENDENCIES
'   Excel object model.
'   Consumers: M_DEMO_BUILDER, M_DEMO_TABLE, M_DEMO_BUTTONS,
'   demo/M_DP_DEMO.bas and demo/test/M_DEMO_TEST.bas.
'
' NOTES
'   Option Private Module: the Public procedures are project-internal and do
'   not appear in the Macros dialog.
'
'   Split out of M_DEMO_BUILDER (#62).
'
' UPDATED
'   2026-12-12
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' PUBLIC CONSTANTS
'-------------------------------------------------------------------------------
    'Color other components read: M_DP_DEMO paints input cells
    Public Const DEMO_COLOR_INPUT_FILL              As Long = 13172735  'Pale yellow - editable input cell

'-------------------------------------------------------------------------------
' PRIVATE CONSTANTS
'-------------------------------------------------------------------------------
    'Cells and labels
    Private Const DEMO_COLOR_TEXT                   As Long = 0         'Black - label and output text
    Private Const DEMO_COLOR_BORDER                 As Long = 0         'Black - cell borders
    Private Const DEMO_COLOR_LABEL_FILL             As Long = 15787740  'Pale blue - label cell

'-------------------------------------------------------------------------------
'
'                                  FORMATTING
'
'-------------------------------------------------------------------------------

Public Sub DEMO_SetRangeBorder( _
    ByVal Target As Range, _
    Optional ByVal BorderColor As Long = 0, _
    Optional ByVal BorderWeight As XlBorderWeight = xlThin, _
    Optional ByVal IncludeInside As Boolean = True, _
    Optional ByVal InsideColor As Long = vbWhite)
'
'-------------------------------------------------------------------------------
'                               SET RANGE BORDER
'-------------------------------------------------------------------------------
' PURPOSE
'   Applies a consistent border format to a target range.
'
' WHY THIS EXISTS
'   Border formatting is often repeated across DEMO-sheet setup and reporting
'   routines.
'
'   This helper centralizes the logic so callers can apply:
'     - outside borders only, or
'     - outside + inside borders
'
'   using one small reusable routine.
'
' INPUTS
'   Target
'     The range to format.
'
'   BorderColor (optional)
'     The outside-border color as a VBA Long.
'     Default = 0 => black => RGB(0, 0, 0)
'
'   BorderWeight (optional)
'     The Excel border weight to apply.
'     Default = xlThin
'
'   IncludeInside (optional)
'     TRUE  => apply inside horizontal and vertical borders where applicable
'     FALSE => apply outside borders only
'
'   InsideColor (optional)
'     The inside-border color as a VBA Long.
'     Default = vbWhite
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   - Exits quietly if Target Is Nothing
'   - Applies left / top / bottom / right borders
'   - Optionally applies inside horizontal and vertical borders
'   - Uses xlContinuous as the line style
'
' ERROR POLICY
'   Raises errors normally
'
' DEPENDENCIES
'   - Excel Range object model
'   - XlBordersIndex constants
'   - XlBorderWeight constants
'
' NOTES
'   - Inside borders are meaningful only for multi-cell ranges
'   - BorderColor = 0 corresponds to black
'   - InsideColor defaults to white so the caller can visually separate inner
'     grid lines from the outer frame when desired
'
' Author: Daniele Penza
' Updated: 2026-04-24
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' VALIDATE
'-------------------------------------------------------------------------------
    'Exit quietly when no target range was supplied
        If Target Is Nothing Then Exit Sub

'-------------------------------------------------------------------------------
' APPLY OUTSIDE BORDERS
'-------------------------------------------------------------------------------
    'Apply the left border
        With Target.Borders(xlEdgeLeft)
            .LineStyle = xlContinuous
            .Weight = BorderWeight
            .Color = BorderColor
        End With

    'Apply the top border
        With Target.Borders(xlEdgeTop)
            .LineStyle = xlContinuous
            .Weight = BorderWeight
            .Color = BorderColor
        End With

    'Apply the bottom border
        With Target.Borders(xlEdgeBottom)
            .LineStyle = xlContinuous
            .Weight = BorderWeight
            .Color = BorderColor
        End With

    'Apply the right border
        With Target.Borders(xlEdgeRight)
            .LineStyle = xlContinuous
            .Weight = BorderWeight
            .Color = BorderColor
        End With

'-------------------------------------------------------------------------------
' APPLY INSIDE BORDERS
'-------------------------------------------------------------------------------
    'Apply inside borders only when requested
        If IncludeInside Then

            'Apply the inside horizontal borders
            With Target.Borders(xlInsideHorizontal)
                .LineStyle = xlContinuous
                .Weight = BorderWeight
                .Color = InsideColor
            End With

            'Apply the inside vertical borders
            With Target.Borders(xlInsideVertical)
                .LineStyle = xlContinuous
                .Weight = BorderWeight
                .Color = InsideColor
            End With

        End If

End Sub

Public Sub DEMO_Format_Labels( _
    ByVal TargetRange As Range)
'
'-------------------------------------------------------------------------------
'                                 FORMAT LABELS
'-------------------------------------------------------------------------------
' PURPOSE
'   Applies a standard label format to a target range.
'
' WHY THIS EXISTS
'   DEMO sheets often contain repeated label blocks that should share a common
'   visual treatment.
'
' INPUTS
'   TargetRange
'     Range to format as a label block.
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   - Exits quietly if TargetRange Is Nothing
'   - Applies fill, alignment, and bold formatting
'   - Applies borders
'
' ERROR POLICY
'   Raises errors normally
'
' DEPENDENCIES
'   DEMO_COLOR_LABEL_FILL, DEMO_COLOR_TEXT, DEMO_COLOR_BORDER
'   DEMO_SetRangeBorder
'
' NOTES
'   None
'
' Author: Daniele Penza
' Updated: 2026-12-05
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' VALIDATE
'-------------------------------------------------------------------------------
    'Exit quietly when no target range was supplied
        If TargetRange Is Nothing Then Exit Sub

'-------------------------------------------------------------------------------
' APPLY FORMAT
'-------------------------------------------------------------------------------
    'Apply the standard label formatting
        With TargetRange
            .Interior.Color = DEMO_COLOR_LABEL_FILL
            .Font.Color = DEMO_COLOR_TEXT
            .VerticalAlignment = xlCenter
            .HorizontalAlignment = xlLeft
            .Font.Bold = True
        End With

'-------------------------------------------------------------------------------
' APPLY BORDER
'-------------------------------------------------------------------------------
    'Apply borders to the label block
        DEMO_SetRangeBorder TargetRange, DEMO_COLOR_BORDER, xlThin, True

End Sub

Public Sub DEMO_Format_InputCell( _
    ByVal TargetRange As Range)
'
'-------------------------------------------------------------------------------
'                               FORMAT INPUT CELL
'-------------------------------------------------------------------------------
' PURPOSE
'   Formats one or more DEMO control-input cells consistently.
'
' WHY THIS EXISTS
'   DEMO sheets should clearly distinguish user-editable control cells from
'   labels and output areas.
'
' INPUTS
'   TargetRange
'     Range of input cells to format.
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   - Exits quietly if TargetRange Is Nothing
'   - Applies light input fill
'   - Applies centered alignment
'   - Applies borders
'
' ERROR POLICY
'   Raises errors normally
'
' DEPENDENCIES
'   DEMO_COLOR_INPUT_FILL, DEMO_COLOR_BORDER
'   DEMO_SetRangeBorder
'
' NOTES
'   None
'
' Author: Daniele Penza
' Updated: 2026-12-05
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' VALIDATE
'-------------------------------------------------------------------------------
    'Exit quietly when no target range was supplied
        If TargetRange Is Nothing Then Exit Sub

'-------------------------------------------------------------------------------
' APPLY FORMAT
'-------------------------------------------------------------------------------
    'Apply the standard control-input formatting
        With TargetRange
            .Interior.Color = DEMO_COLOR_INPUT_FILL
            .VerticalAlignment = xlCenter
            .HorizontalAlignment = xlCenter
        End With

'-------------------------------------------------------------------------------
' APPLY BORDER
'-------------------------------------------------------------------------------
    'Apply borders to the input range
        DEMO_SetRangeBorder TargetRange, DEMO_COLOR_BORDER, xlThin, True

End Sub

Public Sub DEMO_Format_OutputCell( _
    ByVal TargetRange As Range)
'
'-------------------------------------------------------------------------------
'                              FORMAT OUTPUT CELL
'-------------------------------------------------------------------------------
' PURPOSE
'   Formats one or more output / result cells consistently.
'
' WHY THIS EXISTS
'   DEMO sheets often contain read-only output or result areas that should be
'   visually distinct from labels and editable input cells.
'
' INPUTS
'   TargetRange
'     Range of output cells to format.
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   - Exits quietly if TargetRange Is Nothing
'   - Applies a neutral output style
'   - Applies borders
'
' ERROR POLICY
'   Raises errors normally
'
' DEPENDENCIES
'   DEMO_SetRangeBorder
'
' NOTES
'   None
'
' Author: Daniele Penza
' Updated: 2026-12-05
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' VALIDATE
'-------------------------------------------------------------------------------
    'Exit quietly when no target range was supplied
        If TargetRange Is Nothing Then Exit Sub

'-------------------------------------------------------------------------------
' APPLY FORMAT
'-------------------------------------------------------------------------------
    'Apply the standard output formatting
        With TargetRange
            .Interior.Pattern = xlNone
            .Font.Color = DEMO_COLOR_TEXT
            .Font.Bold = False
            .VerticalAlignment = xlCenter
            .HorizontalAlignment = xlLeft
        End With

'-------------------------------------------------------------------------------
' APPLY BORDER
'-------------------------------------------------------------------------------
    'Apply borders to the output range
        DEMO_SetRangeBorder TargetRange, DEMO_COLOR_BORDER, xlThin, True

End Sub

Public Sub DEMO_Write_BandHeader( _
    ByVal TargetRange As Range, _
    ByVal HeaderText As String, _
    Optional ByVal FillColor As Long = 6568980, _
    Optional ByVal FontColor As Long = vbWhite, _
    Optional ByVal FontSize As Double = 11, _
    Optional ByVal IsBold As Boolean = True, _
    Optional ByVal IsBorder As Boolean = True, _
    Optional ByVal IsCentered As Boolean = True)
'
'-------------------------------------------------------------------------------
'                               WRITE BAND HEADER
'-------------------------------------------------------------------------------
' PURPOSE
'   Writes and formats one header band without merged cells.
'
' WHY THIS EXISTS
'   DEMO sheets often use title, subtitle, or banner ranges spanning multiple
'   columns. This helper applies a consistent visual band while preserving the
'   underlying cell structure.
'
' INPUTS
'   TargetRange
'     Single-row contiguous range to format as a header band.
'
'   HeaderText
'     Text to display in the band.
'
'   FillColor (optional)
'     Background fill color for the band.
'
'   FontColor (optional)
'     Font color for the band text.
'
'   FontSize (optional)
'     Font size for the band text.
'
'   IsBold (optional)
'     TRUE  => bold text
'     FALSE => regular text
'
'   IsBorder (optional)
'     TRUE  => apply an outside border
'     FALSE => do not apply a border
'
'   IsCentered (optional)
'     TRUE  => center across selection
'     FALSE => left align the band
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   - Exits quietly if TargetRange Is Nothing
'   - Rejects multi-area ranges
'   - Rejects ranges spanning more than one row
'   - Ensures the range is not merged
'   - Clears prior contents from the full target range
'   - Writes the requested text into the first cell only
'   - Applies fill / font / alignment formatting
'   - Optionally applies a border
'
' ERROR POLICY
'   Raises errors normally
'
' DEPENDENCIES
'   DEMO_IsSingleRowRange
'   DEMO_SetRangeBorder
'
' NOTES
'   Merged cells are avoided on purpose: xlCenterAcrossSelection centers the
'   text without merging, so later sorting, selection and resets stay simple
'
' Author: Daniele Penza
' Updated: 2026-04-24
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME As String = "M_DEMO_FORMAT.DEMO_Write_BandHeader"

'-------------------------------------------------------------------------------
' VALIDATE
'-------------------------------------------------------------------------------
    'Exit quietly when no target range was supplied
        If TargetRange Is Nothing Then Exit Sub

    'Reject multi-area ranges
        If TargetRange.Areas.Count > 1 Then
            Err.Raise vbObjectError + 2041, PROC_NAME, _
                "TargetRange must be one contiguous range."
        End If

    'Reject ranges spanning more than one row
        If Not DEMO_IsSingleRowRange(TargetRange) Then
            Err.Raise vbObjectError + 2042, PROC_NAME, _
                "TargetRange must be a single-row range."
        End If

'-------------------------------------------------------------------------------
' RESET RANGE STATE
'-------------------------------------------------------------------------------
    'Ensure the target range is not merged
        TargetRange.UnMerge

    'Clear any prior contents from the full target range
        TargetRange.ClearContents

'-------------------------------------------------------------------------------
' WRITE HEADER TEXT
'-------------------------------------------------------------------------------
    'Write the header text into the first cell only
        TargetRange.Cells(1, 1).Value = HeaderText

'-------------------------------------------------------------------------------
' APPLY FORMAT
'-------------------------------------------------------------------------------
    'Apply the requested band formatting
        With TargetRange
            .Interior.Color = FillColor
            .Font.Color = FontColor
            .Font.Bold = IsBold
            .Font.Size = FontSize

            If IsCentered Then
                .HorizontalAlignment = xlCenterAcrossSelection
            Else
                .HorizontalAlignment = xlLeft
            End If

            .VerticalAlignment = xlCenter
        End With

'-------------------------------------------------------------------------------
' APPLY BORDER
'-------------------------------------------------------------------------------
    'Apply the border when requested
        If IsBorder Then
            DEMO_SetRangeBorder TargetRange, DEMO_COLOR_BORDER, xlThin, False
        End If

End Sub

'-------------------------------------------------------------------------------
'
'                                 RANGE HELPERS
'
'-------------------------------------------------------------------------------

Public Function DEMO_RangeBelongsToWorksheet( _
    ByVal TargetRange As Range, _
    ByVal WS As Worksheet) _
    As Boolean
'
'-------------------------------------------------------------------------------
'                          RANGE BELONGS TO WORKSHEET
'-------------------------------------------------------------------------------
' PURPOSE
'   Returns TRUE when the supplied range belongs to the supplied worksheet.
'
' WHY THIS EXISTS
'   Many public helpers accept both a Worksheet and one or more Range objects.
'   Centralizing the ownership check keeps validation consistent and concise.
'
' INPUTS
'   TargetRange
'     Range to test.
'
'   WS
'     Worksheet that should own the range.
'
' RETURNS
'   Boolean
'     TRUE when TargetRange belongs to WS; otherwise FALSE.
'
' BEHAVIOR
'   Returns FALSE when either reference is missing, otherwise compares
'   the range parent with WS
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
' Updated: 2026-04-24
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' ASSIGN RESULT
'-------------------------------------------------------------------------------
    'Return FALSE when either object reference is missing
        If TargetRange Is Nothing Or WS Is Nothing Then
            DEMO_RangeBelongsToWorksheet = False
            Exit Function
        End If

    'Return whether the range belongs to the supplied worksheet
        DEMO_RangeBelongsToWorksheet = (TargetRange.Worksheet Is WS)

End Function

Public Function DEMO_IsSingleRowRange( _
    ByVal TargetRange As Range) _
    As Boolean
'
'-------------------------------------------------------------------------------
'                              IS SINGLE-ROW RANGE
'-------------------------------------------------------------------------------
' PURPOSE
'   Returns TRUE when the supplied range is contiguous and spans exactly one
'   worksheet row.
'
' WHY THIS EXISTS
'   Several DEMO helpers document a single-row range contract. Centralizing the
'   check keeps that validation concise and consistent.
'
' INPUTS
'   TargetRange
'     Range to test.
'
' RETURNS
'   Boolean
'     TRUE when TargetRange is one contiguous single-row range.
'
' BEHAVIOR
'   Returns FALSE for a missing or multi-area range, otherwise TRUE when
'   the range spans one row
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
' Updated: 2026-04-24
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' ASSIGN RESULT
'-------------------------------------------------------------------------------
    'Return FALSE when no range was supplied
        If TargetRange Is Nothing Then
            DEMO_IsSingleRowRange = False
            Exit Function
        End If

    'Return FALSE when the range is not contiguous
        If TargetRange.Areas.Count > 1 Then
            DEMO_IsSingleRowRange = False
            Exit Function
        End If

    'Return whether the range spans exactly one row
        DEMO_IsSingleRowRange = (TargetRange.Rows.CountLarge = 1)

End Function
