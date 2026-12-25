Attribute VB_Name = "M_DEMO_BUTTONS"

Option Explicit
Option Private Module

'
'-------------------------------------------------------------------------------
' MODULE: M_DEMO_BUTTONS
'-------------------------------------------------------------------------------
' PURPOSE
'   Builds the shape buttons of the demo sheets, one at a time or as a
'   grid, and holds the placeholder action of a button without a macro.
'
' WHY THIS EXISTS
'   Every demo button uses the same shape, colors and OnAction
'   qualification. Keeping them together keeps a button and its action in
'   step.
'
' INPUTS
'   None at module level
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   - DEMO_Btn_Add, DEMO_Btn_AddGrid build the buttons
'   - DEMO_DEMOButton_NotAssigned is the default OnAction target
'   - DEMO_BuildOnActionText qualifies OnAction with this workbook
'
' ERROR POLICY
'   Public helpers validate their arguments and raise vbObjectError-based
'   errors with "M_DEMO_BUTTONS.<procedure>" as the source.
'
' DEPENDENCIES
'   Excel object model; Office shapes (msoShapeRoundedRectangle).
'   M_DEMO_FORMAT: DEMO_RangeBelongsToWorksheet.
'   M_DEMO_TABLE: DEMO_Array_IsOneDimensional.
'   Consumers: demo/M_DP_DEMO.bas and demo/test/M_DEMO_TEST.bas.
'
' NOTES
'   Option Private Module: the Public procedures are project-internal and do
'   not appear in the Macros dialog.
'
'   OnAction holds the workbook-qualified procedure name with no module
'   name, so the split leaves every assigned action unchanged.
'
'   Split out of M_DEMO_BUILDER (#62).
'
' UPDATED
'   2026-12-12
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' PUBLIC CONSTANTS
'-------------------------------------------------------------------------------
    'Colors the demo regression suites check
    Public Const DEMO_COLOR_BUTTON_PRIMARY_FILL     As Long = &H3C70F2  'Blue - primary button
    Public Const DEMO_COLOR_BUTTON_SECONDARY_FILL   As Long = &HDCDCDC  'Light grey - secondary button

'-------------------------------------------------------------------------------
' PRIVATE CONSTANTS
'-------------------------------------------------------------------------------
    'Shape buttons
    Private Const DEMO_COLOR_BUTTON_PRIMARY_TEXT    As Long = &HFFFFFF  'White - primary button caption
    Private Const DEMO_COLOR_BUTTON_SECONDARY_TEXT  As Long = &H1A1A1A  'Near black - secondary button caption
    Private Const DEMO_COLOR_BUTTON_LINE            As Long = &H5A5A5A  'Grey, RGB(90, 90, 90) - button outline

'-------------------------------------------------------------------------------
'
'                                    BUTTONS
'
'-------------------------------------------------------------------------------

Public Sub DEMO_Btn_Add( _
    ByVal WS As Worksheet, _
    ByVal ShapeName As String, _
    ByVal CaptionText As String, _
    ByVal LeftPos As Double, _
    ByVal TopPos As Double, _
    ByVal ShapeWidth As Double, _
    ByVal ShapeHeight As Double, _
    Optional ByVal ActionMacro As String = "DEMO_DEMOButton_NotAssigned", _
    Optional ByVal IsPrimary As Boolean = True)
'
'-------------------------------------------------------------------------------
'                                ADD DEMO BUTTON
'-------------------------------------------------------------------------------
' PURPOSE
'   Creates one DEMO button as a worksheet Shape.
'
' WHY THIS EXISTS
'   Shape-based buttons are portable, easy to style, and easy to assign to a
'   placeholder or real macro during workbook-layout generation.
'
' INPUTS
'   WS
'     Worksheet where the button should be created.
'
'   ShapeName
'     Internal shape name.
'
'   CaptionText
'     Visible button caption.
'
'   LeftPos
'     Button left position.
'
'   TopPos
'     Button top position.
'
'   ShapeWidth
'     Button width.
'
'   ShapeHeight
'     Button height.
'
'   ActionMacro (optional)
'     Macro name to assign to the shape's OnAction property. A blank value or
'     the default assigns DEMO_DEMOButton_NotAssigned, a placeholder that says
'     the button has no action yet.
'
'   IsPrimary (optional)
'     True (default) styles the button as primary
'     (DEMO_COLOR_BUTTON_PRIMARY_FILL / _TEXT); False styles it as secondary
'     (DEMO_COLOR_BUTTON_SECONDARY_FILL / _TEXT).
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   - Deletes an existing same-name shape on the target sheet when present
'   - Creates a rounded-rectangle shape
'   - Applies primary or secondary button styling from IsPrimary
'   - Writes the requested caption
'   - Assigns the requested action macro
'
' ERROR POLICY
'   Raises errors normally. Deleting a missing same-name shape is suppressed
'
' DEPENDENCIES
'   DEMO_COLOR_BUTTON_* constants
'   DEMO_BuildOnActionText
'
' NOTES
'   A blank ShapeName gets a generated "UI_BTN_<caption>_<timer>" name
'
' Author: Daniele Penza
' Updated: 2026-12-05
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME As String = "M_DEMO_BUTTONS.DEMO_Btn_Add"

    Dim Shp                 As Shape       'Created button shape

'-------------------------------------------------------------------------------
' VALIDATE
'-------------------------------------------------------------------------------
    'Reject a missing worksheet reference
        If WS Is Nothing Then
            Err.Raise vbObjectError + 2007, PROC_NAME, _
                "Worksheet reference cannot be Nothing."
        End If
    'Reject nonpositive dimensions
        If ShapeWidth <= 0 Or ShapeHeight <= 0 Then
            Err.Raise vbObjectError + 2009, PROC_NAME, _
                "Button width and height must be positive."
        End If
    'Manage a blank shape name
        If VBA.Len(VBA.Trim$(ShapeName)) = 0 Then
            ShapeName = "UI_BTN_" & VBA.Replace(CaptionText, " ", "_") & "_" & VBA.CLng(VBA.Timer * 1000)
        End If

'-------------------------------------------------------------------------------
' REMOVE EXISTING SHAPE
'-------------------------------------------------------------------------------
    'Delete an existing same-name shape on the target sheet when present
        On Error Resume Next
        WS.Shapes(ShapeName).Delete
        On Error GoTo 0

'-------------------------------------------------------------------------------
' CREATE SHAPE
'-------------------------------------------------------------------------------
    'Create a rounded-rectangle shape for the DEMO button
        Set Shp = WS.Shapes.AddShape( _
            Type:=msoShapeRoundedRectangle, _
            Left:=LeftPos, _
            Top:=TopPos, _
            Width:=ShapeWidth, _
            Height:=ShapeHeight)

'-------------------------------------------------------------------------------
' ASSIGN BASIC PROPERTIES
'-------------------------------------------------------------------------------
    'Assign the internal shape name
        Shp.Name = ShapeName
    'Assign the requested action macro
        Shp.OnAction = DEMO_BuildOnActionText(ActionMacro)

'-------------------------------------------------------------------------------
' FORMAT SHAPE
'-------------------------------------------------------------------------------
    'Apply button styling and visible caption text
        With Shp
            .Fill.ForeColor.RGB = _
                VBA.IIf(IsPrimary, DEMO_COLOR_BUTTON_PRIMARY_FILL, DEMO_COLOR_BUTTON_SECONDARY_FILL)
            .Line.Visible = msoFalse
            .Line.ForeColor.RGB = DEMO_COLOR_BUTTON_LINE
            .TextFrame2.TextRange.Text = CaptionText
            .TextFrame2.TextRange.Font.Size = 10
            .TextFrame2.TextRange.Font.Fill.ForeColor.RGB = _
                VBA.IIf(IsPrimary, DEMO_COLOR_BUTTON_PRIMARY_TEXT, DEMO_COLOR_BUTTON_SECONDARY_TEXT)
            .TextFrame2.TextRange.Font.Bold = msoTrue
            .TextFrame2.VerticalAnchor = msoAnchorMiddle
            .TextFrame2.TextRange.ParagraphFormat.Alignment = msoAlignCenter
            .Shadow.Visible = msoTrue
            .Shadow.Blur = 6
            .Shadow.OffsetX = 1
            .Shadow.OffsetY = 2
        End With

'-------------------------------------------------------------------------------
' RELEASE REFERENCES
'-------------------------------------------------------------------------------
    'Release the local shape reference
        Set Shp = Nothing

End Sub

Public Sub DEMO_Btn_AddGrid( _
    ByVal WS As Worksheet, _
    ByVal AnchorCell As Range, _
    ByRef ButtonSpecs As Variant, _
    Optional ByVal ButtonsPerRow As Long = 2, _
    Optional ByVal ButtonWidth As Double = 150, _
    Optional ByVal ButtonHeight As Double = 25, _
    Optional ByVal GapX As Double = 20, _
    Optional ByVal GapY As Double = 13, _
    Optional ByVal OffsetLeft As Double = 4, _
    Optional ByVal OffsetTop As Double = 8)
'
'-------------------------------------------------------------------------------
'                                ADD BUTTON GRID
'-------------------------------------------------------------------------------
' PURPOSE
'   Creates a regular grid of DEMO buttons from a compact button specification.
'
' WHY THIS EXISTS
'   DEMO sheets often contain repeated button-layout code with only:
'     - button name
'     - button caption
'     - optional action macro
'     - optional primary / secondary style
'     - grid position
'
' INPUTS
'   WS
'     Worksheet receiving the button grid.
'
'   AnchorCell
'     Single top-left anchor cell for the grid layout.
'
'   ButtonSpecs
'     One-dimensional Variant array where each item must itself be a
'     one-dimensional array with one of these supported layouts:
'
'         Array(ButtonName, ButtonCaption)
'         Array(ButtonName, ButtonCaption, ActionMacro)
'         Array(ButtonName, ButtonCaption, IsPrimary)
'         Array(ButtonName, ButtonCaption, ActionMacro, IsPrimary)
'
'     Notes
'       - When the 3rd element is text, it is treated as ActionMacro
'       - When the 3rd element is Boolean, it is treated as IsPrimary
'       - When the 4th element is present, it must be Boolean (IsPrimary)
'       - Any other element type raises; numeric fill colors are not
'         supported, because DEMO_Btn_Add styles buttons by IsPrimary
'       - Without IsPrimary, the button is primary, as in DEMO_Btn_Add
'
'   ButtonsPerRow (optional)
'     Number of buttons to place on each grid row.
'
'   ButtonWidth (optional)
'     Width of each button.
'
'   ButtonHeight (optional)
'     Height of each button.
'
'   GapX (optional)
'     Horizontal gap between buttons.
'
'   GapY (optional)
'     Vertical gap between buttons.
'
'   OffsetLeft (optional)
'     Left offset from AnchorCell.
'
'   OffsetTop (optional)
'     Top offset from AnchorCell.
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   - Computes a regular button grid from AnchorCell
'   - Resolves an optional action macro per button
'   - Resolves an optional primary / secondary style per button
'   - Creates each button through DEMO_Btn_Add
'
' ERROR POLICY
'   Raises errors normally
'
' DEPENDENCIES
'   - DEMO_Btn_Add
'   - DEMO_Array_IsOneDimensional
'
' NOTES
'   A legacy numeric fill color in the 3rd element is rejected rather than
'   silently ignored (#183)
'
' Author: Daniele Penza
' Updated: 2026-11-09
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME As String = "M_DEMO_BUTTONS.DEMO_Btn_AddGrid"

    Dim SpecIndex           As Long      'Loop index
    Dim GridRow             As Long      'Zero-based button row
    Dim GridCol             As Long      'Zero-based button column
    Dim ButtonLeft          As Double    'Computed button left position
    Dim ButtonTop           As Double    'Computed button top position
    Dim ActionMacro         As String    'Resolved button action macro
    Dim IsPrimary           As Boolean   'Resolved primary / secondary style
    Dim SpecItem            As Variant   'Current button specification item
    Dim SpecUBound          As Long      'Upper bound of the current spec item

'-------------------------------------------------------------------------------
' VALIDATE
'-------------------------------------------------------------------------------
    'Reject a missing worksheet reference
        If WS Is Nothing Then
            Err.Raise vbObjectError + 2131, PROC_NAME, _
                "Worksheet reference cannot be Nothing."
        End If

    'Reject a missing anchor cell
        If AnchorCell Is Nothing Then
            Err.Raise vbObjectError + 2132, PROC_NAME, _
                "AnchorCell cannot be Nothing."
        End If

    'Reject anchor cells that do not belong to the target worksheet
        If Not DEMO_RangeBelongsToWorksheet(AnchorCell, WS) Then
            Err.Raise vbObjectError + 2138, PROC_NAME, _
                "AnchorCell must belong to the supplied worksheet."
        End If

    'Reject anchor ranges that are not scalar
        If AnchorCell.Cells.CountLarge <> 1 Then
            Err.Raise vbObjectError + 2139, PROC_NAME, _
                "AnchorCell must be a single cell."
        End If

    'Reject a non-array button specification input
        If Not VBA.IsArray(ButtonSpecs) Then
            Err.Raise vbObjectError + 2133, PROC_NAME, _
                "ButtonSpecs must be an array."
        End If

    'Reject outer arrays that are not one-dimensional
        If Not DEMO_Array_IsOneDimensional(ButtonSpecs) Then
            Err.Raise vbObjectError + 2140, PROC_NAME, _
                "ButtonSpecs must be a one-dimensional array."
        End If

    'Reject an invalid buttons-per-row value
        If ButtonsPerRow < 1 Then
            Err.Raise vbObjectError + 2134, PROC_NAME, _
                "ButtonsPerRow must be >= 1."
        End If

    'Reject nonpositive button dimensions
        If ButtonWidth <= 0 Or ButtonHeight <= 0 Then
            Err.Raise vbObjectError + 2135, PROC_NAME, _
                "ButtonWidth and ButtonHeight must be positive."
        End If

'-------------------------------------------------------------------------------
' BUILD BUTTON GRID
'-------------------------------------------------------------------------------
    'Create each button from the supplied grid specification
        For SpecIndex = LBound(ButtonSpecs) To UBound(ButtonSpecs)

            'Read the current button specification item
            SpecItem = ButtonSpecs(SpecIndex)

            'Reject a non-array button specification item
            If Not VBA.IsArray(SpecItem) Then
                Err.Raise vbObjectError + 2136, PROC_NAME, _
                    "Each ButtonSpecs item must be an array."
            End If

            'Reject specification items that are not one-dimensional
            If Not DEMO_Array_IsOneDimensional(SpecItem) Then
                Err.Raise vbObjectError + 2161, PROC_NAME, _
                    "Each ButtonSpecs item must be a one-dimensional array."
            End If

            'Capture the upper bound of the current specification item
            SpecUBound = UBound(SpecItem)

            'Reject a specification item with fewer than name + caption
            If SpecUBound < 1 Then
                Err.Raise vbObjectError + 2137, PROC_NAME, _
                    "Each ButtonSpecs item must contain at least ButtonName and ButtonCaption."
            End If

            'Compute the zero-based grid row
            GridRow = (SpecIndex - LBound(ButtonSpecs)) \ ButtonsPerRow

            'Compute the zero-based grid column
            GridCol = (SpecIndex - LBound(ButtonSpecs)) Mod ButtonsPerRow

            'Compute the left position of the current button
            ButtonLeft = AnchorCell.Left + OffsetLeft + (GridCol * (ButtonWidth + GapX))

            'Compute the top position of the current button
            ButtonTop = AnchorCell.Top + OffsetTop + (GridRow * (ButtonHeight + GapY))

            'Initialize the default action macro
            ActionMacro = "DEMO_DEMOButton_NotAssigned"

            'Initialize the default style, matching DEMO_Btn_Add
            IsPrimary = True

            'Resolve the optional 3rd element
            If SpecUBound >= 2 Then

                'Treat text as ActionMacro
                If VBA.VarType(SpecItem(2)) = vbString Then
                    ActionMacro = VBA.CStr(SpecItem(2))

                'Treat a Boolean as IsPrimary
                ElseIf VBA.VarType(SpecItem(2)) = vbBoolean Then
                    IsPrimary = VBA.CBool(SpecItem(2))

                'Reject anything else, including a legacy numeric fill color
                Else
                    Err.Raise vbObjectError + 2162, PROC_NAME, _
                        "The 3rd ButtonSpecs element must be an ActionMacro string or an IsPrimary Boolean."
                End If

            End If

            'Resolve the optional 4th element as IsPrimary
            If SpecUBound >= 3 Then
                If VBA.VarType(SpecItem(3)) = vbBoolean Then
                    IsPrimary = VBA.CBool(SpecItem(3))
                Else
                    Err.Raise vbObjectError + 2162, PROC_NAME, _
                        "The 4th ButtonSpecs element must be an IsPrimary Boolean."
                End If
            End If

            'Create the current button with the resolved action macro and style
            DEMO_Btn_Add _
                WS, _
                VBA.CStr(SpecItem(0)), _
                VBA.CStr(SpecItem(1)), _
                ButtonLeft, _
                ButtonTop, _
                ButtonWidth, _
                ButtonHeight, _
                ActionMacro, _
                IsPrimary

        Next SpecIndex

End Sub

Public Sub DEMO_DEMOButton_NotAssigned()

'
'-------------------------------------------------------------------------------
'                           PLACEHOLDER BUTTON ACTION
'-------------------------------------------------------------------------------
' PURPOSE
'   Default OnAction target for DEMO buttons created without an action macro.
'
' WHY THIS EXISTS
'   DEMO_Btn_Add, DEMO_Btn_AddGrid and DEMO_BuildOnActionText fall back to
'   this name when no macro is supplied. Without this procedure, clicking such
'   a button raises Excel's "macro not found" error (#183).
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   - Tells the user that the button has no action assigned yet
'   - Changes nothing in the workbook
'
' ERROR POLICY
'   None expected
'
' DEPENDENCIES
'   VBA.MsgBox
'
' NOTES
'   - Public, as a Shape.OnAction target. Option Private Module keeps it out
'     of the Macros dialog.
'
' Author: Daniele Penza
' Updated: 2026-11-09
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' REPORT
'-------------------------------------------------------------------------------
    'Explain the placeholder instead of failing silently
        VBA.MsgBox _
            "This button has no action assigned yet.", _
            vbInformation, _
            "Demo button"

End Sub

'-------------------------------------------------------------------------------
'
'                                PRIVATE HELPERS
'
'-------------------------------------------------------------------------------

Private Function DEMO_BuildOnActionText( _
    ByVal ActionMacro As String) _
    As String
'
'-------------------------------------------------------------------------------
'                              BUILD ONACTION TEXT
'-------------------------------------------------------------------------------
' PURPOSE
'   Builds the Shape.OnAction text for a macro assignment.
'
' WHY THIS EXISTS
'   Shape.OnAction can be supplied as either:
'     - a fully qualified workbook!macro string
'     - a local macro name
'     - a blank value that should fall back to the default placeholder
'
'   Centralizing the normalization keeps button creation consistent.
'
' INPUTS
'   ActionMacro
'     Requested macro text.
'
' RETURNS
'   String
'     Normalized OnAction text.
'
' BEHAVIOR
'   Falls back to DEMO_DEMOButton_NotAssigned for a blank name, keeps text
'   that already holds "!", otherwise prefixes the quoted name of the workbook
'   that contains this module
'
' ERROR POLICY
'   None
'
' DEPENDENCIES
'   ThisWorkbook
'
' NOTES
'   Qualifying with ThisWorkbook makes the button run this project's macro
'   even when the button sits in another workbook
'
' Author: Daniele Penza
' Updated: 2026-04-24
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' NORMALIZE MACRO TEXT
'-------------------------------------------------------------------------------
    'Use the default placeholder when blank
        If VBA.Len(VBA.Trim$(ActionMacro)) = 0 Then
            ActionMacro = "DEMO_DEMOButton_NotAssigned"
        End If
    'Preserve already qualified workbook!macro text
        If VBA.InStr(1, ActionMacro, "!", vbTextCompare) > 0 Then
            DEMO_BuildOnActionText = ActionMacro
            Exit Function
        End If

'-------------------------------------------------------------------------------
' BUILD QUALIFIED ONACTION
'-------------------------------------------------------------------------------
    'Qualify the macro against the workbook containing this module
        DEMO_BuildOnActionText = _
            "'" & VBA.Replace(ThisWorkbook.Name, "'", "''") & "'!" & ActionMacro

End Function
