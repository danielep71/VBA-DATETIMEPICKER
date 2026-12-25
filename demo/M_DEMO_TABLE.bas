Attribute VB_Name = "M_DEMO_TABLE"

Option Explicit
Option Private Module

'
'-------------------------------------------------------------------------------
' MODULE: M_DEMO_TABLE
'-------------------------------------------------------------------------------
' PURPOSE
'   Builds the demo tables: a titled ListObject section with its header
'   row and data, and single-row appends.
'
' WHY THIS EXISTS
'   The demo shows the DatePicker writing into a table. Building the
'   table the same way every time keeps a rebuild repeatable.
'
' INPUTS
'   None at module level
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   - tables: DEMO_Table_AppendRow, DEMO_Create_TableSection
'   - array helpers: DEMO_Array_IsOneDimensional (shared),
'     DEMO_Array_DimensionCount, DEMO_BuildRowMatrixFromVector
'   - DEMO_Table_DeleteWorkbookTableIfExists frees a table name
'
' ERROR POLICY
'   Public helpers validate their arguments and raise vbObjectError-based
'   errors with "M_DEMO_TABLE.<procedure>" as the source.
'
' DEPENDENCIES
'   Excel object model (ListObject).
'   M_DEMO_FORMAT: DEMO_Write_BandHeader, DEMO_RangeBelongsToWorksheet,
'   DEMO_IsSingleRowRange.
'   Consumers: demo/M_DP_DEMO.bas, M_DEMO_BUTTONS.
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
' PRIVATE CONSTANTS
'-------------------------------------------------------------------------------
    'Table headers
    Private Const DEMO_COLOR_SUBHEADER_FILL         As Long = 13145700  'Blue - table header row
    Private Const DEMO_COLOR_SUBHEADER_FONT         As Long = &HFFFFFF  'White - table header text

'-------------------------------------------------------------------------------
'
'                                    TABLES
'
'-------------------------------------------------------------------------------

Public Sub DEMO_Table_AppendRow( _
    ByVal TableObject As ListObject, _
    ByVal RowValues As Variant)
'
'-------------------------------------------------------------------------------
'                               APPEND TABLE ROW
'-------------------------------------------------------------------------------
' PURPOSE
'   Appends one row of values to an Excel table.
'
' WHY THIS EXISTS
'   DEMO result / log tables are easier to populate consistently through one
'   helper routine rather than repeating ListRow logic in multiple macros.
'
' INPUTS
'   TableObject
'     Table that should receive the new row.
'
'   RowValues
'     One-dimensional Variant array of values to write into the new row.
'     Typical use:
'       Array(Value1, Value2, Value3, ...)
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   - Exits quietly if TableObject Is Nothing
'   - Rejects non-array inputs
'   - Rejects arrays that are not one-dimensional
'   - Adds one new ListRow
'   - Writes the supplied array values into the new row, left to right
'   - Stops at the smaller of:
'       * the number of supplied values
'       * the number of table columns
'
' ERROR POLICY
'   Raises errors normally.
'
' DEPENDENCIES
'   DEMO_Array_IsOneDimensional
'   DEMO_BuildRowMatrixFromVector
'
' NOTES
'   The row is written in one assignment from a 1xN matrix rather than cell by
'   cell
'
' Author: Daniele Penza
' Updated: 2026-04-24
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME As String = "M_DEMO_TABLE.DEMO_Table_AppendRow"

    Dim LR                  As ListRow      'Newly appended row
    Dim LoBound             As Long         'Lower bound of the values array
    Dim HiBound             As Long         'Upper bound of the values array
    Dim MaxWrite            As Long         'Maximum number of values to write
    Dim WriteMatrix         As Variant      '1xN matrix assigned in one operation

'-------------------------------------------------------------------------------
' VALIDATE
'-------------------------------------------------------------------------------
    'Exit quietly when no table was supplied
        If TableObject Is Nothing Then Exit Sub

    'Reject a non-array RowValues argument
        If Not VBA.IsArray(RowValues) Then
            Err.Raise vbObjectError + 2012, PROC_NAME, _
                "RowValues must be a one-dimensional array."
        End If

    'Reject arrays that are not one-dimensional
        If Not DEMO_Array_IsOneDimensional(RowValues) Then
            Err.Raise vbObjectError + 2072, PROC_NAME, _
                "RowValues must be a one-dimensional array."
        End If

'-------------------------------------------------------------------------------
' ADD ROW
'-------------------------------------------------------------------------------
    'Add one new row to the table
        Set LR = TableObject.ListRows.Add

    'Get the bounds of the supplied values array
        LoBound = LBound(RowValues)
        HiBound = UBound(RowValues)

    'Determine how many values can be written
        MaxWrite = Application.Min(HiBound - LoBound + 1, TableObject.ListColumns.Count)

    'Leave when there is nothing to write
        If MaxWrite < 1 Then
            Exit Sub
        End If

    'Build a 1xN matrix from the supplied one-dimensional array
        WriteMatrix = DEMO_BuildRowMatrixFromVector(RowValues, MaxWrite)

'-------------------------------------------------------------------------------
' WRITE VALUES
'-------------------------------------------------------------------------------
    'Write the supplied values into the new row in one operation
        LR.Range.Cells(1, 1).Resize(1, MaxWrite).Value = WriteMatrix

'-------------------------------------------------------------------------------
' RELEASE REFERENCES
'-------------------------------------------------------------------------------
    'Release the local list-row reference
        Set LR = Nothing

End Sub

Public Function DEMO_Create_TableSection( _
    ByVal WS As Worksheet, _
    ByVal SectionHeaderRange As Range, _
    ByVal SectionTitle As String, _
    ByVal HeaderTopLeft As Range, _
    ByRef Headers As Variant, _
    ByVal TableName As String, _
    Optional ByVal TableStyleName As String = "TableStyleMedium6") _
    As ListObject
'
'-------------------------------------------------------------------------------
'                             CREATE TABLE SECTION
'-------------------------------------------------------------------------------
' PURPOSE
'   Builds a standard titled section containing a formatted ListObject table.
'
' WHY THIS EXISTS
'   Many DEMO sheets need the same output / log pattern:
'     - section header band
'     - one formatted header row
'     - one seeded blank row
'     - immediate ListObject creation
'
'   Centralizing this pattern keeps sheet builders much shorter and more
'   consistent.
'
' INPUTS
'   WS
'     Target worksheet.
'
'   SectionHeaderRange
'     Single-row range used for the section title band.
'
'   SectionTitle
'     Title text for the section.
'
'   HeaderTopLeft
'     Single top-left cell of the table header row.
'
'   Headers
'     One-dimensional array of column captions.
'
'   TableName
'     Name to assign to the ListObject.
'
'   TableStyleName
'     Table style to apply after creation.
'
' RETURNS
'   ListObject
'     The created ListObject.
'
' BEHAVIOR
'   - Validates the requested worksheet, ranges, headers, and table name
'   - Deletes an existing same-workbook table with the same name when present
'   - Writes the section header
'   - Writes the header captions across one row
'   - Formats the header row
'   - Seeds one blank data row
'   - Creates the ListObject immediately
'
' ERROR POLICY
'   Raises errors normally
'
' DEPENDENCIES
'   - DEMO_Write_BandHeader
'   - DEMO_Table_DeleteWorkbookTableIfExists
'   - DEMO_COLOR_SUBHEADER_FILL, DEMO_COLOR_SUBHEADER_FONT
'
' NOTES
'   Headers must be supplied as a one-dimensional array with at least one
'   element.
'
'   The existing table is deleted before anything is written (#93). Deleting
'   it afterwards cleared the headers just written when a section was rebuilt
'   in the same place, and Excel then named the columns Column1, Column2...
'
' Author: Daniele Penza
' Updated: 2026-12-05
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME As String = "M_DEMO_TABLE.DEMO_Create_TableSection"

    Dim HeaderCount         As Long          'Number of table columns
    Dim HeaderRange         As Range         'Formatted header row
    Dim TableRange          As Range         'Range used to create the ListObject
    Dim Lo                  As ListObject    'Created table object
    Dim HeaderMatrix        As Variant       '1xN header matrix assigned in one operation

'-------------------------------------------------------------------------------
' VALIDATE
'-------------------------------------------------------------------------------
    'Reject a missing worksheet reference
        If WS Is Nothing Then
            Err.Raise vbObjectError + 2121, PROC_NAME, _
                "Worksheet reference cannot be Nothing."
        End If

    'Reject a missing section-header range
        If SectionHeaderRange Is Nothing Then
            Err.Raise vbObjectError + 2122, PROC_NAME, _
                "SectionHeaderRange cannot be Nothing."
        End If

    'Reject a missing header top-left cell
        If HeaderTopLeft Is Nothing Then
            Err.Raise vbObjectError + 2123, PROC_NAME, _
                "HeaderTopLeft cannot be Nothing."
        End If

    'Reject ranges that do not belong to the supplied worksheet
        If Not DEMO_RangeBelongsToWorksheet(SectionHeaderRange, WS) Or _
            Not DEMO_RangeBelongsToWorksheet(HeaderTopLeft, WS) Then
            Err.Raise vbObjectError + 2127, PROC_NAME, _
                "SectionHeaderRange and HeaderTopLeft must belong to the supplied worksheet."
        End If

    'Reject multi-area section-header ranges
        If SectionHeaderRange.Areas.Count > 1 Then
            Err.Raise vbObjectError + 2073, PROC_NAME, _
                "SectionHeaderRange must be one contiguous range."
        End If

    'Reject section-header ranges spanning more than one row
        If Not DEMO_IsSingleRowRange(SectionHeaderRange) Then
            Err.Raise vbObjectError + 2074, PROC_NAME, _
                "SectionHeaderRange must be a single-row range."
        End If

    'Reject non-scalar HeaderTopLeft values
        If HeaderTopLeft.Cells.CountLarge <> 1 Then
            Err.Raise vbObjectError + 2075, PROC_NAME, _
                "HeaderTopLeft must be a single cell."
        End If

    'Reject a non-array header specification
        If Not VBA.IsArray(Headers) Then
            Err.Raise vbObjectError + 2124, PROC_NAME, _
                "Headers must be a one-dimensional array."
        End If

    'Reject header arrays that are not one-dimensional
        If Not DEMO_Array_IsOneDimensional(Headers) Then
            Err.Raise vbObjectError + 2076, PROC_NAME, _
                "Headers must be a one-dimensional array."
        End If

    'Reject a blank table name
        If VBA.Len(VBA.Trim$(TableName)) = 0 Then
            Err.Raise vbObjectError + 2125, PROC_NAME, _
                "TableName cannot be blank."
        End If

'-------------------------------------------------------------------------------
' BUILD HEADER MATRIX
'-------------------------------------------------------------------------------
    'Determine the number of header captions
        HeaderCount = UBound(Headers) - LBound(Headers) + 1

    'Reject an empty header specification
        If HeaderCount < 1 Then
            Err.Raise vbObjectError + 2126, PROC_NAME, _
                "Headers must contain at least one element."
        End If

    'Build a 1xN header matrix from the supplied one-dimensional array
        HeaderMatrix = DEMO_BuildRowMatrixFromVector(Headers, HeaderCount)

'-------------------------------------------------------------------------------
' DELETE EXISTING SAME-WORKBOOK TABLE
'-------------------------------------------------------------------------------
    'Delete an existing same-workbook table with the requested name first:
    'ListObject.Delete also clears the table's cells, so deleting it after the
    'headers are written would erase them when the table is rebuilt in place
        DEMO_Table_DeleteWorkbookTableIfExists WS.Parent, TableName

'-------------------------------------------------------------------------------
' WRITE SECTION HEADER
'-------------------------------------------------------------------------------
    'Write the section title band
        DEMO_Write_BandHeader SectionHeaderRange, SectionTitle

'-------------------------------------------------------------------------------
' WRITE TABLE HEADERS
'-------------------------------------------------------------------------------
    'Resolve the full header row range
        Set HeaderRange = HeaderTopLeft.Resize(1, HeaderCount)

    'Write the header captions across the target row
        HeaderRange.Value = HeaderMatrix

'-------------------------------------------------------------------------------
' FORMAT HEADER ROW
'-------------------------------------------------------------------------------
    'Apply the standard table-header formatting
        With HeaderRange
            .Interior.Color = DEMO_COLOR_SUBHEADER_FILL
            .Font.Bold = True
            .Font.Color = DEMO_COLOR_SUBHEADER_FONT
            .HorizontalAlignment = xlCenter
            .VerticalAlignment = xlCenter
        End With

'-------------------------------------------------------------------------------
' SEED INITIAL TABLE RANGE
'-------------------------------------------------------------------------------
    'Clear the first data row so the ListObject can be created immediately
        HeaderRange.Offset(1, 0).Resize(1, HeaderCount).ClearContents

    'Define the 2-row source range for table creation
        Set TableRange = HeaderRange.Resize(2, HeaderCount)

'-------------------------------------------------------------------------------
' CREATE TABLE
'-------------------------------------------------------------------------------
    'Create the ListObject from the prepared header-plus-blank-row range
        Set Lo = WS.ListObjects.Add( _
            SourceType:=xlSrcRange, _
            Source:=TableRange, _
            XlListObjectHasHeaders:=xlYes)

    'Assign the requested table name
        Lo.Name = TableName

    'Apply the requested built-in table style when one was provided
        If VBA.Len(VBA.Trim$(TableStyleName)) > 0 Then
            Lo.TableStyle = TableStyleName
        End If

'-------------------------------------------------------------------------------
' RETURN TABLE
'-------------------------------------------------------------------------------
    'Return the created ListObject
        Set DEMO_Create_TableSection = Lo

'-------------------------------------------------------------------------------
' RELEASE REFERENCES
'-------------------------------------------------------------------------------
    'Release the local range and table references
        Set Lo = Nothing
        Set TableRange = Nothing
        Set HeaderRange = Nothing

End Function

'-------------------------------------------------------------------------------
'
'                                 ARRAY HELPERS
'
'-------------------------------------------------------------------------------

Public Function DEMO_Array_IsOneDimensional( _
    ByVal Arr As Variant) _
    As Boolean
'
'-------------------------------------------------------------------------------
'                           ARRAY IS ONE-DIMENSIONAL
'-------------------------------------------------------------------------------
' PURPOSE
'   Returns TRUE when the supplied Variant contains a one-dimensional array.
'
' WHY THIS EXISTS
'   This helper keeps one-dimensional-array validation short and consistent
'   across multiple public routines.
'
' INPUTS
'   Arr
'     Variant value that may or may not contain an array.
'
' RETURNS
'   Boolean
'     TRUE when Arr contains a one-dimensional array.
'
' BEHAVIOR
'   Returns whether DEMO_Array_DimensionCount reports exactly one dimension
'
' ERROR POLICY
'   None
'
' DEPENDENCIES
'   DEMO_Array_DimensionCount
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
    'Return whether the supplied Variant contains exactly one array dimension
        DEMO_Array_IsOneDimensional = (DEMO_Array_DimensionCount(Arr) = 1)

End Function

'-------------------------------------------------------------------------------
'
'                                PRIVATE HELPERS
'
'-------------------------------------------------------------------------------

Private Function DEMO_Array_DimensionCount( _
    ByVal Arr As Variant) _
    As Long
'
'-------------------------------------------------------------------------------
'                             ARRAY DIMENSION COUNT
'-------------------------------------------------------------------------------
' PURPOSE
'   Returns the number of dimensions in a Variant array.
'
' WHY THIS EXISTS
'   Several public helpers document a one-dimensional array contract. This
'   helper lets the module validate that contract explicitly.
'
' INPUTS
'   Arr
'     Variant value that may or may not contain an array.
'
' RETURNS
'   Long
'     Number of dimensions when Arr is an allocated array; otherwise 0.
'
' BEHAVIOR
'   Returns 0 for a non-array, otherwise probes LBound per dimension until
'   the first missing dimension raises
'
' ERROR POLICY
'   The expected LBound failure ends the probe and is suppressed
'
' DEPENDENCIES
'   None
'
' NOTES
'   The probe stops at 60 dimensions, the VBA maximum
'
' Author: Daniele Penza
' Updated: 2026-04-24
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Dim DimIndex            As Long      'Current dimension index under test
    Dim DummyBound          As Long      'Throwaway LBound value used only for probing

'-------------------------------------------------------------------------------
' VALIDATE INPUTS
'-------------------------------------------------------------------------------
    'Return 0 immediately when the supplied value is not an array
        If Not VBA.IsArray(Arr) Then
            Exit Function
        End If

'-------------------------------------------------------------------------------
' COUNT DIMENSIONS
'-------------------------------------------------------------------------------
    'Probe dimensions until LBound raises for the first missing one
        On Error GoTo CleanExit

        For DimIndex = 1 To 60
            DummyBound = LBound(Arr, DimIndex)
            DEMO_Array_DimensionCount = DimIndex
        Next DimIndex

'-------------------------------------------------------------------------------
' EXIT PROCEDURE
'-------------------------------------------------------------------------------
CleanExit:
    'Restore normal error handling after the expected probing failure
        On Error GoTo 0

End Function

Private Function DEMO_BuildRowMatrixFromVector( _
    ByVal VectorIn As Variant, _
    ByVal ItemCount As Long) _
    As Variant
'
'-------------------------------------------------------------------------------
'                         BUILD ROW MATRIX FROM VECTOR
'-------------------------------------------------------------------------------
' PURPOSE
'   Converts a one-dimensional array into a 1xN two-dimensional array suitable
'   for one-shot Range.Value assignment.
'
' WHY THIS EXISTS
'   Excel writes ranges fastest when values are assigned in bulk through a
'   two-dimensional Variant array.
'
' INPUTS
'   VectorIn
'     One-dimensional source array.
'
'   ItemCount
'     Number of elements to copy from the source array.
'
' RETURNS
'   Variant
'     A 1xN two-dimensional array.
'
' BEHAVIOR
'   Copies the first ItemCount values of the vector into a 1-based
'   1 x ItemCount matrix
'
' ERROR POLICY
'   Raises errors normally
'
' DEPENDENCIES
'   None
'
' NOTES
'   A 1 x N matrix can be assigned to a one-row range in one call
'
' Author: Daniele Penza
' Updated: 2026-04-24
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Dim MatrixOut()         As Variant   'Output 1xN matrix
    Dim ItemIndex           As Long      '1-based output index
    Dim LoBound             As Long      'Lower bound of the source vector

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
    'Return Empty when there is nothing to copy
        If ItemCount < 1 Then
            DEMO_BuildRowMatrixFromVector = Empty
            Exit Function
        End If

    'Capture the lower bound of the source vector
        LoBound = LBound(VectorIn)

    'Size the output matrix
        ReDim MatrixOut(1 To 1, 1 To ItemCount)

'-------------------------------------------------------------------------------
' COPY VALUES
'-------------------------------------------------------------------------------
    'Copy the requested number of items into the 1xN output matrix
        For ItemIndex = 1 To ItemCount
            MatrixOut(1, ItemIndex) = VectorIn(LoBound + ItemIndex - 1)
        Next ItemIndex

'-------------------------------------------------------------------------------
' ASSIGN RESULT
'-------------------------------------------------------------------------------
    'Return the prepared 1xN matrix
        DEMO_BuildRowMatrixFromVector = MatrixOut

End Function

Private Sub DEMO_Table_DeleteWorkbookTableIfExists( _
    ByVal Wb As Workbook, _
    ByVal TableName As String)
'
'-------------------------------------------------------------------------------
'                        DELETE WORKBOOK TABLE IF EXISTS
'-------------------------------------------------------------------------------
' PURPOSE
'   Deletes a workbook table with the supplied name when it exists anywhere in
'   the workbook.
'
' WHY THIS EXISTS
'   ListObject names must be unique at workbook scope in practical use. Public
'   table helpers therefore need workbook-wide duplicate handling rather than
'   same-sheet handling only.
'
' INPUTS
'   WB
'     Workbook to scan.
'
'   TableName
'     Table name to remove when present.
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Scans every worksheet and deletes the first ListObject with that name
'
' ERROR POLICY
'   Best effort only. Quietly exits when the table name is not found.
'
' DEPENDENCIES
'   Excel ListObjects object model
'
' NOTES
'   None
'
' Author: Daniele Penza
' Updated: 2026-04-24
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME As String = "M_DEMO_TABLE.DEMO_Table_DeleteWorkbookTableIfExists"

    Dim WS                  As Worksheet   'Worksheet iterator
    Dim Lo                  As ListObject  'Resolved existing table

'-------------------------------------------------------------------------------
' VALIDATE
'-------------------------------------------------------------------------------
    'Leave when the workbook reference is missing
        If Wb Is Nothing Then
            Exit Sub
        End If

    'Leave when the table name is blank
        If VBA.Len(VBA.Trim$(TableName)) = 0 Then
            Exit Sub
        End If

'-------------------------------------------------------------------------------
' SEARCH AND DELETE
'-------------------------------------------------------------------------------
    'Delete the first matching workbook-level table when present
        For Each WS In Wb.Worksheets

            On Error Resume Next
            Set Lo = WS.ListObjects(TableName)
            On Error GoTo 0

            If Not Lo Is Nothing Then
                Lo.Delete
                Exit Sub
            End If

            Set Lo = Nothing

        Next WS

End Sub
