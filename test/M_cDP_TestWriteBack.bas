Attribute VB_Name = "M_cDP_TestWriteBack"

Option Explicit
Option Private Module

'
'-------------------------------------------------------------------------------
' MODULE: M_cDP_TestWriteBack
'-------------------------------------------------------------------------------
' PURPOSE
'   Holds the worksheet write-back regression suites: single and multi-area
'   writes, technical failures, area runs and error preservation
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
'   M_DP_WriteBack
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
'   2026-12-08
'-------------------------------------------------------------------------------


'
'-------------------------------------------------------------------------------
'
'                               WRITE-BACK SUITES
'
'-------------------------------------------------------------------------------
'

Public Sub TST_DP_RunSuite_WriteBack()

'
'-------------------------------------------------------------------------------
'                               WRITE-BACK SUITE
'-------------------------------------------------------------------------------
' PURPOSE
'   Validates DatePicker worksheet write-back behavior
'
' WHY THIS EXISTS
'   The DatePicker must reliably populate single cells, contiguous ranges,
'   discontiguous ranges, and table data columns
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Tests direct contiguous range population, discontiguous range population,
'   selection-based write-back, table data-column expansion, unsupported write
'   action rejection, the structured write result, and partial-write reporting
'
' ERROR POLICY
'   Records suite-level failures and continues
'
' DEPENDENCIES
'   M_WriteBack_PopulateRange
'   M_WriteBack_Apply
'   DP_FillTableColumn
'   TST_DP_ExpectPartialWriteReport
'   TST_DP_ExpectFailedAddressReport
'   TST_DP_ExpectFormulaProtection
'   TST_DP_AssertWriteResultBalances
'   gTST_DP_ScratchSheet
'
' NOTES
'   All write-back tests use the scratch worksheet only and leave no persistent
'   state on the result sheet
'
'   M_WriteBack_Apply is a Function returning DP_WriteResult; the private stages
'   below it accumulate into a ByRef result instead. Assertions use whichever
'   form the routine under test provides, and the bare-call form of
'   M_WriteBack_Apply is kept where the outcome is not asserted so the suite also
'   covers the call form the rest of the project uses
'
'   A DP_WriteResult accumulates, so WriteResult is reset from EmptyResult before
'   any direct call to M_WriteBack_PopulateRange
'
'   Reported addresses are worksheet-qualified, so expected values are built from
'   the scratch sheet name rather than hard-coded
'
'   Two expectations mutate the scratch sheet in ways a failed assertion must not
'   leave behind: TST_DP_ExpectPartialWriteReport protects it, and
'   TST_DP_ExpectFailedAddressReport writes an array formula spanning I6:I7. Both
'   release on every path
'
' Author: Daniele Penza
' Updated: 2026-12-04
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME     As String = "M_cDP_TestWriteBack.TST_DP_RunSuite_WriteBack" 'Current procedure name

    Dim TargetRange     As Excel.Range       'Target range under test
    Dim TableRange      As Excel.Range       'Source range for the test table
    Dim TestTable       As Excel.ListObject  'Regression test ListObject
    Dim UnionRange      As Excel.Range       'Discontiguous target range
    Dim WriteResult     As DP_WriteResult    'Structured write-back result
    Dim EmptyResult     As DP_WriteResult    'Zeroed result used to reset WriteResult
    Dim WriteValue      As Date              'Value passed to the write under test

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
    'Set the current suite name
        gTST_DP_CurrentSuite = "WriteBack"
    'Enable suite-level error handling
        On Error GoTo SuiteFail
    'Activate the scratch sheet for selection-based tests
        TST_DP_ActivateWorksheetForTest gTST_DP_ScratchSheet

'-------------------------------------------------------------------------------
' DIRECT CONTIGUOUS RANGE POPULATION
'-------------------------------------------------------------------------------
    'Clear the target cells
        gTST_DP_ScratchSheet.Range("D5:D6").ClearContents
    'Prepare the DatePicker write value
        WriteValue = VBA.DateSerial(2026, 5, 3)
    'Populate the contiguous range through the fast bulk path
        WriteResult = EmptyResult
        M_WriteBack_PopulateRange _
            gTST_DP_ScratchSheet.Range("D5:D6"), _
            DP_WriteAction_DatePicker, _
            WriteValue, _
            WriteResult
    'Assert the first cell received the date
        TST_DP_AssertCellDateEquals "Direct contiguous range write D5", _
            VBA.DateSerial(2026, 5, 3), _
            gTST_DP_ScratchSheet.Range("D5")
    'Assert the second cell received the date
        TST_DP_AssertCellDateEquals "Direct contiguous range write D6", _
            VBA.DateSerial(2026, 5, 3), _
            gTST_DP_ScratchSheet.Range("D6")
    'A successful bulk write returns before the per-cell counters exist, so the
    'written count has to be contributed by the bulk path itself
        TST_DP_AssertEqualsLong "Bulk write reports 2 attempted cells", _
            2, VBA.CLng(WriteResult.AttemptedCount)
    'Assert the bulk path reported what it wrote
        TST_DP_AssertEqualsLong "Bulk write reports 2 written cells", _
            2, VBA.CLng(WriteResult.WrittenCount)
    'Assert the result satisfies the accounting invariant
        TST_DP_AssertWriteResultBalances "Bulk write result balances", WriteResult

'-------------------------------------------------------------------------------
' DISCONTIGUOUS RANGE POPULATION
'-------------------------------------------------------------------------------
    'Clear the discontiguous test cells
        gTST_DP_ScratchSheet.Range("C5:C7").ClearContents
    'Prepare the DatePicker write value
        WriteValue = VBA.DateSerial(2026, 6, 15)
    'Build the discontiguous target range
        Set UnionRange = Excel.Application.Union( _
            gTST_DP_ScratchSheet.Range("C5"), _
            gTST_DP_ScratchSheet.Range("C7"))
    'Populate the discontiguous range and capture the structured result
        WriteResult = EmptyResult
        M_WriteBack_PopulateRange UnionRange, DP_WriteAction_DatePicker, WriteValue, WriteResult
    'Assert the result counts both areas
        TST_DP_AssertEqualsLong "Discontiguous result counts 2 areas", _
            2, WriteResult.AreasCount
    'Assert the result counts every written cell
        TST_DP_AssertEqualsLong "Discontiguous result writes 2 cells", _
            2, VBA.CLng(WriteResult.WrittenCount)
    'Assert the result satisfies the accounting invariant
        TST_DP_AssertWriteResultBalances "Discontiguous result balances", WriteResult
    'Assert the first discontiguous cell received the date
        TST_DP_AssertCellDateEquals "Discontiguous range write C5", _
            VBA.DateSerial(2026, 6, 15), _
            gTST_DP_ScratchSheet.Range("C5")
    'Assert the second discontiguous cell received the date
        TST_DP_AssertCellDateEquals "Discontiguous range write C7", _
            VBA.DateSerial(2026, 6, 15), _
            gTST_DP_ScratchSheet.Range("C7")
    'Assert the skipped middle cell remains blank
        TST_DP_AssertTrue "Discontiguous range write leaves C6 blank", _
            VBA.LenB(VBA.CStr(gTST_DP_ScratchSheet.Range("C6").Value)) = 0

'-------------------------------------------------------------------------------
' SELECTION-BASED WRITE-BACK
'-------------------------------------------------------------------------------
    'Clear the selection-based target range
        gTST_DP_ScratchSheet.Range("D5:D6").ClearContents
    'Prepare the DatePicker write value
        WriteValue = VBA.DateSerial(2026, 7, 20)
    'Select the target range
        gTST_DP_ScratchSheet.Range("D5:D6").Select
    'Apply write-back to the current selection without table-column expansion
        WriteResult = M_WriteBack_Apply(DP_WriteAction_DatePicker, WriteValue, True)
    'Assert the result reports the attempted cells
        TST_DP_AssertEqualsLong "Selection result attempts 2 cells", _
            2, VBA.CLng(WriteResult.AttemptedCount)
    'Assert the result reports the written cells
        TST_DP_AssertEqualsLong "Selection result writes 2 cells", _
            2, VBA.CLng(WriteResult.WrittenCount)
    'Assert the result names the resolved target, worksheet-qualified
        TST_DP_AssertEqualsString "Selection result reports the resolved target", _
            gTST_DP_ScratchSheet.Name & "!D5:D6", WriteResult.ResolvedTargetAddress
    'Assert a plain selection is not reported as a table expansion
        TST_DP_AssertFalse "Selection result reports no table expansion", _
            WriteResult.ExpandedToTableColumn
    'Assert nothing was skipped or suppressed
        TST_DP_AssertEqualsLong "Selection result reports no skipped cells", _
            0, VBA.CLng(WriteResult.LockedSkippedCount + WriteResult.FailedCount)
    'Assert the result satisfies the accounting invariant
        TST_DP_AssertWriteResultBalances "Selection result balances", WriteResult
    'Assert the first selected cell received the date
        TST_DP_AssertCellDateEquals "Selection write-back D5", _
            VBA.DateSerial(2026, 7, 20), _
            gTST_DP_ScratchSheet.Range("D5")
    'Assert the second selected cell received the date
        TST_DP_AssertCellDateEquals "Selection write-back D6", _
            VBA.DateSerial(2026, 7, 20), _
            gTST_DP_ScratchSheet.Range("D6")

'-------------------------------------------------------------------------------
' TABLE COLUMN EXPANSION
'-------------------------------------------------------------------------------
    'Prepare the table source range
        Set TableRange = gTST_DP_ScratchSheet.Range("F4:G7")
    'Clear the table source range
        TableRange.Clear
    'Write table headers
        gTST_DP_ScratchSheet.Range("F4").Value = "ID"
        gTST_DP_ScratchSheet.Range("G4").Value = "DateValue"
    'Write table row IDs
        gTST_DP_ScratchSheet.Range("F5:F7").Value = 1
    'Create the regression test table
        Set TestTable = gTST_DP_ScratchSheet.ListObjects.Add( _
            SourceType:=xlSrcRange, _
            Source:=TableRange, _
            XlListObjectHasHeaders:=xlYes)
    'Name the regression test table
        TestTable.Name = "TST_DP_Table"
    'Prepare the DatePicker write value
        WriteValue = VBA.DateSerial(2026, 8, 25)
    'Select one data cell in the date column
        gTST_DP_ScratchSheet.Range("G5").Select
    'Apply write-back with table-column expansion enabled
        WriteResult = M_WriteBack_Apply(DP_WriteAction_DatePicker, WriteValue, False)
    'Assert the expansion is reported rather than inferred from the cell count
        TST_DP_AssertTrue "Expansion result reports ExpandedToTableColumn", _
            WriteResult.ExpandedToTableColumn
    'Assert the owning table is reported
        TST_DP_AssertEqualsString "Expansion result names the table", _
            "TST_DP_Table", WriteResult.TableName
    'Assert the resolved column is reported
        TST_DP_AssertEqualsString "Expansion result names the column", _
            "DateValue", WriteResult.ColumnName
    'Assert the whole data column was written
        TST_DP_AssertEqualsLong "Expansion result writes 3 cells", _
            3, VBA.CLng(WriteResult.WrittenCount)
    'Assert the first table data cell received the date
        TST_DP_AssertCellDateEquals "Table-column expansion writes G5", _
            VBA.DateSerial(2026, 8, 25), _
            gTST_DP_ScratchSheet.Range("G5")
    'Assert the last table data cell received the date
        TST_DP_AssertCellDateEquals "Table-column expansion writes G7", _
            VBA.DateSerial(2026, 8, 25), _
            gTST_DP_ScratchSheet.Range("G7")

'-------------------------------------------------------------------------------
' TABLE SAFE DEFAULT
'-------------------------------------------------------------------------------
    'This is the behaviour change. An omitted NoTableGrow argument previously
    'expanded a single table cell to the whole data column
        gTST_DP_ScratchSheet.Range("G5:G7").ClearContents
    'Prepare a distinct write value so a stale value cannot pass the assertion
        WriteValue = VBA.DateSerial(2026, 9, 10)
    'Select one data cell in the date column
        gTST_DP_ScratchSheet.Range("G5").Select
    'Apply write-back with NoTableGrow omitted
        WriteResult = M_WriteBack_Apply(DP_WriteAction_DatePicker, WriteValue)
    'Assert the safe default is reported as an unexpanded single-cell write
        TST_DP_AssertFalse "Omitted NoTableGrow reports no expansion", _
            WriteResult.ExpandedToTableColumn
    'Assert the safe default wrote exactly one cell
        TST_DP_AssertEqualsLong "Omitted NoTableGrow writes 1 cell", _
            1, VBA.CLng(WriteResult.WrittenCount)
    'Assert the single-cell path reports one attempted cell in one area
        TST_DP_AssertEqualsLong "Omitted NoTableGrow attempts 1 cell", _
            1, VBA.CLng(WriteResult.AttemptedCount)
    'Assert the single-cell result satisfies the accounting invariant
        TST_DP_AssertWriteResultBalances "Single-cell result balances", WriteResult
    'Assert the anchored cell received the date
        TST_DP_AssertCellDateEquals "Omitted NoTableGrow writes only G5", _
            VBA.DateSerial(2026, 9, 10), _
            gTST_DP_ScratchSheet.Range("G5")
    'Assert the middle table row was not written
        TST_DP_AssertTrue "Omitted NoTableGrow leaves G6 blank", _
            VBA.LenB(VBA.CStr(gTST_DP_ScratchSheet.Range("G6").Value)) = 0
    'Assert the last table row was not written
        TST_DP_AssertTrue "Omitted NoTableGrow leaves G7 blank", _
            VBA.LenB(VBA.CStr(gTST_DP_ScratchSheet.Range("G7").Value)) = 0

'-------------------------------------------------------------------------------
' EXPLICIT TABLE COLUMN FILL
'-------------------------------------------------------------------------------
    'The deliberate bulk command must still fill the whole data column
        gTST_DP_ScratchSheet.Range("G5:G7").ClearContents
    'Select one data cell in the date column
        gTST_DP_ScratchSheet.Range("G5").Select
    'Fill the column without prompting so the run stays deterministic
        WriteResult = DP_FillTableColumn(VBA.DateSerial(2026, 10, 20), ConfirmFill:=False)
    'The prompt predicts the scope, so the prediction is checked against
    'AttemptedCount. WrittenCount is reported separately and may legitimately be
    'lower when cells are skipped
        TST_DP_AssertEqualsLong "DP_FillTableColumn attempts the predicted 3 cells", _
            3, VBA.CLng(WriteResult.AttemptedCount)
    'Assert every attempted cell was written on this unobstructed fill
        TST_DP_AssertEqualsLong "DP_FillTableColumn writes all 3 cells", _
            3, VBA.CLng(WriteResult.WrittenCount)
    'Assert the fill reports the expansion it performed
        TST_DP_AssertTrue "DP_FillTableColumn reports the table expansion", _
            WriteResult.ExpandedToTableColumn
    'Assert the anchored cell received the date
        TST_DP_AssertCellDateEquals "DP_FillTableColumn writes G5", _
            VBA.DateSerial(2026, 10, 20), _
            gTST_DP_ScratchSheet.Range("G5")
    'Assert the middle table row received the date
        TST_DP_AssertCellDateEquals "DP_FillTableColumn writes G6", _
            VBA.DateSerial(2026, 10, 20), _
            gTST_DP_ScratchSheet.Range("G6")
    'Assert the last table row received the date
        TST_DP_AssertCellDateEquals "DP_FillTableColumn writes G7", _
            VBA.DateSerial(2026, 10, 20), _
            gTST_DP_ScratchSheet.Range("G7")

'-------------------------------------------------------------------------------
' EXPLICIT FILL REJECTS NON-TABLE ANCHORS
'-------------------------------------------------------------------------------
    'A selection outside a table data body is a usage condition, not a failure.
    'The command must exit cleanly and write nothing
        gTST_DP_ScratchSheet.Range("D8").ClearContents
    'Select a cell outside every table
        gTST_DP_ScratchSheet.Range("D8").Select
    'Attempt the fill without prompting
        WriteResult = DP_FillTableColumn(VBA.DateSerial(2026, 11, 5), ConfirmFill:=False)
    'Assert nothing was written outside a table
        TST_DP_AssertTrue "DP_FillTableColumn ignores a non-table cell", _
            VBA.LenB(VBA.CStr(gTST_DP_ScratchSheet.Range("D8").Value)) = 0
    'Assert the refused fill reports a zero write rather than an empty silence
        TST_DP_AssertEqualsLong "DP_FillTableColumn reports 0 written outside a table", _
            0, VBA.CLng(WriteResult.WrittenCount)

    'A header cell is not inside DataBodyRange and must be rejected
        gTST_DP_ScratchSheet.Range("G5:G7").ClearContents
    'Select the date column header
        gTST_DP_ScratchSheet.Range("G4").Select
    'Attempt the fill without prompting
        DP_FillTableColumn VBA.DateSerial(2026, 11, 5), ConfirmFill:=False
    'Assert the header caption was not overwritten
        TST_DP_AssertTrue "DP_FillTableColumn ignores a table header cell", _
            VBA.CStr(gTST_DP_ScratchSheet.Range("G4").Value) = "DateValue"
    'Assert no data row was written from a header anchor
        TST_DP_AssertTrue "DP_FillTableColumn writes nothing from a header anchor", _
            VBA.LenB(VBA.CStr(gTST_DP_ScratchSheet.Range("G5").Value)) = 0

    'A totals row cell is not inside DataBodyRange and must be rejected
        TestTable.ShowTotals = True
    'Select the date column totals cell
        TestTable.TotalsRowRange.Cells(1, 2).Select
    'Attempt the fill without prompting
        DP_FillTableColumn VBA.DateSerial(2026, 11, 5), ConfirmFill:=False
    'Assert no data row was written from a totals anchor
        TST_DP_AssertTrue "DP_FillTableColumn writes nothing from a totals anchor", _
            VBA.LenB(VBA.CStr(gTST_DP_ScratchSheet.Range("G5").Value)) = 0
    'Restore the table to its pre-test shape
        TestTable.ShowTotals = False

    'A multi-cell selection is not a single anchor and must be rejected
        gTST_DP_ScratchSheet.Range("G5:G6").Select
    'Attempt the fill without prompting
        DP_FillTableColumn VBA.DateSerial(2026, 11, 5), ConfirmFill:=False
    'Assert no table row was written from a multi-cell anchor
        TST_DP_AssertTrue "DP_FillTableColumn writes nothing from a multi-cell anchor", _
            VBA.LenB(VBA.CStr(gTST_DP_ScratchSheet.Range("G5").Value)) = 0

'-------------------------------------------------------------------------------
' FORMULA PROTECTION
'-------------------------------------------------------------------------------
    'Assert formula cells are preserved, reported, and replaceable on request
        TST_DP_ExpectFormulaProtection

'-------------------------------------------------------------------------------
' PARTIAL WRITE REPORTING
'-------------------------------------------------------------------------------
    'Assert a write that skips protected cells reports which cells it skipped
        TST_DP_ExpectPartialWriteReport

'-------------------------------------------------------------------------------
' FAILED ADDRESS REPORTING
'-------------------------------------------------------------------------------
    'Assert a write that fails on some cells reports exactly which cells failed
        TST_DP_ExpectFailedAddressReport

'-------------------------------------------------------------------------------
' INVALID WRITE ACTION
'-------------------------------------------------------------------------------
    'Assert an unsupported write action raises a runtime error
        TST_DP_ExpectError_InvalidWriteAction

'-------------------------------------------------------------------------------
' EXIT PROCEDURE
'-------------------------------------------------------------------------------
    'Release object references
        Set TestTable = Nothing
        Set TableRange = Nothing
        Set UnionRange = Nothing
        Set TargetRange = Nothing
    'Exit after the suite completes
        Exit Sub

'-------------------------------------------------------------------------------
' ERROR HANDLER
'-------------------------------------------------------------------------------
SuiteFail:
    'Release object references
        Set TestTable = Nothing
        Set TableRange = Nothing
        Set UnionRange = Nothing
        Set TargetRange = Nothing
    'Record the suite-level failure and clear the error
        TST_DP_RecordFail "WriteBack suite failed", _
            "Error " & VBA.CStr(Err.Number) & " - " & Err.Description
        Err.Clear

End Sub

Public Sub TST_DP_RunSuite_MultiAreaWriteResult()

'
'-------------------------------------------------------------------------------
'                         MULTI-AREA WRITE RESULT SUITE
'-------------------------------------------------------------------------------
' PURPOSE
'   Proves a discontiguous write returns one complete DP_WriteResult whose totals
'   do not depend on the order Excel enumerates Target.Areas, writes every area
'   and leaves the cells between the areas untouched
'
' WHY THIS EXISTS
'   At v1.2.0 M_WriteBack_PopulateRange raised before accumulating whenever an
'   area wrote nothing. M_WriteBack_ApplyResolvedTarget processes Target.Areas in
'   order, so a writable area followed by a zero-write area mutated the workbook
'   and then discarded every fact observed so far. The public Function returned
'   no result at all, and the totals depended on area order
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Drives the real public path. Each scenario selects a two-area Union and calls
'   M_WriteBack_Apply, then repeats it with the areas swapped and asserts the
'   totals are identical
'
'   Selects D25 and D27, the cells the demo's discontiguous scenario names, and
'   asserts both receive the date while D26 keeps its value (#182)
'
' ERROR POLICY
'   An unexpected error is recorded as a suite failure by the SuiteFail handler,
'   which restores the scratch sheet; nothing is raised to the caller
'
' DEPENDENCIES
'   M_WriteBack_Apply, M_WriteBack_DescribeShortfall
'   TST_DP_WriteTwoAreasForTest, TST_DP_WriteWithFaultForTest
'   The scratch sheet and the TST_DP_Assert* helpers
'
' NOTES
'   M_WriteBack_Apply resolves its target from Application.Selection and emits no
'   message box. Shortfall reporting belongs to its callers, so this suite drives
'   the engine without modal interruption
'
'   The suite works in column M, away from the ranges the other write-back suites
'   use, and restores sheet protection in both exit paths. The gap case uses
'   D25:D27 to mirror the demo layout; no other suite writes there
'
' Author: Daniele Penza
' Updated: 2026-12-04
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME     As String = "M_cDP_TestWriteBack.TST_DP_RunSuite_MultiAreaWriteResult"  'Current procedure name

    Const GAP_SENTINEL  As String = "Gap sentinel"  'Value the cell between the areas holds

    Dim ForwardResult       As DP_WriteResult   'Result with the writable area first
    Dim ReverseResult       As DP_WriteResult   'Result with the writable area last
    Dim ZeroResult          As DP_WriteResult   'Result for an all-zero-write target
    Dim CapForwardResult    As DP_WriteResult   '30 locked cells, first area first
    Dim CapReverseResult    As DP_WriteResult   'Same 30 locked cells, reversed areas
    Dim IndependentResult   As DP_WriteResult   'All three capped categories together
    Dim ExactLimitResult    As DP_WriteResult   'Exactly 25 classified addresses
    Dim BelowLimitResult    As DP_WriteResult   'Fewer than 25 classified addresses
    Dim CapUnion            As Excel.Range      'Discontiguous cap-regression target
    Dim ShortfallText       As String           'Human diagnostic under test
    Dim FaultedCapResult    As DP_WriteResult   'Cap state preserved through #21 failure
    Dim Raised              As Boolean          'True if technical-failure case raised
    Dim RaisedNumber        As Long             'Raised number for technical-failure case
    Dim WasProtected        As Boolean          'Sheet protection state on entry
    Dim GapUnion            As Excel.Range      'Two single-cell areas with one cell between them
    Dim GapResult           As DP_WriteResult   'Result for the two-area target with a gap
    Dim WriteValue          As Date             'Value passed to the write under test

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
    'Route failures to the suite handler
        On Error GoTo SuiteFail
        gTST_DP_CurrentSuite = "MultiAreaWriteResult"

'-------------------------------------------------------------------------------
' PREPARE THE SCRATCH REGION
'-------------------------------------------------------------------------------
    'Record protection state so the suite can restore it
        WasProtected = gTST_DP_ScratchSheet.ProtectContents
    'Work on an unprotected sheet while the fixtures are built
        If gTST_DP_ScratchSheet.ProtectContents Then
            gTST_DP_ScratchSheet.Unprotect
        End If
    'Clear the whole working region
        gTST_DP_ScratchSheet.Range("M5:M12").ClearContents
    'M5 and M9 are the writable cells
        gTST_DP_ScratchSheet.Range("M5").Locked = False
        gTST_DP_ScratchSheet.Range("M9").Locked = True
    'M7 is a formula cell the write must preserve by policy
        gTST_DP_ScratchSheet.Range("M7").Formula = "=1+1"
    'M11:M12 is an array formula the write cannot replace
        gTST_DP_ScratchSheet.Range("M11:M12").FormulaArray = "=ROW()"
    'Assert the fixtures took, so a silent setup failure cannot look like a defect
        TST_DP_AssertTrue "Multi-area setup creates a formula cell", _
            gTST_DP_ScratchSheet.Range("M7").HasFormula
        TST_DP_AssertTrue "Multi-area setup creates an array formula", _
            gTST_DP_ScratchSheet.Range("M11").HasArray

'-------------------------------------------------------------------------------
' WRITABLE THEN FORMULA-ONLY, AND THE REVERSE
'-------------------------------------------------------------------------------
    'Writable area first
        ForwardResult = TST_DP_WriteTwoAreasForTest( _
            gTST_DP_ScratchSheet.Range("M5"), gTST_DP_ScratchSheet.Range("M7"))
        TST_DP_AssertEqualsLong "Writable then formula reports 2 attempted", _
            2, VBA.CLng(ForwardResult.AttemptedCount)
        TST_DP_AssertEqualsLong "Writable then formula reports 1 written", _
            1, VBA.CLng(ForwardResult.WrittenCount)
        TST_DP_AssertEqualsLong "Writable then formula reports 1 formula skip", _
            1, VBA.CLng(ForwardResult.FormulaSkippedCount)
        TST_DP_AssertEqualsLong "Writable then formula counts both areas", _
            2, ForwardResult.AreasCount
        TST_DP_AssertWriteResultBalances "Writable then formula balances", ForwardResult
    'Formula area first: this is the ordering that lost the result at v1.2.0
        ReverseResult = TST_DP_WriteTwoAreasForTest( _
            gTST_DP_ScratchSheet.Range("M7"), gTST_DP_ScratchSheet.Range("M5"))
        TST_DP_AssertEqualsLong "Formula then writable reports 2 attempted", _
            2, VBA.CLng(ReverseResult.AttemptedCount)
        TST_DP_AssertEqualsLong "Formula then writable reports 1 written", _
            1, VBA.CLng(ReverseResult.WrittenCount)
        TST_DP_AssertEqualsLong "Formula then writable reports 1 formula skip", _
            1, VBA.CLng(ReverseResult.FormulaSkippedCount)
        TST_DP_AssertEqualsLong "Formula then writable counts both areas", _
            2, ReverseResult.AreasCount
        TST_DP_AssertWriteResultBalances "Formula then writable balances", ReverseResult

'-------------------------------------------------------------------------------
' WRITABLE THEN FAILED-ONLY, AND THE REVERSE
'-------------------------------------------------------------------------------
    'Writable area first
        ForwardResult = TST_DP_WriteTwoAreasForTest( _
            gTST_DP_ScratchSheet.Range("M5"), gTST_DP_ScratchSheet.Range("M11:M12"))
        TST_DP_AssertEqualsLong "Writable then failed reports 3 attempted", _
            3, VBA.CLng(ForwardResult.AttemptedCount)
        TST_DP_AssertEqualsLong "Writable then failed reports 1 written", _
            1, VBA.CLng(ForwardResult.WrittenCount)
        TST_DP_AssertEqualsLong "Writable then failed reports 2 failures", _
            2, VBA.CLng(ForwardResult.FailedCount)
        TST_DP_AssertWriteResultBalances "Writable then failed balances", ForwardResult
    'Failed area first
        ReverseResult = TST_DP_WriteTwoAreasForTest( _
            gTST_DP_ScratchSheet.Range("M11:M12"), gTST_DP_ScratchSheet.Range("M5"))
        TST_DP_AssertEqualsLong "Failed then writable reports 3 attempted", _
            3, VBA.CLng(ReverseResult.AttemptedCount)
        TST_DP_AssertEqualsLong "Failed then writable reports 1 written", _
            1, VBA.CLng(ReverseResult.WrittenCount)
        TST_DP_AssertEqualsLong "Failed then writable reports 2 failures", _
            2, VBA.CLng(ReverseResult.FailedCount)
        TST_DP_AssertWriteResultBalances "Failed then writable balances", ReverseResult
    'The two orders must agree on every total
        TST_DP_AssertEqualsString "Failed-area totals are order-independent", _
            VBA.CStr(ForwardResult.AttemptedCount) & "/" & _
            VBA.CStr(ForwardResult.WrittenCount) & "/" & _
            VBA.CStr(ForwardResult.FailedCount), _
            VBA.CStr(ReverseResult.AttemptedCount) & "/" & _
            VBA.CStr(ReverseResult.WrittenCount) & "/" & _
            VBA.CStr(ReverseResult.FailedCount)

'-------------------------------------------------------------------------------
' AN ALL-ZERO-WRITE TARGET RETURNS A COMPLETE RESULT
'-------------------------------------------------------------------------------
    'Neither area can accept the value, so the operation writes nothing. This
    'must produce a complete result rather than an exception
        ZeroResult = TST_DP_WriteTwoAreasForTest( _
            gTST_DP_ScratchSheet.Range("M7"), gTST_DP_ScratchSheet.Range("M11:M12"))
        TST_DP_AssertEqualsLong "Zero-write target reports 3 attempted", _
            3, VBA.CLng(ZeroResult.AttemptedCount)
        TST_DP_AssertEqualsLong "Zero-write target reports 0 written", _
            0, VBA.CLng(ZeroResult.WrittenCount)
        TST_DP_AssertEqualsLong "Zero-write target still counts both areas", _
            2, ZeroResult.AreasCount
        TST_DP_AssertTrue "Zero-write target still names the resolved target", _
            (VBA.LenB(ZeroResult.ResolvedTargetAddress) > 0)
        TST_DP_AssertWriteResultBalances "Zero-write result balances", ZeroResult

'-------------------------------------------------------------------------------
' EVERY AREA IS WRITTEN AND THE CELL BETWEEN THEM IS NOT
'-------------------------------------------------------------------------------
    'The demo's discontiguous scenario selects D25 and D27 with Ctrl+click and
    'promises that D26 is unchanged (#182). D26 holds a sentinel rather than
    'staying blank, so a write that cleared it would be caught as well as one
    'that wrote the date into it. The sheet is still unprotected here
        gTST_DP_ScratchSheet.Range("D25:D27").ClearContents
        gTST_DP_ScratchSheet.Range("D26").Value = GAP_SENTINEL
        WriteValue = VBA.DateSerial(2026, 11, 14)
    'Select the two areas, because the engine resolves its target from the
    'selection, exactly as it does when the picker writes
        Set GapUnion = Excel.Application.Union( _
            gTST_DP_ScratchSheet.Range("D25"), _
            gTST_DP_ScratchSheet.Range("D27"))
        TST_DP_ActivateWorksheetForTest gTST_DP_ScratchSheet
        GapUnion.Select
        GapResult = M_WriteBack_Apply(DP_WriteAction_DatePicker, WriteValue)

        TST_DP_AssertEqualsLong "Two areas with a gap count both areas", _
            2, GapResult.AreasCount
        TST_DP_AssertEqualsLong "Two areas with a gap write 2 cells", _
            2, VBA.CLng(GapResult.WrittenCount)
        TST_DP_AssertCellDateEquals "Two areas with a gap write the first area D25", _
            VBA.DateSerial(2026, 11, 14), _
            gTST_DP_ScratchSheet.Range("D25")
        TST_DP_AssertCellDateEquals "Two areas with a gap write the second area D27", _
            VBA.DateSerial(2026, 11, 14), _
            gTST_DP_ScratchSheet.Range("D27")
        TST_DP_AssertEqualsString "Two areas with a gap leave D26 unchanged", _
            GAP_SENTINEL, VBA.CStr(gTST_DP_ScratchSheet.Range("D26").Value)
        TST_DP_AssertWriteResultBalances "Two areas with a gap balance", GapResult

'-------------------------------------------------------------------------------
' WRITABLE THEN LOCKED-ONLY, AND THE REVERSE
'-------------------------------------------------------------------------------
    'Protect the sheet so the locked cell actually rejects the write
        gTST_DP_ScratchSheet.Protect
    'Writable area first
        ForwardResult = TST_DP_WriteTwoAreasForTest( _
            gTST_DP_ScratchSheet.Range("M5"), gTST_DP_ScratchSheet.Range("M9"))
        TST_DP_AssertEqualsLong "Writable then locked reports 2 attempted", _
            2, VBA.CLng(ForwardResult.AttemptedCount)
        TST_DP_AssertEqualsLong "Writable then locked reports 1 written", _
            1, VBA.CLng(ForwardResult.WrittenCount)
        TST_DP_AssertEqualsLong "Writable then locked reports 1 locked skip", _
            1, VBA.CLng(ForwardResult.LockedSkippedCount)
        TST_DP_AssertWriteResultBalances "Writable then locked balances", ForwardResult
    'Locked area first
        ReverseResult = TST_DP_WriteTwoAreasForTest( _
            gTST_DP_ScratchSheet.Range("M9"), gTST_DP_ScratchSheet.Range("M5"))
        TST_DP_AssertEqualsLong "Locked then writable reports 2 attempted", _
            2, VBA.CLng(ReverseResult.AttemptedCount)
        TST_DP_AssertEqualsLong "Locked then writable reports 1 written", _
            1, VBA.CLng(ReverseResult.WrittenCount)
        TST_DP_AssertEqualsLong "Locked then writable reports 1 locked skip", _
            1, VBA.CLng(ReverseResult.LockedSkippedCount)
        TST_DP_AssertWriteResultBalances "Locked then writable balances", ReverseResult
    'The two orders must agree on every total
        TST_DP_AssertEqualsString "Locked-area totals are order-independent", _
            VBA.CStr(ForwardResult.AttemptedCount) & "/" & _
            VBA.CStr(ForwardResult.WrittenCount) & "/" & _
            VBA.CStr(ForwardResult.LockedSkippedCount), _
            VBA.CStr(ReverseResult.AttemptedCount) & "/" & _
            VBA.CStr(ReverseResult.WrittenCount) & "/" & _
            VBA.CStr(ReverseResult.LockedSkippedCount)

'-------------------------------------------------------------------------------
' OPERATION-LEVEL ADDRESS CAP: LOCKED CELLS ACROSS TWO AREAS
'-------------------------------------------------------------------------------
    'Build two 15-cell locked areas. The old implementation capped each AreaResult
    'independently, so this 30-cell operation retained all 30 addresses
        If gTST_DP_ScratchSheet.ProtectContents Then gTST_DP_ScratchSheet.Unprotect
        gTST_DP_ScratchSheet.Range("R20:T123").Clear
        gTST_DP_ScratchSheet.Range("R20:T123").Locked = True
        WriteValue = VBA.DateSerial(2026, 9, 19)
        gTST_DP_ScratchSheet.Protect

    'Drive the real public write path with the first 15-cell area first
        Set CapUnion = Excel.Application.Union( _
            gTST_DP_ScratchSheet.Range("R20:R34"), _
            gTST_DP_ScratchSheet.Range("R40:R54"))
        CapUnion.Select
        CapForwardResult = M_WriteBack_Apply(DP_WriteAction_DatePicker, WriteValue)
        ShortfallText = M_WriteBack_DescribeShortfall(CapForwardResult)

        TST_DP_AssertEqualsLong "30 locked cells keep exact uncapped total", _
            30, VBA.CLng(CapForwardResult.LockedSkippedCount)
        TST_DP_AssertEqualsLong "30 locked cells retain only 25 addresses", _
            25, TST_DP_CountWriteAddressesForTest(CapForwardResult.LockedSkippedAddresses)
        TST_DP_AssertFalse "Locked structured addresses contain no truncation sentinel", _
            VBA.InStr(1, CapForwardResult.LockedSkippedAddresses, "...", vbBinaryCompare) > 0
        TST_DP_AssertTrue "Locked human diagnostic reports exact 5 omitted", _
            VBA.InStr(1, ShortfallText, _
                "5 additional classified cells omitted from address list", vbBinaryCompare) > 0
        TST_DP_AssertWriteResultBalances "30 locked-cell result balances", CapForwardResult

    'Repeat with the two area arguments reversed. Totals and the one-operation cap
    'must be invariant even though the retained first 25 follow enumeration order
        Set CapUnion = Excel.Application.Union( _
            gTST_DP_ScratchSheet.Range("R40:R54"), _
            gTST_DP_ScratchSheet.Range("R20:R34"))
        CapUnion.Select
        CapReverseResult = M_WriteBack_Apply(DP_WriteAction_DatePicker, WriteValue)
        TST_DP_AssertEqualsLong "Reversed locked areas keep exact total", _
            30, VBA.CLng(CapReverseResult.LockedSkippedCount)
        TST_DP_AssertEqualsLong "Reversed locked areas still cap at 25", _
            25, TST_DP_CountWriteAddressesForTest(CapReverseResult.LockedSkippedAddresses)
        TST_DP_AssertEqualsLong "Locked cap is independent of area order", _
            VBA.CLng(CapForwardResult.LockedSkippedCount), _
            VBA.CLng(CapReverseResult.LockedSkippedCount)

'-------------------------------------------------------------------------------
' THREE CATEGORIES HAVE INDEPENDENT OPERATION-LEVEL BUDGETS
'-------------------------------------------------------------------------------
    'Rebuild fixtures while unprotected. R remains locked; S is unlocked formula
    'content; T is unlocked legacy array-formula content, which is classified as
    'failed before the ordinary formula-preservation gate
        gTST_DP_ScratchSheet.Unprotect
        gTST_DP_ScratchSheet.Range("R20:T123").Clear
        gTST_DP_ScratchSheet.Range("R20:T123").Locked = True
        gTST_DP_ScratchSheet.Range("S20:S39").Formula = "=ROW()"
        gTST_DP_ScratchSheet.Range("S45:S64").Formula = "=ROW()"
        gTST_DP_ScratchSheet.Range("S20:S39").Locked = False
        gTST_DP_ScratchSheet.Range("S45:S64").Locked = False
        gTST_DP_ScratchSheet.Range("T20:T34").FormulaArray = "=ROW()"
        gTST_DP_ScratchSheet.Range("T40:T54").FormulaArray = "=ROW()"
        gTST_DP_ScratchSheet.Range("T20:T34").Locked = False
        gTST_DP_ScratchSheet.Range("T40:T54").Locked = False
        gTST_DP_ScratchSheet.Protect

        Set CapUnion = Excel.Application.Union( _
            gTST_DP_ScratchSheet.Range("R20:R34"), _
            gTST_DP_ScratchSheet.Range("R40:R54"), _
            gTST_DP_ScratchSheet.Range("S20:S39"), _
            gTST_DP_ScratchSheet.Range("S45:S64"), _
            gTST_DP_ScratchSheet.Range("T20:T34"), _
            gTST_DP_ScratchSheet.Range("T40:T54"))
        CapUnion.Select
        IndependentResult = M_WriteBack_Apply(DP_WriteAction_DatePicker, WriteValue)
        ShortfallText = M_WriteBack_DescribeShortfall(IndependentResult)

        TST_DP_AssertEqualsLong "Independent budget keeps 30 locked classifications", _
            30, VBA.CLng(IndependentResult.LockedSkippedCount)
        TST_DP_AssertEqualsLong "Independent budget keeps 40 formula classifications", _
            40, VBA.CLng(IndependentResult.FormulaSkippedCount)
        TST_DP_AssertEqualsLong "Independent budget keeps 30 failed classifications", _
            30, VBA.CLng(IndependentResult.FailedCount)
        TST_DP_AssertEqualsLong "Locked category independently retains 25 addresses", _
            25, TST_DP_CountWriteAddressesForTest(IndependentResult.LockedSkippedAddresses)
        TST_DP_AssertEqualsLong "Formula category independently retains 25 addresses", _
            25, TST_DP_CountWriteAddressesForTest(IndependentResult.FormulaSkippedAddresses)
        TST_DP_AssertEqualsLong "Failed category independently retains 25 addresses", _
            25, TST_DP_CountWriteAddressesForTest(IndependentResult.FailedAddresses)
        TST_DP_AssertFalse "Independent structured fields contain no sentinel", _
            VBA.InStr(1, IndependentResult.LockedSkippedAddresses & _
                IndependentResult.FormulaSkippedAddresses & IndependentResult.FailedAddresses, _
                "...", vbBinaryCompare) > 0
        TST_DP_AssertTrue "Formula human diagnostic reports exact 15 omitted", _
            VBA.InStr(1, ShortfallText, _
                "15 additional classified cells omitted from address list", vbBinaryCompare) > 0
        TST_DP_AssertWriteResultBalances "Independent three-budget result balances", _
            IndependentResult

'-------------------------------------------------------------------------------
' TECHNICAL FAILURE PRESERVES THE CONSUMED OPERATION BUDGET
'-------------------------------------------------------------------------------
    'Two 15-cell formula areas consume 30 classifications, then a third area
    'fails before its first cell. #21 requires the observed facts to return, and
    '#51 requires their address budget to stay capped rather than reset or vanish
        gTST_DP_ScratchSheet.Unprotect
        gTST_DP_ScratchSheet.Range("S20:S70").Clear
        gTST_DP_ScratchSheet.Range("S20:S70").Locked = False
        gTST_DP_ScratchSheet.Range("S20:S34").Formula = "=ROW()"
        gTST_DP_ScratchSheet.Range("S45:S59").Formula = "=ROW()"
        gTST_DP_ScratchSheet.Protect
        Set CapUnion = Excel.Application.Union( _
            gTST_DP_ScratchSheet.Range("S20:S34"), _
            gTST_DP_ScratchSheet.Range("S45:S59"), _
            gTST_DP_ScratchSheet.Range("S70"))
        FaultedCapResult = TST_DP_WriteWithFaultForTest( _
            CapUnion, VBA.DateSerial(2026, 9, 19), 3, 0, Raised, RaisedNumber)
        ShortfallText = M_WriteBack_DescribeShortfall(FaultedCapResult)

        TST_DP_AssertFalse "Capped technical failure returns the observed result", Raised
        TST_DP_AssertTrue "Capped technical failure is explicit", _
            FaultedCapResult.TechnicalFailureOccurred
        TST_DP_AssertEqualsLong "Technical failure preserves 30 formula classifications", _
            30, VBA.CLng(FaultedCapResult.FormulaSkippedCount)
        TST_DP_AssertEqualsLong "Technical failure preserves the 25-address budget", _
            25, TST_DP_CountWriteAddressesForTest(FaultedCapResult.FormulaSkippedAddresses)
        TST_DP_AssertTrue "Technical failure human text keeps exact 5 omitted", _
            VBA.InStr(1, ShortfallText, _
                "5 additional classified cells omitted from address list", vbBinaryCompare) > 0
        TST_DP_AssertTrue "Technical failure result remains bounded by attempted", _
            (FaultedCapResult.WrittenCount + FaultedCapResult.LockedSkippedCount + _
   FaultedCapResult.FormulaSkippedCount + FaultedCapResult.FailedCount <= _
   FaultedCapResult.AttemptedCount)

'-------------------------------------------------------------------------------
' EXACTLY AT AND BELOW THE LIMIT
'-------------------------------------------------------------------------------
    'Exactly 25 locked cells retain all 25 and produce no omission text
        gTST_DP_ScratchSheet.Range("R70:R94").Select
        ExactLimitResult = M_WriteBack_Apply(DP_WriteAction_DatePicker, WriteValue)
        ShortfallText = M_WriteBack_DescribeShortfall(ExactLimitResult)
        TST_DP_AssertEqualsLong "Exactly 25 locked cells retain 25 addresses", _
            25, TST_DP_CountWriteAddressesForTest(ExactLimitResult.LockedSkippedAddresses)
        TST_DP_AssertFalse "Exactly 25 has no omission text", _
            VBA.InStr(1, ShortfallText, "omitted from address list", vbBinaryCompare) > 0

    'Twenty-four locked cells remain unchanged by the cap policy
        gTST_DP_ScratchSheet.Range("R100:R123").Select
        BelowLimitResult = M_WriteBack_Apply(DP_WriteAction_DatePicker, WriteValue)
        ShortfallText = M_WriteBack_DescribeShortfall(BelowLimitResult)
        TST_DP_AssertEqualsLong "Below-limit locked cells retain every address", _
            24, TST_DP_CountWriteAddressesForTest(BelowLimitResult.LockedSkippedAddresses)
        TST_DP_AssertFalse "Below-limit result has no omission text", _
            VBA.InStr(1, ShortfallText, "omitted from address list", vbBinaryCompare) > 0
        TST_DP_AssertWriteResultBalances "Below-limit result balances", BelowLimitResult

'-------------------------------------------------------------------------------
' EXIT PROCEDURE
'-------------------------------------------------------------------------------
SuiteExit:
    'Restore the sheet to the protection state the suite found
        On Error Resume Next
        If gTST_DP_ScratchSheet.ProtectContents Then
            gTST_DP_ScratchSheet.Unprotect
        End If
        gTST_DP_ScratchSheet.Range("M5:M12").ClearContents
        gTST_DP_ScratchSheet.Range("M5:M12").Locked = True
        gTST_DP_ScratchSheet.Range("R20:T123").Clear
        gTST_DP_ScratchSheet.Range("R20:T123").Locked = True
        gTST_DP_ScratchSheet.Range("D25:D27").ClearContents
        Set CapUnion = Nothing
        Set GapUnion = Nothing
        If WasProtected Then
            gTST_DP_ScratchSheet.Protect
        End If
        Err.Clear
        On Error GoTo 0
    'Exit after the suite completes
        Exit Sub

'-------------------------------------------------------------------------------
' ERROR HANDLER
'-------------------------------------------------------------------------------
SuiteFail:
    'Record the failure and clear the error
        TST_DP_RecordFail "Multi-area write result suite", _
            "Error " & VBA.CStr(Err.Number) & " - " & Err.Description
        Err.Clear
    'Restore sheet state regardless
        Resume SuiteExit

End Sub

Private Function TST_DP_WriteTwoAreasForTest( _
    ByVal FirstArea As Excel.Range, _
    ByVal SecondArea As Excel.Range) As DP_WriteResult
'
'-------------------------------------------------------------------------------
'                WRITE A TWO-AREA TARGET IN A GIVEN ORDER (TEST)
'-------------------------------------------------------------------------------
' PURPOSE
'   Selects a discontiguous target built in the supplied order and drives the
'   real public write path
'
' WHY THIS EXISTS
'   M_WriteBack_Apply resolves its target from Application.Selection, so
'   selecting the Union is how a test controls the order Target.Areas is
'   enumerated. Building the Union with the arguments swapped is what makes the
'   order-independence assertions meaningful
'
' INPUTS
'   FirstArea
'     The area the Union lists first
'
'   SecondArea
'     The area the Union lists second
'
' RETURNS
'   The DP_WriteResult of the write
'
' BEHAVIOR
'   Clears M5, stages a distinct write value, selects the Union and writes it
'
' ERROR POLICY
'   Clearing M5 is best-effort. A write error reaches the calling suite
'
' DEPENDENCIES
'   M_WriteBack_Apply
'   The scratch sheet
'
' NOTES
'   M_WriteBack_Apply emits no message box; shortfall reporting belongs to its
'   callers
'
' Author: Daniele Penza
' Updated: 2026-12-04
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Dim UnionRange      As Excel.Range      'Discontiguous target in the requested order
    Dim WriteValue      As Date             'Value passed to the write under test

'-------------------------------------------------------------------------------
' PREPARE
'-------------------------------------------------------------------------------
    'Clear only the writable cells so each scenario starts from a known state
        On Error Resume Next
        gTST_DP_ScratchSheet.Range("M5").ClearContents
        Err.Clear
        On Error GoTo 0
    'Stage a distinct value for this write
        WriteValue = VBA.DateSerial(2026, 9, 17)

'-------------------------------------------------------------------------------
' SELECT THE TARGET IN THE REQUESTED ORDER
'-------------------------------------------------------------------------------
    'Build the discontiguous target
        Set UnionRange = Excel.Application.Union(FirstArea, SecondArea)
    'Activate the sheet so the selection is valid
        gTST_DP_ScratchSheet.Activate
    'Select it, because the engine resolves its target from the selection
        UnionRange.Select

'-------------------------------------------------------------------------------
' WRITE
'-------------------------------------------------------------------------------
    'Drive the real public path. Apply emits no message box; shortfall reporting
    'belongs to its callers
        TST_DP_WriteTwoAreasForTest = M_WriteBack_Apply(DP_WriteAction_DatePicker, WriteValue)

'-------------------------------------------------------------------------------
' RELEASE
'-------------------------------------------------------------------------------
    'Release the object reference
        Set UnionRange = Nothing

End Function

Private Function TST_DP_CountWriteAddressesForTest( _
    ByVal AddressList As String) As Long
'
'-------------------------------------------------------------------------------
'                    COUNT STRUCTURED WRITE ADDRESSES (TEST)
'-------------------------------------------------------------------------------
' PURPOSE
'   Counts the comma-space-delimited addresses in a DP_WriteResult structured
'   address field
'
' WHY THIS EXISTS
'   TST_DP_RunSuite_MultiAreaWriteResult asserts how many addresses each capped
'   address field of a DP_WriteResult retains
'
' INPUTS
'   AddressList
'     Address field of a DP_WriteResult, entries separated by a comma and a
'     space
'
' RETURNS
'   The number of entries. 0 when AddressList is empty or holds only spaces
'
' BEHAVIOR
'   Returns 0 for a blank list, otherwise splits the list on ", " and counts
'   the parts
'
' ERROR POLICY
'   None
'
' DEPENDENCIES
'   VBA.Split, VBA.Trim$, VBA.LenB
'
' NOTES
'   The #51 fixture uses ordinary worksheet addresses that contain no commas,
'   so this is an independent count of retained entries rather than a call back
'   into production cap logic.
'
' Author: Daniele Penza
' Updated: 2026-09-18
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME     As String = "M_cDP_TestWriteBack.TST_DP_CountWriteAddressesForTest" 'Current procedure name

    Dim Parts           As Variant      'Addresses split on the delimiter

'-------------------------------------------------------------------------------
' VALIDATE INPUTS
'-------------------------------------------------------------------------------
    'Return zero for a blank address list
        If VBA.LenB(VBA.Trim$(AddressList)) = 0 Then Exit Function

'-------------------------------------------------------------------------------
' SPLIT ADDRESSES
'-------------------------------------------------------------------------------
    'Split the list on its comma-space delimiter
        Parts = VBA.Split(AddressList, ", ")

'-------------------------------------------------------------------------------
' RETURN VALUE
'-------------------------------------------------------------------------------
    'Count the retained entries
        TST_DP_CountWriteAddressesForTest = _
            UBound(Parts) - LBound(Parts) + 1

End Function

Public Sub TST_DP_RunSuite_WriteTechnicalFailure()

'
'-------------------------------------------------------------------------------
'                         WRITE TECHNICAL FAILURE SUITE
'-------------------------------------------------------------------------------
' PURPOSE
'   Proves that an unexpected technical failure during a write never becomes an
'   exception carrying no result once the workbook has been mutated
'
' WHY THIS EXISTS
'   fee9271 fixed the known ordering defect: a zero-write area no longer raises,
'   so a writable area followed by a zero-write area keeps its facts. It did not
'   close the stronger #21 contract. M_WriteBack_PopulateRange still raised on an
'   unexpected technical error, and an area contributed its facts to the operation
'   result only after that routine returned successfully, so a technical failure
'   after mutation still discarded everything observed
'
'   That path cannot be produced on demand. M_WriteBack_TryWriteCell classifies
'   every per-cell failure it can observe and raises nothing, which is exactly why
'   a controlled fault seam is required. The classified failures this suite does
'   not use - array-formula refusal, locked cells, formula preservation - are a
'   different path and are covered by MultiAreaWriteResult
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Drives the real public write path with a fault armed at three positions: after
'   cells have been mutated inside one area, on entering a later area after an
'   earlier one completed, and on entering the first area before anything at all
'   has been observed. The first two must return a complete result. The third must
'   still raise, because there are no facts to protect
'
'   One scenario deliberately uses an earlier area that only skipped a formula
'   cell. It mutated nothing, but a skip is still an outcome the caller asked for,
'   so it must survive. That pins the raise-or-return rule to per-cell outcomes
'   rather than to mutation, and keeps it clear of AttemptedCount, which is
'   recorded before any cell is touched and is therefore evidence of nothing
'
' ERROR POLICY
'   An unexpected error is recorded as a suite failure by the SuiteFail handler,
'   which restores the scratch sheet; nothing is raised to the caller
'
' DEPENDENCIES
'   TST_DP_WriteWithFaultForTest, M_WriteBack_Test_SetFaultInjection
'   The scratch sheet and the TST_DP_Assert* helpers
'
' NOTES
'   The suite works in column N, away from the ranges the other write-back suites
'   use, and restores sheet protection in both exit paths
'
'   N7 holds a formula so the first scenario is forced off the bulk path. The
'   bulk path writes a whole area in one assignment and would leave no position
'   for a mid-area fault to fire. Since #241 the fallback writes N5:N6 as one
'   block and checks the fault after it, which stops after the same two cells
'   as the per-cell path did
'
'   Injection is one-shot and the helper disarms after every scenario, so a failed
'   assertion cannot leave a fault armed for a later suite
'
'   A technical-failure result is bounded, not balanced. The areas the operation
'   deliberately stopped short of are absent from AttemptedCount, so
'   TST_DP_AssertWriteResultBalances does not apply here and the weaker invariant
'   is asserted instead
'
' Author: Daniele Penza
' Updated: 2026-08-27
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME         As String = "M_cDP_TestWriteBack.TST_DP_RunSuite_WriteTechnicalFailure" 'Current procedure name

    Const INJECTED_ERROR    As Long = vbObjectError + 518   'Error number the fault injection raises

    Dim IntraResult         As DP_WriteResult   'Fault fired inside one area
    Dim CrossResult         As DP_WriteResult   'Fault fired on entering a later area
    Dim SkipOnlyResult      As DP_WriteResult   'Fault fired after an area that only skipped
    Dim EmptyFaultResult    As DP_WriteResult   'Fault fired before anything was observed
    Dim CleanResult         As DP_WriteResult   'Write after the fault, with nothing armed
    Dim DisarmedResult      As DP_WriteResult   'Write after an armed fault was disarmed

    Dim Raised           As Boolean         'True when the write raised
    Dim RaisedNumber     As Long            'Error number the write raised
    Dim WriteValue       As Date            'Value the scenarios write
    Dim UnionRange       As Excel.Range     'Two-area target
    Dim WasProtected     As Boolean         'Sheet protection state on entry

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
    'Route failures to the suite handler
        On Error GoTo SuiteFail
        gTST_DP_CurrentSuite = "WriteTechnicalFailure"

'-------------------------------------------------------------------------------
' PREPARE THE SCRATCH REGION
'-------------------------------------------------------------------------------
    'Record protection state so the suite can restore it
        WasProtected = gTST_DP_ScratchSheet.ProtectContents
    'Work on an unprotected sheet
        If gTST_DP_ScratchSheet.ProtectContents Then
            gTST_DP_ScratchSheet.Unprotect
        End If
    'Clear the whole working region
        gTST_DP_ScratchSheet.Range("N5:N12").ClearContents
    'N7 holds a formula, which refuses the bulk path and forces the fallback
        gTST_DP_ScratchSheet.Range("N7").Formula = "=1+1"
    'Resolve the value every scenario writes
        WriteValue = VBA.DateSerial(2026, 9, 18)
    'Assert the fixture took, so a silent setup failure cannot look like a defect
        TST_DP_AssertTrue "Technical-failure setup creates a formula cell", _
            gTST_DP_ScratchSheet.Range("N7").HasFormula

'-------------------------------------------------------------------------------
' TECHNICAL FAILURE AFTER EARLIER CELLS INSIDE ONE AREA
'-------------------------------------------------------------------------------
    'Fail inside the first area once two of its cells have been mutated
        IntraResult = TST_DP_WriteWithFaultForTest( _
            gTST_DP_ScratchSheet.Range("N5:N7"), WriteValue, 1, 2, Raised, RaisedNumber)
    'The caller must receive the facts, not an exception
        TST_DP_AssertFalse "Intra-area technical failure returns a result", Raised
        TST_DP_AssertTrue "Intra-area technical failure is flagged in the result", _
            IntraResult.TechnicalFailureOccurred
        TST_DP_AssertEqualsLong "Intra-area failure preserves the original error", _
            INJECTED_ERROR, IntraResult.TechnicalFailureNumber
        TST_DP_AssertEqualsString "Intra-area failure names the step it failed in", _
            "Populate target cells through safe fallback", _
            IntraResult.TechnicalFailureStep
    'The facts observed before the failure must survive it
        TST_DP_AssertEqualsLong "Intra-area failure reports 3 attempted", _
            3, VBA.CLng(IntraResult.AttemptedCount)
        TST_DP_AssertEqualsLong "Intra-area failure reports 2 written", _
            2, VBA.CLng(IntraResult.WrittenCount)
        TST_DP_AssertEqualsLong "Intra-area failure counts the area it reached", _
            1, IntraResult.AreasCount
        TST_DP_AssertTrue "Intra-area failure still names the resolved target", _
            (VBA.LenB(IntraResult.ResolvedTargetAddress) > 0)
    'The result describes an operation that stopped short, not a balanced one
        TST_DP_AssertTrue "Intra-area failure result is bounded by attempted", _
            (IntraResult.WrittenCount + IntraResult.LockedSkippedCount + _
             IntraResult.FormulaSkippedCount + IntraResult.FailedCount <= _
             IntraResult.AttemptedCount)
    'The mutation the workbook actually received must still be there
        TST_DP_AssertTrue "Intra-area failure keeps the cells already written", _
            (VBA.CDbl(gTST_DP_ScratchSheet.Range("N5").Value2) = VBA.CDbl(WriteValue) And _
             VBA.CDbl(gTST_DP_ScratchSheet.Range("N6").Value2) = VBA.CDbl(WriteValue))
        TST_DP_AssertTrue "Intra-area failure leaves the cell it never reached", _
            gTST_DP_ScratchSheet.Range("N7").HasFormula
    'The user-facing description must say the operation stopped early
        TST_DP_AssertTrue "Intra-area failure is described to the user", _
            (VBA.InStr(1, M_WriteBack_DescribeShortfall(IntraResult), _
                "stopped early", vbTextCompare) > 0)

'-------------------------------------------------------------------------------
' TECHNICAL FAILURE AFTER AN EARLIER AREA
'-------------------------------------------------------------------------------
    'Reset the region so the second scenario starts from a known state
        gTST_DP_ScratchSheet.Range("N5:N6").ClearContents
        gTST_DP_ScratchSheet.Range("N9").ClearContents
    'Build a two-area target and fail on entering the second area
        Set UnionRange = Excel.Application.Union( _
            gTST_DP_ScratchSheet.Range("N5"), gTST_DP_ScratchSheet.Range("N9"))
        CrossResult = TST_DP_WriteWithFaultForTest( _
            UnionRange, WriteValue, 2, 0, Raised, RaisedNumber)
    'The caller must receive the first area's facts, not an exception
        TST_DP_AssertFalse "Cross-area technical failure returns a result", Raised
        TST_DP_AssertTrue "Cross-area technical failure is flagged in the result", _
            CrossResult.TechnicalFailureOccurred
        TST_DP_AssertEqualsLong "Cross-area failure preserves the original error", _
            INJECTED_ERROR, CrossResult.TechnicalFailureNumber
        TST_DP_AssertEqualsString "Cross-area failure names the step it failed in", _
            "Record area position", CrossResult.TechnicalFailureStep
    'This is the assertion the whole issue turns on: an earlier area mutated the
    'workbook and its facts reached the caller anyway
        TST_DP_AssertEqualsLong "Cross-area failure keeps the earlier area's write", _
            1, VBA.CLng(CrossResult.WrittenCount)
        TST_DP_AssertEqualsLong "Cross-area failure reports 1 attempted", _
            1, VBA.CLng(CrossResult.AttemptedCount)
        TST_DP_AssertEqualsLong "Cross-area failure counts only the area it reached", _
            1, CrossResult.AreasCount
        TST_DP_AssertTrue "Cross-area failure keeps the earlier area's mutation", _
            (VBA.CDbl(gTST_DP_ScratchSheet.Range("N5").Value2) = VBA.CDbl(WriteValue))
        TST_DP_AssertTrue "Cross-area failure leaves the area it never entered", _
            VBA.IsEmpty(gTST_DP_ScratchSheet.Range("N9").Value2)

'-------------------------------------------------------------------------------
' AN EARLIER AREA THAT ONLY SKIPPED STILL KEEPS ITS FACTS
'-------------------------------------------------------------------------------
    'Reset the region
        gTST_DP_ScratchSheet.Range("N9").ClearContents
    'The first area holds a formula, so it observes a skip and mutates nothing.
    'That is still an outcome the caller asked for, and it must survive the
    'failure in the second area. This pins the rule to per-cell outcomes rather
    'than to whether the workbook happened to be mutated
        Set UnionRange = Excel.Application.Union( _
            gTST_DP_ScratchSheet.Range("N7"), gTST_DP_ScratchSheet.Range("N9"))
        SkipOnlyResult = TST_DP_WriteWithFaultForTest( _
            UnionRange, WriteValue, 2, 0, Raised, RaisedNumber)
        TST_DP_AssertFalse "A skip-only earlier area returns a result", Raised
        TST_DP_AssertTrue "A skip-only earlier area flags the technical failure", _
            SkipOnlyResult.TechnicalFailureOccurred
        TST_DP_AssertEqualsLong "A skip-only earlier area keeps its formula skip", _
            1, VBA.CLng(SkipOnlyResult.FormulaSkippedCount)
        TST_DP_AssertEqualsLong "A skip-only earlier area reports no write", _
            0, VBA.CLng(SkipOnlyResult.WrittenCount)

'-------------------------------------------------------------------------------
' A FAILURE CARRYING NO FACTS STILL RAISES
'-------------------------------------------------------------------------------
    'Reset the region
        gTST_DP_ScratchSheet.Range("N5").ClearContents
        gTST_DP_ScratchSheet.Range("N9").ClearContents
    'Fail on entering the first area, before anything has been observed. There is
    'nothing to protect here, so the original error must reach the caller intact
        Set UnionRange = Excel.Application.Union( _
            gTST_DP_ScratchSheet.Range("N5"), gTST_DP_ScratchSheet.Range("N9"))
        EmptyFaultResult = TST_DP_WriteWithFaultForTest( _
            UnionRange, WriteValue, 1, 0, Raised, RaisedNumber)
        TST_DP_AssertTrue "A failure carrying no facts still raises", Raised
        TST_DP_AssertEqualsLong "A raised failure preserves the original error", _
            INJECTED_ERROR, RaisedNumber
        TST_DP_AssertTrue "A raised failure leaves the target unmutated", _
            (VBA.IsEmpty(gTST_DP_ScratchSheet.Range("N5").Value2) And _
             VBA.IsEmpty(gTST_DP_ScratchSheet.Range("N9").Value2))

'-------------------------------------------------------------------------------
' AN INJECTED FAULT DOES NOT LEAK INTO THE NEXT WRITE
'-------------------------------------------------------------------------------
    'Reset the region
        gTST_DP_ScratchSheet.Range("N5:N6").ClearContents
    'Write with nothing armed
        CleanResult = TST_DP_WriteWithFaultForTest( _
            gTST_DP_ScratchSheet.Range("N5:N6"), WriteValue, 0, 0, Raised, RaisedNumber)
        TST_DP_AssertFalse "The next write after a fault does not raise", Raised
        TST_DP_AssertFalse "The next write after a fault reports no failure", _
            CleanResult.TechnicalFailureOccurred
        TST_DP_AssertEqualsLong "The next write after a fault writes every cell", _
            2, VBA.CLng(CleanResult.WrittenCount)
        TST_DP_AssertWriteResultBalances "A write with no fault balances", CleanResult

'-------------------------------------------------------------------------------
' A DISARMED FAULT DOES NOT FIRE
'-------------------------------------------------------------------------------
    'Reset the region
        gTST_DP_ScratchSheet.Range("N5:N6").ClearContents
    'Arm a fault and disarm it before the write
        M_WriteBack_Test_SetFaultInjection 1, 0
        M_WriteBack_Test_SetFaultInjection 0
        DisarmedResult = TST_DP_WriteWithFaultForTest( _
            gTST_DP_ScratchSheet.Range("N5:N6"), WriteValue, 0, 0, Raised, RaisedNumber)
        TST_DP_AssertFalse "A disarmed fault does not fire", _
            DisarmedResult.TechnicalFailureOccurred
        TST_DP_AssertEqualsLong "A disarmed fault leaves the write complete", _
            2, VBA.CLng(DisarmedResult.WrittenCount)

'-------------------------------------------------------------------------------
' EXIT PROCEDURE
'-------------------------------------------------------------------------------
SuiteExit:
    'Disarm any fault this suite left behind, whatever path it exits by
        On Error Resume Next
        M_WriteBack_Test_SetFaultInjection 0
    'Release the object reference
        Set UnionRange = Nothing
    'Restore the sheet to the protection state the suite found
        If gTST_DP_ScratchSheet.ProtectContents Then
            gTST_DP_ScratchSheet.Unprotect
        End If
        gTST_DP_ScratchSheet.Range("N5:N12").ClearContents
        gTST_DP_ScratchSheet.Range("N5:N12").Locked = True
        If WasProtected Then
            gTST_DP_ScratchSheet.Protect
        End If
        Err.Clear
        On Error GoTo 0
    'Exit after the suite completes
        Exit Sub

'-------------------------------------------------------------------------------
' ERROR HANDLER
'-------------------------------------------------------------------------------
SuiteFail:
    'Record the failure and clear the error
        TST_DP_RecordFail "Write technical failure suite", _
            "Error " & VBA.CStr(Err.Number) & " - " & Err.Description
        Err.Clear
    'Restore sheet state regardless
        Resume SuiteExit

End Sub

Private Function TST_DP_WriteWithFaultForTest( _
    ByVal TargetRange As Excel.Range, _
    ByVal WriteValue As Date, _
    ByVal FailInAreaOrdinal As Long, _
    ByVal FailAfterWrittenCellsInArea As Long, _
    ByRef Raised As Boolean, _
    ByRef RaisedNumber As Long) As DP_WriteResult
'
'-------------------------------------------------------------------------------
'                   WRITE A TARGET WITH A FAULT ARMED (TEST)
'-------------------------------------------------------------------------------
' PURPOSE
'   Selects the supplied target, optionally arms a forced technical failure, and
'   drives the real public write path
'
' WHY THIS EXISTS
'   Both outcomes are expected results here: a technical failure that carries
'   facts must return, and one that carries nothing must raise. A suite-level
'   handler could not tell them apart, so whether the write raised is reported
'   through Raised and RaisedNumber instead of letting the error reach the suite
'
' INPUTS
'   TargetRange
'     The range to select and write
'
'   WriteValue
'     The value to write
'
'   FailInAreaOrdinal
'     Target area in which the forced failure fires, zero for no fault
'
'   FailAfterWrittenCellsInArea
'     Cells to write inside that area before the failure fires
'
'   Raised
'     Output: True when the write raised
'
'   RaisedNumber
'     Output: the number of the raised error
'
' RETURNS
'   The DP_WriteResult of the write. A UDT assignment from a function that
'   raises does not occur, so the result is zeroed on the raising path; only
'   Raised and RaisedNumber are meaningful there
'
' BEHAVIOR
'   Arms the fault when asked, selects the target, writes it and disarms the
'   fault on every path
'
' ERROR POLICY
'   The write error is captured into Raised and RaisedNumber, never raised
'
' DEPENDENCIES
'   M_WriteBack_Apply, M_WriteBack_Test_SetFaultInjection
'
' NOTES
'   Injection is one-shot in production code as well, but a scenario that never
'   reaches its armed position would otherwise leave it armed for the next suite
'
' Author: Daniele Penza
' Updated: 2026-12-04
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
    'Set safe defaults
        Raised = False
        RaisedNumber = 0

'-------------------------------------------------------------------------------
' SELECT THE TARGET
'-------------------------------------------------------------------------------
    'Activate the sheet so the selection is valid
        gTST_DP_ScratchSheet.Activate
    'Select it, because the engine resolves its target from the selection
        TargetRange.Select

'-------------------------------------------------------------------------------
' ARM THE FAULT
'-------------------------------------------------------------------------------
    'Arm only when the caller asked for one
        If FailInAreaOrdinal > 0 Then
            M_WriteBack_Test_SetFaultInjection FailInAreaOrdinal, _
                FailAfterWrittenCellsInArea
        End If

'-------------------------------------------------------------------------------
' WRITE
'-------------------------------------------------------------------------------
    'Drive the real public path and record whichever outcome it produces
        On Error Resume Next
        TST_DP_WriteWithFaultForTest = M_WriteBack_Apply(DP_WriteAction_DatePicker, WriteValue)
        If Err.Number <> 0 Then
            Raised = True
            RaisedNumber = Err.Number
            Err.Clear
        End If
        On Error GoTo 0

'-------------------------------------------------------------------------------
' DISARM
'-------------------------------------------------------------------------------
    'Never leave a fault armed for a later scenario or suite
        M_WriteBack_Test_SetFaultInjection 0

End Function

Public Sub TST_DP_RunSuite_AreaWriteBack()

'
'-------------------------------------------------------------------------------
'                             AREA WRITE-BACK SUITE
'-------------------------------------------------------------------------------
' PURPOSE
'   Proves that the run-by-run area fill gives every target cell the outcome
'   the per-cell path gives it, in the same order, on mixed targets
'
' WHY THIS EXISTS
'   #241 stopped sending a whole area through the per-cell path when the bulk
'   write is refused. On an unprotected sheet the plain cells are now written
'   in blocks and only cells whose formula text starts with "=" are classified
'   one at a time. Every count, address and fault position must stay what the
'   per-cell path produced
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Writes, on scratch columns AD:AH:
'     - a mixed single-column area with a formula and a text constant that
'       looks like a formula
'     - a mixed 4x3 area whose plain run splits into a head row, whole rows
'       and a tail row
'     - an area holding an array formula, with formulas replaced
'     - a mixed three-area target in one call
'     - a mixed target on a protected sheet, which keeps the per-cell path
'     - an armed fault at two positions inside a mixed 3x3 area
'     - a 1,000-row column with one formula row
'
'   Asserts counts, retained addresses and their order, the accounting
'   invariant, the cells written and the formulas and arrays left in place
'
' ERROR POLICY
'   Records suite-level failures and continues. Disarms the fault injection,
'   clears the scratch area and restores sheet protection on every path
'
' DEPENDENCIES
'   M_WriteBack_PopulateRange
'   TST_DP_WriteWithFaultForTest
'   M_WriteBack_Test_SetFaultInjection
'   TST_DP_AssertWriteResultBalances
'   TST_DP_CountAreaCellsHoldingDate
'   gTST_DP_ScratchSheet
'
' NOTES
'   Each expected address order is the row-major order the per-cell path walks
'   an area in. A regression that classified cells out of order would change
'   which 25 addresses a long target keeps
'
'   The fault positions are chosen so the per-cell path and the run-by-run
'   path stop after the same cells. The run-by-run path checks the fault once
'   per written block, so a threshold inside a multi-cell block would fire
'   later than on the per-cell path
'
' Author: Daniele Penza
' Updated: 2026-12-05
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME As String = "M_cDP_TestWriteBack.TST_DP_RunSuite_AreaWriteBack" 'Current procedure name

    Const AREA_ADDRESS      As String = "AD300:AH1400"      'Scratch area the suite writes and clears
    Const INJECTED_ERROR    As Long = vbObjectError + 518   'Number of the injected fault

    Dim Area            As Excel.Range      'Scratch area
    Dim TargetRange     As Excel.Range      'Target of the current scenario
    Dim WriteResult     As DP_WriteResult   'Result of the current scenario
    Dim EmptyResult     As DP_WriteResult   'Fresh result for each scenario
    Dim WriteValue      As Date             'Value every scenario writes
    Dim SheetPrefix     As String           'Worksheet name and "!" for addresses
    Dim WasProtected    As Boolean          'Sheet protection state on entry
    Dim Raised          As Boolean          'True when a faulted write raised
    Dim RaisedNumber    As Long             'Error number a faulted write raised

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
    'Set the current suite name
        gTST_DP_CurrentSuite = "AreaWriteBack"
    'Enable suite-level error handling
        On Error GoTo SuiteFail
    'Record protection state so the suite can restore it
        WasProtected = gTST_DP_ScratchSheet.ProtectContents
    'Work on an unprotected sheet
        If gTST_DP_ScratchSheet.ProtectContents Then
            gTST_DP_ScratchSheet.Unprotect
        End If
    'Resolve the scratch area and start from empty cells
        Set Area = gTST_DP_ScratchSheet.Range(AREA_ADDRESS)
        Area.Clear
    'Resolve the value and the address prefix every scenario uses
        WriteValue = VBA.DateSerial(2026, 12, 5)
        SheetPrefix = gTST_DP_ScratchSheet.Name & "!"

'-------------------------------------------------------------------------------
' MIXED SINGLE-COLUMN AREA
'-------------------------------------------------------------------------------
    'AD303 holds a formula. AD306 holds text that only looks like a formula, so
    'the per-cell policy writes it
        gTST_DP_ScratchSheet.Range("AD303").Formula = "=ROW()"
        gTST_DP_ScratchSheet.Range("AD306").Value = "'=not a formula"
        TST_DP_AssertFalse "Area setup keeps the look-alike text a constant", _
            gTST_DP_ScratchSheet.Range("AD306").HasFormula
    'Write the column
        WriteResult = EmptyResult
        M_WriteBack_PopulateRange gTST_DP_ScratchSheet.Range("AD300:AD309"), _
            DP_WriteAction_DatePicker, WriteValue, WriteResult
    'Assert the counts and the preserved formula
        TST_DP_AssertEqualsLong "Mixed column reports 10 attempted", _
            10, VBA.CLng(WriteResult.AttemptedCount)
        TST_DP_AssertEqualsLong "Mixed column reports 9 written", _
            9, VBA.CLng(WriteResult.WrittenCount)
        TST_DP_AssertEqualsString "Mixed column names the preserved formula", _
            SheetPrefix & "AD303", WriteResult.FormulaSkippedAddresses
        TST_DP_AssertEqualsLong "Mixed column reports no failure", _
            0, VBA.CLng(WriteResult.FailedCount)
        TST_DP_AssertWriteResultBalances "Mixed column result balances", WriteResult
        TST_DP_AssertTrue "Mixed column keeps its formula", _
            gTST_DP_ScratchSheet.Range("AD303").HasFormula
        TST_DP_AssertEqualsLong "Mixed column writes every other cell", _
            9, TST_DP_CountAreaCellsHoldingDate(gTST_DP_ScratchSheet.Range("AD300:AD309"), _
                WriteValue)

'-------------------------------------------------------------------------------
' MIXED MULTI-COLUMN AREA
'-------------------------------------------------------------------------------
    'Formulas in AF312 and AF315 leave the run AG312:AE315 between them, which
    'starts part-way through row 312 and ends part-way through row 315
        gTST_DP_ScratchSheet.Range("AF312").Formula = "=ROW()"
        gTST_DP_ScratchSheet.Range("AF315").Formula = "=ROW()"
    'Write the area
        WriteResult = EmptyResult
        M_WriteBack_PopulateRange gTST_DP_ScratchSheet.Range("AE312:AG315"), _
            DP_WriteAction_DatePicker, WriteValue, WriteResult
    'Assert the counts and the row-major order of the preserved formulas
        TST_DP_AssertEqualsLong "Mixed block reports 10 written", _
            10, VBA.CLng(WriteResult.WrittenCount)
        TST_DP_AssertEqualsString "Mixed block names the formulas in row-major order", _
            SheetPrefix & "AF312, " & SheetPrefix & "AF315", _
            WriteResult.FormulaSkippedAddresses
        TST_DP_AssertWriteResultBalances "Mixed block result balances", WriteResult
        TST_DP_AssertEqualsLong "Mixed block writes head, whole rows and tail", _
            10, TST_DP_CountAreaCellsHoldingDate(gTST_DP_ScratchSheet.Range("AE312:AG315"), _
                WriteValue)
        TST_DP_AssertTrue "Mixed block keeps both formulas", _
            (gTST_DP_ScratchSheet.Range("AF312").HasFormula And _
             gTST_DP_ScratchSheet.Range("AF315").HasFormula)

'-------------------------------------------------------------------------------
' ARRAY FORMULA IN THE TARGET
'-------------------------------------------------------------------------------
    'AF321:AG321 holds one array formula and AE322 a plain formula
        gTST_DP_ScratchSheet.Range("AF321:AG321").FormulaArray = "=ROW()"
        gTST_DP_ScratchSheet.Range("AE322").Formula = "=ROW()"
        TST_DP_AssertTrue "Area setup creates an array formula", _
            gTST_DP_ScratchSheet.Range("AF321").HasArray
    'Write the area with formulas replaced
        WriteResult = EmptyResult
        M_WriteBack_PopulateRange gTST_DP_ScratchSheet.Range("AE320:AG322"), _
            DP_WriteAction_DatePicker, WriteValue, WriteResult, OverwriteFormulas:=True
    'Assert the array cells failed in order and the plain formula was replaced
        TST_DP_AssertEqualsLong "Array area reports 7 written", _
            7, VBA.CLng(WriteResult.WrittenCount)
        TST_DP_AssertEqualsString "Array area names the array cells in order", _
            SheetPrefix & "AF321, " & SheetPrefix & "AG321", WriteResult.FailedAddresses
        TST_DP_AssertEqualsLong "Array area preserves no formula when replacing", _
            0, VBA.CLng(WriteResult.FormulaSkippedCount)
        TST_DP_AssertWriteResultBalances "Array area result balances", WriteResult
        TST_DP_AssertTrue "Array area leaves the array formula intact", _
            gTST_DP_ScratchSheet.Range("AG321").HasArray
        TST_DP_AssertFalse "Array area replaces the plain formula", _
            gTST_DP_ScratchSheet.Range("AE322").HasFormula
        TST_DP_AssertEqualsLong "Array area writes every non-array cell", _
            7, TST_DP_CountAreaCellsHoldingDate(gTST_DP_ScratchSheet.Range("AE320:AG322"), _
                WriteValue)

'-------------------------------------------------------------------------------
' MIXED MULTI-AREA TARGET
'-------------------------------------------------------------------------------
    'One mixed column, one plain block and one plain cell in a single call
        gTST_DP_ScratchSheet.Range("AD332").Formula = "=ROW()"
        Set TargetRange = Excel.Application.Union( _
            gTST_DP_ScratchSheet.Range("AD330:AD334"), _
            gTST_DP_ScratchSheet.Range("AF330:AG331"), _
            gTST_DP_ScratchSheet.Range("AH333"))
    'Write the three areas
        WriteResult = EmptyResult
        M_WriteBack_PopulateRange TargetRange, DP_WriteAction_DatePicker, WriteValue, WriteResult
    'Assert the operation totals
        TST_DP_AssertEqualsLong "Mixed multi-area target reports 3 areas", _
            3, WriteResult.AreasCount
        TST_DP_AssertEqualsLong "Mixed multi-area target reports 10 attempted", _
            10, VBA.CLng(WriteResult.AttemptedCount)
        TST_DP_AssertEqualsLong "Mixed multi-area target reports 9 written", _
            9, VBA.CLng(WriteResult.WrittenCount)
        TST_DP_AssertEqualsString "Mixed multi-area target names its formula", _
            SheetPrefix & "AD332", WriteResult.FormulaSkippedAddresses
        TST_DP_AssertWriteResultBalances "Mixed multi-area result balances", WriteResult
        TST_DP_AssertEqualsLong "Mixed multi-area target writes every plain cell", _
            9, TST_DP_CountAreaCellsHoldingDate(TargetRange, WriteValue)

'-------------------------------------------------------------------------------
' PROTECTED SHEET KEEPS THE PER-CELL PATH
'-------------------------------------------------------------------------------
    'Unlock the column except AD342, put a formula in unlocked AD343, protect
        gTST_DP_ScratchSheet.Range("AD340:AD344").Locked = False
        gTST_DP_ScratchSheet.Range("AD342").Locked = True
        gTST_DP_ScratchSheet.Range("AD343").Formula = "=ROW()"
        gTST_DP_ScratchSheet.Protect
    'Write the column
        WriteResult = EmptyResult
        M_WriteBack_PopulateRange gTST_DP_ScratchSheet.Range("AD340:AD344"), _
            DP_WriteAction_DatePicker, WriteValue, WriteResult
    'Restore the unprotected working state before asserting
        gTST_DP_ScratchSheet.Unprotect
    'Assert every classification the per-cell path makes on a protected sheet
        TST_DP_AssertEqualsLong "Protected area reports 3 written", _
            3, VBA.CLng(WriteResult.WrittenCount)
        TST_DP_AssertEqualsString "Protected area names the locked cell", _
            SheetPrefix & "AD342", WriteResult.LockedSkippedAddresses
        TST_DP_AssertEqualsString "Protected area names the unlocked formula", _
            SheetPrefix & "AD343", WriteResult.FormulaSkippedAddresses
        TST_DP_AssertWriteResultBalances "Protected area result balances", WriteResult
        TST_DP_AssertEqualsLong "Protected area writes the unlocked plain cells", _
            3, TST_DP_CountAreaCellsHoldingDate(gTST_DP_ScratchSheet.Range("AD340:AD344"), _
                WriteValue)

'-------------------------------------------------------------------------------
' AN ARMED FAULT STOPS AFTER THE SAME CELLS AS THE PER-CELL PATH
'-------------------------------------------------------------------------------
    'AF350 holds a formula. After one written cell the fault fires on AE350
        gTST_DP_ScratchSheet.Range("AF350").Formula = "=ROW()"
        WriteResult = TST_DP_WriteWithFaultForTest(gTST_DP_ScratchSheet.Range("AE350:AG352"), _
            WriteValue, 1, 1, Raised, RaisedNumber)
        TST_DP_AssertFalse "A fault after one area cell returns a result", Raised
        TST_DP_AssertEqualsLong "A fault after one area cell keeps the injected error", _
            INJECTED_ERROR, WriteResult.TechnicalFailureNumber
        TST_DP_AssertEqualsString "A fault in the area fill names the fallback step", _
            "Populate target cells through safe fallback", WriteResult.TechnicalFailureStep
        TST_DP_AssertEqualsLong "A fault after one area cell reports 1 written", _
            1, VBA.CLng(WriteResult.WrittenCount)
        TST_DP_AssertEqualsLong "A fault after one area cell has not reached the formula", _
            0, VBA.CLng(WriteResult.FormulaSkippedCount)
        TST_DP_AssertTrue "A fault after one area cell leaves AG350 unwritten", _
            VBA.IsEmpty(gTST_DP_ScratchSheet.Range("AG350").Value2)
    'After two written cells the fault fires on AG350, once AF350 was preserved
        gTST_DP_ScratchSheet.Range("AE350").ClearContents
        WriteResult = TST_DP_WriteWithFaultForTest(gTST_DP_ScratchSheet.Range("AE350:AG352"), _
            WriteValue, 1, 2, Raised, RaisedNumber)
        TST_DP_AssertFalse "A fault after two area cells returns a result", Raised
        TST_DP_AssertEqualsLong "A fault after two area cells reports 2 written", _
            2, VBA.CLng(WriteResult.WrittenCount)
        TST_DP_AssertEqualsLong "A fault after two area cells reports the formula", _
            1, VBA.CLng(WriteResult.FormulaSkippedCount)
        TST_DP_AssertTrue "A fault after two area cells leaves row 351 unwritten", _
            VBA.IsEmpty(gTST_DP_ScratchSheet.Range("AE351").Value2)

'-------------------------------------------------------------------------------
' LONG COLUMN WITH ONE FORMULA ROW
'-------------------------------------------------------------------------------
    'One formula in the middle of a 1,000-row column
        gTST_DP_ScratchSheet.Range("AH900").Formula = "=ROW()"
        WriteResult = EmptyResult
        M_WriteBack_PopulateRange gTST_DP_ScratchSheet.Range("AH400:AH1399"), _
            DP_WriteAction_DatePicker, WriteValue, WriteResult
        TST_DP_AssertEqualsLong "Long column reports 999 written", _
            999, VBA.CLng(WriteResult.WrittenCount)
        TST_DP_AssertEqualsString "Long column names its formula", _
            SheetPrefix & "AH900", WriteResult.FormulaSkippedAddresses
        TST_DP_AssertWriteResultBalances "Long column result balances", WriteResult
        TST_DP_AssertEqualsLong "Long column writes every plain cell", _
            999, TST_DP_CountAreaCellsHoldingDate(gTST_DP_ScratchSheet.Range("AH400:AH1399"), _
                WriteValue)

'-------------------------------------------------------------------------------
' EXIT PROCEDURE
'-------------------------------------------------------------------------------
SuiteExit:
    'Disarm the fault, clear the scratch area and restore sheet protection
        On Error Resume Next
        M_WriteBack_Test_SetFaultInjection 0
        If gTST_DP_ScratchSheet.ProtectContents Then
            gTST_DP_ScratchSheet.Unprotect
        End If
        If Not Area Is Nothing Then
            Area.Clear
            Area.Locked = True
        End If
        If WasProtected Then
            gTST_DP_ScratchSheet.Protect
        End If
        Set TargetRange = Nothing
        Set Area = Nothing
        Err.Clear
        On Error GoTo 0
    'Exit after the suite completes
        Exit Sub

'-------------------------------------------------------------------------------
' ERROR HANDLER
'-------------------------------------------------------------------------------
SuiteFail:
    'Record the suite-level failure and clear the error
        TST_DP_RecordFail "AreaWriteBack suite failed", _
            "Error " & VBA.CStr(Err.Number) & " - " & Err.Description
        Err.Clear
    'Clean up regardless
        Resume SuiteExit

End Sub

Private Function TST_DP_CountAreaCellsHoldingDate( _
    ByVal TargetRange As Excel.Range, _
    ByVal ExpectedDate As Date) As Long
'
'-------------------------------------------------------------------------------
'                          COUNT CELLS HOLDING A DATE
'-------------------------------------------------------------------------------
' PURPOSE
'   Counts the cells of a range, across all its areas, that hold a given date
'   as a constant
'
' WHY THIS EXISTS
'   The area write-back scenarios check that every plain cell was written and
'   that no formula or array cell was. One count per scenario says both
'
' INPUTS
'   TargetRange
'     Range to inspect
'
'   ExpectedDate
'     Date a written cell holds
'
' RETURNS
'   Number of cells without a formula whose Value2 equals ExpectedDate
'
' BEHAVIOR
'   Reads each cell and counts it when it holds no formula and its Value2 is
'   numeric and equal to the date serial
'
' ERROR POLICY
'   None. Errors reach the calling suite handler
'
' DEPENDENCIES
'   Excel.Range
'
' NOTES
'   A formula cell is never counted, even when it evaluates to the date
'
' Author: Daniele Penza
' Updated: 2026-12-05
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Dim Cell            As Excel.Range      'Current cell
    Dim CellValue       As Variant          'Value2 of the current cell
    Dim MatchCount      As Long             'Cells holding the date

'-------------------------------------------------------------------------------
' COUNT MATCHING CELLS
'-------------------------------------------------------------------------------
    'Count the constant cells that hold the date serial
        For Each Cell In TargetRange.Cells
            If Not Cell.HasFormula Then
                CellValue = Cell.Value2
                If VBA.VarType(CellValue) = vbDouble Then
                    If CellValue = VBA.CDbl(ExpectedDate) Then
                        MatchCount = MatchCount + 1
                    End If
                End If
            End If
        Next Cell

'-------------------------------------------------------------------------------
' RETURN VALUE
'-------------------------------------------------------------------------------
    'Return the count
        TST_DP_CountAreaCellsHoldingDate = MatchCount

End Function

Public Sub TST_DP_RunSuite_ErrorPreservation()

'
'-------------------------------------------------------------------------------
'                           ERROR PRESERVATION SUITE
'-------------------------------------------------------------------------------
' PURPOSE
'   Proves that a handler which cleans up before re-raising still reports the
'   error that actually occurred
'
' WHY THIS EXISTS
'   Every On Error statement resets the Err object, and so does Err.Clear. A
'   handler that cleans up under On Error Resume Next and then raises from the
'   live Err object reports error 0 with a blank description, and the real cause
'   is gone by the time the caller sees it
'
'   DP_FillTableColumn did exactly this at v1.2.0 whenever it had already staged
'   a pending write value, which was every failure inside the fill itself. The
'   value is now passed explicitly (#58), but the handler must still report the
'   original error
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Drives the real public DP_FillTableColumn against a real Excel Table with a
'   write fault armed, and asserts the caller receives the injected error rather
'   than error 0
'
' ERROR POLICY
'   An unexpected error is recorded as a suite failure by the SuiteFail handler,
'   which removes the suite's table; nothing is raised to the caller
'
' DEPENDENCIES
'   DP_FillTableColumn, M_WriteBack_Test_SetFaultInjection
'   The scratch sheet and the TST_DP_Assert* helpers
'
' NOTES
'   The fault seam is the one added for #21. Reusing it keeps this suite free of
'   any seam of its own: the failure it needs is an ordinary write failure, and
'   that is exactly what the seam produces
'
'   ConfirmFill is False throughout, so no message box is emitted. The scope
'   confirmation and the table-cell guidance are both interactive-only
'
'   The suite builds its own table in columns P and Q, away from the table the
'   WriteBack suite creates, and removes it in both exit paths
'
' Author: Daniele Penza
' Updated: 2026-12-04
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME         As String = "M_cDP_TestWriteBack.TST_DP_RunSuite_ErrorPreservation" 'Current procedure name

    Const INJECTED_ERROR    As Long = vbObjectError + 518   'Error number the fault injection raises

    Dim TableRange      As Excel.Range      'Source range for the test table
    Dim TestTable       As Excel.ListObject 'Table the fill targets
    Dim CleanResult     As DP_WriteResult   'Result of the fill with no fault armed
    Dim RaisedNumber    As Long             'Error number the fill raised
    Dim RaisedText      As String           'Error description the fill raised
    Dim RaisedSource    As String           'Error source the fill raised
    Dim Raised          As Boolean          'True when the fill raised
    Dim WasProtected    As Boolean          'Sheet protection state on entry

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
    'Route failures to the suite handler
        On Error GoTo SuiteFail
        gTST_DP_CurrentSuite = "ErrorPreservation"

'-------------------------------------------------------------------------------
' PREPARE A REAL TABLE
'-------------------------------------------------------------------------------
    'Record protection state so the suite can restore it
        WasProtected = gTST_DP_ScratchSheet.ProtectContents
    'Work on an unprotected sheet
        If gTST_DP_ScratchSheet.ProtectContents Then
            gTST_DP_ScratchSheet.Unprotect
        End If
    'Clear the working region
        Set TableRange = gTST_DP_ScratchSheet.Range("P4:Q7")
        TableRange.Clear
    'Write the table headers
        gTST_DP_ScratchSheet.Range("P4").Value = "ID"
        gTST_DP_ScratchSheet.Range("Q4").Value = "DateValue"
    'Write the table row identifiers
        gTST_DP_ScratchSheet.Range("P5:P7").Value = 1
    'Create the table this suite fills
        Set TestTable = gTST_DP_ScratchSheet.ListObjects.Add( _
            SourceType:=xlSrcRange, _
            Source:=TableRange, _
            XlListObjectHasHeaders:=xlYes)
        TestTable.Name = "TST_DP_ErrTable"
    'Assert the fixture took, so a silent setup failure cannot look like a defect
        TST_DP_AssertEqualsString "Error-preservation setup creates a table", _
            "TST_DP_ErrTable", TestTable.Name

'-------------------------------------------------------------------------------
' A FAILED FILL REPORTS THE ERROR THAT ACTUALLY OCCURRED
'-------------------------------------------------------------------------------
    'Activate the sheet and select a data cell in the date column
        gTST_DP_ScratchSheet.Activate
        gTST_DP_ScratchSheet.Range("Q5").Select
    'Arm a write fault that fires before any cell is mutated
        M_WriteBack_Test_SetFaultInjection 1, 0
    'Drive the real public entry point and record whatever it raises
        On Error Resume Next
        DP_FillTableColumn VBA.DateSerial(2026, 4, 4), ConfirmFill:=False
        If Err.Number <> 0 Then
            Raised = True
            RaisedNumber = Err.Number
            RaisedText = Err.Description
            RaisedSource = Err.Source
            Err.Clear
        End If
        On Error GoTo 0
    'Disarm whatever remains
        M_WriteBack_Test_SetFaultInjection 0
    'The failure must reach the caller at all
        TST_DP_AssertTrue "A failed table fill raises to the caller", Raised
    'This is the defect: the caller used to receive error 0
        TST_DP_AssertFalse "A failed table fill does not report error 0", _
            (RaisedNumber = 0)
    'The original error number must survive the cleanup that follows it
        TST_DP_AssertEqualsLong "A failed table fill preserves the original error", _
            INJECTED_ERROR, RaisedNumber
    'The description must name the failing operation
        TST_DP_AssertTrue "A failed table fill names the failing operation", _
            (VBA.InStr(1, RaisedText, "Table column fill failed", vbTextCompare) > 0)
    'The description must carry the original cause rather than a blank string
        TST_DP_AssertTrue "A failed table fill carries the original cause", _
            (VBA.InStr(1, RaisedText, "Injected write-back fault", vbTextCompare) > 0)
    'The source must remain usable for diagnosis
        TST_DP_AssertTrue "A failed table fill names the procedure and step", _
            (VBA.InStr(1, RaisedSource, "DP_FillTableColumn", vbTextCompare) > 0 And _
             VBA.InStr(1, RaisedSource, "Step=", vbTextCompare) > 0)

'-------------------------------------------------------------------------------
' THE SUCCESS PATH IS UNAFFECTED
'-------------------------------------------------------------------------------
    'Select a data cell again and fill with nothing armed
        gTST_DP_ScratchSheet.Range("Q5").Select
        CleanResult = DP_FillTableColumn(VBA.DateSerial(2026, 4, 4), ConfirmFill:=False)
        TST_DP_AssertTrue "A clean table fill reports the expansion", _
            CleanResult.ExpandedToTableColumn
        TST_DP_AssertEqualsLong "A clean table fill writes the whole column", _
            3, VBA.CLng(CleanResult.WrittenCount)
        TST_DP_AssertWriteResultBalances "A clean table fill balances", CleanResult

'-------------------------------------------------------------------------------
' EXIT PROCEDURE
'-------------------------------------------------------------------------------
SuiteExit:
    'Disarm any fault this suite left behind, whatever path it exits by
        On Error Resume Next
        M_WriteBack_Test_SetFaultInjection 0
    'Remove the table and clear its range
        If Not TestTable Is Nothing Then
            TestTable.Unlist
        End If
        Set TestTable = Nothing
        Set TableRange = Nothing
        If gTST_DP_ScratchSheet.ProtectContents Then
            gTST_DP_ScratchSheet.Unprotect
        End If
        gTST_DP_ScratchSheet.Range("P4:Q7").Clear
        If WasProtected Then
            gTST_DP_ScratchSheet.Protect
        End If
        Err.Clear
        On Error GoTo 0
    'Exit after the suite completes
        Exit Sub

'-------------------------------------------------------------------------------
' ERROR HANDLER
'-------------------------------------------------------------------------------
SuiteFail:
    'Record the failure and clear the error
        TST_DP_RecordFail "Error preservation suite", _
            "Error " & VBA.CStr(Err.Number) & " - " & Err.Description
        Err.Clear
    'Restore sheet state regardless
        Resume SuiteExit

End Sub

'
'-------------------------------------------------------------------------------
'
'                            EXPECTED-ERROR HELPERS
'
'-------------------------------------------------------------------------------
'

Private Sub TST_DP_ExpectFailedAddressReport()

'
'-------------------------------------------------------------------------------
'                         EXPECT FAILED ADDRESS REPORT
'-------------------------------------------------------------------------------
' PURPOSE
'   Places a multi-cell array formula inside the target so those cells reject
'   the write, then asserts the result names exactly them
'
' WHY THIS EXISTS
'   Excel declines these writes silently through the object model. It raises
'   "You cannot change part of an array" only for an interactive edit. So the
'   engine refuses array cells before writing them, on both paths: the fast bulk
'   path is skipped for any target touching an array, and the per-cell writer
'   refuses each array cell individually
'
'   Without those refusals the write reports success having changed nothing,
'   which is what this expectation is really guarding
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Builds I5:I8 with an array formula in I6:I7, writes the range, and asserts
'   the counts, the failed addresses, the accounting invariant, that the array
'   survives and that I5 was written. The last two distinguish a correct refusal
'   from a write that silently did not happen
'
' ERROR POLICY
'   An unexpected error is recorded as a failure by FailedAddressFail. The array
'   formula is cleared on every path, including a failed assertion
'
' DEPENDENCIES
'   M_WriteBack_PopulateRange, TST_DP_ReleaseScratchArrayFormula
'   The scratch sheet and the TST_DP_Assert* helpers
'
' NOTES
'   This is the non-lock failure path. Protected locked cells are a separate
'   classification and are covered by TST_DP_ExpectPartialWriteReport
'
' Author: Daniele Penza
' Updated: 2026-12-04
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME     As String = "M_cDP_TestWriteBack.TST_DP_ExpectFailedAddressReport"  'Current procedure name

    Dim WriteResult     As DP_WriteResult   'Structured write-back result
    Dim TargetRange     As Excel.Range      'Partially writable target
    Dim ExpectedList    As String           'Expected failed address list
    Dim WriteValue      As Date             'Value passed to the write under test

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
    'Route failures to the expectation handler
        On Error GoTo FailedAddressFail

'-------------------------------------------------------------------------------
' BUILD A PARTIALLY WRITABLE TARGET
'-------------------------------------------------------------------------------
    'Use a target away from the ranges the rest of the suite writes
        Set TargetRange = gTST_DP_ScratchSheet.Range("I5:I8")
    'Clear any content left by an earlier run
        gTST_DP_ScratchSheet.Range("I5:I9").ClearContents
    'A cell belonging to a multi-cell array formula rejects a direct value write
        gTST_DP_ScratchSheet.Range("I6:I7").FormulaArray = "=ROW()"
    'Assert the setup actually took, so a silent setup failure cannot look like a
    'reporting defect in the result
        TST_DP_AssertTrue "Failed write setup creates an array formula", _
            gTST_DP_ScratchSheet.Range("I6").HasArray
    'Prepare a distinct write value
        WriteValue = VBA.DateSerial(2026, 12, 8)

'-------------------------------------------------------------------------------
' WRITE THROUGH THE PARTIAL TARGET
'-------------------------------------------------------------------------------
    'Call the range writer directly so the run stays free of modal messages
        M_WriteBack_PopulateRange TargetRange, DP_WriteAction_DatePicker, WriteValue, WriteResult

'-------------------------------------------------------------------------------
' ASSERT THE FAILED ADDRESSES
'-------------------------------------------------------------------------------
    'Build the worksheet-qualified list the write is expected to report
        ExpectedList = gTST_DP_ScratchSheet.Name & "!I6, " & _
            gTST_DP_ScratchSheet.Name & "!I7"
    'Assert the writable cells were written
        TST_DP_AssertEqualsLong "Failed write reports 2 written cells", _
            2, VBA.CLng(WriteResult.WrittenCount)
    'Assert the rejected cells were counted as failures rather than skips
        TST_DP_AssertEqualsLong "Failed write reports 2 failed cells", _
            2, VBA.CLng(WriteResult.FailedCount)
    'Assert the array cells were left intact rather than silently replaced
        TST_DP_AssertTrue "Failed write leaves the array formula intact", _
            gTST_DP_ScratchSheet.Range("I6").HasArray
    'Assert a non-lock failure is not misreported as a protected skip
        TST_DP_AssertEqualsLong "Failed write reports no locked skips", _
            0, VBA.CLng(WriteResult.LockedSkippedCount)
    'Assert the exact failed addresses are reported, not just a count
        TST_DP_AssertEqualsString "Failed write reports the exact failed addresses", _
            ExpectedList, WriteResult.FailedAddresses
    'Assert the failed result still satisfies the accounting invariant
        TST_DP_AssertWriteResultBalances "Failed write result balances", WriteResult
    'Assert the writable cells really received the value
        TST_DP_AssertCellDateEquals "Failed write writes I5", _
            VBA.DateSerial(2026, 12, 8), gTST_DP_ScratchSheet.Range("I5")

'-------------------------------------------------------------------------------
' EXIT PROCEDURE
'-------------------------------------------------------------------------------
    'Remove the array formula before leaving
        TST_DP_ReleaseScratchArrayFormula
    'Release object references
        Set TargetRange = Nothing
    'Exit after the expectation completes
        Exit Sub

'-------------------------------------------------------------------------------
' ERROR HANDLER
'-------------------------------------------------------------------------------
FailedAddressFail:
    'Remove the array formula even when the expectation failed
        TST_DP_ReleaseScratchArrayFormula
    'Release object references
        Set TargetRange = Nothing
    'Record the failure and clear the error
        TST_DP_RecordFail "Failed address reporting", _
            "Error " & VBA.CStr(Err.Number) & " - " & Err.Description
        Err.Clear

End Sub

Private Sub TST_DP_ReleaseScratchArrayFormula()

'
'-------------------------------------------------------------------------------
'                         RELEASE SCRATCH ARRAY FORMULA
'-------------------------------------------------------------------------------
' PURPOSE
'   Clears the array formula used by the failed-address expectation, so a failed
'   assertion cannot leave an unwritable block on the scratch sheet.
'
' WHY THIS EXISTS
'   TST_DP_ExpectFailedAddressReport puts an array formula on I6:I7 of the
'   scratch sheet so that part of its target rejects the write. It calls this
'   routine on both its clean exit and its failure path
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Clears the contents of I5:I9 on the scratch sheet when the scratch sheet
'   reference is set
'
' ERROR POLICY
'   Never raises. Cleanup errors are suppressed and cleared
'
' DEPENDENCIES
'   gTST_DP_ScratchSheet
'
' NOTES
'   I5:I9 covers the whole array range, which is the only way to remove an
'   array formula
'
' Author: Daniele Penza
' Updated: 2026-09-18
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' RELEASE ARRAY FORMULA
'-------------------------------------------------------------------------------
    'Never let cleanup raise into the caller
        On Error Resume Next
    'Exit when there is no scratch sheet to release
        If gTST_DP_ScratchSheet Is Nothing Then Exit Sub
    'Clearing the whole array range is the only way to remove an array formula
        gTST_DP_ScratchSheet.Range("I5:I9").ClearContents
    'Clear any suppressed cleanup error
        Err.Clear

End Sub

Private Sub TST_DP_AssertWriteResultBalances( _
    ByVal TestName As String, _
    ByRef Result As DP_WriteResult)
'
'-------------------------------------------------------------------------------
'                         ASSERT WRITE RESULT BALANCES
'-------------------------------------------------------------------------------
' PURPOSE
'   Asserts the accounting invariant every completed write result must satisfy:
'
'       AttemptedCount = WrittenCount + LockedSkippedCount
'                      + FormulaSkippedCount + FailedCount
'
' WHY THIS EXISTS
'   Every cell increments exactly one term, so the invariant holds by
'   construction rather than by arithmetic. A term that stops being incremented
'   exactly once shows up here.
'
' INPUTS
'   TestName
'     Name recorded for the assertion
'
'   Result
'     Completed write result to check
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Records a pass listing every term when the invariant holds, otherwise a
'   failure listing every term
'
' ERROR POLICY
'   No local handler. An error propagates to the calling suite
'
' DEPENDENCIES
'   DP_WriteResult
'   TST_DP_RecordPass
'   TST_DP_RecordFail
'
' NOTES
'   Result is ByRef because VBA cannot pass a user-defined type ByVal
'
' Author: Daniele Penza
' Updated: 2026-09-18
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' ASSERT THE INVARIANT
'-------------------------------------------------------------------------------
    'Record a pass when the invariant holds, otherwise a failure
        If Result.AttemptedCount = Result.WrittenCount + Result.LockedSkippedCount + _
            Result.FormulaSkippedCount + Result.FailedCount Then
            TST_DP_RecordPass TestName, _
                "Attempted=" & VBA.CStr(Result.AttemptedCount) & _
                "; Written=" & VBA.CStr(Result.WrittenCount) & _
                "; Locked=" & VBA.CStr(Result.LockedSkippedCount) & _
                "; Formula=" & VBA.CStr(Result.FormulaSkippedCount) & _
                "; Failed=" & VBA.CStr(Result.FailedCount)
        Else
            TST_DP_RecordFail TestName, _
                "Attempted=" & VBA.CStr(Result.AttemptedCount) & _
                " does not equal Written=" & VBA.CStr(Result.WrittenCount) & _
                " + Locked=" & VBA.CStr(Result.LockedSkippedCount) & _
                " + Formula=" & VBA.CStr(Result.FormulaSkippedCount) & _
                " + Failed=" & VBA.CStr(Result.FailedCount)
        End If

End Sub

Private Sub TST_DP_ExpectFormulaProtection()

'
'-------------------------------------------------------------------------------
'                           EXPECT FORMULA PROTECTION
'-------------------------------------------------------------------------------
' PURPOSE
'   Builds a target holding blanks, literals and formulas, then asserts that the
'   formulas survive a default write and are replaced only on explicit request
'
' WHY THIS EXISTS
'   Row 18 of the demo teaches that a date-returning formula is a valid picker
'   target. It stays one; what changes is that selecting a date no longer
'   deletes the formula behind it
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Writes K5:K8 with the default policy and asserts the formulas survive and
'   the literal is replaced, then writes again with OverwriteFormulas and
'   asserts the formulas are replaced
'
' ERROR POLICY
'   An unexpected error is recorded as a failure by FormulaProtectionFail, which
'   clears the target first
'
' DEPENDENCIES
'   M_WriteBack_PopulateRange
'   The scratch sheet and the TST_DP_Assert* helpers
'
' NOTES
'   The target is deliberately larger than one cell, so the bulk path would be
'   eligible if formula protection did not refuse it. A formula surviving here
'   therefore also proves the bulk gate, which is the half of this policy that
'   per-cell inspection alone cannot cover
'
' Author: Daniele Penza
' Updated: 2026-12-04
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME     As String = "M_cDP_TestWriteBack.TST_DP_ExpectFormulaProtection"    'Current procedure name

    Dim WriteResult     As DP_WriteResult   'Structured write-back result
    Dim EmptyResult     As DP_WriteResult   'Zeroed result used to reset WriteResult
    Dim TargetRange     As Excel.Range      'Mixed blank/literal/formula target

    Dim FPSavedErrNumber        As Long     'Captured original error number
    Dim FPSavedErrDescription   As String   'Captured original error description
    Dim FPSavedErrSource        As String   'Captured original error source
    Dim ExpectedList            As String   'Expected preserved address list
    Dim WriteValue              As Date     'Value passed to the write under test

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
    'Route failures to the expectation handler
        On Error GoTo FormulaProtectionFail

'-------------------------------------------------------------------------------
' BUILD A MIXED TARGET
'-------------------------------------------------------------------------------
    'Use a target away from the ranges the rest of the suite writes
        Set TargetRange = gTST_DP_ScratchSheet.Range("K5:K8")
    'Clear any content left by an earlier run
        TargetRange.ClearContents
    'K5 blank, K6 literal, K7 plain formula, K8 date-returning formula
        gTST_DP_ScratchSheet.Range("K6").Value = VBA.DateSerial(2020, 1, 1)
        gTST_DP_ScratchSheet.Range("K7").Formula = "=1+1"
        gTST_DP_ScratchSheet.Range("K8").Formula = "=TODAY()"
    'Assert the setup took, so a silent setup failure cannot look like protection
        TST_DP_AssertTrue "Formula setup creates a plain formula", _
            gTST_DP_ScratchSheet.Range("K7").HasFormula
        TST_DP_AssertTrue "Formula setup creates a date-returning formula", _
            gTST_DP_ScratchSheet.Range("K8").HasFormula
    'Prepare a distinct write value
        WriteValue = VBA.DateSerial(2027, 3, 9)

'-------------------------------------------------------------------------------
' WRITE WITH PROTECTION ACTIVE
'-------------------------------------------------------------------------------
    'Default policy preserves formulas
        M_WriteBack_PopulateRange TargetRange, DP_WriteAction_DatePicker, WriteValue, WriteResult

'-------------------------------------------------------------------------------
' ASSERT PROTECTION
'-------------------------------------------------------------------------------
    'Build the worksheet-qualified list the write is expected to report
        ExpectedList = gTST_DP_ScratchSheet.Name & "!K7, " & _
            gTST_DP_ScratchSheet.Name & "!K8"
    'Assert the blank and the literal were written
        TST_DP_AssertEqualsLong "Formula protection writes 2 cells", _
            2, VBA.CLng(WriteResult.WrittenCount)
    'Assert both formulas were preserved
        TST_DP_AssertEqualsLong "Formula protection preserves 2 formula cells", _
            2, VBA.CLng(WriteResult.FormulaSkippedCount)
    'Assert a preserved formula is not misreported as a failure
        TST_DP_AssertEqualsLong "Formula protection reports no failures", _
            0, VBA.CLng(WriteResult.FailedCount)
    'Assert the preserved cells are named, not just counted
        TST_DP_AssertEqualsString "Formula protection reports the preserved addresses", _
            ExpectedList, WriteResult.FormulaSkippedAddresses
    'Assert the shortfall description names them
        TST_DP_AssertTrue "Formula protection description names a preserved cell", _
            VBA.InStr(1, M_WriteBack_DescribeShortfall(WriteResult), "K7", vbTextCompare) > 0
    'Assert the result satisfies the extended accounting invariant
        TST_DP_AssertWriteResultBalances "Formula protection result balances", WriteResult

'-------------------------------------------------------------------------------
' ASSERT THE WORKSHEET ITSELF
'-------------------------------------------------------------------------------
    'Verify the formulas natively, not only through the result being tested
        TST_DP_AssertTrue "Plain formula survives the write", _
            gTST_DP_ScratchSheet.Range("K7").HasFormula
        TST_DP_AssertTrue "Date-returning formula survives the write", _
            gTST_DP_ScratchSheet.Range("K8").HasFormula
    'Verify the blank and the literal really were replaced
        TST_DP_AssertCellDateEquals "Formula protection writes the blank cell", _
            VBA.DateSerial(2027, 3, 9), gTST_DP_ScratchSheet.Range("K5")
        TST_DP_AssertCellDateEquals "Formula protection overwrites the literal", _
            VBA.DateSerial(2027, 3, 9), gTST_DP_ScratchSheet.Range("K6")

'-------------------------------------------------------------------------------
' WRITE WITH THE OVERRIDE
'-------------------------------------------------------------------------------
    'An explicit override replaces formulas
        WriteResult = EmptyResult
        WriteValue = VBA.DateSerial(2027, 4, 10)
        M_WriteBack_PopulateRange TargetRange, DP_WriteAction_DatePicker, WriteValue, _
            WriteResult, OverwriteFormulas:=True

'-------------------------------------------------------------------------------
' ASSERT THE OVERRIDE
'-------------------------------------------------------------------------------
    'Assert every cell was written once the caller opted in
        TST_DP_AssertEqualsLong "Override writes all 4 cells", _
            4, VBA.CLng(WriteResult.WrittenCount)
    'Assert nothing was preserved under the override
        TST_DP_AssertEqualsLong "Override preserves no formula cells", _
            0, VBA.CLng(WriteResult.FormulaSkippedCount)
    'Assert the override result satisfies the accounting invariant
        TST_DP_AssertWriteResultBalances "Override result balances", WriteResult
    'Verify the formulas really are gone
        TST_DP_AssertFalse "Override replaces the plain formula", _
            gTST_DP_ScratchSheet.Range("K7").HasFormula
        TST_DP_AssertFalse "Override replaces the date-returning formula", _
            gTST_DP_ScratchSheet.Range("K8").HasFormula

'-------------------------------------------------------------------------------
' EXIT PROCEDURE
'-------------------------------------------------------------------------------
    'Leave the scratch cells clear for later runs
        gTST_DP_ScratchSheet.Range("K5:K8").ClearContents
    'Release object references
        Set TargetRange = Nothing
    'Exit after the expectation completes
        Exit Sub

'-------------------------------------------------------------------------------
' ERROR HANDLER
'-------------------------------------------------------------------------------
FormulaProtectionFail:
    'Capture the original error before any cleanup runs. Every On Error statement
    'resets the Err object, and so does Err.Clear, so formatting the message after
    'cleanup reported "Error 0 - " and lost the cause. See #48
        FPSavedErrNumber = Err.Number
        FPSavedErrDescription = Err.Description
        FPSavedErrSource = Err.Source
    'Clear the target even when the expectation failed
        On Error Resume Next
        gTST_DP_ScratchSheet.Range("K5:K8").ClearContents
        Set TargetRange = Nothing
        Err.Clear
    'Record the failure from the captured values
        TST_DP_RecordFail "Formula protection", _
            "Error " & VBA.CStr(FPSavedErrNumber) & " - " & FPSavedErrDescription & _
            " | Source=" & FPSavedErrSource
        Err.Clear

End Sub

Private Sub TST_DP_ExpectPartialWriteReport()

'
'-------------------------------------------------------------------------------
'                          EXPECT PARTIAL WRITE REPORT
'-------------------------------------------------------------------------------
' PURPOSE
'   Protects the scratch sheet with one locked cell inside the target so the
'   write partially succeeds, then asserts the result names the cell it skipped
'
' WHY THIS EXISTS
'   A locked cell on a protected sheet is skipped, not failed, and the result
'   must say which cell it was
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Locks one cell of the target, protects the sheet, writes the target and
'   asserts the counts and the skipped address
'
' ERROR POLICY
'   An unexpected error is recorded as a failure by PartialWriteFail. The sheet
'   is unprotected on every path, including a failed assertion, so a protected
'   scratch sheet cannot leak into a later suite
'
' DEPENDENCIES
'   M_WriteBack_PopulateRange
'   The scratch sheet and the TST_DP_Assert* helpers
'
' NOTES
'   None
'
' Author: Daniele Penza
' Updated: 2026-12-04
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME     As String = "M_cDP_TestWriteBack.TST_DP_ExpectPartialWriteReport"   'Current procedure name

    Dim WriteResult     As DP_WriteResult   'Structured write-back result
    Dim TargetRange     As Excel.Range      'Partially writable target
    Dim WriteValue      As Date             'Value passed to the write under test

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
    'Route failures to the expectation handler
        On Error GoTo PartialWriteFail

'-------------------------------------------------------------------------------
' BUILD A PARTIALLY WRITABLE TARGET
'-------------------------------------------------------------------------------
    'Use a target away from the ranges the rest of the suite writes
        Set TargetRange = gTST_DP_ScratchSheet.Range("H5:H7")
    'Clear any value left by an earlier run
        TargetRange.ClearContents
    'Unlock the cells that must remain writable
        gTST_DP_ScratchSheet.Range("H5").Locked = False
        gTST_DP_ScratchSheet.Range("H7").Locked = False
    'Lock the cell the write must skip
        gTST_DP_ScratchSheet.Range("H6").Locked = True
    'Protect the sheet so the locked cell actually rejects the write
        gTST_DP_ScratchSheet.Protect
    'Prepare a distinct write value
        WriteValue = VBA.DateSerial(2026, 12, 1)

'-------------------------------------------------------------------------------
' WRITE THROUGH THE PARTIAL TARGET
'-------------------------------------------------------------------------------
    'Call the range writer directly so the run stays free of modal messages
        M_WriteBack_PopulateRange TargetRange, DP_WriteAction_DatePicker, WriteValue, WriteResult

'-------------------------------------------------------------------------------
' ASSERT THE PARTIAL RESULT
'-------------------------------------------------------------------------------
    'Assert the writable cells were written
        TST_DP_AssertEqualsLong "Partial write reports 2 written cells", _
            2, VBA.CLng(WriteResult.WrittenCount)
    'Assert the locked cell was counted as skipped
        TST_DP_AssertEqualsLong "Partial write reports 1 skipped locked cell", _
            1, VBA.CLng(WriteResult.LockedSkippedCount)
    'Assert the skipped cell is named, not just counted
        TST_DP_AssertEqualsString "Partial write reports the skipped address", _
            gTST_DP_ScratchSheet.Name & "!H6", WriteResult.LockedSkippedAddresses
    'Assert the shortfall description carries the same address
        TST_DP_AssertTrue "Partial write description names the skipped cell", _
            VBA.InStr(1, M_WriteBack_DescribeShortfall(WriteResult), "H6", vbTextCompare) > 0
    'Assert the partial result still satisfies the accounting invariant
        TST_DP_AssertWriteResultBalances "Partial write result balances", WriteResult
    'Assert the writable cells really received the value
        TST_DP_AssertCellDateEquals "Partial write writes H5", _
            VBA.DateSerial(2026, 12, 1), gTST_DP_ScratchSheet.Range("H5")
    'Assert the locked cell was left alone
        TST_DP_AssertTrue "Partial write leaves H6 blank", _
            VBA.LenB(VBA.CStr(gTST_DP_ScratchSheet.Range("H6").Value)) = 0

'-------------------------------------------------------------------------------
' EXIT PROCEDURE
'-------------------------------------------------------------------------------
    'Release the sheet before leaving
        TST_DP_ReleaseScratchProtection
    'Release object references
        Set TargetRange = Nothing
    'Exit after the expectation completes
        Exit Sub

'-------------------------------------------------------------------------------
' ERROR HANDLER
'-------------------------------------------------------------------------------
PartialWriteFail:
    'Release the sheet even when the expectation failed
        TST_DP_ReleaseScratchProtection
    'Release object references
        Set TargetRange = Nothing
    'Record the failure and clear the error
        TST_DP_RecordFail "Partial write reporting", _
            "Error " & VBA.CStr(Err.Number) & " - " & Err.Description
        Err.Clear

End Sub

Private Sub TST_DP_ReleaseScratchProtection()

'
'-------------------------------------------------------------------------------
'                          RELEASE SCRATCH PROTECTION
'-------------------------------------------------------------------------------
' PURPOSE
'   Unprotects the scratch sheet and restores the default locked state, so a
'   protection-based test cannot leave the sheet unusable for later suites.
'
' WHY THIS EXISTS
'   TST_DP_ExpectPartialWriteReport unlocks H5 and H7, locks H6 and protects
'   the scratch sheet. It calls this routine on both its clean exit and its
'   failure path
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Unprotects the scratch sheet when its contents are protected, then locks
'   H5:H7 again
'
' ERROR POLICY
'   Never raises. Cleanup errors are suppressed and cleared
'
' DEPENDENCIES
'   gTST_DP_ScratchSheet
'
' NOTES
'   None
'
' Author: Daniele Penza
' Updated: 2026-09-18
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' RELEASE PROTECTION
'-------------------------------------------------------------------------------
    'Never let cleanup raise into the caller
        On Error Resume Next
    'Exit when there is no scratch sheet to release
        If gTST_DP_ScratchSheet Is Nothing Then Exit Sub
    'Unprotect the scratch sheet when it is protected
        If gTST_DP_ScratchSheet.ProtectContents Then
            gTST_DP_ScratchSheet.Unprotect
        End If
    'Restore the default locked state on the cells the test unlocked
        gTST_DP_ScratchSheet.Range("H5:H7").Locked = True
    'Clear any suppressed cleanup error
        Err.Clear

End Sub

Private Sub TST_DP_ExpectError_InvalidWriteAction()

'
'-------------------------------------------------------------------------------
'                      EXPECT ERROR: INVALID WRITE ACTION
'-------------------------------------------------------------------------------
' PURPOSE
'   Asserts that the range writer rejects an unsupported write action
'
' WHY THIS EXISTS
'   An unknown action must raise rather than write nothing silently
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Calls M_WriteBack_PopulateRange with action 99 and records a pass when it
'   raises
'
' ERROR POLICY
'   The expected error is caught by ExpectedError and cleared
'
' DEPENDENCIES
'   M_WriteBack_PopulateRange
'
' NOTES
'   None
'
' Author: Daniele Penza
' Updated: 2026-12-04
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Dim IgnoredResult   As DP_WriteResult   'Required accumulator, not asserted

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
    'Route the expected error to its handler
        On Error GoTo ExpectedError

'-------------------------------------------------------------------------------
' INVOKE EXPECTED ERROR
'-------------------------------------------------------------------------------
    'Call with an unsupported write action value to trigger the expected error
        M_WriteBack_PopulateRange gTST_DP_ScratchSheet.Range("J2"), 99, VBA.Date, _
            IgnoredResult

'-------------------------------------------------------------------------------
' RECORD MISSING ERROR
'-------------------------------------------------------------------------------
    'Record the missing error and leave
        TST_DP_RecordFail "Unsupported write action raises", "No error was raised"
        Exit Sub

'-------------------------------------------------------------------------------
' EXPECTED ERROR
'-------------------------------------------------------------------------------
ExpectedError:
    'Record the expected error and clear it
        TST_DP_RecordPass "Unsupported write action raises", Err.Description
        Err.Clear

End Sub
