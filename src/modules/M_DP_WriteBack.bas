Attribute VB_Name = "M_DP_WriteBack"

Option Explicit
Option Private Module

'
'-------------------------------------------------------------------------------
' MODULE: M_DP_WriteBack
'-------------------------------------------------------------------------------
' PURPOSE
'   Writes a picked value to Excel: target resolution, table-column fill,
'   range population, outcome accounting and shortfall description
'
' WHY THIS EXISTS
'   The write engine was one responsibility of M_DP_Core. One module now
'   owns every write to worksheet cells and the DP_WriteResult it reports
'   (#58)
'
' INPUTS
'   None at module level
'
' RETURNS
'   Nothing at module level
'
' BEHAVIOR
'   Provides:
'     - DP_FillTableColumn_Impl, the supported table-column fill
'     - M_WriteBack_Apply, the write used by calendar selection, Today and
'       Now
'     - M_WriteBack_PopulateRange, the per-range population
'     - M_WriteBack_DescribeShortfall and M_WriteBack_ReportShortfall
'
' ERROR POLICY
'   Each procedure documents its own policy
'
' DEPENDENCIES
'   Excel object model
'   M_DatePicker (DP_WriteResult, DP_WriteAction)
'   M_DP_Shared (DP_MIN_YEAR, DP_MAX_YEAR)
'   M_DP_Captions (DP_MSGBOX_TITLE)
'
' NOTES
'   DP_WriteResult is the one structured outcome of a write-back. Later write
'   policies extend it rather than adding a parallel reporting mechanism
'
'   Option Private Module keeps every procedure out of other VBA projects
'   and out of the macro dialog. Procedures are Public only where another
'   module of the project calls them
'
' UPDATED
'   2026-12-04
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' PRIVATE CONSTANTS
'-------------------------------------------------------------------------------
    Private Const DP_WRITEBACK_ADDRESS_LIMIT        As Long = 25                          'Maximum structured addresses retained per outcome category and operation

'-------------------------------------------------------------------------------
' TEST FAULT INJECTION STATE
'-------------------------------------------------------------------------------
    'Armed target area ordinal for a forced write-back failure, zero when disarmed
    Private mDP_TestWriteFailArea           As Long
    'Cells to write inside that area before the forced failure fires
    Private mDP_TestWriteFailAfterCells     As Long
    'Target areas populated so far in the current write operation
    Private mDP_TestWriteAreaOrdinal        As Long


'
'-------------------------------------------------------------------------------
'
'                                  WRITE-BACK
'
'-------------------------------------------------------------------------------
'

Public Function DP_FillTableColumn_Impl( _
    ByVal ValueToWrite As Date, _
    Optional ByVal ConfirmFill As Boolean = True, _
    Optional ByVal OverwriteFormulas As Boolean = False) As DP_WriteResult
'
'-------------------------------------------------------------------------------
'                               FILL TABLE COLUMN
'-------------------------------------------------------------------------------
' PURPOSE
'   Implements the supported entry point M_DatePicker.DP_FillTableColumn
'
' WHY THIS EXISTS
'   The facade keeps the supported name and signature; the implementation
'   lives in this private module so internal code never calls the facade
'
' INPUTS
'   As documented on M_DatePicker.DP_FillTableColumn
'
' RETURNS
'   As documented on M_DatePicker.DP_FillTableColumn
'
' BEHAVIOR
'   As documented on M_DatePicker.DP_FillTableColumn
'
' ERROR POLICY
'   As documented on M_DatePicker.DP_FillTableColumn. PROC_NAME keeps the supported name, so the
'   error source a caller sees is unchanged
'
' DEPENDENCIES
'   M_WriteBack_TryResolveTableColumn
'   M_WriteBack_Apply
'   M_WriteBack_ReportShortfall
'   DP_MSGBOX_TITLE
'
' NOTES
'   Internal code calls this procedure, never the facade wrapper
'
' Author: Daniele Penza
' Updated: 2026-12-04
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME         As String = "DP_FillTableColumn"

    Dim FillResult      As DP_WriteResult   'Structured outcome of the fill
    Dim TargetColumn    As Range            'Resolved table data column
    Dim TableName       As String           'Owning table name
    Dim ColumnName      As String           'Resolved column name
    Dim CellCount       As Long             'Cells the fill would affect
    Dim PromptText      As String           'Confirmation prompt text
    Dim HandlerStep     As String           'Current handler step for diagnostics

    Dim SavedErrNumber          As Long     'Captured original error number
    Dim SavedErrSource          As String   'Captured original error source
    Dim SavedErrDescription     As String   'Captured original error description

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
    'Enable controlled error handling
        On Error GoTo ErrorHandler
    'Initialize diagnostic step
        HandlerStep = "Initialize"

'-------------------------------------------------------------------------------
' VALIDATE INPUT
'-------------------------------------------------------------------------------
    'Track the current handler step
        HandlerStep = "Validate value"
    'Reject a zero date, which the write engine also rejects
        If ValueToWrite = 0 Then
            Err.Raise vbObjectError + 530, PROC_NAME, "ValueToWrite cannot be zero"
        End If

'-------------------------------------------------------------------------------
' RESOLVE TABLE COLUMN
'-------------------------------------------------------------------------------
    'Track the current handler step
        HandlerStep = "Resolve table column"
    'Report and exit when the selection is not a table data cell
        If Not M_WriteBack_TryResolveTableColumn(TargetColumn, TableName, ColumnName) Then
            'Tell the user what is required, but only on the interactive path
            If ConfirmFill Then
                VBA.MsgBox _
                    "A table data cell is required." & VBA.vbCrLf & VBA.vbCrLf & _
                    "Select a cell in the Excel Table column you want to fill, " & _
                    "then try again.", _
                    vbExclamation, _
                    DP_MSGBOX_TITLE
            End If
            'Exit cleanly. This is a usage condition, not a failure
            GoTo CleanExit
        End If

'-------------------------------------------------------------------------------
' CONFIRM SCOPE
'-------------------------------------------------------------------------------
    'Track the current handler step
        HandlerStep = "Confirm fill scope"
    'Resolve how many cells the fill is expected to affect
        CellCount = VBA.CLng(TargetColumn.Cells.CountLarge)
    'Describe the resolved scope before writing it
        If ConfirmFill Then
            'Build the confirmation text from the resolved target
            PromptText = "Fill " & VBA.CStr(CellCount) & " cells in " & _
                TableName & "[" & ColumnName & "] with " & _
                VBA.Format$(ValueToWrite, "dd-mmm-yyyy") & "?"
            'Exit when the user declines the described scope
            If VBA.MsgBox(PromptText, vbQuestion Or vbYesNo, DP_MSGBOX_TITLE) <> vbYes Then
                GoTo CleanExit
            End If
        End If

'-------------------------------------------------------------------------------
' APPLY FILL
'-------------------------------------------------------------------------------
    'Track the current handler step
        HandlerStep = "Apply table column fill"
    'Write the value through the normal engine with table expansion enabled
        FillResult = M_WriteBack_Apply(DP_WriteAction_DatePicker, ValueToWrite, _
            NoTableGrow:=False, OverwriteFormulas:=OverwriteFormulas)
    'Publish the structured outcome
        DP_FillTableColumn_Impl = FillResult

'-------------------------------------------------------------------------------
' CHECK PREDICTED SCOPE
'-------------------------------------------------------------------------------
    'Track the current handler step
        HandlerStep = "Check predicted fill scope"
    'The prediction describes the scope, so it is checked against AttemptedCount
        If FillResult.AttemptedCount <> CellCount Then
            'Tell the user the described scope is not the scope that was written
            If ConfirmFill Then
                VBA.MsgBox _
                    "The fill scope changed after it was described." & _
                    VBA.vbCrLf & VBA.vbCrLf & _
                    "Described: " & VBA.CStr(CellCount) & " cells in " & _
                    TableName & "[" & ColumnName & "]" & VBA.vbCrLf & _
                    "Written to: " & VBA.CStr(FillResult.AttemptedCount) & " cells in " & _
                    FillResult.ResolvedTargetAddress, _
                    vbExclamation, _
                    DP_MSGBOX_TITLE
            End If
            'Record the inconsistency on every path, including the harness
            Debug.Print PROC_NAME & ": predicted " & VBA.CStr(CellCount) & _
                " cells but the engine targeted " & VBA.CStr(FillResult.AttemptedCount)
        End If

'-------------------------------------------------------------------------------
' REPORT PARTIAL WRITE
'-------------------------------------------------------------------------------
    'Track the current handler step
        HandlerStep = "Report partial fill"
    'A legitimate partial write is reported once, and only on the interactive path
        If ConfirmFill Then
            M_WriteBack_ReportShortfall FillResult
        End If

'-------------------------------------------------------------------------------
' EXIT PROCEDURE
'-------------------------------------------------------------------------------
CleanExit:
    'Release object references
        Set TargetColumn = Nothing
    'Exit the procedure
        Exit Function

'-------------------------------------------------------------------------------
' ERROR HANDLER
'-------------------------------------------------------------------------------
ErrorHandler:
    'Capture the original error before any other statement runs. At v1.2.0
    'cleanup cleared Err before the raise read it, and the caller was handed
    'error 0 with a blank cause: see #48
        SavedErrNumber = Err.Number
        SavedErrSource = PROC_NAME & " | Step=" & HandlerStep
        SavedErrDescription = "Table column fill failed: " & Err.Description
    'Release object references
        Set TargetColumn = Nothing
    'Raise the original error
        Err.Raise SavedErrNumber, SavedErrSource, SavedErrDescription

End Function

Public Function M_WriteBack_Apply( _
    ByVal iType As DP_WriteAction, _
    ByVal ValueToWrite As Date, _
    Optional ByVal NoTableGrow As Boolean = True, _
    Optional ByVal OverwriteFormulas As Boolean = False) As DP_WriteResult
'
'-------------------------------------------------------------------------------
'                               APPLY WRITE-BACK
'-------------------------------------------------------------------------------
' PURPOSE
'   Applies a DatePicker write-back action to the current Excel selection
'
' WHY THIS EXISTS
'   UI click handlers, footer actions, keyboard shortcuts, context-menu actions,
'   and public entry points need one shared routine that writes DatePicker values
'   to Excel while suppressing worksheet events safely
'
' INPUTS
'   iType
'     DatePicker write action to apply
'
'   ValueToWrite
'     The value written to every target cell. Calendar selection and Today
'     pass a date-only value; Now passes a date-time value
'
'   NoTableGrow
'     True to keep a single table-cell target as a single cell
'
'     False to allow single table-cell selections to expand to the full table
'     data column when applicable
'
'   OverwriteFormulas
'     False, the default, preserves a cell holding a formula and counts it in
'     FormulaSkippedCount. True replaces it
'
' RETURNS
'   DP_WriteResult describing the completed write-back
'
'     AttemptedCount, WrittenCount
'     LockedSkippedCount, LockedSkippedAddresses
'     FormulaSkippedCount, FormulaSkippedAddresses
'     FailedCount, FailedAddresses
'     ResolvedTargetAddress, ExpandedToTableColumn, TableName, ColumnName
'     AreasCount, EventsDisabledByCaller
'
' BEHAVIOR
'   Validates the requested write action
'   Validates that ValueToWrite is not the zero-date
'   Captures the current Excel event state
'   Disables events during write-back
'   Delegates target resolution and write-back to M_WriteBack_ResolveAndApplyTarget
'   Restores the previous Excel event state before exiting
'
' ERROR POLICY
'   Restores Application.EnableEvents when the previous state was captured
'
'   Re-raises the original write-back error after cleanup
'
'   Raises a cleanup error only when event restoration fails and no original
'   write-back error exists
'
'   A raised error means nothing was written. A returned result with
'   WrittenCount below AttemptedCount means a partial write
'
' DEPENDENCIES
'   M_WriteBack_ResolveAndApplyTarget
'   Application.EnableEvents
'
' NOTES
'   ValueToWrite is a Date, not a Variant. A Date cannot be Null, Empty, or an
'   Excel error value, so this routine treats zero-date as the missing-value
'   sentinel
'
'   The value is passed explicitly rather than read from module state, so no
'   caller has to stage, restore or roll back a shared value (#58)
'
'   This routine intentionally does not change calculation mode
'
'   This routine intentionally does not change screen updating
'
'   Unsupported write actions are rejected explicitly instead of silently doing
'   nothing
'
'   This is a Function so callers can inspect the outcome, but bare-call syntax
'   still compiles. A caller that ignores the result behaves exactly as before
'
'   A ByRef output was rejected: VBA does not permit a user-defined type as an
'   Optional parameter, so the argument would have to be required and every
'   existing caller would need editing
'
'   This routine displays nothing. Programmatic callers must be able to consume
'   the result without being taken through modal UI, so any interactive summary
'   belongs to the entry point above, which calls M_WriteBack_ReportShortfall
'   once for the whole operation
'
'   The returned result satisfies:
'     AttemptedCount = WrittenCount + LockedSkippedCount
'                    + FormulaSkippedCount + FailedCount
'
' Author: Daniele Penza
' Updated: 2026-12-04
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME             As String = "M_WriteBack_Apply" 'Current procedure name

    Dim Result                  As DP_WriteResult   'Structured write-back outcome

    Dim PreviousEvents          As Boolean      'Prior Application.EnableEvents state
    Dim EventsStateCaptured     As Boolean      'True when PreviousEvents is available

    Dim SavedErrNumber          As Long         'Captured original error number
    Dim SavedErrSource          As String       'Captured original error source
    Dim SavedErrDescription     As String       'Captured original error description

    Dim CleanupErrNumber        As Long         'Captured cleanup error number
    Dim CleanupErrDescription   As String       'Captured cleanup error description

    Dim HandlerStep             As String       'Current handler step for diagnostics

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
    'Enable controlled error handling
        On Error GoTo ErrorHandler
    'Initialize diagnostic step
        HandlerStep = "Initialize"

'-------------------------------------------------------------------------------
' VALIDATE WRITE ACTION
'-------------------------------------------------------------------------------
    'Track the current handler step
        HandlerStep = "Validate write action"
    'Validate the requested write action
        Select Case iType
            Case DP_WriteAction_DatePicker
            'Supported DatePicker write action
            Case Else
                'Reject unsupported write actions
                Err.Raise vbObjectError + 513, PROC_NAME, _
                    "Unsupported DatePicker write action: " & VBA.CStr(VBA.CLng(iType))
        End Select

'-------------------------------------------------------------------------------
' VALIDATE PREPARED WRITE VALUE
'-------------------------------------------------------------------------------
    'Track the current handler step
        HandlerStep = "Validate prepared write value"
    'Reject the zero-date sentinel because ValueToWrite is a Date, not a Variant
        If ValueToWrite = 0 Then
            Err.Raise vbObjectError + 514, PROC_NAME, _
                "DatePicker write value has not been initialized."
        End If

'-------------------------------------------------------------------------------
' CAPTURE EXCEL EVENT STATE
'-------------------------------------------------------------------------------
    'Track the current handler step
        HandlerStep = "Capture Excel event state"
    'Capture the current Excel events state
        PreviousEvents = Excel.Application.EnableEvents
    'Mark the Excel event state as captured
        EventsStateCaptured = True

'-------------------------------------------------------------------------------
' SUPPRESS EVENTS
'-------------------------------------------------------------------------------
    'Track the current handler step
        HandlerStep = "Suppress Excel events"
    'Disable events only when they are currently enabled
        If PreviousEvents Then
            Excel.Application.EnableEvents = False
        End If

'-------------------------------------------------------------------------------
' DISPATCH WRITE-BACK
'-------------------------------------------------------------------------------
    'Track the current handler step
        HandlerStep = "Resolve and apply write-back target"
    'Apply the requested action to the current selection
        M_WriteBack_ResolveAndApplyTarget iType, ValueToWrite, NoTableGrow, _
            OverwriteFormulas, Result
    'Record the caller's event state in the same result
        Result.EventsDisabledByCaller = Not PreviousEvents
    'Publish the structured outcome
        M_WriteBack_Apply = Result

'-------------------------------------------------------------------------------
' LOG PARTIAL WRITE
'-------------------------------------------------------------------------------
    'Track the current handler step
        HandlerStep = "Log partial write"
    'Record a partial write for the developer without interrupting the caller
        If Result.WrittenCount < Result.AttemptedCount Or Result.TechnicalFailureOccurred Then
            Debug.Print PROC_NAME & ": wrote " & VBA.CStr(Result.WrittenCount) & _
                " of " & VBA.CStr(Result.AttemptedCount) & " cells - " & _
                M_WriteBack_DescribeShortfall(Result)
        End If

'-------------------------------------------------------------------------------
' EXIT PROCEDURE
'-------------------------------------------------------------------------------
CleanExit:
    'Protect cleanup from masking the original error
        On Error Resume Next
    'Restore the previous Excel event state when it was captured
        If EventsStateCaptured Then
            Excel.Application.EnableEvents = PreviousEvents
        End If
    'Capture cleanup failure
        If Err.Number <> 0 Then
            CleanupErrNumber = Err.Number
            CleanupErrDescription = Err.Description
            Err.Clear
        End If
    'Restore normal error handling
        On Error GoTo 0
    'Re-raise the original write-back error when needed
        If SavedErrNumber <> 0 Then
            'Append cleanup diagnostics when cleanup also failed
            If CleanupErrNumber <> 0 Then
                SavedErrDescription = SavedErrDescription & _
                    " Cleanup also failed while restoring Application.EnableEvents: " & _
                    CleanupErrDescription
            End If
            'Raise the original error after best-effort cleanup
            Err.Raise SavedErrNumber, SavedErrSource, SavedErrDescription
        End If
    'Raise cleanup failure when there was no original write-back error
        If CleanupErrNumber <> 0 Then
            Err.Raise CleanupErrNumber, PROC_NAME, _
                "DatePicker write-back cleanup failed while restoring Application.EnableEvents: " & _
                CleanupErrDescription
        End If
    'Exit the procedure
        Exit Function

'-------------------------------------------------------------------------------
' ERROR HANDLER
'-------------------------------------------------------------------------------
ErrorHandler:
    'Capture the original error number
        SavedErrNumber = Err.Number
    'Capture the original error source
        SavedErrSource = PROC_NAME & " | Step=" & HandlerStep
    'Capture the original error description
        SavedErrDescription = "DatePicker write-back failed: " & Err.Description
    'Resume through cleanup
        Resume CleanExit

End Function

Private Sub M_WriteBack_AppendAddress( _
    ByRef AddressList As String, _
    ByVal RecordedCount As Double, _
    ByVal AddressText As String)
'
'-------------------------------------------------------------------------------
'                             APPEND RESULT ADDRESS
'-------------------------------------------------------------------------------
' PURPOSE
'   Appends one real worksheet-qualified address to a structured write-result
'   address list while enforcing the operation-level reporting budget
'
' WHY THIS EXISTS
'   A partial write has to identify cells that were not written, but an operation
'   over a long or discontiguous target must not build unbounded diagnostic text
'
' INPUTS
'   AddressList
'     Structured address list, modified in place
'
'   RecordedCount
'     Operation-level classified count for this category, including this item
'
'   AddressText
'     Worksheet-qualified address to append
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Retains at most DP_WRITEBACK_ADDRESS_LIMIT addresses for one outcome category
'   across the complete write operation. A new area does not reset that budget.
'   Structured fields contain addresses only: no ellipsis or human truncation
'   sentinel is ever appended
'
' ERROR POLICY
'   Best-effort. Never raises, because it runs inside the per-cell write loop
'
' DEPENDENCIES
'   DP_WRITEBACK_ADDRESS_LIMIT
'
' NOTES
'   The caller supplies worksheet-qualified addresses in SheetName!A1 form.
'   Non-address diagnostics such as "(no cell)" are deliberately excluded from
'   structured address fields. Exact category totals remain uncapped elsewhere;
'   M_WriteBack_DescribeShortfall reports the exact omitted count to humans
'
' Author: Daniele Penza
' Updated: 2026-09-17
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
    'Never let diagnostics break a write
        On Error Resume Next

'-------------------------------------------------------------------------------
' ENFORCE OPERATION-LEVEL ADDRESS BUDGET
'-------------------------------------------------------------------------------
    'Once this category has consumed its operation-level budget, retain only the
    'exact classification count and leave the structured address list unchanged
        If RecordedCount > DP_WRITEBACK_ADDRESS_LIMIT Then Exit Sub

'-------------------------------------------------------------------------------
' REQUIRE A STRUCTURED WORKSHEET ADDRESS
'-------------------------------------------------------------------------------
    'Structured address fields must contain only worksheet-qualified addresses
        If VBA.InStr(1, AddressText, "!", vbBinaryCompare) <= 1 Then Exit Sub

'-------------------------------------------------------------------------------
' APPEND ADDRESS
'-------------------------------------------------------------------------------
    'Start the list or extend it with the real address only
        If VBA.LenB(AddressList) = 0 Then
            AddressList = AddressText
        Else
            AddressList = AddressList & ", " & AddressText
        End If

End Sub

Private Function M_WriteBack_CountRetainedAddresses( _
    ByVal AddressList As String) As Double
'
'-------------------------------------------------------------------------------
'                        COUNT RETAINED WRITE ADDRESSES
'-------------------------------------------------------------------------------
' PURPOSE
'   Counts the structured worksheet addresses actually retained in one result
'   field so human omission reporting can be derived from observed output
'
' WHY THIS EXISTS
'   Address fields keep at most DP_WRITEBACK_ADDRESS_LIMIT entries, so the
'   shortfall description needs the number actually kept to report how many
'   classified cells were left out of the list
'
' INPUTS
'   AddressList
'     Comma-space-delimited structured address field built by AppendAddress
'
' RETURNS
'   Number of retained address entries; zero for a blank or unreadable list
'
' BEHAVIOR
'   Returns zero for a blank list. Otherwise splits the list on the comma-space
'   separator and returns the number of entries
'
' ERROR POLICY
'   Best-effort. Returns zero on an unexpected parsing failure
'
' DEPENDENCIES
'   M_WriteBack_AppendAddress (format of the list)
'
' NOTES
'   This counts the representation emitted by M_WriteBack_AppendAddress. It does
'   not consult the classification total or the cap, so omitted count remains
'   exactly: classified count minus addresses actually retained
'
' Author: Daniele Penza
' Updated: 2026-09-17
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Dim AddressParts            As Variant       'Entries split from the list

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
    'Return zero on an unexpected parsing failure
        On Error GoTo SafeExit

'-------------------------------------------------------------------------------
' COUNT RETAINED ADDRESSES
'-------------------------------------------------------------------------------
    'Return zero for a blank list
        If VBA.LenB(VBA.Trim$(AddressList)) = 0 Then Exit Function
    'Split the list on the separator written by M_WriteBack_AppendAddress
        AddressParts = VBA.Split(AddressList, ", ")
    'Count the retained entries
        M_WriteBack_CountRetainedAddresses = _
            UBound(AddressParts) - LBound(AddressParts) + 1

'-------------------------------------------------------------------------------
' EXIT PROCEDURE
'-------------------------------------------------------------------------------
SafeExit:
    'Clear any suppressed parsing error
        Err.Clear

End Function

Public Sub M_WriteBack_Test_SetFaultInjection( _
    ByVal FailInAreaOrdinal As Long, _
    Optional ByVal FailAfterWrittenCellsInArea As Long = 0)
'
'-------------------------------------------------------------------------------
'                        ARM WRITE-BACK FAULT INJECTION
'-------------------------------------------------------------------------------
' PURPOSE
'   Arms a single forced technical failure inside the next write-back operation
'
' WHY THIS EXISTS
'   #21 promises that partial mutation is never reported as an exception carrying
'   no result. That promise is only meaningful on the unexpected-technical-error
'   path, and that path cannot be produced on demand: M_WriteBack_TryWriteCell
'   classifies every per-cell failure it can observe and raises nothing, so a
'   genuine technical error inside the area loop is exactly the case a test has
'   no way to arrange
'
'   Classified cell failures such as an array-formula refusal are already covered
'   by the MultiAreaWriteResult suite. They become FailedCount and are a
'   different path from this one
'
'   The regression module is a separate VBA module and cannot assign private
'   state in M_DP_Core, so the setter has to be technically Public
'
' INPUTS
'   FailInAreaOrdinal
'     1-based target area to fail in, counted within one write operation.
'     Zero disarms
'
'   FailAfterWrittenCellsInArea
'     Cells to write inside that area before failing. Zero fails on entering the
'     area, before any of its cells are mutated
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Stores the requested failure point for the next write operation only
'
' ERROR POLICY
'   Does not raise
'
' DEPENDENCIES
'   None
'
' NOTES
'   THIS IS INTERNAL TEST INFRASTRUCTURE. It is not supported DatePicker API,
'   is classified internal under #25, and must not appear in the README public
'   API table
'
'   Injection is one-shot. The fault disarms itself as it fires, so an armed
'   test cannot leak into a later real write. A test that arms a fault it never
'   reaches must disarm it explicitly in cleanup
'
'   The required first argument keeps this out of the Alt+F8 macro list
'
'   The forced error is raised through the ordinary Err.Raise path inside
'   M_WriteBack_PopulateRange, so it exercises the real handler rather than a
'   test-only branch of it
'
'   No state is persisted. Nothing is written to the registry, a workbook, or
'   any Excel object
'
' Author: Daniele Penza
' Updated: 2026-08-25
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' ARM INJECTION
'-------------------------------------------------------------------------------
    'Arm the requested target area for the next write operation only
        mDP_TestWriteFailArea = FailInAreaOrdinal
    'Arm how far into that area the failure fires
        mDP_TestWriteFailAfterCells = FailAfterWrittenCellsInArea
    'Reset the per-operation area counter so arming is independent of history
        mDP_TestWriteAreaOrdinal = 0

End Sub

Private Function M_WriteBack_TestFaultShouldFire( _
    ByVal AreaOrdinal As Long, _
    ByVal WrittenInArea As Double) As Boolean
'
'-------------------------------------------------------------------------------
'                        RESOLVE ARMED WRITE-BACK FAULT
'-------------------------------------------------------------------------------
' PURPOSE
'   Reports whether an armed write-back fault fires at this point
'
' WHY THIS EXISTS
'   The decision is consulted from two places inside one area, and both have to
'   agree about one-shot consumption
'
' INPUTS
'   AreaOrdinal
'     1-based ordinal of the area currently being populated
'
'   WrittenInArea
'     Cells written inside that area so far
'
' RETURNS
'   True when the caller must raise the forced technical failure
'
' BEHAVIOR
'   Fires at most once, and disarms itself as it fires
'
' ERROR POLICY
'   Does not raise
'
' DEPENDENCIES
'   None
'
' NOTES
'   Disarmed state is the normal state. Production never arms this
'
' Author: Daniele Penza
' Updated: 2026-08-25
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' RESOLVE
'-------------------------------------------------------------------------------
    'Set safe default result
        M_WriteBack_TestFaultShouldFire = False
    'Exit when no fault is armed
        If mDP_TestWriteFailArea <= 0 Then Exit Function
    'Exit when this is not the armed area
        If AreaOrdinal <> mDP_TestWriteFailArea Then Exit Function
    'Exit until the armed number of cells has been written inside that area
        If WrittenInArea < mDP_TestWriteFailAfterCells Then Exit Function

'-------------------------------------------------------------------------------
' CONSUME
'-------------------------------------------------------------------------------
    'Disarm before reporting, so the fault fires exactly once
        mDP_TestWriteFailArea = 0
        mDP_TestWriteFailAfterCells = 0
    'Report that the caller must raise
        M_WriteBack_TestFaultShouldFire = True

End Function

Private Function M_WriteBack_HasCellOutcomes( _
    ByRef Result As DP_WriteResult) As Boolean
'
'-------------------------------------------------------------------------------
'                  REPORT WHETHER A RESULT HOLDS CELL OUTCOMES
'-------------------------------------------------------------------------------
' PURPOSE
'   Reports whether a write result records anything that actually happened to a
'   cell
'
' WHY THIS EXISTS
'   Deciding what an unexpected technical failure means turns on one question:
'   is there anything to lose? That is answered by the per-cell outcomes, not by
'   AttemptedCount
'
'   AttemptedCount is the size of the target. It is recorded before the first cell
'   is touched, so treating it as evidence would classify a validation failure
'   that did nothing as a failure worth protecting, and would silently swallow the
'   programming errors this engine is supposed to raise loudly
'
' INPUTS
'   Result
'     Write result to inspect. Either an area result or an operation result
'
' RETURNS
'   True when at least one cell was written, skipped or failed
'
' BEHAVIOR
'   Pure. Reads four counters and returns
'
' ERROR POLICY
'   Does not raise
'
' DEPENDENCIES
'   None
'
' NOTES
'   A written cell means the workbook was mutated. A skipped or failed cell means
'   an observation was made that the caller asked for. Both are facts #21 promises
'   not to discard
'
' Author: Daniele Penza
' Updated: 2026-08-25
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' RESOLVE
'-------------------------------------------------------------------------------
    'Report whether any cell produced an outcome
        M_WriteBack_HasCellOutcomes = _
            (Result.WrittenCount > 0) Or _
            (Result.LockedSkippedCount > 0) Or _
            (Result.FormulaSkippedCount > 0) Or _
            (Result.FailedCount > 0)

End Function

Public Sub M_WriteBack_ReportShortfall( _
    ByRef Result As DP_WriteResult)
'
'-------------------------------------------------------------------------------
'                            REPORT WRITE SHORTFALL
'-------------------------------------------------------------------------------
' PURPOSE
'   Shows one consolidated message describing the cells a write-back did not
'   write
'
' WHY THIS EXISTS
'   The write engine collects facts and returns them. Deciding whether a human is
'   told about a partial write belongs to the entry point the human invoked
'
'   Reporting from inside the engine produced one dialog per target area, and
'   forced every programmatic caller through modal UI
'
' INPUTS
'   Result
'     Completed DP_WriteResult to report
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Shows nothing when every attempted cell was written
'
'   Otherwise shows one message naming the counts and the addresses behind them
'
' ERROR POLICY
'   Best-effort. Never raises, because a reporting failure must not turn a
'   successful partial write into an error
'
' DEPENDENCIES
'   M_WriteBack_DescribeShortfall
'   DP_MSGBOX_TITLE
'
' NOTES
'   Interactive entry points call this once, after the whole operation. A
'   programmatic caller inspects the result and never calls it
'
' Author: Daniele Penza
' Updated: 2026-08-22
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
    'Never let reporting break a completed write
        On Error Resume Next

'-------------------------------------------------------------------------------
' SKIP A COMPLETE WRITE
'-------------------------------------------------------------------------------
    'Say nothing when every attempted cell was written
    '
    'A technical failure is always reported, even when the cells that were
    'attempted all succeeded. The areas the operation never reached are not in
    'AttemptedCount, so the counts alone can look complete while the operation
    'actually stopped early
        If Result.WrittenCount >= Result.AttemptedCount Then
            If Not Result.TechnicalFailureOccurred Then Exit Sub
        End If

'-------------------------------------------------------------------------------
' REPORT THE SHORTFALL
'-------------------------------------------------------------------------------
    'Describe the whole operation in one message
        MsgBox _
            "Wrote " & VBA.CStr(Result.WrittenCount) & " of " & _
            VBA.CStr(Result.AttemptedCount) & " cells in " & _
            Result.ResolvedTargetAddress & "." & VBA.vbCrLf & VBA.vbCrLf & _
            M_WriteBack_DescribeShortfall(Result), _
            vbInformation Or vbOKOnly, _
            DP_MSGBOX_TITLE
    'Clear any suppressed reporting error
        Err.Clear

End Sub

Public Function M_WriteBack_DescribeShortfall( _
    ByRef Result As DP_WriteResult) As String
'
'-------------------------------------------------------------------------------
'                           DESCRIBE WRITE SHORTFALL
'-------------------------------------------------------------------------------
' PURPOSE
'   Builds one human-readable description of the cells a write-back did not write
'
' WHY THIS EXISTS
'   Structured result fields stay machine-readable and bounded. Human reporting
'   adds the exact number of classified cells whose addresses were omitted by the
'   operation-level cap without embedding a sentinel in the structured fields
'
' INPUTS
'   Result
'     Completed DP_WriteResult to describe
'
' RETURNS
'   Description of skipped and failed cells; empty when there is no shortfall
'
' BEHAVIOR
'   Describes protected locked cells, preserved formulas and failures using the
'   exact uncapped category totals plus the retained structured addresses. When a
'   category exceeds DP_WRITEBACK_ADDRESS_LIMIT, reports the exact excess count
'   as human text derived from total minus the addresses actually retained
'
' ERROR POLICY
'   Best-effort. Never raises, because it is called while reporting an outcome
'
' DEPENDENCIES
'   DP_WRITEBACK_ADDRESS_LIMIT
'
' NOTES
'   Structured address fields contain only worksheet-qualified addresses. Human
'   omission text is derived here and is never stored back into DP_WriteResult
'
' Author: Daniele Penza
' Updated: 2026-09-17
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME     As String = "M_DP_WriteBack.M_WriteBack_DescribeShortfall"

    Dim Description     As String       'Accumulated description
    Dim OmittedCount    As Double       'Exact category count omitted by the cap

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
    'Never let reporting break a caller
        On Error Resume Next
    'Set safe default result
        M_WriteBack_DescribeShortfall = VBA.vbNullString

'-------------------------------------------------------------------------------
' DESCRIBE PROTECTED LOCKED CELLS
'-------------------------------------------------------------------------------
    'Describe the protected locked cells that were skipped
        If Result.LockedSkippedCount > 0 Then
            Description = VBA.CStr(Result.LockedSkippedCount) & " protected locked: " & _
                Result.LockedSkippedAddresses
            OmittedCount = Result.LockedSkippedCount - _
                M_WriteBack_CountRetainedAddresses(Result.LockedSkippedAddresses)
            If OmittedCount > 0 Then
                Description = Description & " (" & VBA.CStr(OmittedCount) & _
          " additional classified cells omitted from address list)"
            End If
        End If

'-------------------------------------------------------------------------------
' DESCRIBE PRESERVED FORMULA CELLS
'-------------------------------------------------------------------------------
    'Describe the formula cells policy left in place
        If Result.FormulaSkippedCount > 0 Then
            If VBA.LenB(Description) > 0 Then Description = Description & VBA.vbCrLf
            Description = Description & VBA.CStr(Result.FormulaSkippedCount) & _
                " formula cells preserved: " & Result.FormulaSkippedAddresses
            OmittedCount = Result.FormulaSkippedCount - _
                M_WriteBack_CountRetainedAddresses(Result.FormulaSkippedAddresses)
            If OmittedCount > 0 Then
                Description = Description & " (" & VBA.CStr(OmittedCount) & _
          " additional classified cells omitted from address list)"
            End If
        End If

'-------------------------------------------------------------------------------
' DESCRIBE SUPPRESSED FAILURES
'-------------------------------------------------------------------------------
    'Describe the cells that failed for another reason
        If Result.FailedCount > 0 Then
            If VBA.LenB(Description) > 0 Then Description = Description & VBA.vbCrLf
            Description = Description & VBA.CStr(Result.FailedCount) & " failed: " & _
                Result.FailedAddresses
            OmittedCount = Result.FailedCount - _
                M_WriteBack_CountRetainedAddresses(Result.FailedAddresses)
            If OmittedCount > 0 Then
                Description = Description & " (" & VBA.CStr(OmittedCount) & _
          " additional classified cells omitted from address list)"
            End If
        End If

'-------------------------------------------------------------------------------
' DESCRIBE AN UNEXPECTED TECHNICAL FAILURE
'-------------------------------------------------------------------------------
    'Describe an unexpected error that stopped the operation. Cells the operation
    'never reached are absent from every classified count above
        If Result.TechnicalFailureOccurred Then
            If VBA.LenB(Description) > 0 Then Description = Description & VBA.vbCrLf
            Description = Description & _
                "The operation stopped early after an unexpected error at step """ & _
                Result.TechnicalFailureStep & """. Any remaining cells were not attempted."
        End If

'-------------------------------------------------------------------------------
' RETURN DESCRIPTION
'-------------------------------------------------------------------------------
    'Return the accumulated description
        M_WriteBack_DescribeShortfall = Description

End Function

Private Function M_WriteBack_TryResolveTableColumn( _
    ByRef TargetColumn As Range, _
    ByRef TableName As String, _
    ByRef ColumnName As String) As Boolean
'
'-------------------------------------------------------------------------------
'                       TRY RESOLVE SELECTED TABLE COLUMN
'-------------------------------------------------------------------------------
' PURPOSE
'   Resolves the table data column owning the current selection, reporting
'   whether one was found rather than raising when none was
'
' WHY THIS EXISTS
'   A selection outside a table is an ordinary usage condition, not a failure.
'   DP_FillTableColumn needs to tell the user that plainly, and a raised runtime
'   error is the wrong instrument for it
'
'   Separating the expected negative from a genuine fault also keeps the two
'   distinguishable when the structured write result is added
'
' INPUTS
'   TargetColumn
'     Receives the resolved ListColumn data body range
'
'   TableName
'     Receives the owning ListObject name
'
'   ColumnName
'     Receives the resolved column name
'
' RETURNS
'   True when the selection is a single cell inside a table data body
'   False when it is a valid Range but not a table data cell
'
' BEHAVIOR
'   Requires a single-cell selection inside ListObject.DataBodyRange. A header
'   cell, a totals row cell, a multi-cell selection, or a cell outside any table
'   all return False
'
' ERROR POLICY
'   Raises only on genuinely abnormal conditions such as an unavailable or
'   non-Range selection. An ordinary non-table selection returns False
'
' DEPENDENCIES
'   Application.Selection
'   Excel.ListObject
'
' NOTES
'   A header cell is deliberately rejected. The command fills a
'   ListColumn.DataBodyRange, so the anchor must itself be inside that range
'
'   This mirrors the expansion rule used by M_WriteBack_ResolveTarget, which
'   also intersects against DataBodyRange rather than the whole table
'
' Author: Daniele Penza
' Updated: 2026-08-22
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME         As String = "M_WriteBack_TryResolveTableColumn"

    Dim SelectedObject      As Object           'Current Excel selection object
    Dim Anchor              As Range            'Single selected cell
    Dim TargetTable         As ListObject       'Worksheet table being inspected
    Dim ColumnIndex         As Long             'Resolved table column index
    Dim HandlerStep         As String           'Current handler step for diagnostics

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
    'Enable controlled error handling
        On Error GoTo ErrorHandler
    'Initialize diagnostic step
        HandlerStep = "Initialize"
    'Return the negative result unless a table column is resolved
        M_WriteBack_TryResolveTableColumn = False
        Set TargetColumn = Nothing
        TableName = VBA.vbNullString
        ColumnName = VBA.vbNullString

'-------------------------------------------------------------------------------
' RESOLVE CURRENT SELECTION
'-------------------------------------------------------------------------------
    'Track the current handler step
        HandlerStep = "Resolve current Excel selection"
    'Suppress selection access errors temporarily
        On Error Resume Next
    'Capture the current Excel selection object
        Set SelectedObject = Application.Selection
    'Clear any suppressed selection access error
        Err.Clear
    'Restore controlled error handling
        On Error GoTo ErrorHandler

    'Reject missing selection objects
        If SelectedObject Is Nothing Then
            Err.Raise vbObjectError + 514, PROC_NAME, "Current Excel selection is not available"
        End If
    'Reject non-range selections
        If VBA.TypeName(SelectedObject) <> "Range" Then
            Err.Raise vbObjectError + 515, PROC_NAME, _
                "Current Excel selection must be a Range. Current selection type is '" & _
                VBA.TypeName(SelectedObject) & "'"
        End If
    'Use the selection as the candidate anchor
        Set Anchor = SelectedObject

'-------------------------------------------------------------------------------
' REQUIRE A SINGLE ANCHOR CELL
'-------------------------------------------------------------------------------
    'Track the current handler step
        HandlerStep = "Validate anchor cell"
    'Return the negative result for a multi-cell selection
        If Anchor.Cells.CountLarge <> 1 Then Exit Function

'-------------------------------------------------------------------------------
' RESOLVE OWNING TABLE COLUMN
'-------------------------------------------------------------------------------
    'Track the current handler step
        HandlerStep = "Resolve owning table column"
    'Loop through worksheet tables
        For Each TargetTable In Anchor.Worksheet.ListObjects
            'Consider only tables that have a data body
            If Not TargetTable.DataBodyRange Is Nothing Then
                'Consider only an anchor inside the table data body
                If Not Application.Intersect(Anchor, TargetTable.DataBodyRange) Is Nothing Then
                    'Resolve the anchored table column index
                    ColumnIndex = Anchor.Column - TargetTable.DataBodyRange.Column + 1
                    'Return the resolved column when the index is valid
                    If ColumnIndex >= 1 Then
                        If ColumnIndex <= TargetTable.ListColumns.Count Then
                            Set TargetColumn = TargetTable.ListColumns(ColumnIndex).DataBodyRange
                            TableName = TargetTable.Name
                            ColumnName = TargetTable.ListColumns(ColumnIndex).Name
                            M_WriteBack_TryResolveTableColumn = True
                        End If
                    End If
                    'Stop after resolving the owning table
                    Exit For
                End If
            End If
        Next TargetTable

'-------------------------------------------------------------------------------
' EXIT PROCEDURE
'-------------------------------------------------------------------------------
CleanExit:
    'Release object references
        Set TargetTable = Nothing
        Set Anchor = Nothing
        Set SelectedObject = Nothing
    'Exit the function
        Exit Function

'-------------------------------------------------------------------------------
' ERROR HANDLER
'-------------------------------------------------------------------------------
ErrorHandler:
    'Raise a descriptive error to the caller
        Err.Raise Err.Number, _
            PROC_NAME & " | Step=" & HandlerStep, _
            "Table column resolution failed: " & Err.Description

End Function

Private Sub M_WriteBack_ResolveTarget( _
    ByRef ResolvedTarget As Range, _
    ByRef ExpandedToTableColumn As Boolean, _
    ByRef TableName As String, _
    ByRef ColumnName As String, _
    Optional ByVal NoTableGrow As Boolean = True)
'
'-------------------------------------------------------------------------------
'                           RESOLVE WRITE-BACK TARGET
'-------------------------------------------------------------------------------
' PURPOSE
'   Resolves the range the DatePicker would write to, without writing anything
'
' WHY THIS EXISTS
'   Resolving the target and mutating it were previously one routine, so nothing
'   could ask what the target would be before it was written
'
'   Separating them gives callers a seam: a confirmation prompt can describe the
'   resolved scope, and a structured write result can report it, without either
'   feature needing to re-derive the target
'
' INPUTS
'   ResolvedTarget
'     Receives the range that would be written
'
'   ExpandedToTableColumn
'     Receives True when a single selected table cell was expanded to its full
'     data column
'
'   TableName
'     Receives the owning ListObject name when expansion occurred
'
'   ColumnName
'     Receives the expanded column name when expansion occurred
'
'   NoTableGrow
'     True to keep a single selected table cell as a single-cell target
'
'     False to expand a single selected table data-body cell to the full table
'     data column
'
' RETURNS
'   Nothing. Results are returned through the ByRef arguments
'
' BEHAVIOR
'   Resolves the current Excel selection, rejects non-range selections,
'   optionally expands a single table data-body cell to its full ListObject data
'   column, and reports what it resolved
'
' ERROR POLICY
'   Raises a descriptive runtime error if the current Excel selection is not a
'   Range, or if the resolved target is missing or empty
'
' DEPENDENCIES
'   Application.Selection
'   Excel.Range
'   Excel.ListObject
'
' NOTES
'   This routine does not write, does not suppress Application events, and does
'   not prompt. It is safe to call to find out what a write would affect
'
'   It intentionally raises on non-Range selections so callers do not treat a
'   no-op as a successful resolution
'
' Author: Daniele Penza
' Updated: 2026-08-22
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME         As String = "M_WriteBack_ResolveTarget"

    Dim SelectedObject      As Object           'Current Excel selection object
    Dim Target              As Range            'Resolved target range
    Dim TargetTable         As ListObject       'Worksheet table being inspected
    Dim ColumnIndex         As Long             'Resolved table column index
    Dim HandlerStep         As String           'Current handler step for diagnostics

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
    'Enable controlled error handling
        On Error GoTo ErrorHandler
    'Initialize diagnostic step
        HandlerStep = "Initialize"
    'Return the safe defaults unless expansion occurs
        Set ResolvedTarget = Nothing
        ExpandedToTableColumn = False
        TableName = VBA.vbNullString
        ColumnName = VBA.vbNullString

'-------------------------------------------------------------------------------
' RESOLVE CURRENT SELECTION
'-------------------------------------------------------------------------------
    'Track the current handler step
        HandlerStep = "Resolve current Excel selection"
    'Suppress selection access errors temporarily
        On Error Resume Next
    'Capture the current Excel selection object
        Set SelectedObject = Application.Selection
    'Clear any suppressed selection access error
        Err.Clear
    'Restore controlled error handling
        On Error GoTo ErrorHandler

    'Reject missing selection objects
        If SelectedObject Is Nothing Then
            Err.Raise vbObjectError + 514, PROC_NAME, "Current Excel selection is not available"
        End If
    'Reject non-range selections
        If VBA.TypeName(SelectedObject) <> "Range" Then
            Err.Raise vbObjectError + 515, PROC_NAME, _
                "Current Excel selection must be a Range. Current selection type is '" & _
                VBA.TypeName(SelectedObject) & "'"
        End If
    'Use the current selection as the initial write-back target
        Set Target = SelectedObject

'-------------------------------------------------------------------------------
' EXPAND SINGLE TABLE CELL WHEN ALLOWED
'-------------------------------------------------------------------------------
    'Track the current handler step
        HandlerStep = "Resolve optional table-column expansion"
    'Consider table expansion only for one selected cell when allowed
        If Target.Cells.CountLarge = 1 Then
            If Not NoTableGrow Then
                'Loop through worksheet tables
                For Each TargetTable In Target.Worksheet.ListObjects
                    'Continue only when the table has a data body
                    If Not TargetTable.DataBodyRange Is Nothing Then
                        'Expand only when the selected cell is inside the table data body
                        If Not Application.Intersect(Target, TargetTable.DataBodyRange) Is Nothing Then
                            'Resolve the selected table column index
                            ColumnIndex = Target.Column - TargetTable.DataBodyRange.Column + 1
                            'Expand to the table data column when the column index is valid
                            If ColumnIndex >= 1 Then
                                If ColumnIndex <= TargetTable.ListColumns.Count Then
                                    Set Target = TargetTable.ListColumns(ColumnIndex).DataBodyRange
                                    ExpandedToTableColumn = True
                                    TableName = TargetTable.Name
                                    ColumnName = TargetTable.ListColumns(ColumnIndex).Name
                                End If
                            End If
                            'Stop after resolving the owning table
                            Exit For
                        End If
                    End If
                Next TargetTable
            End If
        End If

'-------------------------------------------------------------------------------
' VALIDATE RESOLVED TARGET
'-------------------------------------------------------------------------------
    'Track the current handler step
        HandlerStep = "Validate resolved write-back target"
    'Reject a missing resolved target
        If Target Is Nothing Then
            Err.Raise vbObjectError + 516, PROC_NAME, "Unable to resolve DatePicker write-back target"
        End If
    'Reject empty resolved targets
        If Target.Cells.CountLarge = 0 Then
            Err.Raise vbObjectError + 517, PROC_NAME, "Resolved DatePicker write-back target is empty"
        End If

'-------------------------------------------------------------------------------
' RETURN RESOLVED TARGET
'-------------------------------------------------------------------------------
    'Return the resolved target to the caller
        Set ResolvedTarget = Target

'-------------------------------------------------------------------------------
' EXIT PROCEDURE
'-------------------------------------------------------------------------------
CleanExit:
    'Release object references
        Set TargetTable = Nothing
        Set Target = Nothing
        Set SelectedObject = Nothing
    'Exit the procedure
        Exit Sub

'-------------------------------------------------------------------------------
' ERROR HANDLER
'-------------------------------------------------------------------------------
ErrorHandler:
    'Raise a descriptive error to the caller
        Err.Raise Err.Number, _
            PROC_NAME & " | Step=" & HandlerStep, _
            "DatePicker write-back target resolution failed: " & Err.Description

End Sub

Private Sub M_WriteBack_ApplyResolvedTarget( _
    ByVal Target As Range, _
    ByVal iType As DP_WriteAction, _
    ByVal ValueToWrite As Date, _
    ByVal OverwriteFormulas As Boolean, _
    ByRef Result As DP_WriteResult)
'
'-------------------------------------------------------------------------------
'                       APPLY RESOLVED WRITE-BACK TARGET
'-------------------------------------------------------------------------------
' PURPOSE
'   Writes the requested DatePicker value to an already-resolved target and
'   accumulates one result describing the whole target
'
' WHY THIS EXISTS
'   Mutation is separated from resolution so a caller can inspect or confirm the
'   target before anything is written
'
' INPUTS
'   Target
'     Range resolved by M_WriteBack_ResolveTarget
'
'   iType
'     DatePicker write action to apply
'
'   ValueToWrite
'     The value to write, as passed to M_WriteBack_Apply
'
'   OverwriteFormulas
'     False preserves a cell holding a formula. True replaces it. Passed through
'     to M_WriteBack_PopulateRange
'
'   Result
'     Accumulating DP_WriteResult, populated across every target area
'
' RETURNS
'   Nothing. The outcome is accumulated into Result
'
' BEHAVIOR
'   Validates the requested write action and the supplied target, writes to each
'   discontiguous target area, and reports the whole target address
'
' ERROR POLICY
'   Raises a descriptive runtime error if the write action is unsupported or the
'   target is missing or empty. Both are checked before any area is touched
'
'   An unexpected failure during area population is decided by
'   M_WriteBack_PopulateRange, which raises when no cell has produced an outcome
'   and returns a result carrying the failure when one has. A technical failure
'   therefore reaches this routine only when there is something worth returning,
'   and this routine returns it rather than converting it back into an exception
'
'   Population stops at the first technical failure. The remaining areas are
'   deliberately not attempted, so a technical-failure result is bounded
'   (Written + Locked + Formula + Failed <= Attempted) rather than balanced
'
' DEPENDENCIES
'   M_WriteBack_PopulateRange
'
' NOTES
'   This routine does not suppress Application events
'
'   Application.EnableEvents is managed by M_WriteBack_Apply
'
'   The write action is validated here rather than during resolution, so that
'   resolving a target for inspection does not require a valid write action
'
'   One result is accumulated across every area, so a discontiguous target
'   reports the whole write rather than its last area
'
' Author: Daniele Penza
' Updated: 2026-12-04
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME         As String = "M_WriteBack_ApplyResolvedTarget"

    Dim Block               As Range            'Single target area
    Dim HandlerStep         As String           'Current handler step for diagnostics

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
    'Enable controlled error handling
        On Error GoTo ErrorHandler
    'Initialize diagnostic step
        HandlerStep = "Initialize"

'-------------------------------------------------------------------------------
' VALIDATE WRITE ACTION
'-------------------------------------------------------------------------------
    'Track the current handler step
        HandlerStep = "Validate write action"
    'Validate the requested write action
        Select Case iType
            Case DP_WriteAction_DatePicker
            'Supported DatePicker write action
            Case Else
                'Reject unsupported write actions
                Err.Raise vbObjectError + 513, PROC_NAME, _
                    "Unsupported DatePicker write action: " & VBA.CStr(VBA.CLng(iType))
        End Select

'-------------------------------------------------------------------------------
' VALIDATE TARGET
'-------------------------------------------------------------------------------
    'Track the current handler step
        HandlerStep = "Validate supplied write-back target"
    'Reject a missing target
        If Target Is Nothing Then
            Err.Raise vbObjectError + 516, PROC_NAME, "Unable to resolve DatePicker write-back target"
        End If
    'Reject empty targets
        If Target.Cells.CountLarge = 0 Then
            Err.Raise vbObjectError + 517, PROC_NAME, "Resolved DatePicker write-back target is empty"
        End If

'-------------------------------------------------------------------------------
' REPORT RESOLVED TARGET
'-------------------------------------------------------------------------------
    'Track the current handler step
        HandlerStep = "Report resolved target address"
    'Report the whole target rather than the last area written
        Result.ResolvedTargetAddress = Target.Worksheet.Name & "!" & _
            Target.Address(False, False)

'-------------------------------------------------------------------------------
' POPULATE TARGET AREAS
'-------------------------------------------------------------------------------
    'Track the current handler step
        HandlerStep = "Populate target areas"
    'Reset the per-operation area counter that positions an injected fault. This
    'is test infrastructure and is inert unless a fault is armed
        mDP_TestWriteAreaOrdinal = 0
    'Loop through each discontiguous target area. Every area contributes its
    'attempted, written, skipped, failed and address data to Result before the
    'operation outcome is decided, so the totals do not depend on the order
    'Excel enumerates Target.Areas
        For Each Block In Target.Areas
            'Populate this target area into the accumulating result
            M_WriteBack_PopulateRange Block, iType, ValueToWrite, Result, _
                OverwriteFormulas
            'Stop the operation on an unexpected technical failure. Continuing to
            'mutate the workbook after an error nobody classified would enlarge the
            'damage, so the remaining areas are deliberately not attempted. They are
            'therefore absent from AttemptedCount, which is what makes a
            'technical-failure result bounded rather than balanced
            If Result.TechnicalFailureOccurred Then Exit For
        Next Block

'-------------------------------------------------------------------------------
' FINALIZE OPERATION OUTCOME
'-------------------------------------------------------------------------------
    'Track the current handler step
        HandlerStep = "Finalize operation outcome"
    'Record a technical failure that survived to the operation level
    '
    'A failure reaches this point only when at least one cell had already produced
    'an outcome. M_WriteBack_PopulateRange raises instead when nothing had, so the
    'result being returned here always carries something worth returning. The
    'failure is not hidden: it travels in the result, is described by
    'M_WriteBack_DescribeShortfall, and is reported by M_WriteBack_ReportShortfall
        If Result.TechnicalFailureOccurred Then
            Debug.Print PROC_NAME & _
                " | Technical failure | Step=" & Result.TechnicalFailureStep & _
                "; Error=" & VBA.CStr(Result.TechnicalFailureNumber) & _
                "; Attempted=" & VBA.CStr(Result.AttemptedCount) & _
                "; Written=" & VBA.CStr(Result.WrittenCount) & _
                "; Areas=" & VBA.CStr(Result.AreasCount)
        End If
    'The outcome is decided here, once, on complete data. A legitimate zero-write
    'operation returns a complete DP_WriteResult rather than an exception, so a
    'caller can never be handed "exception with no result" after the workbook has
    'already been mutated by an earlier area. Callers report the shortfall through
    'M_WriteBack_ReportShortfall, which emits at most one operation-level message
        If Result.WrittenCount <= 0 Then
            'Record the zero-write operation for diagnostics
            Debug.Print PROC_NAME & _
                " | Zero-write operation | Areas=" & VBA.CStr(Result.AreasCount) & _
                "; Attempted=" & VBA.CStr(Result.AttemptedCount) & _
                "; LockedSkipped=" & VBA.CStr(Result.LockedSkippedCount) & _
                "; FormulaSkipped=" & VBA.CStr(Result.FormulaSkippedCount) & _
                "; Failed=" & VBA.CStr(Result.FailedCount)
        End If

'-------------------------------------------------------------------------------
' EXIT PROCEDURE
'-------------------------------------------------------------------------------
CleanExit:
    'Release object references
        Set Block = Nothing
    'Exit the procedure
        Exit Sub

'-------------------------------------------------------------------------------
' ERROR HANDLER
'-------------------------------------------------------------------------------
ErrorHandler:
    'Raise a descriptive error to the caller
        Err.Raise Err.Number, _
            PROC_NAME & " | Step=" & HandlerStep, _
            "DatePicker write-back failed: " & Err.Description

End Sub

Private Sub M_WriteBack_ResolveAndApplyTarget( _
    ByVal iType As DP_WriteAction, _
    ByVal ValueToWrite As Date, _
    ByVal NoTableGrow As Boolean, _
    ByVal OverwriteFormulas As Boolean, _
    ByRef Result As DP_WriteResult)
'
'-------------------------------------------------------------------------------
'                      RESOLVE AND APPLY WRITE-BACK TARGET
'-------------------------------------------------------------------------------
' PURPOSE
'   Resolves the current Excel write-back target, applies the requested DatePicker
'   write action, and reports both through one accumulating result
'
' WHY THIS EXISTS
'   Most callers want resolution and mutation as one step. This routine keeps
'   that convenience while the two stages remain separately callable
'
' INPUTS
'   iType
'     DatePicker write action to apply
'
'   ValueToWrite
'     The value to write, as passed to M_WriteBack_Apply
'
'   NoTableGrow
'     True to keep a single selected table cell as a single-cell target
'
'     False to expand a single selected table data-body cell to the full table
'     data column
'
'   OverwriteFormulas
'     False preserves a cell holding a formula. True replaces it. Passed through
'     to M_WriteBack_ApplyResolvedTarget
'
'   Result
'     Accumulating DP_WriteResult, populated with the resolver metadata and the
'     write counts
'
' RETURNS
'   Nothing. The outcome is accumulated into Result
'
' BEHAVIOR
'   Delegates to M_WriteBack_ResolveTarget and then to
'   M_WriteBack_ApplyResolvedTarget, then attaches the resolver metadata to the
'   result rather than discarding it
'
' ERROR POLICY
'   Raises whatever the two stages raise, without adding a further wrapper
'
' DEPENDENCIES
'   M_WriteBack_ResolveTarget
'   M_WriteBack_ApplyResolvedTarget
'
' NOTES
'   The resolver signature is unchanged. This routine consumes the metadata the
'   resolver already produces instead of re-deriving it
'
'   NoTableGrow is required here because the only caller always supplies it. The
'   safe default lives on the public entry points, not on this private stage
'
' Author: Daniele Penza
' Updated: 2026-12-04
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Dim Target              As Range            'Resolved target range
    Dim Expanded            As Boolean          'True when expansion occurred
    Dim TableName           As String           'Owning table name when expanded
    Dim ColumnName          As String           'Expanded column name when expanded

'-------------------------------------------------------------------------------
' RESOLVE TARGET
'-------------------------------------------------------------------------------
    'Resolve the range that will receive the value
        M_WriteBack_ResolveTarget Target, Expanded, TableName, ColumnName, NoTableGrow

'-------------------------------------------------------------------------------
' ATTACH RESOLVER METADATA
'-------------------------------------------------------------------------------
    'Report whether the selection was expanded to a table data column
        Result.ExpandedToTableColumn = Expanded
    'Report the owning table when expansion occurred
        Result.TableName = TableName
    'Report the resolved column when expansion occurred
        Result.ColumnName = ColumnName

'-------------------------------------------------------------------------------
' APPLY TO TARGET
'-------------------------------------------------------------------------------
    'Write the value to the resolved range
        M_WriteBack_ApplyResolvedTarget Target, iType, ValueToWrite, _
            OverwriteFormulas, Result

'-------------------------------------------------------------------------------
' EXIT PROCEDURE
'-------------------------------------------------------------------------------
    'Release object references
        Set Target = Nothing

End Sub

Public Sub M_WriteBack_PopulateRange( _
    ByVal oRange As Range, _
    ByVal iType As DP_WriteAction, _
    ByVal ValueToWrite As Date, _
    ByRef Result As DP_WriteResult, _
    Optional ByVal OverwriteFormulas As Boolean = False)
'
'-------------------------------------------------------------------------------
'                                POPULATE RANGE
'-------------------------------------------------------------------------------
' PURPOSE
'   Writes the current DatePicker value to every cell in a resolved Excel range
'   and accumulates the outcome into the supplied write result
'
' WHY THIS EXISTS
'   DatePicker write-back can target:
'     - one cell
'     - multiple selected cells
'     - discontiguous areas
'     - a resolved table data column
'
'   This routine centralizes the final population logic so write-back behavior
'   remains consistent across calendar-day selection, Today, Now, keyboard
'   shortcuts, context-menu actions, and public macro entry points
'
' INPUTS
'   oRange
'     Resolved Excel target range to populate
'
'   iType
'     DatePicker write action used to resolve the value to write
'
'   ValueToWrite
'     The value to write. M_WriteBack_GetPickedValue validates it
'
'   Result
'     Accumulating DP_WriteResult. Counts and addresses for this range are added
'     to whatever the result already carries, so one result can describe a target
'     written one area at a time
'
'   OverwriteFormulas
'     False, the default, preserves a cell holding a formula and counts it in
'     FormulaSkippedCount, and refuses the bulk path when the range holds any
'     formula. True replaces formulas
'
' RETURNS
'   Nothing. The outcome is accumulated into Result
'
' BEHAVIOR
'   Validates the target range, the write action and the value to write,
'   attempts a fast bulk write for multi-cell ranges, and falls back when the
'   bulk write is refused or cannot be completed:
'     - on an unprotected sheet, each multi-cell area is filled run by run:
'       plain cells are written in contiguous blocks and only cells whose
'       formula text starts with "=" go through the per-cell policy
'     - on a protected sheet, and for any area whose formula text cannot be
'       read, every cell goes through the per-cell policy
'
'   Protected locked cells may be skipped by the fallback path when at least one
'   target cell is written successfully
'
'   Formula cells are preserved unless the caller opted into replacing them
'
' ERROR POLICY
'   An area that writes no cell is an outcome, not an exception, and is accumulated
'   like any other
'
'   An unexpected error is decided by one rule: whether any cell, in this area or
'   in an earlier one, has already produced an outcome
'
'   If none has, the original error is raised. Nothing is destroyed by raising, and
'   an unsupported write action or a missing target reaching this routine is a
'   programming error that a direct caller of this Public routine must be told
'   about loudly
'
'   If one has, the error is recorded in TechnicalFailureOccurred,
'   TechnicalFailureStep, TechnicalFailureNumber and TechnicalFailureDescription,
'   the facts observed so far are accumulated, and the routine returns. A caller
'   whose workbook has already been mutated is never handed an exception carrying
'   no result. See #21
'
'   AttemptedCount is deliberately not part of that rule. It is recorded before the
'   first cell is touched, so it describes the size of the target rather than
'   anything that happened to it
'
'   Bulk-write failures are not raised directly because they are expected in
'   mixed protected, validated, or partially writable ranges. The routine falls
'   back to the existing per-cell write policy
'
'   A failed bulk write is not counted as a failed cell. The result describes the
'   outcome of the logical write, not the optimization attempts behind it
'
' DEPENDENCIES
'   M_WriteBack_GetPickedValue
'   M_WriteBack_TryBulkWriteRange
'   M_WriteBack_TryPopulateAreaRuns
'   M_WriteBack_WriteAreaCell
'
' NOTES
'   Counts are accumulated locally and added to Result once, so a raised error
'   cannot leave Result holding half of this range
'
'   WrittenCount counts the cells that reported a successful write. It is not
'   derived by subtracting the skips and failures from the attempted count,
'   because that derivation treats anything that did not raise as a success, and
'   Excel declines some writes without raising
'
'   The bulk path contributes its full target count explicitly. It returns before
'   the per-cell counters exist, so a result fed only by the fallback would report
'   a successful bulk write as nothing written
'
'   The bulk path is refused when any target cell belongs to an array formula.
'   A range assignment that overlaps an array neither raises nor writes, and a
'   range assignment that covers one replaces it silently, so the fast path would
'   report cells written that were not written. Range.HasArray returns Null for a
'   mixed target, and an unreadable array state is also treated as a refusal
'
'   The bulk path is refused again when formula protection is active and the
'   target holds any formula, because the bulk write never reaches per-cell
'   inspection and would destroy them. Range.HasFormula follows the same
'   True/False/Null convention, and Null is the mixed case that must refuse. A
'   single formula therefore disables the fast path for the whole target: that is
'   deliberate, and cheaper than a partition that could disagree with the write
'
'   This routine reports through Result and displays nothing. Deciding whether a
'   human is told about a partial write belongs to the entry point that was
'   invoked, which sees the whole operation rather than one area
'
'   A refused bulk write no longer sends the whole area through the per-cell
'   path. On an unprotected sheet the run-by-run fill gives every cell the
'   outcome the per-cell path would give, in the same row-major order, while
'   writing the plain cells in blocks. See #241
'
'   A protected sheet keeps the per-cell path. Each cell there needs its own
'   Locked check, and a block write that raises cannot say which cell refused
'
'   Excel state such as Calculation and ScreenUpdating is not changed by either
'   fallback
'
'   This routine intentionally uses Range.Value rather than Range.Value2 so VBA
'   Date and DateTime values are written through Excel's normal date handling
'
' Author: Daniele Penza
' Updated: 2026-12-05
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME As String = "M_DP_WriteBack.M_WriteBack_PopulateRange"

    Dim AreaResult                  As DP_WriteResult   'Outcome for this range only
    Dim Cell                        As Range            'Current target cell
    Dim TargetArea                  As Range            'Current area of the target
    Dim WriteValue                  As Variant          'Resolved write value
    Dim ArrayState                  As Variant          'Range.HasArray for the target
    Dim FormulaState                As Variant          'Range.HasFormula for the target
    Dim BulkAllowed                 As Boolean          'True when the fast path may be used
    Dim RunsAllowed                 As Boolean          'True when areas may be filled run by run
    Dim AreaFilled                  As Boolean          'True when an area was filled run by run
    Dim AreaOrdinal                 As Long             'Position of this area in the operation
    Dim HandlerStep                 As String           'Current handler step for diagnostics
    Dim PriorLockedSkippedCount     As Double           'Operation locked count before this area
    Dim PriorFormulaSkippedCount    As Double           'Operation formula count before this area
    Dim PriorFailedCount            As Double           'Operation failure count before this area

    Dim SavedErrNumber      As Long     'Captured original error number
    Dim SavedErrDescription As String   'Captured original error description

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
    'Enable controlled error handling
        On Error GoTo ErrorHandler
    'Initialize diagnostic step
        HandlerStep = "Initialize"
    'Seed category counters from the operation result before this area starts.
    'The per-cell classifier can then keep using AreaResult while its RecordedCount
    'is operation-global, so a new target area cannot restart the 25-address budget.
        PriorLockedSkippedCount = Result.LockedSkippedCount
        PriorFormulaSkippedCount = Result.FormulaSkippedCount
        PriorFailedCount = Result.FailedCount
        AreaResult.LockedSkippedCount = PriorLockedSkippedCount
        AreaResult.FormulaSkippedCount = PriorFormulaSkippedCount
        AreaResult.FailedCount = PriorFailedCount

'-------------------------------------------------------------------------------
' RECORD AREA POSITION
'-------------------------------------------------------------------------------
    'Track the current handler step
        HandlerStep = "Record area position"
    'Record where this area sits in the operation. The counter is reset by
    'M_WriteBack_ApplyResolvedTarget before the area loop, so the ordinal is
    'per-operation rather than per-session
        mDP_TestWriteAreaOrdinal = mDP_TestWriteAreaOrdinal + 1
        AreaOrdinal = mDP_TestWriteAreaOrdinal
    'Raise an armed fault that fires on entering this area, before anything about
    'it has been recorded and before any of its cells are mutated. This is the one
    'position from which an operation can still end up carrying no facts at all,
    'which is the case that must still raise
    '
    'Disarmed in production: see M_WriteBack_Test_SetFaultInjection
        If M_WriteBack_TestFaultShouldFire(AreaOrdinal, 0) Then
            Err.Raise vbObjectError + 518, PROC_NAME, _
                "Injected write-back fault on entering area " & VBA.CStr(AreaOrdinal)
        End If

'-------------------------------------------------------------------------------
' VALIDATE TARGET RANGE
'-------------------------------------------------------------------------------
    'Track the current handler step
        HandlerStep = "Validate target range"
    'Reject missing target ranges
        If oRange Is Nothing Then
            Err.Raise vbObjectError + 513, PROC_NAME, "Target range cannot be Nothing"
        End If
    'Capture the number of target cells
        AreaResult.AttemptedCount = oRange.Cells.CountLarge
    'Reject empty target ranges
        If AreaResult.AttemptedCount <= 0 Then
            Err.Raise vbObjectError + 514, PROC_NAME, "Target range does not contain writable cells"
        End If
    'Capture the discontiguous areas this range covers
        AreaResult.AreasCount = oRange.Areas.Count

'-------------------------------------------------------------------------------
' RESOLVE WRITE VALUE
'-------------------------------------------------------------------------------
    'Track the current handler step
        HandlerStep = "Resolve write value"
    'Resolve the value to write from the requested DatePicker action
        Select Case iType
            Case DP_WriteAction_DatePicker
                'Resolve the current DatePicker write value
                WriteValue = M_WriteBack_GetPickedValue(ValueToWrite)
            Case Else
                'Reject unsupported write actions
                Err.Raise vbObjectError + 515, PROC_NAME, _
                    "Unsupported DatePicker write action: " & VBA.CStr(VBA.CLng(iType))
        End Select

'-------------------------------------------------------------------------------
' ATTEMPT FAST BULK WRITE
'-------------------------------------------------------------------------------
    'Track the current handler step
        HandlerStep = "Attempt fast bulk write"
    'Use the bulk path only when it can provide a meaningful benefit
        BulkAllowed = (AreaResult.AttemptedCount > 1)
    'Resolve whether the target touches an array formula
        If BulkAllowed Then
            'Treat an unreadable array state as a reason to refuse the fast path
            On Error Resume Next
            ArrayState = oRange.HasArray
            If Err.Number <> 0 Then
                ArrayState = Null
                Err.Clear
            End If
            On Error GoTo ErrorHandler
            'Refuse the fast path when any target cell belongs to an array formula
            If VBA.IsNull(ArrayState) Then
                BulkAllowed = False
            ElseIf VBA.CBool(ArrayState) Then
                BulkAllowed = False
            End If
        End If
    'Resolve whether the target holds formulas that policy protects
        If BulkAllowed And Not OverwriteFormulas Then
            'Treat an unreadable formula state as a reason to refuse the fast path
            On Error Resume Next
            FormulaState = oRange.HasFormula
            If Err.Number <> 0 Then
                FormulaState = Null
                Err.Clear
            End If
            On Error GoTo ErrorHandler
            'Refuse the fast path when any target cell holds a formula. Null is the
            'mixed case and must refuse, not be coerced to False
            If VBA.IsNull(FormulaState) Then
                BulkAllowed = False
            ElseIf VBA.CBool(FormulaState) Then
                BulkAllowed = False
            End If
        End If
    'Account for the whole range and exit when the fast bulk write succeeds
        If BulkAllowed Then
            If M_WriteBack_TryBulkWriteRange(oRange, WriteValue) Then
                'The bulk write covered every target cell
                AreaResult.WrittenCount = AreaResult.AttemptedCount
                'Skip the per-cell fallback
                GoTo AccumulateResult
            End If
        End If

'-------------------------------------------------------------------------------
' FALL BACK TO SAFE CELL-BY-CELL WRITE
'-------------------------------------------------------------------------------
    'Track the current handler step
        HandlerStep = "Populate target cells through safe fallback"
    'Fill unprotected areas run by run. A protected sheet keeps the per-cell
    'path, because there every cell needs its own Locked check. An unreadable
    'protection state is treated as protected
        On Error Resume Next
        RunsAllowed = Not oRange.Worksheet.ProtectContents
        If Err.Number <> 0 Then
            RunsAllowed = False
            Err.Clear
        End If
        On Error GoTo ErrorHandler
    'Fill each area in the order Excel enumerates them
        For Each TargetArea In oRange.Areas
            'Fill a multi-cell unprotected area run by run when its formula
            'text can be read. See #241
            AreaFilled = False
            If RunsAllowed Then
                If TargetArea.Cells.CountLarge > 1 Then
                    AreaFilled = M_WriteBack_TryPopulateAreaRuns(TargetArea, _
                        WriteValue, OverwriteFormulas, AreaOrdinal, AreaResult)
                End If
            End If
            'Otherwise write the area one cell at a time. Each cell is counted
            'only when it received the value, and an armed test fault fires
            'once its threshold is reached. Disarmed in production: see
            'M_WriteBack_Test_SetFaultInjection
            If Not AreaFilled Then
                For Each Cell In TargetArea.Cells
                    M_WriteBack_WriteAreaCell Cell, WriteValue, OverwriteFormulas, _
                        AreaOrdinal, AreaResult
                Next Cell
            End If
        Next TargetArea

'-------------------------------------------------------------------------------
' RESOLVE WRITE RESULT
'-------------------------------------------------------------------------------
    'Track the current handler step
        HandlerStep = "Resolve write result"
    'A zero-write area is an outcome, not an exception, and is accumulated like
    'any other. At v1.2.0 this raised before the accumulation below, so an area
    'that wrote nothing discarded its own classification counts and every area
    'already accumulated ahead of it. A caller that had just mutated an earlier
    'area received an exception carrying no DP_WriteResult at all, and the totals
    'depended on the order Excel happened to enumerate Target.Areas
    '
    'The operation-level outcome is decided by M_WriteBack_ApplyResolvedTarget
    'once every area has been accounted for. Do not reinstate a per-area raise
    'here: see #21
        If AreaResult.WrittenCount <= 0 Then
            'Record the zero-write area for diagnostics without interrupting the
            'operation or discarding what the other areas observed
            Debug.Print PROC_NAME & _
                " | Zero-write area | Attempted=" & VBA.CStr(AreaResult.AttemptedCount) & _
                "; LockedSkipped=" & VBA.CStr(AreaResult.LockedSkippedCount - PriorLockedSkippedCount) & _
                "; FormulaSkipped=" & VBA.CStr(AreaResult.FormulaSkippedCount - PriorFormulaSkippedCount) & _
                "; Failed=" & VBA.CStr(AreaResult.FailedCount - PriorFailedCount)
        End If

'-------------------------------------------------------------------------------
' ACCUMULATE RESULT
'-------------------------------------------------------------------------------
AccumulateResult:
    'Track the current handler step
        HandlerStep = "Accumulate write result"
    'Add this range to the running totals
        Result.AttemptedCount = Result.AttemptedCount + AreaResult.AttemptedCount
        Result.WrittenCount = Result.WrittenCount + AreaResult.WrittenCount
        Result.LockedSkippedCount = AreaResult.LockedSkippedCount
        Result.FormulaSkippedCount = AreaResult.FormulaSkippedCount
        Result.FailedCount = AreaResult.FailedCount
        Result.AreasCount = Result.AreasCount + AreaResult.AreasCount
    'Join the skipped locked addresses
        If VBA.LenB(AreaResult.LockedSkippedAddresses) > 0 Then
            If VBA.LenB(Result.LockedSkippedAddresses) = 0 Then
                Result.LockedSkippedAddresses = AreaResult.LockedSkippedAddresses
            Else
                Result.LockedSkippedAddresses = Result.LockedSkippedAddresses & ", " & _
                    AreaResult.LockedSkippedAddresses
            End If
        End If
    'Join the preserved formula addresses
        If VBA.LenB(AreaResult.FormulaSkippedAddresses) > 0 Then
            If VBA.LenB(Result.FormulaSkippedAddresses) = 0 Then
                Result.FormulaSkippedAddresses = AreaResult.FormulaSkippedAddresses
            Else
                Result.FormulaSkippedAddresses = Result.FormulaSkippedAddresses & ", " & _
                    AreaResult.FormulaSkippedAddresses
            End If
        End If
    'Join the failed addresses
        If VBA.LenB(AreaResult.FailedAddresses) > 0 Then
            If VBA.LenB(Result.FailedAddresses) = 0 Then
                Result.FailedAddresses = AreaResult.FailedAddresses
            Else
                Result.FailedAddresses = Result.FailedAddresses & ", " & _
                    AreaResult.FailedAddresses
            End If
        End If
    'Carry an unexpected technical failure into the operation result. The first
    'failure wins, so the original error survives any later area
        If AreaResult.TechnicalFailureOccurred Then
            If Not Result.TechnicalFailureOccurred Then
                Result.TechnicalFailureOccurred = True
                Result.TechnicalFailureStep = AreaResult.TechnicalFailureStep
                Result.TechnicalFailureNumber = AreaResult.TechnicalFailureNumber
                Result.TechnicalFailureDescription = AreaResult.TechnicalFailureDescription
            End If
        End If

'-------------------------------------------------------------------------------
' EXIT PROCEDURE
'-------------------------------------------------------------------------------
CleanExit:
    'Release object references
        Set Cell = Nothing
        Set TargetArea = Nothing
    'Exit the procedure
        Exit Sub

'-------------------------------------------------------------------------------
' ERROR HANDLER
'-------------------------------------------------------------------------------
ErrorHandler:
    'Capture the original error before anything can disturb it. The identity of
    'this error is preserved all the way to the operation-level decision, so a
    'caller that is told about a technical failure is told which one
        SavedErrNumber = Err.Number
        SavedErrDescription = "DatePicker range population failed: " & Err.Description
    'Release object references
        Set Cell = Nothing
        Set TargetArea = Nothing
    'Refuse to re-enter. Accumulation below is arithmetic and string joining and
    'cannot realistically fail, but a handler that resumes into a block able to
    'raise back into the same handler would spin. A second entry raises instead
        If AreaResult.TechnicalFailureOccurred Then
            Err.Raise SavedErrNumber, _
                PROC_NAME & " | Step=" & HandlerStep, SavedErrDescription
        End If
    'Raise when there is nothing to lose
    '
    'One rule decides this, and it turns on whether any cell has produced an
    'outcome. If none has, no work is destroyed by raising, and the caller is
    'better served by a loud failure: an unsupported write action or a missing
    'target reaching this routine is a programming error, and this is the only
    'signal a direct caller of this Public routine would get
    '
    'AttemptedCount is deliberately not consulted. It is recorded before the first
    'cell is touched, so it says how large the target was, not that anything
    'happened to it
        If Not M_WriteBack_HasCellOutcomes(Result) Then
            If Not M_WriteBack_HasCellOutcomes(AreaResult) Then
                Err.Raise SavedErrNumber, _
                    PROC_NAME & " | Step=" & HandlerStep, SavedErrDescription
            End If
        End If
    'Record the failure as an observed fact about this area rather than losing it
    '
    'Once a cell has produced an outcome this handler does not raise. At v1.2.0 it
    'always did, and because the accumulation block below sits after it, an
    'unexpected error discarded every cell this area had already written and every
    'area accumulated before it. A caller whose workbook had just been mutated
    'received an exception carrying no DP_WriteResult at all
    '
    'Do not reinstate an unconditional raise here: see #21
        AreaResult.TechnicalFailureOccurred = True
        AreaResult.TechnicalFailureStep = HandlerStep
        AreaResult.TechnicalFailureNumber = SavedErrNumber
        AreaResult.TechnicalFailureDescription = SavedErrDescription
    'Record the failure for the developer
        Debug.Print PROC_NAME & _
            " | Technical failure | Step=" & HandlerStep & _
            "; Error=" & VBA.CStr(SavedErrNumber) & _
            "; WrittenInArea=" & VBA.CStr(AreaResult.WrittenCount) & _
            "; " & SavedErrDescription
    'Accumulate what this area observed before returning to the caller
        Resume AccumulateResult

End Sub

Private Function M_WriteBack_TryPopulateAreaRuns( _
    ByVal TargetArea As Range, _
    ByVal WriteValue As Variant, _
    ByVal OverwriteFormulas As Boolean, _
    ByVal AreaOrdinal As Long, _
    ByRef AreaResult As DP_WriteResult) As Boolean
'
'-------------------------------------------------------------------------------
'                           POPULATE AREA RUN BY RUN
'-------------------------------------------------------------------------------
' PURPOSE
'   Fills one unprotected target area by writing its plain cells in contiguous
'   runs and sending only its formula-text cells through the per-cell policy
'
' WHY THIS EXISTS
'   One formula, one array formula or one failed bulk write used to send the
'   whole area through the per-cell path. A 10,000-row table column holding a
'   single formula therefore paid for 10,000 separate writes. See #241
'
'   Reading the formula text of the area in one call finds the few cells that
'   need per-cell inspection, so every other cell can be written in runs
'
' INPUTS
'   TargetArea
'     One rectangular area of the target, on a sheet whose contents are not
'     protected
'
'   WriteValue
'     Resolved value to write
'
'   OverwriteFormulas
'     Formula policy passed to M_WriteBack_TryWriteCell
'
'   AreaOrdinal
'     Position of the area in the operation, used by the test fault injection
'
'   AreaResult
'     Accumulating result of the calling M_WriteBack_PopulateRange
'
' RETURNS
'   True when the area was handled here. Every cell of the area then has an
'   outcome in AreaResult
'
'   False when the formula text of the area could not be read as a grid. No
'   cell has been touched and the caller must use the per-cell path
'
' BEHAVIOR
'   Reads TargetArea.Formula as one grid, then walks the grid in the row-major
'   order the per-cell path uses:
'     - a cell whose formula text starts with "=" ends the open run, and is
'       classified and written by M_WriteBack_TryWriteCell
'     - any other cell joins the open run
'
'   Each run is written by M_WriteBack_WriteAreaRun as soon as it ends, so
'   outcomes are produced in the same order as the per-cell path
'
' ERROR POLICY
'   A failure to read the formula grid returns False and touches nothing
'
'   Any later error, including an armed test fault, is not handled here and
'   reaches the error handler of M_WriteBack_PopulateRange, which keeps the
'   outcomes already recorded in AreaResult
'
' DEPENDENCIES
'   M_WriteBack_WriteAreaRun
'   M_WriteBack_WriteAreaCell
'
' NOTES
'   A cell is sent through the per-cell policy whenever its formula text starts
'   with "=". That covers formulas, array formulas and text constants that look
'   like formulas. M_WriteBack_TryWriteCell then decides, so the classification
'   cannot differ from the per-cell path
'
'   A cell whose formula text does not start with "=" holds no formula and no
'   array, so on an unprotected sheet the per-cell path would write it. Writing
'   it as part of a run gives the same outcome
'
'   Excel state such as Calculation and ScreenUpdating is not changed
'
' Author: Daniele Penza
' Updated: 2026-12-05
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME As String = "M_DP_WriteBack.M_WriteBack_TryPopulateAreaRuns"

    Dim FormulaGrid     As Variant  'Formula text of every area cell
    Dim FormulaText     As Variant  'Formula text of the current cell
    Dim NeedsCellPolicy As Boolean  'True when the cell holds "=" text
    Dim RowCount        As Long     'Rows in the area
    Dim ColumnCount     As Long     'Columns in the area
    Dim RowIndex        As Long     'Current area row
    Dim ColumnIndex     As Long     'Current area column
    Dim HasRun          As Boolean  'True while a run of plain cells is open
    Dim RunStartRow     As Long     'Area row where the open run starts
    Dim RunStartColumn  As Long     'Area column where the open run starts
    Dim RunEndRow       As Long     'Area row where the open run ends
    Dim RunEndColumn    As Long     'Area column where the open run ends

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
    'Set safe default result
        M_WriteBack_TryPopulateAreaRuns = False

'-------------------------------------------------------------------------------
' READ AREA FORMULA TEXT
'-------------------------------------------------------------------------------
    'Capture the area shape
        RowCount = TargetArea.Rows.Count
        ColumnCount = TargetArea.Columns.Count
    'Read the formula text of the whole area in one call. An unreadable area is
    'handed back to the per-cell path before any of its cells is touched
        On Error Resume Next
        FormulaGrid = TargetArea.Formula
        If Err.Number <> 0 Then
            Err.Clear
            On Error GoTo 0
            Exit Function
        End If
        On Error GoTo 0
    'Hand back an area whose formula text did not arrive as a grid of its shape
        If Not VBA.IsArray(FormulaGrid) Then Exit Function
        If UBound(FormulaGrid, 1) <> RowCount Then Exit Function
        If UBound(FormulaGrid, 2) <> ColumnCount Then Exit Function

'-------------------------------------------------------------------------------
' FILL THE AREA IN ROW-MAJOR ORDER
'-------------------------------------------------------------------------------
    'Commit to this path: from here on every area cell is handled below
        M_WriteBack_TryPopulateAreaRuns = True
    'Walk the area in the order the per-cell path walks it
        For RowIndex = 1 To RowCount
            For ColumnIndex = 1 To ColumnCount
                'Decide whether the cell needs the per-cell policy
                FormulaText = FormulaGrid(RowIndex, ColumnIndex)
                NeedsCellPolicy = False
                If VBA.VarType(FormulaText) = vbString Then
                    NeedsCellPolicy = (VBA.Left$(FormulaText, 1) = "=")
                End If
                If NeedsCellPolicy Then
                    'Write the plain cells gathered before this cell first
                    If HasRun Then
                        M_WriteBack_WriteAreaRun TargetArea, ColumnCount, _
                            RunStartRow, RunStartColumn, RunEndRow, RunEndColumn, _
                            WriteValue, OverwriteFormulas, AreaOrdinal, AreaResult
                        HasRun = False
                    End If
                    'Classify and write this cell through the per-cell policy
                    M_WriteBack_WriteAreaCell TargetArea.Cells(RowIndex, ColumnIndex), _
                        WriteValue, OverwriteFormulas, AreaOrdinal, AreaResult
                Else
                    'Open a run at the first plain cell
                    If Not HasRun Then
                        HasRun = True
                        RunStartRow = RowIndex
                        RunStartColumn = ColumnIndex
                    End If
                    'Extend the open run to this cell
                    RunEndRow = RowIndex
                    RunEndColumn = ColumnIndex
                End If
            Next ColumnIndex
        Next RowIndex
    'Write the run still open at the end of the area
        If HasRun Then
            M_WriteBack_WriteAreaRun TargetArea, ColumnCount, _
                RunStartRow, RunStartColumn, RunEndRow, RunEndColumn, _
                WriteValue, OverwriteFormulas, AreaOrdinal, AreaResult
        End If

End Function

Private Sub M_WriteBack_WriteAreaRun( _
    ByVal TargetArea As Range, _
    ByVal ColumnCount As Long, _
    ByVal StartRow As Long, _
    ByVal StartColumn As Long, _
    ByVal EndRow As Long, _
    ByVal EndColumn As Long, _
    ByVal WriteValue As Variant, _
    ByVal OverwriteFormulas As Boolean, _
    ByVal AreaOrdinal As Long, _
    ByRef AreaResult As DP_WriteResult)
'
'-------------------------------------------------------------------------------
'                           WRITE ONE RUN OF AN AREA
'-------------------------------------------------------------------------------
' PURPOSE
'   Writes one row-major run of plain area cells as at most three rectangular
'   blocks
'
' WHY THIS EXISTS
'   A run in row-major order can start part-way through one row and end
'   part-way through a later one. Splitting it into a head row, a block of whole
'   rows and a tail row keeps the row-major order of the per-cell path while
'   writing each part in one call
'
' INPUTS
'   TargetArea
'     Area the run belongs to
'
'   ColumnCount
'     Number of columns in TargetArea
'
'   StartRow
'     Area row of the first run cell
'
'   StartColumn
'     Area column of the first run cell
'
'   EndRow
'     Area row of the last run cell
'
'   EndColumn
'     Area column of the last run cell
'
'   WriteValue
'     Resolved value to write
'
'   OverwriteFormulas
'     Formula policy passed to the per-cell fallback
'
'   AreaOrdinal
'     Position of the area in the operation, used by the test fault injection
'
'   AreaResult
'     Accumulating result of the calling M_WriteBack_PopulateRange
'
' RETURNS
'   Nothing. The outcome is accumulated into AreaResult
'
' BEHAVIOR
'   Writes, in this order and only when not empty:
'     - the head: StartRow from StartColumn to the last column, when the run
'       does not start at the first column and spans several rows
'     - the body: every whole row between head and tail
'     - the tail: EndRow from the first column to EndColumn, when the run does
'       not end at the last column and spans several rows
'
'   A run inside one row is written as one block
'
' ERROR POLICY
'   Not handled here. Errors reach M_WriteBack_PopulateRange
'
' DEPENDENCIES
'   M_WriteBack_WriteRunBlock
'
' NOTES
'   In a single-column area every run is one block
'
' Author: Daniele Penza
' Updated: 2026-12-05
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME As String = "M_DP_WriteBack.M_WriteBack_WriteAreaRun"

    Dim BodyStartRow    As Long     'First row written as a whole row
    Dim BodyEndRow      As Long     'Last row written as a whole row
    Dim HasTail         As Boolean  'True when the last row is partial

'-------------------------------------------------------------------------------
' WRITE A RUN INSIDE ONE ROW
'-------------------------------------------------------------------------------
    'Write a run that starts and ends in the same row as one block
        If StartRow = EndRow Then
            M_WriteBack_WriteRunBlock _
                TargetArea.Worksheet.Range( _
                    TargetArea.Cells(StartRow, StartColumn), _
                    TargetArea.Cells(EndRow, EndColumn)), _
                WriteValue, OverwriteFormulas, AreaOrdinal, AreaResult
            Exit Sub
        End If

'-------------------------------------------------------------------------------
' WRITE THE HEAD ROW
'-------------------------------------------------------------------------------
    'Start the body at the first row when the run starts at the first column
        BodyStartRow = StartRow
    'Write a partial first row on its own
        If StartColumn > 1 Then
            M_WriteBack_WriteRunBlock _
                TargetArea.Worksheet.Range( _
                    TargetArea.Cells(StartRow, StartColumn), _
                    TargetArea.Cells(StartRow, ColumnCount)), _
                WriteValue, OverwriteFormulas, AreaOrdinal, AreaResult
            BodyStartRow = StartRow + 1
        End If

'-------------------------------------------------------------------------------
' WRITE THE WHOLE ROWS
'-------------------------------------------------------------------------------
    'Leave a partial last row for the tail
        HasTail = (EndColumn < ColumnCount)
        BodyEndRow = EndRow
        If HasTail Then
            BodyEndRow = EndRow - 1
        End If
    'Write the whole rows between head and tail as one block
        If BodyEndRow >= BodyStartRow Then
            M_WriteBack_WriteRunBlock _
                TargetArea.Worksheet.Range( _
                    TargetArea.Cells(BodyStartRow, 1), _
                    TargetArea.Cells(BodyEndRow, ColumnCount)), _
                WriteValue, OverwriteFormulas, AreaOrdinal, AreaResult
        End If

'-------------------------------------------------------------------------------
' WRITE THE TAIL ROW
'-------------------------------------------------------------------------------
    'Write a partial last row on its own
        If HasTail Then
            M_WriteBack_WriteRunBlock _
                TargetArea.Worksheet.Range( _
                    TargetArea.Cells(EndRow, 1), _
                    TargetArea.Cells(EndRow, EndColumn)), _
                WriteValue, OverwriteFormulas, AreaOrdinal, AreaResult
        End If

End Sub

Private Sub M_WriteBack_WriteRunBlock( _
    ByVal Block As Range, _
    ByVal WriteValue As Variant, _
    ByVal OverwriteFormulas As Boolean, _
    ByVal AreaOrdinal As Long, _
    ByRef AreaResult As DP_WriteResult)
'
'-------------------------------------------------------------------------------
'                           WRITE ONE BLOCK OF A RUN
'-------------------------------------------------------------------------------
' PURPOSE
'   Writes one rectangular block of plain cells in one call, and falls back to
'   the per-cell policy for that block only when the call fails
'
' WHY THIS EXISTS
'   A block can still refuse a bulk write, for example when it covers part of a
'   merged cell. The per-cell policy then records each cell exactly as the
'   per-cell path would, without sending the rest of the area there
'
' INPUTS
'   Block
'     Rectangular block of plain cells inside one area
'
'   WriteValue
'     Resolved value to write
'
'   OverwriteFormulas
'     Formula policy passed to the per-cell fallback
'
'   AreaOrdinal
'     Position of the area in the operation, used by the test fault injection
'
'   AreaResult
'     Accumulating result of the calling M_WriteBack_PopulateRange
'
' RETURNS
'   Nothing. The outcome is accumulated into AreaResult
'
' BEHAVIOR
'   A one-cell block goes straight to M_WriteBack_WriteAreaCell
'
'   A larger block is written with M_WriteBack_TryBulkWriteRange. On success
'   every block cell counts as written and an armed test fault is checked once.
'   On failure each block cell goes to M_WriteBack_WriteAreaCell in row-major
'   order
'
' ERROR POLICY
'   A failed bulk write is not an error and is not counted as a failed cell.
'   Other errors, including an armed test fault, reach
'   M_WriteBack_PopulateRange
'
' DEPENDENCIES
'   M_WriteBack_TryBulkWriteRange
'   M_WriteBack_WriteAreaCell
'   M_WriteBack_RaiseArmedWriteFault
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
    Const PROC_NAME As String = "M_DP_WriteBack.M_WriteBack_WriteRunBlock"

    Dim Cell    As Range    'Current block cell in the fallback

'-------------------------------------------------------------------------------
' WRITE A SINGLE CELL
'-------------------------------------------------------------------------------
    'Send a one-cell block through the per-cell policy
        If Block.Cells.CountLarge = 1 Then
            M_WriteBack_WriteAreaCell Block, WriteValue, OverwriteFormulas, _
                AreaOrdinal, AreaResult
            Exit Sub
        End If

'-------------------------------------------------------------------------------
' WRITE THE BLOCK IN ONE CALL
'-------------------------------------------------------------------------------
    'Count every block cell once the bulk write has covered them
        If M_WriteBack_TryBulkWriteRange(Block, WriteValue) Then
            AreaResult.WrittenCount = AreaResult.WrittenCount + Block.Cells.CountLarge
            M_WriteBack_RaiseArmedWriteFault AreaOrdinal, AreaResult.WrittenCount
            Exit Sub
        End If

'-------------------------------------------------------------------------------
' FALL BACK TO THE PER-CELL POLICY
'-------------------------------------------------------------------------------
    'Write the block one cell at a time
        For Each Cell In Block.Cells
            M_WriteBack_WriteAreaCell Cell, WriteValue, OverwriteFormulas, _
                AreaOrdinal, AreaResult
        Next Cell

End Sub

Private Sub M_WriteBack_WriteAreaCell( _
    ByVal TargetCell As Range, _
    ByVal WriteValue As Variant, _
    ByVal OverwriteFormulas As Boolean, _
    ByVal AreaOrdinal As Long, _
    ByRef AreaResult As DP_WriteResult)
'
'-------------------------------------------------------------------------------
'                           WRITE ONE CELL OF AN AREA
'-------------------------------------------------------------------------------
' PURPOSE
'   Writes one target cell through the per-cell policy and counts it when the
'   write succeeded
'
' WHY THIS EXISTS
'   The per-cell path and the run-by-run path must classify, count and expose
'   cells to the test fault injection in exactly the same way
'
' INPUTS
'   TargetCell
'     One target cell
'
'   WriteValue
'     Resolved value to write
'
'   OverwriteFormulas
'     Formula policy passed to M_WriteBack_TryWriteCell
'
'   AreaOrdinal
'     Position of the area in the operation, used by the test fault injection
'
'   AreaResult
'     Accumulating result of the calling M_WriteBack_PopulateRange
'
' RETURNS
'   Nothing. The outcome is accumulated into AreaResult
'
' BEHAVIOR
'   Calls M_WriteBack_TryWriteCell, adds one to WrittenCount when it reports a
'   write, then raises an armed test fault when its threshold is reached
'
' ERROR POLICY
'   M_WriteBack_TryWriteCell records its own failures. An armed test fault
'   raises to M_WriteBack_PopulateRange
'
' DEPENDENCIES
'   M_WriteBack_TryWriteCell
'   M_WriteBack_RaiseArmedWriteFault
'
' NOTES
'   None
'
' Author: Daniele Penza
' Updated: 2026-12-05
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' WRITE CELL
'-------------------------------------------------------------------------------
    'Count only the cells that actually received the value
        If M_WriteBack_TryWriteCell(TargetCell, WriteValue, OverwriteFormulas, AreaResult) Then
            AreaResult.WrittenCount = AreaResult.WrittenCount + 1
        End If
    'Raise an armed fault once the requested number of cells has been written
        M_WriteBack_RaiseArmedWriteFault AreaOrdinal, AreaResult.WrittenCount

End Sub

Private Sub M_WriteBack_RaiseArmedWriteFault( _
    ByVal AreaOrdinal As Long, _
    ByVal WrittenInArea As Double)
'
'-------------------------------------------------------------------------------
'                        RAISE AN ARMED WRITE-BACK FAULT
'-------------------------------------------------------------------------------
' PURPOSE
'   Raises the injected test fault once the armed area has written the armed
'   number of cells
'
' WHY THIS EXISTS
'   The per-cell path and the run-by-run path must fire the same fault with the
'   same number and message
'
' INPUTS
'   AreaOrdinal
'     Position of the area in the operation
'
'   WrittenInArea
'     Cells written so far by the calling M_WriteBack_PopulateRange
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Asks M_WriteBack_TestFaultShouldFire and raises vbObjectError + 518 when it
'   answers True. Does nothing otherwise
'
' ERROR POLICY
'   Raises the injected fault to the caller. Disarmed in production: see
'   M_WriteBack_Test_SetFaultInjection
'
' DEPENDENCIES
'   M_WriteBack_TestFaultShouldFire
'
' NOTES
'   The run-by-run path checks once per written block, so the fault can fire
'   after more cells than the armed threshold. The threshold is a lower bound
'
' Author: Daniele Penza
' Updated: 2026-12-05
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME As String = "M_DP_WriteBack.M_WriteBack_RaiseArmedWriteFault"

'-------------------------------------------------------------------------------
' RAISE ARMED FAULT
'-------------------------------------------------------------------------------
    'Raise the injected fault when its threshold has been reached
        If M_WriteBack_TestFaultShouldFire(AreaOrdinal, WrittenInArea) Then
            Err.Raise vbObjectError + 518, PROC_NAME, _
                "Injected write-back fault after " & _
                VBA.CStr(WrittenInArea) & _
                " written cells in area " & VBA.CStr(AreaOrdinal)
        End If

End Sub

Private Function M_WriteBack_TryBulkWriteRange( _
    ByVal TargetRange As Range, _
    ByVal WriteValue As Variant) As Boolean
'
'-------------------------------------------------------------------------------
'                             TRY BULK WRITE RANGE
'-------------------------------------------------------------------------------
' PURPOSE
'   Attempts to write one DatePicker value to an entire Excel range in one
'   operation
'
' WHY THIS EXISTS
'   Cell-by-cell write-back is robust but slow for large ranges, table columns,
'   and multi-cell selections
'
'   A bulk write is much faster when the entire target is writable. When it is
'   not writable, the caller can fall back to the safer per-cell path
'
' INPUTS
'   TargetRange
'     Excel range to populate
'
'   WriteValue
'     DatePicker value to write
'
' RETURNS
'   True when the bulk write succeeds
'
'   False when the range is missing, empty, protected, validated, partially
'   unwritable, or otherwise cannot be written in one operation
'
' BEHAVIOR
'   Validates the range reference, attempts one Range.Value assignment, and
'   returns a Boolean success flag
'
' ERROR POLICY
'   Safe-default helper
'
'   Does not raise outward. Any failure returns False so the caller can use the
'   safe fallback path
'
' DEPENDENCIES
'   Excel.Range
'
' NOTES
'   This helper intentionally uses Range.Value rather than Range.Value2 so VBA
'   Date and DateTime values are written through Excel's normal date handling
'
'   This helper does not suppress Application events. Event suppression is owned
'   by M_WriteBack_Apply
'
' Author: Daniele Penza
' Updated: 2026-05-17
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
    'Set safe default result
        M_WriteBack_TryBulkWriteRange = False
    'Enable safe-default error handling
        On Error GoTo BulkWriteFail

'-------------------------------------------------------------------------------
' VALIDATE TARGET RANGE
'-------------------------------------------------------------------------------
    'Exit when no target range is supplied
        If TargetRange Is Nothing Then Exit Function
    'Exit when the target range has no cells
        If TargetRange.Cells.CountLarge <= 0 Then Exit Function

'-------------------------------------------------------------------------------
' APPLY BULK WRITE
'-------------------------------------------------------------------------------
    'Write the DatePicker value to the whole target range in one operation
        TargetRange.Value = WriteValue

'-------------------------------------------------------------------------------
' RETURN SUCCESS
'-------------------------------------------------------------------------------
    'Return success after the bulk write has completed
        M_WriteBack_TryBulkWriteRange = True

'-------------------------------------------------------------------------------
' EXIT PROCEDURE
'-------------------------------------------------------------------------------
    'Exit after successful bulk write
        Exit Function

'-------------------------------------------------------------------------------
' ERROR HANDLER
'-------------------------------------------------------------------------------
BulkWriteFail:
    'Suppress the bulk failure and let the caller fall back to cell-by-cell write
        On Error Resume Next
    'Return safe default
        M_WriteBack_TryBulkWriteRange = False
    'Clear the suppressed bulk-write error
        Err.Clear
    'Restore normal error handling
        On Error GoTo 0

End Function

Private Function M_WriteBack_TryWriteCell( _
    ByVal TargetCell As Range, _
    ByVal WriteValue As Variant, _
    ByVal OverwriteFormulas As Boolean, _
    ByRef Result As DP_WriteResult) As Boolean
'
'-------------------------------------------------------------------------------
'                                TRY WRITE CELL
'-------------------------------------------------------------------------------
' PURPOSE
'   Attempts to write one DatePicker value to one Excel cell
'
' WHY THIS EXISTS
'   Range write-back can involve many target cells
'
'   A single protected, locked, invalid, or otherwise failing cell should not
'   necessarily stop the whole DatePicker write-back when other cells remain
'   writable
'
'   This routine centralizes safe per-cell write behavior and reports the result
'   through a Boolean return value plus the accumulating write result
'
' INPUTS
'   TargetCell
'     Single Excel cell to populate
'
'   WriteValue
'     DatePicker value to write
'
'   OverwriteFormulas
'     False preserves a cell holding a formula. True replaces it
'
'   Result
'     Accumulating DP_WriteResult. Its skip and failure counters are incremented
'     in place and the corresponding cell addresses are recorded
'
' RETURNS
'   True when the value was successfully written to TargetCell
'
'   False when TargetCell was missing, invalid, protected locked, or could not be
'   written
'
' BEHAVIOR
'   Validates the target cell, skips protected locked cells, refuses cells that
'   belong to an array formula, preserves formula cells unless the caller opted
'   into replacing them, writes the supplied value to writable cells, returns True
'   only after a successful write, records the address behind every skip and
'   failure, and logs suppressed write failures to the Immediate Window
'
' ERROR POLICY
'   Best-effort per-cell write
'
'   Does not raise outward. Cell-level failures are counted and suppressed so the
'   caller can complete the range write-back and decide whether the aggregate
'   result is acceptable
'
'   Every cell increments exactly one of the written, locked or failed counts, so
'   the caller's result satisfies its accounting invariant by construction
'
' DEPENDENCIES
'   Excel.Range
'   Excel.Worksheet.ProtectContents
'   M_WriteBack_AppendAddress
'
' NOTES
'   This routine intentionally uses Range.Value rather than Range.Value2 so VBA
'   Date and DateTime variants are written through Excel's normal date handling
'
'   Application.EnableEvents is managed by M_WriteBack_Apply, not by this routine
'
'   Recorded addresses are worksheet-qualified, in the form SheetName!A1, so a
'   reported address stays unambiguous and is stable enough to assert against
'
'   A cell belonging to an array formula is refused before the write rather than
'   after it. Excel raises "You cannot change part of an array" for an
'   interactive edit but declines the same assignment silently through the object
'   model, so an attempted write would return success having changed nothing
'
'   The array gate runs before the formula gate deliberately. An array cell cannot
'   be written at all, which is a stronger and non-overridable condition than a
'   formula the caller could choose to replace. Reporting it as a failure stays
'   correct whichever way OverwriteFormulas is set
'
'   Every cell increments exactly one of the written, locked, formula-skipped or
'   failed counts, so the caller's accounting invariant holds by construction
'
'   Counters stay exact. Only the reported address lists are capped
'
' Author: Daniele Penza
' Updated: 2026-08-23
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME     As String = "M_WriteBack_TryWriteCell"

    Dim TargetAddress   As String       'Diagnostic target address
    Dim TargetSheetName As String       'Diagnostic worksheet name
    Dim ErrorNumber     As Long         'Captured runtime error number
    Dim ErrorText       As String       'Captured runtime error description

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
    'Set safe default result
        M_WriteBack_TryWriteCell = False
    'Enable per-cell fail-safe handling
        On Error GoTo WriteFail

'-------------------------------------------------------------------------------
' VALIDATE TARGET CELL
'-------------------------------------------------------------------------------
    'Count and exit when no target cell is supplied
        If TargetCell Is Nothing Then
            Result.FailedCount = Result.FailedCount + 1
            M_WriteBack_AppendAddress Result.FailedAddresses, Result.FailedCount, "(no cell)"
            Debug.Print PROC_NAME & ": skipped missing target cell"
            Exit Function
        End If
    'Count and exit when a non-single-cell range is supplied unexpectedly
        If TargetCell.Cells.CountLarge <> 1 Then
            Result.FailedCount = Result.FailedCount + 1
            M_WriteBack_AppendAddress Result.FailedAddresses, Result.FailedCount, _
                TargetCell.Worksheet.Name & "!" & TargetCell.Address(False, False)
            Debug.Print PROC_NAME & ": skipped non-single-cell target"
            Exit Function
        End If

'-------------------------------------------------------------------------------
' CAPTURE DIAGNOSTIC CONTEXT
'-------------------------------------------------------------------------------
    'Capture the target worksheet name for diagnostics
        TargetSheetName = TargetCell.Worksheet.Name
    'Capture the target cell address for diagnostics
        TargetAddress = TargetCell.Address(False, False)

'-------------------------------------------------------------------------------
' SKIP PROTECTED LOCKED CELLS
'-------------------------------------------------------------------------------
    'Skip locked cells on protected sheets
        If TargetCell.Worksheet.ProtectContents Then
            If TargetCell.Locked Then
                Result.LockedSkippedCount = Result.LockedSkippedCount + 1
                M_WriteBack_AppendAddress Result.LockedSkippedAddresses, _
                    Result.LockedSkippedCount, TargetSheetName & "!" & TargetAddress
                Exit Function
            End If
        End If

'-------------------------------------------------------------------------------
' SKIP CELLS BELONGING TO AN ARRAY FORMULA
'-------------------------------------------------------------------------------
    'Excel accepts a value assignment to an array cell without raising and without
    'writing, so attempting one here would be counted as a successful write
        If TargetCell.HasArray Then
            Result.FailedCount = Result.FailedCount + 1
            M_WriteBack_AppendAddress Result.FailedAddresses, Result.FailedCount, _
                TargetSheetName & "!" & TargetAddress
            Debug.Print PROC_NAME & ": skipped array-formula cell " & _
                TargetSheetName & "!" & TargetAddress
            Exit Function
        End If

'-------------------------------------------------------------------------------
' PRESERVE FORMULA CELLS
'-------------------------------------------------------------------------------
    'Leave a formula in place unless the caller explicitly opted into replacing it.
    'A formula that evaluates to a date is still a formula: the user may mean to
    'replace the displayed date without meaning to delete what produced it
        If Not OverwriteFormulas Then
            If TargetCell.HasFormula Then
                Result.FormulaSkippedCount = Result.FormulaSkippedCount + 1
                M_WriteBack_AppendAddress Result.FormulaSkippedAddresses, _
                    Result.FormulaSkippedCount, TargetSheetName & "!" & TargetAddress
                Exit Function
            End If
        End If

'-------------------------------------------------------------------------------
' WRITE CELL VALUE
'-------------------------------------------------------------------------------
    'Write the resolved DatePicker value to the target cell
        TargetCell.Value = WriteValue

'-------------------------------------------------------------------------------
' RETURN SUCCESS
'-------------------------------------------------------------------------------
    'Return success only after the value has been written
        M_WriteBack_TryWriteCell = True

'-------------------------------------------------------------------------------
' EXIT PROCEDURE
'-------------------------------------------------------------------------------
    'Exit after successful write
        Exit Function

'-------------------------------------------------------------------------------
' ERROR HANDLER
'-------------------------------------------------------------------------------
WriteFail:
    'Capture the original error number
        ErrorNumber = Err.Number
    'Capture the original error description
        ErrorText = Err.Description
    'Suppress diagnostic failures
        On Error Resume Next
    'Increment the non-lock failure counter
        Result.FailedCount = Result.FailedCount + 1
    'Refresh diagnostic context if it was not captured before the failure
        If Len(TargetAddress) = 0 Then
            If Not TargetCell Is Nothing Then
                TargetAddress = TargetCell.Address(False, False)
            End If
        End If
    'Refresh diagnostic context if it was not captured before the failure
        If Len(TargetSheetName) = 0 Then
            If Not TargetCell Is Nothing Then
                TargetSheetName = TargetCell.Worksheet.Name
            End If
        End If
    'Record the address behind this failure
        M_WriteBack_AppendAddress Result.FailedAddresses, Result.FailedCount, _
            TargetSheetName & "!" & TargetAddress
    'Write diagnostics to the Immediate Window
        Debug.Print PROC_NAME & ": suppressed error " & VBA.CStr(ErrorNumber) & _
            " while writing " & TargetSheetName & "!" & TargetAddress & _
            " - " & ErrorText
    'Return safe failure result
        M_WriteBack_TryWriteCell = False
    'Restore normal error handling
        On Error GoTo 0

End Function

Private Function M_WriteBack_GetPickedValue(ByVal ValueToWrite As Date) As Date

'
'-------------------------------------------------------------------------------
'                            GET PICKED WRITE VALUE
'-------------------------------------------------------------------------------
' PURPOSE
'   Validates the value prepared for Excel write-back and returns it
'
' WHY THIS EXISTS
'   Every write-back routine validates the value to write at one controlled
'   point before it reaches Excel
'
' INPUTS
'   ValueToWrite
'     The value the caller passed to M_WriteBack_Apply or
'     M_WriteBack_PopulateRange
'
' RETURNS
'   ValueToWrite, unchanged, as a VBA Date
'
'   The returned value may contain a time component when the caller prepared a
'   date-time value, such as through DP_Now
'
' BEHAVIOR
'   Rejects the zero-date sentinel
'   Preserves any time component of ValueToWrite
'   Validates the supported DatePicker year range
'   Returns the validated value
'
' ERROR POLICY
'   Raises a descriptive runtime error if the value is the zero-date sentinel
'   or outside the supported DatePicker year range
'
' DEPENDENCIES
'   DP_MIN_YEAR
'   DP_MAX_YEAR
'
' NOTES
'   ValueToWrite is a Date, not a Variant, so this routine does not test for
'   Null, Empty, Excel error values, or non-date values: those states cannot
'   exist in a Date variable
'
'   Calendar day selection and Today prepare date-only values upstream
'
'   Now prepares a date-time value upstream
'
' Author: Daniele Penza
' Updated: 2026-12-04
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME            As String = "M_WriteBack_GetPickedValue" 'Current procedure name

    Dim PickedValue            As Date         'Resolved DatePicker write value
    Dim PickedYear             As Long         'Resolved DatePicker write year
    Dim ErrorNumber            As Long         'Captured error number
    Dim ErrorDescription       As String       'Captured error description

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
    'Enable controlled error handling
        On Error GoTo ErrorHandler

'-------------------------------------------------------------------------------
' RESOLVE WRITE VALUE
'-------------------------------------------------------------------------------
    'Read the value passed by the caller
        PickedValue = ValueToWrite

'-------------------------------------------------------------------------------
' VALIDATE INITIALIZATION STATE
'-------------------------------------------------------------------------------
    'Reject the zero-date sentinel
        If PickedValue = 0 Then
            Err.Raise vbObjectError + 513, PROC_NAME, _
                "DatePicker write value has not been initialized."
        End If

'-------------------------------------------------------------------------------
' VALIDATE SUPPORTED YEAR RANGE
'-------------------------------------------------------------------------------
    'Resolve the write-value year
        PickedYear = VBA.Year(PickedValue)
    'Reject dates before the supported DatePicker year range
        If PickedYear < DP_MIN_YEAR Then
            Err.Raise vbObjectError + 514, PROC_NAME, _
                "DatePicker write value year is before the supported minimum year: " & _
                VBA.CStr(DP_MIN_YEAR)
        End If
    'Reject dates after the supported DatePicker year range
        If PickedYear > DP_MAX_YEAR Then
            Err.Raise vbObjectError + 515, PROC_NAME, _
                "DatePicker write value year is after the supported maximum year: " & _
                VBA.CStr(DP_MAX_YEAR)
        End If

'-------------------------------------------------------------------------------
' RETURN VALUE
'-------------------------------------------------------------------------------
    'Return the validated DatePicker write value
        M_WriteBack_GetPickedValue = PickedValue

'-------------------------------------------------------------------------------
' EXIT PROCEDURE
'-------------------------------------------------------------------------------
    'Exit before the error handler
        Exit Function

'-------------------------------------------------------------------------------
' ERROR HANDLER
'-------------------------------------------------------------------------------
ErrorHandler:
    'Capture the error number
        ErrorNumber = Err.Number

    'Capture the error description
        ErrorDescription = Err.Description

    'Raise a descriptive error to the caller
        Err.Raise ErrorNumber, PROC_NAME, _
            "DatePicker write value resolution failed: " & ErrorDescription

End Function
