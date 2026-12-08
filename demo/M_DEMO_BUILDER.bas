Attribute VB_Name = "M_DEMO_BUILDER"

Option Explicit
Option Private Module

'
'------------------------------------------------------------------------------
' MODULE: M_DEMO_BUILDER
'------------------------------------------------------------------------------
' PURPOSE
'   Builds the DatePicker demo sheets: fast-mode transaction around a build,
'   sheet creation and reset, the title / subtitle template, cell and band
'   formatting, demo tables and shape buttons.
'
' WHY THIS EXISTS
'   M_DP_DEMO composes the demo from these helpers so that every demo sheet
'   starts from the same baseline and a rebuild is repeatable. Keeping the
'   helpers apart from the composition keeps M_DP_DEMO about what the demo
'   shows, not how a sheet is drawn.
'
' INPUTS
'   None at module level
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Groups, in order:
'     - application state: DEMO_FastMode_* (#52 transaction)
'     - worksheet build / reset: DEMO_Sheet_*
'     - formatting: DEMO_SetRangeBorder, DEMO_Format_*, DEMO_Write_BandHeader
'     - tables: DEMO_Table_AppendRow, DEMO_Create_TableSection
'     - buttons: DEMO_Btn_*, DEMO_DEMOButton_NotAssigned
'     - private helpers
'
' ERROR POLICY
'   Public helpers validate their arguments and raise vbObjectError-based
'   errors with "M_DEMO_BUILDER.<procedure>" as the source. Only steps marked
'   best-effort suppress errors.
'
' DEPENDENCIES
'   Excel object model; Office shapes (msoShapeRoundedRectangle).
'   Consumers: demo/M_DP_DEMO.bas and the demo regression suites
'   demo/test/M_DEMO_TEST.bas.
'
' NOTES
'   Option Private Module: the Public procedures are project-internal and do
'   not appear in the Macros dialog. None of them is supported DatePicker API;
'   src/public-surface.json covers only the production modules.
'
'   Build operations default to ThisWorkbook unless the caller passes another
'   target workbook. Range / worksheet ownership is checked at the public
'   entry points.
'
'   Versioned with the project. See the VERSION file at the repository root.
'
' UPDATED
'   2026-12-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' PUBLIC CONSTANTS
'------------------------------------------------------------------------------
    'Colors other components read: M_DP_DEMO paints input cells, and the
    'regression harness checks the button fills
    Public Const DEMO_COLOR_INPUT_FILL              As Long = 13172735  'Pale yellow - editable input cell
    Public Const DEMO_COLOR_BUTTON_PRIMARY_FILL     As Long = &H3C70F2  'Blue - primary button
    Public Const DEMO_COLOR_BUTTON_SECONDARY_FILL   As Long = &HDCDCDC  'Light grey - secondary button

'------------------------------------------------------------------------------
' PRIVATE CONSTANTS
'------------------------------------------------------------------------------
    'Template bands and sheet tab
    Private Const DEMO_COLOR_TITLE_FILL             As Long = 0         'Black - title band
    Private Const DEMO_COLOR_TITLE_FONT             As Long = &HC0FF&   'Amber, RGB(255, 192, 0) - title text
    Private Const DEMO_COLOR_ACCENT                 As Long = 6568980   'Dark blue - subtitle band and sheet tab
    Private Const DEMO_COLOR_SUBTITLE_FONT          As Long = &HFFFFFF  'White - subtitle text

    'Cells, labels and table headers
    Private Const DEMO_COLOR_TEXT                   As Long = 0         'Black - label and output text
    Private Const DEMO_COLOR_BORDER                 As Long = 0         'Black - cell borders
    Private Const DEMO_COLOR_LABEL_FILL             As Long = 15787740  'Pale blue - label cell
    Private Const DEMO_COLOR_SUBHEADER_FILL         As Long = 13145700  'Blue - table header row
    Private Const DEMO_COLOR_SUBHEADER_FONT         As Long = &HFFFFFF  'White - table header text

    'Shape buttons
    Private Const DEMO_COLOR_BUTTON_PRIMARY_TEXT    As Long = &HFFFFFF  'White - primary button caption
    Private Const DEMO_COLOR_BUTTON_SECONDARY_TEXT  As Long = &H1A1A1A  'Near black - secondary button caption
    Private Const DEMO_COLOR_BUTTON_LINE            As Long = &H5A5A5A  'Grey, RGB(90, 90, 90) - button outline

'------------------------------------------------------------------------------
' PUBLIC TYPES
'------------------------------------------------------------------------------
    Public Type tDEMOFastModeState
        ScreenUpdating  As Boolean       'Saved Application.ScreenUpdating
        EnableEvents    As Boolean       'Saved Application.EnableEvents
        DisplayAlerts   As Boolean       'Saved Application.DisplayAlerts
        Calculation     As XlCalculation 'Saved Application.Calculation

        Captured        As Boolean       'True once every value above was captured
        Active          As Boolean       'True between a completed Begin and its End

        ScreenUpdatingApplied As Boolean 'True once fast mode changed ScreenUpdating
        EnableEventsApplied   As Boolean 'True once fast mode changed EnableEvents
        DisplayAlertsApplied  As Boolean 'True once fast mode changed DisplayAlerts
        CalculationApplied    As Boolean 'True once fast mode changed Calculation

        RestoreFailureCount   As Long    'Restorations End could not complete
        RestoreFailureDetail  As String  'First restoration failure End observed
        RollbackFailureCount  As Long    'Rollbacks a failed Begin could not complete
        RollbackFailureDetail As String  'First rollback failure that Begin observed
    End Type

'------------------------------------------------------------------------------
' PRIVATE STATE
'------------------------------------------------------------------------------
    'Two slots, because one transaction can need two failures: an entry that
    'fails and a rollback step that then also fails. A single slot is consumed by
    'the entry fault and the rollback never sees one
    Private mDEMO_FastModeFaultStep(0 To 1)   As String   'Fast-mode boundaries armed to fail
    Private mDEMO_FastModeFaultNumber(0 To 1) As Long     'Error numbers those boundaries report

'------------------------------------------------------------------------------
' PRIVATE TYPES
'------------------------------------------------------------------------------
    Private Type tSheetProtectionState
        WasProtected                As Boolean       'TRUE when the sheet was protected on entry

        ProtectDrawingObjects       As Boolean       'Original DrawingObjects protection flag
        ProtectContents             As Boolean       'Original Contents protection flag
        ProtectScenarios            As Boolean       'Original Scenarios protection flag

        AllowFormattingCells        As Boolean       'Original AllowFormattingCells flag
        AllowFormattingColumns      As Boolean       'Original AllowFormattingColumns flag
        AllowFormattingRows         As Boolean       'Original AllowFormattingRows flag

        AllowInsertingColumns       As Boolean       'Original AllowInsertingColumns flag
        AllowInsertingRows          As Boolean       'Original AllowInsertingRows flag
        AllowInsertingHyperlinks    As Boolean       'Original AllowInsertingHyperlinks flag

        AllowDeletingColumns        As Boolean       'Original AllowDeletingColumns flag
        AllowDeletingRows           As Boolean       'Original AllowDeletingRows flag

        AllowSorting                As Boolean       'Original AllowSorting flag
        AllowFiltering              As Boolean       'Original AllowFiltering flag
        AllowUsingPivotTables       As Boolean       'Original AllowUsingPivotTables flag
    End Type

'------------------------------------------------------------------------------
'
'                              APPLICATION STATE
'
'------------------------------------------------------------------------------

Public Sub DEMO_FastMode_Begin( _
    ByRef StateOut As tDEMOFastModeState)
'
'------------------------------------------------------------------------------
'                               BEGIN FAST MODE
'------------------------------------------------------------------------------
' PURPOSE
'   Captures the current Excel Application state and switches Excel into a
'   reduced-noise fast mode suitable for sheet-building operations.
'
' WHY THIS EXISTS
'   DEMO-sheet builders often repeat the same Application-state pattern:
'     - save current state
'     - reduce UI noise
'     - restore later
'
'   Centralizing that pattern reduces duplication and lowers the risk of
'   incomplete cleanup.
'
' INPUTS
'   StateOut
'     Output structure that receives the saved Application state.
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Refuses re-entry on a record that is still active, resets the record,
'   captures ScreenUpdating, EnableEvents, DisplayAlerts and Calculation before
'   the first mutation, then applies the reduced-noise settings, recording each
'   property it actually changed
'
' ERROR POLICY
'   Entry is a transaction. A failure partway through rolls back every property
'   already applied, leaves the record inert, and re-raises the original failure
'   rather than anything rollback reported
'
' DEPENDENCIES
'   Excel Application object
'   DEMO_FastMode_RaiseIfFault
'   DEMO_FastMode_Rollback* helpers
'
' NOTES
'   Capture happens once, before any mutation. Capturing and applying property
'   by property would record values fast mode had itself just written, and End
'   would then restore fast mode instead of the caller's state
'
'   The re-entry guard is record-local. A module-level lock would let a run that
'   was abandoned before End leave the builder permanently unusable
'
' UPDATED
'   2026-12-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME As String = "M_DEMO_BUILDER.DEMO_FastMode_Begin"

    Dim SavedErrNumber      As Long     'Original failure number
    Dim SavedErrDescription As String   'Original failure description

'------------------------------------------------------------------------------
' REFUSE RE-ENTRY ON AN ACTIVE RECORD
'------------------------------------------------------------------------------
    'A second Begin into a record that is still active would capture the values
    'fast mode itself applied and store them as the caller's originals, so End
    'would restore the wrong state. The guard is record-local on purpose: an
    'abandoned record is a dead local variable and can never lock out a later run
        If StateOut.Active Then
            Err.Raise vbObjectError + 2801, PROC_NAME, _
                "Fast mode is already active for this state record"
        End If

'------------------------------------------------------------------------------
' RESET THE RECORD
'------------------------------------------------------------------------------
    'Never let a reused record carry applied flags or failures from last time
        StateOut.Captured = False
        StateOut.ScreenUpdatingApplied = False
        StateOut.EnableEventsApplied = False
        StateOut.DisplayAlertsApplied = False
        StateOut.CalculationApplied = False
        StateOut.RestoreFailureCount = 0
        StateOut.RestoreFailureDetail = VBA.vbNullString
        StateOut.RollbackFailureCount = 0
        StateOut.RollbackFailureDetail = VBA.vbNullString

'------------------------------------------------------------------------------
' CAPTURE CURRENT STATE
'------------------------------------------------------------------------------
    'Any failure from here on must undo whatever was already applied
        On Error GoTo BeginFailed
    'Capture every value before the first mutation. Capturing and applying one
    'property at a time would record a value fast mode had already changed
        DEMO_FastMode_RaiseIfFault "Capture.ScreenUpdating"
        StateOut.ScreenUpdating = Application.ScreenUpdating
        DEMO_FastMode_RaiseIfFault "Capture.EnableEvents"
        StateOut.EnableEvents = Application.EnableEvents
        DEMO_FastMode_RaiseIfFault "Capture.DisplayAlerts"
        StateOut.DisplayAlerts = Application.DisplayAlerts
        DEMO_FastMode_RaiseIfFault "Capture.Calculation"
        StateOut.Calculation = Application.Calculation
    'A capture that failed leaves nothing applied, so the record stays inert and
    'the failure reaches the caller without any rollback being needed
        StateOut.Captured = True

'------------------------------------------------------------------------------
' APPLY FAST MODE
'------------------------------------------------------------------------------
    'Each property records that it was applied, so rollback and restoration touch
    'only what this call actually changed
        DEMO_FastMode_RaiseIfFault "Begin.ScreenUpdating"
        Application.ScreenUpdating = False
        StateOut.ScreenUpdatingApplied = True

        DEMO_FastMode_RaiseIfFault "Begin.EnableEvents"
        Application.EnableEvents = False
        StateOut.EnableEventsApplied = True

        DEMO_FastMode_RaiseIfFault "Begin.DisplayAlerts"
        Application.DisplayAlerts = False
        StateOut.DisplayAlertsApplied = True

        DEMO_FastMode_RaiseIfFault "Begin.Calculation"
        Application.Calculation = xlCalculationManual
        StateOut.CalculationApplied = True

'------------------------------------------------------------------------------
' ARM THE RECORD
'------------------------------------------------------------------------------
    'Only a fully applied fast mode is active, so a caller that never reaches End
    'after a failed Begin has nothing left to restore
        StateOut.Active = True

'------------------------------------------------------------------------------
' EXIT PROCEDURE
'------------------------------------------------------------------------------
    'Exit before the failure handler
        Exit Sub

'------------------------------------------------------------------------------
' ERROR HANDLER
'------------------------------------------------------------------------------
BeginFailed:
    'Capture the original failure before any rollback can replace it
        SavedErrNumber = Err.Number
        SavedErrDescription = Err.Description
    'Undo only what this call applied, in reverse order. Rollback runs suppressed
    'so one failed restoration cannot prevent the rest, and so a rollback failure
    'can never displace the failure that caused it
        DEMO_FastMode_RollbackCalculation StateOut
        DEMO_FastMode_RollbackDisplayAlerts StateOut
        DEMO_FastMode_RollbackEnableEvents StateOut
        DEMO_FastMode_RollbackScreenUpdating StateOut
    'Leave the record inert. A failed Begin owns nothing
        StateOut.Active = False
        StateOut.Captured = False
        StateOut.ScreenUpdatingApplied = False
        StateOut.EnableEventsApplied = False
        StateOut.DisplayAlertsApplied = False
        StateOut.CalculationApplied = False
    'Restore normal error handling
        On Error GoTo 0
    'Re-raise the failure that stopped the entry, not whatever rollback reported
        Err.Raise SavedErrNumber, PROC_NAME, SavedErrDescription

End Sub

Public Sub DEMO_FastMode_End( _
    ByRef StateIn As tDEMOFastModeState)
'
'------------------------------------------------------------------------------
'                                END FAST MODE
'------------------------------------------------------------------------------
' PURPOSE
'   Restores a previously saved Excel Application state.
'
' WHY THIS EXISTS
'   This is the cleanup companion to DEMO_FastMode_Begin.
'
' INPUTS
'   StateIn
'     Previously captured Application-state snapshot.
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Exits silently on a record that captured nothing, then restores each
'   property this record actually changed, independently of the others, and
'   releases the record
'
' ERROR POLICY
'   Never raises outward. Every restoration is attempted even after an earlier
'   one fails, and failures are counted in the record rather than suppressed
'   silently
'
' DEPENDENCIES
'   Excel Application object
'   DEMO_FastMode_Restore* helpers
'
' NOTES
'   Safe to call after a failed Begin and safe to call twice. A failed Begin has
'   already rolled itself back and left the record inert
'
'   RestoreFailureCount and RestoreFailureDetail survive the release, so a
'   caller can report an incomplete restoration instead of assuming the
'   Application was returned to its captured state
'
' UPDATED
'   2026-09-17
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' EXIT ON AN INERT RECORD
'------------------------------------------------------------------------------
    'A record that never captured anything has nothing to restore. This makes End
    'safe to call after a failed Begin, and safe to call twice
        If Not StateIn.Captured Then
            StateIn.Active = False
            Exit Sub
        End If

'------------------------------------------------------------------------------
' RESTORE SAVED STATE
'------------------------------------------------------------------------------
    'Every restoration is attempted independently. One that fails must not
    'prevent the others, because a half-restored Application is worse than a
    'single property left wrong
        DEMO_FastMode_RestoreScreenUpdating StateIn
        DEMO_FastMode_RestoreEnableEvents StateIn
        DEMO_FastMode_RestoreDisplayAlerts StateIn
        DEMO_FastMode_RestoreCalculation StateIn

'------------------------------------------------------------------------------
' RELEASE THE RECORD
'------------------------------------------------------------------------------
    'The record no longer owns any Application state. The failure count and its
    'detail survive so the caller can report an incomplete restoration
        StateIn.Active = False
        StateIn.Captured = False
        StateIn.ScreenUpdatingApplied = False
        StateIn.EnableEventsApplied = False
        StateIn.DisplayAlertsApplied = False
        StateIn.CalculationApplied = False

End Sub

Private Sub DEMO_FastMode_RecordRestoreFailure( _
    ByRef StateIn As tDEMOFastModeState, _
    ByVal StepName As String, _
    ByVal ErrorNumber As Long, _
    ByVal ErrorDescription As String)
'
'------------------------------------------------------------------------------
'                         RECORD A FAILED RESTORATION
'------------------------------------------------------------------------------
' PURPOSE
'   Counts a restoration End could not complete and keeps the first detail
'
' WHY THIS EXISTS
'   End suppresses its own errors so every restoration is attempted. Without an
'   explicit record, a suppressed failure would leave the caller believing the
'   Application was fully restored
'
' INPUTS
'   StateIn
'     Record being released
'
'   StepName
'     Property that could not be restored
'
'   ErrorNumber, ErrorDescription
'     What the restoration reported
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Increments the count and stores the detail when none is stored yet
'
' ERROR POLICY
'   Cannot raise
'
' DEPENDENCIES
'   None
'
' NOTES
'   Only the first detail is kept. The count carries the rest, and the earliest
'   failure is the one that explains the others
'
' UPDATED
'   2026-09-17
'------------------------------------------------------------------------------

    'Count every restoration that did not complete
        StateIn.RestoreFailureCount = StateIn.RestoreFailureCount + 1
    'Keep the first detail only
        If VBA.LenB(StateIn.RestoreFailureDetail) = 0 Then
            StateIn.RestoreFailureDetail = StepName & " | Error=" & _
                VBA.CStr(ErrorNumber) & " | " & ErrorDescription
        End If

End Sub

Private Sub DEMO_FastMode_RestoreScreenUpdating(ByRef StateIn As tDEMOFastModeState)

'
'------------------------------------------------------------------------------
'                           RESTORE SCREEN UPDATING
'------------------------------------------------------------------------------
' PURPOSE
'   Restores Application.ScreenUpdating when fast mode changed it
'
' WHY THIS EXISTS
'   Each property is restored by its own routine so a failure in one cannot
'   abandon the others, which is what a single suppressed block would do
'
' INPUTS
'   StateIn
'     Record holding the captured value and the applied flag
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Restores the captured value and records a failure when it does not take
'
' ERROR POLICY
'   Never raises outward
'
' DEPENDENCIES
'   DEMO_FastMode_RaiseIfFault
'   DEMO_FastMode_RecordRestoreFailure
'
' NOTES
'   A property fast mode never applied is left alone. Restoring it would write a
'   captured value over a change the caller made deliberately
'
' UPDATED
'   2026-09-17
'------------------------------------------------------------------------------

    'Skip a property this record never changed
        If Not StateIn.ScreenUpdatingApplied Then Exit Sub
    'Attempt the restoration without letting it stop the rest
        On Error Resume Next
        Err.Clear
        DEMO_FastMode_RaiseIfFault "End.ScreenUpdating"
        If Err.Number = 0 Then Application.ScreenUpdating = StateIn.ScreenUpdating
    'Record a restoration that did not complete
        If Err.Number <> 0 Then
            DEMO_FastMode_RecordRestoreFailure StateIn, "ScreenUpdating", _
                Err.Number, Err.Description
        End If
        Err.Clear
        On Error GoTo 0

End Sub

Private Sub DEMO_FastMode_RestoreEnableEvents(ByRef StateIn As tDEMOFastModeState)

'
'------------------------------------------------------------------------------
'                            RESTORE ENABLE EVENTS
'------------------------------------------------------------------------------
' PURPOSE
'   Restores Application.EnableEvents when fast mode changed it
'
' WHY THIS EXISTS
'   See DEMO_FastMode_RestoreScreenUpdating. Each property restores independently
'
' INPUTS
'   StateIn
'     Record holding the captured value and the applied flag
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Restores the captured value and records a failure when it does not take
'
' ERROR POLICY
'   Never raises outward
'
' DEPENDENCIES
'   DEMO_FastMode_RaiseIfFault
'   DEMO_FastMode_RecordRestoreFailure
'
' NOTES
'   EnableEvents is the property whose loss is least visible and most damaging:
'   a caller left with events off sees no error, only a workbook that has
'   silently stopped reacting
'
' UPDATED
'   2026-09-17
'------------------------------------------------------------------------------

    'Skip a property this record never changed
        If Not StateIn.EnableEventsApplied Then Exit Sub
    'Attempt the restoration without letting it stop the rest
        On Error Resume Next
        Err.Clear
        DEMO_FastMode_RaiseIfFault "End.EnableEvents"
        If Err.Number = 0 Then Application.EnableEvents = StateIn.EnableEvents
    'Record a restoration that did not complete
        If Err.Number <> 0 Then
            DEMO_FastMode_RecordRestoreFailure StateIn, "EnableEvents", _
                Err.Number, Err.Description
        End If
        Err.Clear
        On Error GoTo 0

End Sub

Private Sub DEMO_FastMode_RestoreDisplayAlerts(ByRef StateIn As tDEMOFastModeState)

'
'------------------------------------------------------------------------------
'                            RESTORE DISPLAY ALERTS
'------------------------------------------------------------------------------
' PURPOSE
'   Restores Application.DisplayAlerts when fast mode changed it
'
' WHY THIS EXISTS
'   See DEMO_FastMode_RestoreScreenUpdating. Each property restores independently
'
' INPUTS
'   StateIn
'     Record holding the captured value and the applied flag
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Restores the captured value and records a failure when it does not take
'
' ERROR POLICY
'   Never raises outward
'
' DEPENDENCIES
'   DEMO_FastMode_RaiseIfFault
'   DEMO_FastMode_RecordRestoreFailure
'
' NOTES
'   A caller left with alerts suppressed loses every confirmation prompt,
'   including the one that guards a worksheet deletion
'
' UPDATED
'   2026-09-17
'------------------------------------------------------------------------------

    'Skip a property this record never changed
        If Not StateIn.DisplayAlertsApplied Then Exit Sub
    'Attempt the restoration without letting it stop the rest
        On Error Resume Next
        Err.Clear
        DEMO_FastMode_RaiseIfFault "End.DisplayAlerts"
        If Err.Number = 0 Then Application.DisplayAlerts = StateIn.DisplayAlerts
    'Record a restoration that did not complete
        If Err.Number <> 0 Then
            DEMO_FastMode_RecordRestoreFailure StateIn, "DisplayAlerts", _
                Err.Number, Err.Description
        End If
        Err.Clear
        On Error GoTo 0

End Sub

Private Sub DEMO_FastMode_RestoreCalculation(ByRef StateIn As tDEMOFastModeState)

'
'------------------------------------------------------------------------------
'                             RESTORE CALCULATION
'------------------------------------------------------------------------------
' PURPOSE
'   Restores Application.Calculation when fast mode changed it
'
' WHY THIS EXISTS
'   See DEMO_FastMode_RestoreScreenUpdating. Each property restores independently
'
' INPUTS
'   StateIn
'     Record holding the captured value and the applied flag
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Restores the captured value and records a failure when it does not take
'
' ERROR POLICY
'   Never raises outward
'
' DEPENDENCIES
'   DEMO_FastMode_RaiseIfFault
'   DEMO_FastMode_RecordRestoreFailure
'
' NOTES
'   Calculation is restored last because setting it can trigger a recalculation,
'   and the other three properties should already be back to the caller's values
'   when that happens
'
' UPDATED
'   2026-09-17
'------------------------------------------------------------------------------

    'Skip a property this record never changed
        If Not StateIn.CalculationApplied Then Exit Sub
    'Attempt the restoration without letting it stop the rest
        On Error Resume Next
        Err.Clear
        DEMO_FastMode_RaiseIfFault "End.Calculation"
        If Err.Number = 0 Then Application.Calculation = StateIn.Calculation
    'Record a restoration that did not complete
        If Err.Number <> 0 Then
            DEMO_FastMode_RecordRestoreFailure StateIn, "Calculation", _
                Err.Number, Err.Description
        End If
        Err.Clear
        On Error GoTo 0

End Sub

Private Sub DEMO_FastMode_RaiseIfFault(ByVal StepName As String)

'
'------------------------------------------------------------------------------
'                      RAISE AN INJECTED FAST-MODE FAULT
'------------------------------------------------------------------------------
' PURPOSE
'   Raises an armed fault for one fast-mode boundary and consumes it
'
' WHY THIS EXISTS
'   Neither an Application property assignment nor its restoration can be made to
'   fail by any ordinary input, so without a seam the rollback and the
'   independent-restore logic would only ever run during a real defect
'
' INPUTS
'   StepName
'     Boundary being entered, for example Begin.DisplayAlerts or End.EnableEvents
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Raises the armed number when the step matches, and disarms as it does so
'
' ERROR POLICY
'   Deliberately raises when a fault fires. The caller decides what that means
'
' DEPENDENCIES
'   mDEMO_FastModeFaultStep
'   mDEMO_FastModeFaultNumber
'
' NOTES
'   Each slot is one-shot: the matched slot is cleared as its fault is raised, so
'   an armed fault cannot affect a second boundary or leak into a later suite
'
'   Only the matched slot is consumed. A fault armed for a later boundary, such
'   as a rollback step, survives the one that fires first. That is what lets a
'   single transaction fail at entry and then fail again while rolling back
'
'   The comparison is binary, so a step name differing only in case does not
'   match
'
' UPDATED
'   2026-09-17
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME As String = "M_DEMO_BUILDER.DEMO_FastMode_RaiseIfFault"

    Dim FaultNumber As Long     'Armed number being consumed
    Dim SlotIndex   As Long     'Slot being examined
    Dim MatchedSlot As Long     'Slot holding this boundary, or -1

'------------------------------------------------------------------------------
' CONSUME AND RAISE
'------------------------------------------------------------------------------
    'Find the slot armed for this boundary, if any
        MatchedSlot = -1
        For SlotIndex = LBound(mDEMO_FastModeFaultStep) To UBound(mDEMO_FastModeFaultStep)
            If VBA.LenB(mDEMO_FastModeFaultStep(SlotIndex)) > 0 Then
                If VBA.StrComp(mDEMO_FastModeFaultStep(SlotIndex), StepName, _
                    vbBinaryCompare) = 0 Then
                    MatchedSlot = SlotIndex
                    Exit For
                End If
            End If
        Next SlotIndex
    'Exit when nothing is armed for this boundary
        If MatchedSlot < 0 Then Exit Sub
    'Consume only the matched slot, leaving any other armed fault in place
        FaultNumber = mDEMO_FastModeFaultNumber(MatchedSlot)
        mDEMO_FastModeFaultStep(MatchedSlot) = VBA.vbNullString
        mDEMO_FastModeFaultNumber(MatchedSlot) = 0
    'Raise the injected failure
        Err.Raise FaultNumber, "DEMO_FastMode_TestFault", _
            "Injected fast-mode failure at " & StepName

End Sub

Public Sub DEMO_FastMode_Test_ArmFault( _
    ByVal StepName As String, _
    ByVal ErrorNumber As Long)
'
'------------------------------------------------------------------------------
'                            ARM A FAST-MODE FAULT
'------------------------------------------------------------------------------
' PURPOSE
'   Arms a one-shot fault for one fast-mode boundary
'
' WHY THIS EXISTS
'   The regression must be able to fail entry partway through and fail a single
'   restoration, neither of which can be produced by ordinary input
'
' INPUTS
'   StepName
'     Boundary to fail; an empty string disarms every slot
'
'   ErrorNumber
'     Error number that boundary reports
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Stores the armed step and number
'
' ERROR POLICY
'   Cannot raise
'
' DEPENDENCIES
'   mDEMO_FastModeFaultStep
'   mDEMO_FastModeFaultNumber
'
' NOTES
'   Two faults can be armed at once, which is what a compound case needs: an
'   entry boundary and a rollback boundary that fires while the entry failure is
'   being undone. A single slot is consumed by the entry fault and the rollback
'   never sees one
'
'   Public only because the regression harness is a separate module. It takes
'   arguments, so it does not appear in the macro dialog. It is demo test
'   infrastructure, not supported API; src/public-surface.json covers only the
'   production modules
'
' UPDATED
'   2026-09-17
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME As String = "M_DEMO_BUILDER.DEMO_FastMode_Test_ArmFault"

    Dim SlotIndex As Long   'Slot being filled

'------------------------------------------------------------------------------
' ARM THE BOUNDARY
'------------------------------------------------------------------------------
    'An empty name disarms every slot
        If VBA.LenB(StepName) = 0 Then
            For SlotIndex = LBound(mDEMO_FastModeFaultStep) To UBound(mDEMO_FastModeFaultStep)
                mDEMO_FastModeFaultStep(SlotIndex) = VBA.vbNullString
                mDEMO_FastModeFaultNumber(SlotIndex) = 0
            Next SlotIndex
            Exit Sub
        End If
    'Store the boundary in the first free slot
        For SlotIndex = LBound(mDEMO_FastModeFaultStep) To UBound(mDEMO_FastModeFaultStep)
            If VBA.LenB(mDEMO_FastModeFaultStep(SlotIndex)) = 0 Then
                mDEMO_FastModeFaultStep(SlotIndex) = StepName
                mDEMO_FastModeFaultNumber(SlotIndex) = ErrorNumber
                Exit Sub
            End If
        Next SlotIndex
    'Both slots are taken. Replace the oldest rather than silently ignoring the
    'request, so a test that arms three faults fails visibly instead of quietly
    'running with the first two
        mDEMO_FastModeFaultStep(LBound(mDEMO_FastModeFaultStep)) = StepName
        mDEMO_FastModeFaultNumber(LBound(mDEMO_FastModeFaultNumber)) = ErrorNumber

End Sub

Private Sub DEMO_FastMode_RecordRollbackFailure( _
    ByRef StateIn As tDEMOFastModeState, _
    ByVal StepName As String, _
    ByVal ErrorNumber As Long, _
    ByVal ErrorDescription As String)
'
'------------------------------------------------------------------------------
'                           RECORD A FAILED ROLLBACK
'------------------------------------------------------------------------------
' PURPOSE
'   Counts a rollback a failed entry could not complete and keeps the first detail
'
' WHY THIS EXISTS
'   Rollback runs suppressed so one failure cannot abandon the rest, and so it can
'   never displace the failure that caused it. Suppression without a record would
'   leave the caller believing entry had undone itself cleanly
'
' INPUTS
'   StateIn
'     Record being rolled back
'
'   StepName
'     Property that could not be rolled back
'
'   ErrorNumber, ErrorDescription
'     What the rollback reported
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Increments the rollback count and stores the detail when none is stored yet
'
' ERROR POLICY
'   Cannot raise
'
' DEPENDENCIES
'   None
'
' NOTES
'   Kept separate from the restore accounting. A rollback failure and a
'   restoration failure happen on different paths and mean different things: one
'   says entry could not undo itself, the other says exit could not put the
'   caller's state back
'
' UPDATED
'   2026-09-17
'------------------------------------------------------------------------------

    'Count every rollback that did not complete
        StateIn.RollbackFailureCount = StateIn.RollbackFailureCount + 1
    'Keep the first detail only
        If VBA.LenB(StateIn.RollbackFailureDetail) = 0 Then
            StateIn.RollbackFailureDetail = StepName & " | Error=" & _
                VBA.CStr(ErrorNumber) & " | " & ErrorDescription
        End If

End Sub

Private Sub DEMO_FastMode_RollbackScreenUpdating(ByRef StateIn As tDEMOFastModeState)

'
'------------------------------------------------------------------------------
'                          ROLL BACK SCREEN UPDATING
'------------------------------------------------------------------------------
' PURPOSE
'   Undoes this entry's ScreenUpdating change after a failed Begin
'
' WHY THIS EXISTS
'   Each property rolls back through its own routine so one failure cannot
'   abandon the others, and so the failure is recorded rather than suppressed
'
' INPUTS
'   StateIn
'     Record holding the captured value and the applied flag
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Restores the captured value and records a rollback failure when it does not
'   take
'
' ERROR POLICY
'   Never raises outward. A rollback failure must never displace the entry
'   failure that caused the rollback
'
' DEPENDENCIES
'   DEMO_FastMode_RaiseIfFault
'   DEMO_FastMode_RecordRollbackFailure
'
' NOTES
'   A property this entry never applied is left alone
'
' UPDATED
'   2026-09-17
'------------------------------------------------------------------------------

    'Skip a property this entry never changed
        If Not StateIn.ScreenUpdatingApplied Then Exit Sub
    'Attempt the rollback without letting it stop the rest
        On Error Resume Next
        Err.Clear
        DEMO_FastMode_RaiseIfFault "Rollback.ScreenUpdating"
        If Err.Number = 0 Then Application.ScreenUpdating = StateIn.ScreenUpdating
    'Record a rollback that did not complete
        If Err.Number <> 0 Then
            DEMO_FastMode_RecordRollbackFailure StateIn, "ScreenUpdating", _
                Err.Number, Err.Description
        End If
        Err.Clear
        On Error GoTo 0

End Sub

Private Sub DEMO_FastMode_RollbackEnableEvents(ByRef StateIn As tDEMOFastModeState)

'
'------------------------------------------------------------------------------
'                           ROLL BACK ENABLE EVENTS
'------------------------------------------------------------------------------
' PURPOSE
'   Undoes this entry's EnableEvents change after a failed Begin
'
' WHY THIS EXISTS
'   See DEMO_FastMode_RollbackScreenUpdating. Each property rolls back
'   independently
'
' INPUTS
'   StateIn
'     Record holding the captured value and the applied flag
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Restores the captured value and records a rollback failure when it does not
'   take
'
' ERROR POLICY
'   Never raises outward
'
' DEPENDENCIES
'   DEMO_FastMode_RaiseIfFault
'   DEMO_FastMode_RecordRollbackFailure
'
' NOTES
'   This is the property whose loss is least visible: a caller left with events
'   off sees no error, only a workbook that has stopped reacting
'
' UPDATED
'   2026-09-17
'------------------------------------------------------------------------------

    'Skip a property this entry never changed
        If Not StateIn.EnableEventsApplied Then Exit Sub
    'Attempt the rollback without letting it stop the rest
        On Error Resume Next
        Err.Clear
        DEMO_FastMode_RaiseIfFault "Rollback.EnableEvents"
        If Err.Number = 0 Then Application.EnableEvents = StateIn.EnableEvents
    'Record a rollback that did not complete
        If Err.Number <> 0 Then
            DEMO_FastMode_RecordRollbackFailure StateIn, "EnableEvents", _
                Err.Number, Err.Description
        End If
        Err.Clear
        On Error GoTo 0

End Sub

Private Sub DEMO_FastMode_RollbackDisplayAlerts(ByRef StateIn As tDEMOFastModeState)

'
'------------------------------------------------------------------------------
'                           ROLL BACK DISPLAY ALERTS
'------------------------------------------------------------------------------
' PURPOSE
'   Undoes this entry's DisplayAlerts change after a failed Begin
'
' WHY THIS EXISTS
'   See DEMO_FastMode_RollbackScreenUpdating. Each property rolls back
'   independently
'
' INPUTS
'   StateIn
'     Record holding the captured value and the applied flag
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Restores the captured value and records a rollback failure when it does not
'   take
'
' ERROR POLICY
'   Never raises outward
'
' DEPENDENCIES
'   DEMO_FastMode_RaiseIfFault
'   DEMO_FastMode_RecordRollbackFailure
'
' NOTES
'   A caller left with alerts suppressed loses every confirmation prompt,
'   including the one that guards a worksheet deletion
'
' UPDATED
'   2026-09-17
'------------------------------------------------------------------------------

    'Skip a property this entry never changed
        If Not StateIn.DisplayAlertsApplied Then Exit Sub
    'Attempt the rollback without letting it stop the rest
        On Error Resume Next
        Err.Clear
        DEMO_FastMode_RaiseIfFault "Rollback.DisplayAlerts"
        If Err.Number = 0 Then Application.DisplayAlerts = StateIn.DisplayAlerts
    'Record a rollback that did not complete
        If Err.Number <> 0 Then
            DEMO_FastMode_RecordRollbackFailure StateIn, "DisplayAlerts", _
                Err.Number, Err.Description
        End If
        Err.Clear
        On Error GoTo 0

End Sub

Private Sub DEMO_FastMode_RollbackCalculation(ByRef StateIn As tDEMOFastModeState)

'
'------------------------------------------------------------------------------
'                            ROLL BACK CALCULATION
'------------------------------------------------------------------------------
' PURPOSE
'   Undoes this entry's Calculation change after a failed Begin
'
' WHY THIS EXISTS
'   See DEMO_FastMode_RollbackScreenUpdating. Each property rolls back
'   independently
'
' INPUTS
'   StateIn
'     Record holding the captured value and the applied flag
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Restores the captured value and records a rollback failure when it does not
'   take
'
' ERROR POLICY
'   Never raises outward
'
' DEPENDENCIES
'   DEMO_FastMode_RaiseIfFault
'   DEMO_FastMode_RecordRollbackFailure
'
' NOTES
'   Rollback runs in reverse application order, so Calculation is undone first.
'   Setting it can trigger a recalculation, and doing that while the other three
'   are still at fast-mode values is the least disruptive point
'
' UPDATED
'   2026-09-17
'------------------------------------------------------------------------------

    'Skip a property this entry never changed
        If Not StateIn.CalculationApplied Then Exit Sub
    'Attempt the rollback without letting it stop the rest
        On Error Resume Next
        Err.Clear
        DEMO_FastMode_RaiseIfFault "Rollback.Calculation"
        If Err.Number = 0 Then Application.Calculation = StateIn.Calculation
    'Record a rollback that did not complete
        If Err.Number <> 0 Then
            DEMO_FastMode_RecordRollbackFailure StateIn, "Calculation", _
                Err.Number, Err.Description
        End If
        Err.Clear
        On Error GoTo 0

End Sub

Public Function DEMO_FastMode_ResolveFailure( _
    ByVal PrimaryNumber As Long, _
    ByVal PrimaryDescription As String, _
    ByRef State As tDEMOFastModeState, _
    ByRef ResolvedNumber As Long, _
    ByRef ResolvedDescription As String) As Boolean
'
'------------------------------------------------------------------------------
'                   RESOLVE THE FAST-MODE OPERATION OUTCOME
'------------------------------------------------------------------------------
' PURPOSE
'   Decides whether an operation that used fast mode must report failure, and
'   with which error
'
' WHY THIS EXISTS
'   The transaction recorded rollback and restoration failures in the record, and
'   nothing read them. A build that succeeded while Excel was left with
'   EnableEvents off still returned success, which is the failure #52 exists to
'   prevent
'
'   A successfully constructed demo sheet does not outweigh leaving Excel with
'   events off, calculation manual or alerts suppressed. The sheet may stay
'   visible and correct; the operation is still a failure
'
' INPUTS
'   PrimaryNumber
'     Error number that stopped the operation, or zero
'
'   PrimaryDescription
'     Causal description of that failure
'
'   State
'     Fast-mode record carrying any rollback and restoration failures
'
'   ResolvedNumber
'     Receives the number the caller must raise
'
'   ResolvedDescription
'     Receives the description the caller must raise
'
' RETURNS
'   False when the operation genuinely succeeded. True when the caller must raise
'
' BEHAVIOR
'   A primary failure is always reported unchanged in number and cause, with any
'   cleanup evidence appended as secondary detail. With no primary failure but an
'   incomplete restoration, reports a dedicated fast-mode cleanup error naming
'   the properties involved
'
' ERROR POLICY
'   Pure. Reads no Application state, writes none, touches no Err object and
'   reports nothing
'
' DEPENDENCIES
'   None
'
' NOTES
'   The primary error number is never replaced. That is the same rule #48 imposed
'   on the write-back handlers and #50 on the lifecycle transaction: cleanup
'   evidence is secondary to the failure that caused the cleanup
'
'   Rollback failures accompany a primary Begin failure by construction, so they
'   normally appear in the appended branch rather than alone
'
' UPDATED
'   2026-09-17
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME As String = "M_DEMO_BUILDER.DEMO_FastMode_ResolveFailure"

    Dim CleanupEvidence As String   'Secondary rollback and restoration detail

'------------------------------------------------------------------------------
' BUILD THE CLEANUP EVIDENCE
'------------------------------------------------------------------------------
    'Assume nothing needs reporting
        ResolvedNumber = 0
        ResolvedDescription = VBA.vbNullString
        DEMO_FastMode_ResolveFailure = False
    'Collect whatever the transaction could not complete
        If State.RollbackFailureCount > 0 Then
            CleanupEvidence = "Fast-mode rollback incomplete (" & _
                VBA.CStr(State.RollbackFailureCount) & "): " & _
                State.RollbackFailureDetail
        End If
        If State.RestoreFailureCount > 0 Then
            If VBA.LenB(CleanupEvidence) > 0 Then
                CleanupEvidence = CleanupEvidence & " | "
            End If
            CleanupEvidence = CleanupEvidence & "Fast-mode restoration incomplete (" & _
                VBA.CStr(State.RestoreFailureCount) & "): " & _
                State.RestoreFailureDetail
        End If

'------------------------------------------------------------------------------
' A PRIMARY FAILURE IS REPORTED UNCHANGED
'------------------------------------------------------------------------------
    'The number and the cause survive. Cleanup evidence is appended, never
    'substituted
        If PrimaryNumber <> 0 Then
            ResolvedNumber = PrimaryNumber
            ResolvedDescription = PrimaryDescription
            If VBA.LenB(CleanupEvidence) > 0 Then
                ResolvedDescription = ResolvedDescription & " | " & CleanupEvidence
            End If
            DEMO_FastMode_ResolveFailure = True
            Exit Function
        End If

'------------------------------------------------------------------------------
' A CLEAN BUILD WITH UNRESTORED STATE IS STILL A FAILURE
'------------------------------------------------------------------------------
    'Excel left in fast mode is not a successful operation, however good the
    'sheet looks
        If VBA.LenB(CleanupEvidence) > 0 Then
            ResolvedNumber = vbObjectError + 2802
            ResolvedDescription = "The operation completed but Excel Application " & _
                "state was not fully restored. " & CleanupEvidence
            DEMO_FastMode_ResolveFailure = True
        End If

End Function

'------------------------------------------------------------------------------
'
'                           WORKSHEET BUILD / RESET
'
'------------------------------------------------------------------------------

Private Function DEMO_Sheet_GetOrCreate( _
    ByVal Wb As Workbook, _
    ByVal SheetName As String) _
    As Worksheet
'
'------------------------------------------------------------------------------
'                             GET OR CREATE SHEET
'------------------------------------------------------------------------------
' PURPOSE
'   Returns an existing worksheet by name, or creates it if missing.
'
' WHY THIS EXISTS
'   The DEMO builder needs repeatable access to a known set of sheets while
'   remaining safe to run on a fresh workbook or a partially prepared workbook.
'
' INPUTS
'   WB
'     Target workbook.
'
'   SheetName
'     Required worksheet name.
'
' RETURNS
'   Worksheet
'     Existing or newly created worksheet.
'
' BEHAVIOR
'   - Searches the workbook for the requested sheet name
'   - Creates a new worksheet if the name is not found
'   - Renames the new sheet to the requested name
'
' ERROR POLICY
'   Raises errors normally
'
' DEPENDENCIES
'   Excel Workbook / Worksheets object model
'
' NOTES
'   The name match is case-insensitive, like Excel sheet names
'
'   Private: DEMO_Sheet_BuildTemplate is its only caller
' UPDATED
'   2026-12-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME As String = "M_DEMO_BUILDER.DEMO_Sheet_GetOrCreate"

    Dim WS As Worksheet     'Worksheet iterator / result

'------------------------------------------------------------------------------
' VALIDATE
'------------------------------------------------------------------------------
    'Reject a missing workbook reference
        If Wb Is Nothing Then
            Err.Raise vbObjectError + 2001, PROC_NAME, _
                "Workbook reference cannot be Nothing."
        End If

    'Reject a blank worksheet name
        If VBA.Len(VBA.Trim$(SheetName)) = 0 Then
            Err.Raise vbObjectError + 2002, PROC_NAME, _
                "Worksheet name cannot be blank."
        End If

'------------------------------------------------------------------------------
' SEARCH EXISTING SHEETS
'------------------------------------------------------------------------------
    'Search for an existing worksheet with the requested name
        For Each WS In Wb.Worksheets
            If VBA.StrComp(WS.Name, SheetName, vbTextCompare) = 0 Then
                Set DEMO_Sheet_GetOrCreate = WS
                Exit Function
            End If
        Next WS

'------------------------------------------------------------------------------
' CREATE SHEET
'------------------------------------------------------------------------------
    'Create a new worksheet because the requested one does not yet exist
        Set WS = Wb.Worksheets.Add(After:=Wb.Worksheets(Wb.Worksheets.Count))

    'Assign the requested name to the new worksheet
        WS.Name = SheetName

'------------------------------------------------------------------------------
' ASSIGN RESULT
'------------------------------------------------------------------------------
    'Return the existing or newly created worksheet
        Set DEMO_Sheet_GetOrCreate = WS

End Function

Private Sub DEMO_Sheet_Reset( _
    ByVal WS As Worksheet, _
    Optional ByVal DeleteShapes As Boolean = True, _
    Optional ByVal DeleteTables As Boolean = True, _
    Optional ByVal UnmergeCells As Boolean = True, _
    Optional ByVal ClearValidation As Boolean = True, _
    Optional ByVal ClearCells As Boolean = True, _
    Optional ByVal ClearCommentsAndNotes As Boolean = True, _
    Optional ByVal ResetWrapText As Boolean = True, _
    Optional ByVal ResetColumnWidths As Boolean = True, _
    Optional ByVal ResetRowHeights As Boolean = True, _
    Optional ByVal UnhideRows As Boolean = True, _
    Optional ByVal UnhideColumns As Boolean = True, _
    Optional ByVal ResetTabColor As Boolean = True, _
    Optional ByVal RemovePageBreaks As Boolean = True, _
    Optional ByVal ProtectPassword As String = vbNullString, _
    Optional ByVal ReProtectAtEnd As Boolean = False)
'
'------------------------------------------------------------------------------
'                                 RESET SHEET
'------------------------------------------------------------------------------
' PURPOSE
'   Clears a worksheet to a clean, reusable state for DEMO-sheet rebuilding.
'
' WHY THIS EXISTS
'   Re-running the DEMO builder should rebuild the layout predictably without
'   requiring manual deletion of old shapes, formatting, content, tables, or
'   merged cells.
'
'   This version supports:
'     - selective reset steps
'     - safer collection deletion
'     - optional protected-sheet handling
'     - optional row / column unhiding
'     - more faithful restoration of the main protection flags and the
'       Allow* permissions exposed by Excel
'
' INPUTS
'   WS
'     Worksheet to reset.
'
'   DeleteShapes (optional)
'     TRUE  => delete all worksheet shapes
'     FALSE => leave shapes unchanged
'
'   DeleteTables (optional)
'     TRUE  => delete all worksheet ListObjects
'     FALSE => leave tables unchanged
'
'   UnmergeCells (optional)
'     TRUE  => unmerge all cells
'     FALSE => leave merged ranges unchanged
'
'   ClearValidation (optional)
'     TRUE  => delete all data-validation rules
'     FALSE => leave validation unchanged
'
'   ClearCells (optional)
'     TRUE  => clear cell values, formulas, and formatting
'     FALSE => leave cell content / format unchanged
'
'   ClearCommentsAndNotes (optional)
'     TRUE  => explicitly clear comments and notes on a best-effort basis
'     FALSE => leave them unchanged
'
'   ResetWrapText (optional)
'     TRUE  => set WrapText = False for all cells
'     FALSE => leave wrapping unchanged
'
'   ResetColumnWidths (optional)
'     TRUE  => reset all column widths to Excel's neutral default
'     FALSE => leave column widths unchanged
'
'   ResetRowHeights (optional)
'     TRUE  => reset all row heights to Excel's neutral default
'     FALSE => leave row heights unchanged
'
'   UnhideRows (optional)
'     TRUE  => unhide all worksheet rows
'     FALSE => preserve row hidden state
'
'   UnhideColumns (optional)
'     TRUE  => unhide all worksheet columns
'     FALSE => preserve column hidden state
'
'   ResetTabColor (optional)
'     TRUE  => clear the worksheet tab color
'     FALSE => leave tab color unchanged
'
'   RemovePageBreaks (optional)
'     TRUE  => remove manual page breaks and hide indicators on a best-effort
'              basis
'     FALSE => leave page-break settings unchanged
'
'   ProtectPassword (optional)
'     Password used to temporarily unprotect and optionally re-protect the
'     sheet.
'
'   ReProtectAtEnd (optional)
'     TRUE  => re-protect the sheet at the end when it was successfully
'              unprotected
'     FALSE => leave the sheet unprotected after reset
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   - Requires an explicit Worksheet reference
'   - Optionally unprotects the sheet
'   - Removes shapes, tables, merges, validation, comments, notes, and content
'     according to the requested reset options
'   - Re-protects using the captured main protection flags and Allow*
'     permissions exposed by Excel when requested
'
' ERROR POLICY
'   Raises errors normally except for explicitly marked best-effort cleanup
'   steps guarded with On Error Resume Next
'
' DEPENDENCIES
'   Excel Worksheet object model
'   DEMO_Sheet_CaptureProtectionState
'   DEMO_Sheet_ReProtectFromState
'
' NOTES
'   Excel does not expose the prior UserInterfaceOnly state of an already
'   protected worksheet. Therefore that specific flag cannot be reconstructed
'   faithfully during re-protection.
'
'   RemovePageBreaks makes Excel query the default printer's driver to lay out
'   pages. A slow or sleeping printer can then block or prompt (#204), so
'   DEMO_Sheet_BuildTemplate passes FALSE.
'
'   Private: DEMO_Sheet_BuildTemplate is its only caller. The options it
'   leaves at their defaults are kept as a tested reset contract.
' UPDATED
'   2026-12-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME As String = "M_DEMO_BUILDER.DEMO_Sheet_Reset"

    Dim ItemIndex               As Long                    'Reverse loop index
    Dim ProtectState            As tSheetProtectionState   'Captured worksheet protection state
    Dim UnprotectedForReset     As Boolean                 'TRUE when the sheet was successfully unprotected here

    Dim SavedErrNumber          As Long                    'Captured error number
    Dim SavedErrSource          As String                  'Captured error source
    Dim SavedErrDescription     As String                  'Captured error description

'------------------------------------------------------------------------------
' VALIDATE
'------------------------------------------------------------------------------
    'Reject a missing worksheet reference
        If WS Is Nothing Then
            Err.Raise vbObjectError + 2101, PROC_NAME, _
                "Worksheet reference cannot be Nothing."
        End If

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Enable structured cleanup on failure
        On Error GoTo CleanFail

'------------------------------------------------------------------------------
' CAPTURE PROTECTION STATE
'------------------------------------------------------------------------------
    'Capture the worksheet protection state on entry
        ProtectState = DEMO_Sheet_CaptureProtectionState(WS)

'------------------------------------------------------------------------------
' OPTIONAL UNPROTECT
'------------------------------------------------------------------------------
    'Temporarily unprotect the sheet when protection is active
        If ProtectState.WasProtected Then
            If VBA.Len(ProtectPassword) > 0 Then
                WS.Unprotect Password:=ProtectPassword
                UnprotectedForReset = True
            Else
                Err.Raise vbObjectError + 2100, PROC_NAME, _
                    "Worksheet is protected and no password was supplied."
            End If
        End If

'------------------------------------------------------------------------------
' REMOVE SHAPES
'------------------------------------------------------------------------------
    'Delete all shapes currently present on the worksheet when requested
        If DeleteShapes Then
            For ItemIndex = WS.Shapes.Count To 1 Step -1
                WS.Shapes(ItemIndex).Delete
            Next ItemIndex
        End If

'------------------------------------------------------------------------------
' REMOVE TABLES
'------------------------------------------------------------------------------
    'Delete all ListObjects currently present on the worksheet when requested
        If DeleteTables Then
            For ItemIndex = WS.ListObjects.Count To 1 Step -1
                WS.ListObjects(ItemIndex).Delete
            Next ItemIndex
        End If

'------------------------------------------------------------------------------
' UNMERGE CELLS
'------------------------------------------------------------------------------
    'Remove any existing merges when requested
        If UnmergeCells Then
            WS.Cells.UnMerge
        End If

'------------------------------------------------------------------------------
' CLEAR VALIDATION
'------------------------------------------------------------------------------
    'Delete any data-validation rules from the sheet when requested
        If ClearValidation Then
            On Error Resume Next
            WS.Cells.Validation.Delete
            On Error GoTo CleanFail
        End If

'------------------------------------------------------------------------------
' CLEAR CELLS
'------------------------------------------------------------------------------
    'Clear values, formulas, formats, and general cell state when requested
        If ClearCells Then
            WS.Cells.Clear
        End If

'------------------------------------------------------------------------------
' CLEAR COMMENTS / NOTES
'------------------------------------------------------------------------------
    'Explicitly clear comments and notes when requested
        If ClearCommentsAndNotes Then
            On Error Resume Next
            WS.Cells.ClearComments
            WS.Cells.ClearNotes
            On Error GoTo CleanFail
        End If

'------------------------------------------------------------------------------
' RESET CELL TEXT LAYOUT
'------------------------------------------------------------------------------
    'Remove word wrap from all cells when requested
        If ResetWrapText Then
            WS.Cells.WrapText = False
        End If

'------------------------------------------------------------------------------
' UNHIDE ROWS / COLUMNS
'------------------------------------------------------------------------------
    'Unhide all worksheet rows when requested
        If UnhideRows Then
            WS.Rows.Hidden = False
        End If

    'Unhide all worksheet columns when requested
        If UnhideColumns Then
            WS.Columns.Hidden = False
        End If

'------------------------------------------------------------------------------
' RESET VIEW-LIKE SHEET PROPERTIES
'------------------------------------------------------------------------------
    'Reset column widths to a neutral default when requested
        If ResetColumnWidths Then
            WS.Cells.ColumnWidth = 8.43
        End If

    'Reset row heights to a neutral default when requested
        If ResetRowHeights Then
            WS.Cells.RowHeight = 15
        End If

    'Reset the worksheet tab color when requested
        If ResetTabColor Then
            WS.Tab.ColorIndex = xlColorIndexNone
        End If

'------------------------------------------------------------------------------
' REMOVE PAGE BREAKS
'------------------------------------------------------------------------------
    'Remove manual page breaks and hide their indicators on a best-effort basis
        If RemovePageBreaks Then
            On Error Resume Next
            WS.ResetAllPageBreaks
            WS.DisplayPageBreaks = False
            On Error GoTo CleanFail
        End If

'------------------------------------------------------------------------------
' EXIT PROCEDURE
'------------------------------------------------------------------------------
CleanExit:
    'Re-protect the sheet when requested and when it was successfully unprotected here
        If UnprotectedForReset And ReProtectAtEnd Then
            DEMO_Sheet_ReProtectFromState WS, ProtectPassword, ProtectState
        End If
    'Re-raise the captured error after cleanup when needed
        If SavedErrNumber <> 0 Then
            Err.Raise SavedErrNumber, SavedErrSource, SavedErrDescription
        End If
    'Leave before the error handler
        Exit Sub

'------------------------------------------------------------------------------
' ERROR HANDLER
'------------------------------------------------------------------------------
CleanFail:
    'Capture the original error details before cleanup
        SavedErrNumber = Err.Number
        SavedErrSource = Err.Source
        SavedErrDescription = Err.Description
    'Continue through the centralized cleanup path
        Resume CleanExit

End Sub

Public Sub DEMO_Sheet_BuildTemplate( _
    ByVal WS_Name As String, Optional ByVal Title As String = "Title", _
    Optional ByVal SubTitle As String = "SubTitle", Optional ByVal IsFrozenPane As Boolean = True, _
    Optional ByVal FreezeAtRow As Long = 3, Optional ByVal TargetWorkbook As Variant, _
    Optional ByVal LeftMarginColumns As String = "A:B", Optional ByVal LeftMarginColumnWidth As Double = 2, _
    Optional ByVal ContentColumns As String = "C:M", Optional ByVal ContentColumnWidth As Double = 20, _
    Optional ByVal SeparatorColumns As String = "N:N", Optional ByVal SeparatorColumnWidth As Double = 2, _
    Optional ByVal TitleRowHeight As Double = 24, Optional ByVal SubTitleRowHeight As Double = 28, _
    Optional ByVal BodyRowFrom As Long = 3, Optional ByVal BodyRowTo As Long = 1000, _
    Optional ByVal BodyRowHeight As Double = 20, Optional ByVal HideColumnsFrom As String = "XFD", _
    Optional ByVal HideRowsFrom As Long = 1048576, Optional ByVal RestrictScrollAreaToVisible As Boolean = False, _
    Optional ByVal HideGridlines As Boolean = True, Optional ByVal ShowHeadings As Boolean = True, _
    Optional ByVal ShowFormulaBar As Boolean = True, Optional ByVal ShowHorizontalScrollBar As Boolean = True, _
    Optional ByVal ShowVerticalScrollBar As Boolean = True, Optional ByVal ZoomPercent As Long = 0)
'
'------------------------------------------------------------------------------
'                             BUILD DEMO TEMPLATE
'------------------------------------------------------------------------------
' PURPOSE
'   Creates or rebuilds a DEMO worksheet with a standard title / subtitle
'   layout and configurable base formatting.
'
' WHY THIS EXISTS
'   DEMO sheets should start from a consistent visual and structural baseline.
'   This routine centralizes worksheet retrieval, reset, title / subtitle band
'   creation, base formatting, configurable sizing, hidden trailing area setup,
'   and view normalization.
'
' INPUTS
'   WS_Name
'     Name of the worksheet to create or rebuild.
'
'   Title / SubTitle (optional)
'     Main title and subtitle for the header bands.
'
'   IsFrozenPane / FreezeAtRow (optional)
'     Freeze-pane behavior.
'
'   TargetWorkbook (optional)
'     Workbook to build into.
'     When omitted, defaults to ThisWorkbook.
'
'   LeftMarginColumns / LeftMarginColumnWidth (optional)
'     Left-margin column block and width.
'
'   ContentColumns / ContentColumnWidth (optional)
'     Main content block and width.
'
'   SeparatorColumns (optional)
'     Retained for backward compatibility.
'     The effective separator column is derived automatically as the next
'     column after ContentColumns.
'
'   SeparatorColumnWidth (optional)
'     Width applied to the derived separator column.
'
'   TitleRowHeight / SubTitleRowHeight (optional)
'     Heights for rows 1 and 2.
'
'   BodyRowFrom / BodyRowTo / BodyRowHeight (optional)
'     Body-row range and applied height.
'
'   HideColumnsFrom (optional)
'     Retained for backward compatibility.
'     The effective first hidden column is derived automatically as the column
'     after the derived separator column.
'
'   HideRowsFrom (optional)
'     First row to hide through the final worksheet row.
'
'   RestrictScrollAreaToVisible (optional)
'     TRUE  => restrict worksheet scroll area to the visible block
'     FALSE => leave worksheet scroll area unrestricted
'
'   HideGridlines / ShowHeadings / ShowFormulaBar / ShowHorizontalScrollBar /
'   ShowVerticalScrollBar / ZoomPercent (optional)
'     View settings applied only when the target workbook is active.
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   - Uses the requested workbook or defaults to ThisWorkbook
'   - Gets or creates the requested worksheet
'   - Resets the sheet before rebuilding it, leaving page breaks unchanged
'     so that no step depends on the default printer
'   - Derives the separator column from ContentColumns
'   - Derives the first hidden column from the separator column
'   - Writes title / subtitle bands from column B to the last content column
'   - Applies configurable row / column sizing and view normalization
'   - Validates hard boundaries such as BodyRowTo and safe scroll-area logic
'   - Preserves and restores the prior active sheet / selection / scroll
'     context on a best-effort basis after temporary target-sheet activation
'
' ERROR POLICY
'   Raises errors normally
'
' DEPENDENCIES
'   - DEMO_Sheet_GetOrCreate
'   - DEMO_Sheet_Reset
'   - DEMO_Write_BandHeader
'   - DEMO_Sheet_ColumnLetter
'
' NOTES
'   - Window-level settings can only be applied safely through the active
'     window.
'   - SeparatorColumns and HideColumnsFrom are retained in the signature only
'     for backward compatibility.
'   - The signature keeps two parameters per line: one per line would exceed
'     VBA's limit of 24 line continuations in one statement.
'
' UPDATED
'   2026-12-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME As String = "M_DEMO_BUILDER.DEMO_Sheet_BuildTemplate"

    Dim Wb                          As Workbook       'Target workbook
    Dim WS                          As Worksheet      'Target worksheet

    Dim MaxRow                      As Long           'Last worksheet row
    Dim MaxCol                      As Long           'Last worksheet column

    Dim ContentParts                As Variant        'Split ContentColumns parts
    Dim ContentText                 As String         'Trimmed ContentColumns text
    Dim ContentFirstColIndex        As Long           'Resolved first content-column index
    Dim ContentLastColIndex         As Long           'Resolved last content-column index
    Dim EffectiveContentColumns     As String         'Normalized content-column address

    Dim EffectiveSeparatorColIndex  As Long           'Derived separator-column index
    Dim EffectiveHideFromColIndex   As Long           'Derived first hidden-column index
    Dim EffectiveSeparatorColumns   As String         'Derived separator-column address
    Dim EffectiveHideColumnsFrom    As String         'Derived first hidden-column text

    Dim LastVisibleRow              As Long           'Last visible worksheet row
    Dim LastVisibleCol              As Long           'Last visible worksheet column
    Dim ScrollAreaAddress           As String         'Resolved worksheet ScrollArea text

    Dim TitleBandRange              As Range          'Resolved title-band range
    Dim SubTitleBandRange           As Range          'Resolved subtitle-band range

    Dim TmpColIndex                 As Long           'Temporary column index for normalization

    Dim PriorActiveSheet            As Object         'Previously active sheet or chart sheet
    Dim PriorSelection              As Object         'Previously selected object
    Dim PriorScrollRow              As Long           'Prior active-window scroll row
    Dim PriorScrollColumn           As Long           'Prior active-window scroll column
    Dim HasPriorContext             As Boolean        'TRUE when prior active context was captured

    Dim SavedErrNum                 As Long           'Captured error number
    Dim SavedErrSrc                 As String         'Captured error source
    Dim SavedErrDesc                As String         'Captured error description

'------------------------------------------------------------------------------
' VALIDATE
'------------------------------------------------------------------------------
    'Reject an empty worksheet name
        If VBA.Len(VBA.Trim$(WS_Name)) = 0 Then
            Err.Raise vbObjectError + 2000, PROC_NAME, _
                "Worksheet name cannot be blank."
        End If

    'Reject invalid freeze-row requests when pane freezing is enabled
        If IsFrozenPane Then
            If FreezeAtRow < 2 Then
                Err.Raise vbObjectError + 2013, PROC_NAME, _
                    "FreezeAtRow must be >= 2 when IsFrozenPane = True."
            End If
        End If

    'Reject invalid body-row ranges
        If BodyRowFrom < 1 Or BodyRowTo < BodyRowFrom Then
            Err.Raise vbObjectError + 2014, PROC_NAME, _
                "Invalid body-row range."
        End If

    'Reject invalid width settings
        If LeftMarginColumnWidth <= 0# Or _
           ContentColumnWidth <= 0# Or _
           SeparatorColumnWidth <= 0# Then
            Err.Raise vbObjectError + 2015, PROC_NAME, _
                "Column widths must be positive."
        End If

    'Reject invalid row-height settings
        If TitleRowHeight <= 0# Or _
           SubTitleRowHeight <= 0# Or _
           BodyRowHeight <= 0# Then
            Err.Raise vbObjectError + 2016, PROC_NAME, _
                "Row heights must be positive."
        End If

    'Reject invalid zoom values when explicitly provided
        If ZoomPercent <> 0 Then
            If ZoomPercent < 10 Or ZoomPercent > 400 Then
                Err.Raise vbObjectError + 2017, PROC_NAME, _
                    "ZoomPercent must be 0 or between 10 and 400."
            End If
        End If

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Enable structured cleanup on failure
        On Error GoTo CleanFail

    'Use the requested workbook when supplied; otherwise default to ThisWorkbook
        If VBA.IsMissing(TargetWorkbook) Or VBA.IsEmpty(TargetWorkbook) Then
            Set Wb = ThisWorkbook

        ElseIf VBA.IsObject(TargetWorkbook) Then
            If TypeOf TargetWorkbook Is Workbook Then
                Set Wb = TargetWorkbook
            Else
                Err.Raise vbObjectError + 2018, PROC_NAME, _
                    "TargetWorkbook must be a Workbook object when supplied."
            End If

            If Wb Is Nothing Then
                Set Wb = ThisWorkbook
            End If

        Else
            Err.Raise vbObjectError + 2018, PROC_NAME, _
                "TargetWorkbook must be a Workbook object when supplied."
        End If

'------------------------------------------------------------------------------
' RESET SHEET
'------------------------------------------------------------------------------
    'Get or create the target worksheet
        Set WS = DEMO_Sheet_GetOrCreate(Wb, WS_Name)

    'Reset the worksheet to a clean reusable state before rebuilding it
    'Leave page breaks alone: removing them makes Excel query the default
    'printer's driver, which can block or prompt when that printer is slow or
    'asleep (#204). A rebuilt template sheet carries no manual page breaks
        DEMO_Sheet_Reset WS, RemovePageBreaks:=False

'------------------------------------------------------------------------------
' INITIALIZE WORKSHEET LIMITS
'------------------------------------------------------------------------------
    'Capture the last available worksheet row
        MaxRow = WS.Rows.Count
    'Capture the last available worksheet column
        MaxCol = WS.Columns.Count

'------------------------------------------------------------------------------
' VALIDATE HARD ROW BOUNDARIES
'------------------------------------------------------------------------------
    'Reject freeze-row requests beyond the worksheet last row
        If IsFrozenPane Then
            If FreezeAtRow > MaxRow Then
                Err.Raise vbObjectError + 2026, PROC_NAME, _
                    "FreezeAtRow cannot exceed the worksheet last row."
            End If
        End If
    'Reject body-row requests beyond the worksheet last row
        If BodyRowTo > MaxRow Then
            Err.Raise vbObjectError + 2027, PROC_NAME, _
                "BodyRowTo cannot exceed the worksheet last row."
        End If

'------------------------------------------------------------------------------
' RESOLVE CONTENT COLUMN BLOCK
'------------------------------------------------------------------------------
    'Resolve the trimmed content-column specification
        ContentText = VBA.Trim$(ContentColumns)
    'Reject a blank content-column specification
        If VBA.Len(ContentText) = 0 Then
            Err.Raise vbObjectError + 2021, PROC_NAME, _
                "ContentColumns cannot be blank."
        End If
    'Split the content-column specification
        ContentParts = VBA.Split(ContentText, ":")
    'Resolve the content-column range when a single column was supplied
        If UBound(ContentParts) = 0 Then
            ContentFirstColIndex = WS.Range(VBA.Trim$(ContentParts(0)) & "1").Column
            ContentLastColIndex = ContentFirstColIndex
    'Resolve the content-column range when a standard two-part range was supplied
        ElseIf UBound(ContentParts) = 1 Then
            ContentFirstColIndex = WS.Range(VBA.Trim$(ContentParts(0)) & "1").Column
            ContentLastColIndex = WS.Range(VBA.Trim$(ContentParts(1)) & "1").Column
    'Reject invalid multi-part content-column specifications
        Else
            Err.Raise vbObjectError + 2022, PROC_NAME, _
                "ContentColumns must resolve to one column or one contiguous column range."
        End If
    'Normalize reversed content-column specifications
        If ContentLastColIndex < ContentFirstColIndex Then
            TmpColIndex = ContentFirstColIndex
            ContentFirstColIndex = ContentLastColIndex
            ContentLastColIndex = TmpColIndex
        End If
    'Reject content-column blocks that do not leave room for separator + hidden block
        If ContentLastColIndex > MaxCol - 2 Then
            Err.Raise vbObjectError + 2023, PROC_NAME, _
                "ContentColumns must leave room for a separator column and at least one hidden trailing column."
        End If
    'Reject content-column blocks that end before column B
        If ContentLastColIndex < 2 Then
            Err.Raise vbObjectError + 2024, PROC_NAME, _
                "ContentColumns must extend at least through column B."
        End If
    'Resolve the normalized content-column address
        EffectiveContentColumns = DEMO_Sheet_ColumnLetter(ContentFirstColIndex) & ":" & _
                                  DEMO_Sheet_ColumnLetter(ContentLastColIndex)

'------------------------------------------------------------------------------
' DERIVE SEPARATOR / HIDDEN COLUMN LOGIC
'------------------------------------------------------------------------------
    'Derive the separator column as the next column after the content block
        EffectiveSeparatorColIndex = ContentLastColIndex + 1
    'Derive the first hidden column as the column after the separator
        EffectiveHideFromColIndex = EffectiveSeparatorColIndex + 1
    'Resolve the effective separator-column address
        EffectiveSeparatorColumns = DEMO_Sheet_ColumnLetter(EffectiveSeparatorColIndex) & ":" & _
                                    DEMO_Sheet_ColumnLetter(EffectiveSeparatorColIndex)
    'Resolve the effective first hidden-column text
        EffectiveHideColumnsFrom = DEMO_Sheet_ColumnLetter(EffectiveHideFromColIndex)

'------------------------------------------------------------------------------
' VALIDATE ROW-HIDE REQUEST
'------------------------------------------------------------------------------
    'Reject invalid row-hide requests
        If HideRowsFrom < 1 Or HideRowsFrom > MaxRow Then
            Err.Raise vbObjectError + 2019, PROC_NAME, _
                "HideRowsFrom must be between 1 and the worksheet last row."
        End If
    'Reject scroll-area restriction requests that would leave no visible rows
        If RestrictScrollAreaToVisible Then
            If HideRowsFrom = 1 Then
                Err.Raise vbObjectError + 2020, PROC_NAME, _
                    "RestrictScrollAreaToVisible requires at least one visible worksheet row."
            End If
        End If

'------------------------------------------------------------------------------
' APPLY GLOBAL SHEET FORMATTING
'------------------------------------------------------------------------------
    'Apply the standard tab color
        WS.Tab.Color = DEMO_COLOR_ACCENT
    'Apply base cell formatting
        With WS.Cells
            .Interior.Pattern = xlNone
            .Font.Name = "Aptos"
            .Font.Size = 9
            .HorizontalAlignment = xlLeft
            .VerticalAlignment = xlCenter
            .WrapText = False
        End With

'------------------------------------------------------------------------------
' APPLY COLUMN / ROW LAYOUT
'------------------------------------------------------------------------------
    'Apply the configured left-margin column widths
        If VBA.Len(VBA.Trim$(LeftMarginColumns)) > 0 Then
            WS.Columns(LeftMarginColumns).ColumnWidth = LeftMarginColumnWidth
        End If
    'Apply the configured main content-block widths
        WS.Columns(EffectiveContentColumns).ColumnWidth = ContentColumnWidth
    'Apply the derived separator-column width
        WS.Columns(EffectiveSeparatorColumns).ColumnWidth = SeparatorColumnWidth
    'Apply the configured title-row height
        WS.Rows(1).RowHeight = TitleRowHeight
    'Apply the configured subtitle-row height
        WS.Rows(2).RowHeight = SubTitleRowHeight
    'Apply the configured body-row height range
        WS.Rows(VBA.CStr(BodyRowFrom) & ":" & VBA.CStr(BodyRowTo)).RowHeight = BodyRowHeight

'------------------------------------------------------------------------------
' RESOLVE TITLE / SUBTITLE BANDS
'------------------------------------------------------------------------------
    'Resolve the title-band range from column B to the last content column
        Set TitleBandRange = WS.Range("B1:" & DEMO_Sheet_ColumnLetter(ContentLastColIndex) & "1")
    'Resolve the subtitle-band range from column B to the last content column
        Set SubTitleBandRange = WS.Range("B2:" & DEMO_Sheet_ColumnLetter(ContentLastColIndex) & "2")

'------------------------------------------------------------------------------
' FORMAT TITLE / SUBTITLE BANDS
'------------------------------------------------------------------------------
    'Write and format the title band
        DEMO_Write_BandHeader _
            TargetRange:=TitleBandRange, _
            HeaderText:=Title, _
            FillColor:=DEMO_COLOR_TITLE_FILL, _
            FontColor:=DEMO_COLOR_TITLE_FONT, _
            FontSize:=14, _
            IsBold:=True, _
            IsBorder:=True, _
            IsCentered:=False

    'Write and format the subtitle band
        DEMO_Write_BandHeader _
            TargetRange:=SubTitleBandRange, _
            HeaderText:=SubTitle, _
            FillColor:=DEMO_COLOR_ACCENT, _
            FontColor:=DEMO_COLOR_SUBTITLE_FONT, _
            FontSize:=16, _
            IsBold:=True, _
            IsBorder:=True, _
            IsCentered:=False

'------------------------------------------------------------------------------
' HIDE TRAILING ROWS / COLUMNS
'------------------------------------------------------------------------------
    'Hide all rows from HideRowsFrom to the final worksheet row when requested
        If HideRowsFrom < MaxRow Then
            WS.Rows(VBA.CStr(HideRowsFrom) & ":" & VBA.CStr(MaxRow)).Hidden = True
        End If
    'Hide all columns from the derived first hidden column to the final worksheet column
        If EffectiveHideFromColIndex <= MaxCol Then
            WS.Range(WS.Columns(EffectiveHideFromColIndex), WS.Columns(MaxCol)).EntireColumn.Hidden = True
        End If

'------------------------------------------------------------------------------
' APPLY SCROLL AREA
'------------------------------------------------------------------------------
    'Compute the last visible worksheet row
        If HideRowsFrom < MaxRow Then
            LastVisibleRow = HideRowsFrom - 1
        Else
            LastVisibleRow = MaxRow
        End If
    'Compute the last visible worksheet column
        LastVisibleCol = EffectiveHideFromColIndex - 1
    'Apply or clear the worksheet scroll area
        If RestrictScrollAreaToVisible Then
            ScrollAreaAddress = WS.Range(WS.Cells(1, 1), WS.Cells(LastVisibleRow, LastVisibleCol)).Address
            WS.ScrollArea = ScrollAreaAddress
        Else
            WS.ScrollArea = vbNullString
        End If

'------------------------------------------------------------------------------
' APPLY VIEW SETTINGS
'------------------------------------------------------------------------------
    'Apply window-level view settings only when the target workbook is active
        If Wb Is ActiveWorkbook Then
            'Capture the prior active-sheet / selection / scroll context on a best-effort basis
            On Error Resume Next
            Set PriorActiveSheet = ActiveSheet
            Set PriorSelection = Selection
            PriorScrollRow = ActiveWindow.ScrollRow
            PriorScrollColumn = ActiveWindow.ScrollColumn
            HasPriorContext = Not PriorActiveSheet Is Nothing
            On Error GoTo CleanFail
            'Activate the target sheet in the current window
            WS.Activate
            'Apply active-window and application-level view settings
            With ActiveWindow
                .DisplayGridlines = Not HideGridlines
                .DisplayHeadings = ShowHeadings
                .DisplayHorizontalScrollBar = ShowHorizontalScrollBar
                .DisplayVerticalScrollBar = ShowVerticalScrollBar

                If ZoomPercent <> 0 Then .Zoom = ZoomPercent

                .FreezePanes = False
                .SplitColumn = 0

                If IsFrozenPane Then
                    WS.Range("A" & VBA.CStr(FreezeAtRow)).Select
                    .FreezePanes = True
                Else
                    .SplitRow = 0
                End If
            End With

            'Apply formula-bar visibility
            Application.DisplayFormulaBar = ShowFormulaBar

            'Restore the prior active-sheet / selection / scroll context on a best-effort basis
            If HasPriorContext Then
                On Error Resume Next
                If Not PriorActiveSheet Is Nothing Then PriorActiveSheet.Activate
                If Not PriorSelection Is Nothing Then PriorSelection.Select
                ActiveWindow.ScrollRow = PriorScrollRow
                ActiveWindow.ScrollColumn = PriorScrollColumn
                On Error GoTo CleanFail
            End If

        End If

'------------------------------------------------------------------------------
' EXIT PROCEDURE
'------------------------------------------------------------------------------
CleanExit:
    'Re-raise the captured error after cleanup when needed
        If SavedErrNum <> 0 Then
            Err.Raise SavedErrNum, SavedErrSrc, SavedErrDesc
        End If
    'Leave before the error handler
        Exit Sub

'------------------------------------------------------------------------------
' ERROR HANDLER
'------------------------------------------------------------------------------
CleanFail:
    'Capture the original error before cleanup
        SavedErrNum = Err.Number
        SavedErrSrc = Err.Source
        SavedErrDesc = Err.Description
    'Continue through the centralized cleanup path
        Resume CleanExit

End Sub

'------------------------------------------------------------------------------
'
'                                  FORMATTING
'
'------------------------------------------------------------------------------

Public Sub DEMO_SetRangeBorder( _
    ByVal Target As Range, _
    Optional ByVal BorderColor As Long = 0, _
    Optional ByVal BorderWeight As XlBorderWeight = xlThin, _
    Optional ByVal IncludeInside As Boolean = True, _
    Optional ByVal InsideColor As Long = vbWhite)
'
'------------------------------------------------------------------------------
'                               SET RANGE BORDER
'------------------------------------------------------------------------------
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
' UPDATED
'   2026-04-24
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' VALIDATE
'------------------------------------------------------------------------------
    'Exit quietly when no target range was supplied
        If Target Is Nothing Then Exit Sub

'------------------------------------------------------------------------------
' APPLY OUTSIDE BORDERS
'------------------------------------------------------------------------------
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

'------------------------------------------------------------------------------
' APPLY INSIDE BORDERS
'------------------------------------------------------------------------------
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
'------------------------------------------------------------------------------
'                                FORMAT LABELS
'------------------------------------------------------------------------------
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
' UPDATED
'   2026-12-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' VALIDATE
'------------------------------------------------------------------------------
    'Exit quietly when no target range was supplied
        If TargetRange Is Nothing Then Exit Sub

'------------------------------------------------------------------------------
' APPLY FORMAT
'------------------------------------------------------------------------------
    'Apply the standard label formatting
        With TargetRange
            .Interior.Color = DEMO_COLOR_LABEL_FILL
            .Font.Color = DEMO_COLOR_TEXT
            .VerticalAlignment = xlCenter
            .HorizontalAlignment = xlLeft
            .Font.Bold = True
        End With

'------------------------------------------------------------------------------
' APPLY BORDER
'------------------------------------------------------------------------------
    'Apply borders to the label block
        DEMO_SetRangeBorder TargetRange, DEMO_COLOR_BORDER, xlThin, True

End Sub

Public Sub DEMO_Format_InputCell( _
    ByVal TargetRange As Range)
'
'------------------------------------------------------------------------------
'                              FORMAT INPUT CELL
'------------------------------------------------------------------------------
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
' UPDATED
'   2026-12-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' VALIDATE
'------------------------------------------------------------------------------
    'Exit quietly when no target range was supplied
        If TargetRange Is Nothing Then Exit Sub

'------------------------------------------------------------------------------
' APPLY FORMAT
'------------------------------------------------------------------------------
    'Apply the standard control-input formatting
        With TargetRange
            .Interior.Color = DEMO_COLOR_INPUT_FILL
            .VerticalAlignment = xlCenter
            .HorizontalAlignment = xlCenter
        End With

'------------------------------------------------------------------------------
' APPLY BORDER
'------------------------------------------------------------------------------
    'Apply borders to the input range
        DEMO_SetRangeBorder TargetRange, DEMO_COLOR_BORDER, xlThin, True

End Sub

Public Sub DEMO_Format_OutputCell( _
    ByVal TargetRange As Range)
'
'------------------------------------------------------------------------------
'                              FORMAT OUTPUT CELL
'------------------------------------------------------------------------------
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
' UPDATED
'   2026-12-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' VALIDATE
'------------------------------------------------------------------------------
    'Exit quietly when no target range was supplied
        If TargetRange Is Nothing Then Exit Sub

'------------------------------------------------------------------------------
' APPLY FORMAT
'------------------------------------------------------------------------------
    'Apply the standard output formatting
        With TargetRange
            .Interior.Pattern = xlNone
            .Font.Color = DEMO_COLOR_TEXT
            .Font.Bold = False
            .VerticalAlignment = xlCenter
            .HorizontalAlignment = xlLeft
        End With

'------------------------------------------------------------------------------
' APPLY BORDER
'------------------------------------------------------------------------------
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
'------------------------------------------------------------------------------
'                              WRITE BAND HEADER
'------------------------------------------------------------------------------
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
' UPDATED
'   2026-04-24
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME As String = "M_DEMO_BUILDER.DEMO_Write_BandHeader"

'------------------------------------------------------------------------------
' VALIDATE
'------------------------------------------------------------------------------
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

'------------------------------------------------------------------------------
' RESET RANGE STATE
'------------------------------------------------------------------------------
    'Ensure the target range is not merged
        TargetRange.UnMerge

    'Clear any prior contents from the full target range
        TargetRange.ClearContents

'------------------------------------------------------------------------------
' WRITE HEADER TEXT
'------------------------------------------------------------------------------
    'Write the header text into the first cell only
        TargetRange.Cells(1, 1).Value = HeaderText

'------------------------------------------------------------------------------
' APPLY FORMAT
'------------------------------------------------------------------------------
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

'------------------------------------------------------------------------------
' APPLY BORDER
'------------------------------------------------------------------------------
    'Apply the border when requested
        If IsBorder Then
            DEMO_SetRangeBorder TargetRange, DEMO_COLOR_BORDER, xlThin, False
        End If

End Sub

'------------------------------------------------------------------------------
'
'                                    TABLES
'
'------------------------------------------------------------------------------

Public Sub DEMO_Table_AppendRow( _
    ByVal TableObject As ListObject, _
    ByVal RowValues As Variant)
'
'------------------------------------------------------------------------------
'                               APPEND TABLE ROW
'------------------------------------------------------------------------------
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
' UPDATED
'   2026-04-24
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME As String = "M_DEMO_BUILDER.DEMO_Table_AppendRow"

    Dim LR                  As ListRow      'Newly appended row
    Dim LoBound             As Long         'Lower bound of the values array
    Dim HiBound             As Long         'Upper bound of the values array
    Dim MaxWrite            As Long         'Maximum number of values to write
    Dim WriteMatrix         As Variant      '1xN matrix assigned in one operation

'------------------------------------------------------------------------------
' VALIDATE
'------------------------------------------------------------------------------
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

'------------------------------------------------------------------------------
' ADD ROW
'------------------------------------------------------------------------------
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

'------------------------------------------------------------------------------
' WRITE VALUES
'------------------------------------------------------------------------------
    'Write the supplied values into the new row in one operation
        LR.Range.Cells(1, 1).Resize(1, MaxWrite).Value = WriteMatrix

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
'------------------------------------------------------------------------------
'                             CREATE TABLE SECTION
'------------------------------------------------------------------------------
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
' UPDATED
'   2026-12-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME As String = "M_DEMO_BUILDER.DEMO_Create_TableSection"

    Dim HeaderCount         As Long          'Number of table columns
    Dim HeaderRange         As Range         'Formatted header row
    Dim TableRange          As Range         'Range used to create the ListObject
    Dim Lo                  As ListObject    'Created table object
    Dim HeaderMatrix        As Variant       '1xN header matrix assigned in one operation

'------------------------------------------------------------------------------
' VALIDATE
'------------------------------------------------------------------------------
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

'------------------------------------------------------------------------------
' BUILD HEADER MATRIX
'------------------------------------------------------------------------------
    'Determine the number of header captions
        HeaderCount = UBound(Headers) - LBound(Headers) + 1

    'Reject an empty header specification
        If HeaderCount < 1 Then
            Err.Raise vbObjectError + 2126, PROC_NAME, _
                "Headers must contain at least one element."
        End If

    'Build a 1xN header matrix from the supplied one-dimensional array
        HeaderMatrix = DEMO_BuildRowMatrixFromVector(Headers, HeaderCount)

'------------------------------------------------------------------------------
' DELETE EXISTING SAME-WORKBOOK TABLE
'------------------------------------------------------------------------------
    'Delete an existing same-workbook table with the requested name first:
    'ListObject.Delete also clears the table's cells, so deleting it after the
    'headers are written would erase them when the table is rebuilt in place
        DEMO_Table_DeleteWorkbookTableIfExists WS.Parent, TableName

'------------------------------------------------------------------------------
' WRITE SECTION HEADER
'------------------------------------------------------------------------------
    'Write the section title band
        DEMO_Write_BandHeader SectionHeaderRange, SectionTitle

'------------------------------------------------------------------------------
' WRITE TABLE HEADERS
'------------------------------------------------------------------------------
    'Resolve the full header row range
        Set HeaderRange = HeaderTopLeft.Resize(1, HeaderCount)

    'Write the header captions across the target row
        HeaderRange.Value = HeaderMatrix

'------------------------------------------------------------------------------
' FORMAT HEADER ROW
'------------------------------------------------------------------------------
    'Apply the standard table-header formatting
        With HeaderRange
            .Interior.Color = DEMO_COLOR_SUBHEADER_FILL
            .Font.Bold = True
            .Font.Color = DEMO_COLOR_SUBHEADER_FONT
            .HorizontalAlignment = xlCenter
            .VerticalAlignment = xlCenter
        End With

'------------------------------------------------------------------------------
' SEED INITIAL TABLE RANGE
'------------------------------------------------------------------------------
    'Clear the first data row so the ListObject can be created immediately
        HeaderRange.Offset(1, 0).Resize(1, HeaderCount).ClearContents

    'Define the 2-row source range for table creation
        Set TableRange = HeaderRange.Resize(2, HeaderCount)

'------------------------------------------------------------------------------
' CREATE TABLE
'------------------------------------------------------------------------------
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

'------------------------------------------------------------------------------
' RETURN TABLE
'------------------------------------------------------------------------------
    'Return the created ListObject
        Set DEMO_Create_TableSection = Lo

End Function

'------------------------------------------------------------------------------
'
'                                   BUTTONS
'
'------------------------------------------------------------------------------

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
'------------------------------------------------------------------------------
'                               ADD DEMO BUTTON
'------------------------------------------------------------------------------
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
' UPDATED
'   2026-12-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME As String = "M_DEMO_BUILDER.DEMO_Btn_Add"

    Dim Shp                 As Shape       'Created button shape

'------------------------------------------------------------------------------
' VALIDATE
'------------------------------------------------------------------------------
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

'------------------------------------------------------------------------------
' REMOVE EXISTING SHAPE
'------------------------------------------------------------------------------
    'Delete an existing same-name shape on the target sheet when present
        On Error Resume Next
        WS.Shapes(ShapeName).Delete
        On Error GoTo 0

'------------------------------------------------------------------------------
' CREATE SHAPE
'------------------------------------------------------------------------------
    'Create a rounded-rectangle shape for the DEMO button
        Set Shp = WS.Shapes.AddShape( _
                      Type:=msoShapeRoundedRectangle, _
                      Left:=LeftPos, _
                      Top:=TopPos, _
                      Width:=ShapeWidth, _
                      Height:=ShapeHeight)

'------------------------------------------------------------------------------
' ASSIGN BASIC PROPERTIES
'------------------------------------------------------------------------------
    'Assign the internal shape name
        Shp.Name = ShapeName
    'Assign the requested action macro
        Shp.OnAction = DEMO_BuildOnActionText(ActionMacro)

'------------------------------------------------------------------------------
' FORMAT SHAPE
'------------------------------------------------------------------------------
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
'------------------------------------------------------------------------------
'                               ADD BUTTON GRID
'------------------------------------------------------------------------------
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
' UPDATED
'   2026-11-09
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME As String = "M_DEMO_BUILDER.DEMO_Btn_AddGrid"

    Dim SpecIndex           As Long      'Loop index
    Dim GridRow             As Long      'Zero-based button row
    Dim GridCol             As Long      'Zero-based button column
    Dim ButtonLeft          As Double    'Computed button left position
    Dim ButtonTop           As Double    'Computed button top position
    Dim ActionMacro         As String    'Resolved button action macro
    Dim IsPrimary           As Boolean   'Resolved primary / secondary style
    Dim SpecItem            As Variant   'Current button specification item
    Dim SpecUBound          As Long      'Upper bound of the current spec item

'------------------------------------------------------------------------------
' VALIDATE
'------------------------------------------------------------------------------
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

'------------------------------------------------------------------------------
' BUILD BUTTON GRID
'------------------------------------------------------------------------------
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
'------------------------------------------------------------------------------
'                          PLACEHOLDER BUTTON ACTION
'------------------------------------------------------------------------------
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
' UPDATED
'   2026-11-09
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' REPORT
'------------------------------------------------------------------------------
    'Explain the placeholder instead of failing silently
        VBA.MsgBox _
            "This button has no action assigned yet.", _
            vbInformation, _
            "Demo button"

End Sub

'------------------------------------------------------------------------------
'
'                               PRIVATE HELPERS
'
'------------------------------------------------------------------------------

Private Function DEMO_Sheet_ColumnLetter( _
    ByVal ColIndex As Long) _
    As String
'
'------------------------------------------------------------------------------
'                                COLUMN LETTER
'------------------------------------------------------------------------------
' PURPOSE
'   Returns the Excel column letter for a 1-based column index.
'
' WHY THIS EXISTS
'   Some layout logic derives column positions numerically and then needs a
'   stable A1-style column label.
'
' INPUTS
'   ColIndex
'     1-based worksheet column index.
'
' RETURNS
'   String
'     Excel column letter text.
'
' BEHAVIOR
'   Converts the index to base-26 letters, most significant letter first
'
' ERROR POLICY
'   Raises when ColIndex is less than 1.
'
' DEPENDENCIES
'   None
'
' NOTES
'   None
'
' UPDATED
'   2026-04-24
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME As String = "M_DEMO_BUILDER.DEMO_Sheet_ColumnLetter"

    Dim WorkingIndex        As Long          'Working column index
    Dim Remainder           As Long          'Current base-26 remainder
    Dim LetterText          As String        'Accumulated column text

'------------------------------------------------------------------------------
' VALIDATE
'------------------------------------------------------------------------------
    'Reject invalid column indices
        If ColIndex < 1 Then
            Err.Raise vbObjectError + 2025, PROC_NAME, _
                "Column index must be >= 1."
        End If

'------------------------------------------------------------------------------
' CONVERT INDEX TO LETTER
'------------------------------------------------------------------------------
    'Initialize the working index
        WorkingIndex = ColIndex

    'Convert the numeric column index to Excel letter notation
        Do While WorkingIndex > 0
            Remainder = (WorkingIndex - 1) Mod 26
            LetterText = VBA.Chr$(65 + Remainder) & LetterText
            WorkingIndex = (WorkingIndex - 1) \ 26
        Loop

'------------------------------------------------------------------------------
' ASSIGN RESULT
'------------------------------------------------------------------------------
    'Return the resolved column letter
        DEMO_Sheet_ColumnLetter = LetterText

End Function

Private Function DEMO_RangeBelongsToWorksheet( _
    ByVal TargetRange As Range, _
    ByVal WS As Worksheet) _
    As Boolean
'
'------------------------------------------------------------------------------
'                          RANGE BELONGS TO WORKSHEET
'------------------------------------------------------------------------------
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
' UPDATED
'   2026-04-24
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' ASSIGN RESULT
'------------------------------------------------------------------------------
    'Return FALSE when either object reference is missing
        If TargetRange Is Nothing Or WS Is Nothing Then
            DEMO_RangeBelongsToWorksheet = False
            Exit Function
        End If

    'Return whether the range belongs to the supplied worksheet
        DEMO_RangeBelongsToWorksheet = (TargetRange.Worksheet Is WS)

End Function

Private Function DEMO_IsSingleRowRange( _
    ByVal TargetRange As Range) _
    As Boolean
'
'------------------------------------------------------------------------------
'                             IS SINGLE-ROW RANGE
'------------------------------------------------------------------------------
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
' UPDATED
'   2026-04-24
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' ASSIGN RESULT
'------------------------------------------------------------------------------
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

Private Function DEMO_Array_DimensionCount( _
    ByVal Arr As Variant) _
    As Long
'
'------------------------------------------------------------------------------
'                            ARRAY DIMENSION COUNT
'------------------------------------------------------------------------------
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
' UPDATED
'   2026-04-24
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim DimIndex            As Long      'Current dimension index under test
    Dim DummyBound          As Long      'Throwaway LBound value used only for probing

'------------------------------------------------------------------------------
' VALIDATE INPUTS
'------------------------------------------------------------------------------
    'Return 0 immediately when the supplied value is not an array
        If Not VBA.IsArray(Arr) Then
            Exit Function
        End If

'------------------------------------------------------------------------------
' COUNT DIMENSIONS
'------------------------------------------------------------------------------
    'Probe dimensions until LBound raises for the first missing one
        On Error GoTo CleanExit

        For DimIndex = 1 To 60
            DummyBound = LBound(Arr, DimIndex)
            DEMO_Array_DimensionCount = DimIndex
        Next DimIndex

'------------------------------------------------------------------------------
' EXIT PROCEDURE
'------------------------------------------------------------------------------
CleanExit:
    'Restore normal error handling after the expected probing failure
        On Error GoTo 0

End Function

Private Function DEMO_Array_IsOneDimensional( _
    ByVal Arr As Variant) _
    As Boolean
'
'------------------------------------------------------------------------------
'                           ARRAY IS ONE-DIMENSIONAL
'------------------------------------------------------------------------------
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
' UPDATED
'   2026-04-24
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' ASSIGN RESULT
'------------------------------------------------------------------------------
    'Return whether the supplied Variant contains exactly one array dimension
        DEMO_Array_IsOneDimensional = (DEMO_Array_DimensionCount(Arr) = 1)

End Function

Private Function DEMO_BuildRowMatrixFromVector( _
    ByVal VectorIn As Variant, _
    ByVal ItemCount As Long) _
    As Variant
'
'------------------------------------------------------------------------------
'                         BUILD ROW MATRIX FROM VECTOR
'------------------------------------------------------------------------------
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
' UPDATED
'   2026-04-24
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim MatrixOut()         As Variant   'Output 1xN matrix
    Dim ItemIndex           As Long      '1-based output index
    Dim LoBound             As Long      'Lower bound of the source vector

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Return Empty when there is nothing to copy
        If ItemCount < 1 Then
            DEMO_BuildRowMatrixFromVector = Empty
            Exit Function
        End If

    'Capture the lower bound of the source vector
        LoBound = LBound(VectorIn)

    'Size the output matrix
        ReDim MatrixOut(1 To 1, 1 To ItemCount)

'------------------------------------------------------------------------------
' COPY VALUES
'------------------------------------------------------------------------------
    'Copy the requested number of items into the 1xN output matrix
        For ItemIndex = 1 To ItemCount
            MatrixOut(1, ItemIndex) = VectorIn(LoBound + ItemIndex - 1)
        Next ItemIndex

'------------------------------------------------------------------------------
' ASSIGN RESULT
'------------------------------------------------------------------------------
    'Return the prepared 1xN matrix
        DEMO_BuildRowMatrixFromVector = MatrixOut

End Function

Private Sub DEMO_Table_DeleteWorkbookTableIfExists( _
    ByVal Wb As Workbook, _
    ByVal TableName As String)
'
'------------------------------------------------------------------------------
'                       DELETE WORKBOOK TABLE IF EXISTS
'------------------------------------------------------------------------------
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
' UPDATED
'   2026-04-24
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME As String = "M_DEMO_BUILDER.DEMO_Table_DeleteWorkbookTableIfExists"

    Dim WS                  As Worksheet   'Worksheet iterator
    Dim Lo                  As ListObject  'Resolved existing table

'------------------------------------------------------------------------------
' VALIDATE
'------------------------------------------------------------------------------
    'Leave when the workbook reference is missing
        If Wb Is Nothing Then
            Exit Sub
        End If

    'Leave when the table name is blank
        If VBA.Len(VBA.Trim$(TableName)) = 0 Then
            Exit Sub
        End If

'------------------------------------------------------------------------------
' SEARCH AND DELETE
'------------------------------------------------------------------------------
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

Private Function DEMO_Sheet_CaptureProtectionState( _
    ByVal WS As Worksheet) _
    As tSheetProtectionState
'
'------------------------------------------------------------------------------
'                        CAPTURE SHEET PROTECTION STATE
'------------------------------------------------------------------------------
' PURPOSE
'   Captures the main worksheet protection flags and Allow* permissions exposed
'   by Excel.
'
' WHY THIS EXISTS
'   DEMO_Sheet_Reset can temporarily unprotect a worksheet and later re-protect
'   it. Capturing the accessible protection state first allows a more faithful
'   restoration afterward.
'
' INPUTS
'   WS
'     Worksheet whose protection state should be captured.
'
' RETURNS
'   tSheetProtectionState
'     Snapshot of the accessible worksheet protection state.
'
' BEHAVIOR
'   Returns a zero state for a missing or unprotected sheet, otherwise the
'   protection flags and the Allow* permissions
'
' ERROR POLICY
'   Raises errors normally
'
' DEPENDENCIES
'   tSheetProtectionState
'
' NOTES
'   Excel does not expose UserInterfaceOnly, so it is not captured
'
' UPDATED
'   2026-04-24
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME As String = "M_DEMO_BUILDER.DEMO_Sheet_CaptureProtectionState"

    Dim StateOut            As tSheetProtectionState   'Captured protection state

'------------------------------------------------------------------------------
' VALIDATE
'------------------------------------------------------------------------------
    'Return the default zero state when no worksheet was supplied
        If WS Is Nothing Then
            DEMO_Sheet_CaptureProtectionState = StateOut
            Exit Function
        End If

'------------------------------------------------------------------------------
' CAPTURE CORE STATE
'------------------------------------------------------------------------------
    'Capture whether the worksheet is protected on entry
        StateOut.WasProtected = WS.ProtectContents Or _
                                WS.ProtectDrawingObjects Or _
                                WS.ProtectScenarios

    'Leave after the core flag when the sheet is not protected
        If Not StateOut.WasProtected Then
            DEMO_Sheet_CaptureProtectionState = StateOut
            Exit Function
        End If

'------------------------------------------------------------------------------
' CAPTURE EXPOSED PROTECTION FLAGS
'------------------------------------------------------------------------------
    'Capture the main protection flags exposed by Excel
        StateOut.ProtectDrawingObjects = WS.ProtectDrawingObjects
        StateOut.ProtectContents = WS.ProtectContents
        StateOut.ProtectScenarios = WS.ProtectScenarios

    'Capture the Allow* permission flags exposed by Excel
        With WS.Protection
            StateOut.AllowFormattingCells = .AllowFormattingCells
            StateOut.AllowFormattingColumns = .AllowFormattingColumns
            StateOut.AllowFormattingRows = .AllowFormattingRows

            StateOut.AllowInsertingColumns = .AllowInsertingColumns
            StateOut.AllowInsertingRows = .AllowInsertingRows
            StateOut.AllowInsertingHyperlinks = .AllowInsertingHyperlinks

            StateOut.AllowDeletingColumns = .AllowDeletingColumns
            StateOut.AllowDeletingRows = .AllowDeletingRows

            StateOut.AllowSorting = .AllowSorting
            StateOut.AllowFiltering = .AllowFiltering
            StateOut.AllowUsingPivotTables = .AllowUsingPivotTables
        End With

'------------------------------------------------------------------------------
' ASSIGN RESULT
'------------------------------------------------------------------------------
    'Return the captured worksheet protection state
        DEMO_Sheet_CaptureProtectionState = StateOut

End Function

Private Sub DEMO_Sheet_ReProtectFromState( _
    ByVal WS As Worksheet, _
    ByVal ProtectPassword As String, _
    ByRef StateIn As tSheetProtectionState)
'
'------------------------------------------------------------------------------
'                         RE-PROTECT SHEET FROM STATE
'------------------------------------------------------------------------------
' PURPOSE
'   Re-protects a worksheet using a previously captured protection snapshot.
'
' WHY THIS EXISTS
'   DEMO_Sheet_Reset should restore the main protection flags and Allow*
'   permissions it can observe, instead of re-protecting with a minimal default
'   call only.
'
' INPUTS
'   WS
'     Worksheet to re-protect.
'
'   ProtectPassword
'     Password to pass back into Worksheet.Protect.
'
'   StateIn
'     Previously captured protection state.
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Does nothing for a missing sheet or a state that was not protected,
'   otherwise calls Worksheet.Protect with every captured flag
'
' ERROR POLICY
'   Raises errors normally, including a wrong password
'
' DEPENDENCIES
'   tSheetProtectionState
'
' NOTES
'   Excel does not expose the prior UserInterfaceOnly state for an already
'   protected worksheet, so this helper cannot restore that flag.
'
' UPDATED
'   2026-04-24
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' VALIDATE
'------------------------------------------------------------------------------
    'Leave when no worksheet was supplied
        If WS Is Nothing Then
            Exit Sub
        End If

    'Leave when the captured state says the sheet was not protected
        If Not StateIn.WasProtected Then
            Exit Sub
        End If

'------------------------------------------------------------------------------
' APPLY PROTECTION
'------------------------------------------------------------------------------
    'Re-protect the worksheet using the captured accessible protection flags
        WS.Protect Password:=ProtectPassword, _
                   DrawingObjects:=StateIn.ProtectDrawingObjects, _
                   Contents:=StateIn.ProtectContents, _
                   Scenarios:=StateIn.ProtectScenarios, _
                   AllowFormattingCells:=StateIn.AllowFormattingCells, _
                   AllowFormattingColumns:=StateIn.AllowFormattingColumns, _
                   AllowFormattingRows:=StateIn.AllowFormattingRows, _
                   AllowInsertingColumns:=StateIn.AllowInsertingColumns, _
                   AllowInsertingRows:=StateIn.AllowInsertingRows, _
                   AllowInsertingHyperlinks:=StateIn.AllowInsertingHyperlinks, _
                   AllowDeletingColumns:=StateIn.AllowDeletingColumns, _
                   AllowDeletingRows:=StateIn.AllowDeletingRows, _
                   AllowSorting:=StateIn.AllowSorting, _
                   AllowFiltering:=StateIn.AllowFiltering, _
                   AllowUsingPivotTables:=StateIn.AllowUsingPivotTables

End Sub

Private Function DEMO_BuildOnActionText( _
    ByVal ActionMacro As String) _
    As String
'
'------------------------------------------------------------------------------
'                             BUILD ONACTION TEXT
'------------------------------------------------------------------------------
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
' UPDATED
'   2026-04-24
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' NORMALIZE MACRO TEXT
'------------------------------------------------------------------------------
    'Use the default placeholder when blank
        If VBA.Len(VBA.Trim$(ActionMacro)) = 0 Then
            ActionMacro = "DEMO_DEMOButton_NotAssigned"
        End If
    'Preserve already qualified workbook!macro text
        If VBA.InStr(1, ActionMacro, "!", vbTextCompare) > 0 Then
            DEMO_BuildOnActionText = ActionMacro
            Exit Function
        End If

'------------------------------------------------------------------------------
' BUILD QUALIFIED ONACTION
'------------------------------------------------------------------------------
    'Qualify the macro against the workbook containing this module
        DEMO_BuildOnActionText = _
            "'" & VBA.Replace(ThisWorkbook.Name, "'", "''") & "'!" & ActionMacro

End Function
