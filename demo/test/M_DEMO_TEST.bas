Attribute VB_Name = "M_DEMO_TEST"

Option Explicit

'
'-------------------------------------------------------------------------------
' MODULE: M_DEMO_TEST
'-------------------------------------------------------------------------------
' PURPOSE
'   Holds the regression suites of the demo builder, DemoFastMode and
'   DemoBuilder, as a package that is imported only with demo/
'
' WHY THIS EXISTS
'   These suites used to live in M_cDP_Test, so the core regression package
'   needed demo/ to compile, and a change to the demo builder could break the
'   harness (#35). Kept here, src/ and test/ compile and run without demo/,
'   and the demo coverage is not lost: it runs whenever this module is
'   imported
'
' INPUTS
'   None at module level
'
' RETURNS
'   Nothing at module level
'
' BEHAVIOR
'   The harness, from M_cDP_TestSupport, asks DEMO_TST_IsInstalled through
'   Application.Run whether this module is present. When it is, the harness dispatches each demo suite
'   through its own TST_DP_RunSuiteSafe boundary, and DEMO_TST_RunSuite runs
'   the suite named. The suites record their results in the harness's result
'   sheet through the harness's assertion helpers
'
' ERROR POLICY
'   Each suite records its own failures and continues. DEMO_TST_RunSuite
'   raises for a suite name it does not know; the harness records it as an
'   escaped suite error
'
' DEPENDENCIES
'   M_cDP_TestSupport
'   M_DEMO_BUILDER, M_DEMO_FASTMODE, M_DEMO_FORMAT, M_DEMO_TABLE,
'   M_DEMO_BUTTONS
'   M_DP_Core
'   Excel object model
'
' NOTES
'   Import order for a full regression project: src/, the eight
'   test/M_cDP_Test*.bas modules, demo/M_DP_DEMO.bas, the five
'   demo/M_DEMO_*.bas builder modules, then this module. Without test/ this
'   module does not compile, which is why it lives in demo/test/ and not in
'   demo/
'
'   No procedure here appears in the Macro dialog: the public ones take an
'   argument or return a value
'
' UPDATED
'   2026-12-12
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' PRIVATE CONSTANTS
'-------------------------------------------------------------------------------
    Private Const DEMO_TST_ERR_UNKNOWN_SUITE    As Long = vbObjectError + 2870  'Raised for a suite name not run here


'
'-------------------------------------------------------------------------------
'
'                             HARNESS ENTRY POINTS
'
'-------------------------------------------------------------------------------
'

Public Function DEMO_TST_IsInstalled() As Boolean

'
'-------------------------------------------------------------------------------
'                      REPORT THAT THE PACKAGE IS IMPORTED
'-------------------------------------------------------------------------------
' PURPOSE
'   Answers True, so the harness knows the demo test package is in the project
'
' WHY THIS EXISTS
'   The harness must compile without this module, so it reaches it only by name
'   through Application.Run. A probe that answers True is the one way to tell
'   "imported" from "not imported" without running a suite
'
' INPUTS
'   None
'
' RETURNS
'   True
'
' BEHAVIOR
'   Returns True and changes nothing
'
' ERROR POLICY
'   None
'
' DEPENDENCIES
'   None
'
' NOTES
'   The harness reads any failure to run the probe as "not imported"
'
' Author: Daniele Penza
' Updated: 2026-12-07
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' RETURN VALUE
'-------------------------------------------------------------------------------
    'Report that this module is part of the project
        DEMO_TST_IsInstalled = True

End Function

Public Sub DEMO_TST_RunSuite(ByVal SuiteName As String)

'
'-------------------------------------------------------------------------------
'                              RUN ONE DEMO SUITE
'-------------------------------------------------------------------------------
' PURPOSE
'   Runs the demo suite the harness names
'
' WHY THIS EXISTS
'   The harness dispatches its suites by name inside TST_DP_RunSuiteSafe. The
'   demo suites are Private to this module, so this is the one name the
'   harness runs for all of them
'
' INPUTS
'   SuiteName
'     DemoFastMode or DemoBuilder, compared without regard to case or
'     surrounding spaces
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Runs the matching suite. The harness has already set the current suite
'   name, counted the dispatch and armed its own error boundary
'
' ERROR POLICY
'   Raises DEMO_TST_ERR_UNKNOWN_SUITE with PROC_NAME as the source for any
'   other name. Suite failures are recorded by the suites themselves
'
' DEPENDENCIES
'   DEMO_TST_Suite_DemoFastMode
'   DEMO_TST_Suite_DemoBuilder
'
' NOTES
'   Public only so Application.Run can reach it; it takes an argument, so it
'   does not appear in the Macro dialog
'
' Author: Daniele Penza
' Updated: 2026-12-07
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME As String = "M_DEMO_TEST.DEMO_TST_RunSuite"

'-------------------------------------------------------------------------------
' DISPATCH SUITE
'-------------------------------------------------------------------------------
    'Run the suite the harness named
        Select Case VBA.UCase$(VBA.Trim$(SuiteName))

            Case "DEMOFASTMODE"
                DEMO_TST_Suite_DemoFastMode

            Case "DEMOBUILDER"
                DEMO_TST_Suite_DemoBuilder

            Case Else
                Err.Raise DEMO_TST_ERR_UNKNOWN_SUITE, PROC_NAME, _
                    "Unknown demo suite: " & SuiteName

        End Select

End Sub

'
'-------------------------------------------------------------------------------
'
'                                  DEMO SUITES
'
'-------------------------------------------------------------------------------
'

Private Sub DEMO_TST_Suite_DemoFastMode()

'
'-------------------------------------------------------------------------------
'                             DEMO FAST MODE SUITE
'-------------------------------------------------------------------------------
' PURPOSE
'   Validates the demo builder's fast-mode entry and exit as a transaction, and
'   the button-grid specification contract of DEMO_Btn_AddGrid
'
' WHY THIS EXISTS
'   DEMO_FastMode_Begin captured and mutated four Application properties in
'   sequence with no rollback, so a failure partway through left Excel half in
'   fast mode with the caller holding an incomplete snapshot. End restored
'   sequentially too, so one failed restoration abandoned the rest
'
'   Losing EnableEvents that way is invisible: the caller sees no error, only a
'   workbook that has silently stopped reacting
'
'   DEMO_Btn_AddGrid passed a fill colour into the IsPrimary parameter of
'   DEMO_Btn_Add, so every grid button came out primary whatever its
'   specification said, and a button created without an action pointed at a
'   macro that did not exist (#183)
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Drives DEMO_FastMode_Begin and DEMO_FastMode_End against real Application
'   state, with faults injected at entry and restoration boundaries
'
'   Builds a button grid on the scratch sheet and asserts each button's fill
'   colour and action, then asserts that a specification element of any other
'   type raises before its button is created
'
' ERROR POLICY
'   Records suite-level failures and continues. Restores the harness's own
'   Application state and deletes every grid button on every path
'
' DEPENDENCIES
'   DEMO_FastMode_Begin
'   DEMO_FastMode_End
'   DEMO_FastMode_Test_ArmFault
'   tDEMOFastModeState
'   DEMO_Btn_AddGrid
'   DEMO_DEMOButton_NotAssigned
'   DEMO_COLOR_BUTTON_PRIMARY_FILL
'   DEMO_COLOR_BUTTON_SECONDARY_FILL
'   TST_DP_GetScratchSheet
'   TST_DP_AssertTrue, TST_DP_AssertFalse, TST_DP_AssertEqualsLong,
'   TST_DP_RecordFail and TST_DP_ShapeExists of M_cDP_TestSupport
'
' NOTES
'   These cases mutate real Application state deliberately: the contract is about
'   what Excel is left holding, and a mocked property would prove nothing. The
'   run's own values are captured on entry and restored in both exit paths
'
'   This suite lived in M_cDP_Test until #35 moved it here, so the core
'   regression package compiles without demo/. The harness still runs it, by
'   name, when this module is imported
'
'   The record is declared locally. Every fact the transaction reports lives in
'   tDEMOFastModeState, so no observation seam is needed and an abandoned record
'   can never lock out a later run
'
'   The button-grid cases share this suite because they were the harness's
'   first demo-builder cases, and they keep their suite name in the results
'
'   DEMO_DEMOButton_NotAssigned shows a message box, so it is never run here.
'   It is named only in a branch that never executes, which still makes the
'   project fail to compile if the placeholder is removed or renamed
'
' Author: Daniele Penza
' Updated: 2026-12-07
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME As String = "M_DEMO_TEST.DEMO_TST_Suite_DemoFastMode"

    Const INJECTED_ERROR    As Long = vbObjectError + 2850              'Error number the injected faults report
    Const SPEC_ERROR        As Long = vbObjectError + 2162              'Error DEMO_Btn_AddGrid raises for a bad element
    Const GRID_PREFIX       As String = "TST_DP_GRID_"                  'Name prefix of every grid button the suite creates
    Const GRID_MACRO        As String = "TST_DP_GridSpecMacro"          'Action named by a specification; read back, never run
    Const PLACEHOLDER       As String = "DEMO_DEMOButton_NotAssigned"   'Action of a button created without one

    Dim Scratch As Excel.Worksheet      'Harness scratch worksheet
    Dim State   As tDEMOFastModeState   'Record under test
    Dim Inert   As tDEMOFastModeState   'Record that never entered fast mode

    Dim RunScreen   As Boolean          'Harness ScreenUpdating on entry
    Dim RunEvents   As Boolean          'Harness EnableEvents on entry
    Dim RunAlerts   As Boolean          'Harness DisplayAlerts on entry
    Dim RunCalc     As XlCalculation    'Harness Calculation on entry

    Dim AppliedAll      As Boolean  'All four properties reported as applied
    Dim FastValues      As Boolean  'Excel actually sits at the fast-mode values
    Dim RestoredExact   As Boolean  'Captured values came back exactly
    Dim ReEntryRaised   As Boolean  'A second Begin on an active record raised
    Dim RollbackClean   As Boolean  'A failed Begin left every property as found
    Dim BeginErrNumber  As Long     'Error a failed Begin reported
    Dim InertRaised     As Boolean  'End on an inert record raised
    Dim SecondEndRaised As Boolean  'A second End raised

    Dim EntryFaults         As Variant              'Capture and apply boundaries swept
    Dim ExitFaults          As Variant              'Restore boundaries swept
    Dim FaultIndex          As Long                 'Sweep index
    Dim Swept               As tDEMOFastModeState   'Record used by the sweeps
    Dim EntryPrimaryHeld    As Boolean              'Every entry boundary raised its injected error
    Dim EntryStateClean     As Boolean              'Every entry boundary left Excel as found
    Dim ExitCounted         As Boolean              'Every restore boundary counted one failure
    Dim ExitOthersRan       As Boolean              'Every restore boundary restored the others
    Dim CompoundErr         As Long                 'Primary error of the compound rollback case
    Dim ResolvedNumber      As Long                 'Resolver output number
    Dim ResolvedText        As String               'Resolver output description
    Dim ResolverSaysFail    As Boolean              'Resolver verdict
    Dim Clean               As tDEMOFastModeState   'Record with nothing recorded
    Dim RollbackCounted     As Boolean              'A real rollback failure was counted
    Dim RollbackNamed       As Boolean              'The rollback detail names the property
    Dim RollbackOthersRan   As Boolean              'Rollback steps after the failure still ran
    Dim CompoundResolved    As String               'Resolver text for the compound failure

    Dim GridAnchor      As Excel.Range  'Scratch cell the button grid is anchored to
    Dim GridSpecs       As Variant      'Button specifications under test
    Dim GridErrNumber   As Long         'Error a rejected specification raised
    Dim ActionText      As String       'OnAction text read back from a grid button

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
    'Enable suite-level error handling
        On Error GoTo SuiteFail
    'Resolve the harness scratch worksheet
        Set Scratch = TST_DP_GetScratchSheet()
    'Capture the run's own Application state before anything moves it
        RunScreen = Excel.Application.ScreenUpdating
        RunEvents = Excel.Application.EnableEvents
        RunAlerts = Excel.Application.DisplayAlerts
        RunCalc = Excel.Application.Calculation
    'Never let an armed fault survive into this suite
        DEMO_FastMode_Test_ArmFault VBA.vbNullString, 0

'-------------------------------------------------------------------------------
' ENTRY CAPTURES AND APPLIES
'-------------------------------------------------------------------------------
    'Put Excel into values that differ from fast mode, so a restoration that does
    'nothing cannot pass by coincidence
        Excel.Application.ScreenUpdating = True
        Excel.Application.DisplayAlerts = True
        Excel.Application.Calculation = xlCalculationAutomatic

        DEMO_FastMode_Begin State
        AppliedAll = State.Active And State.Captured And _
            State.ScreenUpdatingApplied And State.EnableEventsApplied And _
            State.DisplayAlertsApplied And State.CalculationApplied
        FastValues = (Excel.Application.ScreenUpdating = False) And _
            (Excel.Application.DisplayAlerts = False) And _
            (Excel.Application.Calculation = xlCalculationManual)

'-------------------------------------------------------------------------------
' RE-ENTRY ON AN ACTIVE RECORD IS REFUSED
'-------------------------------------------------------------------------------
    'A second Begin would capture the values fast mode just applied and store
    'them as the caller's originals
        On Error Resume Next
        Err.Clear
        DEMO_FastMode_Begin State
        ReEntryRaised = (Err.Number <> 0)
        Err.Clear
    'Restore this procedure's own handler after its own error-mode change
        On Error GoTo SuiteFail

'-------------------------------------------------------------------------------
' EXIT RESTORES EXACTLY
'-------------------------------------------------------------------------------
        DEMO_FastMode_End State
        RestoredExact = (Excel.Application.ScreenUpdating = True) And _
            (Excel.Application.DisplayAlerts = True) And _
            (Excel.Application.Calculation = xlCalculationAutomatic) And _
            (State.RestoreFailureCount = 0) And _
            (State.Active = False)

'-------------------------------------------------------------------------------
' A SECOND EXIT IS INERT
'-------------------------------------------------------------------------------
        On Error Resume Next
        Err.Clear
        DEMO_FastMode_End State
        SecondEndRaised = (Err.Number <> 0)
        Err.Clear
    'Restore this procedure's own handler after its own error-mode change
        On Error GoTo SuiteFail

'-------------------------------------------------------------------------------
' AN EXIT ON A RECORD THAT NEVER ENTERED IS INERT
'-------------------------------------------------------------------------------
        On Error Resume Next
        Err.Clear
        DEMO_FastMode_End Inert
        InertRaised = (Err.Number <> 0)
        Err.Clear
    'Restore this procedure's own handler after its own error-mode change
        On Error GoTo SuiteFail

'-------------------------------------------------------------------------------
' A PARTIAL ENTRY ROLLS ITSELF BACK
'-------------------------------------------------------------------------------
    'Fail on the third property, so two are already applied when it stops
        Excel.Application.ScreenUpdating = True
        Excel.Application.DisplayAlerts = True
        Excel.Application.Calculation = xlCalculationAutomatic

        DEMO_FastMode_Test_ArmFault "Begin.DisplayAlerts", INJECTED_ERROR
        On Error Resume Next
        Err.Clear
        DEMO_FastMode_Begin State
        BeginErrNumber = Err.Number
        Err.Clear
    'Restore this procedure's own handler after its own error-mode change
        On Error GoTo SuiteFail

        RollbackClean = (Excel.Application.ScreenUpdating = True) And _
            (Excel.Application.DisplayAlerts = True) And _
            (Excel.Application.Calculation = xlCalculationAutomatic) And _
            (State.Active = False) And (State.Captured = False) And _
            (State.ScreenUpdatingApplied = False) And _
            (State.EnableEventsApplied = False)

'-------------------------------------------------------------------------------
' ASSERT ENTRY, EXIT AND ROLLBACK
'-------------------------------------------------------------------------------
    'Entry reports every property it changed
        TST_DP_AssertTrue "Entry captures and applies all four properties", _
            AppliedAll
    'Excel really sits at the fast-mode values
        TST_DP_AssertTrue "Entry leaves Excel at the fast-mode values", FastValues
    'A second entry on an active record is refused
        TST_DP_AssertTrue "Re-entry on an active record is refused", ReEntryRaised
    'Exit restores what the caller had, not what fast mode applied
        TST_DP_AssertTrue "Exit restores the captured values exactly", RestoredExact
    'Exit is safe to repeat
        TST_DP_AssertFalse "A second exit does not raise", SecondEndRaised
    'Exit is safe on a record that never entered
        TST_DP_AssertFalse "Exit on a record that never entered does not raise", _
            InertRaised
    'A failed entry raises the failure that stopped it, not a rollback error
        TST_DP_AssertEqualsLong "A failed entry preserves the original error", _
            INJECTED_ERROR, BeginErrNumber
    'A failed entry leaves Excel and the record exactly as it found them
        TST_DP_AssertTrue "A failed entry rolls back every applied property", _
            RollbackClean

'-------------------------------------------------------------------------------
' ONE FAILED RESTORATION DOES NOT ABANDON THE REST
'-------------------------------------------------------------------------------
    'Enter cleanly, then fail the second restoration. The remaining two must
    'still be restored, which is the half of the contract a sequential End lost
        Excel.Application.ScreenUpdating = True
        Excel.Application.DisplayAlerts = True
        Excel.Application.Calculation = xlCalculationAutomatic

        DEMO_FastMode_Begin State
        DEMO_FastMode_Test_ArmFault "End.EnableEvents", INJECTED_ERROR
        DEMO_FastMode_End State

        TST_DP_AssertEqualsLong "A failed restoration is counted", _
            1, State.RestoreFailureCount
        TST_DP_AssertTrue "The failure detail names the property", _
            VBA.InStr(1, State.RestoreFailureDetail, "EnableEvents", _
                vbBinaryCompare) > 0
        TST_DP_AssertTrue "Restorations after the failure still ran", _
            (Excel.Application.DisplayAlerts = True) And _
            (Excel.Application.Calculation = xlCalculationAutomatic)
        TST_DP_AssertTrue "Restorations before the failure still ran", _
            Excel.Application.ScreenUpdating = True
        TST_DP_AssertFalse "The record is released despite the failure", _
            State.Active

'-------------------------------------------------------------------------------
' EVERY ENTRY BOUNDARY ROLLS BACK COMPLETELY
'-------------------------------------------------------------------------------
    'Capture and apply are eight separate boundaries. Hand-picking one proves
    'only that one, so the whole set is swept and the aggregate asserted
        EntryFaults = VBA.Array( _
            "Capture.ScreenUpdating", "Capture.EnableEvents", _
            "Capture.DisplayAlerts", "Capture.Calculation", _
            "Begin.ScreenUpdating", "Begin.EnableEvents", _
            "Begin.DisplayAlerts", "Begin.Calculation")

        EntryPrimaryHeld = True
        EntryStateClean = True
        For FaultIndex = LBound(EntryFaults) To UBound(EntryFaults)
            Excel.Application.ScreenUpdating = True
            Excel.Application.DisplayAlerts = True
            Excel.Application.Calculation = xlCalculationAutomatic

            DEMO_FastMode_Test_ArmFault VBA.CStr(EntryFaults(FaultIndex)), INJECTED_ERROR
            On Error Resume Next
            Err.Clear
            DEMO_FastMode_Begin Swept
            If Err.Number <> INJECTED_ERROR Then EntryPrimaryHeld = False
            Err.Clear
            'Restore this procedure's own handler after its own error-mode change
            On Error GoTo SuiteFail

            If Excel.Application.ScreenUpdating <> True Then EntryStateClean = False
            If Excel.Application.DisplayAlerts <> True Then EntryStateClean = False
            If Excel.Application.Calculation <> xlCalculationAutomatic Then EntryStateClean = False
            If Swept.Active Then EntryStateClean = False
            If Swept.Captured Then EntryStateClean = False
        Next FaultIndex

'-------------------------------------------------------------------------------
' EVERY RESTORE BOUNDARY IS INDEPENDENT
'-------------------------------------------------------------------------------
    'One failed restoration must not abandon the others, at every boundary
        ExitFaults = VBA.Array("End.ScreenUpdating", "End.EnableEvents", _
            "End.DisplayAlerts", "End.Calculation")

        ExitCounted = True
        ExitOthersRan = True
        For FaultIndex = LBound(ExitFaults) To UBound(ExitFaults)
            Excel.Application.ScreenUpdating = True
            Excel.Application.DisplayAlerts = True
            Excel.Application.Calculation = xlCalculationAutomatic

            DEMO_FastMode_Begin Swept
            DEMO_FastMode_Test_ArmFault VBA.CStr(ExitFaults(FaultIndex)), INJECTED_ERROR
            DEMO_FastMode_End Swept

            If Swept.RestoreFailureCount <> 1 Then ExitCounted = False
            If Swept.Active Then ExitCounted = False
            'Whichever property was faulted, the others must have been restored
            If VBA.CStr(ExitFaults(FaultIndex)) <> "End.ScreenUpdating" Then
                If Excel.Application.ScreenUpdating <> True Then ExitOthersRan = False
            End If
            If VBA.CStr(ExitFaults(FaultIndex)) <> "End.DisplayAlerts" Then
                If Excel.Application.DisplayAlerts <> True Then ExitOthersRan = False
            End If
            If VBA.CStr(ExitFaults(FaultIndex)) <> "End.Calculation" Then
                If Excel.Application.Calculation <> xlCalculationAutomatic Then ExitOthersRan = False
            End If
            'Put Excel back for the next iteration whatever this one left behind
            Excel.Application.ScreenUpdating = True
            Excel.Application.EnableEvents = RunEvents
            Excel.Application.DisplayAlerts = True
            Excel.Application.Calculation = xlCalculationAutomatic
        Next FaultIndex

'-------------------------------------------------------------------------------
' A ROLLBACK FAILURE IS RECORDED WITHOUT DISPLACING THE PRIMARY
'-------------------------------------------------------------------------------
    'Fail entry at the third property and fail one of its rollbacks. The entry
    'error must survive, the rollback failure must be counted separately, and the
    'remaining rollback steps must still run
        Excel.Application.ScreenUpdating = True
        Excel.Application.DisplayAlerts = True
        Excel.Application.Calculation = xlCalculationAutomatic

    'Two faults are staged. The entry fault fires at the third property, so
    'ScreenUpdating and EnableEvents are already applied; the rollback fault then
    'fires while EnableEvents is being undone. A single-slot injector could not
    'do this: the entry fault consumes it and rollback runs clean
        DEMO_FastMode_Test_ArmFault "Begin.DisplayAlerts", INJECTED_ERROR
        DEMO_FastMode_Test_ArmFault "Rollback.EnableEvents", INJECTED_ERROR
        On Error Resume Next
        Err.Clear
        DEMO_FastMode_Begin Swept
        CompoundErr = Err.Number
        Err.Clear
    'Restore this procedure's own handler after its own error-mode change
        On Error GoTo SuiteFail

    'The rollback failure must be counted and named, and the rollback steps after
    'it must still have run. ScreenUpdating is applied before EnableEvents, so it
    'is rolled back after it
        RollbackCounted = (Swept.RollbackFailureCount = 1)
        RollbackNamed = (VBA.InStr(1, Swept.RollbackFailureDetail, "EnableEvents", _
            vbBinaryCompare) > 0)
        RollbackOthersRan = (Excel.Application.ScreenUpdating = True)
    'Resolve the operation outcome from the real compound record
        ResolverSaysFail = DEMO_FastMode_ResolveFailure(CompoundErr, "Primary cause", _
            Swept, ResolvedNumber, CompoundResolved)
    'EnableEvents was deliberately left unrolled; put it back before continuing
        Excel.Application.EnableEvents = RunEvents
        DEMO_FastMode_Test_ArmFault VBA.vbNullString, 0

'-------------------------------------------------------------------------------
' ASSERT THE BOUNDARY SWEEPS
'-------------------------------------------------------------------------------
    'Every capture and apply boundary reports the failure that stopped it
        TST_DP_AssertTrue "Every entry boundary raises its injected error", _
            EntryPrimaryHeld
    'Every capture and apply boundary leaves Excel and the record as it found them
        TST_DP_AssertTrue "Every entry boundary rolls back completely", _
            EntryStateClean
    'Every restore boundary counts exactly the restoration that failed
        TST_DP_AssertTrue "Every restore boundary counts one failure", ExitCounted
    'Every restore boundary still restores the properties it did not fault
        TST_DP_AssertTrue "Every restore boundary restores the others", ExitOthersRan
    'A failed entry reports the entry failure, not a rollback error
        TST_DP_AssertEqualsLong "A compound failure reports the entry error", _
            INJECTED_ERROR, CompoundErr
    'The rollback failure is counted separately from the entry failure
        TST_DP_AssertTrue "A failed rollback is counted", RollbackCounted
    'And it names the property it could not undo
        TST_DP_AssertTrue "The rollback detail names the property", RollbackNamed
    'Rollback steps after the failed one still ran
        TST_DP_AssertTrue "Rollback continues past a failed step", _
            RollbackOthersRan
    'The resolver keeps the entry error and appends the real rollback evidence
        TST_DP_AssertTrue "The resolver appends the real rollback failure", _
            ResolverSaysFail And _
            (ResolvedNumber = INJECTED_ERROR) And _
            (VBA.InStr(1, CompoundResolved, "rollback incomplete", _
                vbTextCompare) > 0) And _
            (VBA.InStr(1, CompoundResolved, "EnableEvents", vbBinaryCompare) > 0)

'-------------------------------------------------------------------------------
' ASSERT THE OPERATION OUTCOME RESOLVER
'-------------------------------------------------------------------------------
    'A clean operation is a success
        ResolverSaysFail = DEMO_FastMode_ResolveFailure(0, VBA.vbNullString, _
            Clean, ResolvedNumber, ResolvedText)
        TST_DP_AssertFalse "A clean operation resolves to success", ResolverSaysFail

    'A primary failure is reported unchanged
        ResolverSaysFail = DEMO_FastMode_ResolveFailure(INJECTED_ERROR, "Primary cause", _
            Clean, ResolvedNumber, ResolvedText)
        TST_DP_AssertEqualsLong "A primary failure keeps its error number", _
            INJECTED_ERROR, ResolvedNumber
        TST_DP_AssertTrue "A primary failure keeps its causal description", _
            VBA.InStr(1, ResolvedText, "Primary cause", vbBinaryCompare) > 0

    'Cleanup evidence accompanies the primary rather than replacing it
        Clean.RestoreFailureCount = 1
        Clean.RestoreFailureDetail = "EnableEvents | Error=5 | injected"
        ResolverSaysFail = DEMO_FastMode_ResolveFailure(INJECTED_ERROR, "Primary cause", _
            Clean, ResolvedNumber, ResolvedText)
        TST_DP_AssertEqualsLong "Cleanup evidence does not replace the primary number", _
            INJECTED_ERROR, ResolvedNumber
        TST_DP_AssertTrue "Cleanup evidence is appended to the primary cause", _
            (VBA.InStr(1, ResolvedText, "Primary cause", vbBinaryCompare) > 0) And _
            (VBA.InStr(1, ResolvedText, "EnableEvents", vbBinaryCompare) > 0)

    'A successful build with unrestored state is still a failed operation
        ResolverSaysFail = DEMO_FastMode_ResolveFailure(0, VBA.vbNullString, _
            Clean, ResolvedNumber, ResolvedText)
        TST_DP_AssertTrue "An unrestored Application fails a successful build", _
            ResolverSaysFail
        TST_DP_AssertTrue "The cleanup failure names the property", _
            VBA.InStr(1, ResolvedText, "EnableEvents", vbBinaryCompare) > 0

'-------------------------------------------------------------------------------
' GRID BUTTONS ARE STYLED AS THEIR SPECIFICATIONS ASK
'-------------------------------------------------------------------------------
    'One specification of each accepted form: name and caption only, IsPrimary
    'alone, ActionMacro followed by IsPrimary, and IsPrimary True stated. Before
    '#183 all four came out primary, because the colour reached IsPrimary
        Set GridAnchor = Scratch.Range("X40")
        GridSpecs = VBA.Array( _
            VBA.Array(GRID_PREFIX & "N1", "Default"), _
            VBA.Array(GRID_PREFIX & "N2", "Secondary", False), _
            VBA.Array(GRID_PREFIX & "N3", "Secondary with action", GRID_MACRO, False), _
            VBA.Array(GRID_PREFIX & "N4", "Primary", True))
        DEMO_Btn_AddGrid Scratch, GridAnchor, GridSpecs

    'Compare against the design tokens DEMO_Btn_Add applies for each style
        TST_DP_AssertEqualsLong "Grid button without a style option is primary", _
            DEMO_COLOR_BUTTON_PRIMARY_FILL, _
            Scratch.Shapes(GRID_PREFIX & "N1").Fill.ForeColor.RGB
        TST_DP_AssertEqualsLong "Grid button with IsPrimary False is secondary", _
            DEMO_COLOR_BUTTON_SECONDARY_FILL, _
            Scratch.Shapes(GRID_PREFIX & "N2").Fill.ForeColor.RGB
        TST_DP_AssertEqualsLong "Grid button with an action and IsPrimary False is secondary", _
            DEMO_COLOR_BUTTON_SECONDARY_FILL, _
            Scratch.Shapes(GRID_PREFIX & "N3").Fill.ForeColor.RGB
        TST_DP_AssertEqualsLong "Grid button with IsPrimary True is primary", _
            DEMO_COLOR_BUTTON_PRIMARY_FILL, _
            Scratch.Shapes(GRID_PREFIX & "N4").Fill.ForeColor.RGB

'-------------------------------------------------------------------------------
' GRID BUTTONS POINT AT A MACRO THAT EXISTS
'-------------------------------------------------------------------------------
    'OnAction is workbook-qualified as 'Book'!Macro, so the macro name is the text
    'after the last "!". Comparing only that part keeps the assertion independent
    'of the host workbook's name
        ActionText = Scratch.Shapes(GRID_PREFIX & "N1").OnAction
        TST_DP_AssertEqualsString "Grid button without an action gets the placeholder", _
            PLACEHOLDER, VBA.Mid$(ActionText, VBA.InStrRev(ActionText, "!") + 1)
        ActionText = Scratch.Shapes(GRID_PREFIX & "N2").OnAction
        TST_DP_AssertEqualsString "Grid button with only IsPrimary gets the placeholder", _
            PLACEHOLDER, VBA.Mid$(ActionText, VBA.InStrRev(ActionText, "!") + 1)
        ActionText = Scratch.Shapes(GRID_PREFIX & "N3").OnAction
        TST_DP_AssertEqualsString "Grid button keeps the action its specification names", _
            GRID_MACRO, VBA.Mid$(ActionText, VBA.InStrRev(ActionText, "!") + 1)

    'The placeholder shows a message box, so running it would stop an unattended
    'run. Naming it in a branch that never executes proves at compile time that
    'the macro the buttons above point at exists
        If False Then DEMO_DEMOButton_NotAssigned

'-------------------------------------------------------------------------------
' ANY OTHER SPECIFICATION ELEMENT IS REJECTED BEFORE A BUTTON IS CREATED
'-------------------------------------------------------------------------------
    'A legacy numeric fill colour in the 3rd element used to be converted
    'silently. It must now raise, and no button may be left for that item
        GridSpecs = VBA.Array( _
            VBA.Array(GRID_PREFIX & "E3", "Colour as 3rd element", 13145700))
        On Error Resume Next
        Err.Clear
        DEMO_Btn_AddGrid Scratch, GridAnchor, GridSpecs
        GridErrNumber = Err.Number
        Err.Clear
    'Restore this procedure's own handler after its own error-mode change
        On Error GoTo SuiteFail

        TST_DP_AssertEqualsLong "A numeric 3rd grid element raises the specification error", _
            SPEC_ERROR, GridErrNumber
        TST_DP_AssertFalse "A rejected 3rd grid element creates no button", _
            TST_DP_ShapeExists(Scratch, GRID_PREFIX & "E3")

    'The 4th element accepts only IsPrimary
        GridSpecs = VBA.Array( _
            VBA.Array(GRID_PREFIX & "E4", "Colour as 4th element", GRID_MACRO, 13145700))
        On Error Resume Next
        Err.Clear
        DEMO_Btn_AddGrid Scratch, GridAnchor, GridSpecs
        GridErrNumber = Err.Number
        Err.Clear
    'Restore this procedure's own handler after its own error-mode change
        On Error GoTo SuiteFail

        TST_DP_AssertEqualsLong "A non-Boolean 4th grid element raises the specification error", _
            SPEC_ERROR, GridErrNumber
        TST_DP_AssertFalse "A rejected 4th grid element creates no button", _
            TST_DP_ShapeExists(Scratch, GRID_PREFIX & "E4")

'-------------------------------------------------------------------------------
' EXIT PROCEDURE
'-------------------------------------------------------------------------------
SuiteExit:
    'Disarm any fault and put the run's own Application state back
        On Error Resume Next
        DEMO_FastMode_Test_ArmFault VBA.vbNullString, 0
        Excel.Application.Calculation = RunCalc
        Excel.Application.DisplayAlerts = RunAlerts
        Excel.Application.EnableEvents = RunEvents
        Excel.Application.ScreenUpdating = RunScreen
    'Delete every grid button the suite may have created, including the ones a
    'regression would leave behind for the rejected specifications
        Scratch.Shapes(GRID_PREFIX & "N1").Delete
        Scratch.Shapes(GRID_PREFIX & "N2").Delete
        Scratch.Shapes(GRID_PREFIX & "N3").Delete
        Scratch.Shapes(GRID_PREFIX & "N4").Delete
        Scratch.Shapes(GRID_PREFIX & "E3").Delete
        Scratch.Shapes(GRID_PREFIX & "E4").Delete
        Set GridAnchor = Nothing
        Set Scratch = Nothing
        Err.Clear
        On Error GoTo 0
    'Exit after the suite completes
        Exit Sub

'-------------------------------------------------------------------------------
' ERROR HANDLER
'-------------------------------------------------------------------------------
SuiteFail:
    'Record the failure and clear the error
        TST_DP_RecordFail "DemoFastMode suite failed", _
            "Error " & VBA.CStr(Err.Number) & " - " & Err.Description
        Err.Clear
    'Restore the run's Application state regardless
        Resume SuiteExit

End Sub

Private Sub DEMO_TST_Suite_DemoBuilder()

'
'-------------------------------------------------------------------------------
'                              DEMO BUILDER SUITE
'-------------------------------------------------------------------------------
' PURPOSE
'   Validates the contracts of the demo-builder helpers M_DP_DEMO composes the
'   demo from: argument validation and error sources, the sheet template, band
'   headers, input-cell formatting, table sections and shape buttons. Also
'   checks that the demo-package probe of M_DP_Core is silent when the demo is
'   installed
'
' WHY THIS EXISTS
'   #93 removed the builder's unused helpers, made the internal ones Private and
'   moved every error source to "M_DEMO_BUILDER.<procedure>". Only fast mode
'   and the button grid had regression coverage; the helpers the demo uses
'   every time it is built had none. Since #62 each error source names the
'   builder module that holds the procedure
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Calls the helpers on a scratch area and asserts what they leave on the
'   sheet, including a table section rebuilt in place and a button created
'   twice under the same name. Rejected calls are checked for their error
'   number and source
'
'   Builds one template sheet, TST_DP_TEMPLATE, in the workbook that holds the
'   scratch sheet, asserts its bands and hidden columns, and deletes it
'
' ERROR POLICY
'   Records suite-level failures and continues. Ends fast mode, deletes the
'   table, the button and the template sheet, and clears the scratch area on
'   every path
'
' DEPENDENCIES
'   DEMO_Sheet_BuildTemplate
'   DEMO_FastMode_Begin
'   DEMO_FastMode_End
'   DEMO_Write_BandHeader
'   DEMO_Format_InputCell
'   DEMO_Create_TableSection
'   DEMO_Table_AppendRow
'   DEMO_Btn_Add
'   DEMO_COLOR_INPUT_FILL
'   DEMO_COLOR_BUTTON_SECONDARY_FILL
'   M_DemoSheet_RequireDemoPackage
'   TST_DP_GetScratchSheet
'   TST_DP_AssertTrue, TST_DP_AssertFalse, TST_DP_AssertEqualsLong,
'   TST_DP_AssertEqualsString and TST_DP_RecordFail of M_cDP_TestSupport
'
' NOTES
'   Until #35 the harness built its result sheet with DEMO_Sheet_BuildTemplate,
'   so every run exercised a full template build. The harness now builds that
'   sheet itself, and the template case here keeps the build covered with the
'   same arguments
'
'   The demo-package probe case moved here from the RibbonDemo suite: only a
'   project that imports this module is known to hold the demo
'
'   Like DemoFastMode, this suite lived in M_cDP_Test until #35 and runs, by
'   name, when this module is imported
'
' Author: Daniele Penza
' Updated: 2026-12-12
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME         As String = "M_DEMO_TEST.DEMO_TST_Suite_DemoBuilder"
    Const TEMPLATE_SHEET    As String = "TST_DP_TEMPLATE"                   'Template sheet the suite builds and deletes
    Const AREA_ADDRESS      As String = "AA200:AF240"                       'Scratch area the suite writes and clears
    Const TABLE_NAME        As String = "TST_DP_BuilderTable"               'Table the suite builds and rebuilds
    Const BUTTON_NAME       As String = "TST_DP_BUILDER_BTN"                'Button the suite creates twice
    Const ACTION_MACRO      As String = "TST_DP_BuilderAction"              'Action named for the button; read back, never run
    Const PLACEHOLDER       As String = "DEMO_DEMOButton_NotAssigned"       'Action of a button created without one

    Dim Scratch     As Excel.Worksheet      'Harness scratch worksheet
    Dim HostBook    As Excel.Workbook       'Workbook that holds the scratch sheet
    Dim Template    As Excel.Worksheet      'Template sheet under test
    Dim Area        As Excel.Range          'Scratch area
    Dim Lo          As Excel.ListObject     'Table under test
    Dim FastState   As tDEMOFastModeState   'Record for the re-entry case
    Dim ErrNumber   As Long                 'Error a rejected call raised
    Dim ErrSource   As String               'Source of that error
    Dim ActionText  As String               'OnAction text read back from the button
    Dim ItemIndex   As Long                 'Shape or table loop index
    Dim MatchCount  As Long                 'Shapes or tables carrying the tested name

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
    'Enable suite-level error handling
        On Error GoTo SuiteFail
    'Resolve the harness scratch worksheet and the workbook that holds it
        Set Scratch = TST_DP_GetScratchSheet()
        Set HostBook = Scratch.Parent
    'Resolve the scratch area and start from empty cells
        Set Area = Scratch.Range(AREA_ADDRESS)
        Area.Clear

'-------------------------------------------------------------------------------
' TEMPLATE ARGUMENTS ARE REJECTED BEFORE THE WORKBOOK IS TOUCHED
'-------------------------------------------------------------------------------
    'A blank sheet name raises with the builder's qualified source
        On Error Resume Next
        Err.Clear
        DEMO_Sheet_BuildTemplate VBA.vbNullString
        ErrNumber = Err.Number
        ErrSource = Err.Source
        Err.Clear
        On Error GoTo SuiteFail
        TST_DP_AssertEqualsLong "A blank template sheet name raises 2000", _
            vbObjectError + 2000, ErrNumber
        TST_DP_AssertEqualsString "The template error names its procedure", _
            "M_DEMO_BUILDER.DEMO_Sheet_BuildTemplate", ErrSource
    'A frozen pane above row 2 is refused
        On Error Resume Next
        Err.Clear
        DEMO_Sheet_BuildTemplate "TST_DP_NeverBuilt", IsFrozenPane:=True, FreezeAtRow:=1
        ErrNumber = Err.Number
        Err.Clear
        On Error GoTo SuiteFail
        TST_DP_AssertEqualsLong "A freeze row below 2 raises 2013", _
            vbObjectError + 2013, ErrNumber

'-------------------------------------------------------------------------------
' THE TEMPLATE BUILDS A SHEET
'-------------------------------------------------------------------------------
    'Build a template sheet with the arguments the harness used for its result
    'sheet until #35
        DEMO_Sheet_BuildTemplate TEMPLATE_SHEET, "DATE PICKER", "Test Sheet", _
            FreezeAtRow:=5, TargetWorkbook:=HostBook
        Set Template = HostBook.Worksheets(TEMPLATE_SHEET)
    'The bands carry the title and the subtitle in their first cells
        TST_DP_AssertEqualsString "The template writes the title in B1", _
            "DATE PICKER", VBA.CStr(Template.Range("B1").Value)
        TST_DP_AssertEqualsString "The template writes the subtitle in B2", _
            "Test Sheet", VBA.CStr(Template.Range("B2").Value)
    'The columns after the separator are hidden and the content columns are not
        TST_DP_AssertTrue "The template hides the columns after the separator", _
            Template.Columns("O").Hidden
        TST_DP_AssertFalse "The template keeps the content columns visible", _
            Template.Columns("M").Hidden

'-------------------------------------------------------------------------------
' THE DEMO PACKAGE CHECK IS SILENT
'-------------------------------------------------------------------------------
    'This project imports the demo modules, so the check is silent
        On Error Resume Next
        Err.Clear
        M_DemoSheet_RequireDemoPackage
        ErrNumber = Err.Number
        Err.Clear
        On Error GoTo SuiteFail
        TST_DP_AssertEqualsLong "The demo package check is silent when the demo is installed", _
            0, ErrNumber

'-------------------------------------------------------------------------------
' FAST-MODE RE-ENTRY NAMES ITS PROCEDURE
'-------------------------------------------------------------------------------
    'A second Begin on an active record raises with the qualified source
        DEMO_FastMode_Begin FastState
        On Error Resume Next
        Err.Clear
        DEMO_FastMode_Begin FastState
        ErrNumber = Err.Number
        ErrSource = Err.Source
        Err.Clear
        On Error GoTo SuiteFail
        DEMO_FastMode_End FastState
        TST_DP_AssertEqualsLong "Fast-mode re-entry raises 2801", _
            vbObjectError + 2801, ErrNumber
        TST_DP_AssertEqualsString "The re-entry error names its procedure", _
            "M_DEMO_FASTMODE.DEMO_FastMode_Begin", ErrSource

'-------------------------------------------------------------------------------
' BAND HEADERS AND INPUT CELLS
'-------------------------------------------------------------------------------
    'A band writes its text in the first cell and centers it without merging
        DEMO_Write_BandHeader Scratch.Range("AA200:AD200"), "Band"
        TST_DP_AssertEqualsString "The band text is in the first cell", _
            "Band", VBA.CStr(Scratch.Range("AA200").Value)
        TST_DP_AssertTrue "The other band cells stay empty", _
            VBA.IsEmpty(Scratch.Range("AB200").Value)
        TST_DP_AssertFalse "The band is not merged", _
            Scratch.Range("AA200:AD200").MergeCells
        TST_DP_AssertEqualsLong "The band is centered across the selection", _
            xlCenterAcrossSelection, Scratch.Range("AA200").HorizontalAlignment
    'A band spanning two rows is refused with the builder's qualified source
        On Error Resume Next
        Err.Clear
        DEMO_Write_BandHeader Scratch.Range("AA202:AB203"), "Two rows"
        ErrNumber = Err.Number
        ErrSource = Err.Source
        Err.Clear
        On Error GoTo SuiteFail
        TST_DP_AssertEqualsLong "A two-row band raises 2042", _
            vbObjectError + 2042, ErrNumber
        TST_DP_AssertEqualsString "The band error names its procedure", _
            "M_DEMO_FORMAT.DEMO_Write_BandHeader", ErrSource
    'An input cell takes the builder's input fill
        DEMO_Format_InputCell Scratch.Range("AA205")
        TST_DP_AssertEqualsLong "An input cell takes the input fill", _
            DEMO_COLOR_INPUT_FILL, Scratch.Range("AA205").Interior.Color

'-------------------------------------------------------------------------------
' TABLE SECTIONS
'-------------------------------------------------------------------------------
    'A section creates a named table with its headers and one blank row
        Set Lo = DEMO_Create_TableSection(Scratch, _
            Scratch.Range("AA207:AC207"), "Section", _
            Scratch.Range("AA208"), VBA.Array("Alpha", "Beta", "Gamma"), _
            TABLE_NAME)
        TST_DP_AssertEqualsString "The table takes the requested name", TABLE_NAME, Lo.Name
        TST_DP_AssertEqualsLong "The table has one column per header", 3, Lo.ListColumns.Count
        TST_DP_AssertEqualsString "The table keeps the header captions", _
            "Beta", VBA.CStr(Lo.HeaderRowRange.Cells(1, 2).Value)
        TST_DP_AssertEqualsLong "The table starts with one blank row", 1, Lo.ListRows.Count
    'An appended row is written left to right and cut at the column count
        DEMO_Table_AppendRow Lo, VBA.Array(1, 2, 3, 4)
        TST_DP_AssertEqualsLong "Appending adds one row", 2, Lo.ListRows.Count
        TST_DP_AssertEqualsLong "The appended values fill the row", _
            3, VBA.CLng(Lo.DataBodyRange.Cells(2, 3).Value)
    'Rebuilding the section in place replaces the table and keeps its headers.
    'Before #93 the old table was deleted after the headers were written, and
    'ListObject.Delete cleared them
        Set Lo = DEMO_Create_TableSection(Scratch, _
            Scratch.Range("AA207:AC207"), "Section", _
            Scratch.Range("AA208"), VBA.Array("Alpha", "Beta", "Gamma"), _
            TABLE_NAME)
        TST_DP_AssertEqualsString "A rebuilt table keeps its first header", _
            "Alpha", VBA.CStr(Lo.HeaderRowRange.Cells(1, 1).Value)
        TST_DP_AssertEqualsLong "A rebuilt table starts again with one blank row", _
            1, Lo.ListRows.Count
        MatchCount = 0
        For ItemIndex = 1 To Scratch.ListObjects.Count
            If VBA.StrComp(Scratch.ListObjects(ItemIndex).Name, _
                TABLE_NAME, vbTextCompare) = 0 Then MatchCount = MatchCount + 1
        Next ItemIndex
        TST_DP_AssertEqualsLong "Rebuilding leaves one table with the name", 1, MatchCount

'-------------------------------------------------------------------------------
' SHAPE BUTTONS
'-------------------------------------------------------------------------------
    'A button created twice under one name replaces the first one
        DEMO_Btn_Add Scratch, BUTTON_NAME, "Builder", _
            Area.Cells(30, 1).Left, Area.Cells(30, 1).Top, 80, 20, ACTION_MACRO
        DEMO_Btn_Add Scratch, BUTTON_NAME, "Builder", _
            Area.Cells(30, 1).Left, Area.Cells(30, 1).Top, 80, 20, ACTION_MACRO
        MatchCount = 0
        For ItemIndex = 1 To Scratch.Shapes.Count
            If VBA.StrComp(Scratch.Shapes(ItemIndex).Name, _
                BUTTON_NAME, vbTextCompare) = 0 Then MatchCount = MatchCount + 1
        Next ItemIndex
        TST_DP_AssertEqualsLong "A second button with the name replaces the first", 1, MatchCount
    'A named action is workbook-qualified; compare the part after "!" so the
    'assertion does not depend on the host workbook's name
        ActionText = Scratch.Shapes(BUTTON_NAME).OnAction
        TST_DP_AssertTrue "A button action is workbook-qualified", _
            VBA.InStr(1, ActionText, "!", vbBinaryCompare) > 0
        TST_DP_AssertEqualsString "A button keeps the action it was given", _
            ACTION_MACRO, VBA.Mid$(ActionText, VBA.InStrRev(ActionText, "!") + 1)
    'A blank action falls back to the placeholder, and IsPrimary False is secondary
        DEMO_Btn_Add Scratch, BUTTON_NAME, "Builder", _
            Area.Cells(30, 1).Left, Area.Cells(30, 1).Top, 80, 20, VBA.vbNullString, False
        ActionText = Scratch.Shapes(BUTTON_NAME).OnAction
        TST_DP_AssertEqualsString "A blank button action gets the placeholder", _
            PLACEHOLDER, VBA.Mid$(ActionText, VBA.InStrRev(ActionText, "!") + 1)
        TST_DP_AssertEqualsLong "A button with IsPrimary False is secondary", _
            DEMO_COLOR_BUTTON_SECONDARY_FILL, _
            Scratch.Shapes(BUTTON_NAME).Fill.ForeColor.RGB

'-------------------------------------------------------------------------------
' EXIT PROCEDURE
'-------------------------------------------------------------------------------
SuiteExit:
    'Leave fast mode, delete what the suite built and clear the scratch area.
    'The run keeps alerts off, so deleting the template sheet does not prompt
        On Error Resume Next
        DEMO_FastMode_End FastState
        Scratch.ListObjects(TABLE_NAME).Delete
        Scratch.Shapes(BUTTON_NAME).Delete
        If Not Area Is Nothing Then Area.Clear
        If Not HostBook Is Nothing Then HostBook.Worksheets(TEMPLATE_SHEET).Delete
        Set Lo = Nothing
        Set Area = Nothing
        Set Template = Nothing
        Set HostBook = Nothing
        Set Scratch = Nothing
        Err.Clear
        On Error GoTo 0
    'Exit after the suite completes
        Exit Sub

'-------------------------------------------------------------------------------
' ERROR HANDLER
'-------------------------------------------------------------------------------
SuiteFail:
    'Record the suite-level failure and clear the error
        TST_DP_RecordFail "DemoBuilder suite failed", _
            "Error " & VBA.CStr(Err.Number) & " - " & Err.Description
        Err.Clear
    'Clean up regardless
        Resume SuiteExit

End Sub
