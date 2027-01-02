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
'   M_DP_DEMO (DP_Demo_CreateStartSheet)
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
'   2026-12-23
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
'   scratch sheet, asserts its bands and hidden columns, and deletes it. When
'   that workbook already has a sheet with the name, the suite records a
'   failure, skips the template case and leaves the sheet as it is
'
'   Ends with DEMO_TST_Case_StartCover, which checks the Start sheet cover in a
'   scratch workbook of its own (#312), and DEMO_TST_Case_DemoSheet, which
'   builds the real demo sheet in another and checks its layout (#92)
'
' ERROR POLICY
'   Records suite-level failures and continues. Ends fast mode, deletes the
'   table and the button, deletes the template sheet only when this run built
'   it, and clears the scratch area on every path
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
'   DEMO_TST_Case_StartCover
'   DEMO_TST_Case_DemoSheet
'   TST_DP_GetScratchSheet
'   TST_DP_SheetExists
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
'   The free-name check came with #301: before it, a sheet of the host
'   workbook named TST_DP_TEMPLATE was cleared by the build and deleted by
'   the cleanup
'
' Author: Daniele Penza
' Updated: 2026-12-26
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
    Dim OwnsSheet   As Boolean              'True once this run builds the template sheet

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
    'Leave a sheet that already carries the name untouched: the build would
    'clear it and the cleanup would delete it
        If TST_DP_SheetExists(HostBook, TEMPLATE_SHEET) Then
            'Record why the template case does not run
            TST_DP_RecordFail "The template case needs a free sheet name", _
                "Worksheet " & TEMPLATE_SHEET & " already exists in the host " & _
                "workbook; it is left unchanged and the template case is skipped"
        Else
            'Build a template sheet with the arguments the harness used for
            'its result sheet until #35; from here on the sheet belongs to
            'this run
            OwnsSheet = True
            DEMO_Sheet_BuildTemplate TEMPLATE_SHEET, "DATE PICKER", "Test Sheet", _
                FreezeAtRow:=5, TargetWorkbook:=HostBook
            Set Template = HostBook.Worksheets(TEMPLATE_SHEET)
            'The bands carry the title and the subtitle in their first cells
            TST_DP_AssertEqualsString "The template writes the title in B1", _
                "DATE PICKER", VBA.CStr(Template.Range("B1").Value)
            TST_DP_AssertEqualsString "The template writes the subtitle in B2", _
                "Test Sheet", VBA.CStr(Template.Range("B2").Value)
            'The columns after the separator are hidden and the content
            'columns are not
            TST_DP_AssertTrue "The template hides the columns after the separator", _
                Template.Columns("O").Hidden
            TST_DP_AssertFalse "The template keeps the content columns visible", _
                Template.Columns("M").Hidden
        End If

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
' THE START SHEET COVER
'-------------------------------------------------------------------------------
    'Check the cover in its own scratch workbook; the case records its own failures
        DEMO_TST_Case_StartCover

'-------------------------------------------------------------------------------
' THE DEMO SHEET
'-------------------------------------------------------------------------------
    'Check the demo sheet in its own scratch workbook; the case records its own
    'failures
        DEMO_TST_Case_DemoSheet

'-------------------------------------------------------------------------------
' EXIT PROCEDURE
'-------------------------------------------------------------------------------
SuiteExit:
    'Leave fast mode, delete what the suite built and clear the scratch area.
    'The template sheet is deleted only when this run built it. The run keeps
    'alerts off, so deleting it does not prompt
        On Error Resume Next
        DEMO_FastMode_End FastState
        Scratch.ListObjects(TABLE_NAME).Delete
        Scratch.Shapes(BUTTON_NAME).Delete
        If Not Area Is Nothing Then Area.Clear
        If OwnsSheet Then
            'Delete the template sheet this run built
            If Not HostBook Is Nothing Then HostBook.Worksheets(TEMPLATE_SHEET).Delete
        End If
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

Private Sub DEMO_TST_Case_StartCover()

'
'-------------------------------------------------------------------------------
'                            START SHEET COVER CASE
'-------------------------------------------------------------------------------
' PURPOSE
'   Checks the Start sheet cover in both of its forms: the release cover with
'   its macro notice, and the cover of a workbook made by the add-in's Demo
'   command, rebuilt in place over the first one
'
' WHY THIS EXISTS
'   #312 turned the Start sheet into a cover whose build block, links, notice
'   and mosaic are produced by code. The notice must keep a workbook that was
'   only opened counted as saved, and the mosaic must be the same in every
'   build
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   - Adds a scratch workbook and builds the release cover into it with a fixed
'     version, commit and caption; checks the label, the build block, the
'     caption, the links, that no row or column is hidden, the mosaic and the
'     notice
'   - Checks the cover area name and the saved zoom, fits the zoom through
'     M_DemoSheet_FitStartSheet and checks the zoom range, the saved state, the
'     selection and the active sheet
'   - Hides and shows the notice through M_DemoSheet_SetMacroNotice and checks
'     that the saved state does not change
'   - Rebuilds the cover without arguments, as the Demo command does; checks
'     that nothing is duplicated, that the notice and its name are gone, that
'     the version comes from the build stamp or reads "Development build", and
'     that the mosaic is unchanged
'   - Closes the scratch workbook without saving
'
' ERROR POLICY
'   Records a case-level failure and continues. Closes the scratch workbook and
'   reactivates the caller's workbook on every path
'
' DEPENDENCIES
'   DP_Demo_CreateStartSheet of M_DP_DEMO
'   M_DemoSheet_SetMacroNotice of M_DP_Core
'   M_DemoSheet_FitStartSheet of M_DP_Core
'   DEMO_TST_AssertCoverMosaic
'   TST_DP_AssertTrue, TST_DP_AssertFalse, TST_DP_AssertEqualsLong,
'   TST_DP_AssertEqualsString and TST_DP_RecordFail of M_cDP_TestSupport
'
' NOTES
'   The case runs inside the DemoBuilder suite, so the suite count does not
'   change. The add-in path of DP_Demo_EnsureDemoSheet, which calls the same
'   builder, needs an add-in and is checked when the add-in is built
'
'   The fitted zoom depends on the window, so only its range is checked. When
'   Excel cannot zoom the window, the fit keeps the saved zoom, which is in
'   that range too
'
' Author: Daniele Penza
' Updated: 2027-01-02
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME         As String = "M_DEMO_TEST.DEMO_TST_Case_StartCover"
    Const FULL_COMMIT       As String = "0123456789abcdef0123456789abcdef01234567"  'Commit passed to the release cover
    Const NOTICE_NAME       As String = "StartMacroNotice"                          'Notice name of M_DP_DEMO and M_DP_Core
    Const STAMP_VERSION     As String = "DateTimePicker.Version"                    'Build stamp property of the version
    Const AREA_NAME         As String = "StartCoverArea"                            'Cover area name of M_DP_DEMO and M_DP_Core

    Dim CallerBook          As Excel.Workbook       'Workbook active before the case
    Dim CoverBook           As Excel.Workbook       'Scratch workbook the case builds into
    Dim Cover               As Excel.Worksheet      'Start sheet under test
    Dim OtherSheet          As Excel.Worksheet      'Sheet active while the zoom is fitted
    Dim FittedZoom          As Long                 'Zoom after the fit
    Dim SheetCount          As Long                 'Worksheets after the first build
    Dim NameIndex           As Long                 'Sheet-name loop index
    Dim NameText            As String               'Sheet name being checked
    Dim NameCount           As Long                 'Notice names found on the sheet
    Dim ExpectedVersion     As String               'Version a cover without arguments shows

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
    'Route failures to the case handler
        On Error GoTo CaseFail
    'Remember the active workbook and add a scratch workbook
        Set CallerBook = Excel.Application.ActiveWorkbook
        Set CoverBook = Excel.Application.Workbooks.Add(xlWBATWorksheet)

'-------------------------------------------------------------------------------
' THE RELEASE COVER
'-------------------------------------------------------------------------------
    'Build the release cover with a fixed build identity
        DP_Demo_CreateStartSheet CoverBook, "Caption line", "9.8.7", FULL_COMMIT, True
        Set Cover = CoverBook.Worksheets(1)
    'The cover is the first sheet
        TST_DP_AssertEqualsString "The cover is the first sheet", "Start", Cover.Name
    'The label, the build block and the caption carry the build identity
        TST_DP_AssertTrue "The cover label names the version", _
            VBA.InStr(1, VBA.CStr(Cover.Range("C6").Value), "VERSION 9.8.7", vbBinaryCompare) > 0
        TST_DP_AssertEqualsString "The build block shows the version", _
            "9.8.7", VBA.CStr(Cover.Range("H13").Value)
        TST_DP_AssertEqualsString "The build block shows the commit cut to 12 characters", _
            "0123456789ab", VBA.CStr(Cover.Range("H14").Value)
        TST_DP_AssertEqualsString "The caption is written at the foot of the cover", _
            "Caption line", VBA.CStr(Cover.Range("C26").Value)
    'The three links open the project, its Releases page and the user manual
        TST_DP_AssertEqualsLong "The cover has three links", 3, Cover.Hyperlinks.Count
        TST_DP_AssertTrue "The second link opens the Releases page", _
            VBA.InStr(1, Cover.Range("C18").Hyperlinks(1).Address, "/releases", vbTextCompare) > 0
        TST_DP_AssertTrue "The third link opens the user manual", _
            VBA.InStr(1, Cover.Range("C19").Hyperlinks(1).Address, "USER_MANUAL.md", vbTextCompare) > 0
    'No row or column is hidden, so the window shows no grey area (#368)
        TST_DP_AssertFalse "The row below the text block is visible", Cover.Rows(27).Hidden
        TST_DP_AssertFalse "The row below the mosaic is visible", Cover.Rows(73).Hidden
        TST_DP_AssertFalse "The last row is visible", Cover.Rows(Cover.Rows.Count).Hidden
        TST_DP_AssertFalse "The column beside the cover area is visible", Cover.Columns(42).Hidden
        TST_DP_AssertFalse "The column beside the mosaic is visible", Cover.Columns(131).Hidden
        TST_DP_AssertFalse "The last column is visible", Cover.Columns(Cover.Columns.Count).Hidden
    'The mosaic is the fixed pattern
        DEMO_TST_AssertCoverMosaic Cover, "release cover"

'-------------------------------------------------------------------------------
' THE COVER FITS THE WINDOW
'-------------------------------------------------------------------------------
    'The cover area is named and the file keeps the zoom used without macros
        TST_DP_AssertEqualsString "The cover area name refers to A1:AO26", _
            "$A$1:$AO$26", Cover.Range(AREA_NAME).Address
        TST_DP_AssertEqualsLong "The cover is saved at 115 percent", _
            115, VBA.CLng(CoverBook.Windows(1).Zoom)
    'Fitting the zoom keeps the saved state and leaves A1 selected
        CoverBook.Saved = True
        M_DemoSheet_FitStartSheet CoverBook
        FittedZoom = VBA.CLng(CoverBook.Windows(1).Zoom)
        TST_DP_AssertTrue "The fitted zoom is between 50 and 200 percent", _
            FittedZoom >= 50 And FittedZoom <= 200
        TST_DP_AssertTrue "Fitting the zoom keeps the workbook saved", CoverBook.Saved
        TST_DP_AssertEqualsString "Fitting the zoom leaves A1 selected", _
            "$A$1", CoverBook.Windows(1).ActiveCell.Address
    'Fitting from another sheet returns to that sheet
        Set OtherSheet = CoverBook.Worksheets.Add(After:=Cover)
        OtherSheet.Activate
        M_DemoSheet_FitStartSheet CoverBook
        TST_DP_AssertEqualsString "Fitting the zoom keeps the active sheet", _
            OtherSheet.Name, CoverBook.ActiveSheet.Name

'-------------------------------------------------------------------------------
' THE MACRO NOTICE KEEPS THE SAVED STATE
'-------------------------------------------------------------------------------
    'The notice is written, named and visible in a new cover
        TST_DP_AssertEqualsString "The notice name refers to C4", _
            "$C$4", Cover.Range(NOTICE_NAME).Address
        TST_DP_AssertTrue "The notice is written in C4", _
            VBA.LenB(VBA.CStr(Cover.Range("C4").Value)) > 0
        TST_DP_AssertFalse "A new cover shows the notice", Cover.Rows(4).Hidden
        TST_DP_AssertEqualsLong "The notice runs across the mosaic", _
            49407, VBA.CLng(Cover.Range("C4:DZ4").Interior.Color)
    'Hiding and showing the notice keeps a saved workbook saved
        CoverBook.Saved = True
        M_DemoSheet_SetMacroNotice CoverBook, False
        TST_DP_AssertTrue "Hiding the notice hides row 4", Cover.Rows(4).Hidden
        TST_DP_AssertTrue "Hiding the notice keeps the workbook saved", CoverBook.Saved
        M_DemoSheet_SetMacroNotice CoverBook, True
        TST_DP_AssertFalse "Showing the notice shows row 4", Cover.Rows(4).Hidden
        TST_DP_AssertTrue "Showing the notice keeps the workbook saved", CoverBook.Saved
    'A workbook with unsaved changes keeps them
        CoverBook.Saved = False
        M_DemoSheet_SetMacroNotice CoverBook, False
        TST_DP_AssertFalse "Hiding the notice keeps unsaved changes unsaved", CoverBook.Saved

'-------------------------------------------------------------------------------
' THE DEMO WORKBOOK COVER, REBUILT IN PLACE
'-------------------------------------------------------------------------------
    'Rebuild without arguments, as the add-in's Demo command does
        SheetCount = CoverBook.Worksheets.Count
        DP_Demo_CreateStartSheet CoverBook
    'Nothing is duplicated
        TST_DP_AssertEqualsLong "Rebuilding the cover adds no sheet", _
            SheetCount, CoverBook.Worksheets.Count
        TST_DP_AssertEqualsLong "A rebuilt cover has three links, not six", _
            3, Cover.Hyperlinks.Count
    'The notice, its fill and its name are gone
        NameCount = 0
        For NameIndex = 1 To Cover.Names.Count
            NameText = Cover.Names(NameIndex).Name
            If VBA.StrComp(VBA.Mid$(NameText, VBA.InStrRev(NameText, "!") + 1), _
                NOTICE_NAME, vbTextCompare) = 0 Then NameCount = NameCount + 1
        Next NameIndex
        TST_DP_AssertEqualsLong "A cover without a notice has no notice name", 0, NameCount
        TST_DP_AssertTrue "A cover without a notice leaves C4 empty", _
            VBA.IsEmpty(Cover.Range("C4").Value)
        TST_DP_AssertEqualsLong "A cover without a notice leaves the text block of row 4 unfilled", _
            xlNone, Cover.Range("C4:V4").Interior.Pattern
        TST_DP_AssertEqualsLong "A cover without a notice shows the mosaic in row 4", _
            VBA.CLng(Cover.Range("BA3").Interior.Color), VBA.CLng(Cover.Range("BA4").Interior.Color)
    'Without a notice name, the notice routine changes nothing
        M_DemoSheet_SetMacroNotice CoverBook, False
        TST_DP_AssertFalse "Without a notice name, row 4 stays visible", Cover.Rows(4).Hidden
    'The version comes from the build stamp of this project, else the fallback
        On Error Resume Next
        ExpectedVersion = VBA.Trim$(VBA.CStr(ThisWorkbook.CustomDocumentProperties(STAMP_VERSION).Value))
        Err.Clear
        On Error GoTo CaseFail
        If VBA.LenB(ExpectedVersion) = 0 Then ExpectedVersion = "Development build"
        TST_DP_AssertEqualsString "Without arguments the cover shows the stamped or development version", _
            ExpectedVersion, VBA.CStr(Cover.Range("H13").Value)
        TST_DP_AssertTrue "A cover without a caption leaves C26 empty", _
            VBA.IsEmpty(Cover.Range("C26").Value)
    'The mosaic is unchanged
        DEMO_TST_AssertCoverMosaic Cover, "rebuilt cover"

'-------------------------------------------------------------------------------
' EXIT PROCEDURE
'-------------------------------------------------------------------------------
CaseExit:
    'Close the scratch workbook without saving and return to the caller's
        On Error Resume Next
        If Not CoverBook Is Nothing Then CoverBook.Close SaveChanges:=False
        If Not CallerBook Is Nothing Then CallerBook.Activate
        Set OtherSheet = Nothing
        Set Cover = Nothing
        Set CoverBook = Nothing
        Set CallerBook = Nothing
        Err.Clear
        On Error GoTo 0
    'Exit after the case completes
        Exit Sub

'-------------------------------------------------------------------------------
' ERROR HANDLER
'-------------------------------------------------------------------------------
CaseFail:
    'Record the case-level failure and clear the error
        TST_DP_RecordFail "Start sheet cover case failed", _
            "Error " & VBA.CStr(Err.Number) & " - " & Err.Description
        Err.Clear
    'Clean up regardless
        Resume CaseExit

End Sub

Private Sub DEMO_TST_Case_DemoSheet()

'
'-------------------------------------------------------------------------------
'                            DEMO SHEET LAYOUT CASE
'-------------------------------------------------------------------------------
' PURPOSE
'   Builds the real demo sheet in a scratch workbook and checks its layout: the
'   try-it-first steps, the colour legend, the four scenario sections, the
'   table and its button, and the technical notes below them
'
' WHY THIS EXISTS
'   #92 rewrote the top of the demo sheet and moved the protected-sheet caveat
'   to the bottom. No other case builds the real demo sheet, so without this
'   one a broken layout would only show when someone opened the demo
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   - Adds a scratch workbook and builds the demo sheet into it twice, checking
'     that the second build replaces the first
'   - Checks that the steps name D13 and the four ways to open the picker
'   - Checks that each legend key has the fill of the cells it explains
'   - Checks the section bands, the Expected verdicts, the formula row, the
'     table, the button macro and the caption beside the button, and that the
'     button and the caption sit below the table at their own addresses
'   - Checks that the protected-sheet caveat is in the technical notes, not in
'     the top block, and that the notes start below the button
'   - Closes the scratch workbook without saving
'
' ERROR POLICY
'   Records a case-level failure and continues. Closes the scratch workbook and
'   reactivates the caller's workbook on every path
'
' DEPENDENCIES
'   DP_Demo_CreateDemoSheet of M_DP_DEMO
'   DEMO_TST_RangeContains
'   TST_DP_AssertTrue, TST_DP_AssertFalse, TST_DP_AssertEqualsLong,
'   TST_DP_AssertEqualsString and TST_DP_RecordFail of M_cDP_TestSupport
'
' NOTES
'   The case runs inside the DemoBuilder suite, so the suite count does not
'   change. It checks structure and wording, not looks: whether the sheet
'   reads well at 100% zoom is checked by eye on the built demo (#92)
'
'   A case-level failure names the phase it stopped in (first build, second
'   build or checks), so a build error can be placed without a debugger
'
' Author: Daniele Penza
' Updated: 2026-12-25
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME         As String = "M_DEMO_TEST.DEMO_TST_Case_DemoSheet"
    Const SHEET_NAME        As String = "DATE PICKER DEMO"          'Demo sheet name of M_DP_DEMO
    Const TABLE_NAME        As String = "tblDatePickerDemo"         'Demo table name of M_DP_DEMO
    Const BUTTON_NAME       As String = "Btn_FillTableColumn"       'Fill button name of M_DP_DEMO
    Const FILL_MACRO        As String = "DP_Demo_FillTableColumn"   'Fill button macro of M_DP_DEMO

    Dim CallerBook          As Excel.Workbook       'Workbook active before the case
    Dim DemoBook            As Excel.Workbook       'Scratch workbook the case builds into
    Dim Demo                As Excel.Worksheet      'Demo sheet under test
    Dim DemoTable           As Excel.ListObject     'Demo table
    Dim FillButton          As Excel.Shape          'Fill Table Column button
    Dim SheetCount          As Long                 'Worksheets after the first build
    Dim StepText            As String               'Text of the second step
    Dim ActionText          As String               'Macro the button runs
    Dim PhaseText           As String               'Phase named in a case-level failure

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
    'Route failures to the case handler
        On Error GoTo CaseFail
    'Remember the active workbook and add a scratch workbook
        Set CallerBook = Excel.Application.ActiveWorkbook
        Set DemoBook = Excel.Application.Workbooks.Add(xlWBATWorksheet)

'-------------------------------------------------------------------------------
' BUILD TWICE
'-------------------------------------------------------------------------------
    'Build the demo sheet, then build it again over itself
        PhaseText = "first build"
        DP_Demo_CreateDemoSheet DemoBook
        SheetCount = DemoBook.Worksheets.Count
        PhaseText = "second build"
        DP_Demo_CreateDemoSheet DemoBook
        PhaseText = "checks"
        Set Demo = DemoBook.Worksheets(SHEET_NAME)
    'The second build replaces the first
        TST_DP_AssertEqualsLong "A rebuilt demo sheet is not duplicated", _
            SheetCount, DemoBook.Worksheets.Count
        TST_DP_AssertEqualsLong "The demo table exists once", 1, Demo.ListObjects.Count

'-------------------------------------------------------------------------------
' TRY IT FIRST
'-------------------------------------------------------------------------------
    'The steps panel has its heading and names the cell the build selects
        TST_DP_AssertEqualsString "The steps heading reads Try it first", _
            "Try it first", VBA.CStr(Demo.Range("C5").Value)
        TST_DP_AssertTrue "The first step names D13", _
            VBA.InStr(1, VBA.CStr(Demo.Range("C6").Value), "D13", vbBinaryCompare) > 0
    'The second step names the four ways to open the picker (#213)
        StepText = VBA.CStr(Demo.Range("C7").Value)
        TST_DP_AssertTrue "The second step names the icon", _
            VBA.InStr(1, StepText, "icon", vbBinaryCompare) > 0
        TST_DP_AssertTrue "The second step names the right-click entry", _
            VBA.InStr(1, StepText, "right-click", vbBinaryCompare) > 0
        TST_DP_AssertTrue "The second step names the keyboard shortcut", _
            VBA.InStr(1, StepText, "Ctrl + Shift + D", vbBinaryCompare) > 0
        TST_DP_AssertTrue "The second step names Show Picker", _
            VBA.InStr(1, StepText, "Show Picker", vbBinaryCompare) > 0

'-------------------------------------------------------------------------------
' LEGEND
'-------------------------------------------------------------------------------
    'The green key has the fill of a qualifying cell in each section
        TST_DP_AssertEqualsLong "The green key matches a qualifying single cell", _
            Demo.Range("D13").Interior.Color, Demo.Range("H6").Interior.Color
        TST_DP_AssertEqualsLong "The green key matches a format sample", _
            Demo.Range("I13").Interior.Color, Demo.Range("H6").Interior.Color
        TST_DP_AssertEqualsLong "The green key matches a multi-cell input", _
            Demo.Range("D25").Interior.Color, Demo.Range("H6").Interior.Color
    'The yellow key has the fill of both non-qualifying cells
        TST_DP_AssertEqualsLong "The yellow key matches the General cell", _
            Demo.Range("D16").Interior.Color, Demo.Range("H7").Interior.Color
        TST_DP_AssertEqualsLong "The yellow key matches the text cell", _
            Demo.Range("D17").Interior.Color, Demo.Range("H7").Interior.Color
        TST_DP_AssertFalse "The green and yellow keys differ", _
            Demo.Range("H6").Interior.Color = Demo.Range("H7").Interior.Color

'-------------------------------------------------------------------------------
' SCENARIO SECTIONS
'-------------------------------------------------------------------------------
    'The four section bands keep their captions
        TST_DP_AssertEqualsString "The single-cell band", _
            "Basic Single-Cell Scenarios", VBA.CStr(Demo.Range("C11").Value)
        TST_DP_AssertEqualsString "The format band", _
            "Format Showcase", VBA.CStr(Demo.Range("H11").Value)
        TST_DP_AssertEqualsString "The multi-cell band", _
            "Multi-Cell Selection", VBA.CStr(Demo.Range("C21").Value)
        TST_DP_AssertEqualsString "The table band", _
            "Excel Table Demo", VBA.CStr(Demo.Range("H21").Value)
    'The single-cell verdicts keep their positive and negative cases
        TST_DP_AssertEqualsString "An empty date cell is positive", _
            "Positive", VBA.CStr(Demo.Range("E13").Value)
        TST_DP_AssertEqualsString "An empty General cell is usually negative", _
            "Usually negative", VBA.CStr(Demo.Range("E16").Value)
        TST_DP_AssertEqualsString "A text cell is negative", _
            "Negative", VBA.CStr(Demo.Range("E17").Value)
        TST_DP_AssertTrue "The formula row holds a formula", Demo.Range("D18").HasFormula
    'The multi-cell rows name the cells of the discontiguous case
        TST_DP_AssertTrue "The discontiguous row names D25 and D27", _
            VBA.InStr(1, VBA.CStr(Demo.Range("C24").Value), "D25, D27", vbBinaryCompare) > 0
        TST_DP_AssertTrue "The discontiguous row says D26 does not change", _
            VBA.InStr(1, VBA.CStr(Demo.Range("F24").Value), "D26", vbBinaryCompare) > 0

'-------------------------------------------------------------------------------
' TABLE AND BUTTON
'-------------------------------------------------------------------------------
    'The table has its five sample rows and an empty Expiry Date column
        Set DemoTable = Demo.ListObjects(TABLE_NAME)
        TST_DP_AssertEqualsLong "The demo table has five rows", 5, DemoTable.ListRows.Count
        TST_DP_AssertEqualsLong "The Expiry Date column is empty", 0, _
            Excel.Application.WorksheetFunction.CountA( _
            DemoTable.ListColumns("Expiry Date").DataBodyRange)
    'The button runs the fill macro; the action is workbook-qualified
        Set FillButton = Demo.Shapes(BUTTON_NAME)
        ActionText = FillButton.OnAction
        TST_DP_AssertEqualsString "The button runs the fill macro", _
            FILL_MACRO, VBA.Mid$(ActionText, VBA.InStrRev(ActionText, "!") + 1)
    'The caption beside the button states both write scopes
        TST_DP_AssertTrue "The caption names the single-cell scope", _
            VBA.InStr(1, VBA.CStr(Demo.Range("I29").Value), "only that cell", vbBinaryCompare) > 0
        TST_DP_AssertTrue "The caption names Fill Table Column", _
            VBA.InStr(1, VBA.CStr(Demo.Range("I29").Value), "Fill Table Column", vbBinaryCompare) > 0
    'The table ends in row 27, and the button and its caption sit below it at
    'their own addresses
        TST_DP_AssertEqualsString "The demo table ends in row 27", _
            "$H$22:$K$27", DemoTable.Range.Address
        TST_DP_AssertEqualsString "The caption spans I29:K30", _
            "$I$29:$K$30", Demo.Range("I29").MergeArea.Address
        TST_DP_AssertTrue "The button starts in row 29", _
            FillButton.Top >= Demo.Range("H29").Top

'-------------------------------------------------------------------------------
' TECHNICAL NOTES
'-------------------------------------------------------------------------------
    'The caveat is in the notes and no longer in the top block
        TST_DP_AssertEqualsString "The notes band", _
            "Technical Notes", VBA.CStr(Demo.Range("C32").Value)
        TST_DP_AssertTrue "The notes keep the protected-sheet caveat", _
            VBA.InStr(1, VBA.CStr(Demo.Range("C33").Value), "DrawingObjects", vbBinaryCompare) > 0
        TST_DP_AssertFalse "The top block has no protection caveat", _
            DEMO_TST_RangeContains(Demo.Range("C4:K9"), "DrawingObjects")
    'The notes start below the button
        TST_DP_AssertTrue "The notes start below the button", _
            FillButton.Top + FillButton.Height <= Demo.Range("C32").Top

'-------------------------------------------------------------------------------
' EXIT PROCEDURE
'-------------------------------------------------------------------------------
CaseExit:
    'Close the scratch workbook without saving and return to the caller's
        On Error Resume Next
        If Not DemoBook Is Nothing Then DemoBook.Close SaveChanges:=False
        If Not CallerBook Is Nothing Then CallerBook.Activate
        Set FillButton = Nothing
        Set DemoTable = Nothing
        Set Demo = Nothing
        Set DemoBook = Nothing
        Set CallerBook = Nothing
        Err.Clear
        On Error GoTo 0
    'Exit after the case completes
        Exit Sub

'-------------------------------------------------------------------------------
' ERROR HANDLER
'-------------------------------------------------------------------------------
CaseFail:
    'Record the case-level failure and clear the error
        TST_DP_RecordFail "Demo sheet layout case failed", _
            "Phase " & PhaseText & ": Error " & VBA.CStr(Err.Number) & " - " & Err.Description
        Err.Clear
    'Clean up regardless
        Resume CaseExit

End Sub

Private Function DEMO_TST_RangeContains( _
    ByVal Target As Excel.Range, _
    ByVal Needle As String) As Boolean
'
'-------------------------------------------------------------------------------
'                             FIND TEXT IN A RANGE
'-------------------------------------------------------------------------------
' PURPOSE
'   Tells whether any cell of a range holds the given text
'
' WHY THIS EXISTS
'   The demo sheet case checks that a caveat is absent from a whole block, not
'   from one known cell
'
' INPUTS
'   Target
'     Range to search
'   Needle
'     Text to look for, case-sensitive
'
' RETURNS
'   True when a cell's value contains Needle, otherwise False
'
' BEHAVIOR
'   Reads each cell's value as text and stops at the first match
'
' ERROR POLICY
'   None. A cell holding an error value is skipped
'
' DEPENDENCIES
'   None
'
' NOTES
'   The block is a few dozen cells, so a cell-by-cell read costs nothing
'
' Author: Daniele Penza
' Updated: 2026-12-24
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Dim Cell                As Excel.Range      'Cell being read

'-------------------------------------------------------------------------------
' SEARCH
'-------------------------------------------------------------------------------
    'Return True at the first cell that holds the text
        For Each Cell In Target.Cells
            If Not VBA.IsError(Cell.Value) Then
                If VBA.InStr(1, VBA.CStr(Cell.Value), Needle, vbBinaryCompare) > 0 Then
                    DEMO_TST_RangeContains = True
                    Exit For
                End If
            End If
        Next Cell
    'Release the object reference
        Set Cell = Nothing

End Function

Private Sub DEMO_TST_AssertCoverMosaic( _
    ByVal Cover As Excel.Worksheet, _
    ByVal Label As String)
'
'-------------------------------------------------------------------------------
'                            ASSERT THE COVER MOSAIC
'-------------------------------------------------------------------------------
' PURPOSE
'   Checks that the cover mosaic is the fixed pattern
'
' WHY THIS EXISTS
'   The mosaic is generated from a fixed seed (#312). Any change to the hash,
'   the fades, the palette or the area shows up here as a changed count, sum,
'   checksum or sample cell
'
' INPUTS
'   Cover
'     Start sheet that holds the mosaic
'
'   Label
'     Words naming the cover in the assertion names
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Reads every cell of rows 1 to 72 and columns W to DZ except row 4, which
'   holds the macro notice in the release cover. Checks the number of filled
'   cells, the sum of Row * 256 + Column over them, and a checksum of their
'   colours in reading order. Then checks sample cells from pale to darkest, an
'   empty cell, and that the text block and the cells past the mosaic have no
'   fill
'
' ERROR POLICY
'   Raises errors to the calling case, which records them
'
' DEPENDENCIES
'   TST_DP_AssertEqualsLong of M_cDP_TestSupport
'
' NOTES
'   The expected values were computed by an independent reimplementation of
'   the rule in DP_Demo_CoverStep and DP_Demo_CoverColor. A deliberate change
'   to the pattern changes them; update them from a build whose cover has been
'   looked at
'
'   The checksum is Checksum * 31 + Color modulo 1000003, which stays below the
'   limit of a Long
'
' Author: Daniele Penza
' Updated: 2027-01-02
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME             As String = "M_DEMO_TEST.DEMO_TST_AssertCoverMosaic"

    Dim RowIndex                As Long     'Mosaic row
    Dim ColumnIndex             As Long     'Mosaic column
    Dim FilledCount             As Long     'Filled cells
    Dim PositionSum             As Long     'Sum of Row * 256 + Column over filled cells
    Dim ColorChecksum           As Long     'Checksum of the fills in reading order

'-------------------------------------------------------------------------------
' READ MOSAIC
'-------------------------------------------------------------------------------
    'Count the filled cells, their positions and their colours
        For RowIndex = 1 To 72
            'Skip the row of the macro notice
            If RowIndex <> 4 Then
                For ColumnIndex = 23 To 130
                    With Cover.Cells(RowIndex, ColumnIndex).Interior
                        If .Pattern <> xlNone Then
                            FilledCount = FilledCount + 1
                            PositionSum = PositionSum + RowIndex * 256 + ColumnIndex
                            ColorChecksum = (ColorChecksum * 31 + VBA.CLng(.Color)) Mod 1000003
                        End If
                    End With
                Next ColumnIndex
            End If
        Next RowIndex

'-------------------------------------------------------------------------------
' ASSERT PATTERN
'-------------------------------------------------------------------------------
    'The filled cells, their positions and their colours
        TST_DP_AssertEqualsLong "The " & Label & " mosaic fills 7445 cells", 7445, FilledCount
        TST_DP_AssertEqualsLong "The " & Label & " mosaic fills the fixed positions", 70796514, PositionSum
        TST_DP_AssertEqualsLong "The " & Label & " mosaic has the fixed colours", 881098, ColorChecksum
    'Sample cells from the pale edge to the darkest step
        TST_DP_AssertEqualsLong "The " & Label & " mosaic paints Z7 at step 1", _
            16645112, VBA.CLng(Cover.Range("Z7").Interior.Color)
        TST_DP_AssertEqualsLong "The " & Label & " mosaic paints AF7 at step 7", _
            15653833, VBA.CLng(Cover.Range("AF7").Interior.Color)
        TST_DP_AssertEqualsLong "The " & Label & " mosaic paints AJ9 at step 16", _
            12421212, VBA.CLng(Cover.Range("AJ9").Interior.Color)
        TST_DP_AssertEqualsLong "The " & Label & " mosaic paints AO13 at step 20", _
            9855028, VBA.CLng(Cover.Range("AO13").Interior.Color)
        TST_DP_AssertEqualsLong "The " & Label & " mosaic paints AU13 at step 26", _
            5912082, VBA.CLng(Cover.Range("AU13").Interior.Color)
        TST_DP_AssertEqualsLong "The " & Label & " mosaic paints BA7 at step 21", _
            9197870, VBA.CLng(Cover.Range("BA7").Interior.Color)
        TST_DP_AssertEqualsLong "The " & Label & " mosaic paints CV20 at step 26", _
            5912082, VBA.CLng(Cover.Range("CV20").Interior.Color)
        TST_DP_AssertEqualsLong "The " & Label & " mosaic paints BG5 at step 30", _
            3415564, VBA.CLng(Cover.Range("BG5").Interior.Color)
    'Cells without a fill: in the fade, in the text block and past the mosaic
        TST_DP_AssertEqualsLong "The " & Label & " mosaic leaves W5 empty", _
            xlNone, Cover.Range("W5").Interior.Pattern
        TST_DP_AssertEqualsLong "The " & Label & " mosaic stays out of the text block", _
            xlNone, Cover.Range("V12").Interior.Pattern
        TST_DP_AssertEqualsLong "The " & Label & " mosaic ends at column DZ", _
            xlNone, Cover.Range("EA12").Interior.Pattern
        TST_DP_AssertEqualsLong "The " & Label & " mosaic ends at row 72", _
            xlNone, Cover.Range("BA73").Interior.Pattern
    'The title bands of the template are gone
        TST_DP_AssertEqualsLong "The " & Label & " has no title band", _
            xlNone, Cover.Range("B1:V2").Interior.Pattern
        TST_DP_AssertEqualsLong "The " & Label & " has no title band border", _
            xlNone, Cover.Range("C2").Borders(xlEdgeBottom).LineStyle

End Sub
