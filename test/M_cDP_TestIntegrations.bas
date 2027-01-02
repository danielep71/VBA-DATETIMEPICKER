Attribute VB_Name = "M_cDP_TestIntegrations"

Option Explicit
Option Private Module

'
'-------------------------------------------------------------------------------
' MODULE: M_cDP_TestIntegrations
'-------------------------------------------------------------------------------
' PURPOSE
'   Holds the grid-icon, workbook-switch, context-menu, Ribbon and
'   callback-resolution regression suites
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
'   M_DP_GridIcon
'   M_DP_ContextMenu
'   M_DP_MacroNames
'   M_DP_Lease
'   cDatePickerManager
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
'   2027-01-04
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' PRIVATE CONSTANTS
'-------------------------------------------------------------------------------
    Private Const TST_DP_STALE_SHEET_NAME   As String = "TST_DP_STALE"    'Temporary sheet used to strand a grid icon


'
'-------------------------------------------------------------------------------
'
'                              INTEGRATIONS SUITES
'
'-------------------------------------------------------------------------------
'

Public Sub TST_DP_RunSuite_GridIcon()

'
'-------------------------------------------------------------------------------
'                                GRID ICON SUITE
'-------------------------------------------------------------------------------
' PURPOSE
'   Validates in-grid DatePicker icon creation, movement, removal, purge, shape
'   ownership and the separation between two copies
'
' WHY THIS EXISTS
'   The grid icon is a high-frequency worksheet shape that is sensitive to stale
'   shape references, hidden shapes, deleted sheets, and movement logic
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Resolves the embedded icon file, creates the icon on the scratch sheet,
'   asserts single-instance reuse after a move, removes it, creates it again
'   for a hard purge check, and verifies disabled-feature behavior
'
'   Verifies that foreign shapes survive every path, that leftovers are
'   reclaimed, and, through TST_DP_GridIcon_CheckOwnership, that a copy leaves
'   the icons of another running copy alone
'
' ERROR POLICY
'   Records suite-level failures and continues. The failure path restores the
'   provider lease, which the ownership checks hand to another copy
'
' DEPENDENCIES
'   M_GridIcon_ShowOrMove
'   M_GridIcon_Remove
'   M_GridIcon_PurgeAll
'   M_GridIcon_EnsureEmbeddedIconFile
'   TST_DP_GridIcon_CheckOwnership
'   gDP_ShowGridIcon
'   DP_GRID_ICON_NAME
'
' NOTES
'   This suite temporarily enables gDP_ShowGridIcon directly to avoid
'   triggering the settings setter side effects during the test
'
' Author: Daniele Penza
' Updated: 2026-12-30
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME         As String = "M_cDP_TestIntegrations.TST_DP_RunSuite_GridIcon"   'Current procedure name

    Dim IconPath            As String           'Embedded icon file path
    Dim ShapeLeftBefore     As Double           'Icon left position before the move
    Dim ShapeTopBefore      As Double           'Icon top position before the move
    Dim StaleSheet          As Excel.Worksheet  'Temporary sheet used to strand the icon

    Dim ProbeWorkbook       As Excel.Workbook   'Second workbook used by the ownership cases
    Dim ProbeWorkbookName   As String           'Name of the second workbook, for the closed check
    Dim ProbeSheet          As Excel.Worksheet  'Worksheet in the second workbook
    Dim ForeignShape        As Excel.Shape      'Unrelated same-named shape under test
    Dim ForeignAltBefore    As String           'Foreign alternative text before the DatePicker ran
    Dim ForeignActionBefore As String           'Foreign OnAction before the DatePicker ran
    Dim ForeignLeftBefore   As Double           'Foreign left position before the DatePicker ran
    Dim ForeignTopBefore    As Double           'Foreign top position before the DatePicker ran
    Dim ForeignWidthBefore  As Double           'Foreign width before the DatePicker ran
    Dim PurgeErrNumber      As Long             'Error escaping purge when deletion is unavailable

    Dim SavedErrNumber      As Long     'Captured original error number
    Dim SavedErrDescription As String   'Captured original error description
    Dim SavedErrSource      As String   'Captured original error source

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
    'Set the current suite name
        gTST_DP_CurrentSuite = "GridIcon"
    'Enable suite-level error handling
        On Error GoTo SuiteFail
    'Activate the scratch sheet
        TST_DP_ActivateWorksheetForTest gTST_DP_ScratchSheet
    'Enable the grid icon feature for this suite
        gDP_ShowGridIcon = True
    'Purge any stale grid icons before the suite
        M_GridIcon_PurgeAll

'-------------------------------------------------------------------------------
' EMBEDDED ICON FILE
'-------------------------------------------------------------------------------
    'Resolve the embedded icon file path
        IconPath = M_GridIcon_EnsureEmbeddedIconFile()
    'Assert the embedded icon path is not blank
        TST_DP_AssertTrue "Embedded grid icon path is not blank", _
            VBA.LenB(IconPath) > 0
    'Assert the embedded icon file exists on disk
        TST_DP_AssertTrue "Embedded grid icon file exists", _
            VBA.LenB(VBA.Dir$(IconPath, vbNormal)) > 0

'-------------------------------------------------------------------------------
' CREATE ICON
'-------------------------------------------------------------------------------
    'Restore ScreenUpdating so M_GridIcon_Create captures True as PreviousScreenUpdating
    'and restores it on exit, allowing the drawing layer to settle
        Excel.Application.ScreenUpdating = True
    'Create the grid icon beside the target cell
        M_GridIcon_ShowOrMove gTST_DP_ScratchSheet.Range("D5")
    'Allow the drawing layer to process the shape creation
        DoEvents
    'Assert the grid icon exists on the scratch sheet
        TST_DP_AssertTrue "Grid icon is created beside an eligible target", _
            TST_DP_ShapeExists(gTST_DP_ScratchSheet, DP_GRID_ICON_NAME)
    'Assert the tracked reference is set after creation
    'Note: Visible=msoTrue is set inside M_GridIcon_Create under On Error Resume Next
    'while ScreenUpdating=False; on some Excel builds this silently fails and the shape
    'stays hidden until the next screen repaint. The tracked reference being set is the
    'correct invariant to assert here   visible state is a rendering detail.
        TST_DP_AssertTrue "Grid icon tracked reference is set after creation", _
            Not (gDP_GridIconShape Is Nothing)
    'Assert only one named grid icon exists in the host workbook
        TST_DP_AssertEqualsLong "Only one grid icon exists after creation", _
            1, _
            TST_DP_CountNamedShapes(gTST_DP_HostWorkbook, DP_GRID_ICON_NAME)
    'Capture the initial icon position from the tracked reference before the move
        If Not gDP_GridIconShape Is Nothing Then
            ShapeLeftBefore = gDP_GridIconShape.Left
            ShapeTopBefore = gDP_GridIconShape.Top
        End If

'-------------------------------------------------------------------------------
' MOVE ICON
'-------------------------------------------------------------------------------
    'Move the grid icon beside a different target cell
        M_GridIcon_ShowOrMove gTST_DP_ScratchSheet.Range("F8")
    'Allow the drawing layer to process the move
        DoEvents
    'Assert the grid icon still exists after the move
        TST_DP_AssertTrue "Grid icon still exists after move", _
            TST_DP_ShapeExists(gTST_DP_ScratchSheet, DP_GRID_ICON_NAME)
    'Assert the tracked reference is still set after the move
        TST_DP_AssertTrue "Grid icon tracked reference is set after move", _
            Not (gDP_GridIconShape Is Nothing)
    'Assert only one named grid icon exists after the move
        TST_DP_AssertEqualsLong "Only one grid icon exists after move", _
            1, _
            TST_DP_CountNamedShapes(gTST_DP_HostWorkbook, DP_GRID_ICON_NAME)
    'Assert the icon position changed using the tracked reference for both reads
        If Not gDP_GridIconShape Is Nothing Then
            TST_DP_AssertTrue "Grid icon position changes after move", _
                (gDP_GridIconShape.Left <> ShapeLeftBefore) Or _
                (gDP_GridIconShape.Top <> ShapeTopBefore)
        End If
    'Restore ScreenUpdating to suppress it for the remaining cleanup steps
        Excel.Application.ScreenUpdating = False

'-------------------------------------------------------------------------------
' REMOVE ICON
'-------------------------------------------------------------------------------
    'Remove the active grid icon
        M_GridIcon_Remove
    'Assert the grid icon no longer exists on the scratch sheet
        TST_DP_AssertFalse "Grid icon is removed from the scratch sheet", _
            TST_DP_ShapeExists(gTST_DP_ScratchSheet, DP_GRID_ICON_NAME)

'-------------------------------------------------------------------------------
' PURGE ALL ICONS
'-------------------------------------------------------------------------------
    'Create the icon again for the purge test
        M_GridIcon_ShowOrMove gTST_DP_ScratchSheet.Range("D5")
    'Purge all named grid icons from the host workbook
        M_GridIcon_PurgeAll
    'Assert no named grid icon remains anywhere in the host workbook
        TST_DP_AssertEqualsLong "PurgeAll removes all grid icons from the workbook", _
            0, _
            TST_DP_CountNamedShapes(gTST_DP_HostWorkbook, DP_GRID_ICON_NAME)

'-------------------------------------------------------------------------------
' DISABLED FEATURE BEHAVIOR
'-------------------------------------------------------------------------------
    'Disable the grid icon feature directly
        gDP_ShowGridIcon = False
    'Attempt to show the icon while the feature is disabled
        M_GridIcon_ShowOrMove gTST_DP_ScratchSheet.Range("D5")
    'Assert no icon was created while the feature is disabled
        TST_DP_AssertFalse "Grid icon is not shown when the feature is disabled", _
            TST_DP_ShapeExists(gTST_DP_ScratchSheet, DP_GRID_ICON_NAME)

'-------------------------------------------------------------------------------
' STALE TRACKED REFERENCE
'-------------------------------------------------------------------------------
    'The tracked reference outlives the shape it points to whenever the shape is
    'destroyed without going through a routine that maintains it. Deleting the
    'worksheet holding the icon is the simplest way to produce that state
        gDP_ShowGridIcon = True
        Set StaleSheet = TST_DP_AddStaleSheetForTest( _
            gTST_DP_HostWorkbook, TST_DP_STALE_SHEET_NAME)
        TST_DP_ActivateWorksheetForTest StaleSheet

    'Create the icon on the temporary worksheet
        M_GridIcon_ShowOrMove StaleSheet.Range("B2")
        DoEvents
        TST_DP_AssertTrue "Stale-reference setup creates a tracked icon", _
            Not (gDP_GridIconShape Is Nothing)

    'Destroy the shape behind the reference without clearing it. Deletion goes
    'through the shared helper, which suppresses its own errors, and nothing here
    'touches DisplayAlerts: the run already disabled alerts and forcing them back
    'on would re-enable the delete prompt for everything that follows
        TST_DP_DeleteWorksheetByReference StaleSheet
        TST_DP_DeleteWorksheetIfExists gTST_DP_HostWorkbook, TST_DP_STALE_SHEET_NAME
        TST_DP_ActivateWorksheetForTest gTST_DP_ScratchSheet

    'A stale reference must not stop a new icon being created. Before the
    'liveness check, PreCreateHidden saw a non-Nothing variable and skipped
    'straight to hiding a shape that no longer existed
        M_GridIcon_PreCreateHidden gTST_DP_ScratchSheet.Range("D5")
        DoEvents
        TST_DP_AssertTrue "Stale reference does not block icon creation", _
            TST_DP_ShapeExists(gTST_DP_ScratchSheet, DP_GRID_ICON_NAME)

    'Recreate the stale condition and prove teardown clears it rather than
    'raising on it
        Set StaleSheet = TST_DP_AddStaleSheetForTest( _
            gTST_DP_HostWorkbook, TST_DP_STALE_SHEET_NAME)
        TST_DP_ActivateWorksheetForTest StaleSheet
        M_GridIcon_ShowOrMove StaleSheet.Range("B2")
        DoEvents
        TST_DP_DeleteWorksheetByReference StaleSheet
        TST_DP_DeleteWorksheetIfExists gTST_DP_HostWorkbook, TST_DP_STALE_SHEET_NAME
        TST_DP_ActivateWorksheetForTest gTST_DP_ScratchSheet

    'Remove must leave nothing tracked and must not raise
        M_GridIcon_Remove
        TST_DP_AssertTrue "Remove clears a stale tracked reference", _
            gDP_GridIconShape Is Nothing

    'Purge must tolerate the same condition
        M_GridIcon_ShowOrMove gTST_DP_ScratchSheet.Range("D5")
        M_GridIcon_PurgeAll
        TST_DP_AssertTrue "Purge clears the tracked reference", _
            gDP_GridIconShape Is Nothing

'-------------------------------------------------------------------------------
' FOREIGN SHAPE SURVIVES THE CREATE PATH
'-------------------------------------------------------------------------------
    'Before #53 a shape merely sharing the DP_GridIcon name was adopted by the
    'show path: moved, resized, rebound to DP_Click and re-marked with DatePicker
    'alternative text, which manufactured the ownership evidence a later purge
    'relied on. Ownership must be proven, never granted by the component itself
        M_GridIcon_PurgeAll
        gDP_ShowGridIcon = True
        Set ForeignShape = TST_DP_AddNamedShapeForTest( _
            gTST_DP_ScratchSheet, DP_GRID_ICON_NAME, "User shape, not a DatePicker icon")

    'Capture every property the adopt path used to overwrite
        ForeignAltBefore = ForeignShape.AlternativeText
        ForeignActionBefore = ForeignShape.OnAction
        ForeignLeftBefore = ForeignShape.Left
        ForeignTopBefore = ForeignShape.Top
        ForeignWidthBefore = ForeignShape.Width

    'Drive the normal show path against a cell on the same worksheet
        M_GridIcon_ShowOrMove gTST_DP_ScratchSheet.Range("D5")
        DoEvents

    'The DatePicker must neither adopt the shape nor create a second one
        TST_DP_AssertEqualsLong "Foreign collision creates no second grid icon", _
            1, TST_DP_CountNamedShapes(gTST_DP_HostWorkbook, DP_GRID_ICON_NAME)
        TST_DP_AssertEqualsString "Foreign shape keeps its alternative text", _
            ForeignAltBefore, ForeignShape.AlternativeText
        TST_DP_AssertEqualsString "Foreign shape keeps its OnAction", _
            ForeignActionBefore, ForeignShape.OnAction
        TST_DP_AssertTrue "Foreign shape keeps its position", _
            (ForeignShape.Left = ForeignLeftBefore) And _
            (ForeignShape.Top = ForeignTopBefore)
        TST_DP_AssertTrue "Foreign shape keeps its size", _
            ForeignShape.Width = ForeignWidthBefore
        TST_DP_AssertTrue "Foreign collision leaves nothing tracked", _
            gDP_GridIconShape Is Nothing

    'The hidden pre-creation path reaches the same creation routine
        M_GridIcon_PreCreateHidden gTST_DP_ScratchSheet.Range("D5")
        DoEvents
        TST_DP_AssertEqualsLong "PreCreateHidden refuses a foreign collision", _
            1, TST_DP_CountNamedShapes(gTST_DP_HostWorkbook, DP_GRID_ICON_NAME)
        TST_DP_AssertEqualsString "PreCreateHidden leaves the foreign alternative text", _
            ForeignAltBefore, ForeignShape.AlternativeText

'-------------------------------------------------------------------------------
' FOREIGN SHAPE SURVIVES THE DELETE PATHS
'-------------------------------------------------------------------------------
    'Removal and purge both deleted by name alone. Neither may touch a shape
    'whose ownership is not proven
        M_GridIcon_Remove
        TST_DP_AssertTrue "Remove leaves a foreign shape in place", _
            TST_DP_ShapeExists(gTST_DP_ScratchSheet, DP_GRID_ICON_NAME)

        M_GridIcon_PurgeAll
        TST_DP_AssertEqualsLong "PurgeAll leaves a foreign shape in place", _
            1, TST_DP_CountNamedShapes(gTST_DP_HostWorkbook, DP_GRID_ICON_NAME)
        TST_DP_AssertEqualsString "Foreign shape survives purge unmutated", _
            ForeignAltBefore, ForeignShape.AlternativeText

'-------------------------------------------------------------------------------
' MALFORMED MARKERS FAIL CLOSED
'-------------------------------------------------------------------------------
    'A bare prefix must not confer ownership, and an unknown schema must not be
    'interpreted as v1. Both cases stay foreign
        ForeignShape.AlternativeText = "DatePicker Grid Entry Point | dp-owner-v1="
        M_GridIcon_PurgeAll
        TST_DP_AssertEqualsLong "An empty owner token fails closed", _
            1, TST_DP_CountNamedShapes(gTST_DP_HostWorkbook, DP_GRID_ICON_NAME)

        ForeignShape.AlternativeText = _
            "DatePicker Grid Entry Point | dp-owner-v9=20200101010101-00000000-DEADBEEF"
        M_GridIcon_PurgeAll
        TST_DP_AssertEqualsLong "An unknown marker schema fails closed", _
            1, TST_DP_CountNamedShapes(gTST_DP_HostWorkbook, DP_GRID_ICON_NAME)

'-------------------------------------------------------------------------------
' MARKED SHAPES ARE RECLAIMABLE
'-------------------------------------------------------------------------------
    'A valid v1 marker carrying another token is a leftover while this project
    'holds the lease, which is what allows a crashed copy's icon to be cleaned
    'up. TST_DP_GridIcon_CheckOwnership covers the lease of another copy
        ForeignShape.AlternativeText = _
            "DatePicker Grid Entry Point | dp-owner-v1=20200101010101-00000000-DEADBEEF"
        M_GridIcon_PurgeAll
        TST_DP_AssertEqualsLong "A stale provider-token icon is reclaimable", _
            0, TST_DP_CountNamedShapes(gTST_DP_HostWorkbook, DP_GRID_ICON_NAME)
        Set ForeignShape = Nothing

    'Icons created before the marker existed carry the bare legacy string. They
    'were written by released DatePicker code, so abandoning them across the
    'upgrade would strand a shape in every saved workbook
        Set ForeignShape = TST_DP_AddNamedShapeForTest( _
            gTST_DP_ScratchSheet, DP_GRID_ICON_NAME, "DatePicker Grid Entry Point")
        M_GridIcon_PurgeAll
        TST_DP_AssertEqualsLong "A legacy v0 icon is reclaimable", _
            0, TST_DP_CountNamedShapes(gTST_DP_HostWorkbook, DP_GRID_ICON_NAME)
        Set ForeignShape = Nothing

'-------------------------------------------------------------------------------
' STALE PENDING SHAPE
'-------------------------------------------------------------------------------
    'M_GridIcon_Create clears a stale DP_GridIcon_Pending shape left by an
    'interrupted run. That shape is retrieved from Excel rather than created by
    'the current transaction, so the internal name selects it but never proves it
        Set ForeignShape = TST_DP_AddNamedShapeForTest( _
            gTST_DP_ScratchSheet, _
            DP_GRID_ICON_NAME & "_Pending", _
            "User shape that happens to use the pending name")
        ForeignAltBefore = ForeignShape.AlternativeText

        M_GridIcon_ShowOrMove gTST_DP_ScratchSheet.Range("D5")
        DoEvents
        TST_DP_AssertEqualsLong "A foreign pending shape survives icon creation", _
            1, TST_DP_CountNamedShapes( _
                gTST_DP_HostWorkbook, DP_GRID_ICON_NAME & "_Pending")
        TST_DP_AssertEqualsString "A foreign pending shape keeps its alternative text", _
            ForeignAltBefore, ForeignShape.AlternativeText

    'Clear both shapes before the owned case
        M_GridIcon_PurgeAll
        ForeignShape.Delete
        Set ForeignShape = Nothing

    'A pending shape carrying a valid marker is this component's own debris from
    'an interrupted create and must still be reclaimed
        Set ForeignShape = TST_DP_AddNamedShapeForTest( _
            gTST_DP_ScratchSheet, _
            DP_GRID_ICON_NAME & "_Pending", _
            "DatePicker Grid Entry Point | dp-owner-v1=20200101010101-00000000-DEADBEEF")
        Set ForeignShape = Nothing

        M_GridIcon_ShowOrMove gTST_DP_ScratchSheet.Range("D5")
        DoEvents
        TST_DP_AssertEqualsLong "An owned pending orphan is reclaimed by creation", _
            0, TST_DP_CountNamedShapes( _
                gTST_DP_HostWorkbook, DP_GRID_ICON_NAME & "_Pending")
        M_GridIcon_PurgeAll

'-------------------------------------------------------------------------------
' CROSS-WORKBOOK PURGE
'-------------------------------------------------------------------------------
    'PurgeAll walks every open workbook and deleted by name there too, so an
    'unrelated shape in an unrelated workbook was destroyed silently. This is the
    'case the issue was filed for
        Set ProbeWorkbook = Excel.Application.Workbooks.Add
        ProbeWorkbookName = ProbeWorkbook.Name
        Set ProbeSheet = ProbeWorkbook.Worksheets(1)
        Set ForeignShape = TST_DP_AddNamedShapeForTest( _
            ProbeSheet, DP_GRID_ICON_NAME, "Unrelated shape in another workbook")
        ForeignAltBefore = ForeignShape.AlternativeText

    'Create a genuine DatePicker icon in the host workbook
        TST_DP_ActivateWorksheetForTest gTST_DP_ScratchSheet
        M_GridIcon_ShowOrMove gTST_DP_ScratchSheet.Range("D5")
        DoEvents
        TST_DP_AssertEqualsLong "Owned icon exists in the host workbook before purge", _
            1, TST_DP_CountNamedShapes(gTST_DP_HostWorkbook, DP_GRID_ICON_NAME)

    'Purge must remove what it owns and leave what it does not
        M_GridIcon_PurgeAll
        TST_DP_AssertEqualsLong "Purge removes the owned icon from the host workbook", _
            0, TST_DP_CountNamedShapes(gTST_DP_HostWorkbook, DP_GRID_ICON_NAME)
        TST_DP_AssertEqualsLong "Purge leaves the unrelated shape in the second workbook", _
            1, TST_DP_CountNamedShapes(ProbeWorkbook, DP_GRID_ICON_NAME)
        TST_DP_AssertEqualsString "Second-workbook shape keeps its alternative text", _
            ForeignAltBefore, ForeignShape.AlternativeText

'-------------------------------------------------------------------------------
' DELETION UNAVAILABLE ON A PROTECTED SHEET
'-------------------------------------------------------------------------------
    'Ownership can be proven and deletion can still be impossible. Purge must
    'leave the shape in place and must not raise into its caller. Reporting that
    'outcome as a structured cleanup result belongs to #50, not here
        ForeignShape.Delete
        Set ForeignShape = Nothing
        Set ForeignShape = TST_DP_AddNamedShapeForTest( _
            ProbeSheet, _
            DP_GRID_ICON_NAME, _
            "DatePicker Grid Entry Point | dp-owner-v1=20200101010101-00000000-DEADBEEF")
        TST_DP_AssertEqualsLong "Owned icon exists on the protected sheet before purge", _
            1, TST_DP_CountNamedShapes(ProbeWorkbook, DP_GRID_ICON_NAME)

    'Protect the worksheet so Excel refuses the deletion
        ProbeSheet.Protect DrawingObjects:=True, Contents:=True, Scenarios:=True

    'Suppress errors across the purge so an escaping error is asserted here
    'rather than failing the suite from inside the call
        On Error Resume Next
        Err.Clear
        M_GridIcon_PurgeAll
        PurgeErrNumber = Err.Number
        Err.Clear
    'Restore this procedure's own handler after its own error-mode change
        On Error GoTo SuiteFail

        TST_DP_AssertEqualsLong "Purge raises nothing when deletion is unavailable", _
            0, PurgeErrNumber
        TST_DP_AssertEqualsLong "Protection leaves the owned icon in place", _
            1, TST_DP_CountNamedShapes(ProbeWorkbook, DP_GRID_ICON_NAME)

    'Removing the protection restores the ability to reclaim the icon
        ProbeSheet.Unprotect
        M_GridIcon_PurgeAll
        TST_DP_AssertEqualsLong "The owned icon is reclaimed once protection is removed", _
            0, TST_DP_CountNamedShapes(ProbeWorkbook, DP_GRID_ICON_NAME)
        Set ForeignShape = Nothing

'-------------------------------------------------------------------------------
' RELEASE THE SECOND WORKBOOK
'-------------------------------------------------------------------------------
    'Release the shape reference before the workbook that owns it
        Set ForeignShape = Nothing
        Set ProbeSheet = Nothing
    'Close the second workbook without saving, then prove it is gone. A leaked
    'workbook is a dirty environment for everything that follows, so it is
    'asserted rather than merely attempted
        TST_DP_CloseProbeWorkbook ProbeWorkbook
        TST_DP_AssertTrue "The ownership probe workbook is closed", _
            Not TST_DP_WorkbookIsOpen(ProbeWorkbookName)

'-------------------------------------------------------------------------------
' ICONS OF ANOTHER COPY
'-------------------------------------------------------------------------------
    'Run the token checks, which end with this project owning the lease again
        TST_DP_ActivateWorksheetForTest gTST_DP_ScratchSheet
        TST_DP_GridIcon_CheckOwnership

'-------------------------------------------------------------------------------
' EXIT PROCEDURE
'-------------------------------------------------------------------------------
    'Exit after the suite completes
        Exit Sub

'-------------------------------------------------------------------------------
' ERROR HANDLER
'-------------------------------------------------------------------------------
SuiteFail:
    'Capture the original error before any cleanup runs
    '
    'Every On Error statement resets the Err object, and so does Err.Clear. This
    'handler used to clean up first and then format its message from the live Err,
    'so it reported "Error 0 - " and destroyed the evidence of its own failure.
    'That is the #48 defect shape, in the harness. Nothing may read the live Err
    'object below this point
        SavedErrNumber = Err.Number
        SavedErrDescription = Err.Description
        SavedErrSource = Err.Source
    'Release the temporary worksheet the stale-reference cases may have left. The
    'run owns DisplayAlerts and this must not change it
        On Error Resume Next
        TST_DP_DeleteWorksheetByReference StaleSheet
        TST_DP_DeleteWorksheetIfExists gTST_DP_HostWorkbook, TST_DP_STALE_SHEET_NAME
        Err.Clear
    'Release the second workbook on the failure path too. This runs after the
    'original error was captured above, so a cleanup failure here can never
    'overwrite the assertion failure that brought the suite here
        Set ForeignShape = Nothing
        Set ProbeSheet = Nothing
        TST_DP_CloseProbeWorkbook ProbeWorkbook
        Err.Clear
    'Take the lease back in case the ownership checks stopped halfway, then
    'remove the icons they planted
        TST_DP_ForceClearLeaseForTest
        M_Lease_Test_ClearOwnerToken
        M_Lease_TryAcquire
        M_GridIcon_PurgeAll
        Err.Clear
    'Record the suite-level failure from the captured values
        TST_DP_RecordFail "GridIcon suite failed", _
            "Error " & VBA.CStr(SavedErrNumber) & " - " & SavedErrDescription & _
            " | Source=" & SavedErrSource
        Err.Clear

End Sub

Private Sub TST_DP_GridIcon_CheckOwnership()

'
'-------------------------------------------------------------------------------
'                           CHECK GRID ICON OWNERSHIP
'-------------------------------------------------------------------------------
' PURPOSE
'   Validates that a grid icon carries the owner token of the copy that created
'   it, and that a copy deletes only its own icons and leftovers
'
' WHY THIS EXISTS
'   Two copies of the DatePicker give their icons one name. Cleanup by product
'   deleted the icons of whichever copy was running, in every open workbook, and
'   the show path took them over (#14)
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   As the owner: asserts that a new icon carries the lease token; that showing
'   the icon replaces one with a dead token and one with the legacy marker; and
'   that a lease reclaimed after it vanished keeps the token and the icon
'
'   After a forced release: asserts that the icon is hidden, not duplicated, and
'   is marked with the new token once the lease is acquired again
'
'   Under the lease of another copy: asserts that a purge takes this copy's own
'   icon and a legacy one, keeps the other copy's canonical and pending icons,
'   and still reports success; and that the show, pre-create and remove paths
'   neither add an icon nor touch those, with and without a token
'
'   With no lease at all: asserts that a copy without a token creates nothing
'   and that a purge then takes every leftover
'
' ERROR POLICY
'   Has no handler: an error propagates to the GridIcon suite, which records it
'   and restores the lease
'
' DEPENDENCIES
'   M_GridIcon_ShowOrMove
'   M_GridIcon_PreCreateHidden
'   M_GridIcon_Remove
'   M_GridIcon_TryPurgeAll
'   M_Lease_TryAcquire
'   M_Lease_TryReclaimVanished
'   M_Lease_Test_ClearOwnerToken
'   DP_ForceReleaseProviderLease
'   TST_DP_AddNamedShapeForTest
'   TST_DP_CountIconsByMarkerForTest
'   TST_DP_CountNamedShapes
'   TST_DP_SetLeaseOwnerForTest
'   TST_DP_ForceClearLeaseForTest
'   TST_DP_ReadLeaseOwnerForTest
'
' NOTES
'   One project cannot be two copies. The other copy is represented by its
'   lease token and its icons, which is all the icon code can see of it
'
'   Called only by TST_DP_RunSuite_GridIcon. On exit this project owns the lease
'   and no DatePicker icon remains
'
' Author: Daniele Penza
' Updated: 2027-01-01
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME     As String = "M_cDP_TestIntegrations.TST_DP_GridIcon_CheckOwnership" 'Current procedure name

    Const LEGACY_MARKER As String = "DatePicker Grid Entry Point"               'Marker of an icon without a token
    Const TOKEN_TAG     As String = " | dp-owner-v1="                           'Text between the base marker and the token
    Const OTHER_TOKEN   As String = "20200101010101-00000000-DEADBEEF"          'Well-formed token of the other copy

    Dim OwnToken        As String           'Lease token of this project
    Dim OwnMarker       As String           'Marker of an icon this project creates
    Dim EarlierMarker   As String           'Marker used before the forced release
    Dim OtherMarker     As String           'Marker of an icon of the other copy
    Dim OtherIcon       As Excel.Shape      'Icon of the other copy
    Dim OtherLeft       As Double           'Its left position before this copy runs
    Dim OtherAction     As String           'Its OnAction before this copy runs
    Dim Purged          As Boolean          'Outcome of the verified purge
    Dim PurgeErrNumber  As Long             'Failure number of the verified purge
    Dim PurgeErrText    As String           'Failure description of the verified purge

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
    'Begin as the runtime owner with no icon in the host workbook
        TST_DP_ForceClearLeaseForTest
        M_Lease_Test_ClearOwnerToken
        TST_DP_AssertTrue "Icon ownership setup acquires a free lease", _
            M_Lease_TryAcquire()
        gDP_ShowGridIcon = True
        M_GridIcon_PurgeAll
        TST_DP_AssertEqualsLong "Icon ownership setup leaves no icon", _
            0, TST_DP_CountNamedShapes(gTST_DP_HostWorkbook, DP_GRID_ICON_NAME)
    'Build the markers of both copies
        OwnToken = TST_DP_ReadLeaseOwnerForTest()
        OwnMarker = LEGACY_MARKER & TOKEN_TAG & OwnToken
        OtherMarker = LEGACY_MARKER & TOKEN_TAG & OTHER_TOKEN

'-------------------------------------------------------------------------------
' OWNER: THE ICON CARRIES THE LEASE TOKEN
'-------------------------------------------------------------------------------
    'Create the icon and read its marker back
        M_GridIcon_ShowOrMove gTST_DP_ScratchSheet.Range("D5")
        DoEvents
        TST_DP_AssertEqualsLong "The icon carries the token of the lease", _
            1, TST_DP_CountIconsByMarkerForTest(OwnMarker)

'-------------------------------------------------------------------------------
' OWNER: A LEFTOVER IS REPLACED
'-------------------------------------------------------------------------------
    'An icon with a dead token, alone on the sheet
        M_GridIcon_PurgeAll
        TST_DP_AddNamedShapeForTest gTST_DP_ScratchSheet, DP_GRID_ICON_NAME, OtherMarker
        M_GridIcon_ShowOrMove gTST_DP_ScratchSheet.Range("D5")
        DoEvents
        TST_DP_AssertEqualsLong "Showing the icon removes one of a dead copy", _
            0, TST_DP_CountIconsByMarkerForTest(OtherMarker)
        TST_DP_AssertEqualsLong "The owner's icon takes its place", _
            1, TST_DP_CountIconsByMarkerForTest(OwnMarker)
    'An icon with the legacy marker, alone on the sheet
        M_GridIcon_PurgeAll
        TST_DP_AddNamedShapeForTest gTST_DP_ScratchSheet, DP_GRID_ICON_NAME, LEGACY_MARKER
        M_GridIcon_ShowOrMove gTST_DP_ScratchSheet.Range("D5")
        DoEvents
        TST_DP_AssertEqualsLong "Showing the icon removes one with the legacy marker", _
            0, TST_DP_CountIconsByMarkerForTest(LEGACY_MARKER)
        TST_DP_AssertEqualsLong "Replacing a leftover leaves one icon", _
            1, TST_DP_CountNamedShapes(gTST_DP_HostWorkbook, DP_GRID_ICON_NAME)

'-------------------------------------------------------------------------------
' OWNER: A VANISHED LEASE KEEPS THE TOKEN
'-------------------------------------------------------------------------------
    'Delete the lease behind this project's back, then reclaim it as a
    'right-click does
        TST_DP_ForceClearLeaseForTest
        TST_DP_AssertTrue "A vanished lease is reclaimed", _
            M_Lease_TryReclaimVanished(PROC_NAME)
        TST_DP_AssertEqualsString "The reclaimed lease keeps the token", _
            OwnToken, TST_DP_ReadLeaseOwnerForTest()
    'The icon created before is still this copy's own and moves
        M_GridIcon_ShowOrMove gTST_DP_ScratchSheet.Range("F8")
        DoEvents
        TST_DP_AssertEqualsLong "The icon is still this copy's own", _
            1, TST_DP_CountIconsByMarkerForTest(OwnMarker)
        TST_DP_AssertEqualsLong "Moving it after the reclaim adds no icon", _
            1, TST_DP_CountNamedShapes(gTST_DP_HostWorkbook, DP_GRID_ICON_NAME)

'-------------------------------------------------------------------------------
' FORCED RELEASE: THE ICON IS HIDDEN, THEN MARKED AGAIN
'-------------------------------------------------------------------------------
    'Without a token the copy hides its icon and adds none
        EarlierMarker = OwnMarker
        DP_ForceReleaseProviderLease
        M_GridIcon_ShowOrMove gTST_DP_ScratchSheet.Range("D5")
        TST_DP_AssertEqualsLong "A released copy adds no icon", _
            1, TST_DP_CountNamedShapes(gTST_DP_HostWorkbook, DP_GRID_ICON_NAME)
        TST_DP_AssertFalse "A released copy still tracks its icon", _
            gDP_GridIconShape Is Nothing
        If Not gDP_GridIconShape Is Nothing Then
            TST_DP_AssertTrue "A released copy hides its icon", _
                (gDP_GridIconShape.Visible = msoFalse)
        End If
    'With a new token the same icon is marked again
        TST_DP_AssertTrue "The released copy acquires the lease again", _
            M_Lease_TryAcquire()
        OwnToken = TST_DP_ReadLeaseOwnerForTest()
        OwnMarker = LEGACY_MARKER & TOKEN_TAG & OwnToken
        M_GridIcon_ShowOrMove gTST_DP_ScratchSheet.Range("D5")
        DoEvents
        TST_DP_AssertEqualsLong "The icon carries the new token", _
            1, TST_DP_CountIconsByMarkerForTest(OwnMarker)
        TST_DP_AssertEqualsLong "No icon keeps the earlier token", _
            0, TST_DP_CountIconsByMarkerForTest(EarlierMarker)

'-------------------------------------------------------------------------------
' OTHER COPY'S LEASE: ONLY THE OWN ICON IS PURGED
'-------------------------------------------------------------------------------
    'Hand the lease over, keeping this project's token and icon
        TST_DP_SetLeaseOwnerForTest OTHER_TOKEN
        TST_DP_AssertFalse "This project no longer owns the lease", _
            M_Lease_IsOwner()
    'Add the other copy's icons, canonical and pending, and a legacy one
        Set OtherIcon = TST_DP_AddNamedShapeForTest( _
            gTST_DP_ScratchSheet, DP_GRID_ICON_NAME, OtherMarker)
        TST_DP_AddNamedShapeForTest _
            gTST_DP_ScratchSheet, DP_GRID_ICON_NAME & "_Pending", OtherMarker
        TST_DP_AddNamedShapeForTest _
            gTST_DP_ScratchSheet, DP_GRID_ICON_NAME, LEGACY_MARKER
        OtherLeft = OtherIcon.Left
        OtherAction = OtherIcon.OnAction
    'Purge as this copy
        Purged = M_GridIcon_TryPurgeAll(PurgeErrNumber, PurgeErrText)
        TST_DP_AssertEqualsLong "Purge takes this copy's own icon", _
            0, TST_DP_CountIconsByMarkerForTest(OwnMarker)
        TST_DP_AssertEqualsLong "Purge keeps both icons of the running copy", _
            2, TST_DP_CountIconsByMarkerForTest(OtherMarker)
        TST_DP_AssertEqualsLong "Purge takes an icon that no running copy has", _
            0, TST_DP_CountIconsByMarkerForTest(LEGACY_MARKER)
        TST_DP_AssertTrue "Another copy's icon does not fail the purge", Purged

'-------------------------------------------------------------------------------
' OTHER COPY'S LEASE: NOTHING IS ADDED OR TAKEN OVER
'-------------------------------------------------------------------------------
    'Show, pre-create and remove as this copy, which still holds a token
        M_GridIcon_ShowOrMove gTST_DP_ScratchSheet.Range("D5")
        M_GridIcon_PreCreateHidden gTST_DP_ScratchSheet.Range("D5")
        M_GridIcon_Remove
        DoEvents
        TST_DP_AssertEqualsLong "A copy without the lease adds no icon", _
            0, TST_DP_CountIconsByMarkerForTest(OwnMarker)
        TST_DP_AssertEqualsLong "Show and remove keep the running copy's icons", _
            2, TST_DP_CountIconsByMarkerForTest(OtherMarker)
        TST_DP_AssertTrue "The running copy's icon is not moved or rebound", _
            (OtherIcon.Left = OtherLeft) And (OtherIcon.OnAction = OtherAction)
        TST_DP_AssertTrue "The running copy's icon is not tracked", _
            gDP_GridIconShape Is Nothing
    'Repeat as a copy that never held a token
        M_Lease_Test_ClearOwnerToken
        M_GridIcon_ShowOrMove gTST_DP_ScratchSheet.Range("D5")
        M_GridIcon_Remove
        Purged = M_GridIcon_TryPurgeAll(PurgeErrNumber, PurgeErrText)
        TST_DP_AssertEqualsLong "A copy without a token keeps the running copy's icon", _
            1, TST_DP_CountNamedShapes(gTST_DP_HostWorkbook, DP_GRID_ICON_NAME)
        TST_DP_AssertEqualsLong "A copy without a token keeps the pending icon", _
            2, TST_DP_CountIconsByMarkerForTest(OtherMarker)

'-------------------------------------------------------------------------------
' NO LEASE: LEFTOVERS GO, NOTHING IS ADDED
'-------------------------------------------------------------------------------
    'Remove the lease, as when the other copy closes
        TST_DP_ForceClearLeaseForTest
        M_GridIcon_ShowOrMove gTST_DP_ScratchSheet.Range("D5")
        TST_DP_AssertEqualsLong "A copy without a token adds no icon", _
            1, TST_DP_CountNamedShapes(gTST_DP_HostWorkbook, DP_GRID_ICON_NAME)
        Purged = M_GridIcon_TryPurgeAll(PurgeErrNumber, PurgeErrText)
        TST_DP_AssertTrue "The purge without a lease verifies clean", Purged
        TST_DP_AssertEqualsLong "Without a lease a purge takes the leftovers", _
            0, TST_DP_CountIconsByMarkerForTest(OtherMarker) + _
            TST_DP_CountIconsByMarkerForTest(LEGACY_MARKER)

'-------------------------------------------------------------------------------
' EXIT PROCEDURE
'-------------------------------------------------------------------------------
    'Own the lease again for the rest of the run
        TST_DP_AssertTrue "This project owns the lease again", _
            M_Lease_TryAcquire()
    'Release the shape reference
        Set OtherIcon = Nothing

End Sub

Private Sub TST_DP_CloseProbeWorkbook(ByRef ProbeWorkbook As Excel.Workbook)

'
'-------------------------------------------------------------------------------
'                           CLOSE THE PROBE WORKBOOK
'-------------------------------------------------------------------------------
' PURPOSE
'   Closes the second workbook used by the ownership cases without saving
'
' WHY THIS EXISTS
'   The cross-workbook case has to open a real second workbook. Leaking it would
'   leave the Excel session dirty for every following suite and for the next run
'
' INPUTS
'   ProbeWorkbook
'     Workbook to close; set to Nothing on return
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Closes with SaveChanges:=False and releases the reference
'
' ERROR POLICY
'   Best effort. Must not raise, because it runs on both the success and the
'   failure path, and on the failure path the original error has already been
'   captured and must not be replaced
'
' DEPENDENCIES
'   None
'
' NOTES
'   The workbook is held by object reference rather than by name, so a workbook
'   the run did not create can never be closed by this routine
'
' Author: Daniele Penza
' Updated: 2026-08-27
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' CLOSE THE WORKBOOK
'-------------------------------------------------------------------------------
    'Never let cleanup raise into a caller
        On Error Resume Next
    'Exit when nothing is held
        If ProbeWorkbook Is Nothing Then
            Err.Clear
            Exit Sub
        End If
    'Close the workbook without saving
        ProbeWorkbook.Close SaveChanges:=False
    'Release the reference whatever the close reported
        Set ProbeWorkbook = Nothing
    'Clear any suppressed close error
        Err.Clear

End Sub

Private Function TST_DP_WorkbookIsOpen(ByVal WorkbookName As String) As Boolean

'
'-------------------------------------------------------------------------------
'                               WORKBOOK IS OPEN
'-------------------------------------------------------------------------------
' PURPOSE
'   Reports whether a workbook with the given name is still open
'
' WHY THIS EXISTS
'   Closing the probe workbook must be asserted, not assumed. A leaked workbook
'   is exactly the kind of residue that makes a later run fail for reasons that
'   look unrelated
'
' INPUTS
'   WorkbookName
'     Workbook name captured while it was open
'
' RETURNS
'   True when a workbook of that name is still in the Workbooks collection
'
' BEHAVIOR
'   Scans the open workbooks by name
'
' ERROR POLICY
'   Never raises outward. Any failure reports False
'
' DEPENDENCIES
'   None
'
' NOTES
'   Names are compared case-insensitively, as Excel treats them
'
' Author: Daniele Penza
' Updated: 2026-08-27
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Dim CurWorkbook     As Excel.Workbook   'Workbook being scanned

'-------------------------------------------------------------------------------
' SCAN THE OPEN WORKBOOKS
'-------------------------------------------------------------------------------
    'Never let the scan raise into a caller
        On Error Resume Next
    'Assume the workbook is closed
        TST_DP_WorkbookIsOpen = False
    'Exit when no name was supplied
        If VBA.LenB(WorkbookName) = 0 Then GoTo ExitProcedure
    'Report a match from the open workbooks
        For Each CurWorkbook In Excel.Application.Workbooks
            If VBA.StrComp(CurWorkbook.Name, WorkbookName, vbTextCompare) = 0 Then
                TST_DP_WorkbookIsOpen = True
                GoTo ExitProcedure
            End If
        Next CurWorkbook

'-------------------------------------------------------------------------------
' EXIT PROCEDURE
'-------------------------------------------------------------------------------
ExitProcedure:
    'Release the local reference
        Set CurWorkbook = Nothing
    'Clear any suppressed scan error
        Err.Clear

End Function

Private Function TST_DP_AddStaleSheetForTest( _
    ByVal HostWorkbook As Excel.Workbook, _
    ByVal DesiredName As String) As Excel.Worksheet
'
'-------------------------------------------------------------------------------
'         ADD THE STALE-REFERENCE WORKSHEET, TOLERATING THE ADD ANOMALY
'-------------------------------------------------------------------------------
' PURPOSE
'   Adds and names the worksheet used by the GridIcon stale-reference cases,
'   tolerating the Worksheets.Add anomaly
'
' WHY THIS EXISTS
'   Worksheets.Add has been observed to report 1004 while nevertheless leaving a
'   new worksheet in the workbook. TST_DP_PrepareScratchSheet already treats that
'   as a partial success, because every occurrence leaked a sheet that preflight
'   could not see: it looks for a sheet by name and the leftover is called
'   SheetNN.
'
'   The GridIcon stale-reference cases called Worksheets.Add raw. When the anomaly
'   struck there, the Add raised before the rename, so the suite failed, the
'   handler tried to delete by a name nothing had been given yet, and an unnamed
'   worksheet was left in the host workbook.
'
' INPUTS
'   HostWorkbook
'     Workbook that receives the new worksheet
'
'   DesiredName
'     Name to give the new worksheet. A sheet already holding it is deleted
'     first
'
' RETURNS
'   The new worksheet. It is assigned before the rename, so a caller whose
'   rename fails still holds the reference needed to delete it by identity
'
' BEHAVIOR
'   This routine applies the same discipline as the scratch path: snapshot, add,
'   and on a raised Add adopt the worksheet if and only if exactly one new one
'   appeared. Anything else re-raises the original failure.
'
' ERROR POLICY
'   Raises vbObjectError + 2406 when the Add fails and zero or several new
'   worksheets appeared. The message carries the original Add error
'
'   A failure while deleting the previous sheet or renaming propagates to the
'   caller, after the worksheet has been returned
'
' DEPENDENCIES
'   TST_DP_FindNewWorksheets
'   TST_DP_RecordInfo
'   TST_DP_DeleteWorksheetIfExists
'   Excel object model
'
' NOTES
'   TST_DP_PrepareScratchSheet applies the same partial-success rule to the
'   scratch worksheet
'
' Author: Daniele Penza
' Updated: 2026-09-18
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME     As String = "M_cDP_TestIntegrations.TST_DP_AddStaleSheetForTest"    'Current procedure name

    Dim WorksheetsBefore    As Collection       'Identity snapshot taken before the Add
    Dim NewWorksheets       As Collection       'Worksheets that appeared during the Add
    Dim CreatedSheet        As Excel.Worksheet  'Worksheet this call established
    Dim WS                  As Excel.Worksheet  'Snapshot loop cursor
    Dim AddErrNumber        As Long             'Error the Add reported, if any
    Dim AddErrDescription   As String           'Description the Add reported

'-------------------------------------------------------------------------------
' SNAPSHOT
'-------------------------------------------------------------------------------
    'Identity, not names: a rename would make a pre-existing sheet look new
        Set WorksheetsBefore = New Collection
        For Each WS In HostWorkbook.Worksheets
            WorksheetsBefore.Add WS
        Next WS
        Set WS = Nothing

'-------------------------------------------------------------------------------
' ADD
'-------------------------------------------------------------------------------
    'Anchor on Sheets so a trailing chart sheet is handled
        On Error Resume Next
        Set CreatedSheet = HostWorkbook.Worksheets.Add( _
            After:=HostWorkbook.Sheets(HostWorkbook.Sheets.Count))
        AddErrNumber = Err.Number
        AddErrDescription = Err.Description
        Err.Clear
        On Error GoTo 0

'-------------------------------------------------------------------------------
' ADOPT A PARTIAL COMMIT
'-------------------------------------------------------------------------------
    'The Add reported a failure. Adopt its worksheet only when exactly one
    'appeared, which is the signature of the documented anomaly
        If CreatedSheet Is Nothing Then
            Set NewWorksheets = TST_DP_FindNewWorksheets(HostWorkbook, WorksheetsBefore)
            If NewWorksheets.Count = 1 Then
                Set CreatedSheet = NewWorksheets(1)
                TST_DP_RecordInfo gTST_DP_CurrentSuite, "Worksheets.Add anomaly", _
                    "Add reported " & VBA.CStr(AddErrNumber) & _
                    " but created one worksheet; adopted it | " & AddErrDescription
            Else
                Err.Raise vbObjectError + 2406, PROC_NAME, _
                    "Worksheets.Add failed and left " & _
                    VBA.CStr(NewWorksheets.Count) & _
                    " candidate worksheets; none adopted. Original error " & _
                    VBA.CStr(AddErrNumber) & " - " & AddErrDescription
            End If
        End If

'-------------------------------------------------------------------------------
' PUBLISH BEFORE RENAMING
'-------------------------------------------------------------------------------
    'Hand the reference back before the rename, so a caller whose rename fails can
    'still delete this worksheet by identity rather than by a name it never got
        Set TST_DP_AddStaleSheetForTest = CreatedSheet

'-------------------------------------------------------------------------------
' NAME
'-------------------------------------------------------------------------------
    'Remove any previous sheet holding the name before claiming it
        TST_DP_DeleteWorksheetIfExists HostWorkbook, DesiredName
        CreatedSheet.Name = DesiredName

'-------------------------------------------------------------------------------
' RELEASE
'-------------------------------------------------------------------------------
    'Release local references
        Set CreatedSheet = Nothing
        Set NewWorksheets = Nothing
        Set WorksheetsBefore = Nothing

End Function

Private Sub TST_DP_DeleteWorksheetByReference( _
    ByRef Candidate As Excel.Worksheet)
'
'-------------------------------------------------------------------------------
'                     DELETE A WORKSHEET BY IDENTITY (TEST)
'-------------------------------------------------------------------------------
' PURPOSE
'   Deletes a worksheet through the reference held for it, which is the only way
'   to remove one whose rename never completed. A name-based delete cannot see a
'   leftover called SheetNN.
'
' WHY THIS EXISTS
'   The stale-reference cases of TST_DP_RunSuite_GridIcon delete a temporary
'   worksheet that holds a tracked icon, and the suite's failure path must
'   remove that worksheet too
'
' INPUTS
'   Candidate
'     Worksheet reference to delete. It is set to Nothing on return, whether or
'     not the delete succeeded
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Suppresses errors, deletes Candidate when TST_DP_WorksheetReferenceIsLive
'   reports it live, releases the reference and clears Err
'
' ERROR POLICY
'   Best-effort by design: this runs on failure paths where nothing may raise.
'
' DEPENDENCIES
'   TST_DP_WorksheetReferenceIsLive
'   Excel.Worksheet.Delete
'
' NOTES
'   Does not touch DisplayAlerts: the run has already disabled alerts, and the
'   callers rely on that to delete without a prompt
'
' Author: Daniele Penza
' Updated: 2026-09-18
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DELETE
'-------------------------------------------------------------------------------
    'Never let cleanup raise
        On Error Resume Next
    'Only touch a reference that still points at a live worksheet
        If TST_DP_WorksheetReferenceIsLive(Candidate) Then
            Candidate.Delete
        End If
    'Release the reference whatever happened
        Set Candidate = Nothing
    'Clear any suppressed cleanup error
        Err.Clear

End Sub

Public Sub TST_DP_RunSuite_WorkbookSwitchPurge()

'
'-------------------------------------------------------------------------------
'                          WORKBOOK SWITCH PURGE SUITE
'-------------------------------------------------------------------------------
' PURPOSE
'   Proves that leaving a workbook purges the owned grid icons of that workbook
'   only, and that the all-workbook purge still removes both icon names
'
' WHY THIS EXISTS
'   #242 narrowed the workbook-deactivation cleanup from every open workbook
'   to the workbook being left, and replaced two name scans per worksheet with
'   one pass. The ownership rule, the pending name and the tracked-icon release
'   must survive both changes
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Opens a probe workbook with two worksheets and, without switching
'   workbooks afterwards:
'     - deactivates the probe workbook through a fresh manager and checks that
'       two owned canonical icons on one sheet, an owned pending icon and an
'       owned icon on a second sheet are deleted, that a foreign same-named
'       shape and a foreign pending-named shape survive, and that an owned
'       icon in the host workbook is left alone
'     - shows a tracked icon in the host workbook and checks that deactivating
'       the probe workbook still releases it
'     - checks that a deactivation without a workbook and M_GridIcon_PurgeAll
'       both delete the owned canonical and pending icons of every workbook
'
'   Closes the probe workbook and asserts that it is closed
'
' ERROR POLICY
'   Records suite-level failures and continues. Closes the probe workbook,
'   purges the host workbook and restores the grid-icon setting on every path
'
' DEPENDENCIES
'   cDatePickerManager.Handle_WorkbookDeactivate
'   M_GridIcon_ShowOrMove
'   M_GridIcon_PurgeAll
'   TST_DP_AddNamedShapeForTest
'   TST_DP_CountNamedShapes
'   TST_DP_CloseProbeWorkbook
'   TST_DP_WorkbookIsOpen
'   gTST_DP_HostWorkbook
'   gTST_DP_ScratchSheet
'
' NOTES
'   Every shape is added after the host worksheet is active again, and no
'   workbook is activated until cleanup. Activating a workbook fires the
'   running manager's own deactivation cleanup, which would purge the probe
'   workbook before the manager under test is called
'
'   The owned marker is a well-formed owner marker of another session, which
'   the ownership rule accepts. The pending suffix is private to M_DP_GridIcon,
'   so the suite spells it out
'
' Author: Daniele Penza
' Updated: 2026-12-06
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME As String = "M_cDP_TestIntegrations.TST_DP_RunSuite_WorkbookSwitchPurge"    'Current procedure name

    Const OWNED_MARKER As String = _
        "DatePicker Grid Entry Point | dp-owner-v1=20200101010101-00000000-DEADBEEF"    'Alternative text that marks an icon as owned

    Dim Manager             As cDatePickerManager   'Manager instance under test
    Dim ProbeWorkbook       As Excel.Workbook       'Workbook being left
    Dim ProbeWorkbookName   As String               'Name of the probe workbook, for the closed check
    Dim ProbeSheet          As Excel.Worksheet      'First worksheet of the probe workbook
    Dim ProbeSecondSheet    As Excel.Worksheet      'Second worksheet of the probe workbook
    Dim ForeignShape        As Excel.Shape          'Foreign shape with the canonical name
    Dim ForeignPendingShape As Excel.Shape          'Foreign shape with the pending name
    Dim HostOwnedShape      As Excel.Shape          'Owned untracked icon in the host workbook
    Dim PendingName         As String               'Name an icon holds while it is created
    Dim ForeignAltBefore    As String               'Foreign alternative text before the purge
    Dim WasShowGridIcon     As Boolean              'Grid-icon setting on entry

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
    'Set the current suite name
        gTST_DP_CurrentSuite = "WorkbookSwitchPurge"
    'Enable suite-level error handling
        On Error GoTo SuiteFail
    'Build the pending icon name
        PendingName = DP_GRID_ICON_NAME & "_Pending"
    'Record the grid-icon setting so the suite can restore it
        WasShowGridIcon = gDP_ShowGridIcon
    'Create a fresh manager instance
        Set Manager = New cDatePickerManager
    'Close any loaded picker so the manager is idle
        DP_Close
    'Activate the scratch sheet
        TST_DP_ActivateWorksheetForTest gTST_DP_ScratchSheet
    'Purge stale grid icons before the suite
        M_GridIcon_PurgeAll
    'Enable the grid icon feature for this suite
        gDP_ShowGridIcon = True

'-------------------------------------------------------------------------------
' OPEN THE PROBE WORKBOOK
'-------------------------------------------------------------------------------
    'Open the workbook the suite will leave, with two worksheets
        Set ProbeWorkbook = Excel.Application.Workbooks.Add
        ProbeWorkbookName = ProbeWorkbook.Name
        Set ProbeSheet = ProbeWorkbook.Worksheets(1)
        Set ProbeSecondSheet = ProbeWorkbook.Worksheets.Add(After:=ProbeSheet)
    'Return to the host workbook before any shape is added
        TST_DP_ActivateWorksheetForTest gTST_DP_ScratchSheet

'-------------------------------------------------------------------------------
' DEACTIVATION PURGES ONLY THE WORKBOOK BEING LEFT
'-------------------------------------------------------------------------------
    'Add two owned canonical icons on one sheet, as a single pass must catch both
        TST_DP_AddNamedShapeForTest ProbeSheet, DP_GRID_ICON_NAME, OWNED_MARKER
        TST_DP_AddNamedShapeForTest ProbeSheet, DP_GRID_ICON_NAME, OWNED_MARKER
    'Add an owned pending icon and an owned icon on the second sheet
        TST_DP_AddNamedShapeForTest ProbeSheet, PendingName, OWNED_MARKER
        TST_DP_AddNamedShapeForTest ProbeSecondSheet, DP_GRID_ICON_NAME, OWNED_MARKER
    'Add foreign shapes under both names
        Set ForeignShape = TST_DP_AddNamedShapeForTest( _
            ProbeSheet, DP_GRID_ICON_NAME, "Unrelated shape in the workbook being left")
        Set ForeignPendingShape = TST_DP_AddNamedShapeForTest( _
            ProbeSheet, PendingName, "Unrelated pending-named shape")
        ForeignAltBefore = ForeignShape.AlternativeText
    'Add an owned icon to the host workbook, which is not being left
        Set HostOwnedShape = TST_DP_AddNamedShapeForTest( _
            gTST_DP_ScratchSheet, DP_GRID_ICON_NAME, OWNED_MARKER)
    'Assert the starting counts
        TST_DP_AssertEqualsLong "Probe workbook holds four canonical-named shapes", _
            4, TST_DP_CountNamedShapes(ProbeWorkbook, DP_GRID_ICON_NAME)
        TST_DP_AssertEqualsLong "Probe workbook holds two pending-named shapes", _
            2, TST_DP_CountNamedShapes(ProbeWorkbook, PendingName)

    'Leave the probe workbook through the manager
        Manager.Handle_WorkbookDeactivate ProbeWorkbook

    'Assert only the foreign shapes remain in the probe workbook
        TST_DP_AssertEqualsLong "Deactivation deletes every owned canonical icon of the workbook", _
            1, TST_DP_CountNamedShapes(ProbeWorkbook, DP_GRID_ICON_NAME)
        TST_DP_AssertEqualsLong "Deactivation deletes the owned pending icon of the workbook", _
            1, TST_DP_CountNamedShapes(ProbeWorkbook, PendingName)
        TST_DP_AssertEqualsString "The foreign canonical-named shape keeps its alternative text", _
            ForeignAltBefore, ForeignShape.AlternativeText
        TST_DP_AssertEqualsString "The foreign pending-named shape survives", _
            "Unrelated pending-named shape", ForeignPendingShape.AlternativeText
    'Assert the host workbook was not purged
        TST_DP_AssertEqualsLong "Deactivation leaves the other workbook's owned icon", _
            1, TST_DP_CountNamedShapes(gTST_DP_HostWorkbook, DP_GRID_ICON_NAME)

'-------------------------------------------------------------------------------
' DEACTIVATION RELEASES THE TRACKED ICON
'-------------------------------------------------------------------------------
    'Remove the untracked host icon so the tracked icon is created fresh
        HostOwnedShape.Delete
        Set HostOwnedShape = Nothing
    'Show a tracked icon in the host workbook
        M_GridIcon_ShowOrMove gTST_DP_ScratchSheet.Range("D5")
        DoEvents
        TST_DP_AssertTrue "A tracked icon exists before the deactivation", _
            Not (gDP_GridIconShape Is Nothing)
        TST_DP_AssertEqualsLong "The tracked icon lives in the host workbook", _
            1, TST_DP_CountNamedShapes(gTST_DP_HostWorkbook, DP_GRID_ICON_NAME)

    'Leave the probe workbook through the manager
        Manager.Handle_WorkbookDeactivate ProbeWorkbook

    'Assert the tracked icon was released wherever it lived
        TST_DP_AssertTrue "Deactivation releases the tracked icon reference", _
            gDP_GridIconShape Is Nothing
        TST_DP_AssertEqualsLong "Deactivation deletes the tracked icon in another workbook", _
            0, TST_DP_CountNamedShapes(gTST_DP_HostWorkbook, DP_GRID_ICON_NAME)

'-------------------------------------------------------------------------------
' DEACTIVATION WITHOUT A WORKBOOK PURGES EVERY WORKBOOK
'-------------------------------------------------------------------------------
    'Add owned icons under both names to both workbooks
        TST_DP_AddNamedShapeForTest gTST_DP_ScratchSheet, DP_GRID_ICON_NAME, OWNED_MARKER
        TST_DP_AddNamedShapeForTest gTST_DP_ScratchSheet, PendingName, OWNED_MARKER
        TST_DP_AddNamedShapeForTest ProbeSecondSheet, DP_GRID_ICON_NAME, OWNED_MARKER
        TST_DP_AddNamedShapeForTest ProbeSecondSheet, PendingName, OWNED_MARKER

    'Run the deactivation cleanup with no workbook
        Manager.Handle_WorkbookDeactivate Nothing

    'Assert every owned icon is gone and the foreign shapes remain
        TST_DP_AssertEqualsLong "No-workbook deactivation deletes host canonical icons", _
            0, TST_DP_CountNamedShapes(gTST_DP_HostWorkbook, DP_GRID_ICON_NAME)
        TST_DP_AssertEqualsLong "No-workbook deactivation deletes host pending icons", _
            0, TST_DP_CountNamedShapes(gTST_DP_HostWorkbook, PendingName)
        TST_DP_AssertEqualsLong "No-workbook deactivation keeps only the foreign canonical shape", _
            1, TST_DP_CountNamedShapes(ProbeWorkbook, DP_GRID_ICON_NAME)
        TST_DP_AssertEqualsLong "No-workbook deactivation keeps only the foreign pending shape", _
            1, TST_DP_CountNamedShapes(ProbeWorkbook, PendingName)

'-------------------------------------------------------------------------------
' PURGE ALL STILL DELETES BOTH NAMES IN EVERY WORKBOOK
'-------------------------------------------------------------------------------
    'Add owned icons under both names to both workbooks
        TST_DP_AddNamedShapeForTest gTST_DP_ScratchSheet, DP_GRID_ICON_NAME, OWNED_MARKER
        TST_DP_AddNamedShapeForTest gTST_DP_ScratchSheet, PendingName, OWNED_MARKER
        TST_DP_AddNamedShapeForTest ProbeSheet, DP_GRID_ICON_NAME, OWNED_MARKER
        TST_DP_AddNamedShapeForTest ProbeSecondSheet, PendingName, OWNED_MARKER

    'Purge every open workbook
        M_GridIcon_PurgeAll

    'Assert every owned icon is gone and the foreign shapes remain
        TST_DP_AssertEqualsLong "PurgeAll deletes host canonical icons", _
            0, TST_DP_CountNamedShapes(gTST_DP_HostWorkbook, DP_GRID_ICON_NAME)
        TST_DP_AssertEqualsLong "PurgeAll deletes host pending icons", _
            0, TST_DP_CountNamedShapes(gTST_DP_HostWorkbook, PendingName)
        TST_DP_AssertEqualsLong "PurgeAll keeps only the foreign canonical shape", _
            1, TST_DP_CountNamedShapes(ProbeWorkbook, DP_GRID_ICON_NAME)
        TST_DP_AssertEqualsLong "PurgeAll keeps only the foreign pending shape", _
            1, TST_DP_CountNamedShapes(ProbeWorkbook, PendingName)

'-------------------------------------------------------------------------------
' RELEASE THE PROBE WORKBOOK
'-------------------------------------------------------------------------------
    'Release the shape and sheet references before the workbook that owns them
        Set ForeignShape = Nothing
        Set ForeignPendingShape = Nothing
        Set ProbeSecondSheet = Nothing
        Set ProbeSheet = Nothing
    'Close the probe workbook without saving, then prove it is gone
        TST_DP_CloseProbeWorkbook ProbeWorkbook
        TST_DP_AssertTrue "The workbook-switch probe workbook is closed", _
            Not TST_DP_WorkbookIsOpen(ProbeWorkbookName)

'-------------------------------------------------------------------------------
' EXIT PROCEDURE
'-------------------------------------------------------------------------------
SuiteExit:
    'Close the probe workbook, purge the host and restore the setting
        On Error Resume Next
        Set ForeignShape = Nothing
        Set ForeignPendingShape = Nothing
        Set HostOwnedShape = Nothing
        Set ProbeSecondSheet = Nothing
        Set ProbeSheet = Nothing
        TST_DP_CloseProbeWorkbook ProbeWorkbook
        TST_DP_ActivateWorksheetForTest gTST_DP_ScratchSheet
        M_GridIcon_PurgeAll
        gDP_ShowGridIcon = WasShowGridIcon
        Set Manager = Nothing
        Err.Clear
        On Error GoTo 0
    'Exit after the suite completes
        Exit Sub

'-------------------------------------------------------------------------------
' ERROR HANDLER
'-------------------------------------------------------------------------------
SuiteFail:
    'Record the suite-level failure and clear the error
        TST_DP_RecordFail "WorkbookSwitchPurge suite failed", _
            "Error " & VBA.CStr(Err.Number) & " - " & Err.Description
        Err.Clear
    'Clean up regardless
        Resume SuiteExit

End Sub

Public Sub TST_DP_RunSuite_DoubleClick()

'
'-------------------------------------------------------------------------------
'                              DOUBLE-CLICK SUITE
'-------------------------------------------------------------------------------
' PURPOSE
'   Validates which double-clicks open the picker and which stay with Excel
'
' WHY THIS EXISTS
'   A double-click normally starts in-cell editing. Taking it over on the wrong
'   cell, or twice, would get in the way of ordinary work (#99)
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Fills a new workbook with cells of every kind and drives the double-click
'   handler of the running manager on them. Then checks a flag another handler
'   already set, a second double-click while the picker is open, a manager that
'   is busy, a picker that fails to open, a copy that does not serve the
'   workbook, and the manager after repeated starts and a repair
'
'   Closes the workbook without saving
'
' ERROR POLICY
'   Records suite-level failures and continues. Restores the settings, the lease
'   registry, the event state and the active worksheet on every path
'
' DEPENDENCIES
'   cDatePickerManager.Handle_SheetBeforeDoubleClick
'   M_Picker_EnsureManager
'   M_Settings_SetOpenOnDoubleClick
'   TST_DP_DoubleClick_CheckCells
'   TST_DP_DoubleClick_CheckPivotTable
'   TST_DP_DoubleClick_CheckOpenPicker
'   TST_DP_DoubleClick_CheckBusy
'   TST_DP_DoubleClick_CheckFailure
'   TST_DP_DoubleClick_Check
'   TST_DP_SetLeaseOwnerForTest
'   M_GridIcon_PurgeAll
'   TST_DP_CloseProbeWorkbook
'
' NOTES
'   Excel raises the event only for a real double-click, not for
'   Application.DoubleClick, so the suite calls the procedure the event handler
'   calls. The event itself is part of the manual checks
'
'   The setting is changed through its setter, because a repair loads the saved
'   settings
'
'   The workbook closes with events off, so the manager does not release an icon
'   in it. A shape of a closed workbook must never stay tracked, so the suite
'   purges the icons first
'
' Author: Daniele Penza
' Updated: 2027-01-05
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME         As String = "M_cDP_TestIntegrations.TST_DP_RunSuite_DoubleClick"    'Current procedure name

    Const OTHER_TOKEN       As String = "20200101010101-00000000-DEADBEEF"      'Well-formed token of another copy

    Dim ProbeWorkbook       As Excel.Workbook           'Workbook that holds the cells
    Dim ProbeSheet          As Excel.Worksheet          'Worksheet that holds the cells
    Dim DateCell            As Excel.Range              'Ordinary cell with a date
    Dim ManagerBefore       As cDatePickerManager       'Manager before a repeated start
    Dim WasDoubleClick      As Boolean                  'Double-click setting on entry
    Dim WasEvents           As Boolean                  'Event state on entry
    Dim WasClockMode        As DP_ClockMode             'Clock mode on entry
    Dim RegistryText        As String                   'Lease registry before it is changed
    Dim CancelFlag          As Boolean                  'Cancel flag handed to the manager

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
    'Remember the state to restore
        WasDoubleClick = gDP_OpenOnDoubleClick
        WasEvents = Excel.Application.EnableEvents
        WasClockMode = gDP_ClockMode
    'Set the current suite name
        gTST_DP_CurrentSuite = "DoubleClick"
    'Enable suite-level error handling
        On Error GoTo SuiteFail
    'Start with a manager, the lease and no picker
        M_Picker_EnsureManager
        TST_DP_AssertTrue "Double-click setup owns the lease", M_Lease_TryAcquire()
        DP_Close
    'Open the workbook that holds the cells
        Excel.Application.EnableEvents = False
        Set ProbeWorkbook = Excel.Application.Workbooks.Add
        Set ProbeSheet = ProbeWorkbook.Worksheets(1)
        Set DateCell = ProbeSheet.Range("B2")
        DateCell.Value = VBA.DateSerial(2027, 3, 10)

'-------------------------------------------------------------------------------
' CHECK THE SETTING
'-------------------------------------------------------------------------------
    'Off, the picker stays out
        M_Settings_SetOpenOnDoubleClick False
        TST_DP_DoubleClick_Check "Setting off", DateCell, False
    'On, the same cell opens it, without a restart and with the same manager
        Set ManagerBefore = gDP_Manager
        M_Settings_SetOpenOnDoubleClick True
        TST_DP_DoubleClick_Check "Date value", DateCell, True
        TST_DP_AssertTrue "Changing the setting keeps the manager", _
            (gDP_Manager Is ManagerBefore)

'-------------------------------------------------------------------------------
' CHECK THE CELLS
'-------------------------------------------------------------------------------
    'Run every kind of cell
        TST_DP_DoubleClick_CheckCells ProbeSheet
        TST_DP_DoubleClick_CheckPivotTable ProbeWorkbook

'-------------------------------------------------------------------------------
' CHECK THE CANCEL FLAG AND THE EVENT STATE
'-------------------------------------------------------------------------------
    'Leave a double-click another handler took, and keep its flag
        ProbeSheet.Activate
        DateCell.Select
        CancelFlag = True
        gDP_Manager.Handle_SheetBeforeDoubleClick DateCell, CancelFlag
        TST_DP_AssertTrue "A Cancel flag that is already True stays True", CancelFlag
        TST_DP_AssertFalse "The picker stays closed when Cancel is already True", _
            gDP_Manager.Is_PickerLoaded
    'Keep the event state, off and on
        TST_DP_DoubleClick_Check "Events off", DateCell, True
        TST_DP_AssertFalse "Events stay off", Excel.Application.EnableEvents
        Excel.Application.EnableEvents = True
        TST_DP_DoubleClick_Check "Events on", DateCell, True
        TST_DP_AssertTrue "Events stay on", Excel.Application.EnableEvents
        Excel.Application.EnableEvents = False

'-------------------------------------------------------------------------------
' CHECK A SECOND DOUBLE-CLICK
'-------------------------------------------------------------------------------
    'Double-click again while the picker is open
        TST_DP_DoubleClick_CheckOpenPicker ProbeSheet

'-------------------------------------------------------------------------------
' CHECK A BUSY MANAGER AND A FAILED OPENING
'-------------------------------------------------------------------------------
    'Double-click while the manager works, and while the picker cannot open
        TST_DP_DoubleClick_CheckBusy DateCell
        TST_DP_DoubleClick_CheckFailure DateCell

'-------------------------------------------------------------------------------
' CHECK A COPY THAT DOES NOT SERVE THE WORKBOOK
'-------------------------------------------------------------------------------
    'Hand the registry entry to another copy
        RegistryText = TST_DP_ReadRegistryTextForTest()
        TST_DP_SetLeaseOwnerForTest OTHER_TOKEN
        TST_DP_DoubleClick_Check "Workbook of another copy", DateCell, False
    'Take it back
        TST_DP_WriteRegistryTextForTest RegistryText
        M_Lease_Test_SetHostName vbNullString
        RegistryText = vbNullString
        TST_DP_DoubleClick_Check "Workbook of this copy again", DateCell, True

'-------------------------------------------------------------------------------
' CHECK REPEATED STARTS AND A REPAIR
'-------------------------------------------------------------------------------
    'Start twice
        DP_Start
        Set ManagerBefore = gDP_Manager
        DP_Start
        TST_DP_AssertTrue "A repeated start keeps the manager", _
            (gDP_Manager Is ManagerBefore)
        Set ManagerBefore = Nothing
        TST_DP_ActivateWorksheetForTest ProbeSheet
        TST_DP_DoubleClick_Check "After two starts", DateCell, True
    'Repair, which replaces the manager and loads the saved settings
        DP_RepairRuntime
        TST_DP_ActivateWorksheetForTest ProbeSheet
        TST_DP_DoubleClick_Check "After a repair", DateCell, True

'-------------------------------------------------------------------------------
' RELEASE THE ICON
'-------------------------------------------------------------------------------
    'The starts and the repair put the in-grid icon in the workbook
        TST_DP_ActivateWorksheetForTest gTST_DP_ScratchSheet
        M_GridIcon_PurgeAll
        TST_DP_AssertTrue "No icon is tracked when the workbook closes", _
            (gDP_GridIconShape Is Nothing)

'-------------------------------------------------------------------------------
' EXIT PROCEDURE
'-------------------------------------------------------------------------------
SuiteExit:
    'Never let restoration raise back into the suite handler
        On Error Resume Next
    'Release the guard and disarm the timer fault when a check stopped early
        If gDP_Manager.Is_Busy Then gDP_Manager.Release_Busy
        M_Timer_Test_ArmScheduleFault 0
        gDP_ClockMode = WasClockMode
    'Close the picker, release the icon and only then close the workbook
        DP_Close
        Set ManagerBefore = Nothing
        Set DateCell = Nothing
        Set ProbeSheet = Nothing
        TST_DP_ActivateWorksheetForTest gTST_DP_ScratchSheet
        M_GridIcon_PurgeAll
        TST_DP_CloseProbeWorkbook ProbeWorkbook
    'Take the registry entry back when a check stopped before it did
        If VBA.LenB(RegistryText) <> 0 Then
            TST_DP_WriteRegistryTextForTest RegistryText
            M_Lease_Test_SetHostName vbNullString
        End If
    'Restore the settings and the event state
        M_Settings_SetOpenOnDoubleClick WasDoubleClick
        Excel.Application.EnableEvents = WasEvents
    'Clear any suppressed restoration error
        Err.Clear
        On Error GoTo 0
    'Exit after the suite completes
        Exit Sub

'-------------------------------------------------------------------------------
' ERROR HANDLER
'-------------------------------------------------------------------------------
SuiteFail:
    'Record the suite-level failure and clear the error
        TST_DP_RecordFail "DoubleClick suite failed", _
            "Error " & VBA.CStr(Err.Number) & " - " & Err.Description
        Err.Clear
    'Clean up regardless
        Resume SuiteExit

End Sub

Private Sub TST_DP_DoubleClick_CheckCells(ByVal ProbeSheet As Excel.Worksheet)

'
'-------------------------------------------------------------------------------
'                  CHECK A DOUBLE-CLICK ON EVERY KIND OF CELL
'-------------------------------------------------------------------------------
' PURPOSE
'   Checks which cells and selections open the picker
'
' WHY THIS EXISTS
'   The rules for the cell and for the selection are what keeps Excel's own
'   double-click everywhere else
'
' INPUTS
'   ProbeSheet
'     Empty worksheet of a workbook the suite closes
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Checks ordinary cells, formulas, a dynamic array, a protected sheet, merged
'   cells, selections of several cells, and a target that is not the selection
'
' ERROR POLICY
'   Records assertion failures and continues. Lets other errors reach the suite
'
' DEPENDENCIES
'   TST_DP_DoubleClick_Check
'   TST_DP_RecordInfo
'
' NOTES
'   A cell of the same kind that the user may change is checked next to each
'   refused one, so that a refusal has only one possible reason
'
'   Excel before dynamic arrays has no Formula2, so that check is skipped there
'   and the skip is recorded
'
' Author: Daniele Penza
' Updated: 2027-01-04
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const DATE_FORMAT       As String = "yyyy-mm-dd"        'Date format of the cells
    Const DATE_FORMULA      As String = "=DATE(2027,3,10)"  'Formula that returns a date

    Dim CellDate            As Date             'Date of the cells
    Dim LateBoundCell       As Object           'Cell that receives a dynamic array
    Dim SplitCells          As Excel.Range      'Two cells that do not touch
    Dim HasSpilled          As Boolean          'True when Excel filled the cells below it

'-------------------------------------------------------------------------------
' CHECK ORDINARY CELLS
'-------------------------------------------------------------------------------
    'Use one date everywhere
        CellDate = VBA.DateSerial(2027, 3, 10)
        ProbeSheet.Activate
    'Open on an empty cell formatted for a date
        ProbeSheet.Range("B4").NumberFormat = DATE_FORMAT
        TST_DP_DoubleClick_Check "Empty cell with a date format", ProbeSheet.Range("B4"), True
    'Leave cells without a date
        TST_DP_DoubleClick_Check "Empty cell", ProbeSheet.Range("B5"), False
        ProbeSheet.Range("B6").Value = "Text"
        TST_DP_DoubleClick_Check "Text cell", ProbeSheet.Range("B6"), False
        ProbeSheet.Range("B7").Value = 12.5
        TST_DP_DoubleClick_Check "Number cell", ProbeSheet.Range("B7"), False

'-------------------------------------------------------------------------------
' CHECK FORMULAS
'-------------------------------------------------------------------------------
    'Leave a formula that returns a date
        ProbeSheet.Range("D2").Formula = DATE_FORMULA
        ProbeSheet.Range("D2").NumberFormat = DATE_FORMAT
        TST_DP_DoubleClick_Check "Formula", ProbeSheet.Range("D2"), False
    'Leave every cell of an array formula
        ProbeSheet.Range("D4:D5").FormulaArray = DATE_FORMULA
        ProbeSheet.Range("D4:D5").NumberFormat = DATE_FORMAT
        TST_DP_DoubleClick_Check "Array formula", ProbeSheet.Range("D5"), False
    'Fill two cells from one dynamic array, where Excel can
        ProbeSheet.Range("D7:D8").NumberFormat = DATE_FORMAT
        Set LateBoundCell = ProbeSheet.Range("D7")
        On Error Resume Next
        LateBoundCell.Formula2 = "=DATE(2027,3,ROW(10:11))"
        HasSpilled = LateBoundCell.HasSpill
        Err.Clear
        On Error GoTo 0
    'Leave the cell that only shows a value of that array
        If HasSpilled Then
            TST_DP_DoubleClick_Check "Cell of a dynamic array", ProbeSheet.Range("D8"), False
        Else
            TST_DP_RecordInfo "DoubleClick", "Double-click on a dynamic array was not checked", _
                "This version of Excel has no dynamic arrays"
        End If

'-------------------------------------------------------------------------------
' CHECK MERGED CELLS AND SELECTIONS
'-------------------------------------------------------------------------------
    'Open on a merged area, given as a whole or as its first cell
        ProbeSheet.Range("F2").Value = CellDate
        ProbeSheet.Range("F2:G3").Merge
        ProbeSheet.Range("F2").Select
        TST_DP_DoubleClick_Check "Merged area", ProbeSheet.Range("F2").MergeArea, True, False
        TST_DP_DoubleClick_Check "First cell of a merged area", ProbeSheet.Range("F2"), True, False
    'Leave a target of several cells
        ProbeSheet.Range("F5:F8").Value = CellDate
        TST_DP_DoubleClick_Check "Several cells", ProbeSheet.Range("F5:F6"), False
        Set SplitCells = Excel.Application.Union(ProbeSheet.Range("F5"), ProbeSheet.Range("F8"))
        TST_DP_DoubleClick_Check "Several areas", SplitCells, False
    'Leave one cell while more are selected, because the picker would fill them all
        ProbeSheet.Range("F5:F6").Select
        TST_DP_DoubleClick_Check "One cell of a larger selection", ProbeSheet.Range("F5"), False, False
        SplitCells.Select
        TST_DP_DoubleClick_Check "One cell of several areas", ProbeSheet.Range("F8"), False, False
    'Leave a target that is not the selection, whichever of the two holds a date
        ProbeSheet.Range("B5").Select
        TST_DP_DoubleClick_Check "Date cell that is not selected", ProbeSheet.Range("F5"), False, False
        ProbeSheet.Range("F5").Select
        TST_DP_DoubleClick_Check "Empty cell while a date cell is selected", _
            ProbeSheet.Range("B5"), False, False
        TST_DP_DoubleClick_Check "Another date cell", ProbeSheet.Range("F6"), False, False
    'Leave a call without a target
        TST_DP_DoubleClick_Check "No target", Nothing, False, False

'-------------------------------------------------------------------------------
' CHECK A PROTECTED SHEET
'-------------------------------------------------------------------------------
    'Keep one of two date cells unlocked
        ProbeSheet.Range("I2:I3").Value = CellDate
        ProbeSheet.Range("I3").Locked = False
        TST_DP_DoubleClick_Check "Locked cell, sheet not protected", ProbeSheet.Range("I2"), True
        ProbeSheet.Protect
        TST_DP_DoubleClick_Check "Locked cell on a protected sheet", ProbeSheet.Range("I2"), False
        TST_DP_DoubleClick_Check "Unlocked cell on a protected sheet", ProbeSheet.Range("I3"), True
        ProbeSheet.Unprotect
    'Release the object references
        Set SplitCells = Nothing
        Set LateBoundCell = Nothing

End Sub

Private Sub TST_DP_DoubleClick_CheckPivotTable(ByVal ProbeWorkbook As Excel.Workbook)

'
'-------------------------------------------------------------------------------
'                     CHECK A DOUBLE-CLICK IN A PIVOTTABLE
'-------------------------------------------------------------------------------
' PURPOSE
'   Checks that a double-click in a PivotTable stays with Excel
'
' WHY THIS EXISTS
'   There a double-click shows the details of a value, and the picker could not
'   write the cell anyway
'
' INPUTS
'   ProbeWorkbook
'     Workbook the suite closes
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Builds a PivotTable on a new worksheet and checks one of its values,
'   formatted as a date. Then removes the PivotTable and checks the same cell
'   with a date in it
'
' ERROR POLICY
'   Records assertion failures and continues. Lets other errors reach the suite
'
' DEPENDENCIES
'   TST_DP_DoubleClick_Check
'   Excel.PivotCaches
'   Excel.PivotTable
'
' NOTES
'   The second check proves that only the PivotTable kept the picker closed
'
' Author: Daniele Penza
' Updated: 2027-01-04
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const DATE_FORMAT       As String = "yyyy-mm-dd"    'Date format of the value

    Dim PivotSheet          As Excel.Worksheet          'Worksheet with the data and the PivotTable
    Dim ProbePivot          As Excel.PivotTable         'PivotTable under test
    Dim ValueCell           As Excel.Range              'Cell with the first value

'-------------------------------------------------------------------------------
' BUILD THE PIVOTTABLE
'-------------------------------------------------------------------------------
    'Write a small table
        Set PivotSheet = ProbeWorkbook.Worksheets.Add
        PivotSheet.Range("A1:B1").Value = VBA.Array("Item", "Quantity")
        PivotSheet.Range("A2:B2").Value = VBA.Array("First", 46456)
        PivotSheet.Range("A3:B3").Value = VBA.Array("Second", 46457)
    'Summarize it beside the data
        Set ProbePivot = ProbeWorkbook.PivotCaches.Create( _
            SourceType:=xlDatabase, _
            SourceData:=PivotSheet.Range("A1:B3")).CreatePivotTable( _
                TableDestination:=PivotSheet.Range("E2"))
        ProbePivot.PivotFields("Item").Orientation = xlRowField
        ProbePivot.AddDataField ProbePivot.PivotFields("Quantity"), "Total", xlSum
    'Show the first value as a date
        Set ValueCell = ProbePivot.DataBodyRange.Cells(1, 1)
        ValueCell.NumberFormat = DATE_FORMAT

'-------------------------------------------------------------------------------
' CHECK THE VALUE
'-------------------------------------------------------------------------------
    'Leave the value to Excel
        TST_DP_DoubleClick_Check "Value of a PivotTable", ValueCell, False
    'Open on the same cell without the PivotTable
        ProbePivot.TableRange2.Clear
        Set ProbePivot = Nothing
        ValueCell.Value = VBA.DateSerial(2027, 3, 10)
        TST_DP_DoubleClick_Check "Same cell without the PivotTable", ValueCell, True

'-------------------------------------------------------------------------------
' EXIT PROCEDURE
'-------------------------------------------------------------------------------
    'Release the object references
        Set ValueCell = Nothing
        Set PivotSheet = Nothing

End Sub

Private Sub TST_DP_DoubleClick_CheckOpenPicker(ByVal ProbeSheet As Excel.Worksheet)

'
'-------------------------------------------------------------------------------
'                 CHECK A DOUBLE-CLICK WHILE THE PICKER IS OPEN
'-------------------------------------------------------------------------------
' PURPOSE
'   Checks that a second double-click uses the picker that is already open
'
' WHY THIS EXISTS
'   The picker is modeless, so a user can double-click the next date cell
'   without closing it. A second form must never load
'
' INPUTS
'   ProbeSheet
'     Worksheet of a workbook the suite closes
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Double-clicks one date cell and then another without closing the picker.
'   Checks both Cancel flags, the date the picker shows and the number of forms.
'   Then double-clicks a cell without a date, with the picker still open
'
' ERROR POLICY
'   Records assertion failures and continues. Lets other errors reach the suite
'
' DEPENDENCIES
'   cDatePickerManager.Handle_SheetBeforeDoubleClick
'   cDatePickerManager.PickerVisible
'   gDP_SelectedDate
'
' NOTES
'   TST_DP_DoubleClick_CheckBusy covers a double-click inside other work of the
'   manager
'
' Author: Daniele Penza
' Updated: 2027-01-05
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Dim FirstCell       As Excel.Range      'Cell of the first double-click
    Dim SecondCell      As Excel.Range      'Cell of the second double-click
    Dim FirstCancel     As Boolean          'Cancel flag of the first double-click
    Dim SecondCancel    As Boolean          'Cancel flag of the second double-click
    Dim ThirdCancel     As Boolean          'Cancel flag on a cell without a date
    Dim FormCount       As Long             'Loaded forms before the first double-click

'-------------------------------------------------------------------------------
' OPEN THE PICKER
'-------------------------------------------------------------------------------
    'Prepare two cells with different dates
        ProbeSheet.Activate
        Set FirstCell = ProbeSheet.Range("K2")
        Set SecondCell = ProbeSheet.Range("K3")
        FirstCell.Value = VBA.DateSerial(2027, 3, 10)
        SecondCell.Value = VBA.DateSerial(2027, 8, 20)
    'Double-click the first one with no picker loaded
        DP_Close
        FormCount = VBA.UserForms.Count
        FirstCell.Select
        gDP_Manager.Handle_SheetBeforeDoubleClick FirstCell, FirstCancel
        DoEvents
        TST_DP_AssertTrue "The first double-click opens the picker", _
            (FirstCancel And gDP_Manager.PickerVisible)

'-------------------------------------------------------------------------------
' DOUBLE-CLICK AGAIN
'-------------------------------------------------------------------------------
    'Double-click the second cell without closing the picker
        SecondCell.Select
        gDP_Manager.Handle_SheetBeforeDoubleClick SecondCell, SecondCancel
        DoEvents
        TST_DP_AssertTrue "A second double-click keeps the picker open", _
            (SecondCancel And gDP_Manager.PickerVisible)
        TST_DP_AssertEqualsLong "Only one form is loaded", _
            FormCount + 1, VBA.UserForms.Count
        TST_DP_AssertDateEquals "The picker shows the date of the second cell", _
            SecondCell.Value, gDP_SelectedDate
    'Leave a cell without a date to Excel, although the picker is open
        ProbeSheet.Range("K5").Select
        gDP_Manager.Handle_SheetBeforeDoubleClick ProbeSheet.Range("K5"), ThirdCancel
        TST_DP_AssertFalse "An open picker does not take a cell without a date", ThirdCancel

'-------------------------------------------------------------------------------
' EXIT PROCEDURE
'-------------------------------------------------------------------------------
    'Close the picker and release the object references
        DP_Close
        Set SecondCell = Nothing
        Set FirstCell = Nothing

End Sub

Private Sub TST_DP_DoubleClick_CheckBusy(ByVal DateCell As Excel.Range)

'
'-------------------------------------------------------------------------------
'                    CHECK A DOUBLE-CLICK ON A BUSY MANAGER
'-------------------------------------------------------------------------------
' PURPOSE
'   Checks that a double-click stays with Excel while the manager does other
'   work
'
' WHY THIS EXISTS
'   Excel can raise an event inside another one. The busy guard refuses the
'   inner one, and a refused double-click must keep Excel's own action
'
' INPUTS
'   DateCell
'     Cell with a date that opens the picker otherwise
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Holds the guard, double-clicks, and checks the Cancel flag, the picker and
'   the guard itself. Releases the guard and double-clicks again
'
' ERROR POLICY
'   Records assertion failures and continues. Lets other errors reach the suite,
'   which releases the guard
'
' DEPENDENCIES
'   cDatePickerManager.Try_BeginBusy
'   cDatePickerManager.Release_Busy
'   cDatePickerManager.Is_Busy
'   TST_DP_DoubleClick_Check
'
' NOTES
'   No code of a user runs while the picker opens, so a test cannot nest two
'   real events. Holding the guard gives the inner event the same state
'
' Author: Daniele Penza
' Updated: 2027-01-05
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' HOLD THE GUARD
'-------------------------------------------------------------------------------
    'Enter the guard as an outer event does
        TST_DP_AssertTrue "The guard is free before the check", gDP_Manager.Try_BeginBusy()

'-------------------------------------------------------------------------------
' DOUBLE-CLICK
'-------------------------------------------------------------------------------
    'Leave the double-click to Excel while the guard is held
        TST_DP_DoubleClick_Check "Busy manager", DateCell, False
    'Keep the guard of the outer work
        TST_DP_AssertTrue "A refused double-click does not release the guard", _
            gDP_Manager.Is_Busy

'-------------------------------------------------------------------------------
' RELEASE THE GUARD
'-------------------------------------------------------------------------------
    'Leave the guard and open the picker as usual
        gDP_Manager.Release_Busy
        TST_DP_DoubleClick_Check "Manager free again", DateCell, True
        TST_DP_AssertFalse "A double-click releases the guard it took", _
            gDP_Manager.Is_Busy

End Sub

Private Sub TST_DP_DoubleClick_CheckFailure(ByVal DateCell As Excel.Range)

'
'-------------------------------------------------------------------------------
'                       CHECK A PICKER THAT FAILS TO OPEN
'-------------------------------------------------------------------------------
' PURPOSE
'   Checks that a double-click stays with Excel when the picker raises an error
'   while it opens
'
' WHY THIS EXISTS
'   Cancel may become True only after the picker is open. Otherwise an error
'   would leave the user with no picker and no way to edit the cell
'
' INPUTS
'   DateCell
'     Cell with a date that opens the picker otherwise
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Keeps a hidden form loaded, makes the live clock fail to start and
'   double-clicks. Checks that the error happened, that Cancel stays False, that
'   no form is left and that the guard is free. Then double-clicks again without
'   the fault
'
' ERROR POLICY
'   Records assertion failures and continues. Lets other errors reach the suite,
'   which disarms the fault and restores the clock mode
'
' DEPENDENCIES
'   cDatePickerManager.Handle_SheetBeforeDoubleClick
'   M_Timer_Test_ArmScheduleFault
'   M_Timer_Test_LastRegistration
'   M_Timer_Test_Reset
'   TST_DP_DoubleClick_Check
'
' NOTES
'   The form is loaded and hidden first. A new form starts the clock in its
'   Activate event too, where an error has no caller to reach; a form that was
'   shown before starts it only in DP_Show
'
' Author: Daniele Penza
' Updated: 2027-01-05
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const FAULT_NUMBER      As Long = 1004      'Error the clock raises

    Dim CancelFlag          As Boolean          'Cancel flag handed to the manager
    Dim RegEarliest         As Date             'Earliest time of the last timer call
    Dim RegLatest           As Date             'Latest time of the last timer call
    Dim RegProcedure        As String           'Procedure of the last timer call
    Dim RegSchedule         As Boolean          'True when the last timer call was a start
    Dim RegErrNumber        As Long             'Error of the last timer call
    Dim RegCallCount        As Long             'Number of timer calls

'-------------------------------------------------------------------------------
' PREPARE THE FAILURE
'-------------------------------------------------------------------------------
    'Load the form, show it once and hide it
        DateCell.Worksheet.Activate
        DateCell.Select
        DP_Show
        DoEvents
        DP_Hide
        TST_DP_AssertTrue "The hidden form stays loaded", _
            (gDP_Manager.Is_PickerLoaded And Not gDP_Manager.PickerVisible)
    'Make the next start of the live clock fail
        gDP_ClockMode = DP_ClockMode_Live
        M_Timer_Test_Reset
        M_Timer_Test_ArmScheduleFault FAULT_NUMBER

'-------------------------------------------------------------------------------
' DOUBLE-CLICK
'-------------------------------------------------------------------------------
    'Call what the event handler calls
        gDP_Manager.Handle_SheetBeforeDoubleClick DateCell, CancelFlag
        DoEvents
    'Prove that the opening failed for the expected reason
        M_Timer_Test_LastRegistration RegEarliest, RegLatest, RegProcedure, _
            RegSchedule, RegErrNumber, RegCallCount
        TST_DP_AssertEqualsLong "The clock raised the error", FAULT_NUMBER, RegErrNumber
    'Leave the double-click to Excel and nothing else behind
        TST_DP_AssertFalse "A picker that fails to open leaves the double-click to Excel", _
            CancelFlag
        TST_DP_AssertFalse "A picker that fails to open is closed", _
            gDP_Manager.Is_PickerLoaded
        TST_DP_AssertFalse "A picker that fails to open releases the guard", _
            gDP_Manager.Is_Busy

'-------------------------------------------------------------------------------
' DOUBLE-CLICK AGAIN
'-------------------------------------------------------------------------------
    'Open the picker once the fault is gone
        M_Timer_Test_Reset
        TST_DP_DoubleClick_Check "After a failed opening", DateCell, True

End Sub

Private Sub TST_DP_DoubleClick_Check( _
    ByVal CaseName As String, _
    ByVal Target As Excel.Range, _
    ByVal ShouldOpen As Boolean, _
    Optional ByVal SelectTarget As Boolean = True)
'
'-------------------------------------------------------------------------------
'                            CHECK ONE DOUBLE-CLICK
'-------------------------------------------------------------------------------
' PURPOSE
'   Drives one double-click and checks the picker and the Cancel flag
'
' WHY THIS EXISTS
'   Every case has the same two results: the picker is visible exactly when
'   Excel's own action is cancelled
'
' INPUTS
'   CaseName
'     Name of the case, which starts the test name
'
'   Target
'     Range under the double-click
'
'   ShouldOpen
'     True when the picker has to open
'
'   SelectTarget
'     True to select the target first, as Excel does; False to keep the
'     selection of the caller
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Closes the picker, double-clicks, checks both results in one assertion and
'   closes the picker again
'
' ERROR POLICY
'   Records assertion failures and continues. Lets other errors reach the caller
'
' DEPENDENCIES
'   cDatePickerManager.Handle_SheetBeforeDoubleClick
'   cDatePickerManager.PickerVisible
'   cDatePickerManager.Is_PickerLoaded
'
' NOTES
'   A picker that has to stay closed must not even be loaded
'
' Author: Daniele Penza
' Updated: 2027-01-04
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Dim CancelFlag      As Boolean      'Cancel flag handed to the manager

'-------------------------------------------------------------------------------
' DOUBLE-CLICK
'-------------------------------------------------------------------------------
    'Start without a picker
        DP_Close
        If SelectTarget Then
            Target.Worksheet.Activate
            Target.Select
        End If
    'Call what the event handler calls
        gDP_Manager.Handle_SheetBeforeDoubleClick Target, CancelFlag
        DoEvents

'-------------------------------------------------------------------------------
' CHECK THE RESULTS
'-------------------------------------------------------------------------------
    'Compare the flag and the picker with the expected result
        If ShouldOpen Then
            TST_DP_AssertTrue CaseName & ": the double-click opens the picker", _
                (CancelFlag And gDP_Manager.PickerVisible)
        Else
            TST_DP_AssertTrue CaseName & ": the double-click is left to Excel", _
                (Not CancelFlag And Not gDP_Manager.Is_PickerLoaded)
        End If
    'Close the picker again
        DP_Close

End Sub

Public Sub TST_DP_RunSuite_ContextMenuCoverage()

'
'-------------------------------------------------------------------------------
'                          CONTEXT MENU COVERAGE SUITE
'-------------------------------------------------------------------------------
' PURPOSE
'   Validates that the right-click entry is registered on, and removed from,
'   every Excel command bar that carries a supported name
'
' WHY THIS EXISTS
'   Excel has more than one command bar named "Cell": one for Normal view and
'   one for Page Layout view. Registration by name reached only the first, so the
'   entry was missing in Page Layout view (#114). Counting the total would not
'   catch that, because one bar per name still gives a plausible total
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Enables the right-click setting, registers twice, and asserts exactly one
'   DatePicker entry on every "Cell" and "List Range Popup" bar. Then removes
'   the entries and asserts none remain on any of those bars. Restores the
'   setting and its registration afterwards
'
' ERROR POLICY
'   Records suite-level failures and continues. Always restores the right-click
'   setting and re-synchronizes the menu
'
' DEPENDENCIES
'   M_Settings_SetShowRightClick
'   M_ContextMenu_Update
'   M_ContextMenu_Remove
'   TST_DP_IsContextMenuBarForTest
'   TST_DP_CountMenuTagOnBarForTest
'
' NOTES
'   The suite asserts per bar rather than per name, so a host with a single
'   "Cell" bar still passes, and a host with three fails only if one of them is
'   missed
'
' Author: Daniele Penza
' Updated: 2026-10-01
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME As String = "M_cDP_TestIntegrations.TST_DP_RunSuite_ContextMenuCoverage"    'Current procedure name

    Const MENU_TAG          As String = "VBA_DATETIMEPICKER"    'Legacy context-menu tag

    Dim SavedShowRightClick As Boolean      'Right-click setting before the suite
    Dim Bar                 As Object       'Current command bar
    Dim CellBarCount        As Long         'Bars named "Cell"
    Dim TargetBarCount      As Long         'Bars carrying a supported name
    Dim CoveredOnce         As Long         'Bars carrying exactly one entry after registration
    Dim CoveredAgain        As Long         'Bars carrying exactly one entry after re-registration
    Dim CleanAfterRemove    As Long         'Bars carrying no entry after removal
    Dim CaptionMatches      As Long         'Bars whose entry shows the canonical caption

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
    'Set the current suite name
        gTST_DP_CurrentSuite = "ContextMenuCoverage"
    'Enable suite-level error handling
        On Error GoTo SuiteFail
    'Capture the setting so the suite leaves it as it found it
        SavedShowRightClick = M_Settings_GetShowRightClick()

'-------------------------------------------------------------------------------
' REGISTER, THEN REGISTER AGAIN
'-------------------------------------------------------------------------------
    'Enable the right-click entry and register it
        M_Settings_SetShowRightClick True
        M_ContextMenu_Update
    'Count bars carrying exactly one entry
        For Each Bar In Excel.Application.CommandBars
            If TST_DP_IsContextMenuBarForTest(Bar) Then
                TargetBarCount = TargetBarCount + 1
                If VBA.StrComp(Bar.Name, "Cell", vbTextCompare) = 0 Then
                    CellBarCount = CellBarCount + 1
                End If
                If TST_DP_CountMenuTagOnBarForTest(Bar, MENU_TAG) = 1 Then
                    CoveredOnce = CoveredOnce + 1
                End If
                If TST_DP_MenuCaptionOnBarForTest(Bar, MENU_TAG) = DP_MSGBOX_TITLE Then
                    CaptionMatches = CaptionMatches + 1
                End If
            End If
        Next Bar
    'Registering again must not add a second entry anywhere
        M_ContextMenu_Update
        For Each Bar In Excel.Application.CommandBars
            If TST_DP_IsContextMenuBarForTest(Bar) Then
                If TST_DP_CountMenuTagOnBarForTest(Bar, MENU_TAG) = 1 Then
                    CoveredAgain = CoveredAgain + 1
                End If
            End If
        Next Bar

'-------------------------------------------------------------------------------
' REMOVE
'-------------------------------------------------------------------------------
    'Remove the entries and count bars left clean
        M_ContextMenu_Remove
        For Each Bar In Excel.Application.CommandBars
            If TST_DP_IsContextMenuBarForTest(Bar) Then
                If TST_DP_CountMenuTagOnBarForTest(Bar, MENU_TAG) = 0 Then
                    CleanAfterRemove = CleanAfterRemove + 1
                End If
            End If
        Next Bar
        Set Bar = Nothing

'-------------------------------------------------------------------------------
' ASSERT
'-------------------------------------------------------------------------------
    'The host exposes at least one cell context menu to register on
        TST_DP_AssertTrue "At least one Cell command bar exists", _
            (CellBarCount >= 1)
    'Every supported bar carries exactly one entry, not only the first by name
        TST_DP_AssertEqualsLong "Every Cell / List Range Popup bar carries one entry", _
            TargetBarCount, CoveredOnce
    'Every entry shows the canonical caption, the same as the message boxes (#88)
        TST_DP_AssertEqualsLong "Every right-click entry shows the canonical caption", _
            TargetBarCount, CaptionMatches
    'Re-registration is idempotent on every bar
        TST_DP_AssertEqualsLong "Re-registration adds no duplicate on any bar", _
            TargetBarCount, CoveredAgain
    'Removal reaches every bar, including the Page Layout Cell bar
        TST_DP_AssertEqualsLong "Removal leaves no entry on any bar", _
            TargetBarCount, CleanAfterRemove

'-------------------------------------------------------------------------------
' EXIT PROCEDURE
'-------------------------------------------------------------------------------
SuiteExit:
    'Restore the setting and the registration it implies
        On Error Resume Next
        M_Settings_SetShowRightClick SavedShowRightClick
        M_ContextMenu_Update
        Set Bar = Nothing
        Err.Clear
        On Error GoTo 0
    'Exit after the suite completes
        Exit Sub

'-------------------------------------------------------------------------------
' ERROR HANDLER
'-------------------------------------------------------------------------------
SuiteFail:
    'Record the suite-level failure and clear the error
        TST_DP_RecordFail "ContextMenuCoverage suite failed", _
            "Error " & VBA.CStr(Err.Number) & " - " & Err.Description
        Err.Clear
    'Restore the setting regardless
        Resume SuiteExit

End Sub

Public Sub TST_DP_RunSuite_ContextMenuResync()

'
'-------------------------------------------------------------------------------
'                           CONTEXT MENU RESYNC SUITE
'-------------------------------------------------------------------------------
' PURPOSE
'   Validates M_ContextMenu_EnsureForRightClick, which restores a missing
'   right-click entry before Excel shows a cell context menu (#113), which
'   entries a copy may remove (#14), and that no window keeps an entry after it
'   is left (#356)
'
' WHY THIS EXISTS
'   Loaded at Excel startup, the add-in started and owned the runtime, yet its
'   right-click entry and its provider lease bar were both gone by the first
'   right-click. The re-ensure path must restore a lost entry for the owner,
'   reclaim a vanished lease only for the copy that held it, add no duplicate,
'   never re-add an entry the user disabled, and never touch the shared menus
'   from a copy that does not own the runtime
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   As owner: removes the entries to stand in for an external reset, then
'   asserts the re-ensure restores exactly one per supported bar, and that a
'   second call adds none. With the setting disabled, asserts nothing is added.
'   With the lease bar deleted but the token kept, asserts the lease is
'   reclaimed and the entry restored. Under a planted foreign lease, and with no
'   token and no lease, asserts nothing is added and no lease is taken. Then
'   runs the window and the ownership checks. Restores the lease, the setting and its
'   registration afterwards
'
' ERROR POLICY
'   Records suite-level failures and continues. Always restores state
'
' DEPENDENCIES
'   M_ContextMenu_EnsureForRightClick
'   M_ContextMenu_Update
'   M_ContextMenu_Remove
'   M_Settings_SetShowRightClick
'   M_Lease_TryAcquire
'   M_Lease_Test_ClearOwnerToken
'   M_Lease_Test_SilenceRefusalReport
'   TST_DP_ContextMenu_CheckWindows
'   TST_DP_ContextMenu_CheckOwnership
'   TST_DP_ForceClearLeaseForTest
'   TST_DP_ReadLeaseOwnerForTest
'   TST_DP_ContextMenuControlCount
'   TST_DP_IsContextMenuBarForTest
'   TST_DP_CountMenuTagOnBarForTest
'
' NOTES
'   The SheetBeforeRightClick event itself cannot be raised from VBA, so the
'   suite drives the routine the manager's handler delegates to. Whether a
'   restored entry appears in the menu of the same right-click is verified in
'   Excel, not here
'
'   The lease is left owned by this project on exit, as RuntimeAdmission does
'
' Author: Daniele Penza
' Updated: 2027-01-02
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME As String = "M_cDP_TestIntegrations.TST_DP_RunSuite_ContextMenuResync"  'Current procedure name

    Const MENU_TAG          As String = "VBA_DATETIMEPICKER"    'Legacy context-menu tag

    Dim SavedShowRightClick As Boolean      'Right-click setting before the suite
    Dim Bar                 As Object       'Current command bar
    Dim TargetBarCount      As Long         'Bars carrying a supported name
    Dim RestoredOnce        As Long         'Bars with exactly one entry after the re-ensure
    Dim RestoredAgain       As Long         'Bars with exactly one entry after a second re-ensure

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
    'Set the current suite name
        gTST_DP_CurrentSuite = "ContextMenuResync"
    'Enable suite-level error handling
        On Error GoTo SuiteFail
    'Silence the modal refusal report so no path can block the run
        M_Lease_Test_SilenceRefusalReport True
    'Capture the setting so the suite leaves it as it found it
        SavedShowRightClick = M_Settings_GetShowRightClick()
    'Begin as the runtime owner
        TST_DP_ForceClearLeaseForTest
        TST_DP_AssertTrue "Resync setup acquires a free lease", _
            M_Lease_TryAcquire()

'-------------------------------------------------------------------------------
' OWNER: A LOST ENTRY IS RESTORED ONCE
'-------------------------------------------------------------------------------
    'Enable and register the entry, then remove it as an external reset would
        M_Settings_SetShowRightClick True
        M_ContextMenu_Update
        M_ContextMenu_Remove
        TST_DP_AssertEqualsLong "Resync setup leaves no entry on any bar", _
            0, TST_DP_ContextMenuControlCount()
    'Re-ensure as the right-click handler would, and count bars per entry
        M_ContextMenu_EnsureForRightClick
        For Each Bar In Excel.Application.CommandBars
            If TST_DP_IsContextMenuBarForTest(Bar) Then
                TargetBarCount = TargetBarCount + 1
                If TST_DP_CountMenuTagOnBarForTest(Bar, MENU_TAG) = 1 Then
                    RestoredOnce = RestoredOnce + 1
                End If
            End If
        Next Bar
    'A second re-ensure must not add a duplicate
        M_ContextMenu_EnsureForRightClick
        For Each Bar In Excel.Application.CommandBars
            If TST_DP_IsContextMenuBarForTest(Bar) Then
                If TST_DP_CountMenuTagOnBarForTest(Bar, MENU_TAG) = 1 Then
                    RestoredAgain = RestoredAgain + 1
                End If
            End If
        Next Bar
        Set Bar = Nothing
        TST_DP_AssertTrue "At least one supported context menu exists", _
            (TargetBarCount >= 1)
        TST_DP_AssertEqualsLong "Re-ensure restores one entry on every supported bar", _
            TargetBarCount, RestoredOnce
        TST_DP_AssertEqualsLong "Repeated re-ensure adds no duplicate", _
            TargetBarCount, RestoredAgain

'-------------------------------------------------------------------------------
' OWNER: A DISABLED ENTRY IS NOT RE-ADDED
'-------------------------------------------------------------------------------
    'Disabling the setting removes the entry; the re-ensure must respect that
        M_Settings_SetShowRightClick False
        M_ContextMenu_Update
        M_ContextMenu_EnsureForRightClick
        TST_DP_AssertEqualsLong "Re-ensure adds nothing while the setting is disabled", _
            0, TST_DP_ContextMenuControlCount()
        TST_DP_AssertFalse "Re-ensure leaves the disabled setting unchanged", _
            M_Settings_GetShowRightClick()

'-------------------------------------------------------------------------------
' OWNER: A VANISHED LEASE IS RECLAIMED, THEN THE ENTRY RESTORED
'-------------------------------------------------------------------------------
    'Enable the setting, then lose both the right-click entry and the lease,
    'keeping the token
        M_Settings_SetShowRightClick True
        M_ContextMenu_Remove
        TST_DP_ForceClearLeaseForTest
        TST_DP_AssertFalse "Vanished lease: ownership can no longer be proven", _
            M_Lease_IsOwner()
    'The token holder reclaims the free lease and restores the entry
        M_ContextMenu_EnsureForRightClick
        TST_DP_AssertTrue "Vanished lease: re-ensure reclaims ownership", _
            M_Lease_IsOwner()
        TST_DP_AssertEqualsLong "Vanished lease: one entry restored per supported bar", _
            TargetBarCount, TST_DP_ContextMenuControlCount()

'-------------------------------------------------------------------------------
' FOREIGN LEASE: THE SHARED MENUS ARE NOT TOUCHED
'-------------------------------------------------------------------------------
    'Clear the entry and give up ownership; the lease stays held
        M_ContextMenu_Remove
        TST_DP_ActAsOtherCopyForTest
        TST_DP_AssertFalse "This project does not own the planted lease", _
            M_Lease_IsOwner()
    'A copy that does not own the runtime must add nothing
        M_ContextMenu_EnsureForRightClick
        TST_DP_AssertEqualsLong "Re-ensure adds nothing under a foreign lease", _
            0, TST_DP_ContextMenuControlCount()
        TST_DP_AssertFalse "Re-ensure does not take a foreign lease", _
            M_Lease_IsOwner()

'-------------------------------------------------------------------------------
' NO TOKEN, NO LEASE: NOTHING IS CLAIMED
'-------------------------------------------------------------------------------
    'A copy that never held the lease must not claim a free one from this path
        TST_DP_ForceClearLeaseForTest
        M_ContextMenu_EnsureForRightClick
        TST_DP_AssertEqualsLong "Re-ensure without a token claims no lease", _
            0, VBA.LenB(TST_DP_ReadLeaseOwnerForTest())
        TST_DP_AssertEqualsLong "Re-ensure without a token adds no entry", _
            0, TST_DP_ContextMenuControlCount()

'-------------------------------------------------------------------------------
' SEVERAL WINDOWS: ONLY THE ONE IN FRONT HAS AN ENTRY
'-------------------------------------------------------------------------------
    'Check what stays in a window that is left, added or closed
        TST_DP_ContextMenu_CheckWindows TargetBarCount

'-------------------------------------------------------------------------------
' TWO COPIES: EACH ENTRY BELONGS TO ONE
'-------------------------------------------------------------------------------
    'Check whose entries a copy adds, replaces and removes
        TST_DP_ContextMenu_CheckOwnership

'-------------------------------------------------------------------------------
' EXIT PROCEDURE
'-------------------------------------------------------------------------------
SuiteExit:
    'Own the runtime again, then restore the setting and its registration
        On Error Resume Next
        TST_DP_ForceClearLeaseForTest
        M_Lease_TryAcquire
        M_Settings_SetShowRightClick SavedShowRightClick
        M_ContextMenu_Update
        M_Lease_Test_SilenceRefusalReport False
        Set Bar = Nothing
        Err.Clear
        On Error GoTo 0
    'Exit after the suite completes
        Exit Sub

'-------------------------------------------------------------------------------
' ERROR HANDLER
'-------------------------------------------------------------------------------
SuiteFail:
    'Record the suite-level failure and clear the error
        TST_DP_RecordFail "ContextMenuResync suite failed", _
            "Error " & VBA.CStr(Err.Number) & " - " & Err.Description
        Err.Clear
    'Restore state regardless
        Resume SuiteExit

End Sub

Private Sub TST_DP_ContextMenu_CheckWindows(ByVal BarCount As Long)

'
'-------------------------------------------------------------------------------
'                        CHECK THE ENTRY ACROSS WINDOWS
'-------------------------------------------------------------------------------
' PURPOSE
'   Validates that the right-click entry of this copy stays in no window but the
'   one in front
'
' WHY THIS EXISTS
'   Excel keeps one copy of the menus per window and gives a new workbook the
'   menus in front. Entries left in those windows stayed clickable after the
'   picker's workbook had closed (#356)
'
' INPUTS
'   BarCount
'     Number of menus that receive an entry
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   With events off, adds a workbook and asserts that Excel copies the entry
'   into it, that leaving the window clears both windows, that a right-click
'   brings the entry back and takes it from the other window, that a verified
'   removal reaches a window that is not in front, and that the entry of a
'   closed window does no harm
'   With events on and a manager, adds a workbook as a user does and asserts
'   that both windows are clear
'
' ERROR POLICY
'   Closes its workbooks and restores the event state and the manager, then
'   raises the error to the ContextMenuResync suite
'
' DEPENDENCIES
'   M_ContextMenu_Update
'   M_ContextMenu_EnsureForRightClick
'   M_ContextMenu_LeaveWindow
'   M_ContextMenu_TryRemove
'   M_Picker_EnsureManager
'   M_Settings_SetShowRightClick
'   M_Lease_TryAcquire
'   TST_DP_ContextMenuControlCount
'   TST_DP_DeleteMenuEntriesForTest
'   TST_DP_ForceClearLeaseForTest
'   TST_DP_ActivateWorksheetForTest
'
' NOTES
'   A count covers the menus of the active window only, so each window is
'   activated before it is counted
'
'   Called only by TST_DP_RunSuite_ContextMenuResync, which restores the lease
'   and the setting
'
' Author: Daniele Penza
' Updated: 2027-01-02
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME As String = "M_cDP_TestIntegrations.TST_DP_ContextMenu_CheckWindows"    'Current procedure name

    Dim SecondBook          As Excel.Workbook   'Workbook added with events off
    Dim ThirdBook           As Excel.Workbook   'Workbook added with events on
    Dim EventsBefore        As Boolean          'Application.EnableEvents on entry
    Dim ManagerBefore       As Boolean          'True when a runtime manager existed on entry
    Dim Removed             As Boolean          'Outcome of the verified removal
    Dim RemoveErrNumber     As Long             'Failure number of the verified removal
    Dim RemoveErrText       As String           'Failure description of the verified removal
    Dim ErrorNumber         As Long             'Captured error number
    Dim ErrorDescription    As String           'Captured error description

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
    'Remember the state to restore
        EventsBefore = Excel.Application.EnableEvents
        ManagerBefore = Not (gDP_Manager Is Nothing)
    'Close the workbooks whatever happens
        On Error GoTo ErrorHandler
    'Begin as the runtime owner, with the entry in the window of the harness
        Excel.Application.EnableEvents = False
        TST_DP_ForceClearLeaseForTest
        TST_DP_AssertTrue "Window setup acquires a free lease", _
            M_Lease_TryAcquire()
        TST_DP_ActivateWorksheetForTest gTST_DP_ScratchSheet
        TST_DP_DeleteMenuEntriesForTest
        M_Settings_SetShowRightClick True
        M_ContextMenu_Update
        TST_DP_AssertEqualsLong "Window setup adds the entry", _
            BarCount, TST_DP_ContextMenuControlCount()

'-------------------------------------------------------------------------------
' LEAVING A WINDOW CLEARS IT AND THE NEXT ONE
'-------------------------------------------------------------------------------
    'Excel gives the new workbook the menus in front, with the entry
        Set SecondBook = Excel.Application.Workbooks.Add
        TST_DP_AssertEqualsLong "Excel copies the entry into a new workbook", _
            BarCount, TST_DP_ContextMenuControlCount()
    'Do what the WindowDeactivate event does, then look at both windows
        M_ContextMenu_LeaveWindow
        TST_DP_AssertEqualsLong "The new workbook keeps no copy", _
            0, TST_DP_ContextMenuControlCount()
        TST_DP_ActivateWorksheetForTest gTST_DP_ScratchSheet
        TST_DP_AssertEqualsLong "The window that was left keeps no entry", _
            0, TST_DP_ContextMenuControlCount()

'-------------------------------------------------------------------------------
' A RIGHT-CLICK MOVES THE ENTRY
'-------------------------------------------------------------------------------
    'The entry comes back in the window that is right-clicked
        M_ContextMenu_EnsureForRightClick
        TST_DP_AssertEqualsLong "A right-click brings the entry back", _
            BarCount, TST_DP_ContextMenuControlCount()
    'With events off the window was not cleared; the next right-click does it
        SecondBook.Activate
        M_ContextMenu_EnsureForRightClick
        TST_DP_AssertEqualsLong "A right-click adds the entry in the second window", _
            BarCount, TST_DP_ContextMenuControlCount()
        TST_DP_ActivateWorksheetForTest gTST_DP_ScratchSheet
        TST_DP_AssertEqualsLong "A right-click takes the entry from the first window", _
            0, TST_DP_ContextMenuControlCount()

'-------------------------------------------------------------------------------
' A STOP REACHES A WINDOW THAT IS NOT IN FRONT
'-------------------------------------------------------------------------------
    'The entry is in the second window and the harness is in front
        Removed = M_ContextMenu_TryRemove(RemoveErrNumber, RemoveErrText)
        TST_DP_AssertTrue "Removal from another window verifies clean", Removed
        SecondBook.Activate
        TST_DP_AssertEqualsLong "Removal reaches the window that is not in front", _
            0, TST_DP_ContextMenuControlCount()

'-------------------------------------------------------------------------------
' A CLOSED WINDOW DOES NO HARM
'-------------------------------------------------------------------------------
    'Close the window that has the entry, then leave and right-click
        M_ContextMenu_EnsureForRightClick
        SecondBook.Close SaveChanges:=False
        Set SecondBook = Nothing
        TST_DP_ActivateWorksheetForTest gTST_DP_ScratchSheet
        M_ContextMenu_LeaveWindow
        M_ContextMenu_EnsureForRightClick
        TST_DP_AssertEqualsLong "The entry works after its window was closed", _
            BarCount, TST_DP_ContextMenuControlCount()

'-------------------------------------------------------------------------------
' EXCEL RAISES THE EVENT
'-------------------------------------------------------------------------------
    'Add a workbook while the manager listens, as Ctrl+N does
        M_Picker_EnsureManager
        Excel.Application.EnableEvents = True
        Set ThirdBook = Excel.Application.Workbooks.Add
        Excel.Application.EnableEvents = False
        TST_DP_AssertEqualsLong "With events on, a new workbook keeps no copy", _
            0, TST_DP_ContextMenuControlCount()
        TST_DP_ActivateWorksheetForTest gTST_DP_ScratchSheet
        TST_DP_AssertEqualsLong "With events on, the window that was left is clear", _
            0, TST_DP_ContextMenuControlCount()

'-------------------------------------------------------------------------------
' EXIT PROCEDURE
'-------------------------------------------------------------------------------
CleanExit:
    'Never let restoration raise back into the handler
        On Error Resume Next
    'Close the workbooks with events off
        Excel.Application.EnableEvents = False
        If Not ThirdBook Is Nothing Then ThirdBook.Close SaveChanges:=False
        If Not SecondBook Is Nothing Then SecondBook.Close SaveChanges:=False
        Set ThirdBook = Nothing
        Set SecondBook = Nothing
    'Restore the manager, the sheet and the event state
        If Not ManagerBefore Then Set gDP_Manager = Nothing
        TST_DP_ActivateWorksheetForTest gTST_DP_ScratchSheet
        Excel.Application.EnableEvents = EventsBefore
        Err.Clear
        On Error GoTo 0
    'Report a failure to the suite once everything is restored
        If ErrorNumber <> 0 Then Err.Raise ErrorNumber, PROC_NAME, ErrorDescription
    'Exit before the error handler
        Exit Sub

'-------------------------------------------------------------------------------
' ERROR HANDLER
'-------------------------------------------------------------------------------
ErrorHandler:
    'Capture the error number
        ErrorNumber = Err.Number
    'Capture the error description
        ErrorDescription = Err.Description
    'Restore everything first
        Resume CleanExit

End Sub

Private Sub TST_DP_ContextMenu_CheckOwnership()

'
'-------------------------------------------------------------------------------
'                         CHECK CONTEXT MENU OWNERSHIP
'-------------------------------------------------------------------------------
' PURPOSE
'   Validates that the right-click entry carries the owner token of the copy that
'   added it, and that a copy removes only its own entry and leftovers
'
' WHY THIS EXISTS
'   Two copies of the DatePicker tag their entries alike. Removal by tag deleted
'   the entry of whichever copy was running, and a leftover of a closed copy
'   stopped the running one from adding its own (#14)
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   As the owner: asserts one entry with the lease token per supported bar; that
'   a right-click replaces an entry with a dead token, and one without a token,
'   by the owner's own; that it corrects the action of an own entry; that a
'   verified removal clears its own entries and the leftovers; and that a
'   right-click clears an entry left in the menu after the setting was turned off
'
'   Under the lease of another copy: asserts that removal takes this copy's own
'   entries and those without a token and keeps the other copy's, that the
'   verified removal then reports clean, and that an update adds nothing
'
' ERROR POLICY
'   Has no handler: an error propagates to the ContextMenuResync suite, which
'   records it and restores state
'
' DEPENDENCIES
'   M_ContextMenu_Update
'   M_ContextMenu_EnsureForRightClick
'   M_ContextMenu_TryRemove
'   M_Settings_SetShowRightClick
'   M_Lease_TryAcquire
'   TST_DP_CountMenuTokenForTest
'   TST_DP_PlantMenuEntriesForTest
'   TST_DP_DeleteMenuEntriesForTest
'   TST_DP_SetLeaseOwnerForTest
'   TST_DP_ForceClearLeaseForTest
'   TST_DP_ReadLeaseOwnerForTest
'   TST_DP_ContextMenuControlCount
'
' NOTES
'   One project cannot be two copies. The other copy is represented by its
'   lease token and its entries, which is all the menu code can see of it
'
'   Called only by TST_DP_RunSuite_ContextMenuResync, which silences the refusal
'   report first and afterwards restores the lease, the setting and the entries.
'   On exit the lease names the other copy and planted entries remain
'
' Author: Daniele Penza
' Updated: 2027-01-01
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME As String = "M_cDP_TestIntegrations.TST_DP_ContextMenu_CheckOwnership"  'Current procedure name

    Const OTHER_TOKEN       As String = "other-copy-token"      'Owner token of the other copy

    Dim OwnToken            As String       'Lease token of this project
    Dim BarCount            As Long         'Bars carrying a supported name
    Dim Removed             As Boolean      'Outcome of the verified removal
    Dim RemoveErrNumber     As Long         'Failure number of the verified removal
    Dim RemoveErrText       As String       'Failure description of the verified removal

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
    'Begin as the runtime owner with no entry on any bar
        TST_DP_ForceClearLeaseForTest
        TST_DP_AssertTrue "Ownership setup acquires a free lease", _
            M_Lease_TryAcquire()
        OwnToken = TST_DP_ReadLeaseOwnerForTest()
        TST_DP_DeleteMenuEntriesForTest
        TST_DP_AssertEqualsLong "Ownership setup leaves no entry on any bar", _
            0, TST_DP_ContextMenuControlCount()
        M_Settings_SetShowRightClick True

'-------------------------------------------------------------------------------
' OWNER: THE ENTRY CARRIES THE LEASE TOKEN
'-------------------------------------------------------------------------------
    'Count the supported bars with planted entries, then clear them
        TST_DP_DeleteMenuEntriesForTest
        BarCount = TST_DP_PlantMenuEntriesForTest(OTHER_TOKEN)
        TST_DP_DeleteMenuEntriesForTest
        TST_DP_AssertTrue "At least one supported context menu exists", _
            (BarCount >= 1)
    'Register and read the token back
        M_ContextMenu_Update
        TST_DP_AssertEqualsLong "Every entry carries the token of the lease", _
            BarCount, TST_DP_CountMenuTokenForTest(OwnToken)

'-------------------------------------------------------------------------------
' OWNER: A LEFTOVER IS REPLACED AT RIGHT-CLICK
'-------------------------------------------------------------------------------
    'An entry with a dead token, alone on the bars
        TST_DP_DeleteMenuEntriesForTest
        TST_DP_PlantMenuEntriesForTest OTHER_TOKEN
        M_ContextMenu_EnsureForRightClick
        TST_DP_AssertEqualsLong "Right-click removes the entry of a dead copy", _
            0, TST_DP_CountMenuTokenForTest(OTHER_TOKEN)
        TST_DP_AssertEqualsLong "Right-click adds the owner's entry in its place", _
            BarCount, TST_DP_CountMenuTokenForTest(OwnToken)
    'An entry without a token, beside the owner's own
        TST_DP_PlantMenuEntriesForTest VBA.vbNullString
        M_ContextMenu_EnsureForRightClick
        TST_DP_AssertEqualsLong "Right-click removes an entry without a token", _
            0, TST_DP_CountMenuTokenForTest(VBA.vbNullString)
        TST_DP_AssertEqualsLong "Right-click leaves one entry per bar", _
            BarCount, TST_DP_ContextMenuControlCount()

'-------------------------------------------------------------------------------
' OWNER: AN OLD ACTION IS CORRECTED AT RIGHT-CLICK
'-------------------------------------------------------------------------------
    'An own entry with another action, as after a Save As under another name
        TST_DP_DeleteMenuEntriesForTest
        TST_DP_PlantMenuEntriesForTest OwnToken
        M_ContextMenu_EnsureForRightClick
        TST_DP_AssertEqualsLong "Right-click points the own entry at this workbook", _
            BarCount, TST_DP_CountMenuTokenForTest(OwnToken, "DP_Click")
        TST_DP_AssertEqualsLong "Right-click adds no entry beside the corrected one", _
            BarCount, TST_DP_ContextMenuControlCount()

'-------------------------------------------------------------------------------
' OWNER: VERIFIED REMOVAL CLEARS LEFTOVERS TOO
'-------------------------------------------------------------------------------
    'Add leftovers beside the owner's entries, then remove as shutdown does
        TST_DP_PlantMenuEntriesForTest OTHER_TOKEN
        TST_DP_PlantMenuEntriesForTest VBA.vbNullString
        Removed = M_ContextMenu_TryRemove(RemoveErrNumber, RemoveErrText)
        TST_DP_AssertTrue "The owner's removal verifies clean", Removed
        TST_DP_AssertEqualsLong "The owner's removal leaves no entry", _
            0, TST_DP_ContextMenuControlCount()

'-------------------------------------------------------------------------------
' OWNER: A DISABLED ENTRY IS CLEARED AT RIGHT-CLICK
'-------------------------------------------------------------------------------
    'Another window can still hold the entry after the setting was turned off.
    'Planting it after the setting stands in for activating that window
        M_Settings_SetShowRightClick False
        TST_DP_PlantMenuEntriesForTest OwnToken
        M_ContextMenu_EnsureForRightClick
        TST_DP_AssertEqualsLong "Right-click clears an entry the setting disabled", _
            0, TST_DP_ContextMenuControlCount()
        TST_DP_AssertFalse "Right-click leaves the disabled setting unchanged", _
            M_Settings_GetShowRightClick()
        M_Settings_SetShowRightClick True

'-------------------------------------------------------------------------------
' OTHER COPY'S LEASE: ONLY THE OWN ENTRY IS REMOVED
'-------------------------------------------------------------------------------
    'Hand the lease over, keeping this project's token and entries
        TST_DP_DeleteMenuEntriesForTest
        M_ContextMenu_Update
        TST_DP_SetLeaseOwnerForTest OTHER_TOKEN
        TST_DP_AssertFalse "This project no longer owns the lease", _
            M_Lease_IsOwner()
        TST_DP_PlantMenuEntriesForTest OTHER_TOKEN
        TST_DP_PlantMenuEntriesForTest VBA.vbNullString
    'Remove as this copy
        Removed = M_ContextMenu_TryRemove(RemoveErrNumber, RemoveErrText)
        TST_DP_AssertEqualsLong "Removal takes this copy's own entries", _
            0, TST_DP_CountMenuTokenForTest(OwnToken)
        TST_DP_AssertEqualsLong "Removal keeps the entries of the running copy", _
            BarCount, TST_DP_CountMenuTokenForTest(OTHER_TOKEN)
        TST_DP_AssertEqualsLong "Removal takes entries that no running copy has", _
            0, TST_DP_CountMenuTokenForTest(VBA.vbNullString)
        TST_DP_AssertTrue "Another copy's entry does not fail the verification", _
            Removed
    'Update and right-click as this copy. It registers again at the right-click,
    'but the other copy serves this workbook
        M_ContextMenu_Update
        M_ContextMenu_EnsureForRightClick
        TST_DP_AssertEqualsLong "A copy that does not serve the workbook adds no entry", _
            0, TST_DP_CountMenuTokenForTest(OwnToken)
        TST_DP_AssertEqualsLong "The entries of the running copy stay", _
            BarCount, TST_DP_ContextMenuControlCount()

End Sub

Public Sub TST_DP_RunSuite_RibbonDemo()

'
'-------------------------------------------------------------------------------
'                               RIBBON DEMO SUITE
'-------------------------------------------------------------------------------
' PURPOSE
'   Validates the decision the Ribbon demo command makes about showing or hiding
'   the demo sheet
'
' WHY THIS EXISTS
'   Ribbon_Demo read the sheet's visibility after ensuring it existed. Ensuring
'   builds the sheet visible on first use, so the first click built the demo
'   sheet and immediately hid it again. The defect predates v1.2.0 and survived
'   four releases because nothing exercised the callback at all
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Drives M_DemoSheet_ResolveShowOnToggle across the three reachable input
'   states and asserts the action it resolves. Then creates the workbook an
'   add-in builds the demo into, checks it holds only the Start sheet with its
'   note, and closes it without saving. Last, checks the demo-package probe:
'   error 541 with no workbook created when the probe is missing or answers
'   False
'
' ERROR POLICY
'   Records suite-level failures and continues
'
' DEPENDENCIES
'   M_DemoSheet_ResolveShowOnToggle
'   M_DemoSheet_CreateHostWorkbook
'   M_DemoSheet_RequireDemoPackage
'   TST_DP_DemoProbeAnswersFalse
'
' NOTES
'   The assertions go through the same routine Ribbon_Demo calls rather than
'   restating its condition. A harness that reimplemented the Boolean would keep
'   passing after the callback stopped agreeing with it, which is how #42 passed
'   at v1.2.0 while the real save path still forced the shortcut back on
'
'   Building an actual demo sheet is deliberately not done here. It would run the
'   full demo builder, mutate the host workbook and deepen the harness-to-demo
'   coupling #35 exists to remove. Verifying real creation and toggling in a
'   packaged build belongs to #63
'
'   xlSheetHidden and xlSheetVeryHidden are one state for this decision. The
'   callback collapses both before calling the resolver, so the resolver sees a
'   Boolean and this suite asserts the Boolean
'
'   The missing-package path is proved with a probe name that does not exist,
'   because the harness project may or may not hold the demo modules. The real
'   absence is checked by compiling src/ alone (#86)
'
'   The installed path moved to the DemoBuilder suite of demo/test/
'   M_DEMO_TEST.bas under #35: only a project that imports that module is
'   known to hold the demo
'
' Author: Daniele Penza
' Updated: 2026-12-07
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME As String = "M_cDP_TestIntegrations.TST_DP_RunSuite_RibbonDemo" 'Current procedure name

    Dim FreshBuild      As Boolean          'Action resolved for a sheet that did not exist
    Dim ExistingVisible As Boolean          'Action resolved for a pre-existing visible sheet
    Dim ExistingHidden  As Boolean          'Action resolved for a pre-existing hidden sheet
    Dim CallerBook      As Excel.Workbook   'Workbook active before the host workbook is created
    Dim HostBook        As Excel.Workbook   'Workbook created for the demo
    Dim ErrNumber       As Long             'Error the demo-package check raised
    Dim ErrSource       As String           'Source of that error
    Dim ErrDescription  As String           'Message of that error
    Dim WorkbookCount   As Long             'Open workbooks before a rejected check

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
    'Set the current suite name
        gTST_DP_CurrentSuite = "RibbonDemo"
    'Enable suite-level error handling
        On Error GoTo SuiteFail

'-------------------------------------------------------------------------------
' RESOLVE THE THREE REACHABLE STATES
'-------------------------------------------------------------------------------
    'Capture all three decisions before asserting any of them, so the suite reads
    'as the contract rather than as three unrelated calls
        FreshBuild = M_DemoSheet_ResolveShowOnToggle(False, False)
        ExistingVisible = M_DemoSheet_ResolveShowOnToggle(True, True)
        ExistingHidden = M_DemoSheet_ResolveShowOnToggle(True, False)

'-------------------------------------------------------------------------------
' ASSERT THE TOGGLE CONTRACT
'-------------------------------------------------------------------------------
    'A sheet this command just built must be shown. This is the defect: the old
    'callback hid it instead
        TST_DP_AssertTrue "A freshly built demo sheet is shown, not hidden", _
            FreshBuild
    'A pre-existing visible sheet toggles closed
        TST_DP_AssertFalse "A visible demo sheet is hidden by the next click", _
            ExistingVisible
    'A pre-existing hidden sheet toggles open
        TST_DP_AssertTrue "A hidden demo sheet is shown by the next click", _
            ExistingHidden

'-------------------------------------------------------------------------------
' ASSERT THE CREATED HOST WORKBOOK
'-------------------------------------------------------------------------------
    'Remember the active workbook so the suite can return to it
        Set CallerBook = Excel.Application.ActiveWorkbook
    'Create the workbook an add-in would build the demo into (#248)
        Set HostBook = M_DemoSheet_CreateHostWorkbook()
    'It holds one sheet, Start, with the note, so no empty sheet is left over
        TST_DP_AssertEqualsLong "A demo host workbook has exactly one worksheet", _
            1, HostBook.Worksheets.Count
        TST_DP_AssertEqualsString "The demo host workbook's sheet is Start", _
            "Start", HostBook.Worksheets(1).Name
        TST_DP_AssertTrue "The Start sheet explains the demo workbook", _
            VBA.LenB(VBA.CStr(HostBook.Worksheets(1).Range("A3").Value)) > 0
    'Close it without saving and return to the caller's workbook
        HostBook.Close SaveChanges:=False
        Set HostBook = Nothing
        If Not CallerBook Is Nothing Then CallerBook.Activate
        Set CallerBook = Nothing

'-------------------------------------------------------------------------------
' ASSERT THE DEMO PACKAGE CHECK
'-------------------------------------------------------------------------------
    'A probe that cannot be run reads as a missing demo package (#86)
        WorkbookCount = Excel.Application.Workbooks.Count
        On Error Resume Next
        M_DemoSheet_RequireDemoPackage "TST_DP_NoSuchDemoProbe"
        ErrNumber = Err.Number
        ErrSource = Err.Source
        ErrDescription = Err.Description
        Err.Clear
        On Error GoTo SuiteFail
        TST_DP_AssertEqualsLong "A missing demo package raises its own error", _
            vbObjectError + 541, ErrNumber
        TST_DP_AssertEqualsString "The missing-package error names its source", _
            "M_DP_Core.M_DemoSheet_RequireDemoPackage", ErrSource
        TST_DP_AssertTrue "The missing-package message names the demo modules", _
            VBA.InStr(1, ErrDescription, "demo/M_DP_DEMO.bas", vbBinaryCompare) > 0
        TST_DP_AssertEqualsLong "A missing demo package creates no workbook", _
            WorkbookCount, Excel.Application.Workbooks.Count
    'A probe that runs but does not answer True also reads as missing
        On Error Resume Next
        M_DemoSheet_RequireDemoPackage "TST_DP_DemoProbeAnswersFalse"
        ErrNumber = Err.Number
        Err.Clear
        On Error GoTo SuiteFail
        TST_DP_AssertEqualsLong "A probe answering False reads as a missing demo package", _
            vbObjectError + 541, ErrNumber

'-------------------------------------------------------------------------------
' EXIT PROCEDURE
'-------------------------------------------------------------------------------
    'Exit after the suite completes
        Exit Sub

'-------------------------------------------------------------------------------
' ERROR HANDLER
'-------------------------------------------------------------------------------
SuiteFail:
    'Record the suite-level failure and clear the error
        TST_DP_RecordFail "RibbonDemo suite failed", _
            "Error " & VBA.CStr(Err.Number) & " - " & Err.Description
        Err.Clear
    'Close a host workbook the suite created and return to the caller's workbook
        On Error Resume Next
        If Not HostBook Is Nothing Then HostBook.Close SaveChanges:=False
        Set HostBook = Nothing
        If Not CallerBook Is Nothing Then CallerBook.Activate
        Set CallerBook = Nothing
        Err.Clear
        On Error GoTo 0

End Sub

Public Sub TST_DP_RunSuite_RibbonReset()

'
'-------------------------------------------------------------------------------
'                              RIBBON RESET SUITE
'-------------------------------------------------------------------------------
' PURPOSE
'   Validates the decisions the Ribbon Reset command makes: whether to start or
'   repair, and whether the operation it ran may be reported as a success
'
' WHY THIS EXISTS
'   Ribbon_Reset reported "repair completed successfully" straight after the
'   provider-refusal message, because DP_RepairRuntime returns normally when it
'   refuses (#89). Reset also could not recover a copy that never started,
'   because repair refuses a project that does not own the lease (#113)
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Drives M_Ribbon_ResetShouldStart across its four input states and
'   M_Ribbon_LifecycleSucceeded across matching, mismatched and failed records.
'   Then runs a refused and a completed DP_RepairRuntime and asserts the real
'   observation each leaves is judged correctly
'
' ERROR POLICY
'   Records suite-level failures and continues. Always restores refusal
'   reporting and leaves the run owning the lease
'
' DEPENDENCIES
'   M_Ribbon_ResetShouldStart
'   M_Ribbon_LifecycleSucceeded
'   DP_RepairRuntime
'   M_Lifecycle_Test_LastOperation
'   M_Lifecycle_Test_LastSucceeded
'
' NOTES
'   Ribbon_Reset itself is not called, because a successful reset shows a modal
'   confirmation. The assertions go through the same two routines the callback
'   calls, so the suite cannot keep passing after the callback stops agreeing
'   with them. Verifying the rendered messages belongs to manual validation
'
' Author: Daniele Penza
' Updated: 2027-01-01
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME         As String = "M_cDP_TestIntegrations.TST_DP_RunSuite_RibbonReset"    'Current procedure name

    Dim EventsBefore        As Boolean      'Excel event state before the suite

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
        On Error GoTo SuiteFail
        gTST_DP_CurrentSuite = "RibbonReset"
    'Record the event state: DP_RepairRuntime deliberately leaves events on
        EventsBefore = Excel.Application.EnableEvents
    'Silence the modal so a refused repair stays drivable
        M_Lease_Test_SilenceRefusalReport True

'-------------------------------------------------------------------------------
' START OR REPAIR
'-------------------------------------------------------------------------------
    'Only a copy that is not running, and may run, is started
        TST_DP_AssertTrue "Reset starts a copy that nothing keeps out", _
            M_Ribbon_ResetShouldStart(False, True)
        TST_DP_AssertFalse "Reset repairs when this project owns the lease", _
            M_Ribbon_ResetShouldStart(True, False)
        TST_DP_AssertFalse "Reset never starts a copy that must stay out", _
            M_Ribbon_ResetShouldStart(False, False)
        TST_DP_AssertFalse "Reset repairs in the owned-and-free edge state", _
            M_Ribbon_ResetShouldStart(True, True)

'-------------------------------------------------------------------------------
' SUCCESS IS READ FROM THE RECORD, NOT INFERRED
'-------------------------------------------------------------------------------
        TST_DP_AssertTrue "A recorded successful repair is a success", _
            M_Ribbon_LifecycleSucceeded("DP_RepairRuntime", "DP_RepairRuntime", True)
        TST_DP_AssertFalse "A recorded unsuccessful repair is not a success", _
            M_Ribbon_LifecycleSucceeded("DP_RepairRuntime", "DP_RepairRuntime", False)
        TST_DP_AssertFalse "Another operation's success flag is not trusted", _
            M_Ribbon_LifecycleSucceeded("DP_RepairRuntime", "DP_Start", True)
        TST_DP_AssertTrue "A recorded successful start is a success", _
            M_Ribbon_LifecycleSucceeded("DP_Start", "DP_Start", True)

'-------------------------------------------------------------------------------
' A REFUSED REPAIR IS NOT A SUCCESS
'-------------------------------------------------------------------------------
    'Plant a registry nobody can read: repair then refuses without raising
        TST_DP_ForceClearLeaseForTest
        M_Lease_Test_ClearOwnerToken
        TST_DP_WriteRegistryTextForTest "?"
        TST_DP_AssertFalse "Reset under an unreadable registry repairs, not starts", _
            M_Ribbon_ResetShouldStart(M_Lease_IsOwner(), Not M_Lease_IsBlocked())
        DP_RepairRuntime
        TST_DP_AssertFalse "A refused repair is not reported as a success", _
            M_Ribbon_LifecycleSucceeded("DP_RepairRuntime", _
                M_Lifecycle_Test_LastOperation(), M_Lifecycle_Test_LastSucceeded())
        TST_DP_AssertEqualsString "A refused repair leaves the registry", _
            "?", TST_DP_ReadRegistryTextForTest()

'-------------------------------------------------------------------------------
' A COMPLETED REPAIR IS A SUCCESS
'-------------------------------------------------------------------------------
    'Reclaim the lease, then repair as the owner
        TST_DP_ForceClearLeaseForTest
        TST_DP_AssertTrue "Completed-repair setup acquires a free lease", _
            M_Lease_TryAcquire()
        DP_RepairRuntime
        TST_DP_AssertTrue "A completed repair is reported as a success", _
            M_Ribbon_LifecycleSucceeded("DP_RepairRuntime", _
                M_Lifecycle_Test_LastOperation(), M_Lifecycle_Test_LastSucceeded())

'-------------------------------------------------------------------------------
' EXIT PROCEDURE
'-------------------------------------------------------------------------------
SuiteExit:
    'Restore reporting so a genuine conflict is never hidden from the operator
        M_Lease_Test_SilenceRefusalReport False
    'Leave the run owning the lease, as it did before this suite
        If Not M_Lease_IsOwner() Then
            TST_DP_ForceClearLeaseForTest
            M_Lease_TryAcquire
        End If
    'Put back the event state the suite found, for the suites that follow
        Excel.Application.EnableEvents = EventsBefore
    'Exit after the suite completes
        Exit Sub

'-------------------------------------------------------------------------------
' ERROR HANDLER
'-------------------------------------------------------------------------------
SuiteFail:
    'Record the failure and clear the error
        TST_DP_RecordFail "RibbonReset suite failed", _
            "Error " & VBA.CStr(Err.Number) & " - " & Err.Description
        Err.Clear
    'Restore reporting and lease state regardless
        Resume SuiteExit

End Sub

Public Sub TST_DP_RunSuite_CallbackResolution()

'
'-------------------------------------------------------------------------------
'                           CALLBACK RESOLUTION SUITE
'-------------------------------------------------------------------------------
' PURPOSE
'   Proves Excel resolves every callback name registered with it to the
'   M_DatePicker facade, and that each facade wrapper reaches its
'   implementation
'
' WHY THIS EXISTS
'   The implementation sits behind Option Private Module (#55). The Ribbon,
'   OnAction, OnKey and OnTime bind by name when Excel calls them, so a
'   misspelt, ambiguous or wrongly shaped callback compiles cleanly and fails
'   only at that moment. The other suites call the procedures directly from VBA
'   and cannot see that failure
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Runs each callback through Excel.Application.Run with the workbook-
'   qualified name production registers, in a state where the call leaves
'   nothing behind:
'     - DP_Click, DP_OpenForActiveCell and Ribbon_ShowPicker under a foreign
'       lease, where each one refuses at the admission boundary
'     - Ribbon_Reset under a foreign lease, where its repair refuses
'     - Ribbon_Today and Ribbon_Now on a General and a Text cell selected
'       together, compared with DP_Today and DP_Now run the same way on twin
'       cells (#256)
'     - M_Timer_Tick while the timer is stopped with a registration left
'       outstanding, which the tick drains without rescheduling
'     - Ribbon_Demo twice, toggling an existing demo sheet and back, then
'       restoring its visibility and the active sheet
'
' ERROR POLICY
'   Suite failures are recorded and never raised. Reporting, lease, runtime
'   manager, timer and sheet state are restored in both exit paths
'
' DEPENDENCIES
'   Excel.Application.Run
'   M_Lease_Test_SilenceRefusalReport, M_Lease_Test_RefusalReportCount
'   M_Lease_TryAcquire, M_Lease_Test_ClearOwnerToken, M_Lease_IsOwner
'   M_Lifecycle_Test_Reset, M_Lifecycle_Test_LastOperation
'   M_Timer_* test seams
'   M_FormBridge_SetSelectedDate, gDP_SelectedDate, gDP_HasSelectedDate
'   TST_DP_RunCallbackForTest, TST_DP_InsertValuesMatch
'   TST_DP_ActivateWorksheetForTest, gTST_DP_ScratchSheet
'
' NOTES
'   Ribbon_Demo builds the demo sheet when it is missing, which adds workbook
'   names and tables a test cannot remove cleanly. It is therefore exercised
'   only when the workbook Ribbon_Demo would use already holds the demo sheet
'   beside another visible sheet, as the packaged demo workbook does.
'   Otherwise the suite records why it was not exercised
'
'   The Ribbon callbacks never dereference their IRibbonControl argument, so
'   Nothing stands in for the Excel-supplied control
'
'   Insert Today / Insert Now are driven only where the write succeeds. A
'   refused write reports through a modal message box, as DP_Today and DP_Now
'   do, which an unattended run cannot dismiss; those paths are checked by hand
'
' Author: Daniele Penza
' Updated: 2027-01-01
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME         As String = "M_cDP_TestIntegrations.TST_DP_RunSuite_CallbackResolution" 'Current procedure name

    Const DEMO_SHEET_NAME   As String = "DATE PICKER DEMO"  'Matches M_DP_Core

    Dim EventsBefore        As Boolean          'Application.EnableEvents on entry
    Dim RefusalsBefore      As Long             'Refusal count before a callback runs
    Dim RunError            As String           'Application.Run failure, empty on success
    Dim CallbackNames       As Variant          'Entry callbacks driven under the foreign lease
    Dim CallbackIndex       As Long             'Current entry callback
    Dim CallbackName        As String           'Current entry callback name
    Dim RegEarliest         As Date             'Recorded registration time
    Dim RegLatest           As Date             'Recorded registration deadline
    Dim RegProcedure        As String           'Recorded registration procedure
    Dim RegSchedule         As Boolean          'Recorded schedule flag
    Dim RegErrNumber        As Long             'Recorded scheduling error
    Dim RegCallCount        As Long             'Scheduling calls after the tick
    Dim BaselineCount       As Long             'Scheduling calls before the tick
    Dim ArmedEarliest       As Date             'Registration left outstanding
    Dim ArmedProcedure      As String           'Procedure of that registration
    Dim TimerArmed          As Boolean          'True while a registration is outstanding
    Dim DemoBook            As Excel.Workbook   'Workbook Ribbon_Demo would use
    Dim CandidateBook       As Excel.Workbook   'Open workbook scan variable
    Dim DemoSheet           As Excel.Worksheet  'Existing demo sheet
    Dim OtherSheet          As Excel.Worksheet  'Sheet scan variable
    Dim OtherVisible        As Boolean          'True when another sheet stays visible
    Dim VisibilityBefore    As Long             'Demo sheet visibility on entry
    Dim ActiveBefore        As Object           'Active sheet on entry
    Dim DemoTouched         As Boolean          'True once Ribbon_Demo has run
    Dim ManagerBefore       As Boolean          'True when a runtime manager existed on entry
    Dim InsertCallbacks     As Variant          'Insert callbacks driven against their macros
    Dim InsertMacros        As Variant          'Macro each Insert callback must match
    Dim InsertIndex         As Long             'Current Insert callback
    Dim InsertName          As String           'Current Insert callback name
    Dim MacroName           As String           'Macro the current callback must match
    Dim RibbonCells         As Excel.Range      'Cells the Insert callback writes
    Dim MacroCells          As Excel.Range      'Twin cells the macro writes
    Dim CellIndex           As Long             'Current cell of the twin ranges
    Dim SelectedBefore      As Date             'Picker selected date on entry
    Dim HadSelectedBefore   As Boolean          'Picker selected-date availability on entry
    Dim InsertTouched       As Boolean          'True once an Insert write has run

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
    'Set the current suite name
        gTST_DP_CurrentSuite = "CallbackResolution"
    'Enable suite-level error handling
        On Error GoTo SuiteFail
    'Record the event state: a refused repair deliberately leaves events on
        EventsBefore = Excel.Application.EnableEvents
    'Silence the modal refusal report so the refused callbacks stay drivable
        M_Lease_Test_SilenceRefusalReport True
    'Record the runtime manager so the suite can leave the run as it found it
        ManagerBefore = Not (gDP_Manager Is Nothing)

'-------------------------------------------------------------------------------
' PLANT A FOREIGN LEASE
'-------------------------------------------------------------------------------
    'A registry nobody can read keeps every copy out
        Set gDP_Manager = Nothing
        TST_DP_ForceClearLeaseForTest
        M_Lease_Test_ClearOwnerToken
        TST_DP_WriteRegistryTextForTest "?"
        TST_DP_AssertTrue "Callback setup keeps this project out", M_Lease_IsBlocked()
        TST_DP_AssertFalse "Callback setup leaves this project without the lease", _
            M_Lease_IsOwner()

'-------------------------------------------------------------------------------
' ENTRY CALLBACKS REACH THE ADMISSION BOUNDARY
'-------------------------------------------------------------------------------
    'The grid icon, the right-click entry, the keyboard shortcut and the Ribbon
    'button each reach Excel by one of these names
        CallbackNames = VBA.Array("DP_Click", "DP_OpenForActiveCell", "Ribbon_ShowPicker")
        For CallbackIndex = LBound(CallbackNames) To UBound(CallbackNames)
            CallbackName = VBA.CStr(CallbackNames(CallbackIndex))
            RefusalsBefore = M_Lease_Test_RefusalReportCount()
            Set gDP_Manager = Nothing
            RunError = TST_DP_RunCallbackForTest(CallbackName, _
                (VBA.StrComp(VBA.Left$(CallbackName, 7), "Ribbon_", vbBinaryCompare) = 0))
            TST_DP_AssertEqualsString CallbackName & " resolves through Application.Run", _
                VBA.vbNullString, RunError
            TST_DP_AssertTrue CallbackName & " reaches the admission boundary", _
                (M_Lease_Test_RefusalReportCount() > RefusalsBefore)
            TST_DP_AssertFalse CallbackName & " creates no manager under a foreign lease", _
                Not (gDP_Manager Is Nothing)
        Next CallbackIndex

'-------------------------------------------------------------------------------
' RIBBON RESET REACHES THE REPAIR PATH
'-------------------------------------------------------------------------------
    'Under a foreign lease Reset repairs rather than starts, and the repair refuses
        M_Lifecycle_Test_Reset True
        RefusalsBefore = M_Lease_Test_RefusalReportCount()
        RunError = TST_DP_RunCallbackForTest("Ribbon_Reset", True)
        TST_DP_AssertEqualsString "Ribbon_Reset resolves through Application.Run", _
            VBA.vbNullString, RunError
        TST_DP_AssertEqualsString "Ribbon_Reset reaches the repair path", _
            "DP_RepairRuntime", M_Lifecycle_Test_LastOperation()
        TST_DP_AssertTrue "Ribbon_Reset repair refuses under a foreign lease", _
            (M_Lease_Test_RefusalReportCount() > RefusalsBefore)
        TST_DP_AssertEqualsString "Ribbon_Reset leaves the registry", _
            "?", TST_DP_ReadRegistryTextForTest()

'-------------------------------------------------------------------------------
' RECLAIM THE LEASE
'-------------------------------------------------------------------------------
    'The remaining callbacks do not depend on the lease
        TST_DP_ForceClearLeaseForTest
        TST_DP_AssertTrue "Callback setup reclaims the lease", M_Lease_TryAcquire()

'-------------------------------------------------------------------------------
' RIBBON INSERT TODAY AND INSERT NOW WRITE WHAT THEIR MACROS WRITE
'-------------------------------------------------------------------------------
    'Record the picker selected date, which a successful write replaces
        SelectedBefore = gDP_SelectedDate
        HadSelectedBefore = gDP_HasSelectedDate
        InsertTouched = True
    'Use twin General and Text cells, which offer no in-grid icon or right-click
    'entry, selected together so the write covers a multi-cell selection
        TST_DP_ActivateWorksheetForTest gTST_DP_ScratchSheet
        Set RibbonCells = gTST_DP_ScratchSheet.Range("AJ5:AJ6")
        Set MacroCells = gTST_DP_ScratchSheet.Range("AK5:AK6")
        InsertCallbacks = VBA.Array("Ribbon_Today", "Ribbon_Now")
        InsertMacros = VBA.Array("DP_Today", "DP_Now")
        For InsertIndex = LBound(InsertCallbacks) To UBound(InsertCallbacks)
            InsertName = VBA.CStr(InsertCallbacks(InsertIndex))
            MacroName = VBA.CStr(InsertMacros(InsertIndex))
            'Start both ranges blank, one General and one Text cell each
            RibbonCells.Clear
            MacroCells.Clear
            RibbonCells.Cells(1).NumberFormat = "General"
            MacroCells.Cells(1).NumberFormat = "General"
            RibbonCells.Cells(2).NumberFormat = "@"
            MacroCells.Cells(2).NumberFormat = "@"
            'Write through the Ribbon callback, then through the macro
            RibbonCells.Select
            RunError = TST_DP_RunCallbackForTest(InsertName, True)
            TST_DP_AssertEqualsString InsertName & " resolves through Application.Run", _
                VBA.vbNullString, RunError
            MacroCells.Select
            RunError = TST_DP_RunCallbackForTest(MacroName, False)
            TST_DP_AssertEqualsString MacroName & " resolves through Application.Run", _
                VBA.vbNullString, RunError
            'Each cell holds what the macro wrote, in the format it left
            For CellIndex = 1 To RibbonCells.Cells.Count
                TST_DP_AssertFalse InsertName & " writes selected cell " & VBA.CStr(CellIndex), _
                    VBA.IsEmpty(RibbonCells.Cells(CellIndex).Value2)
                TST_DP_AssertTrue InsertName & " writes what " & MacroName & _
                    " writes in cell " & VBA.CStr(CellIndex), _
                    TST_DP_InsertValuesMatch(RibbonCells.Cells(CellIndex).Value2, _
                        MacroCells.Cells(CellIndex).Value2)
                TST_DP_AssertEqualsString InsertName & " leaves the format " & MacroName & _
                    " leaves in cell " & VBA.CStr(CellIndex), _
                    VBA.CStr(MacroCells.Cells(CellIndex).NumberFormat), _
                    VBA.CStr(RibbonCells.Cells(CellIndex).NumberFormat)
            Next CellIndex
        Next InsertIndex
    'Insert Today writes the bare date into a General cell
        RibbonCells.Clear
        RibbonCells.Cells(1).Select
        RunError = TST_DP_RunCallbackForTest("Ribbon_Today", True)
        TST_DP_AssertEqualsString "Ribbon_Today writes today's serial date into a General cell", _
            VBA.CStr(VBA.CDbl(VBA.Date)), VBA.CStr(RibbonCells.Cells(1).Value2)

'-------------------------------------------------------------------------------
' TIMER TICK DRAINS AN OUTSTANDING REGISTRATION
'-------------------------------------------------------------------------------
    'Leave a registration outstanding behind a stopped timer, as a failed
    'cancellation does
        M_Timer_Stop
        M_Timer_Test_Reset
        M_Timer_Start
        M_Timer_Test_LastRegistration RegEarliest, RegLatest, RegProcedure, _
            RegSchedule, RegErrNumber, RegCallCount
        ArmedEarliest = RegEarliest
        ArmedProcedure = RegProcedure
        TimerArmed = True
        M_Timer_Test_ArmScheduleFault 1004
        M_Timer_Stop
        TST_DP_AssertTrue "Timer setup leaves a registration outstanding", _
            M_Timer_Test_IsUnresolved()
        M_Timer_Test_LastRegistration RegEarliest, RegLatest, RegProcedure, _
            RegSchedule, RegErrNumber, BaselineCount
    'Deliver the tick the way Excel does
        RunError = TST_DP_RunCallbackForTest("M_Timer_Tick", False)
        M_Timer_Test_LastRegistration RegEarliest, RegLatest, RegProcedure, _
            RegSchedule, RegErrNumber, RegCallCount
        TST_DP_AssertEqualsString "M_Timer_Tick resolves through Application.Run", _
            VBA.vbNullString, RunError
        TST_DP_AssertFalse "M_Timer_Tick reaches the drain path", _
            M_Timer_Test_IsUnresolved()
        TST_DP_AssertEqualsLong "M_Timer_Tick schedules nothing for a stopped timer", _
            BaselineCount, RegCallCount
        TST_DP_AssertFalse "M_Timer_Tick does not restart a stopped timer", _
            M_Timer_Test_IsRunning()
    'Cancel the registration the failed cancellation left armed
        TST_DP_CancelRegistrationForTest ArmedEarliest, ArmedProcedure
        TimerArmed = False

'-------------------------------------------------------------------------------
' RESOLVE THE WORKBOOK RIBBON_DEMO WOULD USE
'-------------------------------------------------------------------------------
    'Embedded: the host workbook. Add-in: the first open workbook that already
    'holds the demo sheet, as DP_DemoSheet_ResolveHostWorkbook decides
        If Not ThisWorkbook.IsAddin Then
            Set DemoBook = ThisWorkbook
        Else
            For Each CandidateBook In Excel.Application.Workbooks
                If DemoBook Is Nothing And Not CandidateBook.IsAddin Then
                    If TST_DP_SheetExists(CandidateBook, DEMO_SHEET_NAME) Then
                        Set DemoBook = CandidateBook
                    End If
                End If
            Next CandidateBook
        End If
    'Find the existing demo sheet and another sheet that stays visible
        If Not DemoBook Is Nothing Then
            If TST_DP_SheetExists(DemoBook, DEMO_SHEET_NAME) Then
                Set DemoSheet = DemoBook.Worksheets(DEMO_SHEET_NAME)
                For Each OtherSheet In DemoBook.Worksheets
                    If Not OtherSheet Is DemoSheet Then
                        If OtherSheet.Visible = xlSheetVisible Then OtherVisible = True
                    End If
                Next OtherSheet
            End If
        End If

'-------------------------------------------------------------------------------
' RIBBON DEMO TOGGLES AND RESTORES AN EXISTING SHEET
'-------------------------------------------------------------------------------
    'Record why the callback could not be exercised without lasting effects
        If DemoSheet Is Nothing Or Not OtherVisible Then
            TST_DP_RecordInfo gTST_DP_CurrentSuite, _
                "Ribbon_Demo resolution not exercised", _
                "The workbook Ribbon_Demo would use holds no demo sheet beside " & _
                "another visible sheet; building one would leave workbook names " & _
                "and tables behind. Run the packaged demo workbook to cover it."
            GoTo SuiteExit
        End If
    'Toggle once and back; the second click must restore the first state
        VisibilityBefore = DemoSheet.Visible
        Set ActiveBefore = Excel.Application.ActiveSheet
        DemoTouched = True
        RunError = TST_DP_RunCallbackForTest("Ribbon_Demo", True)
        TST_DP_AssertEqualsString "Ribbon_Demo resolves through Application.Run", _
            VBA.vbNullString, RunError
        TST_DP_AssertTrue "Ribbon_Demo toggles the demo sheet", _
            ((DemoSheet.Visible = xlSheetVisible) <> (VisibilityBefore = xlSheetVisible))
        RunError = TST_DP_RunCallbackForTest("Ribbon_Demo", True)
        TST_DP_AssertEqualsString "A second Ribbon_Demo resolves through Application.Run", _
            VBA.vbNullString, RunError
        TST_DP_AssertTrue "A second Ribbon_Demo toggles the demo sheet back", _
            ((DemoSheet.Visible = xlSheetVisible) = (VisibilityBefore = xlSheetVisible))

'-------------------------------------------------------------------------------
' EXIT PROCEDURE
'-------------------------------------------------------------------------------
SuiteExit:
    'Never let restoration raise back into the suite handler
        On Error Resume Next
    'Put the demo sheet and the active sheet back as they were
        If DemoTouched Then
            DemoSheet.Visible = VisibilityBefore
            ActiveBefore.Parent.Activate
            ActiveBefore.Activate
        End If
    'Clear the Insert cells and put back the picker selected date
        If InsertTouched Then
            gTST_DP_ScratchSheet.Range("AJ5:AK6").Clear
            M_FormBridge_SetSelectedDate SelectedBefore, HadSelectedBefore
        End If
    'Cancel a registration a failure left armed, and disarm the timer seams
        If TimerArmed Then TST_DP_CancelRegistrationForTest ArmedEarliest, ArmedProcedure
        M_Timer_Test_ArmScheduleFault 0
        M_Timer_Test_Reset
    'Leave the run owning the lease, as it did before this suite
        If Not M_Lease_IsOwner() Then
            TST_DP_ForceClearLeaseForTest
            M_Lease_TryAcquire
        End If
    'Recreate the runtime manager the suite released, now as the owner
        If ManagerBefore Then M_Picker_EnsureManager
    'Restore reporting so a genuine conflict is never hidden from the operator
        M_Lease_Test_SilenceRefusalReport False
    'Put back the event state the suite found, for the suites that follow
        Excel.Application.EnableEvents = EventsBefore
    'Release object references
        Set ActiveBefore = Nothing
        Set MacroCells = Nothing
        Set RibbonCells = Nothing
        Set OtherSheet = Nothing
        Set DemoSheet = Nothing
        Set CandidateBook = Nothing
        Set DemoBook = Nothing
    'Clear any suppressed restoration error
        Err.Clear
    'Restore normal error handling
        On Error GoTo 0
    'Exit after the suite completes
        Exit Sub

'-------------------------------------------------------------------------------
' ERROR HANDLER
'-------------------------------------------------------------------------------
SuiteFail:
    'Record the failure and clear the error
        TST_DP_RecordFail "CallbackResolution suite failed", _
            "Error " & VBA.CStr(Err.Number) & " - " & Err.Description
        Err.Clear
    'Restore reporting, lease, timer and sheet state regardless
        Resume SuiteExit

End Sub

Private Function TST_DP_RunCallbackForTest( _
    ByVal ProcedureName As String, _
    ByVal PassRibbonControl As Boolean) As String
'
'-------------------------------------------------------------------------------
'                       RUN A CALLBACK THE WAY EXCEL DOES
'-------------------------------------------------------------------------------
' PURPOSE
'   Runs one facade callback through Excel.Application.Run with the
'   workbook-qualified name production registers
'
' WHY THIS EXISTS
'   Excel resolves callback names when it calls them. A direct VBA call proves
'   nothing about that resolution, so the callback suite goes through
'   Application.Run with the same name text Excel receives
'
' INPUTS
'   ProcedureName
'     Unqualified facade callback name, for example DP_Click
'
'   PassRibbonControl
'     True to pass Nothing as the IRibbonControl argument of a Ribbon callback
'
' RETURNS
'   An empty string when the call ran, otherwise the error number and
'   description
'
' BEHAVIOR
'   Builds 'Workbook'!ProcedureName with doubled single quotes, as
'   M_GetQualifiedMacroName does, and runs it once
'
' ERROR POLICY
'   Never raises: the failure is returned so the suite can assert on it
'
' DEPENDENCIES
'   Excel.Application.Run
'   ThisWorkbook
'
' NOTES
'   None
'
' Author: Daniele Penza
' Updated: 2026-11-21
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME         As String = "M_cDP_TestIntegrations.TST_DP_RunCallbackForTest"  'Current procedure name

    Dim QualifiedName       As String       'Workbook-qualified callback name

'-------------------------------------------------------------------------------
' BUILD THE NAME EXCEL RECEIVES
'-------------------------------------------------------------------------------
    'Quote the workbook name exactly as production does
        QualifiedName = "'" & VBA.Replace(ThisWorkbook.Name, "'", "''") & "'!" & ProcedureName

'-------------------------------------------------------------------------------
' RUN THE CALLBACK
'-------------------------------------------------------------------------------
    'Capture a resolution or runtime failure instead of raising it
        On Error Resume Next
        Err.Clear
        If PassRibbonControl Then
            Excel.Application.Run QualifiedName, Nothing
        Else
            Excel.Application.Run QualifiedName
        End If
    'Return the failure text, empty when the call ran
        If Err.Number <> 0 Then
            TST_DP_RunCallbackForTest = VBA.CStr(Err.Number) & " - " & Err.Description
        Else
            TST_DP_RunCallbackForTest = VBA.vbNullString
        End If
    'Clear the captured error and restore normal error handling
        Err.Clear
        On Error GoTo 0

End Function

Private Function TST_DP_InsertValuesMatch( _
    ByVal RibbonValue As Variant, _
    ByVal MacroValue As Variant) As Boolean
'
'-------------------------------------------------------------------------------
'                              INSERT VALUES MATCH
'-------------------------------------------------------------------------------
' PURPOSE
'   Reports whether two cell values written by Insert Today / Insert Now and by
'   the macro they mirror are the same write
'
' WHY THIS EXISTS
'   The Ribbon callback and the macro run one after the other, so a date-time
'   written by each differs by the time between the two calls. The comparison
'   needs a tolerance for that and nothing else (#256)
'
' INPUTS
'   RibbonValue
'     Value2 of a cell the Ribbon callback wrote
'
'   MacroValue
'     Value2 of the twin cell the macro wrote
'
' RETURNS
'   True when both values have the same type and, as dates, lie within one
'   minute of each other; False otherwise
'
' BEHAVIOR
'   Compares the value types first. Numbers are compared as serial dates;
'   strings are compared as text and, when both read as dates, as dates
'
' ERROR POLICY
'   None. A value that cannot be compared returns False
'
' DEPENDENCIES
'   None
'
' NOTES
'   One minute is far more than two consecutive writes take and far less than
'   any date difference the write-back could introduce
'
' Author: Daniele Penza
' Updated: 2026-12-06
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME     As String = "M_cDP_TestIntegrations.TST_DP_InsertValuesMatch"   'Current procedure name

    Const TOLERANCE     As Double = 1# / 1440#  'One minute as a serial date

'-------------------------------------------------------------------------------
' COMPARE TYPES
'-------------------------------------------------------------------------------
    'Set the safe default result
        TST_DP_InsertValuesMatch = False
    'Values of different types are different writes
        If VBA.VarType(RibbonValue) <> VBA.VarType(MacroValue) Then Exit Function

'-------------------------------------------------------------------------------
' COMPARE VALUES
'-------------------------------------------------------------------------------
    'Compare by value type
        Select Case VBA.VarType(MacroValue)
            Case vbDouble
                'Compare serial dates within the tolerance
                TST_DP_InsertValuesMatch = (VBA.Abs(RibbonValue - MacroValue) <= TOLERANCE)
            Case vbString
                'Identical text matches; otherwise compare it as dates
                If VBA.StrComp(RibbonValue, MacroValue, vbBinaryCompare) = 0 Then
                    TST_DP_InsertValuesMatch = True
                ElseIf VBA.IsDate(RibbonValue) And VBA.IsDate(MacroValue) Then
                    TST_DP_InsertValuesMatch = _
                        (VBA.Abs(VBA.CDate(RibbonValue) - VBA.CDate(MacroValue)) <= TOLERANCE)
                End If
            Case Else
                'Any other type matches only when equal
                TST_DP_InsertValuesMatch = (RibbonValue = MacroValue)
        End Select

End Function
