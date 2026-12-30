Attribute VB_Name = "M_cDP_TestRuntime"

Option Explicit
Option Private Module

'
'-------------------------------------------------------------------------------
' MODULE: M_cDP_TestRuntime
'-------------------------------------------------------------------------------
' PURPOSE
'   Holds the manager, lifecycle, provider-lease, provider-coexistence,
'   ownership, runtime-admission, repair, lifecycle-transaction, timer and
'   pre-create regression suites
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
'   M_DP_Core
'   M_DP_Registry
'   M_DP_Lease
'   M_DP_Runtime
'   M_DP_Timer
'   M_DP_GridIcon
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
'   2027-01-02
'-------------------------------------------------------------------------------


'
'-------------------------------------------------------------------------------
'
'                                RUNTIME SUITES
'
'-------------------------------------------------------------------------------
'

Public Sub TST_DP_RunSuite_Manager()

'
'-------------------------------------------------------------------------------
'                                 MANAGER SUITE
'-------------------------------------------------------------------------------
' PURPOSE
'   Validates public cDatePickerManager behavior and target gating
'
' WHY THIS EXISTS
'   The manager is the central Application-event coordinator and must make
'   deterministic UI decisions for explicit target cells
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Tests manager creation, picker loaded and visible state predicates,
'   Should_ShowGridIcon gating for date value cells, date-formatted cells,
'   general blank cells, multi-cell ranges, and merged cells, selection-change
'   handling for eligible and ineligible targets, a preloaded hidden form that
'   stays loaded across resolved and unresolved selection changes with no
'   live-clock timer running, and Reset_DatePickerUI, which still purges the
'   grid icons and unloads the hidden form
'
' ERROR POLICY
'   Records suite-level failures and continues
'
' DEPENDENCIES
'   cDatePickerManager
'   M_GridIcon_PurgeAll
'   DP_Close
'   DP_Preload
'   M_Timer_Test_IsRunning
'
' NOTES
'   The ineligible-target assertion checks that no visible grid icon remains,
'   which allows either the remove or the hide implementation path
'
'   The multi-cell selection resolves no target cell, so it covers the
'   unresolved-target path of the selection refresh (#243)
'
' Author: Daniele Penza
' Updated: 2026-12-27
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME         As String = "M_cDP_TestRuntime.TST_DP_RunSuite_Manager" 'Current procedure name

    Dim Manager             As cDatePickerManager   'Manager instance under test
    Dim MergedArea          As Excel.Range          'Merged area under test
    Dim ErrorNumber         As Long                 'Captured error number
    Dim ErrorDescription    As String               'Captured error description

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
    'Set the current suite name
        gTST_DP_CurrentSuite = "Manager"
    'Enable suite-level error handling
        On Error GoTo SuiteFail
    'Create a fresh manager instance for public API checks
        Set Manager = New cDatePickerManager
    'Activate the scratch sheet
        TST_DP_ActivateWorksheetForTest gTST_DP_ScratchSheet
    'Purge stale grid icons before the manager tests
        M_GridIcon_PurgeAll
    'Enable grid icon gating for this suite
        gDP_ShowGridIcon = True

'-------------------------------------------------------------------------------
' STATE PREDICATES
'-------------------------------------------------------------------------------
    'Assert a freshly created manager is not busy
        TST_DP_AssertFalse "New manager is not busy", Manager.Is_Busy

    'Close any loaded picker before the visible / loaded checks
        DP_Close

    'Assert the picker is not visible after close
        TST_DP_AssertFalse "PickerVisible is False after DP_Close", _
            Manager.PickerVisible

    'Assert the picker is not loaded after close
        TST_DP_AssertFalse "Is_PickerLoaded is False after DP_Close", _
            Manager.Is_PickerLoaded

'-------------------------------------------------------------------------------
' SHOULD_SHOWGRIDICON GATING
'-------------------------------------------------------------------------------
    'Prepare a cell containing a date value
        gTST_DP_ScratchSheet.Range("D10").Value = VBA.DateSerial(2026, 5, 3)
    'Assert a date value cell is eligible for the grid icon
        TST_DP_AssertTrue "Should_ShowGridIcon accepts an explicit date value cell", _
            Manager.Should_ShowGridIcon(gTST_DP_ScratchSheet.Range("D10"))

    'Prepare a date-formatted blank cell
        gTST_DP_ScratchSheet.Range("B11").ClearContents
        gTST_DP_ScratchSheet.Range("B11").NumberFormat = "dd/mm/yyyy"
    'Assert a date-formatted blank cell is eligible for the grid icon
        TST_DP_AssertTrue "Should_ShowGridIcon accepts a date-formatted blank cell", _
            Manager.Should_ShowGridIcon(gTST_DP_ScratchSheet.Range("B11"))

    'Prepare a general-format blank cell
        gTST_DP_ScratchSheet.Range("D12").ClearContents
        gTST_DP_ScratchSheet.Range("D12").NumberFormat = "General"
    'Assert a general blank cell is not eligible for the grid icon
        TST_DP_AssertFalse "Should_ShowGridIcon rejects a general blank cell", _
            Manager.Should_ShowGridIcon(gTST_DP_ScratchSheet.Range("D12"))

    'Assert a multi-cell range is not eligible for the grid icon
        TST_DP_AssertFalse "Should_ShowGridIcon rejects a multi-cell range", _
            Manager.Should_ShowGridIcon(gTST_DP_ScratchSheet.Range("D10:D11"))

'-------------------------------------------------------------------------------
' MERGED-CELL NORMALIZATION
'-------------------------------------------------------------------------------
    'Prepare the merged area
        Set MergedArea = gTST_DP_ScratchSheet.Range("D14:E15")
    'Clear and merge the test area
        MergedArea.Clear
        MergedArea.Merge
    'Format the merged area as date-like
        MergedArea.NumberFormat = "dd/mm/yyyy"
    'Assert the top-left cell of a merged area is eligible
        TST_DP_AssertTrue "Should_ShowGridIcon accepts the top-left cell of a merged area", _
            Manager.Should_ShowGridIcon(gTST_DP_ScratchSheet.Range("D14"))
    'Unmerge the area after the assertion
        MergedArea.UnMerge

'-------------------------------------------------------------------------------
' SELECTION-CHANGE HANDLING
'-------------------------------------------------------------------------------
    'Prepare a date value cell for the selection-change test
        gTST_DP_ScratchSheet.Range("E10").Value = VBA.DateSerial(2026, 9, 9)
    'Handle a selection change to an eligible target cell
        Manager.Handle_SelectionChange gTST_DP_ScratchSheet.Range("E10")
    'Assert the manager created or showed the grid icon for the eligible target
        TST_DP_AssertTrue "Handle_SelectionChange shows a visible icon for an eligible target", _
            TST_DP_ShapeIsVisible(gTST_DP_ScratchSheet, DP_GRID_ICON_NAME)

    'Prepare an ineligible general blank cell
        gTST_DP_ScratchSheet.Range("E11").ClearContents
        gTST_DP_ScratchSheet.Range("E11").NumberFormat = "General"
    'Handle a selection change to the ineligible target cell
        Manager.Handle_SelectionChange gTST_DP_ScratchSheet.Range("E11")
    'Assert no visible grid icon remains for the ineligible target
        TST_DP_AssertFalse "Handle_SelectionChange leaves no visible icon for an ineligible target", _
            TST_DP_ShapeIsVisible(gTST_DP_ScratchSheet, DP_GRID_ICON_NAME)

'-------------------------------------------------------------------------------
' HIDDEN FORM ACROSS SELECTION CHANGES
'-------------------------------------------------------------------------------
    'Start from no loaded picker form
        DP_Close
    'Load the picker form hidden, as DP_Preload does when a workbook opens
        DP_Preload
    'Assert the precondition: the preloaded form is loaded and hidden
        TST_DP_AssertTrue "DP_Preload leaves the picker loaded", _
            Manager.Is_PickerLoaded
        TST_DP_AssertFalse "DP_Preload leaves the picker hidden", _
            Manager.PickerVisible

    'Handle a selection change to an eligible target cell
        Manager.Handle_SelectionChange gTST_DP_ScratchSheet.Range("E10")
    'Assert the preloaded form survives the selection change (#243)
        TST_DP_AssertTrue "A preloaded picker stays loaded after a selection change", _
            Manager.Is_PickerLoaded

    'Handle a selection change to a multi-cell range that resolves no target
        Manager.Handle_SelectionChange gTST_DP_ScratchSheet.Range("D10:D11")
    'Assert the preloaded form survives the unresolved selection change
        TST_DP_AssertTrue "A preloaded picker stays loaded after an unresolved selection change", _
            Manager.Is_PickerLoaded
    'Assert the preloaded form is still hidden
        TST_DP_AssertFalse "A preloaded picker stays hidden after selection changes", _
            Manager.PickerVisible
    'Assert no live-clock timer runs for the hidden form
        TST_DP_AssertFalse "No live-clock timer runs for a preloaded hidden picker", _
            M_Timer_Test_IsRunning()

'-------------------------------------------------------------------------------
' RESET BEHAVIOR
'-------------------------------------------------------------------------------
    'Show the icon again for the reset test
        Manager.Handle_SelectionChange gTST_DP_ScratchSheet.Range("E10")
    'Reset all DatePicker UI through the manager
        Manager.Reset_DatePickerUI
    'Assert the reset removed all grid icons from the host workbook
        TST_DP_AssertEqualsLong "Reset_DatePickerUI purges all grid icons", _
            0, _
            TST_DP_CountNamedShapes(gTST_DP_HostWorkbook, DP_GRID_ICON_NAME)
    'Assert the reset still unloads the hidden form kept by DP_Preload
        TST_DP_AssertFalse "Reset_DatePickerUI unloads a preloaded hidden picker", _
            Manager.Is_PickerLoaded

'-------------------------------------------------------------------------------
' EXIT PROCEDURE
'-------------------------------------------------------------------------------
    'Release object references
        Set MergedArea = Nothing
        Set Manager = Nothing
    'Exit after the suite completes
        Exit Sub

'-------------------------------------------------------------------------------
' ERROR HANDLER
'-------------------------------------------------------------------------------
SuiteFail:
    'Capture the escaping error before any On Error statement resets Err
        ErrorNumber = Err.Number
        ErrorDescription = Err.Description
    'Suppress local cleanup errors
        On Error Resume Next
    'Unmerge the merged area when still present
        If Not MergedArea Is Nothing Then MergedArea.UnMerge
    'Release object references
        Set MergedArea = Nothing
        Set Manager = Nothing
    'Record the captured suite-level failure
        On Error GoTo 0
        TST_DP_RecordFail "Manager suite failed", _
            "Error " & VBA.CStr(ErrorNumber) & " - " & ErrorDescription
        Err.Clear

End Sub

Public Sub TST_DP_RunSuite_LifecyclePair()

'
'-------------------------------------------------------------------------------
'                             LIFECYCLE PAIR SUITE
'-------------------------------------------------------------------------------
' PURPOSE
'   Validates the DP_Start and DP_Stop lifecycle round-trip
'
' WHY THIS EXISTS
'   DP_Stop was missing in earlier versions. This suite verifies that the
'   start-stop cycle leaves a fully clean teardown state and that a second
'   DP_Start after DP_Stop produces a live, working manager.
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Preloads the picker form hidden, calls DP_Stop and verifies teardown state,
'   including that the hidden form was unloaded, then calls DP_Start and
'   verifies the manager is recreated with EnableEvents True, then calls
'   DP_Stop again and verifies a clean second teardown.
'
' ERROR POLICY
'   Records suite-level failures and continues.
'   Attempts best-effort manager restoration after a failure so subsequent
'   suites are not left without a working manager.
'
' DEPENDENCIES
'   DP_Start
'   DP_Stop
'   DP_Preload
'   M_Picker_EnsureManager
'   gDP_Manager
'   M_GridIcon_PurgeAll
'   TST_DP_CountNamedShapes
'   TST_DP_IsPickerFormLoadedForTest
'
' NOTES
'   DP_Stop suppresses its own errors and DP_Start raises outward. Neither
'   changes the error handler of this suite, so neither is followed by a
'   re-arm. What DP_Start reports on failure is asserted; what it does to its
'   own error state is its own business
'
'   A selection change keeps a hidden form loaded (#243), so DP_Stop must
'   still be the boundary that unloads it
'
' Author: Daniele Penza
' Updated: 2026-12-27
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME         As String = "M_cDP_TestRuntime.TST_DP_RunSuite_LifecyclePair"   'Current procedure name

    Dim EventsBeforeStart   As Boolean      'Caller event state before DP_Start

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
    'Set the current suite name
        gTST_DP_CurrentSuite = "LifecyclePair"
    'Enable suite-level error handling
        On Error GoTo SuiteFail

'-------------------------------------------------------------------------------
' PRELOAD A HIDDEN FORM
'-------------------------------------------------------------------------------
    'Load the picker form hidden, as DP_Preload does when a workbook opens
        DP_Preload
    'Assert the precondition: the hidden form is loaded before DP_Stop
        TST_DP_AssertTrue "DP_Preload leaves the picker loaded before DP_Stop", _
            TST_DP_IsPickerFormLoadedForTest()

'-------------------------------------------------------------------------------
' FIRST STOP - TEARDOWN STATE
'-------------------------------------------------------------------------------
    'Call DP_Stop to tear down the DatePicker runtime
        DP_Stop

    'Assert DP_Stop unloaded the hidden form kept by DP_Preload
        TST_DP_AssertFalse "DP_Stop unloads a preloaded hidden picker", _
            TST_DP_IsPickerFormLoadedForTest()

    'Assert the global manager reference is released after DP_Stop
        TST_DP_AssertTrue "Manager is Nothing after DP_Stop", _
            (gDP_Manager Is Nothing)

    'Assert no grid icons remain in the host workbook after DP_Stop
        TST_DP_AssertEqualsLong "No grid icons remain after DP_Stop", _
            0, _
            TST_DP_CountNamedShapes(gTST_DP_HostWorkbook, DP_GRID_ICON_NAME)

'-------------------------------------------------------------------------------
' START AFTER STOP - RECOVERY
'-------------------------------------------------------------------------------
    'Capture the caller event state before the recovery start
        EventsBeforeStart = Excel.Application.EnableEvents
    'Call DP_Start to recreate the DatePicker runtime
        DP_Start

    'Assert the manager is recreated after DP_Start
        TST_DP_AssertFalse "Manager is instantiated after DP_Start", _
            (gDP_Manager Is Nothing)

    'Assert DP_Start preserved the caller's Application.EnableEvents state
        TST_DP_AssertBooleanResult "DP_Start preserves the caller event state", _
            (Excel.Application.EnableEvents = EventsBeforeStart)

    'Assert the manager is not busy after DP_Start
        If Not gDP_Manager Is Nothing Then
            TST_DP_AssertFalse "Manager is not busy after DP_Start", _
                gDP_Manager.Is_Busy
        End If

'-------------------------------------------------------------------------------
' SECOND STOP - IDEMPOTENT TEARDOWN
'-------------------------------------------------------------------------------
    'Call DP_Stop a second time to verify idempotent behavior
        DP_Stop

    'Assert the manager is released again after the second DP_Stop
        TST_DP_AssertTrue "Manager is Nothing after second DP_Stop", _
            (gDP_Manager Is Nothing)

    'Assert no grid icons remain after the second DP_Stop
        TST_DP_AssertEqualsLong "No grid icons remain after second DP_Stop", _
            0, _
            TST_DP_CountNamedShapes(gTST_DP_HostWorkbook, DP_GRID_ICON_NAME)

    'Record that DP_Stop completed without raising after a second call
        TST_DP_RecordPass "DP_Stop is idempotent", vbNullString

'-------------------------------------------------------------------------------
' RESTORE MANAGER FOR SUBSEQUENT SUITES
'-------------------------------------------------------------------------------
    'Recreate the manager so later suites have working infrastructure
    'M_Picker_EnsureManager raises outward on failure; SuiteFail handler survives
        M_Picker_EnsureManager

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
        TST_DP_RecordFail "LifecyclePair suite failed", _
            "Error " & VBA.CStr(Err.Number) & " - " & Err.Description
        Err.Clear
    'Best-effort manager restoration after failure
        On Error Resume Next
        If gDP_Manager Is Nothing Then M_Picker_EnsureManager
        Err.Clear
        On Error GoTo 0

End Sub

Public Sub TST_DP_RunSuite_ProviderLease()

'
'-------------------------------------------------------------------------------
'                             SUITE: PROVIDER LEASE
'-------------------------------------------------------------------------------
' PURPOSE
'   Proves that a copy acquires and releases its lease, beside another copy that
'   holds its own, and cannot release the lease of that copy
'
' WHY THIS EXISTS
'   Copies in one Excel process share application-wide resources, and the entry
'   in the registry tells them apart. A copy that released the entry of another
'   one would let the others take that copy's resources for leftovers (#14)
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Exercises acquisition, idempotent re-acquisition, ownership reporting and
'   release from this single VBA project, then simulates a second provider by
'   clearing this project's token and giving it another workbook name while
'   leaving the lease in place
'
'   Checks recovery, refusal and the stored value itself in
'   TST_DP_ProviderLease_CheckRecovery and TST_DP_ProviderLease_CheckRefusal
'
' ERROR POLICY
'   Records suite-level failures and continues
'
'   Restores the lease state the run started with on every path
'
' DEPENDENCIES
'   M_Lease_TryAcquire
'   M_Lease_IsOwner
'   M_Lease_Release
'   TST_DP_ActAsOtherCopyForTest
'
' NOTES
'   A second VBA project cannot be loaded from inside a run, so the second
'   provider is this project without its token and under another workbook name.
'   Its own entry then belongs to an open workbook it does not recognize
'
'   The suite therefore proves the DatePicker side of the contract. Two genuinely
'   separate providers in one Excel session remain a manual validation case
'
'   The registry ends with the Excel process and the lease bar is Temporary.
'   Nothing here persists past the session even if the suite fails
'
' Author: Daniele Penza
' Updated: 2027-01-01
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME     As String = "M_cDP_TestRuntime.TST_DP_RunSuite_ProviderLease"   'Current procedure name

    Dim AcquiredFirst   As Boolean      'Result of the first acquisition
    Dim AcquiredAgain   As Boolean      'Result of re-acquiring while owning
    Dim OwnedAfter      As Boolean      'Ownership after acquisition
    Dim OwnedAfterFree  As Boolean      'Ownership after release
    Dim FirstText       As String       'Registry while only the first copy runs
    Dim FirstToken      As String       'Token of the first copy
    Dim OwnedAsSecond   As Boolean      'Second copy claimed the first one's lease

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
    'Route failures to the suite handler and name the suite
        On Error GoTo SuiteFail
        gTST_DP_CurrentSuite = "ProviderLease"

'-------------------------------------------------------------------------------
' START FROM A KNOWN STATE
'-------------------------------------------------------------------------------
    'The run has already started the DatePicker, so this project may hold the
    'lease. Release it to begin from a defined position
        M_Lease_Release

'-------------------------------------------------------------------------------
' ACQUIRE
'-------------------------------------------------------------------------------
    'A free lease is acquired
        AcquiredFirst = M_Lease_TryAcquire()
        TST_DP_AssertTrue "A free lease is acquired", AcquiredFirst
    'The owner reports ownership
        OwnedAfter = M_Lease_IsOwner()
        TST_DP_AssertTrue "The acquiring provider owns the lease", OwnedAfter
    'Re-acquiring while owning is an idempotent success, not a refusal
        AcquiredAgain = M_Lease_TryAcquire()
        TST_DP_AssertTrue "Re-acquiring an owned lease succeeds", AcquiredAgain

'-------------------------------------------------------------------------------
' A SECOND COPY IS ADMITTED BESIDE THE FIRST
'-------------------------------------------------------------------------------
    'Simulate the state a second copy sees: an entry exists, and nothing leads
    'this project to it
        FirstText = TST_DP_ReadRegistryTextForTest()
        FirstToken = M_Lease_LocalOwnerId()
        TST_DP_ActAsOtherCopyForTest
        OwnedAsSecond = M_Lease_IsOwner()
        TST_DP_AssertFalse "A second copy does not own the first one's lease", OwnedAsSecond
    'It acquires a lease of its own
        TST_DP_AssertTrue "A second copy is admitted", M_Lease_TryAcquire()
        TST_DP_AssertTrue "A second copy owns its own lease", M_Lease_IsOwner()
        TST_DP_AssertEqualsLong "The registry then holds two entries", _
            2, UBound(VBA.Split(TST_DP_ReadRegistryTextForTest(), "/"))
        TST_DP_AssertEqualsString "The first copy stays the first entry", _
            FirstToken, TST_DP_ReadLeaseOwnerForTest()

'-------------------------------------------------------------------------------
' A SECOND COPY RELEASES ONLY ITS OWN LEASE
'-------------------------------------------------------------------------------
    'This is the half that matters. The first copy still runs
        M_Lease_Release
        TST_DP_AssertFalse "The second copy no longer owns a lease", M_Lease_IsOwner()
        TST_DP_AssertEqualsString "The first copy's entry stays as it was", _
            VBA.Split(FirstText, "/")(1), VBA.Split(TST_DP_ReadRegistryTextForTest(), "/")(1)
        TST_DP_AssertEqualsLong "No other entry is left", _
            1, UBound(VBA.Split(TST_DP_ReadRegistryTextForTest(), "/"))
        TST_DP_AssertTrue "The marker for earlier releases stays", _
            TST_DP_LeaseBarExistsForTest()

'-------------------------------------------------------------------------------
' THE OWNER RELEASES ITS OWN LEASE
'-------------------------------------------------------------------------------
    'Reclaim ownership the only way a project can once its token is gone: the
    'lease has to be removed by the test, standing in for the owner's own DP_Stop
        TST_DP_ForceClearLeaseForTest
    'A cleared lease is acquirable again
        TST_DP_AssertTrue "A released lease can be acquired again", _
            M_Lease_TryAcquire()
    'The owner releases what it owns
        M_Lease_Release
        OwnedAfterFree = M_Lease_IsOwner()
        TST_DP_AssertFalse "The owner no longer owns a released lease", OwnedAfterFree
        TST_DP_AssertEqualsString "A released lease is gone", _
            VBA.vbNullString, TST_DP_ReadRegistryTextForTest()

'-------------------------------------------------------------------------------
' CHECK THE REGISTRY
'-------------------------------------------------------------------------------
    'Check what brings a copy back to its lease, then what refuses it
        TST_DP_ProviderLease_CheckRecovery
        TST_DP_ProviderLease_CheckRefusal

'-------------------------------------------------------------------------------
' EXIT PROCEDURE
'-------------------------------------------------------------------------------
SuiteExit:
    'Leave the run owning the lease, as it did before this suite
        TST_DP_ForceClearLeaseForTest
        M_Lease_TryAcquire
    'Exit after the suite completes
        Exit Sub

'-------------------------------------------------------------------------------
' ERROR HANDLER
'-------------------------------------------------------------------------------
SuiteFail:
    'Record the failure and clear the error
        TST_DP_RecordFail "Provider lease suite", _
            "Error " & VBA.CStr(Err.Number) & " - " & Err.Description
        Err.Clear
    'Restore the lease state regardless
        Resume SuiteExit

End Sub

Private Sub TST_DP_ProviderLease_CheckRecovery()

'
'-------------------------------------------------------------------------------
'                             CHECK LEASE RECOVERY
'-------------------------------------------------------------------------------
' PURPOSE
'   Checks how a copy finds, replaces, renames and releases registry entries
'
' WHY THIS EXISTS
'   A VBA reset or a workbook closed without DP_Stop used to strand the lease
'   until Excel was restarted (#14)
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   In order:
'     - The first entry names this workbook, and the marker starts with the
'       version
'     - After a reset the project is the owner again, with the same token
'     - The entry of a workbook that is not open is replaced
'     - A rename keeps one entry and the token, also when no event reported it
'     - A rename replaces a leftover that already has the new name
'     - The release leaves neither a registry nor a marker
'
' ERROR POLICY
'   Has no handler: an error reaches the ProviderLease suite, which records it
'
' DEPENDENCIES
'   M_DP_Lease
'   TST_DP_ReadRegistryTextForTest
'   TST_DP_WriteRegistryTextForTest
'   TST_DP_ReadLeaseMarkerForTest
'
' NOTES
'   Workbook names other than the test workbook's are fictitious and never open
'
'   The save event that triggers a rename in use is not raised here, because a
'   run must not save the test workbook under another name
'
' Author: Daniele Penza
' Updated: 2027-01-01
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME     As String = "M_cDP_TestRuntime.TST_DP_ProviderLease_CheckRecovery"  'Current procedure name

    Const DEAD_TOKEN    As String = "TST-DEAD-TOKEN"                    'Token of a copy that is gone
    Const CLOSED_HOST   As String = "DatePicker_Closed_Copy.xlsm"       'Workbook that is not open
    Const RENAMED_HOST  As String = "DatePicker_Renamed_Copy.xlsm"      'Name of this workbook after a rename

    Dim OwnToken        As String       'Token of this project
    Dim TextBefore      As String       'Stored registry before a step
    Dim ErrorNumber     As Long         'Release error number
    Dim ErrorText       As String       'Release error description

'-------------------------------------------------------------------------------
' FIRST ENTRY
'-------------------------------------------------------------------------------
    'Register from an empty registry
        TST_DP_ForceClearLeaseForTest
        M_Lease_Test_ClearOwnerToken
        TST_DP_AssertTrue "Recovery setup acquires a free lease", M_Lease_TryAcquire()
        OwnToken = M_Lease_LocalOwnerId()
        TextBefore = TST_DP_ReadRegistryTextForTest()
        TST_DP_AssertTrue "The registry starts with its version and generation", _
            (VBA.InStr(1, TextBefore, "v2|1|/", vbBinaryCompare) = 1)
        TST_DP_AssertTrue "The entry holds the token and this workbook's name", _
            (VBA.InStr(1, TextBefore, "/" & OwnToken & "|", vbBinaryCompare) > 0) And _
            (VBA.Right$(TextBefore, VBA.Len(ThisWorkbook.Name) + 1) = "|" & ThisWorkbook.Name)
        TST_DP_AssertEqualsString "The marker carries the version before the token", _
            "v2|" & OwnToken, TST_DP_ReadLeaseMarkerForTest()

'-------------------------------------------------------------------------------
' AFTER A VBA RESET
'-------------------------------------------------------------------------------
    'Without its token the project finds its own entry again
        M_Lease_Test_ClearOwnerToken
        TST_DP_AssertTrue "After a reset the project owns its lease again", M_Lease_IsOwner()
        TST_DP_AssertEqualsString "After a reset the token is the same", _
            OwnToken, M_Lease_LocalOwnerId()
        M_Lease_Test_ClearOwnerToken
        TST_DP_AssertTrue "After a reset the project is admitted", M_Lease_TryAcquire()
        TST_DP_AssertEqualsString "Finding the entry again writes nothing", _
            TextBefore, TST_DP_ReadRegistryTextForTest()
    'A stop after a reset ends the runtime as its owner
        M_Lease_Test_ClearOwnerToken
        DP_Stop
        TST_DP_AssertTrue "A stop after a reset succeeds", M_Lifecycle_Test_LastSucceeded()
        TST_DP_AssertEqualsString "A stop after a reset leaves no registry", _
            VBA.vbNullString, TST_DP_ReadRegistryTextForTest()

'-------------------------------------------------------------------------------
' ENTRY OF A CLOSED WORKBOOK
'-------------------------------------------------------------------------------
    'Replace the entry of a copy whose workbook is not open
        M_Lease_Test_ClearOwnerToken
        TST_DP_WriteRegistryTextForTest _
            "v2|7|" & DEAD_TOKEN & "/" & DEAD_TOKEN & "|workbook|" & CLOSED_HOST
        TST_DP_AssertTrue "The entry of a closed workbook does not refuse", M_Lease_TryAcquire()
        TextBefore = TST_DP_ReadRegistryTextForTest()
        TST_DP_AssertEqualsLong "The entry of a closed workbook is removed", _
            0, VBA.InStr(1, TextBefore, "/" & DEAD_TOKEN & "|", vbBinaryCompare)
        TST_DP_AssertTrue "The generation grows and the shortcut holder stays", _
            (VBA.InStr(1, TextBefore, "v2|8|" & DEAD_TOKEN & "/", vbBinaryCompare) = 1)

'-------------------------------------------------------------------------------
' RENAMED WORKBOOK
'-------------------------------------------------------------------------------
    'Rename this workbook, as Save As does
        OwnToken = M_Lease_LocalOwnerId()
        M_Lease_Test_SetHostName RENAMED_HOST
        M_Lease_RefreshHostName
        TextBefore = TST_DP_ReadRegistryTextForTest()
        TST_DP_AssertTrue "A rename keeps one entry, with the token and the new name", _
            (VBA.InStr(1, TextBefore, "/" & OwnToken & "|", vbBinaryCompare) > 0) And _
            (VBA.Right$(TextBefore, VBA.Len(RENAMED_HOST) + 1) = "|" & RENAMED_HOST) And _
            (UBound(VBA.Split(TextBefore, "/")) = 1)
        M_Lease_RefreshHostName
        TST_DP_AssertEqualsString "An unchanged name writes nothing", _
            TextBefore, TST_DP_ReadRegistryTextForTest()
    'Rename again without a refresh, as with events turned off
        M_Lease_Test_SetHostName CLOSED_HOST
        TST_DP_AssertTrue "Reading the lease finds a renamed owner", M_Lease_IsOwner()
        TextBefore = TST_DP_ReadRegistryTextForTest()
        TST_DP_AssertTrue "Reading the lease updates the name of its owner", _
            (VBA.Right$(TextBefore, VBA.Len(CLOSED_HOST) + 1) = "|" & CLOSED_HOST) And _
            (UBound(VBA.Split(TextBefore, "/")) = 1)
    'Return to the real name, which a leftover entry already has
        M_Lease_Test_SetHostName VBA.vbNullString
        TST_DP_WriteRegistryTextForTest _
            TextBefore & "/" & DEAD_TOKEN & "|workbook|" & ThisWorkbook.Name
        TST_DP_AssertTrue "A renamed owner is still admitted", M_Lease_TryAcquire()
        TextBefore = TST_DP_ReadRegistryTextForTest()
        TST_DP_AssertTrue "A rename replaces a leftover with the same name", _
            (VBA.InStr(1, TextBefore, "/" & DEAD_TOKEN & "|", vbBinaryCompare) = 0) And _
            (VBA.InStr(1, TextBefore, CLOSED_HOST, vbBinaryCompare) = 0) And _
            (UBound(VBA.Split(TextBefore, "/")) = 1)

'-------------------------------------------------------------------------------
' RELEASE
'-------------------------------------------------------------------------------
    'Release the only entry
        TST_DP_AssertTrue "The owner releases its entry", _
            M_Lease_TryRelease(ErrorNumber, ErrorText)
        TST_DP_AssertEqualsString "The last release deletes the registry", _
            VBA.vbNullString, TST_DP_ReadRegistryTextForTest()
        TST_DP_AssertFalse "The last release deletes the marker", _
            TST_DP_LeaseBarExistsForTest()

End Sub

Private Sub TST_DP_ProviderLease_CheckRefusal()

'
'-------------------------------------------------------------------------------
'                              CHECK LEASE REFUSAL
'-------------------------------------------------------------------------------
' PURPOSE
'   Checks the states that must refuse a copy and must not be changed by it
'
' WHY THIS EXISTS
'   A value nobody can interpret, and the lease of an earlier release, both mean
'   that another copy may be running (#14, #37)
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   In order:
'     - Every malformed registry refuses, reports no owner and stays as it is
'     - An owner whose registry became malformed keeps its token
'     - DP_ForceReleaseProviderLease deletes a malformed registry
'     - The lease bar of an earlier release refuses and stays
'     - A marker left behind by this release does not refuse
'
' ERROR POLICY
'   Has no handler: an error reaches the ProviderLease suite, which records it
'
' DEPENDENCIES
'   M_DP_Lease
'   DP_ForceReleaseProviderLease
'   TST_DP_WriteRegistryTextForTest
'   TST_DP_PlantLeaseBarForTest
'
' NOTES
'   The caller restores the lease afterwards
'
' Author: Daniele Penza
' Updated: 2026-12-31
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME     As String = "M_cDP_TestRuntime.TST_DP_ProviderLease_CheckRefusal"   'Current procedure name

    Const HOST_A        As String = "|workbook|DatePicker_Copy_A.xlsm"  'Kind and name of a first entry

    Dim BadTexts        As Variant      'Registry values that cannot be interpreted
    Dim BadIndex        As Long         'Index of the current value
    Dim BadText         As String       'Current value
    Dim OwnToken        As String       'Token of this project
    Dim ErrorNumber     As Long         'Release error number
    Dim ErrorText       As String       'Release error description

'-------------------------------------------------------------------------------
' MALFORMED REGISTRY
'-------------------------------------------------------------------------------
    'Text, version, generation, no record, fields, kind, empty token, empty name,
    'repeated token and repeated name, which differs only in case
        BadTexts = VBA.Array( _
            "?", _
            "v3|1|/A" & HOST_A, _
            "v2|x|/A" & HOST_A, _
            "v2|1234567890|/A" & HOST_A, _
            "v2|1|", _
            "v2|1|/", _
            "v2|1|/A|workbook", _
            "v2|1|/A|other|DatePicker_Copy_A.xlsm", _
            "v2|1|/" & HOST_A, _
            "v2|1|/A|workbook|", _
            "v2|1|/A" & HOST_A & "/A|workbook|DatePicker_Copy_B.xlsm", _
            "v2|1|/A" & HOST_A & "/B" & VBA.LCase$(HOST_A))
        For BadIndex = LBound(BadTexts) To UBound(BadTexts)
            BadText = VBA.CStr(BadTexts(BadIndex))
            TST_DP_ForceClearLeaseForTest
            M_Lease_Test_ClearOwnerToken
            TST_DP_WriteRegistryTextForTest BadText
            TST_DP_AssertFalse "Malformed registry refuses: " & BadText, M_Lease_TryAcquire()
            TST_DP_AssertEqualsString "Malformed registry stays as it is: " & BadText, _
                BadText, TST_DP_ReadRegistryTextForTest()
        Next BadIndex
        TST_DP_AssertFalse "A malformed registry proves no ownership", M_Lease_IsOwner()

'-------------------------------------------------------------------------------
' MALFORMED UNDER AN OWNER
'-------------------------------------------------------------------------------
    'An owner cannot release what it cannot read, and keeps its token
        TST_DP_ForceClearLeaseForTest
        TST_DP_AssertTrue "Refusal setup acquires a free lease", M_Lease_TryAcquire()
        OwnToken = M_Lease_LocalOwnerId()
        TST_DP_WriteRegistryTextForTest "?"
        TST_DP_AssertFalse "A malformed registry is not released", _
            M_Lease_TryRelease(ErrorNumber, ErrorText)
        TST_DP_AssertTrue "The failed release reports an error", (ErrorNumber <> 0)
        TST_DP_AssertEqualsString "The failed release keeps the token", _
            OwnToken, M_Lease_LocalOwnerId()
    'The operator's last resort deletes it
        DP_ForceReleaseProviderLease
        TST_DP_AssertEqualsString "The forced release deletes a malformed registry", _
            VBA.vbNullString, TST_DP_ReadRegistryTextForTest()
        TST_DP_AssertFalse "The forced release deletes the marker", _
            TST_DP_LeaseBarExistsForTest()

'-------------------------------------------------------------------------------
' EARLIER RELEASE
'-------------------------------------------------------------------------------
    'A bare token is what releases before v1.4.0 write
        TST_DP_PlantLeaseBarForTest "TST-LEGACY-TOKEN"
        TST_DP_AssertFalse "The lease of an earlier release refuses", M_Lease_TryAcquire()
        TST_DP_AssertEqualsString "The refusal registers nothing", _
            VBA.vbNullString, TST_DP_ReadRegistryTextForTest()
        TST_DP_AssertEqualsString "The refusal keeps the earlier release's lease", _
            "TST-LEGACY-TOKEN", TST_DP_ReadLeaseMarkerForTest()
    'A marker of this release without a registry is a leftover
        TST_DP_ForceClearLeaseForTest
        TST_DP_PlantLeaseBarForTest "v2|TST-DEAD-TOKEN"
        TST_DP_AssertTrue "A leftover marker of this release does not refuse", _
            M_Lease_TryAcquire()

End Sub

Public Sub TST_DP_RunSuite_ProviderCoexistence()

'
'-------------------------------------------------------------------------------
'                          PROVIDER COEXISTENCE SUITE
'-------------------------------------------------------------------------------
' PURPOSE
'   Checks the rules that let several copies run in one Excel session
'
' WHY THIS EXISTS
'   Every copy receives the events of every workbook. Exactly one may react, the
'   shortcut has to follow it, and no copy may take what belongs to another
'   (#14)
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Runs four groups of checks with a second workbook open:
'     - which copy serves a workbook
'     - which copy holds the shortcut key
'     - what a copy adds to a menu or sheet that another one serves
'     - what a reconciliation and a stop change
'
' ERROR POLICY
'   Records suite-level failures and continues. On every path closes the second
'   workbook, restores the settings and leaves the run owning the lease
'
' DEPENDENCIES
'   TST_DP_Coexistence_CheckServing
'   TST_DP_Coexistence_CheckShortcut
'   TST_DP_Coexistence_CheckUI
'   TST_DP_Coexistence_CheckLifecycle
'   M_Picker_EnsureManager
'
' NOTES
'   The other copy is represented by its entry, whose workbook is the second
'   one, and by planted resources. The TwoProviders suite loads real copies
'
'   The runtime manager is released during the suite, so that only the calls
'   made here reconcile
'
' Author: Daniele Penza
' Updated: 2027-01-02
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME         As String = "M_cDP_TestRuntime.TST_DP_RunSuite_ProviderCoexistence" 'Current procedure name

    Dim ProbeBook           As Excel.Workbook   'Workbook of the other copy
    Dim ManagerBefore       As Boolean          'True when a runtime manager existed on entry
    Dim SavedKeyboard       As Boolean          'Shortcut setting before the suite
    Dim SavedRightClick     As Boolean          'Right-click setting before the suite
    Dim SavedGridIcon       As Boolean          'Grid-icon setting before the suite

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
    'Route failures to the suite handler and name the suite
        On Error GoTo SuiteFail
        gTST_DP_CurrentSuite = "ProviderCoexistence"
    'Remember the state to restore
        ManagerBefore = Not (gDP_Manager Is Nothing)
        SavedKeyboard = gDP_EnableKeyboardShortcut
        SavedRightClick = gDP_ShowRightClick
        SavedGridIcon = gDP_ShowGridIcon
    'Count a refusal instead of showing it
        M_Lease_Test_SilenceRefusalReport True

'-------------------------------------------------------------------------------
' SET UP TWO WORKBOOKS
'-------------------------------------------------------------------------------
    'Release the manager and everything it registered
        Set gDP_Manager = Nothing
        TST_DP_ForceClearLeaseForTest
        M_Lease_Test_ClearOwnerToken
        TST_DP_DeleteMenuEntriesForTest
        M_GridIcon_PurgeAll
    'Open the workbook of the other copy
        Set ProbeBook = Excel.Application.Workbooks.Add

'-------------------------------------------------------------------------------
' CHECK THE RULES
'-------------------------------------------------------------------------------
    'Each group starts from its own registry
        TST_DP_Coexistence_CheckServing ProbeBook
        TST_DP_Coexistence_CheckShortcut ProbeBook
        TST_DP_Coexistence_CheckUI ProbeBook
        TST_DP_Coexistence_CheckLifecycle ProbeBook

'-------------------------------------------------------------------------------
' EXIT PROCEDURE
'-------------------------------------------------------------------------------
SuiteExit:
    'Never let restoration raise back into the suite handler
        On Error Resume Next
    'Remove what this suite left on the menus of the second window, then close it
        TST_DP_DeleteMenuEntriesForTest
        If Not ProbeBook Is Nothing Then ProbeBook.Close SaveChanges:=False
        Set ProbeBook = Nothing
        gTST_DP_HostWorkbook.Activate
        TST_DP_DeleteMenuEntriesForTest
        M_GridIcon_PurgeAll
    'Leave the run owning the lease, as it did before this suite
        TST_DP_ForceClearLeaseForTest
        M_Lease_Test_ClearOwnerToken
        M_Lease_TryAcquire
    'Restore the settings and what they register
        gDP_EnableKeyboardShortcut = SavedKeyboard
        gDP_ShowRightClick = SavedRightClick
        gDP_ShowGridIcon = SavedGridIcon
        M_KeyboardShortcut_Update
        M_ContextMenu_Update
        If ManagerBefore Then M_Picker_EnsureManager
    'Restore reporting so a genuine conflict is never hidden from the operator
        M_Lease_Test_SilenceRefusalReport False
    'Clear any suppressed restoration error
        Err.Clear
        On Error GoTo 0
        Exit Sub

'-------------------------------------------------------------------------------
' ERROR HANDLER
'-------------------------------------------------------------------------------
SuiteFail:
    'Record the failure and clear the error
        TST_DP_RecordFail "Provider coexistence suite", _
            "Error " & VBA.CStr(Err.Number) & " - " & Err.Description
        Err.Clear
    'Restore the workbooks, settings and lease regardless
        Resume SuiteExit

End Sub

Private Sub TST_DP_Coexistence_CheckServing(ByVal ProbeBook As Excel.Workbook)

'
'-------------------------------------------------------------------------------
'                      CHECK WHICH COPY SERVES A WORKBOOK
'-------------------------------------------------------------------------------
' PURPOSE
'   Checks the rule that names one copy for each workbook
'
' WHY THIS EXISTS
'   Two icons or two menu entries would appear if two copies answered yes (#14)
'
' INPUTS
'   ProbeBook
'     Open workbook that stands for the other copy
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Stores registries with different orders and kinds, and asks for this
'   workbook, the other one, one without a copy and none
'
' ERROR POLICY
'   Has no handler: an error reaches the ProviderCoexistence suite, which
'   records it
'
' DEPENDENCIES
'   M_Lease_ServesWorkbook
'   M_Lease_ServesActiveWorkbook
'   TST_DP_AddRegistryEntryForTest
'
' NOTES
'   The workbook without a copy is only a name. It does not have to be open
'
' Author: Daniele Penza
' Updated: 2027-01-02
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME     As String = "M_cDP_TestRuntime.TST_DP_Coexistence_CheckServing" 'Current procedure name

    Const OTHER_TOKEN   As String = "TST-OTHER-TOKEN"                   'Token of the other copy
    Const PLAIN_BOOK    As String = "DatePicker_No_Copy.xlsx"           'Workbook that contains no copy
    Const CLOSED_HOST   As String = "DatePicker_Closed_Copy.xlsm"       'Workbook that is not open

    Dim OwnRecord       As String       'Registry record of this project

'-------------------------------------------------------------------------------
' ONE COPY
'-------------------------------------------------------------------------------
    'A copy that runs alone serves every workbook
        TST_DP_ForceClearLeaseForTest
        TST_DP_AssertTrue "Serving setup acquires a lease", M_Lease_TryAcquire()
        OwnRecord = M_Lease_LocalOwnerId() & "|workbook|" & ThisWorkbook.Name
        TST_DP_AssertTrue "A single copy serves its own workbook", _
            M_Lease_ServesWorkbook(ThisWorkbook.Name)
        TST_DP_AssertTrue "A single copy serves a workbook without a copy", _
            M_Lease_ServesWorkbook(PLAIN_BOOK)
        TST_DP_AssertTrue "A single copy serves when no workbook is active", _
            M_Lease_ServesWorkbook(VBA.vbNullString)

'-------------------------------------------------------------------------------
' TWO WORKBOOK COPIES
'-------------------------------------------------------------------------------
    'This copy started first
        TST_DP_WriteRegistryTextForTest "v2|1|/" & OwnRecord
        TST_DP_AddRegistryEntryForTest OTHER_TOKEN, "workbook", ProbeBook.Name
        TST_DP_AssertTrue "Each copy serves the workbook that contains it", _
            M_Lease_ServesWorkbook(ThisWorkbook.Name)
        TST_DP_AssertFalse "No copy serves the workbook of another copy", _
            M_Lease_ServesWorkbook(ProbeBook.Name)
        TST_DP_AssertTrue "The first copy serves a workbook without a copy", _
            M_Lease_ServesWorkbook(PLAIN_BOOK)
    'The active workbook decides for the shortcut and the menus
        ProbeBook.Activate
        TST_DP_AssertFalse "Another copy's workbook in front is not served", _
            M_Lease_ServesActiveWorkbook()
        gTST_DP_HostWorkbook.Activate
        TST_DP_AssertTrue "This copy's workbook in front is served", _
            M_Lease_ServesActiveWorkbook()
    'The other copy started first
        TST_DP_WriteRegistryTextForTest VBA.vbNullString
        TST_DP_AddRegistryEntryForTest OTHER_TOKEN, "workbook", ProbeBook.Name
        TST_DP_WriteRegistryTextForTest TST_DP_ReadRegistryTextForTest() & "/" & OwnRecord
        TST_DP_AssertFalse "A later copy does not serve a workbook without a copy", _
            M_Lease_ServesWorkbook(PLAIN_BOOK)
        TST_DP_AssertTrue "A later copy still serves its own workbook", _
            M_Lease_ServesWorkbook(ThisWorkbook.Name)

'-------------------------------------------------------------------------------
' AN ADD-IN COPY
'-------------------------------------------------------------------------------
    'An add-in comes before a workbook copy that started earlier
        TST_DP_WriteRegistryTextForTest "v2|1|/" & OwnRecord
        TST_DP_AddRegistryEntryForTest OTHER_TOKEN, "addin", ProbeBook.Name
        TST_DP_AssertFalse "An add-in serves a workbook without a copy", _
            M_Lease_ServesWorkbook(PLAIN_BOOK)
        TST_DP_AssertFalse "An add-in serves when no workbook is active", _
            M_Lease_ServesWorkbook(VBA.vbNullString)
        TST_DP_AssertTrue "An add-in leaves a workbook with a copy to that copy", _
            M_Lease_ServesWorkbook(ThisWorkbook.Name)
    'One that is no longer open serves nothing
        TST_DP_WriteRegistryTextForTest "v2|1|/" & OwnRecord
        TST_DP_AddRegistryEntryForTest OTHER_TOKEN, "addin", CLOSED_HOST
        TST_DP_AssertTrue "A closed add-in no longer serves", _
            M_Lease_ServesWorkbook(PLAIN_BOOK)

'-------------------------------------------------------------------------------
' A COPY THAT IS NOT RUNNING
'-------------------------------------------------------------------------------
    'Without an entry of its own, or with a registry nobody can read
        TST_DP_WriteRegistryTextForTest VBA.vbNullString
        TST_DP_AddRegistryEntryForTest OTHER_TOKEN, "workbook", ProbeBook.Name
        TST_DP_AssertFalse "A copy without an entry serves nothing", _
            M_Lease_ServesWorkbook(ThisWorkbook.Name)
        TST_DP_WriteRegistryTextForTest "?"
        TST_DP_AssertFalse "No copy serves under a malformed registry", _
            M_Lease_ServesWorkbook(ThisWorkbook.Name)

End Sub

Private Sub TST_DP_Coexistence_CheckShortcut(ByVal ProbeBook As Excel.Workbook)

'
'-------------------------------------------------------------------------------
'                      CHECK WHICH COPY HOLDS THE SHORTCUT
'-------------------------------------------------------------------------------
' PURPOSE
'   Checks when a copy takes the shortcut key over, leaves it or gives it back
'
' WHY THIS EXISTS
'   The key has one binding for all copies. Clearing it at the wrong moment
'   takes it from a copy that is running (#14)
'
' INPUTS
'   ProbeBook
'     Open workbook that stands for the other copy
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Switches between the two workbooks and the two values of the setting, and
'   checks the recorded holder after each step
'
' ERROR POLICY
'   Has no handler: an error reaches the ProviderCoexistence suite, which
'   records it
'
' DEPENDENCIES
'   M_KeyboardShortcut_Update
'   M_KeyboardShortcut_Reconcile
'   M_KeyboardShortcut_TryRemove
'   TST_DP_ReadShortcutHolderForTest
'   TST_DP_WriteShortcutHolderForTest
'
' NOTES
'   Application.OnKey has no getter, so what is checked is the record and not
'   the key
'
'   Changes gDP_EnableKeyboardShortcut in memory only. The caller restores it
'
' Author: Daniele Penza
' Updated: 2027-01-02
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME     As String = "M_cDP_TestRuntime.TST_DP_Coexistence_CheckShortcut"    'Current procedure name

    Const OTHER_TOKEN   As String = "TST-OTHER-TOKEN"                   'Token of the other copy

    Dim OwnToken        As String       'Token of this project
    Dim ErrorNumber     As Long         'Removal error number
    Dim ErrorText       As String       'Removal error description

'-------------------------------------------------------------------------------
' THE SERVING COPY BINDS THE KEY
'-------------------------------------------------------------------------------
    'Start alone, with the shortcut enabled
        TST_DP_ForceClearLeaseForTest
        TST_DP_AssertTrue "Shortcut setup acquires a lease", M_Lease_TryAcquire()
        OwnToken = M_Lease_LocalOwnerId()
        gTST_DP_HostWorkbook.Activate
        gDP_EnableKeyboardShortcut = True
        M_KeyboardShortcut_Update
        TST_DP_AssertEqualsString "The serving copy holds the shortcut", _
            OwnToken, TST_DP_ReadShortcutHolderForTest()

'-------------------------------------------------------------------------------
' ANOTHER COPY COMES TO THE FRONT
'-------------------------------------------------------------------------------
    'This copy waits for the other one to take the key
        TST_DP_AddRegistryEntryForTest OTHER_TOKEN, "workbook", ProbeBook.Name
        ProbeBook.Activate
        M_KeyboardShortcut_Reconcile
        TST_DP_AssertEqualsString "The holder waits to be replaced", _
            OwnToken, TST_DP_ReadShortcutHolderForTest()
    'After that it leaves the key alone, whatever its own setting says
        TST_DP_WriteShortcutHolderForTest OTHER_TOKEN
        M_KeyboardShortcut_Update
        M_KeyboardShortcut_Reconcile
        TST_DP_AssertEqualsString "Another copy's shortcut is not taken over", _
            OTHER_TOKEN, TST_DP_ReadShortcutHolderForTest()
        gDP_EnableKeyboardShortcut = False
        M_KeyboardShortcut_Update
        TST_DP_AssertEqualsString "Disabling the shortcut keeps another copy's", _
            OTHER_TOKEN, TST_DP_ReadShortcutHolderForTest()
        TST_DP_AssertTrue "A shutdown has no shortcut of its own to release", _
            M_KeyboardShortcut_TryRemove(ErrorNumber, ErrorText)
        TST_DP_AssertEqualsString "A shutdown keeps another copy's shortcut", _
            OTHER_TOKEN, TST_DP_ReadShortcutHolderForTest()

'-------------------------------------------------------------------------------
' THIS COPY COMES BACK TO THE FRONT
'-------------------------------------------------------------------------------
    'Its setting decides again, first disabled and then enabled
        gTST_DP_HostWorkbook.Activate
        M_KeyboardShortcut_Reconcile
        TST_DP_AssertEqualsString "A serving copy without a shortcut clears the key", _
            VBA.vbNullString, TST_DP_ReadShortcutHolderForTest()
        TST_DP_WriteShortcutHolderForTest OTHER_TOKEN
        gDP_EnableKeyboardShortcut = True
        M_KeyboardShortcut_Reconcile
        TST_DP_AssertEqualsString "The serving copy takes the shortcut over", _
            OwnToken, TST_DP_ReadShortcutHolderForTest()

'-------------------------------------------------------------------------------
' RELEASE
'-------------------------------------------------------------------------------
    'A shutdown releases this copy's binding, and that of a copy that is gone
        TST_DP_AssertTrue "The holder releases the shortcut", _
            M_KeyboardShortcut_TryRemove(ErrorNumber, ErrorText)
        TST_DP_AssertEqualsString "A released shortcut has no holder", _
            VBA.vbNullString, TST_DP_ReadShortcutHolderForTest()
        TST_DP_WriteShortcutHolderForTest "TST-DEAD-TOKEN"
        TST_DP_AssertTrue "The shortcut of a closed copy can be released", _
            M_KeyboardShortcut_TryRemove(ErrorNumber, ErrorText)
        TST_DP_AssertEqualsString "The shortcut of a closed copy is released", _
            VBA.vbNullString, TST_DP_ReadShortcutHolderForTest()

End Sub

Private Sub TST_DP_Coexistence_CheckUI(ByVal ProbeBook As Excel.Workbook)

'
'-------------------------------------------------------------------------------
'                      CHECK MENUS AND ICONS OF TWO COPIES
'-------------------------------------------------------------------------------
' PURPOSE
'   Checks that only the serving copy adds a menu entry or an icon
'
' WHY THIS EXISTS
'   One entry and one icon have to appear, whichever copies receive the event
'   (#14)
'
' INPUTS
'   ProbeBook
'     Open workbook that stands for the other copy
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   In the other copy's workbook, asks this copy for an entry and an icon and
'   expects none, with the other copy's entries left in place. Then removes the
'   other copy and expects both from this one
'
' ERROR POLICY
'   Has no handler: an error reaches the ProviderCoexistence suite, which
'   records it
'
' DEPENDENCIES
'   M_ContextMenu_EnsureForRightClick
'   M_Picker_EnsureManager
'   cDatePickerManager.Handle_SelectionChange
'   M_Lifecycle_Reconcile
'   TST_DP_PlantMenuEntriesForTest
'   TST_DP_CountMenuTokenForTest
'
' NOTES
'   Leaves no entry in the menus of the second window, and releases the manager
'
'   Changes the two settings in memory only. The caller restores them
'
' Author: Daniele Penza
' Updated: 2027-01-02
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME     As String = "M_cDP_TestRuntime.TST_DP_Coexistence_CheckUI"  'Current procedure name

    Const OTHER_TOKEN   As String = "TST-OTHER-TOKEN"                   'Token of the other copy

    Dim OwnToken        As String           'Token of this project
    Dim OwnRecord       As String           'Registry with only this project
    Dim DateCell        As Excel.Range      'Date cell in the other copy's workbook
    Dim BarCount        As Long             'Menus that received an entry

'-------------------------------------------------------------------------------
' SET UP
'-------------------------------------------------------------------------------
    'Both features are on, and an icon of this copy is on its own sheet
        TST_DP_ForceClearLeaseForTest
        TST_DP_AssertTrue "Coexistence setup acquires a lease", M_Lease_TryAcquire()
        OwnToken = M_Lease_LocalOwnerId()
        OwnRecord = TST_DP_ReadRegistryTextForTest()
        gDP_ShowRightClick = True
        gDP_ShowGridIcon = True
        gTST_DP_HostWorkbook.Activate
        M_GridIcon_ShowOrMove gTST_DP_ScratchSheet.Range("D5")
        TST_DP_AssertEqualsLong "Coexistence setup shows this copy's icon", _
            1, TST_DP_CountNamedShapes(gTST_DP_HostWorkbook, DP_GRID_ICON_NAME)
    'The other copy runs in the second workbook, which holds a date cell
        TST_DP_AddRegistryEntryForTest OTHER_TOKEN, "workbook", ProbeBook.Name
        ProbeBook.Activate
        Set DateCell = ProbeBook.Worksheets(1).Range("B2")
        DateCell.NumberFormat = "yyyy-mm-dd"

'-------------------------------------------------------------------------------
' WHERE THE OTHER COPY SERVES
'-------------------------------------------------------------------------------
    'A right-click keeps its entries and adds none
        BarCount = TST_DP_PlantMenuEntriesForTest(OTHER_TOKEN)
        M_ContextMenu_EnsureForRightClick
        TST_DP_AssertEqualsLong "A right-click keeps the serving copy's entries", _
            BarCount, TST_DP_CountMenuTokenForTest(OTHER_TOKEN)
        TST_DP_AssertEqualsLong "A right-click adds no second entry", _
            0, TST_DP_CountMenuTokenForTest(OwnToken)
    'Selecting a date cell shows no icon of this copy. A new manager loads the
    'saved settings, so both features are turned on again
        M_Picker_EnsureManager
        gDP_ShowRightClick = True
        gDP_ShowGridIcon = True
        gDP_Manager.Handle_SelectionChange DateCell
        TST_DP_AssertEqualsLong "A selection adds no second icon", _
            0, TST_DP_CountNamedShapes(ProbeBook, DP_GRID_ICON_NAME)
        M_GridIcon_ShowOrMove DateCell
        TST_DP_AssertEqualsLong "A direct request adds no second icon either", _
            0, TST_DP_CountNamedShapes(ProbeBook, DP_GRID_ICON_NAME)

'-------------------------------------------------------------------------------
' AFTER THE OTHER COPY STOPPED
'-------------------------------------------------------------------------------
    'This copy serves the workbook now, and the entries became leftovers
        TST_DP_WriteRegistryTextForTest OwnRecord
        M_ContextMenu_EnsureForRightClick
        TST_DP_AssertEqualsLong "A right-click removes the stopped copy's entries", _
            0, TST_DP_CountMenuTokenForTest(OTHER_TOKEN)
        TST_DP_AssertEqualsLong "A right-click adds this copy's entries instead", _
            BarCount, TST_DP_CountMenuTokenForTest(OwnToken)
        gDP_Manager.Handle_SelectionChange DateCell
        TST_DP_AssertEqualsLong "A selection shows this copy's icon", _
            1, TST_DP_CountNamedShapes(ProbeBook, DP_GRID_ICON_NAME)

'-------------------------------------------------------------------------------
' WHEN THE OTHER COPY STARTS AGAIN
'-------------------------------------------------------------------------------
    'A reconciliation leaves the sheet to it, and a right-click leaves the menu
        TST_DP_AddRegistryEntryForTest OTHER_TOKEN, "workbook", ProbeBook.Name
        M_Lifecycle_Reconcile
        TST_DP_AssertEqualsLong "A reconciliation removes this copy's icon", _
            0, TST_DP_CountNamedShapes(ProbeBook, DP_GRID_ICON_NAME)
        M_ContextMenu_EnsureForRightClick
        TST_DP_AssertEqualsLong "A right-click removes this copy's entries", _
            0, TST_DP_CountMenuTokenForTest(OwnToken)

'-------------------------------------------------------------------------------
' EXIT PROCEDURE
'-------------------------------------------------------------------------------
    'Release the manager and the cell
        Set gDP_Manager = Nothing
        Set DateCell = Nothing
        gTST_DP_HostWorkbook.Activate

End Sub

Private Sub TST_DP_Coexistence_CheckLifecycle(ByVal ProbeBook As Excel.Workbook)

'
'-------------------------------------------------------------------------------
'                         CHECK RECONCILIATION AND STOP
'-------------------------------------------------------------------------------
' PURPOSE
'   Checks what a reconciliation and a stop change in the list of copies
'
' WHY THIS EXISTS
'   A copy that closed without DP_Stop, and one whose entry was deleted, are
'   repaired only by the copies that still run (#14)
'
' INPUTS
'   ProbeBook
'     Open workbook that stands for the other copy
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   In order:
'     - A reconciliation removes the entry of a closed copy and takes its
'       shortcut
'     - A second one that finds nothing new writes nothing
'     - The short form also finds a copy that closed and left the list as it was
'     - A copy whose entry vanished registers again beside the others
'     - A copy that never started registers nothing
'     - A stop keeps the other copy's entry and the marker
'
' ERROR POLICY
'   Has no handler: an error reaches the ProviderCoexistence suite, which
'   records it
'
' DEPENDENCIES
'   M_Lifecycle_Reconcile
'   DP_Stop
'   TST_DP_AddRegistryEntryForTest
'   TST_DP_LeaseBarExistsForTest
'
' NOTES
'   None
'
' Author: Daniele Penza
' Updated: 2027-01-02
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME     As String = "M_cDP_TestRuntime.TST_DP_Coexistence_CheckLifecycle"   'Current procedure name

    Const OTHER_TOKEN   As String = "TST-OTHER-TOKEN"                   'Token of the other copy
    Const DEAD_TOKEN    As String = "TST-DEAD-TOKEN"                    'Token of a copy that is gone
    Const CLOSED_HOST   As String = "DatePicker_Closed_Copy.xlsm"       'Workbook that is not open

    Dim ClosingBook     As Excel.Workbook   'Workbook of a copy that closes without DP_Stop
    Dim OwnToken        As String           'Token of this project
    Dim TextBefore      As String           'Stored registry before a step

'-------------------------------------------------------------------------------
' A COPY THAT CLOSED
'-------------------------------------------------------------------------------
    'Its entry goes, and the serving copy takes the shortcut it left bound
        TST_DP_ForceClearLeaseForTest
        TST_DP_AssertTrue "Reconciliation setup acquires a lease", M_Lease_TryAcquire()
        OwnToken = M_Lease_LocalOwnerId()
        gTST_DP_HostWorkbook.Activate
        gDP_EnableKeyboardShortcut = True
        TST_DP_AddRegistryEntryForTest OTHER_TOKEN, "workbook", ProbeBook.Name
        TST_DP_AddRegistryEntryForTest DEAD_TOKEN, "workbook", CLOSED_HOST
        TST_DP_WriteShortcutHolderForTest DEAD_TOKEN
        M_Lifecycle_Reconcile
        TextBefore = TST_DP_ReadRegistryTextForTest()
        TST_DP_AssertEqualsLong "A reconciliation removes a closed copy", _
            0, VBA.InStr(1, TextBefore, "/" & DEAD_TOKEN & "|", vbBinaryCompare)
        TST_DP_AssertTrue "A reconciliation keeps the copy that runs", _
            (VBA.InStr(1, TextBefore, "/" & OTHER_TOKEN & "|", vbBinaryCompare) > 0)
        TST_DP_AssertEqualsString "The serving copy takes a closed copy's shortcut", _
            OwnToken, TST_DP_ReadShortcutHolderForTest()

'-------------------------------------------------------------------------------
' NOTHING NEW
'-------------------------------------------------------------------------------
    'Neither form of the call writes when nothing changed
        M_Lifecycle_Reconcile
        M_Lifecycle_Reconcile OnlyIfChanged:=True
        TST_DP_AssertEqualsString "A reconciliation without changes writes nothing", _
            TextBefore, TST_DP_ReadRegistryTextForTest()
    'The short form acts as soon as the list is another one
        TST_DP_AddRegistryEntryForTest DEAD_TOKEN, "workbook", CLOSED_HOST
        M_Lifecycle_Reconcile OnlyIfChanged:=True
        TST_DP_AssertEqualsLong "A changed list is reconciled", _
            0, VBA.InStr(1, TST_DP_ReadRegistryTextForTest(), _
            "/" & DEAD_TOKEN & "|", vbBinaryCompare)

'-------------------------------------------------------------------------------
' A COPY THAT CLOSES WITHOUT A STOP
'-------------------------------------------------------------------------------
    'It serves its own workbook and holds the shortcut, and this copy saw that
        Set ClosingBook = Excel.Application.Workbooks.Add
        TST_DP_AddRegistryEntryForTest DEAD_TOKEN, "workbook", ClosingBook.Name
        TST_DP_WriteShortcutHolderForTest DEAD_TOKEN
        M_Lifecycle_Reconcile
        TST_DP_AssertEqualsString "A copy that runs keeps its shortcut", _
            DEAD_TOKEN, TST_DP_ReadShortcutHolderForTest()
    'Its workbook closes and nothing writes the list; the next selection notices
        ClosingBook.Close SaveChanges:=False
        Set ClosingBook = Nothing
        gTST_DP_HostWorkbook.Activate
        M_Lifecycle_Reconcile OnlyIfChanged:=True
        TST_DP_AssertEqualsLong "The short form removes a copy that closed", _
            0, VBA.InStr(1, TST_DP_ReadRegistryTextForTest(), _
            "/" & DEAD_TOKEN & "|", vbBinaryCompare)
        TST_DP_AssertEqualsString "The short form takes its shortcut over", _
            OwnToken, TST_DP_ReadShortcutHolderForTest()

'-------------------------------------------------------------------------------
' A VANISHED ENTRY
'-------------------------------------------------------------------------------
    'The copy that lost it registers again, after the one that is there
        TST_DP_WriteRegistryTextForTest VBA.vbNullString
        TST_DP_AddRegistryEntryForTest OTHER_TOKEN, "workbook", ProbeBook.Name
        M_Lifecycle_Reconcile
        TST_DP_AssertTrue "A vanished entry comes back", M_Lease_IsOwner()
        TST_DP_AssertEqualsString "It comes back with the same token", _
            OwnToken, M_Lease_LocalOwnerId()
        TST_DP_AssertEqualsString "The other copy is now the first", _
            OTHER_TOKEN, TST_DP_ReadLeaseOwnerForTest()

'-------------------------------------------------------------------------------
' STOP
'-------------------------------------------------------------------------------
    'Only this copy's entry goes
        DP_Stop
        TST_DP_AssertTrue "A stop beside another copy succeeds", _
            M_Lifecycle_Test_LastSucceeded()
        TextBefore = TST_DP_ReadRegistryTextForTest()
        TST_DP_AssertEqualsLong "A stop leaves one entry", _
            1, UBound(VBA.Split(TextBefore, "/"))
        TST_DP_AssertEqualsString "A stop leaves the other copy's entry", _
            OTHER_TOKEN, TST_DP_ReadLeaseOwnerForTest()
        TST_DP_AssertTrue "A stop leaves the marker for earlier releases", _
            TST_DP_LeaseBarExistsForTest()

'-------------------------------------------------------------------------------
' A COPY THAT IS NOT RUNNING
'-------------------------------------------------------------------------------
    'After its stop this copy takes no part any more
        M_Lifecycle_Reconcile
        TST_DP_AssertEqualsString "A stopped copy does not register again", _
            TextBefore, TST_DP_ReadRegistryTextForTest()

End Sub

Public Sub TST_DP_RunSuite_StopWithoutOwnership()

'
'-------------------------------------------------------------------------------
'                         STOP WITHOUT OWNERSHIP SUITE
'-------------------------------------------------------------------------------
' PURPOSE
'   Validates that DP_Stop, for a project that does not own the provider lease,
'   never reports a refusal and touches nothing, and that a vanished lease is
'   reclaimed and stopped as the owner
'
' WHY THIS EXISTS
'   DP_Stop runs from Workbook_BeforeClose. A copy that never started used to
'   show "Another copy of the Date / Time Picker is already active" at every
'   Excel exit, although no other copy existed (#115)
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Drives DP_Stop through four non-owner states and asserts the refusal count,
'   the observed outcome and the lease left behind:
'     - no token, no lease              quiet
'     - no token, another owner's lease quiet, owner's lease intact
'     - token, lease gone               reclaimed, stopped quietly (#113)
'     - token, unreadable lease         quiet, lease intact, bar and registry
'
' ERROR POLICY
'   Records suite-level failures and continues. Always restores refusal
'   reporting and leaves the run owning the lease
'
' DEPENDENCIES
'   DP_Stop
'   M_Lease_TryAcquire
'   M_Lease_Test_ClearOwnerToken
'   TST_DP_ActAsOtherCopyForTest
'   M_Lease_Test_SilenceRefusalReport
'   M_Lease_Test_RefusalReportCount
'   M_Lifecycle_Test_LastOperation
'   M_Lifecycle_Test_LastSucceeded
'
' NOTES
'   The unreadable lease is a lease bar with no marker control and no registry,
'   which M_Lease_IsBlocked takes for the lease of an earlier release. The kept token is what would let the stop claim a
'   lease that it mistook for a free one
'
' Author: Daniele Penza
' Updated: 2027-01-01
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME As String = "M_cDP_TestRuntime.TST_DP_RunSuite_StopWithoutOwnership"    'Current procedure name

    Const LEASE_BAR         As String = "__VBA_DATETIMEPICKER_RUNTIME_PROVIDER_LEASE__" 'Runtime-provider lease bar name

    Dim RefusalsBefore      As Long         'Refusal count before a stop
    Dim OwnerToken          As String       'Lease token planted as the foreign owner
    Dim AmbiguousBar        As Object       'Lease bar created without a marker

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
        On Error GoTo SuiteFail
        gTST_DP_CurrentSuite = "StopWithoutOwnership"
    'Silence the modal so a reported refusal is counted instead of shown
        M_Lease_Test_SilenceRefusalReport True

'-------------------------------------------------------------------------------
' NO TOKEN, NO LEASE: A COPY THAT NEVER STARTED
'-------------------------------------------------------------------------------
        TST_DP_ForceClearLeaseForTest
        M_Lease_Test_ClearOwnerToken
        RefusalsBefore = M_Lease_Test_RefusalReportCount()
        DP_Stop
        TST_DP_AssertEqualsLong "Never-started stop reports no refusal", _
            RefusalsBefore, M_Lease_Test_RefusalReportCount()
        TST_DP_AssertEqualsString "Never-started stop is observable", _
            "DP_Stop", M_Lifecycle_Test_LastOperation()
        TST_DP_AssertFalse "Never-started stop is not recorded as a success", _
            M_Lifecycle_Test_LastSucceeded()
        TST_DP_AssertEqualsString "Never-started stop creates no lease", _
            VBA.vbNullString, TST_DP_ReadLeaseOwnerForTest()

'-------------------------------------------------------------------------------
' NO TOKEN, ANOTHER PROVIDER'S LEASE
'-------------------------------------------------------------------------------
        TST_DP_AssertTrue "Foreign-lease setup acquires a free lease", _
            M_Lease_TryAcquire()
        OwnerToken = TST_DP_ReadLeaseOwnerForTest()
        TST_DP_ActAsOtherCopyForTest
        RefusalsBefore = M_Lease_Test_RefusalReportCount()
        DP_Stop
        TST_DP_AssertEqualsLong "Stop under another owner's lease reports no refusal", _
            RefusalsBefore, M_Lease_Test_RefusalReportCount()
        TST_DP_AssertEqualsString "Stop under another owner's lease leaves it intact", _
            OwnerToken, TST_DP_ReadLeaseOwnerForTest()

'-------------------------------------------------------------------------------
' TOKEN HELD, LEASE GONE
'-------------------------------------------------------------------------------
        TST_DP_ForceClearLeaseForTest
        TST_DP_AssertTrue "Lost-lease setup acquires a free lease", _
            M_Lease_TryAcquire()
        TST_DP_ForceClearLeaseForTest
        RefusalsBefore = M_Lease_Test_RefusalReportCount()
        DP_Stop
        TST_DP_AssertEqualsLong "Stop with a token but no lease reports no refusal", _
            RefusalsBefore, M_Lease_Test_RefusalReportCount()
        TST_DP_AssertTrue "Stop with a token but no lease reclaims and succeeds", _
            M_Lifecycle_Test_LastSucceeded()
        TST_DP_AssertTrue "Stop with a token but no lease records the reclaim", _
            M_Lifecycle_Test_LastLeaseAcquiredThisCall()
        TST_DP_AssertFalse "Stop with a token but no lease leaves no lease bar", _
            TST_DP_LeaseBarExistsForTest()
        TST_DP_AssertEqualsString "Stop with a token but no lease leaves no registry", _
            VBA.vbNullString, TST_DP_ReadRegistryTextForTest()
        TST_DP_AssertFalse "Stop with a token but no lease leaves no token", _
            M_Lifecycle_Test_HasLocalOwnerToken()

'-------------------------------------------------------------------------------
' NO TOKEN, UNREADABLE LEASE
'-------------------------------------------------------------------------------
        TST_DP_ForceClearLeaseForTest
        TST_DP_AssertTrue "Unreadable-lease setup acquires a free lease", _
            M_Lease_TryAcquire()
        TST_DP_ForceClearLeaseForTest
        Set AmbiguousBar = Excel.Application.CommandBars.Add( _
            Name:=LEASE_BAR, Temporary:=True)
        RefusalsBefore = M_Lease_Test_RefusalReportCount()
        DP_Stop
        TST_DP_AssertEqualsLong "Stop under an unreadable lease reports no refusal", _
            RefusalsBefore, M_Lease_Test_RefusalReportCount()
        TST_DP_AssertTrue "Stop under an unreadable lease leaves the bar in place", _
            TST_DP_LeaseBarExistsForTest()
        Set AmbiguousBar = Nothing
    'Repeat with a registry that cannot be interpreted
        TST_DP_ForceClearLeaseForTest
        TST_DP_WriteRegistryTextForTest "?"
        RefusalsBefore = M_Lease_Test_RefusalReportCount()
        DP_Stop
        TST_DP_AssertEqualsLong "Stop under an unreadable registry reports no refusal", _
            RefusalsBefore, M_Lease_Test_RefusalReportCount()
        TST_DP_AssertEqualsString "Stop under an unreadable registry leaves it as it is", _
            "?", TST_DP_ReadRegistryTextForTest()

'-------------------------------------------------------------------------------
' EXIT PROCEDURE
'-------------------------------------------------------------------------------
SuiteExit:
    'Restore reporting so a genuine conflict is never hidden from the operator
        M_Lease_Test_SilenceRefusalReport False
    'Leave the run owning the lease, as it did before this suite
        Set AmbiguousBar = Nothing
        TST_DP_ForceClearLeaseForTest
        M_Lease_Test_ClearOwnerToken
        M_Lease_TryAcquire
    'Exit after the suite completes
        Exit Sub

'-------------------------------------------------------------------------------
' ERROR HANDLER
'-------------------------------------------------------------------------------
SuiteFail:
    'Record the failure and clear the error
        TST_DP_RecordFail "Stop without ownership suite", _
            "Error " & VBA.CStr(Err.Number) & " - " & Err.Description
        Err.Clear
    'Restore reporting and lease state regardless
        Resume SuiteExit

End Sub

Private Function TST_DP_LeaseBarExistsForTest() As Boolean

'
'-------------------------------------------------------------------------------
'                           LEASE BAR EXISTS FOR TEST
'-------------------------------------------------------------------------------
' PURPOSE
'   Reports whether a provider lease bar exists, whatever it carries.
'
' WHY THIS EXISTS
'   TST_DP_ReadLeaseMarkerForTest returns an empty string both when the lease
'   bar is absent and when it has no marker.
'   TST_DP_RunSuite_StopWithoutOwnership needs to tell those apart, for example
'   to assert that an unreadable lease bar is left in place
'
' INPUTS
'   None
'
' RETURNS
'   True when a command bar with the runtime-provider lease bar name exists,
'   with or without a marker control. False when it does not, or when the
'   lookup fails
'
' BEHAVIOR
'   Resolves the lease command bar by name with errors suppressed and reports
'   whether a reference came back
'
' ERROR POLICY
'   Never raises. Lookup errors are suppressed and cleared
'
' DEPENDENCIES
'   Excel.Application.CommandBars
'
' NOTES
'   The lease bar name is duplicated from M_DP_Registry, where it is Private
'
' Author: Daniele Penza
' Updated: 2026-10-01
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME     As String = "M_cDP_TestRuntime.TST_DP_LeaseBarExistsForTest"    'Current procedure name

    Const LEASE_BAR     As String = "__VBA_DATETIMEPICKER_RUNTIME_PROVIDER_LEASE__" 'Runtime-provider lease bar name

    Dim LeaseBar        As Object       'Resolved lease command bar

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
    'Never let a probe raise into a test
        On Error Resume Next
    'Set safe default result
        TST_DP_LeaseBarExistsForTest = False

'-------------------------------------------------------------------------------
' RESOLVE LEASE BAR
'-------------------------------------------------------------------------------
    'Resolve the lease bar by name, whatever it carries
        Set LeaseBar = Excel.Application.CommandBars(LEASE_BAR)

'-------------------------------------------------------------------------------
' RETURN VALUE
'-------------------------------------------------------------------------------
    'Report whether the lease bar resolved
        TST_DP_LeaseBarExistsForTest = Not (LeaseBar Is Nothing)

'-------------------------------------------------------------------------------
' CLEAN UP
'-------------------------------------------------------------------------------
    'Release object references
        Set LeaseBar = Nothing
    'Clear any suppressed probe error
        Err.Clear

End Function

Private Function TST_DP_ReadLeaseMarkerForTest() As String

'
'-------------------------------------------------------------------------------
'                             READ THE LEASE MARKER
'-------------------------------------------------------------------------------
' PURPOSE
'   Reads the text on the lease command bar directly
'
' WHY THIS EXISTS
'   The marker is what releases before v1.4.0 read as a lease
'
' INPUTS
'   None
'
' RETURNS
'   The text of the first owner control, or an empty string when there is none
'
' BEHAVIOR
'   Resolves the bar by name and scans its controls for the owner tag
'
' ERROR POLICY
'   Never raises. Probe errors are suppressed and cleared
'
' DEPENDENCIES
'   Excel.Application.CommandBars
'
' NOTES
'   The bar name and the tag are duplicated from M_DP_Registry, where they are
'   Private
'
' Author: Daniele Penza
' Updated: 2026-12-31
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME     As String = "M_cDP_TestRuntime.TST_DP_ReadLeaseMarkerForTest"   'Current procedure name

    Const LEASE_BAR     As String = "__VBA_DATETIMEPICKER_RUNTIME_PROVIDER_LEASE__"     'Lease command bar name
    Const MARKER_TAG    As String = "VBA_DATETIMEPICKER_RUNTIME_LEASE_OWNER"            'Owner control tag

    Dim Ctl             As Object       'Current control on the lease bar

'-------------------------------------------------------------------------------
' READ
'-------------------------------------------------------------------------------
    'Never let a probe raise into a test
        On Error Resume Next
    'Report the first owner control found
        For Each Ctl In Excel.Application.CommandBars(LEASE_BAR).Controls
            If VBA.StrComp(Ctl.Tag, MARKER_TAG, vbBinaryCompare) = 0 Then
                TST_DP_ReadLeaseMarkerForTest = Ctl.Parameter
                Exit For
            End If
        Next Ctl
    'Release the reference and clear any suppressed probe error
        Set Ctl = Nothing
        Err.Clear

End Function

Private Sub TST_DP_PlantLeaseBarForTest(ByVal MarkerText As String)

'
'-------------------------------------------------------------------------------
'                               PLANT A LEASE BAR
'-------------------------------------------------------------------------------
' PURPOSE
'   Creates the lease command bar with a given owner text
'
' WHY THIS EXISTS
'   The suite needs the lease of an earlier release, which it cannot run
'
' INPUTS
'   MarkerText
'     Text of the owner control
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Adds a hidden, temporary bar with one owner control, as releases before
'   v1.4.0 do
'
' ERROR POLICY
'   Has no handler: an error raises to the calling suite
'
' DEPENDENCIES
'   Excel.Application.CommandBars
'
' NOTES
'   Harness-only. TST_DP_ForceClearLeaseForTest deletes the bar
'
' Author: Daniele Penza
' Updated: 2026-12-31
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME     As String = "M_cDP_TestRuntime.TST_DP_PlantLeaseBarForTest" 'Current procedure name

    Const LEASE_BAR     As String = "__VBA_DATETIMEPICKER_RUNTIME_PROVIDER_LEASE__" 'Lease command bar name
    Const MARKER_TAG    As String = "VBA_DATETIMEPICKER_RUNTIME_LEASE_OWNER"        'Owner control tag

    Dim LeaseBar        As Object       'New lease command bar
    Dim Ctl             As Object       'Its owner control

'-------------------------------------------------------------------------------
' PLANT
'-------------------------------------------------------------------------------
    'Create the bar and its owner control
        Set LeaseBar = Excel.Application.CommandBars.Add(Name:=LEASE_BAR, Temporary:=True)
        LeaseBar.Visible = False
        Set Ctl = LeaseBar.Controls.Add(Temporary:=True)
        Ctl.Tag = MARKER_TAG
        Ctl.Parameter = MarkerText
    'Release object references
        Set Ctl = Nothing
        Set LeaseBar = Nothing

End Sub

Public Sub TST_DP_RunSuite_RuntimeAdmission()

'
'-------------------------------------------------------------------------------
'                            RUNTIME ADMISSION SUITE
'-------------------------------------------------------------------------------
' PURPOSE
'   Proves every supported and callback-driven entry path refuses to act while
'   an earlier release holds the lease, and succeeds idempotently while this
'   project owns one
'
' WHY THIS EXISTS
'   The ProviderLease suite covers the lease primitive. It never drives a real
'   entry point, which is exactly how v1.2.0 shipped with DP_Show and DP_Preload
'   reaching M_Picker_EnsureManager without proving ownership
'
'   This suite exercises the public paths themselves, so a future change that
'   removes an admission call fails here rather than in a user's session
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Plants the lease of a release before v1.4.0, which must run alone, then
'   drives each entry path and asserts that no
'   manager, form or shared registration appeared, and that the path refused
'
'   Drives the keyboard shortcut, right-click and grid-icon setters the same
'   way: under the foreign lease each one stores and saves its value, refuses,
'   and leaves the owner's right-click entries, grid icon and lease untouched.
'   With no lease at all they save silently and take nothing. As the owner they
'   still apply at once (#194)
'
'   Calls the menu update and removal directly under the foreign lease too, and
'   asserts the owner's entries stay as they were (#14)
'
' ERROR POLICY
'   Records a suite-level failure and continues
'
'   On every path, leaves the run owning the lease, restores the three
'   integration settings as the owner, and re-enables refusal reporting
'
' DEPENDENCIES
'   DP_Show, DP_Preload, DP_Start, DP_Stop, DP_RepairRuntime
'   M_Lease_TryAcquire, M_Lease_IsOwner, M_Lease_IsBlocked
'   M_Lease_Test_SilenceRefusalReport
'   M_Settings_* integration getters and setters
'   M_Picker_EnsureManager
'   M_ContextMenu_Update, M_ContextMenu_Remove
'   TST_DP_ReadLeaseOwnerForTest, TST_DP_ForceClearLeaseForTest
'   TST_DP_PlantLeaseBarForTest, TST_DP_ReadLeaseMarkerForTest
'   TST_DP_PlantMenuEntriesForTest, TST_DP_DeleteMenuEntriesForTest
'
' NOTES
'   Refusal reporting is silenced for the duration. Application.DisplayAlerts
'   does not suppress VBA.MsgBox, so without this the run would block on a modal
'   dialog at the first refused entry point
'
'   Silencing is restored in both exit paths. A run that left it enabled would
'   hide genuine provider conflicts from the operator
'
'   Excel exposes no getter for Application.OnKey, so the keyboard setter's
'   binding cannot be read back (#42). Its refusal is asserted instead: the
'   refusal is reported only on the branch that skips the OnKey update
'
'   The three integration settings are captured on entry and restored, as the
'   owner, in both exit paths
'
' Author: Daniele Penza
' Updated: 2027-01-01
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME         As String = "M_cDP_TestRuntime.TST_DP_RunSuite_RuntimeAdmission"    'Current procedure name

    Const EARLIER_TOKEN     As String = "TST-LEGACY-TOKEN"  'Token an earlier release writes

    Dim EventsBefore        As Boolean      'Application.EnableEvents on entry
    Dim OwnerToken          As String       'Lease token planted as the foreign owner
    Dim RefusalsBefore      As Long         'Refusal count before an entry path runs
    Dim ManagerAfter        As Boolean      'True when a manager exists after a refused path
    Dim FormAfter           As Boolean      'True when the picker form is loaded after a refused path
    Dim GuardHeld           As Boolean      'True when the direct-admission backstop raised
    Dim OwnerSurvived       As Boolean      'True when the owner's lease outlived a refused teardown
    Dim SavedShowRightClick As Boolean      'Right-click setting before the suite
    Dim SavedShowGridIcon   As Boolean      'Grid-icon setting before the suite
    Dim SavedKeyboard       As Boolean      'Keyboard shortcut setting before the suite
    Dim MenuBefore          As Long         'Right-click controls before a setter runs
    Dim IconsBefore         As Long         'Grid icons before a setter runs
    Dim OwnerIcon           As Excel.Shape  'Stand-in for the owner's grid icon

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
    'Route failures to the suite handler and name the suite
        On Error GoTo SuiteFail
        gTST_DP_CurrentSuite = "RuntimeAdmission"

'-------------------------------------------------------------------------------
' START FROM A KNOWN STATE
'-------------------------------------------------------------------------------
    'Silence the modal refusal report so the real entry paths stay drivable
        M_Lease_Test_SilenceRefusalReport True
    'Record the caller's Excel event state so the preservation check is honest
        EventsBefore = Excel.Application.EnableEvents
    'Capture the integration settings so the suite leaves them as it found them
        SavedShowRightClick = M_Settings_GetShowRightClick()
        SavedShowGridIcon = M_Settings_GetShowGridIcon()
        SavedKeyboard = M_Settings_GetEnableKeyboardShortcut()
    'Begin from a defined position, with no entry or icon of an earlier suite
        TST_DP_ForceClearLeaseForTest
        TST_DP_DeleteMenuEntriesForTest
        M_GridIcon_PurgeAll
        Set gDP_Manager = Nothing

'-------------------------------------------------------------------------------
' PLANT A FOREIGN LEASE
'-------------------------------------------------------------------------------
    'An earlier release must run alone, so its lease keeps this copy out
        M_Lease_Test_ClearOwnerToken
        TST_DP_PlantLeaseBarForTest EARLIER_TOKEN
        OwnerToken = TST_DP_ReadLeaseMarkerForTest()
        TST_DP_AssertEqualsString "Admission setup planted a lease token", _
            EARLIER_TOKEN, OwnerToken
        TST_DP_AssertTrue "The planted lease keeps this project out", M_Lease_IsBlocked()
        TST_DP_AssertFalse "This project does not own the planted lease", _
            M_Lease_IsOwner()

'-------------------------------------------------------------------------------
' FOREIGN LEASE + DP_SHOW
'-------------------------------------------------------------------------------
    'The shared boundary for every interactive open path
        RefusalsBefore = M_Lease_Test_RefusalReportCount()
        Set gDP_Manager = Nothing
        DP_Show
        TST_DP_AssertTrue "DP_Show refuses under a foreign lease", _
            (M_Lease_Test_RefusalReportCount() > RefusalsBefore)
        ManagerAfter = Not (gDP_Manager Is Nothing)
        TST_DP_AssertFalse "DP_Show creates no manager under a foreign lease", _
            ManagerAfter
        FormAfter = TST_DP_IsPickerFormLoadedForTest()
        TST_DP_AssertFalse "DP_Show loads no form under a foreign lease", FormAfter
        TST_DP_AssertEqualsString "DP_Show does not disturb the owner's lease", _
            OwnerToken, TST_DP_ReadLeaseMarkerForTest()

'-------------------------------------------------------------------------------
' FOREIGN LEASE + DP_PRELOAD
'-------------------------------------------------------------------------------
    'Preload refuses silently, so ownership is what proves it declined
        Set gDP_Manager = Nothing
        DP_Preload
        TST_DP_AssertFalse "DP_Preload creates no manager under a foreign lease", _
            Not (gDP_Manager Is Nothing)
        TST_DP_AssertFalse "DP_Preload loads no hidden form under a foreign lease", _
            TST_DP_IsPickerFormLoadedForTest()
        TST_DP_AssertEqualsString "DP_Preload does not disturb the owner's lease", _
            OwnerToken, TST_DP_ReadLeaseMarkerForTest()

'-------------------------------------------------------------------------------
' FOREIGN LEASE + DP_CLICK
'-------------------------------------------------------------------------------
    'Delegates through DP_OpenForActiveCell into DP_Show
        RefusalsBefore = M_Lease_Test_RefusalReportCount()
        Set gDP_Manager = Nothing
        DP_Click
        TST_DP_AssertTrue "DP_Click refuses under a foreign lease", _
            (M_Lease_Test_RefusalReportCount() > RefusalsBefore)
        TST_DP_AssertFalse "DP_Click creates no manager under a foreign lease", _
            Not (gDP_Manager Is Nothing)

'-------------------------------------------------------------------------------
' FOREIGN LEASE + DP_OPENFORACTIVECELL
'-------------------------------------------------------------------------------
    'The keyboard and grid-icon paths both arrive here
        RefusalsBefore = M_Lease_Test_RefusalReportCount()
        Set gDP_Manager = Nothing
        DP_OpenForActiveCell
        TST_DP_AssertTrue "DP_OpenForActiveCell refuses under a foreign lease", _
            (M_Lease_Test_RefusalReportCount() > RefusalsBefore)
        TST_DP_AssertFalse _
            "DP_OpenForActiveCell creates no manager under a foreign lease", _
            Not (gDP_Manager Is Nothing)

'-------------------------------------------------------------------------------
' FOREIGN LEASE + RIBBON_SHOWPICKER
'-------------------------------------------------------------------------------
    'The Ribbon callback passes an IRibbonControl it never dereferences, so
    'Nothing is a valid stand-in for the Excel-supplied argument
        RefusalsBefore = M_Lease_Test_RefusalReportCount()
        Set gDP_Manager = Nothing
        Ribbon_ShowPicker Nothing
        TST_DP_AssertTrue "Ribbon_ShowPicker refuses under a foreign lease", _
            (M_Lease_Test_RefusalReportCount() > RefusalsBefore)
        TST_DP_AssertFalse _
            "Ribbon_ShowPicker creates no manager under a foreign lease", _
            Not (gDP_Manager Is Nothing)

'-------------------------------------------------------------------------------
' DIRECT MANAGER ADMISSION CANNOT BYPASS THE GUARD
'-------------------------------------------------------------------------------
    'M_Picker_EnsureManager is technically public. Calling it directly under a
    'foreign lease must fail closed rather than bootstrap a second runtime
        Set gDP_Manager = Nothing
        GuardHeld = False
        On Error Resume Next
        M_Picker_EnsureManager
        GuardHeld = (Err.Number <> 0)
        Err.Clear
    'Restore this procedure's own handler after its own error-mode change
        On Error GoTo SuiteFail
        TST_DP_AssertTrue _
            "Direct M_Picker_EnsureManager admission is refused", GuardHeld
        TST_DP_AssertFalse _
            "Direct admission creates no manager under a foreign lease", _
            Not (gDP_Manager Is Nothing)

'-------------------------------------------------------------------------------
' FOREIGN LEASE + RIGHT-CLICK SETTER
'-------------------------------------------------------------------------------
    'Enabling from a copy that does not own the runtime stores the value and
    'refuses, without adding an entry
        RefusalsBefore = M_Lease_Test_RefusalReportCount()
        M_Settings_SetShowRightClick True
        TST_DP_AssertTrue "SetShowRightClick True refuses under a foreign lease", _
            (M_Lease_Test_RefusalReportCount() > RefusalsBefore)
        TST_DP_AssertTrue "SetShowRightClick True is stored under a foreign lease", _
            M_Settings_GetShowRightClick()
        TST_DP_AssertEqualsLong _
            "SetShowRightClick True adds no entry under a foreign lease", _
            0, TST_DP_ContextMenuControlCount()
    'The update itself adds nothing either, whoever calls it
        M_ContextMenu_Update
        TST_DP_AssertEqualsLong _
            "A direct menu update adds no entry under a foreign lease", _
            0, TST_DP_ContextMenuControlCount()
    'Give the owner its registered entries, with the token of its lease
        TST_DP_PlantMenuEntriesForTest OwnerToken
        MenuBefore = TST_DP_ContextMenuControlCount()
        TST_DP_AssertTrue "Setter setup: the owner's right-click entries exist", _
            (MenuBefore > 0)
    'Disabling from that copy must not remove the owner's entries
        RefusalsBefore = M_Lease_Test_RefusalReportCount()
        M_Settings_SetShowRightClick False
        TST_DP_AssertTrue "SetShowRightClick False refuses under a foreign lease", _
            (M_Lease_Test_RefusalReportCount() > RefusalsBefore)
        TST_DP_AssertFalse "SetShowRightClick False is stored under a foreign lease", _
            M_Settings_GetShowRightClick()
        TST_DP_AssertEqualsLong _
            "SetShowRightClick False keeps the owner's entries under a foreign lease", _
            MenuBefore, TST_DP_ContextMenuControlCount()
    'Repeating the unchanged value takes the resync branch; it must not either
        RefusalsBefore = M_Lease_Test_RefusalReportCount()
        M_Settings_SetShowRightClick False
        TST_DP_AssertTrue _
            "Unchanged SetShowRightClick refuses under a foreign lease", _
            (M_Lease_Test_RefusalReportCount() > RefusalsBefore)
        TST_DP_AssertEqualsLong _
            "Unchanged SetShowRightClick keeps the owner's entries", _
            MenuBefore, TST_DP_ContextMenuControlCount()
    'A direct removal keeps them as well
        M_ContextMenu_Remove
        TST_DP_AssertEqualsLong _
            "A direct menu removal keeps the owner's entries under a foreign lease", _
            MenuBefore, TST_DP_ContextMenuControlCount()
    'Remove the stand-in entries
        TST_DP_DeleteMenuEntriesForTest

'-------------------------------------------------------------------------------
' FOREIGN LEASE + GRID-ICON SETTER
'-------------------------------------------------------------------------------
    'Enabling stores the value and refuses; it creates nothing by itself
        RefusalsBefore = M_Lease_Test_RefusalReportCount()
        M_Settings_SetShowGridIcon True
        TST_DP_AssertTrue "SetShowGridIcon True refuses under a foreign lease", _
            (M_Lease_Test_RefusalReportCount() > RefusalsBefore)
        TST_DP_AssertTrue "SetShowGridIcon True is stored under a foreign lease", _
            M_Settings_GetShowGridIcon()
    'Give the owner a grid icon, standing in for the one its runtime holds. This
    'project creates none under a foreign lease, so the shape is planted
        Set OwnerIcon = TST_DP_AddNamedShapeForTest( _
            gTST_DP_ScratchSheet, _
            DP_GRID_ICON_NAME, _
            "DatePicker Grid Entry Point | dp-owner-v1=" & OwnerToken)
        IconsBefore = _
            TST_DP_CountNamedShapes(gTST_DP_HostWorkbook, DP_GRID_ICON_NAME)
        TST_DP_AssertEqualsLong "Setter setup: the owner's grid icon exists", _
            1, IconsBefore
    'Disabling from that copy must not delete the owner's icon
        RefusalsBefore = M_Lease_Test_RefusalReportCount()
        M_Settings_SetShowGridIcon False
        TST_DP_AssertTrue "SetShowGridIcon False refuses under a foreign lease", _
            (M_Lease_Test_RefusalReportCount() > RefusalsBefore)
        TST_DP_AssertFalse "SetShowGridIcon False is stored under a foreign lease", _
            M_Settings_GetShowGridIcon()
        TST_DP_AssertEqualsLong _
            "SetShowGridIcon False keeps the owner's icon under a foreign lease", _
            IconsBefore, _
            TST_DP_CountNamedShapes(gTST_DP_HostWorkbook, DP_GRID_ICON_NAME)
    'Repeating the unchanged value takes the stale-icon branch; it must not either
        RefusalsBefore = M_Lease_Test_RefusalReportCount()
        M_Settings_SetShowGridIcon False
        TST_DP_AssertTrue _
            "Unchanged SetShowGridIcon refuses under a foreign lease", _
            (M_Lease_Test_RefusalReportCount() > RefusalsBefore)
        TST_DP_AssertEqualsLong _
            "Unchanged SetShowGridIcon keeps the owner's icon", _
            IconsBefore, _
            TST_DP_CountNamedShapes(gTST_DP_HostWorkbook, DP_GRID_ICON_NAME)
    'A direct removal and a direct purge keep it as well
        M_GridIcon_Remove
        M_GridIcon_PurgeAll
        TST_DP_AssertEqualsLong _
            "A direct icon purge keeps the owner's icon under a foreign lease", _
            IconsBefore, _
            TST_DP_CountNamedShapes(gTST_DP_HostWorkbook, DP_GRID_ICON_NAME)
    'Remove the stand-in icon
        OwnerIcon.Delete
        Set OwnerIcon = Nothing

'-------------------------------------------------------------------------------
' FOREIGN LEASE + KEYBOARD SHORTCUT SETTER
'-------------------------------------------------------------------------------
    'Application.OnKey has no getter, so the binding cannot be read back (#42).
    'The refusal is reported only on the branch that skips the OnKey update,
    'which is what these assertions prove, together with the stored value
        RefusalsBefore = M_Lease_Test_RefusalReportCount()
        M_Settings_SetEnableKeyboardShortcut False
        TST_DP_AssertTrue _
            "SetEnableKeyboardShortcut False refuses under a foreign lease", _
            (M_Lease_Test_RefusalReportCount() > RefusalsBefore)
        TST_DP_AssertFalse _
            "SetEnableKeyboardShortcut False is stored under a foreign lease", _
            M_Settings_GetEnableKeyboardShortcut()
        RefusalsBefore = M_Lease_Test_RefusalReportCount()
        M_Settings_SetEnableKeyboardShortcut True
        TST_DP_AssertTrue _
            "SetEnableKeyboardShortcut True refuses under a foreign lease", _
            (M_Lease_Test_RefusalReportCount() > RefusalsBefore)
        TST_DP_AssertTrue _
            "SetEnableKeyboardShortcut True is stored under a foreign lease", _
            M_Settings_GetEnableKeyboardShortcut()

'-------------------------------------------------------------------------------
' FOREIGN LEASE: SETTER VALUES ARE SAVED AND THE LEASE IS UNTOUCHED
'-------------------------------------------------------------------------------
    'Reload from persisted storage: a refused setter still saves the preference
        M_Settings_Load
        TST_DP_AssertFalse "Right-click value set under a foreign lease was saved", _
            M_Settings_GetShowRightClick()
        TST_DP_AssertFalse "Grid-icon value set under a foreign lease was saved", _
            M_Settings_GetShowGridIcon()
        TST_DP_AssertTrue "Keyboard value set under a foreign lease was saved", _
            M_Settings_GetEnableKeyboardShortcut()
    'No setter may take, rewrite or release the owner's lease
        TST_DP_AssertEqualsString "Refused setters do not disturb the owner's lease", _
            OwnerToken, TST_DP_ReadLeaseMarkerForTest()

'-------------------------------------------------------------------------------
' A REFUSED COPY CANNOT TEAR DOWN THE OWNER
'-------------------------------------------------------------------------------
    'DP_Stop and DP_RepairRuntime already gate on ownership. This proves the
    'admission work did not weaken that
        DP_Stop
        OwnerSurvived = (VBA.StrComp(TST_DP_ReadLeaseMarkerForTest(), OwnerToken, _
            vbBinaryCompare) = 0)
        TST_DP_AssertTrue "A refused copy cannot stop the owner's runtime", _
            OwnerSurvived
        DP_RepairRuntime
        TST_DP_AssertEqualsString "A refused copy cannot repair the owner", _
            OwnerToken, TST_DP_ReadLeaseMarkerForTest()

'-------------------------------------------------------------------------------
' CALLER EXCEL EVENT STATE IS PRESERVED
'-------------------------------------------------------------------------------
    'No refused path may leave Application.EnableEvents changed
        TST_DP_AssertTrue "Refused paths preserve Application.EnableEvents", _
            (Excel.Application.EnableEvents = EventsBefore)

'-------------------------------------------------------------------------------
' NO LEASE + SETTERS SAVE SILENTLY AND TAKE NOTHING
'-------------------------------------------------------------------------------
    'Before any copy starts, a setter is an ordinary preference write. It must
    'not report a refusal, take the free lease or register anything
        TST_DP_ForceClearLeaseForTest
        M_ContextMenu_Remove
        RefusalsBefore = M_Lease_Test_RefusalReportCount()
        M_Settings_SetShowRightClick False
        M_Settings_SetShowRightClick True
        M_Settings_SetShowGridIcon True
        M_Settings_SetEnableKeyboardShortcut True
        TST_DP_AssertEqualsLong "Setters report no refusal while no lease is held", _
            RefusalsBefore, M_Lease_Test_RefusalReportCount()
        TST_DP_AssertEqualsLong "Setters take no lease while none is held", _
            0, VBA.LenB(TST_DP_ReadLeaseOwnerForTest())
        TST_DP_AssertEqualsLong _
            "SetShowRightClick adds no entry while no lease is held", _
            0, TST_DP_ContextMenuControlCount()
        TST_DP_AssertTrue "SetShowRightClick is stored while no lease is held", _
            M_Settings_GetShowRightClick()
        TST_DP_AssertTrue "SetShowGridIcon is stored while no lease is held", _
            M_Settings_GetShowGridIcon()

'-------------------------------------------------------------------------------
' OWNER LEASE + SUPPORTED PATHS SUCCEED IDEMPOTENTLY
'-------------------------------------------------------------------------------
    'Reclaim the lease the only way a project can once its token is gone
        TST_DP_ForceClearLeaseForTest
        Set gDP_Manager = Nothing
        TST_DP_AssertTrue "The owner reacquires a cleared lease", _
            M_Lease_TryAcquire()
    'Admission must be idempotent for the owner, not a one-shot
        RefusalsBefore = M_Lease_Test_RefusalReportCount()
        DP_Start
        TST_DP_AssertTrue "DP_Start succeeds for the owner", M_Lease_IsOwner()
        TST_DP_AssertTrue "DP_Start creates the manager for the owner", _
            Not (gDP_Manager Is Nothing)
        DP_Start
        TST_DP_AssertTrue "Repeated DP_Start remains owned and idempotent", _
            M_Lease_IsOwner()
        M_Picker_EnsureManager
        TST_DP_AssertTrue "Direct admission succeeds for the owner", _
            Not (gDP_Manager Is Nothing)
    'The owner's setters still apply at once (#194)
        M_Settings_SetShowRightClick False
        TST_DP_AssertEqualsLong "SetShowRightClick False removes the owner's entries", _
            0, TST_DP_ContextMenuControlCount()
        M_Settings_SetShowRightClick True
        TST_DP_AssertTrue "SetShowRightClick True registers the owner's entries", _
            (TST_DP_ContextMenuControlCount() > 0)
        M_Settings_SetShowGridIcon True
        IconsBefore = TST_DP_PlantGridIconForTest()
        TST_DP_AssertEqualsLong "Owner setup: the owner's grid icon exists", _
            1, IconsBefore
        M_Settings_SetShowGridIcon False
        TST_DP_AssertEqualsLong "SetShowGridIcon False removes the owner's icon", _
            0, TST_DP_CountNamedShapes(gTST_DP_HostWorkbook, DP_GRID_ICON_NAME)
        TST_DP_AssertEqualsString "No owner path reported a refusal", _
            VBA.CStr(RefusalsBefore), _
            VBA.CStr(M_Lease_Test_RefusalReportCount())

'-------------------------------------------------------------------------------
' FORCE RELEASE REMAINS EXPLICIT
'-------------------------------------------------------------------------------
    'Nothing above may have reclaimed a foreign lease automatically. The only
    'route back is the documented explicit call
        TST_DP_AssertTrue "Force release remains an explicit operator action", _
            (VBA.LenB(TST_DP_ReadLeaseOwnerForTest()) > 0)

'-------------------------------------------------------------------------------
' EXIT PROCEDURE
'-------------------------------------------------------------------------------
SuiteExit:
    'Never let restoration raise back into the suite handler
        On Error Resume Next
    'Leave the run owning the lease, as it did before this suite
        TST_DP_ForceClearLeaseForTest
        M_Lease_TryAcquire
    'Remove a stand-in icon that a failure left behind
        Set OwnerIcon = Nothing
        M_GridIcon_PurgeAll
    'Restore the integration settings as the owner, so their registrations
    'follow. Reporting is still silenced, so no setter can block on a modal
        M_Settings_SetShowRightClick SavedShowRightClick
        M_Settings_SetShowGridIcon SavedShowGridIcon
        M_Settings_SetEnableKeyboardShortcut SavedKeyboard
    'Restore reporting so a genuine conflict is never hidden from the operator
        M_Lease_Test_SilenceRefusalReport False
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
        TST_DP_RecordFail "Runtime admission suite", _
            "Error " & VBA.CStr(Err.Number) & " - " & Err.Description
        Err.Clear
    'Restore reporting, settings and lease state regardless
        Resume SuiteExit

End Sub

Private Function TST_DP_PlantGridIconForTest() As Long

'
'-------------------------------------------------------------------------------
'                           PLANT GRID ICON FOR TEST
'-------------------------------------------------------------------------------
' PURPOSE
'   Leaves exactly one tracked, hidden DatePicker grid icon on the scratch sheet
'   and returns how many grid icons the host workbook holds.
'
' WHY THIS EXISTS
'   It stands in for the icon an owning runtime already has, so a suite can
'   prove whether a later call removed it. It uses the component's own
'   pre-creation path, which creates nothing while the grid-icon setting is
'   disabled; the caller enables the setting first.
'
' INPUTS
'   None
'
' RETURNS
'   The number of shapes named DP_GRID_ICON_NAME across the host workbook after
'   the icon is created. The calling suites assert that it is 1
'
' BEHAVIOR
'   In order:
'     - Purges every grid icon with M_GridIcon_PurgeAll
'     - Turns ScreenUpdating on, pre-creates a hidden icon at D5 of the scratch
'       sheet, and turns ScreenUpdating off again
'     - Counts the grid icons in the host workbook
'
' ERROR POLICY
'   No handler of its own: an error propagates to the calling suite. An error
'   raised during creation leaves ScreenUpdating on
'
' DEPENDENCIES
'   M_GridIcon_PurgeAll, M_GridIcon_PreCreateHidden, TST_DP_CountNamedShapes,
'   gTST_DP_ScratchSheet, gTST_DP_HostWorkbook, DP_GRID_ICON_NAME
'
' NOTES
'   ScreenUpdating is raised around creation for the reason the PreCreateHidden
'   suite records, then returned to the harness run state.
'
' Author: Daniele Penza
' Updated: 2026-11-15
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' PLANT
'-------------------------------------------------------------------------------
    'Start from no icon anywhere, so the count below is this helper's alone
        M_GridIcon_PurgeAll
    'Create through the normal cold path with screen updating on
        Excel.Application.ScreenUpdating = True
        M_GridIcon_PreCreateHidden gTST_DP_ScratchSheet.Range("D5")
        Excel.Application.ScreenUpdating = False
    'Report what the host workbook now holds
        TST_DP_PlantGridIconForTest = _
            TST_DP_CountNamedShapes(gTST_DP_HostWorkbook, DP_GRID_ICON_NAME)

End Function

Public Sub TST_DP_RunSuite_RepairRuntime()

'
'-------------------------------------------------------------------------------
'                             REPAIR RUNTIME SUITE
'-------------------------------------------------------------------------------
' PURPOSE
'   Validates DP_RepairRuntime behavior after disabled Excel events and after
'   a simulated stale runtime state
'
' WHY THIS EXISTS
'   DP_RepairRuntime addresses the most common real-world DatePicker failure
'   mode: Application.EnableEvents = False left behind by an interrupted or
'   poorly-written macro, which silently kills all manager event routing.
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Preloads the picker form hidden, disables Application.EnableEvents,
'   verifies the disabled state, calls DP_RepairRuntime, and asserts that
'   events are re-enabled, the hidden form was unloaded, the manager is alive
'   and not busy, and context-menu and keyboard-shortcut integration is
'   synchronized.
'
'   Calls DP_RepairRuntime a second time against a healthy runtime to verify
'   that the procedure is safe to call when nothing is actually broken.
'
' ERROR POLICY
'   Records suite-level failures and continues.
'   Always restores Application.EnableEvents in the SuiteFail handler so a
'   failed repair call cannot leave Excel events disabled.
'
' DEPENDENCIES
'   DP_RepairRuntime
'   DP_Preload
'   M_Picker_EnsureManager
'   gDP_Manager
'   TST_DP_IsPickerFormLoadedForTest
'
' NOTES
'   A selection change keeps a hidden form loaded (#243), so DP_RepairRuntime
'   must still be the boundary that unloads it
'
'   DP_RepairRuntime raises outward on its own failure path and is not
'   followed by a re-arm. Handle_SelectionChange runs inside its call stack
'   and ends with On Error GoTo 0, but that statement belongs to
'   Handle_SelectionChange and cannot reach this suite's handler
'
'   This suite leaves Application.EnableEvents = True. A later suite that
'   activates gTST_DP_ScratchSheet must suppress events across the Activate
'   call, so the live manager does not react to the sheet switch and mutate
'   grid-icon, selection or transient state a test is about to assert. The
'   reason is test isolation, not error handling
'
'   The suite deliberately disables EnableEvents before calling DP_RepairRuntime.
'   The harness has already set EnableEvents = False for its own operation.
'   DP_RepairRuntime is expected to restore it to True.
'   The harness's own PrepareApplicationForRun state will be restored by the
'   cleanup path at the end of the run.
'
' Author: Daniele Penza
' Updated: 2026-12-27
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME     As String = "M_cDP_TestRuntime.TST_DP_RunSuite_RepairRuntime"   'Current procedure name

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
    'Set the current suite name
        gTST_DP_CurrentSuite = "RepairRuntime"
    'Enable suite-level error handling
        On Error GoTo SuiteFail

'-------------------------------------------------------------------------------
' PRELOAD A HIDDEN FORM
'-------------------------------------------------------------------------------
    'Load the picker form hidden, as DP_Preload does when a workbook opens
        DP_Preload
    'Assert the precondition: the hidden form is loaded before the repair
        TST_DP_AssertTrue "DP_Preload leaves the picker loaded before DP_RepairRuntime", _
            TST_DP_IsPickerFormLoadedForTest()

'-------------------------------------------------------------------------------
' SIMULATE DISABLED EVENTS
'-------------------------------------------------------------------------------
    'Disable Excel events to simulate the failure condition DP_RepairRuntime
    'is designed to recover from
        Excel.Application.EnableEvents = False

    'Assert EnableEvents is False before the repair call
        TST_DP_AssertFalse "EnableEvents is False before repair", _
            Excel.Application.EnableEvents

'-------------------------------------------------------------------------------
' CALL DP_REPAIRRUNTIME
'-------------------------------------------------------------------------------
    'Call DP_RepairRuntime to repair the DatePicker runtime
        DP_RepairRuntime

'-------------------------------------------------------------------------------
' ASSERT REPAIRED STATE
'-------------------------------------------------------------------------------
    'Assert EnableEvents was re-enabled by DP_RepairRuntime
        TST_DP_AssertTrue "EnableEvents is True after DP_RepairRuntime", _
            Excel.Application.EnableEvents

    'Assert DP_RepairRuntime unloaded the hidden form kept by DP_Preload
        TST_DP_AssertFalse "DP_RepairRuntime unloads a preloaded hidden picker", _
            TST_DP_IsPickerFormLoadedForTest()

    'Assert the manager is alive after repair
        TST_DP_AssertFalse "Manager is instantiated after DP_RepairRuntime", _
            (gDP_Manager Is Nothing)

    'Assert the manager is not busy after repair
        If Not gDP_Manager Is Nothing Then
            TST_DP_AssertFalse "Manager is not busy after DP_RepairRuntime", _
                gDP_Manager.Is_Busy
        End If

'-------------------------------------------------------------------------------
' IDEMPOTENT CALL - HEALTHY RUNTIME
'-------------------------------------------------------------------------------
    'Call DP_RepairRuntime again against an already healthy runtime
        DP_RepairRuntime

    'Assert EnableEvents is still True after the second repair call
        TST_DP_AssertTrue "EnableEvents is True after second DP_RepairRuntime", _
            Excel.Application.EnableEvents

    'Assert the manager is still alive after the second repair call
        TST_DP_AssertFalse "Manager is still instantiated after second DP_RepairRuntime", _
            (gDP_Manager Is Nothing)

    'Record that DP_RepairRuntime completed without raising on a healthy runtime
        TST_DP_RecordPass "DP_RepairRuntime is safe when runtime is already healthy", _
            vbNullString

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
        TST_DP_RecordFail "RepairRuntime suite failed", _
            "Error " & VBA.CStr(Err.Number) & " - " & Err.Description
        Err.Clear
    'Always restore EnableEvents in case the repair call itself failed
        On Error Resume Next
        Excel.Application.EnableEvents = True
        Err.Clear
        On Error GoTo 0

End Sub

Private Sub TST_DP_Lifecycle_ForceCleanForTest()

'
'-------------------------------------------------------------------------------
'                     FORCE CLEAN LIFECYCLE STATE FOR TEST
'-------------------------------------------------------------------------------
' PURPOSE
'   Establishes a deterministic blank DatePicker runtime between #50 fault
'   cases.
'
' WHY THIS EXISTS
'   TST_DP_RunSuite_LifecycleTransaction calls it before each fault case, so
'   every case starts from a blank runtime rather than from whatever the
'   previous case left behind
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   In order:
'     - Disarms the lifecycle fault and the timer scheduling fault
'     - Stops the timer, resets its test state, unloads every DatePicker form
'       and releases gDP_Manager
'     - Removes the context menu entries, the keyboard shortcut and every grid
'       icon
'     - Removes the provider lease and resets the lifecycle test state
'
' ERROR POLICY
'   Never raises. Every step runs with errors suppressed; the last suppressed
'   error is cleared and normal error handling restored at the end
'
' DEPENDENCIES
'   M_Lifecycle_Test_ArmFault, M_Timer_Test_ArmScheduleFault, M_Timer_Stop,
'   M_Timer_Test_Reset, TST_DP_UnloadAllPickerFormsForTest,
'   M_ContextMenu_Remove, M_KeyboardShortcut_Remove, M_GridIcon_PurgeAll,
'   TST_DP_ForceClearLeaseForTest, M_Lifecycle_Test_Reset, gDP_Manager
'
' NOTES
'   This is harness-only cleanup and may use the explicit force-clear lease
'   helper.
'
' Author: Daniele Penza
' Updated: 2026-09-18
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME     As String = "M_cDP_TestRuntime.TST_DP_Lifecycle_ForceCleanForTest"  'Current procedure name

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
    'Never let cleanup raise into a fault case
        On Error Resume Next

'-------------------------------------------------------------------------------
' DISARM FAULT INJECTION
'-------------------------------------------------------------------------------
    'Disarm any armed lifecycle fault
        M_Lifecycle_Test_ArmFault VBA.vbNullString, 0
    'Disarm any armed timer scheduling fault
        M_Timer_Test_ArmScheduleFault 0

'-------------------------------------------------------------------------------
' STOP THE RUNTIME
'-------------------------------------------------------------------------------
    'Stop the live-clock timer and reset its test state
        M_Timer_Stop
        M_Timer_Test_Reset
    'Unload every DatePicker form, including an orphaned instance
        TST_DP_UnloadAllPickerFormsForTest
    'Release the global manager
        Set gDP_Manager = Nothing

'-------------------------------------------------------------------------------
' REMOVE UI ARTIFACTS
'-------------------------------------------------------------------------------
    'Remove the right-click menu entries
        M_ContextMenu_Remove
    'Remove the keyboard shortcut
        M_KeyboardShortcut_Remove
    'Purge all in-grid DatePicker icons
        M_GridIcon_PurgeAll

'-------------------------------------------------------------------------------
' RESET OWNERSHIP AND LIFECYCLE STATE
'-------------------------------------------------------------------------------
    'Remove the provider lease outright
        TST_DP_ForceClearLeaseForTest
    'Disarm faults and clear the lifecycle observation fields
        M_Lifecycle_Test_Reset True

'-------------------------------------------------------------------------------
' RESTORE ERROR HANDLING
'-------------------------------------------------------------------------------
    'Clear any suppressed cleanup error
        Err.Clear
    'Restore normal error handling
        On Error GoTo 0

End Sub

Public Sub TST_DP_RunSuite_LifecycleTransaction()

'
'-------------------------------------------------------------------------------
'                          LIFECYCLE TRANSACTION SUITE
'-------------------------------------------------------------------------------
' PURPOSE
'   Proves #50 transactional startup, shutdown, repair, and lease-release rules
'
' WHY THIS EXISTS
'   Release used to clear the local ownership token whether or not the lease
'   bar was deleted, so a failed teardown left a lease no project could
'   release, and every guarded entry point refused (#50)
'
'   The suite arms each fault point through the M_Lifecycle_Test_* hooks, so
'   every boundary runs deterministically
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Exercises every post-mutation startup fault point, pre-owned startup failure,
'   every critical shutdown fault boundary, verified lease-deletion failure, a
'   compound manager + unresolved-timer failure, protected owned-grid deletion,
'   repair refusal on incomplete cleanup, and every post-mutation repair fault
'
' ERROR POLICY
'   Captures intentionally injected errors locally, records assertion failures,
'   and restores a clean owned runtime for following suites
'
' DEPENDENCIES
'   DP_Start, DP_Stop, DP_RepairRuntime
'   M_Lifecycle_Test_* fault injection and read-back
'   M_Timer_Start, M_Timer_Stop, M_Timer_Test_*
'   M_Lease_IsOwner
'   M_Settings_* getters and setters
'   M_GridIcon_PurgeAll
'   TST_DP_Lifecycle_ForceCleanForTest
'
' NOTES
'   The suite contains no package-certification claim. It is source-host evidence
'   only. Each release's certification issue (#122 for v1.2.3) remains the
'   final .xlsm/.xlam certification boundary.
'
' Author: Daniele Penza
' Updated: 2026-09-05
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME As String = "M_cDP_TestRuntime.TST_DP_RunSuite_LifecycleTransaction"    'Current procedure name

    Const INJECT_BASE           As Long = vbObjectError + 3600  'Base of the injected error numbers

    Dim StartupFaults           As Variant          'Startup fault points to inject
    Dim StopFaults              As Variant          'Shutdown fault points to inject
    Dim RepairFaults            As Variant          'Repair fault points to inject
    Dim FaultIndex              As Long             'Current fault point index
    Dim FaultName               As String           'Current fault point name
    Dim StepName                As String           'Cleanup step named by the fault point
    Dim InjectedError           As Long             'Error number armed for the fault point
    Dim EscapedError            As Long             'Error number that reached the suite
    Dim LeaseToken              As String           'Lease token before the operation
    Dim TraceText               As String           'Lifecycle trace of the last operation
    Dim SavedEvents             As Boolean          'Application.EnableEvents on entry
    Dim SavedShowGrid           As Boolean          'Grid-icon setting on entry
    Dim SavedShowRightClick     As Boolean          'Right-click setting on entry
    Dim SavedKeyboard           As Boolean          'Keyboard shortcut setting on entry
    Dim SavedClockMode          As DP_ClockMode     'Clock mode on entry
    Dim OwnedShape              As Excel.Shape      'Owned grid shape planted on the protected sheet
    Dim ArmedEarliest           As Date             'Earliest time of the armed timer registration
    Dim ArmedLatest             As Date             'Latest time of the armed timer registration
    Dim ArmedProcedure          As String           'Procedure of the armed timer registration
    Dim ArmedSchedule           As Boolean          'Schedule flag of the armed timer registration
    Dim ArmedError              As Long             'Error of the armed timer registration
    Dim ArmedCalls              As Long             'Call count of the armed timer registration

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
    'Name the suite and route failures to the suite handler
        gTST_DP_CurrentSuite = "LifecycleTransaction"
        On Error GoTo SuiteFail

'-------------------------------------------------------------------------------
' CAPTURE CALLER STATE
'-------------------------------------------------------------------------------
    'Capture the caller's events and integration settings
        SavedEvents = Excel.Application.EnableEvents
        SavedShowGrid = M_Settings_GetShowGridIcon()
        SavedShowRightClick = M_Settings_GetShowRightClick()
        SavedKeyboard = M_Settings_GetEnableKeyboardShortcut()
        SavedClockMode = M_Settings_GetClockMode()
    'Enable every integration and use the static clock mode
        M_Settings_SetShowGridIcon True
        M_Settings_SetShowRightClick True
        M_Settings_SetEnableKeyboardShortcut True
        M_Settings_SetClockMode DP_ClockMode_Static
    'Select a dated cell on the scratch sheet
        TST_DP_ActivateWorksheetForTest gTST_DP_ScratchSheet
        gTST_DP_ScratchSheet.Range("D5").Value = VBA.DateSerial(2026, 9, 5)
        gTST_DP_ScratchSheet.Range("D5").NumberFormat = "dd/mm/yyyy"
        gTST_DP_ScratchSheet.Range("D5").Select

'-------------------------------------------------------------------------------
' FRESH START: EVERY POST-MUTATION BOUNDARY ROLLS BACK
'-------------------------------------------------------------------------------
    'List every post-mutation startup fault point
        StartupFaults = Array( _
            "Start.AfterAdmission", _
            "Start.AfterManager", _
            "Start.AfterContextMenu", _
            "Start.AfterKeyboard", _
            "Start.AfterGrid", _
            "Start.AfterRefresh")
    'Inject each fault point into a fresh start
        For FaultIndex = LBound(StartupFaults) To UBound(StartupFaults)
            FaultName = VBA.CStr(StartupFaults(FaultIndex))
            InjectedError = INJECT_BASE + FaultIndex
            'Start from a blank runtime with caller events disabled, then arm the fault
            TST_DP_Lifecycle_ForceCleanForTest
            Excel.Application.EnableEvents = False
            M_Lifecycle_Test_Reset True
            M_Lifecycle_Test_ArmFault FaultName, InjectedError
            'Run the start and capture the error that escapes it
            EscapedError = 0
            On Error Resume Next
            Err.Clear
            DP_Start
            EscapedError = Err.Number
            Err.Clear
            On Error GoTo SuiteFail
            'Read the trace of the failed start
            TraceText = M_Lifecycle_Test_LastTrace()
            'The rollback keeps the primary error and leaves nothing behind
            TST_DP_AssertEqualsLong "Fresh start preserves primary error | " & FaultName, _
                InjectedError, EscapedError
            TST_DP_AssertEqualsLong "Diagnostic primary error matches | " & FaultName, _
                InjectedError, M_Lifecycle_Test_LastPrimaryNumber()
            TST_DP_AssertEqualsString "Operation is DP_Start | " & FaultName, _
                "DP_Start", M_Lifecycle_Test_LastOperation()
            TST_DP_AssertFalse "Fresh failed start is not successful | " & FaultName, _
                M_Lifecycle_Test_LastSucceeded()
            TST_DP_AssertFalse "Fresh start did not pre-own lease | " & FaultName, _
                M_Lifecycle_Test_LastLeaseWasAlreadyOwned()
            TST_DP_AssertTrue "Fresh start acquired lease this call | " & FaultName, _
                M_Lifecycle_Test_LastLeaseAcquiredThisCall()
            TST_DP_AssertTrue "Fresh start attempted rollback | " & FaultName, _
                M_Lifecycle_Test_LastCleanupAttempted()
            TST_DP_AssertTrue "Fresh rollback reaches critical-clean state | " & FaultName, _
                M_Lifecycle_Test_LastCriticalClean()
            TST_DP_AssertEqualsLong "Fresh rollback has no cleanup failures | " & FaultName, _
                0, M_Lifecycle_Test_LastCleanupFailureCount()
            TST_DP_AssertTrue "Fresh rollback releases newly acquired lease | " & FaultName, _
                M_Lifecycle_Test_LastLeaseReleased()
            TST_DP_AssertFalse "No lease remains after fresh rollback | " & FaultName, _
                M_Lease_IsOwner()
            TST_DP_AssertFalse "No local lease token remains after fresh rollback | " & FaultName, _
                M_Lifecycle_Test_HasLocalOwnerToken()
            TST_DP_AssertTrue "Fresh rollback trace reaches lease | " & FaultName, _
                VBA.InStr(1, TraceText, "Lease=PASS", vbBinaryCompare) > 0
            TST_DP_AssertTrue "Fresh rollback releases manager | " & FaultName, _
                (gDP_Manager Is Nothing)
            TST_DP_AssertFalse "Fresh rollback unloads picker | " & FaultName, _
                TST_DP_IsPickerFormLoadedForTest()
            TST_DP_AssertEqualsLong "Fresh rollback removes owned grid icon | " & FaultName, _
                0, TST_DP_CountNamedShapes(gTST_DP_HostWorkbook, DP_GRID_ICON_NAME)
            TST_DP_AssertFalse "Fresh rollback restores disabled caller events | " & FaultName, _
                Excel.Application.EnableEvents
        Next FaultIndex

'-------------------------------------------------------------------------------
' PRE-OWNED START FAILURE MUST NOT RELEASE THE EXISTING RUNTIME
'-------------------------------------------------------------------------------
    'Start a runtime this project already owns
        TST_DP_Lifecycle_ForceCleanForTest
        Excel.Application.EnableEvents = False
        DP_Start
        LeaseToken = TST_DP_ReadLeaseOwnerForTest()
    'Arm a startup fault for the repeated start
        M_Lifecycle_Test_Reset True
        InjectedError = INJECT_BASE + 20
        M_Lifecycle_Test_ArmFault "Start.AfterContextMenu", InjectedError
    'Run the repeated start and capture the error that escapes it
        EscapedError = 0
        On Error Resume Next
        Err.Clear
        DP_Start
        EscapedError = Err.Number
        Err.Clear
        On Error GoTo SuiteFail
    'The pre-owned runtime and its lease survive the failed start
        TST_DP_AssertEqualsLong "Repeated start preserves its primary error", _
            InjectedError, EscapedError
        TST_DP_AssertTrue "Repeated start classifies lease as pre-owned", _
            M_Lifecycle_Test_LastLeaseWasAlreadyOwned()
        TST_DP_AssertFalse "Repeated start acquired no new lease", _
            M_Lifecycle_Test_LastLeaseAcquiredThisCall()
        TST_DP_AssertFalse "Repeated start does not destructively roll back pre-owned runtime", _
            M_Lifecycle_Test_LastCleanupAttempted()
        TST_DP_AssertFalse "Repeated start never reports lease release", _
            M_Lifecycle_Test_LastLeaseReleased()
        TST_DP_AssertEqualsString "Repeated start keeps exact pre-owned lease token", _
            LeaseToken, TST_DP_ReadLeaseOwnerForTest()
        TST_DP_AssertTrue "Repeated start keeps ownership", M_Lease_IsOwner()
        TST_DP_AssertFalse "Repeated start keeps manager alive", (gDP_Manager Is Nothing)
        TST_DP_AssertTrue "Repeated start records preserved pre-owned runtime", _
            VBA.InStr(1, M_Lifecycle_Test_LastTrace(), _
                "PreOwnedRuntime=PRESERVED", vbBinaryCompare) > 0
    'Stop the runtime before the next case
        M_Lifecycle_Test_Reset True
        DP_Stop

'-------------------------------------------------------------------------------
' SHUTDOWN: EVERY CRITICAL BOUNDARY CONTINUES, RETAINS, THEN RETRIES
'-------------------------------------------------------------------------------
    'List every critical shutdown fault point
        StopFaults = Array( _
            "Cleanup.Manager", _
            "Cleanup.Timer", _
            "Cleanup.Form", _
            "Cleanup.Grid", _
            "Cleanup.ContextMenu", _
            "Cleanup.Keyboard", _
            "Cleanup.EnableEvents", _
            "Cleanup.Lease")
    'Inject each fault point into a stop
        For FaultIndex = LBound(StopFaults) To UBound(StopFaults)
            FaultName = VBA.CStr(StopFaults(FaultIndex))
            StepName = VBA.Mid$(FaultName, VBA.Len("Cleanup.") + 1)
            InjectedError = INJECT_BASE + 40 + FaultIndex
            'Start an owned runtime and record its lease token
            TST_DP_Lifecycle_ForceCleanForTest
            Excel.Application.EnableEvents = False
            DP_Start
            LeaseToken = TST_DP_ReadLeaseOwnerForTest()
            'Arm the fault, stop, and read the trace
            M_Lifecycle_Test_Reset True
            M_Lifecycle_Test_ArmFault FaultName, InjectedError
            DP_Stop
            TraceText = M_Lifecycle_Test_LastTrace()
            'The faulted stop continues, retains the lease and reports the step
            TST_DP_AssertEqualsString "Stop operation is observable | " & StepName, _
                "DP_Stop", M_Lifecycle_Test_LastOperation()
            TST_DP_AssertFalse "Faulted stop is not successful | " & StepName, _
                M_Lifecycle_Test_LastSucceeded()
            TST_DP_AssertTrue "Faulted stop records cleanup attempted | " & StepName, _
                M_Lifecycle_Test_LastCleanupAttempted()
            TST_DP_AssertEqualsLong "Faulted stop counts one failed cleanup | " & StepName, _
                1, M_Lifecycle_Test_LastCleanupFailureCount()
            TST_DP_AssertFalse "Faulted stop does not release lease | " & StepName, _
                M_Lifecycle_Test_LastLeaseReleased()
            TST_DP_AssertTrue "Faulted stop retains local ownership token | " & StepName, _
                M_Lifecycle_Test_HasLocalOwnerToken()
            TST_DP_AssertTrue "Faulted stop retains verified ownership | " & StepName, _
                M_Lease_IsOwner()
            TST_DP_AssertEqualsString "Faulted stop retains exact lease token | " & StepName, _
                LeaseToken, TST_DP_ReadLeaseOwnerForTest()
            TST_DP_AssertTrue "Fault trace records failed step | " & StepName, _
                VBA.InStr(1, TraceText, StepName & "=FAIL", vbBinaryCompare) > 0
            TST_DP_AssertTrue "Fault trace reaches lease decision | " & StepName, _
                VBA.InStr(1, TraceText, "Lease=", vbBinaryCompare) > 0
            'Only a lease-only fault leaves the teardown critical-clean
            If VBA.StrComp(StepName, "Lease", vbBinaryCompare) = 0 Then
                TST_DP_AssertTrue "Lease-only fault follows critical-clean teardown", _
                    M_Lifecycle_Test_LastCriticalClean()
            Else
                TST_DP_AssertFalse "Pre-lease critical fault marks teardown unclean | " & StepName, _
                    M_Lifecycle_Test_LastCriticalClean()
            End If
            'A retry without the fault releases the lease
            M_Lifecycle_Test_Reset True
            DP_Stop
            TST_DP_AssertTrue "Retry stop succeeds | " & StepName, _
                M_Lifecycle_Test_LastSucceeded()
            TST_DP_AssertTrue "Retry releases lease | " & StepName, _
                M_Lifecycle_Test_LastLeaseReleased()
            TST_DP_AssertEqualsString "Retry leaves no lease | " & StepName, _
                VBA.vbNullString, TST_DP_ReadLeaseOwnerForTest()
        Next FaultIndex

'-------------------------------------------------------------------------------
' VERIFIED LEASE DELETE FAILURE RETAINS BOTH LIVE LEASE AND LOCAL PROOF
'-------------------------------------------------------------------------------
    'Start an owned runtime and record its lease token
        TST_DP_Lifecycle_ForceCleanForTest
        Excel.Application.EnableEvents = False
        DP_Start
        LeaseToken = TST_DP_ReadLeaseOwnerForTest()
    'Fail the verified lease deletion during stop
        M_Lifecycle_Test_Reset True
        M_Lifecycle_Test_ArmFault "Lease.Delete", INJECT_BASE + 70
        DP_Stop
    'The live lease and the local proof of ownership both survive
        TST_DP_AssertTrue "Lease-delete fault follows critical-clean teardown", _
            M_Lifecycle_Test_LastCriticalClean()
        TST_DP_AssertEqualsLong "Lease-delete fault counts one cleanup failure", _
            1, M_Lifecycle_Test_LastCleanupFailureCount()
        TST_DP_AssertFalse "Lease-delete fault does not report release", _
            M_Lifecycle_Test_LastLeaseReleased()
        TST_DP_AssertTrue "Lease-delete fault retains local owner token", _
            M_Lifecycle_Test_HasLocalOwnerToken()
        TST_DP_AssertEqualsString "Lease-delete fault retains exact live lease", _
            LeaseToken, TST_DP_ReadLeaseOwnerForTest()
    'A retry without the fault releases the lease
        M_Lifecycle_Test_Reset True
        DP_Stop
        TST_DP_AssertTrue "Lease-delete retry releases cleanly", _
            M_Lifecycle_Test_LastLeaseReleased()

'-------------------------------------------------------------------------------
' COMPOUND FAILURE: MANAGER CLEANUP FAULT + REAL #27 UNRESOLVED TIMER
'-------------------------------------------------------------------------------
    'Start an owned runtime
        TST_DP_Lifecycle_ForceCleanForTest
        Excel.Application.EnableEvents = False
        DP_Start
    'Arm a timer registration and capture it
        M_Timer_Stop
        M_Timer_Test_Reset
        M_Timer_Start
        M_Timer_Test_LastRegistration ArmedEarliest, ArmedLatest, ArmedProcedure, _
            ArmedSchedule, ArmedError, ArmedCalls
    'Leave the timer registration unresolved
        M_Timer_Test_ArmScheduleFault 1004
        M_Timer_Stop
        TST_DP_AssertTrue "Compound setup creates unresolved timer registration", _
            M_Timer_Test_IsUnresolved()
    'Keep the unresolved retry failing when the lifecycle timer cleanup reaches it
    'Cleanup.Manager is injected too, so Class_Terminate cannot consume this timer fault first
        M_Timer_Test_ArmScheduleFault 1004
        M_Lifecycle_Test_Reset True
        M_Lifecycle_Test_ArmFault "Cleanup.Manager", INJECT_BASE + 80
        DP_Stop
        TraceText = M_Lifecycle_Test_LastTrace()
    'Both failures are recorded, cleanup continues and the lease is kept
        TST_DP_AssertEqualsLong "Compound cleanup records two independent failures", _
            2, M_Lifecycle_Test_LastCleanupFailureCount()
        TST_DP_AssertTrue "Compound trace records manager failure", _
            VBA.InStr(1, TraceText, "Manager=FAIL", vbBinaryCompare) > 0
        TST_DP_AssertTrue "Compound trace consumes #27 unresolved timer as failure", _
            VBA.InStr(1, TraceText, "Timer=FAIL", vbBinaryCompare) > 0
        TST_DP_AssertTrue "Compound cleanup continues after both failures", _
            VBA.InStr(1, TraceText, "Keyboard=PASS", vbBinaryCompare) > 0
        TST_DP_AssertFalse "Compound failure retains lease", _
            M_Lifecycle_Test_LastLeaseReleased()
        TST_DP_AssertTrue "Compound failure retains ownership", M_Lease_IsOwner()
    'Clear the timer fault and retry the stop
        TST_DP_CancelRegistrationForTest ArmedEarliest, ArmedProcedure
        M_Timer_Test_ArmScheduleFault 0
        M_Timer_Test_Reset
        M_Lifecycle_Test_Reset True
        DP_Stop
        TST_DP_AssertTrue "Compound-failure retry releases lease", _
            M_Lifecycle_Test_LastLeaseReleased()

'-------------------------------------------------------------------------------
' NATURAL #53 GRID FAILURE: OWNED SHAPE ON PROTECTED SHEET
'-------------------------------------------------------------------------------
    'Start an owned runtime with no grid icons
        TST_DP_Lifecycle_ForceCleanForTest
        Excel.Application.EnableEvents = False
        DP_Start
        M_GridIcon_PurgeAll
    'Plant an owned grid shape and protect its sheet
        Set OwnedShape = TST_DP_AddNamedShapeForTest( _
            gTST_DP_ScratchSheet, _
            DP_GRID_ICON_NAME, _
            "DatePicker Grid Entry Point | dp-owner-v1=20200101010101-00000000-DEADBEEF")
        gTST_DP_ScratchSheet.Protect DrawingObjects:=True, Contents:=True, Scenarios:=True
    'Stop and read the trace
        M_Lifecycle_Test_Reset True
        DP_Stop
        TraceText = M_Lifecycle_Test_LastTrace()
    'The protected shape fails cleanup and blocks the lease release
        TST_DP_AssertTrue "Protected owned grid shape is reported as cleanup failure", _
            VBA.InStr(1, TraceText, "Grid=FAIL", vbBinaryCompare) > 0
        TST_DP_AssertEqualsLong "Protected grid case counts one cleanup failure", _
            1, M_Lifecycle_Test_LastCleanupFailureCount()
        TST_DP_AssertFalse "Protected owned grid blocks lease release", _
            M_Lifecycle_Test_LastLeaseReleased()
        TST_DP_AssertTrue "Protected owned grid keeps lease ownership", M_Lease_IsOwner()
        TST_DP_AssertEqualsLong "Protected owned grid shape remains in place", _
            1, TST_DP_CountNamedShapes(gTST_DP_HostWorkbook, DP_GRID_ICON_NAME)
    'Unprotect the sheet and retry the stop
        gTST_DP_ScratchSheet.Unprotect
        Set OwnedShape = Nothing
        M_Lifecycle_Test_Reset True
        DP_Stop
        TST_DP_AssertTrue "Unprotected owned grid retries and releases lease", _
            M_Lifecycle_Test_LastLeaseReleased()
        TST_DP_AssertEqualsLong "Retry reclaims formerly protected owned grid", _
            0, TST_DP_CountNamedShapes(gTST_DP_HostWorkbook, DP_GRID_ICON_NAME)

'-------------------------------------------------------------------------------
' REPAIR PREPARE FAILURE REFUSES TO REBUILD OVER INCOMPLETE CLEANUP
'-------------------------------------------------------------------------------
    'Start an owned runtime and record its lease token
        TST_DP_Lifecycle_ForceCleanForTest
        Excel.Application.EnableEvents = False
        DP_Start
        LeaseToken = TST_DP_ReadLeaseOwnerForTest()
    'Fail the grid cleanup that repair runs first
        M_Lifecycle_Test_Reset True
        M_Lifecycle_Test_ArmFault "Cleanup.Grid", INJECT_BASE + 90
        EscapedError = 0
        On Error Resume Next
        Err.Clear
        DP_RepairRuntime
        EscapedError = Err.Number
        Err.Clear
        On Error GoTo SuiteFail
    'Repair refuses to rebuild and keeps the lease
        TST_DP_AssertTrue "Repair prepare failure raises to caller", EscapedError <> 0
        TST_DP_AssertEqualsString "Repair prepare operation is observable", _
            "DP_RepairRuntime", M_Lifecycle_Test_LastOperation()
        TST_DP_AssertFalse "Repair does not report success over incomplete cleanup", _
            M_Lifecycle_Test_LastSucceeded()
        TST_DP_AssertTrue "Repair prepare records cleanup attempted", _
            M_Lifecycle_Test_LastCleanupAttempted()
        TST_DP_AssertFalse "Repair prepare does not release lease", _
            M_Lifecycle_Test_LastLeaseReleased()
        TST_DP_AssertEqualsString "Repair prepare retains exact lease", _
            LeaseToken, TST_DP_ReadLeaseOwnerForTest()
        TST_DP_AssertTrue "Repair prepare retains ownership", M_Lease_IsOwner()
        TST_DP_AssertTrue "Repair remains the EnableEvents=True exception", _
            Excel.Application.EnableEvents
        TST_DP_AssertTrue "Repair does not rebuild manager over incomplete cleanup", _
            (gDP_Manager Is Nothing)
    'A retry without the fault rebuilds the runtime
        M_Lifecycle_Test_Reset True
        DP_RepairRuntime
        TST_DP_AssertTrue "Repair retry succeeds after cleanup is available", _
            M_Lifecycle_Test_LastSucceeded()
        TST_DP_AssertFalse "Successful repair rebuilds manager", _
            (gDP_Manager Is Nothing)

'-------------------------------------------------------------------------------
' REPAIR: EVERY POST-MUTATION REBUILD FAULT CLEANS AGAIN AND RETAINS LEASE
'-------------------------------------------------------------------------------
    'List every post-mutation repair fault point
        RepairFaults = Array( _
            "Repair.AfterManager", _
            "Repair.AfterContextMenu", _
            "Repair.AfterKeyboard", _
            "Repair.AfterRefresh")
    'Inject each fault point into a repair
        For FaultIndex = LBound(RepairFaults) To UBound(RepairFaults)
            FaultName = VBA.CStr(RepairFaults(FaultIndex))
            InjectedError = INJECT_BASE + 100 + FaultIndex
            'Start an owned runtime and record its lease token
            TST_DP_Lifecycle_ForceCleanForTest
            Excel.Application.EnableEvents = False
            DP_Start
            LeaseToken = TST_DP_ReadLeaseOwnerForTest()
            'Arm the fault, repair, and capture the error that escapes it
            M_Lifecycle_Test_Reset True
            M_Lifecycle_Test_ArmFault FaultName, InjectedError
            EscapedError = 0
            On Error Resume Next
            Err.Clear
            DP_RepairRuntime
            EscapedError = Err.Number
            Err.Clear
            On Error GoTo SuiteFail
            'The rollback keeps the primary error and the lease
            TST_DP_AssertEqualsLong "Repair preserves rebuild primary error | " & FaultName, _
                InjectedError, EscapedError
            TST_DP_AssertEqualsLong "Repair diagnostic keeps primary error | " & FaultName, _
                InjectedError, M_Lifecycle_Test_LastPrimaryNumber()
            TST_DP_AssertEqualsString "Repair operation remains observable | " & FaultName, _
                "DP_RepairRuntime", M_Lifecycle_Test_LastOperation()
            TST_DP_AssertFalse "Faulted repair is not successful | " & FaultName, _
                M_Lifecycle_Test_LastSucceeded()
            TST_DP_AssertTrue "Faulted repair classifies lease as pre-owned | " & FaultName, _
                M_Lifecycle_Test_LastLeaseWasAlreadyOwned()
            TST_DP_AssertFalse "Faulted repair acquires no new lease | " & FaultName, _
                M_Lifecycle_Test_LastLeaseAcquiredThisCall()
            TST_DP_AssertTrue "Faulted repair attempts rollback cleanup | " & FaultName, _
                M_Lifecycle_Test_LastCleanupAttempted()
            TST_DP_AssertTrue "Faulted repair rollback is critical-clean | " & FaultName, _
                M_Lifecycle_Test_LastCriticalClean()
            TST_DP_AssertEqualsLong "Faulted repair rollback has no cleanup failures | " & FaultName, _
                0, M_Lifecycle_Test_LastCleanupFailureCount()
            TST_DP_AssertFalse "Faulted repair retains lease | " & FaultName, _
                M_Lifecycle_Test_LastLeaseReleased()
            TST_DP_AssertEqualsString "Faulted repair retains exact lease | " & FaultName, _
                LeaseToken, TST_DP_ReadLeaseOwnerForTest()
            TST_DP_AssertTrue "Faulted repair keeps ownership | " & FaultName, _
                M_Lease_IsOwner()
            TST_DP_AssertTrue "Faulted repair leaves events enabled | " & FaultName, _
                Excel.Application.EnableEvents
            TST_DP_AssertTrue "Faulted repair leaves no partial manager | " & FaultName, _
                (gDP_Manager Is Nothing)
            'A retry without the fault rebuilds the runtime
            M_Lifecycle_Test_Reset True
            DP_RepairRuntime
            TST_DP_AssertTrue "Repair retry succeeds | " & FaultName, _
                M_Lifecycle_Test_LastSucceeded()
            TST_DP_AssertFalse "Repair retry rebuilds manager | " & FaultName, _
                (gDP_Manager Is Nothing)
        Next FaultIndex

'-------------------------------------------------------------------------------
' EXIT PROCEDURE
'-------------------------------------------------------------------------------
SuiteExit:
    'Never let restoration raise back into the suite handler
        On Error Resume Next
    'Release the sheet, the shape, the timer faults and the runtime
        If Not gTST_DP_ScratchSheet Is Nothing Then gTST_DP_ScratchSheet.Unprotect
        Set OwnedShape = Nothing
        TST_DP_CancelRegistrationForTest ArmedEarliest, ArmedProcedure
        M_Timer_Test_ArmScheduleFault 0
        M_Timer_Test_Reset
        TST_DP_Lifecycle_ForceCleanForTest
    'Restore the caller's integration settings and events
        M_Settings_SetShowGridIcon SavedShowGrid
        M_Settings_SetShowRightClick SavedShowRightClick
        M_Settings_SetEnableKeyboardShortcut SavedKeyboard
        M_Settings_SetClockMode SavedClockMode
        Excel.Application.EnableEvents = SavedEvents
    'Restore a normal owned runtime for the suites that follow
        DP_Start
        Excel.Application.EnableEvents = SavedEvents
    'Clear any suppressed restoration error and exit
        Err.Clear
        On Error GoTo 0
        Exit Sub

'-------------------------------------------------------------------------------
' ERROR HANDLER
'-------------------------------------------------------------------------------
SuiteFail:
    'Record the failure and restore state regardless
        TST_DP_RecordFail "LifecycleTransaction suite failed", _
            "Error " & VBA.CStr(Err.Number) & " - " & Err.Description
        Err.Clear
        Resume SuiteExit

End Sub

Public Sub TST_DP_RunSuite_Timer()

'
'-------------------------------------------------------------------------------
'                                  TIMER SUITE
'-------------------------------------------------------------------------------
' PURPOSE
'   Validates live-clock registration identity, cancellation, the unresolved
'   registration barrier and its drains, scheduling failure, and dropped-tick
'   recovery
'
' WHY THIS EXISTS
'   Before #27 the timer had no coverage at all. Cancellation failure reached
'   only Debug.Print while the state claimed clean teardown, nothing could
'   observe what had actually been scheduled, and a stale callback arriving after
'   a restart could not be distinguished from a current one
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Drives M_Timer_Start, M_Timer_Stop and M_Timer_Tick directly and asserts
'   against the recorded registration exposed by the timer test seams
'
' ERROR POLICY
'   Suite-level handler records a failure and continues the run
'
' DEPENDENCIES
'   M_Timer_Start
'   M_Timer_Stop
'   M_Timer_Tick
'   M_Timer_Test_Reset
'   M_Timer_Test_LastRegistration
'   M_Timer_Test_ArmScheduleFault
'   M_Timer_Test_IsRunning
'   M_Timer_Test_IsUnresolved
'   M_Timer_Test_ExpireRegistration
'   M_Timer_EnsureHealthy
'   TST_DP_CancelRegistrationForTest
'
' NOTES
'   This suite must contain no DoEvents, and each section must perform all of its
'   actions and capture every observation before it asserts anything
'
'   An Application.OnTime callback runs when Excel goes idle, and recording an
'   assertion writes a row to the result worksheet, which yields to the message
'   pump. A tick scheduled one second out therefore fires part-way through an
'   assertion block, finds no loaded form and calls M_Timer_Stop, which both
'   clears the running flag and adds a cancellation to the recorded call count
'
'   Capturing into locals first keeps the observed values contiguous with the
'   actions that produced them. Asserting inline instead is what made this suite
'   fail six cases on behavior that was correct
'
'   Cases that deliberately fail a cancellation leave a real registration armed
'   in Excel. Draining the barrier clears this component's bookkeeping, not
'   Excel's schedule, so each such case cancels the real registration through
'   TST_DP_CancelRegistrationForTest. Otherwise a callback would fire after the
'   suite and start a second clock chain
'
'   The workbook-rename criterion is deliberately absent. Renaming the host that
'   carries the executing project and the results sheet is not something a run
'   may do to itself; that case is manual integration evidence on a disposable
'   copy, alongside the real Application.OnTime smoke
'
' Author: Daniele Penza
' Updated: 2026-09-01
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME         As String = "M_cDP_TestRuntime.TST_DP_RunSuite_Timer"   'Current procedure name

    Dim SavedErrNumber      As Long             'Original error number captured on failure
    Dim SavedErrDescription As String           'Original error description captured on failure
    Dim SavedErrSource      As String           'Original error source captured on failure

    Dim RegEarliest         As Date             'Recorded EarliestTime of the last call
    Dim RegLatest           As Date             'Recorded LatestTime of the last call
    Dim RegProcedure        As String           'Recorded Procedure of the last call
    Dim RegSchedule         As Boolean          'Recorded Schedule flag of the last call
    Dim RegErrNumber        As Long             'Recorded error from the last call
    Dim RegCallCount        As Long             'Recorded number of scheduling calls

    Dim ArmedEarliest       As Date             'EarliestTime of a registration left armed in Excel
    Dim ArmedProcedure      As String           'Procedure of a registration left armed in Excel
    Dim BaselineCount       As Long             'Call count captured before an action
    Dim StartErrNumber      As Long             'Error escaping a refused M_Timer_Start

    Dim RunAfterStart       As Boolean          'Timer state captured immediately after the first start
    Dim CountAfterStart     As Long             'Call count captured immediately after the first start
    Dim CountAfterRepeat    As Long             'Call count captured immediately after the repeated start
    Dim RunAfterRetry       As Boolean          'Timer state captured immediately after the retry drain
    Dim UnresAfterRetry     As Boolean          'Barrier state captured immediately after the retry drain
    Dim RunAfterExpiry      As Boolean          'Timer state captured immediately after the expiry drain
    Dim UnresAfterExpiry    As Boolean          'Barrier state captured immediately after the expiry drain
    Dim RunAfterRecovery    As Boolean          'Timer state captured immediately after recovery
    Dim CountAfterRecovery  As Long             'Call count captured immediately after recovery
    Dim SchedAfterRecovery  As Boolean          'Schedule flag captured immediately after recovery
    Dim CountAfterHealthy   As Long             'Call count captured immediately after the healthy start
    Dim RunAfterTick        As Boolean          'Timer state captured immediately after a formless tick
    Dim CountAfterTick      As Long             'Call count captured immediately after a formless tick
    Dim TickEarliest        As Date             'EarliestTime the formless tick cancelled
    Dim TickSchedule        As Boolean          'Schedule flag recorded by the formless tick
    Dim CountBridgeHealthy  As Long             'Call count captured after a bridge call on a healthy timer
    Dim RunBridgeHealthy    As Boolean          'Timer state captured after a bridge call on a healthy timer
    Dim CountBridgeRepair   As Long             'Call count captured after a bridge call on an expired timer
    Dim RunBridgeRepair     As Boolean          'Timer state captured after a bridge call on an expired timer

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
    'Set the current suite name
        gTST_DP_CurrentSuite = "Timer"
    'Enable suite-level error handling
        On Error GoTo SuiteFail
    'Start from a known timer state
        M_Timer_Stop
        M_Timer_Test_Reset

'-------------------------------------------------------------------------------
' REGISTRATION IDENTITY
'-------------------------------------------------------------------------------
    'Start must record exactly what it asked Excel for, because cancellation has
    'to match the same EarliestTime and Procedure
        M_Timer_Start
        M_Timer_Test_LastRegistration RegEarliest, RegLatest, RegProcedure, _
            RegSchedule, RegErrNumber, CountAfterStart
        RunAfterStart = M_Timer_Test_IsRunning()
    'A second start must not schedule a competing registration. It runs here,
    'before any assertion, because recording one would let a tick fire between
    'the two starts and stop the timer
        M_Timer_Start
        M_Timer_Test_LastRegistration ArmedEarliest, RegLatest, ArmedProcedure, _
            RegSchedule, RegErrNumber, CountAfterRepeat

        TST_DP_AssertEqualsLong "Start makes exactly one scheduling call", _
            1, CountAfterStart
        TST_DP_AssertTrue "Start schedules rather than cancels", RegSchedule
        TST_DP_AssertEqualsLong "Start reports no scheduling error", 0, RegErrNumber
        TST_DP_AssertTrue "Start records a workbook-qualified callback name", _
            VBA.InStr(1, RegProcedure, "M_Timer_Tick", vbBinaryCompare) > 0
        TST_DP_AssertTrue "Start bounds delivery to thirty seconds", _
            RegLatest = RegEarliest + VBA.TimeSerial(0, 0, 30)
        TST_DP_AssertTrue "Start leaves the timer running", RunAfterStart
        TST_DP_AssertEqualsLong "A repeated start adds no scheduling call", _
            1, CountAfterRepeat

'-------------------------------------------------------------------------------
' CANCELLATION MATCHES THE SCHEDULED IDENTITY
'-------------------------------------------------------------------------------
    'The identity captured after the repeated start is what Stop must match
        M_Timer_Stop
        M_Timer_Test_LastRegistration RegEarliest, RegLatest, RegProcedure, _
            RegSchedule, RegErrNumber, RegCallCount

        TST_DP_AssertFalse "Stop cancels rather than schedules", RegSchedule
        TST_DP_AssertTrue "Stop cancels the exact scheduled time", _
            RegEarliest = ArmedEarliest
        TST_DP_AssertEqualsString "Stop cancels the exact scheduled procedure", _
            ArmedProcedure, RegProcedure
        TST_DP_AssertFalse "A stopped timer is not running", M_Timer_Test_IsRunning()
        TST_DP_AssertFalse "A successful cancellation leaves nothing unresolved", _
            M_Timer_Test_IsUnresolved()

'-------------------------------------------------------------------------------
' A FAILED CANCELLATION RETAINS THE REGISTRATION
'-------------------------------------------------------------------------------
    'A cancellation that fails leaves a registration that may still fire. The
    'timer must be logically inactive without claiming clean teardown
        M_Timer_Test_Reset
        M_Timer_Start
        M_Timer_Test_LastRegistration RegEarliest, RegLatest, RegProcedure, _
            RegSchedule, RegErrNumber, RegCallCount
        ArmedEarliest = RegEarliest
        ArmedProcedure = RegProcedure

        M_Timer_Test_ArmScheduleFault 1004
        M_Timer_Stop

        TST_DP_AssertTrue "A failed cancellation retains the registration", _
            M_Timer_Test_IsUnresolved()
        TST_DP_AssertFalse "A failed cancellation leaves the timer inactive", _
            M_Timer_Test_IsRunning()

'-------------------------------------------------------------------------------
' A RESTART IS REFUSED WHILE THE REGISTRATION IS OUTSTANDING
'-------------------------------------------------------------------------------
    'The retry runs on every attempt, so failing it too is what proves refusal
        M_Timer_Test_ArmScheduleFault 1004
        M_Timer_Start
        M_Timer_Test_LastRegistration RegEarliest, RegLatest, RegProcedure, _
            RegSchedule, RegErrNumber, RegCallCount

        TST_DP_AssertFalse "A refused restart leaves the timer inactive", _
            M_Timer_Test_IsRunning()
        TST_DP_AssertFalse "A refused restart scheduled nothing", RegSchedule
        TST_DP_AssertTrue "A refused restart keeps the registration outstanding", _
            M_Timer_Test_IsUnresolved()

'-------------------------------------------------------------------------------
' A SUCCESSFUL RETRY DRAINS THE REGISTRATION
'-------------------------------------------------------------------------------
    'With no fault armed the retry cancels the retained identity and the barrier
    'lifts immediately rather than waiting for expiry
        M_Timer_Start
        UnresAfterRetry = M_Timer_Test_IsUnresolved()
        RunAfterRetry = M_Timer_Test_IsRunning()

        TST_DP_AssertFalse "A successful retry drains the registration", _
            UnresAfterRetry
        TST_DP_AssertTrue "A drained barrier allows a fresh registration", _
            RunAfterRetry

    'Leave the timer stopped and Excel holding nothing
        M_Timer_Stop

'-------------------------------------------------------------------------------
' EXPIRY DRAINS THE REGISTRATION
'-------------------------------------------------------------------------------
    'Expiry is sound only because every tick carries an explicit LatestTime.
    'Arming a second fault keeps the retry from draining it first
        M_Timer_Test_Reset
        M_Timer_Start
        M_Timer_Test_LastRegistration RegEarliest, RegLatest, RegProcedure, _
            RegSchedule, RegErrNumber, RegCallCount
        ArmedEarliest = RegEarliest
        ArmedProcedure = RegProcedure

        M_Timer_Test_ArmScheduleFault 1004
        M_Timer_Stop
        M_Timer_Test_ExpireRegistration
        M_Timer_Test_ArmScheduleFault 1004
        M_Timer_Start
        UnresAfterExpiry = M_Timer_Test_IsUnresolved()
        RunAfterExpiry = M_Timer_Test_IsRunning()

        TST_DP_AssertFalse "An expired registration drains despite a failed retry", _
            UnresAfterExpiry
        TST_DP_AssertTrue "An expired registration allows a fresh schedule", _
            RunAfterExpiry

    'The original registration is still armed in Excel; cancel it directly
        M_Timer_Stop
        TST_DP_CancelRegistrationForTest ArmedEarliest, ArmedProcedure

'-------------------------------------------------------------------------------
' A STALE CALLBACK DRAINS WITHOUT WORKING
'-------------------------------------------------------------------------------
    'A callback arriving while the timer is inactive can only be the stale one.
    'It must do no work, reschedule nothing, and drain the barrier
        M_Timer_Test_Reset
        M_Timer_Start
        M_Timer_Test_LastRegistration RegEarliest, RegLatest, RegProcedure, _
            RegSchedule, RegErrNumber, RegCallCount
        ArmedEarliest = RegEarliest
        ArmedProcedure = RegProcedure

        M_Timer_Test_ArmScheduleFault 1004
        M_Timer_Stop
        M_Timer_Test_LastRegistration RegEarliest, RegLatest, RegProcedure, _
            RegSchedule, RegErrNumber, BaselineCount

        M_Timer_Tick

        M_Timer_Test_LastRegistration RegEarliest, RegLatest, RegProcedure, _
            RegSchedule, RegErrNumber, RegCallCount
        TST_DP_AssertFalse "A stale callback drains the registration", _
            M_Timer_Test_IsUnresolved()
        TST_DP_AssertEqualsLong "A stale callback schedules nothing", _
            BaselineCount, RegCallCount
        TST_DP_AssertFalse "A stale callback does not restart the timer", _
            M_Timer_Test_IsRunning()

    'Cancel the registration the failed cancellation left armed
        TST_DP_CancelRegistrationForTest ArmedEarliest, ArmedProcedure

'-------------------------------------------------------------------------------
' A REFUSED SCHEDULE LEAVES THE TIMER INACTIVE
'-------------------------------------------------------------------------------
    'The armed state must be established only after Excel accepts the schedule,
    'never before it with an error handler expected to unwind it
        M_Timer_Test_Reset
        M_Timer_Test_ArmScheduleFault 1004

        On Error Resume Next
        Err.Clear
        M_Timer_Start
        StartErrNumber = Err.Number
        Err.Clear
    'Restore this procedure's own handler after its own error-mode change
        On Error GoTo SuiteFail

        TST_DP_AssertTrue "A refused schedule raises to the caller", _
            StartErrNumber <> 0
        TST_DP_AssertFalse "A refused schedule leaves the timer inactive", _
            M_Timer_Test_IsRunning()

'-------------------------------------------------------------------------------
' A DROPPED REGISTRATION IS REPAIRED
'-------------------------------------------------------------------------------
    'A tick that misses its bounded window is dropped rather than delayed, which
    'ends the chain while the running flag is still True. The next start repairs
    'it, and must schedule exactly one replacement
        M_Timer_Test_Reset
        M_Timer_Start
        M_Timer_Test_LastRegistration RegEarliest, RegLatest, RegProcedure, _
            RegSchedule, RegErrNumber, BaselineCount
        ArmedEarliest = RegEarliest
        ArmedProcedure = RegProcedure

        M_Timer_Test_ExpireRegistration
        M_Timer_Start
        M_Timer_Test_LastRegistration RegEarliest, RegLatest, RegProcedure, _
            SchedAfterRecovery, RegErrNumber, CountAfterRecovery
        RunAfterRecovery = M_Timer_Test_IsRunning()
    'A registration still inside its window needs no replacement. This start runs
    'before any assertion so no tick can fire between the two
        M_Timer_Start
        M_Timer_Test_LastRegistration RegEarliest, RegLatest, RegProcedure, _
            RegSchedule, RegErrNumber, CountAfterHealthy

        TST_DP_AssertEqualsLong "Recovery schedules exactly one replacement", _
            BaselineCount + 1, CountAfterRecovery
        TST_DP_AssertTrue "Recovery leaves the timer running", RunAfterRecovery
        TST_DP_AssertTrue "The replacement registration is a schedule", _
            SchedAfterRecovery
        TST_DP_AssertEqualsLong "A healthy registration schedules nothing extra", _
            CountAfterRecovery, CountAfterHealthy

    'Stop the replacement, then cancel the registration recovery abandoned
        M_Timer_Stop
        TST_DP_CancelRegistrationForTest ArmedEarliest, ArmedProcedure

'-------------------------------------------------------------------------------
' AN ACTIVE TICK WITH NO LOADED FORM STOPS THE TIMER
'-------------------------------------------------------------------------------
    'The live clock exists to refresh a loaded form. A tick that arrives while
    'the timer is active but no form is loaded must stop the clock rather than
    'reschedule, or the chain runs forever against nothing
    '
    'No form is loaded at this point in the run, and this path is what stopped
    'the timer mid-suite while the cases above asserted inline. It is asserted
    'here rather than left as an accident
        M_Timer_Test_Reset
        M_Timer_Start
        M_Timer_Test_LastRegistration RegEarliest, RegLatest, RegProcedure, _
            RegSchedule, RegErrNumber, BaselineCount
        ArmedEarliest = RegEarliest
        ArmedProcedure = RegProcedure

        M_Timer_Tick
        RunAfterTick = M_Timer_Test_IsRunning()
        M_Timer_Test_LastRegistration TickEarliest, RegLatest, RegProcedure, _
            TickSchedule, RegErrNumber, CountAfterTick

        TST_DP_AssertFalse "An active tick with no loaded form stops the timer", _
            RunAfterTick
        TST_DP_AssertFalse "The stopping tick cancels rather than reschedules", _
            TickSchedule
        TST_DP_AssertTrue "The stopping tick cancels the scheduled registration", _
            TickEarliest = ArmedEarliest
        TST_DP_AssertEqualsLong "The stopping tick makes exactly one scheduling call", _
            BaselineCount + 1, CountAfterTick

'-------------------------------------------------------------------------------
' THE HEALTH BRIDGE THE FORM USES
'-------------------------------------------------------------------------------
    'UF_DatePicker reaches the health check through M_Timer_EnsureHealthy. It
    'previously went through M_Timer_ApplyClockMode, which stops the timer
    'unconditionally first, so the check was unreachable and a dropped
    'registration became a refused restart. Both bridge outcomes are asserted
        M_Timer_Test_Reset
        M_Timer_Start
        M_Timer_Test_LastRegistration RegEarliest, RegLatest, RegProcedure, _
            RegSchedule, RegErrNumber, BaselineCount
        ArmedEarliest = RegEarliest
        ArmedProcedure = RegProcedure

    'A healthy registration must cost nothing at all
        M_Timer_EnsureHealthy "TST_DP_RunSuite_Timer"
        RunBridgeHealthy = M_Timer_Test_IsRunning()
        M_Timer_Test_LastRegistration RegEarliest, RegLatest, RegProcedure, _
            RegSchedule, RegErrNumber, CountBridgeHealthy

    'An expired registration must be replaced exactly once
        M_Timer_Test_ExpireRegistration
        M_Timer_EnsureHealthy "TST_DP_RunSuite_Timer"
        RunBridgeRepair = M_Timer_Test_IsRunning()
        M_Timer_Test_LastRegistration RegEarliest, RegLatest, RegProcedure, _
            RegSchedule, RegErrNumber, CountBridgeRepair

        TST_DP_AssertEqualsLong "The bridge schedules nothing for a healthy timer", _
            BaselineCount, CountBridgeHealthy
        TST_DP_AssertTrue "The bridge leaves a healthy timer running", _
            RunBridgeHealthy
        TST_DP_AssertEqualsLong "The bridge replaces an expired registration once", _
            BaselineCount + 1, CountBridgeRepair
        TST_DP_AssertTrue "The bridge leaves the repaired timer running", _
            RunBridgeRepair

    'Stop the replacement, then cancel the registration recovery abandoned
        M_Timer_Stop
        TST_DP_CancelRegistrationForTest ArmedEarliest, ArmedProcedure

'-------------------------------------------------------------------------------
' RESTORE TIMER STATE
'-------------------------------------------------------------------------------
    'Leave the timer stopped and the recorder clean for the suites that follow
        M_Timer_Stop
        M_Timer_Test_Reset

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
        SavedErrNumber = Err.Number
        SavedErrDescription = Err.Description
        SavedErrSource = Err.Source
    'Release timer state on the failure path. This runs after the original error
    'was captured, so a cleanup failure cannot overwrite the assertion failure
        On Error Resume Next
        M_Timer_Test_ArmScheduleFault 0
        M_Timer_Stop
        TST_DP_CancelRegistrationForTest ArmedEarliest, ArmedProcedure
        M_Timer_Test_Reset
        Err.Clear
    'Record the suite-level failure from the captured values
        TST_DP_RecordFail "Timer suite failed", _
            "Error " & VBA.CStr(SavedErrNumber) & " - " & SavedErrDescription & _
            " | Source=" & SavedErrSource
        Err.Clear

End Sub

Public Sub TST_DP_RunSuite_PreCreateHidden()

'
'-------------------------------------------------------------------------------
'                            PRE-CREATE HIDDEN SUITE
'-------------------------------------------------------------------------------
' PURPOSE
'   Validates M_GridIcon_PreCreateHidden startup optimization behavior
'
' WHY THIS EXISTS
'   M_GridIcon_PreCreateHidden pre-creates the grid icon during DP_Start and
'   hides it so the high-frequency SelectionChange path can move and show an
'   already-created shape instead of creating one on demand. If pre-creation
'   fails, leaves the shape visible, or creates duplicate shapes, the
'   SelectionChange path degrades to on-demand creation, losing the
'   startup-latency benefit.
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Enables the grid icon feature via setter, purges stale icons, calls
'   M_GridIcon_PreCreateHidden, and asserts that:
'     - the tracked reference is set after pre-creation
'     - the shape exists on the scratch sheet with the expected name
'     - the shape is hidden (Visible = msoFalse) immediately after pre-creation
'     - calling M_GridIcon_PreCreateHidden again is safe and does not create a
'       duplicate shape
'
'   Then disables the grid icon feature via setter, purges again, calls
'   M_GridIcon_PreCreateHidden, and asserts that no shape was created.
'
' ERROR POLICY
'   Records suite-level failures and continues.
'
' DEPENDENCIES
'   M_GridIcon_PreCreateHidden
'   M_GridIcon_PurgeAll
'   M_Settings_SetShowGridIcon
'   gDP_GridIconShape
'   DP_GRID_ICON_NAME
'   TST_DP_ShapeExists
'   TST_DP_CountNamedShapes
'
' NOTES
'   ScreenUpdating is set True before pre-creation because M_GridIcon_Create
'   captures PreviousScreenUpdating. With ScreenUpdating = False the final
'   shape show step may silently fail on some Excel builds. The tracked
'   reference being set is the correct invariant to assert; Visible state is
'   a rendering detail that this suite does not assert.
'
' Author: Daniele Penza
' Updated: 2026-08-27
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME     As String = "M_cDP_TestRuntime.TST_DP_RunSuite_PreCreateHidden" 'Current procedure name

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
    'Set the current suite name
        gTST_DP_CurrentSuite = "PreCreateHidden"
    'Enable suite-level error handling
        On Error GoTo SuiteFail
    'Disable Excel events because the live manager may still be active after
    'RepairRuntime and should not interfere with this controlled grid-icon test
        Excel.Application.EnableEvents = False
    'Reject a missing scratch worksheet before using it as the explicit anchor
        If gTST_DP_ScratchSheet Is Nothing Then
            Err.Raise vbObjectError + 513, _
                "TST_DP_RunSuite_PreCreateHidden", _
                "Scratch worksheet is not available"
        End If
    'Ensure the scratch worksheet is visible without activating it
        If gTST_DP_ScratchSheet.Visible <> xlSheetVisible Then
            gTST_DP_ScratchSheet.Visible = xlSheetVisible
        End If

'-------------------------------------------------------------------------------
' PREPARE FEATURE STATE
'-------------------------------------------------------------------------------
    'Enable the grid icon feature via setter
        M_Settings_SetShowGridIcon True

    'Purge any stale grid icons before the suite
        M_GridIcon_PurgeAll

'-------------------------------------------------------------------------------
' PRE-CREATE ON ELIGIBLE CELL
'-------------------------------------------------------------------------------
    'Restore ScreenUpdating so M_GridIcon_Create captures True as its
    'PreviousScreenUpdating and restores it on exit
        Excel.Application.ScreenUpdating = True
    'Pre-create the grid icon using the scratch-sheet anchor cell
        M_GridIcon_PreCreateHidden gTST_DP_ScratchSheet.Range("D5")
    'Suppress ScreenUpdating for remaining cleanup steps
        Excel.Application.ScreenUpdating = False
    'Allow the drawing layer to settle after pre-creation
        DoEvents

    'Assert the tracked reference is set after pre-creation
        TST_DP_AssertFalse "Tracked reference is set after PreCreateHidden", _
            (gDP_GridIconShape Is Nothing)

    'Assert the shape exists on the scratch sheet with the expected name
        TST_DP_AssertTrue "Shape exists on scratch sheet after PreCreateHidden", _
            TST_DP_ShapeExists(gTST_DP_ScratchSheet, DP_GRID_ICON_NAME)

    'Assert the shape is hidden after pre-creation using the tracked reference
    'Note: gDP_GridIconShape.Visible = msoFalse is the correct invariant here.
    'M_GridIcon_PreCreateHidden explicitly sets Visible = msoFalse after creation.
    'The shape was never shown, so the msoFalse state does not depend on
    'ScreenUpdating behavior.
        If Not gDP_GridIconShape Is Nothing Then
            TST_DP_AssertTrue "Shape is hidden (Visible=msoFalse) after PreCreateHidden", _
                (gDP_GridIconShape.Visible = msoFalse)
        End If

'-------------------------------------------------------------------------------
' IDEMPOTENT SECOND CALL
'-------------------------------------------------------------------------------
    'Call M_GridIcon_PreCreateHidden again when a shape already exists
        M_GridIcon_PreCreateHidden gTST_DP_ScratchSheet.Range("D5")

    'Assert only one shape exists after the second pre-create call
        TST_DP_AssertEqualsLong "PreCreateHidden is idempotent when shape already exists", _
            1, _
            TST_DP_CountNamedShapes(gTST_DP_HostWorkbook, DP_GRID_ICON_NAME)

    'Record that PreCreateHidden completed without raising on a second call
        TST_DP_RecordPass "PreCreateHidden does not raise on a second call", vbNullString

'-------------------------------------------------------------------------------
' DISABLED FEATURE BEHAVIOR
'-------------------------------------------------------------------------------
    'Purge before the disabled test to ensure a clean state
        M_GridIcon_PurgeAll

    'Disable the grid icon feature via setter
        M_Settings_SetShowGridIcon False

    'Call M_GridIcon_PreCreateHidden while the feature is disabled
        M_GridIcon_PreCreateHidden gTST_DP_ScratchSheet.Range("D5")

    'Assert no shape was created while the feature is disabled
        TST_DP_AssertFalse "PreCreateHidden creates no shape when feature is disabled", _
            TST_DP_ShapeExists(gTST_DP_ScratchSheet, DP_GRID_ICON_NAME)

'-------------------------------------------------------------------------------
' RESTORE FEATURE STATE FOR SUBSEQUENT SUITES
'-------------------------------------------------------------------------------
    'Re-enable the grid icon feature via setter
        M_Settings_SetShowGridIcon True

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
        TST_DP_RecordFail "PreCreateHidden suite failed", _
            "Error " & VBA.CStr(Err.Number) & " - " & Err.Description
        Err.Clear

End Sub
