Attribute VB_Name = "M_cDP_TestCoexistence"

Option Explicit
Option Private Module

'
'-------------------------------------------------------------------------------
' MODULE: M_cDP_TestCoexistence
'-------------------------------------------------------------------------------
' PURPOSE
'   Holds the TwoProviders suite, which runs real copies of the DatePicker side
'   by side in one Excel session
'
' WHY THIS EXISTS
'   The ProviderCoexistence suite represents the other copy by its registry
'   entry. Only a second VBA project shows that two copies, each with its own
'   manager, timer and form, do not disturb each other (#14)
'
' INPUTS
'   None at module level
'
' RETURNS
'   Nothing at module level
'
' BEHAVIOR
'   TST_DP_RunSuite_TwoProviders saves copies of the workbook that holds this
'   project, opens them and calls them by name. Such a copy is called a peer.
'   The same module runs inside each peer, where
'   TST_DP_Coexistence_RunPeerAction carries out one named action
'
' ERROR POLICY
'   A suite records assertion failures and continues. An error that escapes a
'   suite is recorded by TST_DP_RunSuiteSafe, and the run goes on with the next
'   suite. An error inside a peer comes back as text
'
' DEPENDENCIES
'   M_cDP_Test
'     TST_DP_PeerCall, the entry point of a peer
'   M_cDP_TestSupport
'   M_DatePicker
'   M_DP_Lease
'   M_DP_Runtime
'   M_DP_Timer
'   M_DP_Window
'   Excel object model
'
' NOTES
'   Option Private Module keeps these procedures out of the Alt+F8 macro list
'   and out of other VBA projects. A procedure is Public only where another
'   harness module calls it
'
'   Run one suite on its own with TST_DP_RunSuites of M_cDP_Test
'
'   A VBA reset stops the code of every project, this one included, so no suite
'   can test it
'
' UPDATED
'   2027-01-04
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' PRIVATE CONSTANTS
'-------------------------------------------------------------------------------
    Private Const TST_DP_PEER_ENTRY         As String = "M_cDP_Test.TST_DP_PeerCall"    'Entry point of a peer
    Private Const TST_DP_PEER_OK            As String = "OK"                            'Answer of an action that succeeded
    Private Const TST_DP_PEER_YES           As String = "YES"                           'Answer of a condition that holds
    Private Const TST_DP_PEER_NO            As String = "NO"                            'Answer of a condition that fails

    Private Const TST_DP_DATE_CELL          As String = "B2"                            'Cell that shows the icon
    Private Const TST_DP_OTHER_DATE_CELL    As String = "B4"                            'Second cell that shows the icon
    Private Const TST_DP_BLANK_CELL         As String = "D2"                            'Cell that shows no icon
    Private Const TST_DP_OTHER_BLANK_CELL   As String = "D4"                            'Second cell that shows no icon
    Private Const TST_DP_WRITE_CELL         As String = "D6"                            'Cell that receives today's date

    Private Const TST_DP_FOREIGN_TEXT       As String = "Not a DatePicker icon"         'Alternative text of the unrelated shape

    Private Const TST_DP_SELECTION_PAIRS    As Long = 25                                'Pairs of selections in one measurement
    Private Const TST_DP_SELECTION_LIMIT    As Double = 250#                            'Longest accepted average, in milliseconds

'-------------------------------------------------------------------------------
' PRIVATE STATE
'-------------------------------------------------------------------------------
    Private mTST_DP_PeerFolder              As String                                   'Folder that holds the saved copies
    Private mTST_DP_PeerStamp               As String                                   'Part of the names of this run
    Private mTST_DP_MenuCount               As Long                                     'Entries one copy adds in a window

Public Sub TST_DP_RunSuite_TwoProviders()

'
'-------------------------------------------------------------------------------
'                           TWO REAL PROVIDERS SUITE
'-------------------------------------------------------------------------------
' PURPOSE
'   Runs copies of the DatePicker side by side in this Excel session and checks
'   that each one keeps working whatever the others do
'
' WHY THIS EXISTS
'   Each copy is a VBA project with its own manager, timer and form, and every
'   one receives the events of every workbook. The rules that keep them apart
'   have to hold with real projects and real events (#14)
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Saves three copies of the workbook that holds this project and opens them.
'   Then checks, with real selections and activations:
'     - two workbooks with a copy, of which one stops and then one is closed
'       without a stop
'     - an add-in and a workbook with a copy, repaired, stopped and closed in
'       turn
'     - a shape of another tool, which has to stay
'     - the time one selection takes with no copy, one copy and two copies
'
' ERROR POLICY
'   Records suite-level failures and continues. On every path closes and deletes
'   the copies, restores the Application state and the settings, and leaves the
'   run owning the lease
'
' DEPENDENCIES
'   TST_DP_Peers_OpenCopy
'   TST_DP_Peers_CheckTwoWorkbooks
'   TST_DP_Peers_CheckAddinAndWorkbook
'   TST_DP_Peers_RemoveCopy
'   Excel object model
'
' NOTES
'   The project under test only watches: it releases its manager and its lease,
'   so the peers are the only copies that run
'
'   The workbook has to be saved with its macros before the run, because an
'   unsaved workbook has no file format a copy could be saved in
'
'   The add-in peer is a copy whose IsAddin property is set. When this project
'   is itself in an add-in, the peer is a copy of that add-in
'
' Author: Daniele Penza
' Updated: 2027-01-02
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME         As String = "M_cDP_TestCoexistence.TST_DP_RunSuite_TwoProviders" 'Current procedure name

    Dim PlainBook           As Excel.Workbook               'Workbook without a copy
    Dim PlainSheet          As Excel.Worksheet              'Sheet of that workbook the checks select on
    Dim ForeignSheet        As Excel.Worksheet              'Sheet with the shape of another tool
    Dim FirstBook           As Excel.Workbook               'Workbook with a copy, closed without a stop
    Dim SecondBook          As Excel.Workbook               'Workbook with a copy, stopped and closed
    Dim AddinBook           As Excel.Workbook               'Copy that runs as an add-in
    Dim ManagerBefore       As Boolean                      'True when a runtime manager existed on entry
    Dim SavedEvents         As Boolean                      'EnableEvents on entry
    Dim SavedScreen         As Boolean                      'ScreenUpdating on entry
    Dim SavedSecurity       As MsoAutomationSecurity        'AutomationSecurity on entry
    Dim ErrorNumber         As Long                         'Captured error number
    Dim ErrorDescription    As String                       'Captured error description

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
    'Remember the state to restore
        ManagerBefore = Not (gDP_Manager Is Nothing)
        SavedEvents = Excel.Application.EnableEvents
        SavedScreen = Excel.Application.ScreenUpdating
        SavedSecurity = Excel.Application.AutomationSecurity
    'Route failures to the suite handler and name the suite
        On Error GoTo SuiteFail
        gTST_DP_CurrentSuite = "TwoProviders"

'-------------------------------------------------------------------------------
' VALIDATE THE HOST
'-------------------------------------------------------------------------------
    'Only a saved workbook can be copied with its macros
        If VBA.LenB(ThisWorkbook.Path) = 0 Then
            TST_DP_RecordFail "Two providers suite setup", _
                "Save the workbook that holds the harness with its macros, then run again"
            GoTo SuiteExit
        End If

'-------------------------------------------------------------------------------
' STEP ASIDE
'-------------------------------------------------------------------------------
    'Release the manager and everything this project registered
        Set gDP_Manager = Nothing
        TST_DP_ForceClearLeaseForTest
        M_Lease_Test_ClearOwnerToken
        TST_DP_DeleteMenuEntriesForTest
        M_GridIcon_PurgeAll

'-------------------------------------------------------------------------------
' SET UP THE WORKBOOKS
'-------------------------------------------------------------------------------
    'Open the copies without running their startup code
        Excel.Application.EnableEvents = False
        Excel.Application.AutomationSecurity = msoAutomationSecurityLow
        TST_DP_Peers_CreateFolder
        TST_DP_Peers_OpenCopy "First", False, FirstBook
        TST_DP_Peers_OpenCopy "Second", False, SecondBook
        TST_DP_Peers_OpenCopy "Addin", True, AddinBook
        Excel.Application.AutomationSecurity = SavedSecurity
    'Add a workbook without a copy, with a shape that only shares the icon's name
        Set PlainBook = Excel.Application.Workbooks.Add
        Set PlainSheet = TST_DP_Peers_AddSheet(PlainBook)
        Set ForeignSheet = TST_DP_Peers_AddSheet(PlainBook)
        TST_DP_AddNamedShapeForTest ForeignSheet, DP_GRID_ICON_NAME, TST_DP_FOREIGN_TEXT
    'Count the menus one copy adds its entry to
        PlainBook.Activate
        PlainSheet.Activate
        mTST_DP_MenuCount = TST_DP_PlantMenuEntriesForTest("TST-COUNT-TOKEN")
        TST_DP_DeleteMenuEntriesForTest
    'Let the copies receive real events, on a screen that is drawn
        Excel.Application.ScreenUpdating = True
        Excel.Application.EnableEvents = True

'-------------------------------------------------------------------------------
' CHECK THE COPIES
'-------------------------------------------------------------------------------
    'Measure Excel by itself, then run the two sessions #14 asks for
        TST_DP_Peers_MeasureSelections "No copy", PlainSheet
        TST_DP_Peers_CheckTwoWorkbooks PlainSheet, FirstBook, SecondBook
        TST_DP_Peers_CheckAddinAndWorkbook PlainSheet, AddinBook, SecondBook
    'Nothing in either session may have touched the shape of another tool
        TST_DP_AssertEqualsLong "An unrelated shape with the icon's name stays", _
            1, ForeignSheet.Shapes.Count
        TST_DP_AssertEqualsString "The unrelated shape is unchanged", _
            TST_DP_FOREIGN_TEXT, ForeignSheet.Shapes(1).AlternativeText

'-------------------------------------------------------------------------------
' EXIT PROCEDURE
'-------------------------------------------------------------------------------
SuiteExit:
    'Never let restoration raise back into the suite handler
        On Error Resume Next
    'Stop the copies that are still open, close them and delete the files
        Excel.Application.EnableEvents = False
        TST_DP_Peers_RemoveCopy FirstBook
        TST_DP_Peers_RemoveCopy SecondBook
        TST_DP_Peers_RemoveCopy AddinBook
        TST_DP_Peers_DeleteFolder
        Set FirstBook = Nothing
        Set SecondBook = Nothing
        Set AddinBook = Nothing
    'Close the workbook without a copy, with the menus of its window
        TST_DP_DeleteMenuEntriesForTest
        Set ForeignSheet = Nothing
        Set PlainSheet = Nothing
        If Not PlainBook Is Nothing Then PlainBook.Close SaveChanges:=False
        Set PlainBook = Nothing
    'Restore the Application state
        Excel.Application.AutomationSecurity = SavedSecurity
        Excel.Application.ScreenUpdating = SavedScreen
        Excel.Application.EnableEvents = SavedEvents
    'Leave the run owning the lease, as it did before this suite
        gTST_DP_HostWorkbook.Activate
        TST_DP_DeleteMenuEntriesForTest
        TST_DP_ForceClearLeaseForTest
        M_GridIcon_PurgeAll
        M_Lease_Test_ClearOwnerToken
        M_Lease_TryAcquire
    'Register again what this project had
        M_KeyboardShortcut_Update
        M_ContextMenu_Update
        If ManagerBefore Then M_Picker_EnsureManager
    'Clear any suppressed restoration error
        Err.Clear
        On Error GoTo 0
        Exit Sub

'-------------------------------------------------------------------------------
' ERROR HANDLER
'-------------------------------------------------------------------------------
SuiteFail:
    'Capture the error number
        ErrorNumber = Err.Number
    'Capture the error description
        ErrorDescription = Err.Description
    'Record the failure and clear the error
        TST_DP_RecordFail "Two providers suite", _
            "Error " & VBA.CStr(ErrorNumber) & " - " & ErrorDescription
        Err.Clear
    'Close the copies and restore the state regardless
        Resume SuiteExit

End Sub

Public Function TST_DP_Coexistence_RunPeerAction(ByVal ActionName As String) As String

'
'-------------------------------------------------------------------------------
'                         RUN ONE ACTION INSIDE A PEER
'-------------------------------------------------------------------------------
' PURPOSE
'   Carries out one named action in the project that holds this procedure and
'   answers with text
'
' WHY THIS EXISTS
'   The suite runs in one project and has to start, stop and question another. A
'   single entry point with its own error handler keeps a failure in a peer from
'   opening a modal error window
'
' INPUTS
'   ActionName
'     Action to carry out, as listed under BEHAVIOR
'
' RETURNS
'   The answer of the action. An action that fails or is unknown answers with a
'   text that starts with ERROR
'
' BEHAVIOR
'   START, STOP, REPAIR
'     runs DP_Start, DP_Stop or DP_RepairRuntime
'   RIGHTCLICK
'     does what a right-click on a cell does before the menu opens
'   DOUBLECLICK
'     does what a double-click on the selected cell does, with the setting on,
'     and answers YES when the picker took it, otherwise NO
'   TODAY
'     runs DP_Today
'   TOKEN
'     answers the owner token
'   TIMERSTART
'     starts the live clock and answers the registered callback
'   TIMERSTOP
'     stops the live clock and confirms that Excel cancelled it
'   TIMERRUNNING, FORMLOADED
'     answers YES or NO
'   PRELOAD, CLOSE
'     runs DP_Preload or DP_Close
'   WINDOW
'     answers the native window handle of the loaded form
'
' ERROR POLICY
'   Never raises. Answers with ERROR, the number and the description
'
' DEPENDENCIES
'   TST_DP_Peers_UseKnownSettings
'   DP_Start
'   DP_Stop
'   DP_RepairRuntime
'   DP_Today
'   DP_Preload
'   DP_Close
'   M_Timer_Start
'   M_Timer_TryStop
'   M_ContextMenu_EnsureForRightClick
'   cDatePickerManager.Handle_SheetBeforeDoubleClick
'   M_Window_GetUserFormHwnd
'
' NOTES
'   M_cDP_Test.TST_DP_PeerCall passes the call on, because only that module can
'   be reached from another project
'
'   DP_Start and DP_RepairRuntime create a manager, which loads the saved
'   settings, so both are followed by the settings of the suite
'
'   None of the three lifecycle calls raises when it is refused, so the recorded
'   outcome decides the answer
'
' Author: Daniele Penza
' Updated: 2027-01-04
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME         As String = "M_cDP_TestCoexistence.TST_DP_Coexistence_RunPeerAction" 'Current procedure name

    Dim Answer              As String       'Answer of the action
    Dim ErrorNumber         As Long         'Captured error number
    Dim ErrorDescription    As String       'Captured error description
    Dim EarliestTime        As Date         'Registered start time, not used
    Dim LatestTime          As Date         'Registered deadline, not used
    Dim CallbackName        As String       'Registered callback
    Dim ScheduleFlag        As Boolean      'Registered or cancelled, not used
    Dim CallCount           As Long         'Calls of the scheduler, not used
    Dim CancelFlag          As Boolean      'Cancel flag of a double-click

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
    'Turn every failure into an answer
        On Error GoTo ErrorHandler
    'Assume the action succeeds
        Answer = TST_DP_PEER_OK

'-------------------------------------------------------------------------------
' RUN THE ACTION
'-------------------------------------------------------------------------------
    'Carry out the named action
        Select Case VBA.UCase$(ActionName)
            Case "START"
                M_Lease_Test_SilenceRefusalReport True
                DP_Start
                If Not M_Lifecycle_Test_LastSucceeded() Then Answer = "ERROR start refused"
                TST_DP_Peers_UseKnownSettings

            Case "STOP"
                DP_Stop
                If Not M_Lifecycle_Test_LastSucceeded() Then Answer = "ERROR incomplete stop"

            Case "REPAIR"
                DP_RepairRuntime
                If Not M_Lifecycle_Test_LastSucceeded() Then Answer = "ERROR repair refused"
                TST_DP_Peers_UseKnownSettings

            Case "RIGHTCLICK"
                M_ContextMenu_EnsureForRightClick

            Case "DOUBLECLICK"
                gDP_OpenOnDoubleClick = True
                gDP_Manager.Handle_SheetBeforeDoubleClick Excel.Application.Selection, CancelFlag
                gDP_OpenOnDoubleClick = False
                Answer = VBA.IIf(CancelFlag, TST_DP_PEER_YES, TST_DP_PEER_NO)

            Case "TODAY"
                DP_Today

            Case "TOKEN"
                Answer = M_Lease_LocalOwnerId()

            Case "TIMERSTART"
                M_Timer_Start
                M_Timer_Test_LastRegistration EarliestTime, LatestTime, _
                    CallbackName, ScheduleFlag, ErrorNumber, CallCount
                Answer = CallbackName

            Case "TIMERSTOP"
                If Not M_Timer_TryStop(ErrorNumber, ErrorDescription) Then
                    Answer = "ERROR " & VBA.CStr(ErrorNumber) & " - " & ErrorDescription
                End If

            Case "TIMERRUNNING"
                Answer = VBA.IIf(M_Timer_Test_IsRunning(), TST_DP_PEER_YES, TST_DP_PEER_NO)

            Case "PRELOAD"
                DP_Preload

            Case "CLOSE"
                DP_Close

            Case "FORMLOADED"
                Answer = VBA.IIf( _
                    TST_DP_IsPickerFormLoadedForTest(), TST_DP_PEER_YES, TST_DP_PEER_NO)

            Case "WINDOW"
                Answer = VBA.CStr(M_Window_GetUserFormHwnd( _
                    M_FormBridge_GetLoadedForm(DP_FORM_NAME)))

            Case Else
                Answer = "ERROR unknown action " & ActionName

        End Select

'-------------------------------------------------------------------------------
' RETURN VALUE
'-------------------------------------------------------------------------------
    'Return the answer
        TST_DP_Coexistence_RunPeerAction = Answer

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
    'Clear the error and answer with it
        Err.Clear
        TST_DP_Coexistence_RunPeerAction = _
            "ERROR " & VBA.CStr(ErrorNumber) & " - " & ErrorDescription

End Function

Private Sub TST_DP_Peers_UseKnownSettings()

'
'-------------------------------------------------------------------------------
'                         TURN ON WHAT THE SUITE CHECKS
'-------------------------------------------------------------------------------
' PURPOSE
'   Turns on the icon, the right-click entry and the shortcut in this peer and
'   registers them
'
' WHY THIS EXISTS
'   The peers read the settings the user saved, and the outcome of the suite
'   must not depend on them
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Sets the four values in memory, then registers the menu and the shortcut and
'   refreshes the current selection
'
' ERROR POLICY
'   Lets errors reach the caller
'
' DEPENDENCIES
'   M_ContextMenu_Update
'   M_KeyboardShortcut_Update
'   cDatePickerManager.Handle_SelectionChange
'
' NOTES
'   Nothing is saved, so the user's settings stay as they are. The holiday
'   callback is cleared because it could refuse today's date
'
' Author: Daniele Penza
' Updated: 2027-01-02
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' SET THE VALUES
'-------------------------------------------------------------------------------
    'Turn on the three features and the native window access
        gDP_ShowGridIcon = True
        gDP_ShowRightClick = True
        gDP_EnableKeyboardShortcut = True
        gDP_UseWinAPI = M_Platform_CanUseWinAPI()
    'No date may be refused
        gDP_HolidayCallbackName = VBA.vbNullString

'-------------------------------------------------------------------------------
' REGISTER THEM
'-------------------------------------------------------------------------------
    'Register the entry points and refresh the current selection
        M_ContextMenu_Update
        M_KeyboardShortcut_Update
        If Not gDP_Manager Is Nothing Then gDP_Manager.Handle_SelectionChange

End Sub

Private Sub TST_DP_Peers_CreateFolder()

'
'-------------------------------------------------------------------------------
'                       CREATE THE FOLDER FOR THE COPIES
'-------------------------------------------------------------------------------
' PURPOSE
'   Creates a new folder for the copies in the user's temporary folder
'
' WHY THIS EXISTS
'   The copies must not appear next to the user's files, and two runs must not
'   meet
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Builds a name from the current time, creates the folder and keeps its path
'
' ERROR POLICY
'   Raises when there is no temporary folder or the folder cannot be created
'
' DEPENDENCIES
'   VBA.Environ$
'
' NOTES
'   TST_DP_Peers_DeleteFolder removes the folder
'
' Author: Daniele Penza
' Updated: 2027-01-02
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME     As String = "M_cDP_TestCoexistence.TST_DP_Peers_CreateFolder" 'Current procedure name

    Dim ParentFolder    As String       'Temporary folder of the user

'-------------------------------------------------------------------------------
' RESOLVE THE PARENT FOLDER
'-------------------------------------------------------------------------------
    'Read the temporary folder
        ParentFolder = VBA.Environ$("TEMP")
        If VBA.LenB(ParentFolder) = 0 Then
            Err.Raise vbObjectError + 513, PROC_NAME, "There is no temporary folder"
        End If

'-------------------------------------------------------------------------------
' CREATE THE FOLDER
'-------------------------------------------------------------------------------
    'Use the time to the second, which no earlier run can have used
        mTST_DP_PeerStamp = VBA.Format$(VBA.Now, "yyyymmddhhnnss")
        mTST_DP_PeerFolder = VBA.vbNullString
        VBA.MkDir ParentFolder & "\DatePicker_Peers_" & mTST_DP_PeerStamp
        mTST_DP_PeerFolder = ParentFolder & "\DatePicker_Peers_" & mTST_DP_PeerStamp

End Sub

Private Sub TST_DP_Peers_DeleteFolder()

'
'-------------------------------------------------------------------------------
'                        DELETE THE FOLDER OF THE COPIES
'-------------------------------------------------------------------------------
' PURPOSE
'   Deletes the folder of this run
'
' WHY THIS EXISTS
'   A test must not leave files behind
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Does nothing when no folder was created. Deletes the folder, which is empty
'   once every copy is removed
'
' ERROR POLICY
'   Never raises. A folder that still holds a file stays
'
' DEPENDENCIES
'   TST_DP_Peers_RemoveCopy
'
' NOTES
'   Only the folder TST_DP_Peers_CreateFolder made is deleted
'
' Author: Daniele Penza
' Updated: 2027-01-02
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
    'Never let cleanup raise into the suite
        On Error Resume Next

'-------------------------------------------------------------------------------
' DELETE THE FOLDER
'-------------------------------------------------------------------------------
    'Delete the folder of this run and forget it
        If VBA.LenB(mTST_DP_PeerFolder) > 0 Then VBA.RmDir mTST_DP_PeerFolder
        mTST_DP_PeerFolder = VBA.vbNullString
    'Clear any suppressed cleanup error
        Err.Clear

End Sub

Private Sub TST_DP_Peers_OpenCopy( _
    ByVal PeerName As String, _
    ByVal AsAddin As Boolean, _
    ByRef PeerBook As Excel.Workbook)
'
'-------------------------------------------------------------------------------
'                            SAVE AND OPEN ONE COPY
'-------------------------------------------------------------------------------
' PURPOSE
'   Saves a copy of the workbook that holds this project and opens it
'
' WHY THIS EXISTS
'   Two copies are two VBA projects, and Excel cannot open one file twice
'
' INPUTS
'   PeerName
'     Name of the copy, unique in one run
'
'   AsAddin
'     True for a copy that runs as an add-in, False for one inside a workbook
'
'   PeerBook
'     Receives the open workbook of the copy. It is set as soon as the workbook
'     is open, so that the suite can close it when a later step fails
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Saves the copy with the extension of this workbook, opens it read-only and
'   sets its kind. A new sheet with date cells is added to a copy inside a
'   workbook
'
' ERROR POLICY
'   Lets errors reach the suite
'
' DEPENDENCIES
'   TST_DP_Peers_AddSheet
'
' NOTES
'   Call it with Application events off, so that the startup code of the copy
'   does not run
'
'   The kind is set before the copy starts, because it is read at that moment
'
' Author: Daniele Penza
' Updated: 2027-01-02
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME     As String = "M_cDP_TestCoexistence.TST_DP_Peers_OpenCopy" 'Current procedure name

    Dim PeerPath        As String       'Full name of the copy
    Dim FileExtension   As String       'Extension of this workbook, with the dot

'-------------------------------------------------------------------------------
' SAVE THE COPY
'-------------------------------------------------------------------------------
    'Keep the extension, because the copy has the same file format
        FileExtension = VBA.Mid$(ThisWorkbook.Name, VBA.InStrRev(ThisWorkbook.Name, "."))
        PeerPath = mTST_DP_PeerFolder & "\DatePicker_" & PeerName & "_" & _
            mTST_DP_PeerStamp & FileExtension
        ThisWorkbook.SaveCopyAs PeerPath

'-------------------------------------------------------------------------------
' OPEN THE COPY
'-------------------------------------------------------------------------------
    'Open it and set its kind
        Set PeerBook = Excel.Application.Workbooks.Open( _
            Filename:=PeerPath, UpdateLinks:=0, ReadOnly:=True, AddToMru:=False)
        PeerBook.IsAddin = AsAddin
    'Give a workbook a sheet of its own to select on
        If Not AsAddin Then TST_DP_Peers_AddSheet PeerBook

End Sub

Private Function TST_DP_Peers_AddSheet(ByVal TargetBook As Excel.Workbook) As Excel.Worksheet

'
'-------------------------------------------------------------------------------
'                          ADD A SHEET WITH DATE CELLS
'-------------------------------------------------------------------------------
' PURPOSE
'   Adds a worksheet with two date cells to a workbook and leaves it active
'
' WHY THIS EXISTS
'   The checks select a cell that shows the icon and one that does not
'
' INPUTS
'   TargetBook
'     Workbook that receives the sheet
'
' RETURNS
'   The new worksheet
'
' BEHAVIOR
'   Adds the sheet before the first one and fills the two date cells
'
' ERROR POLICY
'   Lets errors reach the suite
'
' DEPENDENCIES
'   Excel object model
'
' NOTES
'   The other cells the checks use stay blank and keep the General format
'
'   Worksheets.Add has been seen to report error 1004 although it added the
'   sheet. The count of the sheets decides, and the new one is the first
'
' Author: Daniele Penza
' Updated: 2027-01-02
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME     As String = "M_cDP_TestCoexistence.TST_DP_Peers_AddSheet" 'Current procedure name

    Dim NewSheet        As Excel.Worksheet  'Added worksheet
    Dim CountBefore     As Long             'Sheets before the new one

'-------------------------------------------------------------------------------
' ADD THE SHEET
'-------------------------------------------------------------------------------
    'Add it in front, so that Worksheets(1) finds it again
        CountBefore = TargetBook.Sheets.Count
        On Error Resume Next
        TargetBook.Worksheets.Add Before:=TargetBook.Sheets(1)
        Err.Clear
        On Error GoTo 0
    'Go by the count, not by the error
        If TargetBook.Sheets.Count <> CountBefore + 1 Then
            Err.Raise vbObjectError + 514, PROC_NAME, "The worksheet was not added"
        End If
        Set NewSheet = TargetBook.Sheets(1)
    'Fill the date cells
        NewSheet.Range(TST_DP_DATE_CELL).Value = VBA.DateSerial(2027, 1, 4)
        NewSheet.Range(TST_DP_OTHER_DATE_CELL).Value = VBA.DateSerial(2027, 1, 5)
        NewSheet.Range(TST_DP_DATE_CELL).NumberFormat = "yyyy-mm-dd"
        NewSheet.Range(TST_DP_OTHER_DATE_CELL).NumberFormat = "yyyy-mm-dd"

'-------------------------------------------------------------------------------
' RETURN VALUE
'-------------------------------------------------------------------------------
    'Return the new sheet
        Set TST_DP_Peers_AddSheet = NewSheet
    'Release the local reference
        Set NewSheet = Nothing

End Function

Private Function TST_DP_Peers_Ask( _
    ByVal PeerBook As Excel.Workbook, _
    ByVal ActionName As String) As String
'
'-------------------------------------------------------------------------------
'                          ASK A PEER TO DO SOMETHING
'-------------------------------------------------------------------------------
' PURPOSE
'   Runs one action in a peer and returns its answer
'
' WHY THIS EXISTS
'   The peer is another VBA project and can only be called by name
'
' INPUTS
'   PeerBook
'     Workbook of the peer
'
'   ActionName
'     Action of TST_DP_Coexistence_RunPeerAction
'
' RETURNS
'   The answer of the peer
'
' BEHAVIOR
'   Calls TST_DP_PeerCall in the project of that workbook
'
' ERROR POLICY
'   Lets the error of a call that Excel refuses reach the suite. An error inside
'   the peer is part of the answer
'
' DEPENDENCIES
'   Excel.Application.Run
'   M_cDP_Test.TST_DP_PeerCall
'
' NOTES
'   None
'
' Author: Daniele Penza
' Updated: 2027-01-02
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' RETURN VALUE
'-------------------------------------------------------------------------------
    'Call the peer with a qualified name, so that no other project can answer
        TST_DP_Peers_Ask = VBA.CStr(Excel.Application.Run( _
            "'" & VBA.Replace(PeerBook.Name, "'", "''") & "'!" & TST_DP_PEER_ENTRY, _
            ActionName))

End Function

Private Sub TST_DP_Peers_RemoveCopy(ByRef PeerBook As Excel.Workbook)

'
'-------------------------------------------------------------------------------
'                       CLOSE A COPY AND DELETE ITS FILE
'-------------------------------------------------------------------------------
' PURPOSE
'   Closes the workbook of a peer without saving and deletes the file
'
' WHY THIS EXISTS
'   The suite closes copies as part of its checks and must leave none behind
'
' INPUTS
'   PeerBook
'     Workbook of the peer. Nothing on return
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Does nothing without a workbook. Cancels the clock and stops the copy when
'   it still runs, closes the workbook and deletes the file
'
' ERROR POLICY
'   Never raises
'
' DEPENDENCIES
'   TST_DP_Peers_Ask
'
' NOTES
'   A clock that stays registered would make Excel open the file again
'
'   To close a copy without a stop, use TST_DP_Peers_LoseCopy
'
' Author: Daniele Penza
' Updated: 2027-01-02
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME     As String = "M_cDP_TestCoexistence.TST_DP_Peers_RemoveCopy" 'Current procedure name

    Dim PeerPath        As String       'Full name of the copy

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
    'Never let cleanup raise into the suite
        On Error Resume Next
    'Do nothing when the copy was closed before
        If PeerBook Is Nothing Then Exit Sub

'-------------------------------------------------------------------------------
' CLOSE THE COPY
'-------------------------------------------------------------------------------
    'Stop it, whatever state a failed check left
        PeerPath = PeerBook.FullName
        TST_DP_Peers_Ask PeerBook, "TIMERSTOP"
        TST_DP_Peers_Ask PeerBook, "STOP"
        PeerBook.Close SaveChanges:=False
        Set PeerBook = Nothing

'-------------------------------------------------------------------------------
' DELETE THE FILE
'-------------------------------------------------------------------------------
    'Delete the file, which nothing holds open any more
        VBA.Kill PeerPath
    'Clear any suppressed cleanup error
        Err.Clear

End Sub

Private Sub TST_DP_Peers_LoseCopy(ByRef PeerBook As Excel.Workbook)

'
'-------------------------------------------------------------------------------
'                        CLOSE A COPY THAT NEVER STOPPED
'-------------------------------------------------------------------------------
' PURPOSE
'   Closes the workbook of a running peer without DP_Stop
'
' WHY THIS EXISTS
'   A workbook can close without its teardown: events are off, or the hook is
'   missing
'
' INPUTS
'   PeerBook
'     Workbook of the peer. Nothing on return
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Cancels the clock and unloads the form, then closes the workbook with
'   Application events off and deletes the file. The registry entry, the
'   shortcut and whatever else the copy left stay
'
' ERROR POLICY
'   Lets errors reach the suite, except that of a file that cannot be deleted
'
' DEPENDENCIES
'   TST_DP_Peers_Ask
'
' NOTES
'   The clock is cancelled because Excel would otherwise open the file again.
'   That a survivor cannot cancel it is a known limit (#14, D9)
'
' Author: Daniele Penza
' Updated: 2027-01-02
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME     As String = "M_cDP_TestCoexistence.TST_DP_Peers_LoseCopy" 'Current procedure name

    Dim PeerPath        As String       'Full name of the copy

'-------------------------------------------------------------------------------
' CLOSE THE WORKBOOK
'-------------------------------------------------------------------------------
    'Cancel the clock and unload the form
        PeerPath = PeerBook.FullName
        TST_DP_Peers_Ask PeerBook, "TIMERSTOP"
        TST_DP_Peers_Ask PeerBook, "CLOSE"
    'Close the workbook without an event any copy could react to
        Excel.Application.EnableEvents = False
        PeerBook.Close SaveChanges:=False
        Set PeerBook = Nothing
        Excel.Application.EnableEvents = True

'-------------------------------------------------------------------------------
' DELETE THE FILE
'-------------------------------------------------------------------------------
    'Delete the file. One that is still held for a moment is no reason to stop
        On Error Resume Next
        VBA.Kill PeerPath
        Err.Clear
        On Error GoTo 0

End Sub

Private Function TST_DP_Peers_VisibleIconOwners(ByVal TargetSheet As Excel.Worksheet) As String

'
'-------------------------------------------------------------------------------
'                     READ THE OWNERS OF THE VISIBLE ICONS
'-------------------------------------------------------------------------------
' PURPOSE
'   Reads which copies show an icon on a worksheet
'
' WHY THIS EXISTS
'   One comparison then proves both that the right copy shows its icon and that
'   no other does
'
' INPUTS
'   TargetSheet
'     Worksheet to read
'
' RETURNS
'   The owner token of the visible icon. Several tokens are separated by commas,
'   and no icon gives an empty text
'
' BEHAVIOR
'   Reads the marker of every visible shape that has the icon's name
'
' ERROR POLICY
'   Lets errors reach the suite
'
' DEPENDENCIES
'   DP_GRID_ICON_NAME
'
' NOTES
'   A visible shape without a marker is reported as (none)
'
' Author: Daniele Penza
' Updated: 2027-01-02
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME     As String = "M_cDP_TestCoexistence.TST_DP_Peers_VisibleIconOwners" 'Current procedure name

    Const OWNER_TAG     As String = "dp-owner-v1="      'Text in front of the token

    Dim IconShape       As Excel.Shape      'Shape under inspection
    Dim TagPosition     As Long             'Position of the marker in the alternative text
    Dim OwnerText       As String           'Token of one icon
    Dim FoundOwners     As String           'Tokens found so far

'-------------------------------------------------------------------------------
' READ THE ICONS
'-------------------------------------------------------------------------------
    'Read the token of every visible icon
        For Each IconShape In TargetSheet.Shapes
            If VBA.StrComp(IconShape.Name, DP_GRID_ICON_NAME, vbBinaryCompare) = 0 Then
                If IconShape.Visible = msoTrue Then
                    OwnerText = "(none)"
                    TagPosition = VBA.InStr(1, IconShape.AlternativeText, OWNER_TAG, vbBinaryCompare)
                    If TagPosition > 0 Then
                        OwnerText = VBA.Mid$(IconShape.AlternativeText, TagPosition + VBA.Len(OWNER_TAG))
                    End If
                    If VBA.LenB(FoundOwners) > 0 Then FoundOwners = FoundOwners & ","
                    FoundOwners = FoundOwners & OwnerText
                End If
            End If
        Next IconShape

'-------------------------------------------------------------------------------
' RETURN VALUE
'-------------------------------------------------------------------------------
    'Return the tokens
        TST_DP_Peers_VisibleIconOwners = FoundOwners
    'Release the shape reference
        Set IconShape = Nothing

End Function

Private Sub TST_DP_Peers_SelectDateCell(ByVal TargetSheet As Excel.Worksheet)

'
'-------------------------------------------------------------------------------
'                       SELECT A DATE CELL AS A USER DOES
'-------------------------------------------------------------------------------
' PURPOSE
'   Brings a worksheet to the front and moves the selection to its date cell
'
' WHY THIS EXISTS
'   Only a selection that changes raises the event every copy receives
'
' INPUTS
'   TargetSheet
'     Worksheet to select on
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Activates the workbook and the sheet, then selects a blank cell and the date
'   cell
'
' ERROR POLICY
'   Lets errors reach the suite
'
' DEPENDENCIES
'   Excel object model
'
' NOTES
'   Application events must be on
'
' Author: Daniele Penza
' Updated: 2027-01-02
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' SELECT THE CELL
'-------------------------------------------------------------------------------
    'Bring the sheet to the front
        TargetSheet.Parent.Activate
        TargetSheet.Activate
    'Select two cells, so that the second selection always is a change
        TargetSheet.Range(TST_DP_BLANK_CELL).Select
        TargetSheet.Range(TST_DP_DATE_CELL).Select

End Sub

Private Sub TST_DP_Peers_CheckServed( _
    ByVal PlaceName As String, _
    ByVal TargetSheet As Excel.Worksheet, _
    ByVal ServingBook As Excel.Workbook, _
    ByVal OtherBook As Excel.Workbook)
'
'-------------------------------------------------------------------------------
'                         CHECK WHO SERVES A WORKSHEET
'-------------------------------------------------------------------------------
' PURPOSE
'   Checks that one of two running copies serves a worksheet and the other stays
'   out
'
' WHY THIS EXISTS
'   A user must see one icon and one menu entry, and the key must reach the copy
'   that serves the workbook
'
' INPUTS
'   PlaceName
'     Name of the place, which starts every test name
'
'   TargetSheet
'     Worksheet to select on
'
'   ServingBook
'     Workbook of the copy that has to serve it
'
'   OtherBook
'     Workbook of the other running copy
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Selects a date cell and checks the icon and the holder of the shortcut. Then
'   lets both copies handle a double-click and checks which one opens its picker.
'   Last, lets both handle a right-click, in either order, and checks the
'   entries
'
' ERROR POLICY
'   Records assertion failures and continues. Lets other errors reach the suite
'
' DEPENDENCIES
'   TST_DP_Peers_SelectDateCell
'   TST_DP_Peers_VisibleIconOwners
'   TST_DP_Peers_CheckMenu
'
' NOTES
'   Excel calls the copies in an order nobody can choose, so both orders are
'   tried
'
'   The callback of the icon is checked outside the workbook of its copy only.
'   There Excel has to keep the name of the workbook
'
' Author: Daniele Penza
' Updated: 2027-01-04
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME     As String = "M_cDP_TestCoexistence.TST_DP_Peers_CheckServed" 'Current procedure name

    Dim ServingToken    As String       'Token of the copy that has to serve
    Dim CallbackName    As String       'Macro the icon runs

'-------------------------------------------------------------------------------
' CHECK THE SELECTION
'-------------------------------------------------------------------------------
    'Only the serving copy shows its icon
        ServingToken = TST_DP_Peers_Ask(ServingBook, "TOKEN")
        TST_DP_Peers_SelectDateCell TargetSheet
        TST_DP_AssertEqualsString PlaceName & ": the serving copy shows the only icon", _
            ServingToken, TST_DP_Peers_VisibleIconOwners(TargetSheet)
    'The icon runs the macro of that copy
        If VBA.StrComp(TargetSheet.Parent.Name, ServingBook.Name, vbTextCompare) <> 0 Then
            If TST_DP_ShapeExists(TargetSheet, DP_GRID_ICON_NAME) Then
                CallbackName = TargetSheet.Shapes(DP_GRID_ICON_NAME).OnAction
            End If
            TST_DP_AssertTrue PlaceName & ": the icon calls the serving copy", _
                (VBA.InStr(1, CallbackName, ServingBook.Name, vbTextCompare) > 0)
        End If
    'It also holds the shortcut
        TST_DP_AssertEqualsString PlaceName & ": the serving copy holds the shortcut", _
            ServingToken, TST_DP_ReadShortcutHolderForTest()

'-------------------------------------------------------------------------------
' CHECK A DOUBLE-CLICK
'-------------------------------------------------------------------------------
    'The other copy leaves it, without loading its picker
        TST_DP_AssertEqualsString PlaceName & ": the other copy leaves a double-click", _
            TST_DP_PEER_NO, TST_DP_Peers_Ask(OtherBook, "DOUBLECLICK")
        TST_DP_AssertEqualsString PlaceName & ": the other copy loads no picker", _
            TST_DP_PEER_NO, TST_DP_Peers_Ask(OtherBook, "FORMLOADED")
    'The serving copy opens its picker
        TST_DP_AssertEqualsString PlaceName & ": the serving copy answers a double-click", _
            TST_DP_PEER_YES, TST_DP_Peers_Ask(ServingBook, "DOUBLECLICK")
        TST_DP_Peers_Ask ServingBook, "CLOSE"

'-------------------------------------------------------------------------------
' CHECK THE RIGHT-CLICK
'-------------------------------------------------------------------------------
    'The serving copy handles it first
        TST_DP_Peers_Ask ServingBook, "RIGHTCLICK"
        TST_DP_Peers_Ask OtherBook, "RIGHTCLICK"
        TST_DP_Peers_CheckMenu PlaceName & ", serving copy first", ServingBook, OtherBook
    'The other copy handles it first, on menus without an entry
        TST_DP_DeleteMenuEntriesForTest
        TST_DP_Peers_Ask OtherBook, "RIGHTCLICK"
        TST_DP_Peers_Ask ServingBook, "RIGHTCLICK"
        TST_DP_Peers_CheckMenu PlaceName & ", other copy first", ServingBook, OtherBook

End Sub

Private Sub TST_DP_Peers_CheckMenu( _
    ByVal PlaceName As String, _
    ByVal ServingBook As Excel.Workbook, _
    ByVal OtherBook As Excel.Workbook)
'
'-------------------------------------------------------------------------------
'                        CHECK THE ENTRIES OF THE MENUS
'-------------------------------------------------------------------------------
' PURPOSE
'   Checks that the menus of the active window hold the entry of one copy only
'
' WHY THIS EXISTS
'   Two entries, or an entry that calls the wrong copy, are what a user would
'   notice first
'
' INPUTS
'   PlaceName
'     Name of the place, which starts every test name
'
'   ServingBook
'     Workbook of the copy whose entry has to be there
'
'   OtherBook
'     Workbook of the other running copy
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Counts the entries of both copies in the menus of the active window
'
' ERROR POLICY
'   Records assertion failures and continues. Lets other errors reach the suite
'
' DEPENDENCIES
'   TST_DP_Peers_CountEntries
'   TST_DP_CountMenuTokenForTest
'
' NOTES
'   TST_DP_Peers_CountEntries also checks what the entry calls
'
' Author: Daniele Penza
' Updated: 2027-01-02
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' CHECK THE ENTRIES
'-------------------------------------------------------------------------------
    'One entry in each menu, which calls the serving copy
        TST_DP_AssertEqualsLong PlaceName & ": each menu has the serving copy's entry", _
            mTST_DP_MenuCount, TST_DP_Peers_CountEntries(ServingBook)
    'None of the other copy
        TST_DP_AssertEqualsLong PlaceName & ": no menu has the other copy's entry", _
            0, TST_DP_CountMenuTokenForTest(TST_DP_Peers_Ask(OtherBook, "TOKEN"))

End Sub

Private Function TST_DP_Peers_CountEntries(ByVal PeerBook As Excel.Workbook) As Long

'
'-------------------------------------------------------------------------------
'                      COUNT THE ENTRIES THAT CALL A COPY
'-------------------------------------------------------------------------------
' PURPOSE
'   Counts the menu entries of a copy that also call that copy
'
' WHY THIS EXISTS
'   An entry with the right token and the callback of another project would open
'   the wrong picker
'
' INPUTS
'   PeerBook
'     Workbook of the copy
'
' RETURNS
'   The number of entries in the menus of the active window
'
' BEHAVIOR
'   Counts the entries with the token of the copy whose callback names its
'   workbook
'
' ERROR POLICY
'   Lets errors reach the suite
'
' DEPENDENCIES
'   TST_DP_CountMenuTokenForTest
'
' NOTES
'   In the workbook of the copy itself only the macro is compared, because Excel
'   may leave out the name of the active workbook
'
' Author: Daniele Penza
' Updated: 2027-01-02
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME     As String = "M_cDP_TestCoexistence.TST_DP_Peers_CountEntries" 'Current procedure name

    Dim CallbackPart    As String       'Text the callback has to contain

'-------------------------------------------------------------------------------
' CHOOSE WHAT TO COMPARE
'-------------------------------------------------------------------------------
    'Compare the workbook, or the macro in the workbook of the copy itself
        CallbackPart = PeerBook.Name
        If VBA.StrComp(Excel.Application.ActiveWorkbook.Name, _
            PeerBook.Name, vbTextCompare) = 0 Then CallbackPart = "DP_Click"

'-------------------------------------------------------------------------------
' RETURN VALUE
'-------------------------------------------------------------------------------
    'Return the number of entries
        TST_DP_Peers_CountEntries = TST_DP_CountMenuTokenForTest( _
            TST_DP_Peers_Ask(PeerBook, "TOKEN"), CallbackPart)

End Function

Private Sub TST_DP_Peers_CheckSurvivor( _
    ByVal PlaceName As String, _
    ByVal TargetSheet As Excel.Worksheet, _
    ByVal SurvivorBook As Excel.Workbook, _
    ByVal GoneToken As String)
'
'-------------------------------------------------------------------------------
'                          CHECK THE COPY THAT IS LEFT
'-------------------------------------------------------------------------------
' PURPOSE
'   Checks that the copy that is left serves a worksheet after the other one
'   went
'
' WHY THIS EXISTS
'   The survivor must take over with the next selection, whatever the other copy
'   left behind
'
' INPUTS
'   PlaceName
'     Name of the case, which starts every test name
'
'   TargetSheet
'     Worksheet to select on
'
'   SurvivorBook
'     Workbook of the copy that is left
'
'   GoneToken
'     Token of the copy that stopped or closed
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Selects a date cell, then checks the registry, the icon, the shortcut and
'   the menus
'
' ERROR POLICY
'   Records assertion failures and continues. Lets other errors reach the suite
'
' DEPENDENCIES
'   TST_DP_Peers_SelectDateCell
'   TST_DP_Peers_VisibleIconOwners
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
    Const PROC_NAME     As String = "M_cDP_TestCoexistence.TST_DP_Peers_CheckSurvivor" 'Current procedure name

    Dim SurvivorToken   As String       'Token of the copy that is left

'-------------------------------------------------------------------------------
' CHECK THE SELECTION
'-------------------------------------------------------------------------------
    'The next selection is all the survivor needs
        SurvivorToken = TST_DP_Peers_Ask(SurvivorBook, "TOKEN")
        TST_DP_Peers_SelectDateCell TargetSheet
        TST_DP_AssertEqualsLong PlaceName & ": one copy is left in the registry", _
            1, UBound(VBA.Split(TST_DP_ReadRegistryTextForTest(), "/"))
        TST_DP_AssertEqualsString PlaceName & ": the survivor keeps its entry", _
            SurvivorToken, TST_DP_ReadLeaseOwnerForTest()
        TST_DP_AssertEqualsString PlaceName & ": the survivor shows the only icon", _
            SurvivorToken, TST_DP_Peers_VisibleIconOwners(TargetSheet)
        TST_DP_AssertEqualsString PlaceName & ": the survivor holds the shortcut", _
            SurvivorToken, TST_DP_ReadShortcutHolderForTest()

'-------------------------------------------------------------------------------
' CHECK THE RIGHT-CLICK
'-------------------------------------------------------------------------------
    'The survivor removes what the other one left and shows its own entry
        TST_DP_Peers_Ask SurvivorBook, "RIGHTCLICK"
        TST_DP_AssertEqualsLong PlaceName & ": each menu has the survivor's entry", _
            mTST_DP_MenuCount, TST_DP_Peers_CountEntries(SurvivorBook)
        TST_DP_AssertEqualsLong PlaceName & ": no entry of the other copy is left", _
            0, TST_DP_CountMenuTokenForTest(GoneToken)

End Sub

Private Sub TST_DP_Peers_CheckExplicitCall( _
    ByVal PlaceName As String, _
    ByVal TargetSheet As Excel.Worksheet, _
    ByVal ServingBook As Excel.Workbook, _
    ByVal OtherBook As Excel.Workbook)
'
'-------------------------------------------------------------------------------
'                   CHECK A CALL OF THE COPY WITHOUT THE KEY
'-------------------------------------------------------------------------------
' PURPOSE
'   Checks that a macro of the copy that does not hold the shortcut still works
'
' WHY THIS EXISTS
'   The rules decide which copy reacts by itself. A copy that is called has to
'   answer anywhere
'
' INPUTS
'   PlaceName
'     Name of the place, which starts every test name
'
'   TargetSheet
'     Worksheet that receives the date
'
'   ServingBook
'     Workbook of the copy that holds the shortcut there
'
'   OtherBook
'     Workbook of the copy that is called
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Selects a blank cell, calls DP_Today of the other copy and reads the cell
'
' ERROR POLICY
'   Records assertion failures and continues. Lets other errors reach the suite
'
' DEPENDENCIES
'   TST_DP_Peers_Ask
'
' NOTES
'   The cell is cleared before and after
'
' Author: Daniele Penza
' Updated: 2027-01-02
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME     As String = "M_cDP_TestCoexistence.TST_DP_Peers_CheckExplicitCall" 'Current procedure name

    Dim TargetCell      As Excel.Range      'Cell that receives the date
    Dim DateBefore      As Date             'Date before the call, in case midnight passes

'-------------------------------------------------------------------------------
' CALL THE OTHER COPY
'-------------------------------------------------------------------------------
    'Select the cell and let the other copy write into it
        Set TargetCell = TargetSheet.Range(TST_DP_WRITE_CELL)
        TargetSheet.Parent.Activate
        TargetSheet.Activate
        TargetCell.Clear
        TargetCell.Select
        DateBefore = VBA.Date
        TST_DP_AssertEqualsString PlaceName & ": DP_Today runs in the other copy", _
            TST_DP_PEER_OK, TST_DP_Peers_Ask(OtherBook, "TODAY")
    'It wrote the date, and the shortcut stayed where it was
        TST_DP_AssertTrue PlaceName & ": the other copy writes the date", _
            (TargetCell.Value = DateBefore Or TargetCell.Value = VBA.Date)
        TST_DP_AssertEqualsString PlaceName & ": the call leaves the shortcut alone", _
            TST_DP_Peers_Ask(ServingBook, "TOKEN"), TST_DP_ReadShortcutHolderForTest()

'-------------------------------------------------------------------------------
' EXIT PROCEDURE
'-------------------------------------------------------------------------------
    'Leave the cell blank and release it
        TargetCell.Clear
        Set TargetCell = Nothing

End Sub

Private Sub TST_DP_Peers_CheckStopOfOne( _
    ByVal PlaceName As String, _
    ByVal StoppedBook As Excel.Workbook, _
    ByVal SurvivorBook As Excel.Workbook)
'
'-------------------------------------------------------------------------------
'                          CHECK THE STOP OF ONE COPY
'-------------------------------------------------------------------------------
' PURPOSE
'   Stops one of two copies while both have a clock and a form, and checks the
'   other one
'
' WHY THIS EXISTS
'   The clock and the form belong to one project. A stop must cancel and unload
'   its own and nothing else (#14, D9)
'
' INPUTS
'   PlaceName
'     Name of the case, which starts every test name
'
'   StoppedBook
'     Workbook of the copy that stops
'
'   SurvivorBook
'     Workbook of the copy that goes on
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Loads both forms hidden and compares their windows. Starts both clocks,
'   stops one copy and checks both. Then cancels the other clock, which Excel
'   confirms only when its registration is still there
'
' ERROR POLICY
'   Records assertion failures and continues. Lets other errors reach the suite
'
' DEPENDENCIES
'   TST_DP_Peers_Ask
'
' NOTES
'   Excel runs no clock callback while a macro runs, so both registrations stay
'   pending during the checks
'
' Author: Daniele Penza
' Updated: 2027-01-02
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME     As String = "M_cDP_TestCoexistence.TST_DP_Peers_CheckStopOfOne" 'Current procedure name

    Dim StoppedWindow   As String       'Window handle of the form in the copy that stops
    Dim SurvivorWindow  As String       'Window handle of the form in the other copy

'-------------------------------------------------------------------------------
' LOAD BOTH FORMS
'-------------------------------------------------------------------------------
    'Each copy loads its own form
        TST_DP_Peers_Ask StoppedBook, "PRELOAD"
        TST_DP_AssertEqualsString PlaceName & ": its form loads", _
            TST_DP_PEER_YES, TST_DP_Peers_Ask(StoppedBook, "FORMLOADED")
        TST_DP_AssertEqualsString PlaceName & ": the survivor's form is not loaded by that", _
            TST_DP_PEER_NO, TST_DP_Peers_Ask(SurvivorBook, "FORMLOADED")
        TST_DP_Peers_Ask SurvivorBook, "PRELOAD"
        TST_DP_AssertEqualsString PlaceName & ": the survivor's form loads", _
            TST_DP_PEER_YES, TST_DP_Peers_Ask(SurvivorBook, "FORMLOADED")
    'Both forms have the same caption, and each copy finds its own window
        StoppedWindow = TST_DP_Peers_Ask(StoppedBook, "WINDOW")
        SurvivorWindow = TST_DP_Peers_Ask(SurvivorBook, "WINDOW")
        TST_DP_AssertTrue PlaceName & ": each copy finds the window of its form", _
            (VBA.Val(StoppedWindow) <> 0 And VBA.Val(SurvivorWindow) <> 0)
        TST_DP_AssertTrue PlaceName & ": the two windows are different", _
            (VBA.StrComp(StoppedWindow, SurvivorWindow, vbBinaryCompare) <> 0)

'-------------------------------------------------------------------------------
' START BOTH CLOCKS
'-------------------------------------------------------------------------------
    'Each registration names the workbook of its own copy
        TST_DP_AssertTrue PlaceName & ": the survivor's clock calls the survivor", _
            (VBA.InStr(1, TST_DP_Peers_Ask(SurvivorBook, "TIMERSTART"), _
            SurvivorBook.Name, vbTextCompare) > 0)
        TST_DP_AssertTrue PlaceName & ": the other clock calls the other copy", _
            (VBA.InStr(1, TST_DP_Peers_Ask(StoppedBook, "TIMERSTART"), _
            StoppedBook.Name, vbTextCompare) > 0)

'-------------------------------------------------------------------------------
' STOP ONE COPY
'-------------------------------------------------------------------------------
    'It cancels its clock and unloads its form
        TST_DP_AssertEqualsString PlaceName & ": the copy stops", _
            TST_DP_PEER_OK, TST_DP_Peers_Ask(StoppedBook, "STOP")
        TST_DP_AssertEqualsString PlaceName & ": its clock stops", _
            TST_DP_PEER_NO, TST_DP_Peers_Ask(StoppedBook, "TIMERRUNNING")
        TST_DP_AssertEqualsString PlaceName & ": its form is unloaded", _
            TST_DP_PEER_NO, TST_DP_Peers_Ask(StoppedBook, "FORMLOADED")

'-------------------------------------------------------------------------------
' CHECK THE OTHER COPY
'-------------------------------------------------------------------------------
    'Its form stays, and its registration can still be cancelled
        TST_DP_AssertEqualsString PlaceName & ": the survivor's form stays loaded", _
            TST_DP_PEER_YES, TST_DP_Peers_Ask(SurvivorBook, "FORMLOADED")
        TST_DP_AssertEqualsString PlaceName & ": the survivor's clock runs on", _
            TST_DP_PEER_YES, TST_DP_Peers_Ask(SurvivorBook, "TIMERRUNNING")
        TST_DP_AssertEqualsString PlaceName & ": the survivor's registration is intact", _
            TST_DP_PEER_OK, TST_DP_Peers_Ask(SurvivorBook, "TIMERSTOP")
        TST_DP_Peers_Ask SurvivorBook, "CLOSE"
        TST_DP_AssertEqualsString PlaceName & ": the survivor's form closes", _
            TST_DP_PEER_NO, TST_DP_Peers_Ask(SurvivorBook, "FORMLOADED")

End Sub

Private Sub TST_DP_Peers_CheckRepair( _
    ByVal PlaceName As String, _
    ByVal TargetSheet As Excel.Worksheet, _
    ByVal ServingBook As Excel.Workbook, _
    ByVal RepairedBook As Excel.Workbook)
'
'-------------------------------------------------------------------------------
'                         CHECK THE REPAIR OF ONE COPY
'-------------------------------------------------------------------------------
' PURPOSE
'   Repairs the copy that does not serve a worksheet and checks the one that
'   does
'
' WHY THIS EXISTS
'   DP_RepairRuntime rebuilds the copy that is called and must not touch another
'   one that runs
'
' INPUTS
'   PlaceName
'     Name of the case, which starts every test name
'
'   TargetSheet
'     Worksheet to select on
'
'   ServingBook
'     Workbook of the copy that serves the worksheet
'
'   RepairedBook
'     Workbook of the copy that is repaired
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Lets the serving copy show its icon and its entry, repairs the other one and
'   checks, without a new selection, that everything is still there
'
' ERROR POLICY
'   Records assertion failures and continues. Lets other errors reach the suite
'
' DEPENDENCIES
'   TST_DP_Peers_SelectDateCell
'   TST_DP_Peers_VisibleIconOwners
'   TST_DP_Peers_CheckMenu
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
    Const PROC_NAME     As String = "M_cDP_TestCoexistence.TST_DP_Peers_CheckRepair" 'Current procedure name

    Dim ServingToken    As String       'Token of the serving copy
    Dim RepairedToken   As String       'Token of the repaired copy

'-------------------------------------------------------------------------------
' REPAIR ONE COPY
'-------------------------------------------------------------------------------
    'Show what the serving copy has, then repair the other one
        ServingToken = TST_DP_Peers_Ask(ServingBook, "TOKEN")
        RepairedToken = TST_DP_Peers_Ask(RepairedBook, "TOKEN")
        TST_DP_Peers_SelectDateCell TargetSheet
        TST_DP_Peers_Ask ServingBook, "RIGHTCLICK"
        TST_DP_AssertEqualsString PlaceName & ": the repair succeeds", _
            TST_DP_PEER_OK, TST_DP_Peers_Ask(RepairedBook, "REPAIR")

'-------------------------------------------------------------------------------
' CHECK THE OTHER COPY
'-------------------------------------------------------------------------------
    'Its icon, its shortcut and its entry are still there
        TST_DP_AssertEqualsString PlaceName & ": the serving copy keeps its icon", _
            ServingToken, TST_DP_Peers_VisibleIconOwners(TargetSheet)
        TST_DP_AssertEqualsString PlaceName & ": the serving copy keeps the shortcut", _
            ServingToken, TST_DP_ReadShortcutHolderForTest()
        TST_DP_Peers_CheckMenu PlaceName, ServingBook, RepairedBook
    'Both copies are still registered, each with the token it had
        TST_DP_AssertEqualsLong PlaceName & ": both copies stay registered", _
            2, UBound(VBA.Split(TST_DP_ReadRegistryTextForTest(), "/"))
        TST_DP_AssertEqualsString PlaceName & ": the serving copy keeps its token", _
            ServingToken, TST_DP_Peers_Ask(ServingBook, "TOKEN")
        TST_DP_AssertEqualsString PlaceName & ": the repaired copy keeps its token", _
            RepairedToken, TST_DP_Peers_Ask(RepairedBook, "TOKEN")

End Sub

Private Sub TST_DP_Peers_MeasureSelections( _
    ByVal CaseName As String, _
    ByVal TargetSheet As Excel.Worksheet)
'
'-------------------------------------------------------------------------------
'                        MEASURE THE TIME OF A SELECTION
'-------------------------------------------------------------------------------
' PURPOSE
'   Measures how long one selection takes and writes the averages into the
'   results
'
' WHY THIS EXISTS
'   Every running copy handles every selection, so a second copy must not make
'   the grid slow (#14, D6)
'
' INPUTS
'   CaseName
'     Name of the case, which starts both test names
'
'   TargetSheet
'     Worksheet to select on
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Measures two date cells, where the icon follows the selection, and then two
'   blank cells
'
' ERROR POLICY
'   Lets errors reach the suite
'
' DEPENDENCIES
'   TST_DP_Peers_AverageSelection
'   TST_DP_Peers_RecordAverage
'
' NOTES
'   Without a copy the time is that of Excel and of its other add-ins
'
' Author: Daniele Penza
' Updated: 2027-01-02
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' MEASURE
'-------------------------------------------------------------------------------
    'Bring the sheet to the front
        TargetSheet.Parent.Activate
        TargetSheet.Activate
    'Move between the date cells, then between the blank cells
        TST_DP_Peers_RecordAverage CaseName & ": time to select date cells", _
            TST_DP_Peers_AverageSelection(TargetSheet, TST_DP_DATE_CELL, TST_DP_OTHER_DATE_CELL)
        TST_DP_Peers_RecordAverage CaseName & ": time to select blank cells", _
            TST_DP_Peers_AverageSelection(TargetSheet, TST_DP_BLANK_CELL, TST_DP_OTHER_BLANK_CELL)

End Sub

Private Function TST_DP_Peers_AverageSelection( _
    ByVal TargetSheet As Excel.Worksheet, _
    ByVal FirstCell As String, _
    ByVal SecondCell As String) As Double
'
'-------------------------------------------------------------------------------
'                        TIME THE SELECTION OF TWO CELLS
'-------------------------------------------------------------------------------
' PURPOSE
'   Moves the selection to and fro between two cells and returns the average
'   time
'
' WHY THIS EXISTS
'   One selection is too short for the clock, so many are timed together
'
' INPUTS
'   TargetSheet
'     Active worksheet
'
'   FirstCell
'     Address of the first cell
'
'   SecondCell
'     Address of the second cell
'
' RETURNS
'   The average time of one selection in milliseconds
'
' BEHAVIOR
'   Selects the two cells in turn, so that every selection is a change, and
'   divides the time by the count
'
' ERROR POLICY
'   Lets errors reach the suite
'
' DEPENDENCIES
'   VBA.Timer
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
    Const PROC_NAME     As String = "M_cDP_TestCoexistence.TST_DP_Peers_AverageSelection" 'Current procedure name

    Const DAY_SECONDS   As Double = 86400#      'Seconds in a day

    Dim PairIndex       As Long         'Pair of selections in progress
    Dim ElapsedTime     As Double       'Seconds the selections took

'-------------------------------------------------------------------------------
' TIME THE SELECTIONS
'-------------------------------------------------------------------------------
    'Start on the second cell, so that the first selection is a change
        TargetSheet.Range(SecondCell).Select
        ElapsedTime = VBA.Timer
        For PairIndex = 1 To TST_DP_SELECTION_PAIRS
            TargetSheet.Range(FirstCell).Select
            TargetSheet.Range(SecondCell).Select
        Next PairIndex
        ElapsedTime = VBA.Timer - ElapsedTime
    'The clock starts from zero at midnight
        If ElapsedTime < 0 Then ElapsedTime = ElapsedTime + DAY_SECONDS

'-------------------------------------------------------------------------------
' RETURN VALUE
'-------------------------------------------------------------------------------
    'Return the average in milliseconds
        TST_DP_Peers_AverageSelection = ElapsedTime * 1000# / (2 * TST_DP_SELECTION_PAIRS)

End Function

Private Sub TST_DP_Peers_RecordAverage( _
    ByVal TestName As String, _
    ByVal AverageTime As Double)
'
'-------------------------------------------------------------------------------
'                            RECORD ONE MEASUREMENT
'-------------------------------------------------------------------------------
' PURPOSE
'   Writes an average time into the details of a result row
'
' WHY THIS EXISTS
'   A passed assertion shows no number, and the number is what the measurement
'   is for
'
' INPUTS
'   TestName
'     Name of the result row
'
'   AverageTime
'     Average time of one selection in milliseconds
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Records a pass, or a failure when the average is over TST_DP_SELECTION_LIMIT
'
' ERROR POLICY
'   None
'
' DEPENDENCIES
'   TST_DP_RecordPass
'   TST_DP_RecordFail
'
' NOTES
'   The limit only catches a delay that a user would notice at every selection
'
' Author: Daniele Penza
' Updated: 2027-01-02
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME     As String = "M_cDP_TestCoexistence.TST_DP_Peers_RecordAverage" 'Current procedure name

    Dim ResultText      As String       'Details of the result row

'-------------------------------------------------------------------------------
' RECORD THE RESULT
'-------------------------------------------------------------------------------
    'Name the number and how it was measured
        ResultText = "Average=" & VBA.Format$(AverageTime, "0.0") & " ms over " & _
            VBA.CStr(2 * TST_DP_SELECTION_PAIRS) & " selections"
    'Compare it with the limit
        If AverageTime <= TST_DP_SELECTION_LIMIT Then
            TST_DP_RecordPass TestName, ResultText
        Else
            TST_DP_RecordFail TestName, ResultText
        End If

End Sub

Private Sub TST_DP_Peers_CheckTwoWorkbooks( _
    ByVal PlainSheet As Excel.Worksheet, _
    ByRef FirstBook As Excel.Workbook, _
    ByVal SecondBook As Excel.Workbook)
'
'-------------------------------------------------------------------------------
'                        CHECK TWO WORKBOOKS WITH A COPY
'-------------------------------------------------------------------------------
' PURPOSE
'   Runs two workbooks that each contain the DatePicker, then stops one and
'   loses the other
'
' WHY THIS EXISTS
'   This is the first of the two sessions #14 asks for
'
' INPUTS
'   PlainSheet
'     Worksheet of a workbook without a copy, whose first worksheet holds the
'     shape of another tool
'
'   FirstBook
'     Workbook of the copy that starts first. Nothing on return
'
'   SecondBook
'     Workbook of the copy that starts second. It still runs on return
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Checks which copy serves each workbook, stops the second one and starts it
'   again, then closes the first one without a stop while it shows its icon
'
' ERROR POLICY
'   Records assertion failures and continues. Lets other errors reach the suite
'
' DEPENDENCIES
'   TST_DP_Peers_CheckServed
'   TST_DP_Peers_CheckExplicitCall
'   TST_DP_Peers_CheckStopOfOne
'   TST_DP_Peers_CheckSurvivor
'   TST_DP_Peers_LoseCopy
'
' NOTES
'   Without an add-in the copy that started first serves the other workbooks
'
'   What the closed copy leaves on the sheet depends on whether Excel still runs
'   its teardown code, so that is written down and not asserted
'
' Author: Daniele Penza
' Updated: 2027-01-02
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME     As String = "M_cDP_TestCoexistence.TST_DP_Peers_CheckTwoWorkbooks" 'Current procedure name

    Dim FirstToken      As String           'Token of the first copy
    Dim SecondToken     As String           'Token of the second copy
    Dim FirstSheet      As Excel.Worksheet  'Sheet in the workbook of the first copy
    Dim SecondSheet     As Excel.Worksheet  'Sheet in the workbook of the second copy
    Dim ForeignSheet    As Excel.Worksheet  'Sheet with the shape of another tool

'-------------------------------------------------------------------------------
' START BOTH COPIES
'-------------------------------------------------------------------------------
    'Start them in turn, and measure with one and with two
        Set FirstSheet = FirstBook.Worksheets(1)
        Set SecondSheet = SecondBook.Worksheets(1)
        PlainSheet.Parent.Activate
        TST_DP_AssertEqualsString "Two workbooks: the first copy starts", _
            TST_DP_PEER_OK, TST_DP_Peers_Ask(FirstBook, "START")
        TST_DP_Peers_MeasureSelections "One copy", PlainSheet
        TST_DP_AssertEqualsString "Two workbooks: the second copy starts beside it", _
            TST_DP_PEER_OK, TST_DP_Peers_Ask(SecondBook, "START")
        TST_DP_Peers_MeasureSelections "Two copies", PlainSheet
    'Each one has an entry and a token of its own
        FirstToken = TST_DP_Peers_Ask(FirstBook, "TOKEN")
        SecondToken = TST_DP_Peers_Ask(SecondBook, "TOKEN")
        TST_DP_AssertEqualsLong "Two workbooks: both copies are registered", _
            2, UBound(VBA.Split(TST_DP_ReadRegistryTextForTest(), "/"))
        TST_DP_AssertTrue "Two workbooks: each copy has a token", _
            (VBA.LenB(FirstToken) > 0 And VBA.LenB(SecondToken) > 0)
        TST_DP_AssertTrue "Two workbooks: the two tokens are different", _
            (VBA.StrComp(FirstToken, SecondToken, vbBinaryCompare) <> 0)

'-------------------------------------------------------------------------------
' CHECK WHO SERVES
'-------------------------------------------------------------------------------
    'Each copy serves its own workbook, and the first one all others
        TST_DP_Peers_CheckServed "Plain workbook", PlainSheet, FirstBook, SecondBook
        TST_DP_Peers_CheckServed "First copy's workbook", FirstSheet, FirstBook, SecondBook
        TST_DP_Peers_CheckServed "Second copy's workbook", SecondSheet, SecondBook, FirstBook
    'Neither one takes a sheet whose shape only has the name of the icon
        Set ForeignSheet = PlainSheet.Parent.Worksheets(1)
        TST_DP_Peers_SelectDateCell ForeignSheet
        TST_DP_AssertEqualsString "Two workbooks: no icon beside an unrelated shape", _
            "(none)", TST_DP_Peers_VisibleIconOwners(ForeignSheet)
    'The copy without the shortcut works when it is called
        TST_DP_Peers_CheckExplicitCall "Plain workbook", PlainSheet, FirstBook, SecondBook
    'The token does not change while the copy runs
        TST_DP_AssertEqualsString "Two workbooks: the first copy keeps its token", _
            FirstToken, TST_DP_Peers_Ask(FirstBook, "TOKEN")

'-------------------------------------------------------------------------------
' STOP THE SECOND COPY
'-------------------------------------------------------------------------------
    'The first one goes on, also in the workbook of the copy that stopped
        TST_DP_Peers_CheckStopOfOne "Second copy stops", SecondBook, FirstBook
        TST_DP_Peers_CheckSurvivor "Second copy stopped", PlainSheet, FirstBook, SecondToken
        TST_DP_Peers_CheckSurvivor "Workbook of the stopped copy", SecondSheet, FirstBook, SecondToken

'-------------------------------------------------------------------------------
' LOSE THE FIRST COPY
'-------------------------------------------------------------------------------
    'Both run again, and the first one shows everything it has
        PlainSheet.Parent.Activate
        TST_DP_AssertEqualsString "Two workbooks: the second copy starts again", _
            TST_DP_PEER_OK, TST_DP_Peers_Ask(SecondBook, "START")
        TST_DP_Peers_CheckServed "After the restart", PlainSheet, FirstBook, SecondBook
    'Its workbook closes without a stop, and the next selection repairs it all
        Set FirstSheet = Nothing
        TST_DP_Peers_LoseCopy FirstBook
        TST_DP_AssertEqualsLong "First copy closed without a stop: its entry is left behind", _
            2, UBound(VBA.Split(TST_DP_ReadRegistryTextForTest(), "/"))
        TST_DP_RecordInfo gTST_DP_CurrentSuite, "Left behind by the closed copy", _
            "Shortcut=" & (TST_DP_ReadShortcutHolderForTest() = FirstToken) & _
            "; Icon=" & (TST_DP_Peers_VisibleIconOwners(PlainSheet) = FirstToken)
        TST_DP_Peers_CheckSurvivor "First copy closed without a stop", _
            PlainSheet, SecondBook, FirstToken

'-------------------------------------------------------------------------------
' EXIT PROCEDURE
'-------------------------------------------------------------------------------
    'Release the sheets
        Set FirstSheet = Nothing
        Set SecondSheet = Nothing
        Set ForeignSheet = Nothing

End Sub

Private Sub TST_DP_Peers_CheckAddinAndWorkbook( _
    ByVal PlainSheet As Excel.Worksheet, _
    ByVal AddinBook As Excel.Workbook, _
    ByRef WorkbookCopy As Excel.Workbook)
'
'-------------------------------------------------------------------------------
'                  CHECK AN ADD-IN AND A WORKBOOK WITH A COPY
'-------------------------------------------------------------------------------
' PURPOSE
'   Runs the DatePicker as an add-in beside a workbook that contains it, then
'   ends either one
'
' WHY THIS EXISTS
'   This is the second of the two sessions #14 asks for
'
' INPUTS
'   PlainSheet
'     Worksheet of a workbook without a copy
'
'   AddinBook
'     Workbook of the copy that runs as an add-in. It is stopped on return
'
'   WorkbookCopy
'     Workbook of the other copy, which already runs. Nothing on return
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Checks which copy serves each workbook and repairs each one beside the
'   other. Stops the add-in and starts it again, then closes the workbook as a
'   user does. Last, stops the add-in too and checks that nothing is left
'
' ERROR POLICY
'   Records assertion failures and continues. Lets other errors reach the suite
'
' DEPENDENCIES
'   TST_DP_Peers_CheckServed
'   TST_DP_Peers_CheckRepair
'   TST_DP_Peers_CheckExplicitCall
'   TST_DP_Peers_CheckStopOfOne
'   TST_DP_Peers_CheckSurvivor
'
' NOTES
'   The add-in starts second and still serves the workbooks without a copy
'
' Author: Daniele Penza
' Updated: 2027-01-02
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME     As String = "M_cDP_TestCoexistence.TST_DP_Peers_CheckAddinAndWorkbook" 'Current procedure name

    Dim AddinToken      As String           'Token of the add-in
    Dim WorkbookToken   As String           'Token of the copy in the workbook
    Dim CopySheet       As Excel.Worksheet  'Sheet in the workbook of that copy
    Dim OpenCount       As Long             'Open workbooks before the close

'-------------------------------------------------------------------------------
' START THE ADD-IN
'-------------------------------------------------------------------------------
    'It starts beside the copy that runs, and registers as an add-in
        Set CopySheet = WorkbookCopy.Worksheets(1)
        PlainSheet.Parent.Activate
        TST_DP_AssertEqualsString "Add-in: it starts beside a workbook copy", _
            TST_DP_PEER_OK, TST_DP_Peers_Ask(AddinBook, "START")
        AddinToken = TST_DP_Peers_Ask(AddinBook, "TOKEN")
        WorkbookToken = TST_DP_Peers_Ask(WorkbookCopy, "TOKEN")
        TST_DP_AssertTrue "Add-in: it registers as an add-in", _
            (VBA.InStr(1, TST_DP_ReadRegistryTextForTest(), _
            "/" & AddinToken & "|addin|", vbBinaryCompare) > 0)

'-------------------------------------------------------------------------------
' CHECK WHO SERVES
'-------------------------------------------------------------------------------
    'The copy serves its own workbook, and the add-in all others
        TST_DP_Peers_CheckServed "Plain workbook beside an add-in", _
            PlainSheet, AddinBook, WorkbookCopy
        TST_DP_Peers_CheckServed "Workbook copy beside an add-in", _
            CopySheet, WorkbookCopy, AddinBook
        TST_DP_Peers_CheckExplicitCall "Workbook copy beside an add-in", _
            CopySheet, WorkbookCopy, AddinBook

'-------------------------------------------------------------------------------
' REPAIR EITHER COPY
'-------------------------------------------------------------------------------
    'The one that serves the sheet in front keeps what it shows
        TST_DP_Peers_CheckRepair "Repair of the add-in", CopySheet, WorkbookCopy, AddinBook
        TST_DP_Peers_CheckRepair "Repair of the workbook copy", PlainSheet, AddinBook, WorkbookCopy

'-------------------------------------------------------------------------------
' STOP THE ADD-IN
'-------------------------------------------------------------------------------
    'The copy in the workbook goes on and takes the other workbooks over
        TST_DP_Peers_CheckStopOfOne "Add-in stops", AddinBook, WorkbookCopy
        TST_DP_Peers_CheckSurvivor "Add-in stopped", PlainSheet, WorkbookCopy, AddinToken

'-------------------------------------------------------------------------------
' CLOSE THE WORKBOOK COPY
'-------------------------------------------------------------------------------
    'Both run again, and each shows its icon in turn
        PlainSheet.Parent.Activate
        TST_DP_AssertEqualsString "Add-in: it starts again", _
            TST_DP_PEER_OK, TST_DP_Peers_Ask(AddinBook, "START")
        TST_DP_Peers_CheckServed "After the add-in's restart", PlainSheet, AddinBook, WorkbookCopy
        TST_DP_Peers_SelectDateCell CopySheet
    'Close it with events on, after the stop its own close event would run
        Set CopySheet = Nothing
        TST_DP_AssertEqualsString "Add-in: the workbook copy stops at its close", _
            TST_DP_PEER_OK, TST_DP_Peers_Ask(WorkbookCopy, "STOP")
        OpenCount = Excel.Application.Workbooks.Count
        TST_DP_Peers_RemoveCopy WorkbookCopy
        TST_DP_AssertEqualsLong "Add-in: the workbook copy closes", _
            OpenCount - 1, Excel.Application.Workbooks.Count
        TST_DP_Peers_CheckSurvivor "Workbook copy closed", PlainSheet, AddinBook, WorkbookToken

'-------------------------------------------------------------------------------
' STOP THE LAST COPY
'-------------------------------------------------------------------------------
    'Nothing of either copy stays behind
        AddinToken = TST_DP_Peers_Ask(AddinBook, "TOKEN")
        TST_DP_AssertEqualsString "Last copy: it stops", _
            TST_DP_PEER_OK, TST_DP_Peers_Ask(AddinBook, "STOP")
        TST_DP_AssertEqualsString "Last copy: no copy is registered", _
            VBA.vbNullString, TST_DP_ReadLeaseOwnerForTest()
        TST_DP_AssertEqualsLong "Last copy: no icon is left", _
            0, PlainSheet.Shapes.Count
        TST_DP_AssertEqualsLong "Last copy: no menu entry is left", _
            0, TST_DP_CountMenuTokenForTest(AddinToken)

End Sub
