Attribute VB_Name = "M_cDP_TestModalPick"

Option Explicit
Option Private Module

'
'-------------------------------------------------------------------------------
' MODULE: M_cDP_TestModalPick
'-------------------------------------------------------------------------------
' PURPOSE
'   Holds the ModalPick suite, which opens the modal picker of DP_TryPickDate
'   and answers it without a user
'
' WHY THIS EXISTS
'   Code that shows a modal form waits until the form closes. A test can act on
'   the form only from a macro that the form itself runs (#328)
'
' INPUTS
'   None at module level
'
' RETURNS
'   Nothing at module level
'
' BEHAVIOR
'   Each check names one action and calls DP_TryPickDate. The form runs the probe
'   of this module once it is on screen, and the probe carries the action out
'
' ERROR POLICY
'   A suite records assertion failures and continues. An error that escapes a
'   suite is recorded by TST_DP_RunSuiteSafe, and the run goes on with the next
'   suite
'
' DEPENDENCIES
'   M_cDP_Test
'     TST_DP_ModalProbe and TST_DP_ModalCall, which Excel calls by name
'   M_cDP_TestSupport
'   M_DatePicker
'   M_DP_DateGrid
'   M_DP_FormBridge
'   M_DP_ModalPick
'   M_DP_Picker
'   M_DP_Settings
'   M_DP_Timer
'   M_DP_Window
'   UF_DatePicker
'   Excel object model
'
' NOTES
'   Option Private Module keeps these procedures out of the Alt+F8 macro list and
'   out of other VBA projects. A procedure is Public only where another harness
'   module calls it
'
'   Run the suite on its own with TST_DP_RunSuites of M_cDP_Test
'
'   Real clicks and key presses are not simulated. The checks run the actions
'   that the clicks and the keys run
'
' UPDATED
'   2027-01-03
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' PRIVATE CONSTANTS
'-------------------------------------------------------------------------------
    Private Const TST_DP_CELL               As String = "B60"           'Cell that must keep its value
    Private Const TST_DP_HALF_SECOND        As Double = 1# / 172800#    'Accepted difference between two times

'-------------------------------------------------------------------------------
' PRIVATE STATE
'-------------------------------------------------------------------------------
    Private mTST_DP_ActionName              As String               'Action the probe carries out
    Private mTST_DP_OpenDate                As Date                 'Date the calendar is expected to open on
    Private mTST_DP_DayToPick               As Date                 'Day the probe clicks

    Private mTST_DP_ProbeRan                As Boolean              'True when the form ran the probe
    Private mTST_DP_ProbeError              As String               'Error inside the probe, empty when none
    Private mTST_DP_VisiblePickers          As Long                 'Visible pickers while the modal one was open
    Private mTST_DP_SettingsShown           As Boolean              'True when a settings icon was visible
    Private mTST_DP_NestedAnswer            As Boolean              'Answer of a call made inside the open one

    Private mTST_DP_FormCallArmed           As Boolean              'True until the calling form made its call
    Private mTST_DP_FormCallAnswer          As Boolean              'Answer the calling form received
    Private mTST_DP_FormCallDate            As Date                 'Date the calling form received
    Private mTST_DP_FormCallError           As String               'Error of that call, empty when none


Public Sub TST_DP_RunSuite_ModalPick()

'
'-------------------------------------------------------------------------------
'                               MODAL PICK SUITE
'-------------------------------------------------------------------------------
' PURPOSE
'   Checks that DP_TryPickDate returns the choice of the user and leaves
'   everything else as it was
'
' WHY THIS EXISTS
'   The picker was written for one modeless form that writes to cells. A second,
'   modal instance must not write, must not start anything and must not disturb
'   a picker that is open (#328)
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Stops the runtime and checks the choices, the ways to leave without a choice
'   and the time. Compares the cells, the selection, the list of running copies,
'   the menus and the clock before and after. Then starts the runtime and
'   repeats a pick next to an open picker, and at last from a modal form of
'   another workbook
'
' ERROR POLICY
'   Records suite-level failures and continues. On every path closes the pickers
'   and restores the settings, the Application state and the runtime manager
'
' DEPENDENCIES
'   TST_DP_Modal_CheckChoices
'   TST_DP_Modal_CheckNoChoice
'   TST_DP_Modal_CheckTime
'   TST_DP_Modal_CheckOpenPicker
'   TST_DP_Modal_CheckCallingForm
'
' NOTES
'   If the modal form ever stays on screen, press Esc: the suite records the
'   failure and stops at once
'
' Author: Daniele Penza
' Updated: 2027-01-03
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME         As String = "M_cDP_TestModalPick.TST_DP_RunSuite_ModalPick" 'Current procedure name

    Dim SavedEvents         As Boolean          'EnableEvents on entry
    Dim SavedScreen         As Boolean          'ScreenUpdating on entry
    Dim SavedClockMode      As DP_ClockMode     'Clock mode on entry
    Dim SavedCloseAfter     As Boolean          'Close-after-selection setting on entry
    Dim SavedHoliday        As String           'Holiday callback on entry
    Dim SavedUseWinAPI      As Boolean          'Window styling setting on entry
    Dim MarkedCell          As Excel.Range      'Selected cell that must keep its value
    Dim ListBefore          As String           'List of running copies before the picks
    Dim MenusBefore         As Long             'Right-click entries before the picks
    Dim CellsBefore         As Double           'Filled cells before the picks
    Dim CallsBefore         As Long             'Timer calls before the picks
    Dim ErrorNumber         As Long             'Captured error number
    Dim ErrorDescription    As String           'Captured error description

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
    'Remember the state to restore
        SavedEvents = Excel.Application.EnableEvents
        SavedScreen = Excel.Application.ScreenUpdating
        SavedClockMode = gDP_ClockMode
        SavedCloseAfter = gDP_CloseAfterSelection
        SavedHoliday = gDP_HolidayCallbackName
        SavedUseWinAPI = gDP_UseWinAPI
    'Route failures to the suite handler and name the suite
        On Error GoTo SuiteFail
        gTST_DP_CurrentSuite = "ModalPick"

'-------------------------------------------------------------------------------
' SET UP WITHOUT A RUNTIME
'-------------------------------------------------------------------------------
    'Stop this copy; DP_TryPickDate has to work without DP_Start
        DP_Stop
        M_Settings_EnsureLoaded
        gDP_ClockMode = DP_ClockMode_Live
        gDP_HolidayCallbackName = VBA.vbNullString
        Excel.Application.ScreenUpdating = True
    'Select a cell with a date, which no pick may change
        TST_DP_ActivateWorksheetForTest gTST_DP_ScratchSheet
        Set MarkedCell = gTST_DP_ScratchSheet.Range(TST_DP_CELL)
        MarkedCell.Value = VBA.DateSerial(2027, 3, 10)
        MarkedCell.Select
    'Take the picture the picks must leave unchanged
        ListBefore = TST_DP_ReadRegistryTextForTest()
        MenusBefore = TST_DP_ContextMenuControlCount()
        CellsBefore = Excel.Application.WorksheetFunction.CountA(gTST_DP_ScratchSheet.Cells)
        CallsBefore = TST_DP_Modal_TimerCalls()

'-------------------------------------------------------------------------------
' CHECK THE PICKS
'-------------------------------------------------------------------------------
    'Choose, leave without a choice, and ask for the time
        TST_DP_Modal_CheckChoices
        TST_DP_Modal_CheckNoChoice
        TST_DP_Modal_CheckTime

'-------------------------------------------------------------------------------
' CHECK WHAT STAYED
'-------------------------------------------------------------------------------
    'No cell was written and the selection did not move
        TST_DP_AssertDateEquals "The selected cell keeps its value", _
            VBA.DateSerial(2027, 3, 10), MarkedCell.Value
        TST_DP_AssertTrue "No cell of the sheet was filled", _
            (Excel.Application.WorksheetFunction.CountA(gTST_DP_ScratchSheet.Cells) = CellsBefore)
        TST_DP_AssertEqualsString "The selection stays", _
            MarkedCell.Address, Excel.Application.ActiveCell.Address
    'Nothing was started or registered
        TST_DP_AssertTrue "No runtime manager was created", (gDP_Manager Is Nothing)
        TST_DP_AssertEqualsString "The list of running copies is unchanged", _
            ListBefore, TST_DP_ReadRegistryTextForTest()
        TST_DP_AssertEqualsLong "The right-click entries are unchanged", _
            MenusBefore, TST_DP_ContextMenuControlCount()
        TST_DP_AssertEqualsLong "No timer call was made", _
            CallsBefore, TST_DP_Modal_TimerCalls()
        TST_DP_AssertFalse "No picker form stays loaded", TST_DP_IsPickerFormLoadedForTest()

'-------------------------------------------------------------------------------
' CHECK WITH A RUNTIME
'-------------------------------------------------------------------------------
    'Repeat next to an open picker, then from a modal form
        DP_Start
        gDP_ClockMode = DP_ClockMode_Live
        TST_DP_Modal_CheckOpenPicker MarkedCell
        TST_DP_Modal_CheckCallingForm

'-------------------------------------------------------------------------------
' EXIT PROCEDURE
'-------------------------------------------------------------------------------
SuiteExit:
    'Never let restoration raise back into the suite handler
        On Error Resume Next
    'Close every picker and stop the runtime
        mTST_DP_FormCallArmed = False
        M_ModalPick_Test_SetProbe VBA.vbNullString
        M_Window_Test_SetFaultInjection 0, 0
        DP_Close
        DP_Stop
    'Clear the marked cell
        If Not MarkedCell Is Nothing Then MarkedCell.Clear
        Set MarkedCell = Nothing
    'Restore the settings and the Application state
        gDP_ClockMode = SavedClockMode
        gDP_CloseAfterSelection = SavedCloseAfter
        gDP_HolidayCallbackName = SavedHoliday
        gDP_UseWinAPI = SavedUseWinAPI
        Excel.Application.ScreenUpdating = SavedScreen
        Excel.Application.EnableEvents = SavedEvents
    'Recreate the manager so later suites have working infrastructure
        M_Picker_EnsureManager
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
        TST_DP_RecordFail "Modal pick suite", _
            "Error " & VBA.CStr(ErrorNumber) & " - " & ErrorDescription
        Err.Clear
    'Restore the state regardless
        Resume SuiteExit

End Sub

Public Sub TST_DP_ModalPick_RunProbe()

'
'-------------------------------------------------------------------------------
'                          ACT ON THE OPEN MODAL FORM
'-------------------------------------------------------------------------------
' PURPOSE
'   Carries out the action of the current check on the modal form
'
' WHY THIS EXISTS
'   This is the only code of a test that runs while DP_TryPickDate waits
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Records what is visible, then runs the action. A click is replaced by the
'   action name the clicked label sends to the form
'
' ERROR POLICY
'   Never raises. Keeps the error for the check and closes the form
'
' DEPENDENCIES
'   M_ModalPick_Test_Form
'   M_DateGrid_GetFirstVisibleDate
'   UF_DatePicker.UF_PickerPanel_HandleAction
'
' NOTES
'   The number of a day cell follows from the month the calendar is expected to
'   show. On another month the pick returns another date, and the check fails
'
' Author: Daniele Penza
' Updated: 2027-01-03
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME     As String = "M_cDP_TestModalPick.TST_DP_ModalPick_RunProbe" 'Current procedure name

    Dim ModalForm       As Object       'Form instance of the open pick
    Dim FirstDate       As Date         'First date of the calendar grid
    Dim NestedDate      As Date         'Date of the call inside the open one

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
    'Keep every error for the check
        On Error GoTo ErrorHandler
        mTST_DP_ProbeRan = True
        Set ModalForm = M_ModalPick_Test_Form()

'-------------------------------------------------------------------------------
' RECORD WHAT IS VISIBLE
'-------------------------------------------------------------------------------
    'Count the pickers and look for a way into the settings
        mTST_DP_VisiblePickers = TST_DP_Modal_CountPickers(True)
        mTST_DP_SettingsShown = _
            ModalForm.Controls("Lbl_SettingsIcon").Visible Or _
            ModalForm.Controls("Lbl_HeaderSettings").Visible

'-------------------------------------------------------------------------------
' RUN THE ACTION
'-------------------------------------------------------------------------------
    'Do what the user would do
        Select Case mTST_DP_ActionName
            Case "DAY"
                FirstDate = M_DateGrid_GetFirstVisibleDate( _
                    VBA.Year(mTST_DP_OpenDate), VBA.Month(mTST_DP_OpenDate), gDP_FirstDayOfWeek)
                ModalForm.UF_PickerPanel_HandleAction _
                    "DAY_PICKED_" & VBA.CStr(VBA.CLng(mTST_DP_DayToPick - FirstDate) + 1)

            Case "KEY"
                M_Picker_SelectDate mTST_DP_DayToPick

            Case "TODAY"
                ModalForm.UF_PickerPanel_HandleAction "WRITE_TODAY"

            Case "NOW"
                ModalForm.UF_PickerPanel_HandleAction "WRITE_NOW"

            Case "CLOSE"
                ModalForm.UF_PickerPanel_HandleAction "CLOSE_PICKER"

            Case "HIDE"
                DP_Hide

            Case "UNLOAD"
                Unload ModalForm

            Case "FORMERROR"
                ModalForm.UF_PickerPanel_HandleAction "DAY_PICKED_99"

            Case "NEST"
                mTST_DP_NestedAnswer = DP_TryPickDate(NestedDate)

            Case Else
                Err.Raise vbObjectError + 513, PROC_NAME, "Unknown action " & mTST_DP_ActionName

        End Select

'-------------------------------------------------------------------------------
' LEAVE NOTHING OPEN
'-------------------------------------------------------------------------------
    'Close a form the action did not close, so that no test waits for a user
        If mTST_DP_ActionName <> "UNLOAD" Then M_ModalPick_Close

'-------------------------------------------------------------------------------
' EXIT PROCEDURE
'-------------------------------------------------------------------------------
    'Release the form and leave before the error handler
        Set ModalForm = Nothing
        Exit Sub

'-------------------------------------------------------------------------------
' ERROR HANDLER
'-------------------------------------------------------------------------------
ErrorHandler:
    'Keep the error and end the pick
        mTST_DP_ProbeError = "Error " & VBA.CStr(Err.Number) & " - " & Err.Description
        Set ModalForm = Nothing
        M_ModalPick_Close

End Sub

Public Sub TST_DP_ModalPick_RunFromForm()

'
'-------------------------------------------------------------------------------
'                       CALL THE PICKER FOR A MODAL FORM
'-------------------------------------------------------------------------------
' PURPOSE
'   Makes the call of the modal form in the other workbook
'
' WHY THIS EXISTS
'   The form lives in another VBA project and reaches this one only by name
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Asks for a date once and keeps the answer. Does nothing on a second
'   activation of the form
'
' ERROR POLICY
'   Never raises. Keeps the error for the check
'
' DEPENDENCIES
'   TST_DP_Modal_Pick
'
' NOTES
'   A form is activated again when the modal picker closes
'
' Author: Daniele Penza
' Updated: 2027-01-03
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
    'Call once only
        If Not mTST_DP_FormCallArmed Then Exit Sub
        mTST_DP_FormCallArmed = False
    'Keep every error for the check
        On Error GoTo ErrorHandler

'-------------------------------------------------------------------------------
' ASK FOR A DATE
'-------------------------------------------------------------------------------
    'Choose the 24th in a calendar opened on the 5th
        mTST_DP_FormCallAnswer = TST_DP_Modal_Pick( _
            "DAY", mTST_DP_FormCallDate, VBA.DateSerial(2027, 5, 24), VBA.DateSerial(2027, 5, 5))

'-------------------------------------------------------------------------------
' EXIT PROCEDURE
'-------------------------------------------------------------------------------
    'Leave before the error handler
        Exit Sub

'-------------------------------------------------------------------------------
' ERROR HANDLER
'-------------------------------------------------------------------------------
ErrorHandler:
    'Keep the error
        mTST_DP_FormCallError = "Error " & VBA.CStr(Err.Number) & " - " & Err.Description

End Sub

Private Function TST_DP_Modal_Pick( _
    ByVal ActionName As String, _
    ByRef PickedDate As Date, _
    ByVal DayToPick As Date, _
    Optional ByVal InitialDate As Variant, _
    Optional ByVal IncludeTime As Boolean = False) As Boolean
'
'-------------------------------------------------------------------------------
'                           ASK FOR A DATE AND ANSWER
'-------------------------------------------------------------------------------
' PURPOSE
'   Calls DP_TryPickDate and has the probe answer with one action
'
' WHY THIS EXISTS
'   Every check needs the same preparation and the same guard against a form
'   nobody answers
'
' INPUTS
'   ActionName
'     Action of TST_DP_ModalPick_RunProbe
'
'   PickedDate
'     Variable passed to DP_TryPickDate
'
'   DayToPick
'     Day the actions DAY and KEY choose. The calendar is expected to show its
'     month
'
'   InitialDate
'     Initial value passed on, or missing
'
'   IncludeTime
'     Passed on
'
' RETURNS
'   The answer of DP_TryPickDate
'
' BEHAVIOR
'   Names the probe, calls the function and checks that the probe ran
'
' ERROR POLICY
'   Raises when the form never ran the probe, so that the suite stops instead of
'   opening one form after another. Raises on an error inside the probe
'
' DEPENDENCIES
'   M_ModalPick_Test_SetProbe
'   DP_TryPickDate
'
' NOTES
'   None
'
' Author: Daniele Penza
' Updated: 2027-01-03
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME     As String = "M_cDP_TestModalPick.TST_DP_Modal_Pick" 'Current procedure name

'-------------------------------------------------------------------------------
' PREPARE THE PROBE
'-------------------------------------------------------------------------------
    'Name the action and forget the last result
        mTST_DP_ActionName = ActionName
        mTST_DP_DayToPick = DayToPick
        mTST_DP_OpenDate = DayToPick
        mTST_DP_ProbeRan = False
        mTST_DP_ProbeError = VBA.vbNullString
        mTST_DP_VisiblePickers = 0
        mTST_DP_SettingsShown = False
        M_ModalPick_Test_SetProbe TST_DP_Modal_MacroName("TST_DP_ModalProbe")

'-------------------------------------------------------------------------------
' ASK FOR A DATE
'-------------------------------------------------------------------------------
    'Return the answer the caller of the picker gets
        TST_DP_Modal_Pick = DP_TryPickDate(PickedDate, InitialDate, IncludeTime)

'-------------------------------------------------------------------------------
' CHECK THE PROBE
'-------------------------------------------------------------------------------
    'Stop the suite when nobody answers the form
        If Not mTST_DP_ProbeRan Then
            Err.Raise vbObjectError + 513, PROC_NAME, "The modal form did not run the probe"
        End If
        If VBA.LenB(mTST_DP_ProbeError) > 0 Then
            Err.Raise vbObjectError + 514, PROC_NAME, "The probe failed: " & mTST_DP_ProbeError
        End If

End Function

Private Function TST_DP_Modal_MacroName(ByVal ProcedureName As String) As String

'
'-------------------------------------------------------------------------------
'                              BUILD A MACRO NAME
'-------------------------------------------------------------------------------
' PURPOSE
'   Qualifies a procedure of M_cDP_Test with this workbook
'
' WHY THIS EXISTS
'   Other workbooks with the same procedure may be open
'
' INPUTS
'   ProcedureName
'     Public procedure of M_cDP_Test
'
' RETURNS
'   The name Application.Run needs
'
' BEHAVIOR
'   Doubles the apostrophes of the workbook name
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
' Author: Daniele Penza
' Updated: 2027-01-03
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' RETURN VALUE
'-------------------------------------------------------------------------------
    'Return the qualified name
        TST_DP_Modal_MacroName = "'" & VBA.Replace(ThisWorkbook.Name, "'", "''") & _
            "'!M_cDP_Test." & ProcedureName

End Function

Private Function TST_DP_Modal_CountPickers(ByVal VisibleOnly As Boolean) As Long

'
'-------------------------------------------------------------------------------
'                               COUNT THE PICKERS
'-------------------------------------------------------------------------------
' PURPOSE
'   Counts the loaded picker forms of this project
'
' WHY THIS EXISTS
'   An open picker has to stay visible behind the modal one, and no other form
'   may stay loaded
'
' INPUTS
'   VisibleOnly
'     True to count only the visible forms
'
' RETURNS
'   Number of instances of UF_DatePicker
'
' BEHAVIOR
'   Looks at the forms that are loaded and loads none
'
' ERROR POLICY
'   Lets errors reach the caller
'
' DEPENDENCIES
'   VBA.UserForms
'
' NOTES
'   None
'
' Author: Daniele Penza
' Updated: 2027-01-03
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Dim LoadedForm      As Object       'Loaded form under inspection
    Dim PickerCount     As Long         'Pickers found so far

'-------------------------------------------------------------------------------
' COUNT THE FORMS
'-------------------------------------------------------------------------------
    'Count by name, because every instance has the same one
        For Each LoadedForm In VBA.UserForms
            If VBA.StrComp(LoadedForm.Name, DP_FORM_NAME, vbTextCompare) = 0 Then
                If LoadedForm.Visible Or Not VisibleOnly Then PickerCount = PickerCount + 1
            End If
        Next LoadedForm

'-------------------------------------------------------------------------------
' RETURN VALUE
'-------------------------------------------------------------------------------
    'Return the number
        TST_DP_Modal_CountPickers = PickerCount

End Function

Private Function TST_DP_Modal_TimerCalls() As Long

'
'-------------------------------------------------------------------------------
'                             COUNT THE TIMER CALLS
'-------------------------------------------------------------------------------
' PURPOSE
'   Returns how many times this project asked Excel for a timer
'
' WHY THIS EXISTS
'   A modal pick may neither start nor cancel a timer
'
' INPUTS
'   None
'
' RETURNS
'   Number of scheduling calls, cancellations included
'
' BEHAVIOR
'   Reads the counter of M_DP_Timer
'
' ERROR POLICY
'   None
'
' DEPENDENCIES
'   M_Timer_Test_LastRegistration
'
' NOTES
'   None
'
' Author: Daniele Penza
' Updated: 2027-01-03
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Dim EarliestTime    As Date         'Not used
    Dim LatestTime      As Date         'Not used
    Dim ProcedureName   As String       'Not used
    Dim ScheduleFlag    As Boolean      'Not used
    Dim ErrorNumber     As Long         'Not used
    Dim CallCount       As Long         'Number of calls

'-------------------------------------------------------------------------------
' RETURN VALUE
'-------------------------------------------------------------------------------
    'Return the counter
        M_Timer_Test_LastRegistration EarliestTime, LatestTime, _
            ProcedureName, ScheduleFlag, ErrorNumber, CallCount
        TST_DP_Modal_TimerCalls = CallCount

End Function

Private Sub TST_DP_Modal_CheckChoices()

'
'-------------------------------------------------------------------------------
'                               CHECK THE CHOICES
'-------------------------------------------------------------------------------
' PURPOSE
'   Checks that each way to choose returns the right date
'
' WHY THIS EXISTS
'   A day click, the Enter key and the two footer buttons reach the result in
'   different ways
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Chooses with each of them and with every kind of initial value: a date, a
'   text, no value, a text that is no date, a number and a month the calendar
'   cannot show
'
' ERROR POLICY
'   Lets errors reach the suite
'
' DEPENDENCIES
'   TST_DP_Modal_Pick
'
' NOTES
'   The date text is written with the regional settings, which is how
'   DP_TryPickDate reads it
'
' Author: Daniele Penza
' Updated: 2027-01-03
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Dim PickedDate      As Date         'Date the function returned
    Dim FirstOfJuly     As Date         'Initial date of the checks
    Dim ChosenDay       As Date         'Day to choose
    Dim DayBefore       As Date         'System date before a pick

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
    'Use a month that is not the current one of the test
        FirstOfJuly = VBA.DateSerial(2031, 7, 1)
        ChosenDay = VBA.DateSerial(2031, 7, 14)

'-------------------------------------------------------------------------------
' CHOOSE A DAY
'-------------------------------------------------------------------------------
    'A click on a day of the month of the initial date
        TST_DP_AssertTrue "A day click returns True", _
            TST_DP_Modal_Pick("DAY", PickedDate, ChosenDay, FirstOfJuly)
        TST_DP_AssertDateEquals "A day click returns the day", ChosenDay, PickedDate
        TST_DP_AssertFalse "The settings icons are hidden", mTST_DP_SettingsShown
        TST_DP_AssertEqualsLong "One picker is visible", 1, mTST_DP_VisiblePickers
    'The command of the Enter key
        PickedDate = 0
        TST_DP_AssertTrue "The Enter command returns True", _
            TST_DP_Modal_Pick("KEY", PickedDate, ChosenDay, FirstOfJuly)
        TST_DP_AssertDateEquals "The Enter command returns the day", ChosenDay, PickedDate
    'The same date as a text, as a text box holds it
        PickedDate = 0
        TST_DP_AssertTrue "A date text is accepted", _
            TST_DP_Modal_Pick("DAY", PickedDate, ChosenDay, VBA.CStr(FirstOfJuly))
        TST_DP_AssertDateEquals "The calendar opens on the date of the text", ChosenDay, PickedDate

'-------------------------------------------------------------------------------
' CHOOSE TODAY
'-------------------------------------------------------------------------------
    'The two footer buttons, from another month
        PickedDate = 0
        DayBefore = VBA.Date
        TST_DP_AssertTrue "Today returns True", _
            TST_DP_Modal_Pick("TODAY", PickedDate, ChosenDay, FirstOfJuly)
        TST_DP_AssertTrue "Today returns the current date", _
            (PickedDate = DayBefore Or PickedDate = VBA.Date)
        PickedDate = 0
        TST_DP_AssertTrue "Now returns True", _
            TST_DP_Modal_Pick("NOW", PickedDate, ChosenDay, FirstOfJuly)
        TST_DP_AssertTrue "Now without the time returns the date alone", _
            (PickedDate = DayBefore Or PickedDate = VBA.Date)

'-------------------------------------------------------------------------------
' OPEN ON TODAY
'-------------------------------------------------------------------------------
    'No initial value, an empty text and a text that is no date
        PickedDate = 0
        TST_DP_AssertTrue "Without an initial date a day can be chosen", _
            TST_DP_Modal_Pick("DAY", PickedDate, VBA.Date)
        TST_DP_AssertDateEquals "Without an initial date the calendar opens on today", _
            VBA.Date, PickedDate
        PickedDate = 0
        TST_DP_AssertTrue "An empty text is accepted", _
            TST_DP_Modal_Pick("DAY", PickedDate, VBA.Date, VBA.vbNullString)
        TST_DP_AssertDateEquals "An empty text opens the calendar on today", VBA.Date, PickedDate
        PickedDate = 0
        TST_DP_AssertTrue "An invalid text is accepted", _
            TST_DP_Modal_Pick("DAY", PickedDate, VBA.Date, "not a date")
        TST_DP_AssertDateEquals "An invalid text opens the calendar on today", VBA.Date, PickedDate
    'A number, and the last date of all, whose month the calendar cannot show
        PickedDate = 0
        TST_DP_AssertTrue "A number is accepted", _
            TST_DP_Modal_Pick("DAY", PickedDate, VBA.Date, VBA.CDbl(FirstOfJuly))
        TST_DP_AssertDateEquals "A number opens the calendar on today", VBA.Date, PickedDate
        PickedDate = 0
        TST_DP_AssertTrue "A date in December 9999 is accepted", _
            TST_DP_Modal_Pick("DAY", PickedDate, VBA.Date, VBA.DateSerial(9999, 12, 31))
        TST_DP_AssertDateEquals "It opens the calendar on today", VBA.Date, PickedDate

End Sub

Private Sub TST_DP_Modal_CheckNoChoice()

'
'-------------------------------------------------------------------------------
'                   CHECK THE WAYS TO LEAVE WITHOUT A CHOICE
'-------------------------------------------------------------------------------
' PURPOSE
'   Checks that the function returns False and keeps the caller's variable
'
' WHY THIS EXISTS
'   The caller continues with its own value when the user closes the picker or
'   the form fails
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Closes the picker with the command of Esc, with DP_Hide and with the native
'   close button. Raises an error in the form and one in the event that shows
'   it. Makes a second call inside an open one
'
' ERROR POLICY
'   Lets errors reach the suite
'
' DEPENDENCIES
'   TST_DP_Modal_Pick
'
' NOTES
'   After each of them the next check opens the form again, which proves the
'   state was cleared
'
' Author: Daniele Penza
' Updated: 2027-01-03
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Dim ActionNames     As Variant      'Actions that end a pick without a choice
    Dim ActionIndex     As Long         'Current action
    Dim PickedDate      As Date         'Variable of the caller
    Dim KeptDate        As Date         'Value it must keep

'-------------------------------------------------------------------------------
' CHECK EACH ACTION
'-------------------------------------------------------------------------------
    'Use a value no pick could return
        KeptDate = VBA.DateSerial(2001, 2, 3)
        ActionNames = Array("CLOSE", "HIDE", "UNLOAD", "FORMERROR", "NEST")
        For ActionIndex = LBound(ActionNames) To UBound(ActionNames)
            PickedDate = KeptDate
            mTST_DP_NestedAnswer = True
            TST_DP_AssertFalse ActionNames(ActionIndex) & " returns False", _
                TST_DP_Modal_Pick(VBA.CStr(ActionNames(ActionIndex)), PickedDate, _
                    VBA.DateSerial(2031, 7, 14), VBA.DateSerial(2031, 7, 1))
            TST_DP_AssertDateEquals ActionNames(ActionIndex) & " keeps the caller's date", _
                KeptDate, PickedDate
            TST_DP_AssertFalse ActionNames(ActionIndex) & " leaves no form loaded", _
                TST_DP_IsPickerFormLoadedForTest()
            TST_DP_AssertFalse ActionNames(ActionIndex) & " ends the pick", _
                M_ModalPick_IsActive()
        Next ActionIndex
    'The last action made a call inside the open one
        TST_DP_AssertFalse "A second call at the same time returns False", mTST_DP_NestedAnswer

'-------------------------------------------------------------------------------
' CHECK A FAILED ACTIVATION
'-------------------------------------------------------------------------------
    'A probe that does not exist makes the activation of the form fail
        PickedDate = KeptDate
        M_ModalPick_Test_SetProbe TST_DP_Modal_MacroName("TST_DP_MissingProbe_DoesNotExist")
        TST_DP_AssertFalse "An error while the form is shown returns False", _
            DP_TryPickDate(PickedDate, VBA.DateSerial(2031, 7, 1))
        TST_DP_AssertDateEquals "That error keeps the caller's date", KeptDate, PickedDate
        TST_DP_AssertFalse "That error leaves no form loaded", TST_DP_IsPickerFormLoadedForTest()

End Sub

Private Sub TST_DP_Modal_CheckTime()

'
'-------------------------------------------------------------------------------
'                                CHECK THE TIME
'-------------------------------------------------------------------------------
' PURPOSE
'   Checks the time of the result when the caller asks for one
'
' WHY THIS EXISTS
'   The calendar has no field for a time, so the rule for it has to be exact
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Checks that a day takes the time of the initial value, or the current time
'   when it has none, that Now returns this moment, and that no time comes back
'   unless it is asked for. Repeats the first check with a date before 1900
'
' ERROR POLICY
'   Lets errors reach the suite
'
' DEPENDENCIES
'   TST_DP_Modal_Pick
'
' NOTES
'   The checks with the current time can fail when midnight falls inside them
'
' Author: Daniele Penza
' Updated: 2027-01-03
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Dim PickedDate      As Date         'Date the function returned
    Dim ChosenDay       As Date         'Day to choose
    Dim HalfPastNine    As Date         'Initial value with a time
    Dim OldEvening      As Date         'Initial value with a time, before 1900
    Dim TimeBefore      As Date         'Clock before a pick
    Dim TimeAfter       As Date         'Clock after a pick

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
    'Prepare the values
        ChosenDay = VBA.DateSerial(2031, 7, 14)
        HalfPastNine = VBA.DateSerial(2031, 7, 1) + VBA.TimeSerial(9, 30, 0)

'-------------------------------------------------------------------------------
' TAKE THE TIME OF THE INITIAL VALUE
'-------------------------------------------------------------------------------
    'With the time and without it
        TST_DP_Modal_Pick "DAY", PickedDate, ChosenDay, HalfPastNine, True
        TST_DP_AssertTrue "A day takes the time of the initial value", _
            (VBA.Abs(PickedDate - ChosenDay - VBA.TimeSerial(9, 30, 0)) < TST_DP_HALF_SECOND)
        TST_DP_Modal_Pick "DAY", PickedDate, ChosenDay, HalfPastNine
        TST_DP_AssertTrue "Without IncludeTime there is no time", (PickedDate = ChosenDay)
    'Before 1900 the time counts away from zero. A date minus a time is a number,
    'and only the variable makes it a date again
        OldEvening = VBA.DateSerial(1850, 6, 15) - VBA.TimeSerial(18, 0, 0)
        TST_DP_Modal_Pick "DAY", PickedDate, VBA.DateSerial(1850, 6, 20), OldEvening, True
        TST_DP_AssertEqualsString "A date before 1900 keeps its day and its time", _
            "1850-06-20 18:00:00", VBA.Format$(PickedDate, "yyyy-mm-dd hh:nn:ss")

'-------------------------------------------------------------------------------
' TAKE THE CURRENT TIME
'-------------------------------------------------------------------------------
    'A day, when the initial value has no time
        TimeBefore = VBA.Time
        TST_DP_Modal_Pick "DAY", PickedDate, ChosenDay, VBA.DateSerial(2031, 7, 1), True
        TimeAfter = VBA.Time
        TST_DP_AssertTrue "Without an initial time a day takes the current time", _
            (PickedDate - ChosenDay > TimeBefore - TST_DP_HALF_SECOND And _
             PickedDate - ChosenDay < TimeAfter + TST_DP_HALF_SECOND)
    'Now ignores the initial time
        TimeBefore = VBA.Now
        TST_DP_Modal_Pick "NOW", PickedDate, ChosenDay, HalfPastNine, True
        TimeAfter = VBA.Now
        TST_DP_AssertTrue "Now returns the current date and time", _
            (PickedDate > TimeBefore - TST_DP_HALF_SECOND And _
             PickedDate < TimeAfter + TST_DP_HALF_SECOND)

End Sub

Private Sub TST_DP_Modal_CheckOpenPicker(ByVal MarkedCell As Excel.Range)

'
'-------------------------------------------------------------------------------
'                         CHECK NEXT TO AN OPEN PICKER
'-------------------------------------------------------------------------------
' PURPOSE
'   Checks that a picker that is open stays as it was
'
' WHY THIS EXISTS
'   Both forms are instances of one class and share the date state and the clock
'   of the project
'
' INPUTS
'   MarkedCell
'     Selected cell with a date
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Opens the picker on the cell with the live clock, makes one pick with a
'   choice and one without, and compares the open picker before and after.
'   Repeats this with a form that fails while it is built. Then writes today's
'   date with the open picker, which proves the normal route is back
'
' ERROR POLICY
'   Lets errors reach the suite
'
' DEPENDENCIES
'   DP_Show
'   M_FormBridge_GetLoadedForm
'   M_Window_Test_SetFaultInjection
'   M_Timer_Test_IsRunning
'   TST_DP_Modal_Pick
'
' NOTES
'   The picker is set to stay open after a selection, so that only the modal one
'   closes
'
' Author: Daniele Penza
' Updated: 2027-01-03
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const FAULT_SET_WINDOW_POS  As Long = 3     'Fail the native refresh
    Const FAULT_ROLLBACK_STYLE  As Long = 1     'Fail the rollback of the style

    Dim OpenForm        As Object       'Picker that is open
    Dim OpenLeft        As Single       'Its left position
    Dim OpenTop         As Single       'Its top position
    Dim PickedDate      As Date         'Date the function returned
    Dim CellDate        As Date         'Date of the marked cell
    Dim DayBefore       As Date         'System date before the write

'-------------------------------------------------------------------------------
' OPEN THE PICKER
'-------------------------------------------------------------------------------
    'Open it on the marked cell, with the live clock running
        gDP_CloseAfterSelection = False
        CellDate = VBA.DateSerial(2027, 3, 10)
        MarkedCell.Select
        DP_Show
        DoEvents
        Set OpenForm = M_FormBridge_GetLoadedForm(DP_FORM_NAME)
        OpenLeft = OpenForm.Left
        OpenTop = OpenForm.Top
        TST_DP_AssertTrue "The live clock of the open picker runs", M_Timer_Test_IsRunning()

'-------------------------------------------------------------------------------
' PICK WITH A CHOICE
'-------------------------------------------------------------------------------
    'The modal picker opens next to it
        TST_DP_AssertTrue "A pick next to an open picker returns True", _
            TST_DP_Modal_Pick("DAY", PickedDate, VBA.DateSerial(2031, 7, 14), VBA.DateSerial(2031, 7, 1))
        TST_DP_AssertDateEquals "It returns the day", VBA.DateSerial(2031, 7, 14), PickedDate
        TST_DP_AssertEqualsLong "Both pickers are visible during the pick", 2, mTST_DP_VisiblePickers
    'The open picker did not change
        TST_DP_AssertEqualsLong "Only the open picker stays visible", _
            1, TST_DP_Modal_CountPickers(True)
        TST_DP_AssertTrue "It is the same form", _
            (M_FormBridge_GetLoadedForm(DP_FORM_NAME) Is OpenForm)
        TST_DP_AssertTrue "It did not move", _
            (VBA.Abs(OpenForm.Left - OpenLeft) < 0.5 And VBA.Abs(OpenForm.Top - OpenTop) < 0.5)
        TST_DP_AssertTrue "It keeps its selected date", _
            (gDP_HasSelectedDate And gDP_SelectedDate = CellDate)
        TST_DP_AssertTrue "Its live clock still runs", M_Timer_Test_IsRunning()
        TST_DP_AssertDateEquals "Its cell keeps its value", CellDate, MarkedCell.Value

'-------------------------------------------------------------------------------
' PICK WITHOUT A CHOICE
'-------------------------------------------------------------------------------
    'Closing the modal picker closes only the modal picker
        TST_DP_AssertFalse "Closing next to an open picker returns False", _
            TST_DP_Modal_Pick("CLOSE", PickedDate, VBA.DateSerial(2031, 7, 14), VBA.DateSerial(2031, 7, 1))
        TST_DP_AssertTrue "The open picker stays open", OpenForm.Visible
        TST_DP_AssertTrue "Its live clock runs after that too", M_Timer_Test_IsRunning()

'-------------------------------------------------------------------------------
' FAIL WHILE THE FORM IS BUILT
'-------------------------------------------------------------------------------
    'Make the window styling fail beyond repair, which stops UserForm_Initialize.
    'The probe closes the form if it is shown after all
        mTST_DP_ActionName = "CLOSE"
        mTST_DP_ProbeRan = False
        M_ModalPick_Test_SetProbe TST_DP_Modal_MacroName("TST_DP_ModalProbe")
        gDP_UseWinAPI = True
        M_Window_Test_SetFaultInjection FAULT_SET_WINDOW_POS, FAULT_ROLLBACK_STYLE
        PickedDate = CellDate
        TST_DP_AssertFalse "A form that cannot be built returns False", _
            DP_TryPickDate(PickedDate, VBA.DateSerial(2031, 7, 1))
        M_Window_Test_SetFaultInjection 0, 0
        TST_DP_AssertFalse "That form was never shown", mTST_DP_ProbeRan
        TST_DP_AssertDateEquals "The caller's date stays", CellDate, PickedDate
        TST_DP_AssertEqualsLong "Only the open picker stays loaded", _
            1, TST_DP_Modal_CountPickers(False)
        TST_DP_AssertTrue "The failed form is gone, not the open one", _
            (M_FormBridge_GetLoadedForm(DP_FORM_NAME) Is OpenForm)
        TST_DP_AssertTrue "The failed form leaves the live clock running", M_Timer_Test_IsRunning()

'-------------------------------------------------------------------------------
' WRITE WITH THE OPEN PICKER
'-------------------------------------------------------------------------------
    'Its commands write to the worksheet again
        DayBefore = VBA.Date
        OpenForm.UF_PickerPanel_HandleAction "WRITE_TODAY"
        TST_DP_AssertTrue "The open picker writes to its cell again", _
            (MarkedCell.Value = DayBefore Or MarkedCell.Value = VBA.Date)
    'Close it and put the date back
        Set OpenForm = Nothing
        DP_Close
        MarkedCell.Value = CellDate

End Sub

Private Sub TST_DP_Modal_CheckCallingForm()

'
'-------------------------------------------------------------------------------
'                       CHECK THE CALL FROM A MODAL FORM
'-------------------------------------------------------------------------------
' PURPOSE
'   Checks a pick that starts in a modal form of another workbook
'
' WHY THIS EXISTS
'   A text box in a modal form is the main use of the function, and Excel
'   refuses some forms while a modal one is open
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Adds a workbook, writes a form into its project and shows the form modally.
'   The form asks for a date through Application.Run and unloads itself. Closes
'   the workbook without saving
'
' ERROR POLICY
'   Records that the check did not run when Excel does not allow access to VBA
'   projects. Any other error reaches the suite after the workbook is closed
'
' DEPENDENCIES
'   TST_DP_ModalPick_RunFromForm
'   VBIDE object model, late bound
'
' NOTES
'   Access to VBA projects is the Trust Center option that Certify-Excel already
'   needs
'
'   The form makes one call, although Excel activates it again when the picker
'   closes
'
' Author: Daniele Penza
' Updated: 2027-01-03
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME         As String = "M_cDP_TestModalPick.TST_DP_Modal_CheckCallingForm" 'Current procedure name
    Const COMPONENT_MODULE  As Long = 1             'vbext_ct_StdModule
    Const COMPONENT_FORM    As Long = 3             'vbext_ct_MSForm

    Dim CallerBook          As Excel.Workbook       'Workbook with the calling form
    Dim CallerProject       As Object               'Its VBA project
    Dim CallerForm          As Object               'Component of the form
    Dim CallerModule        As Object               'Component of the macro that shows it
    Dim ErrorNumber         As Long                 'Captured error number
    Dim ErrorDescription    As String               'Captured error description

'-------------------------------------------------------------------------------
' OPEN THE WORKBOOK
'-------------------------------------------------------------------------------
    'Add a workbook without its events
        Excel.Application.EnableEvents = False
        Set CallerBook = Excel.Application.Workbooks.Add
    'Leave when Excel protects the project from code
        On Error Resume Next
        Set CallerProject = CallerBook.VBProject
        If Not CallerProject Is Nothing Then
            Set CallerForm = CallerProject.VBComponents.Add(COMPONENT_FORM)
        End If
        Err.Clear
        On Error GoTo ErrorHandler
        If CallerForm Is Nothing Then
            TST_DP_RecordInfo "ModalPick", "Call from a modal form not run", _
                "Excel does not allow access to VBA projects"
            GoTo CleanExit
        End If

'-------------------------------------------------------------------------------
' WRITE THE FORM
'-------------------------------------------------------------------------------
    'Ask for a date on the first activation, then go away
        CallerForm.CodeModule.AddFromString _
            "Private Sub UserForm_Activate()" & VBA.vbCrLf & _
            "    Static HasRun As Boolean" & VBA.vbCrLf & _
            "    If HasRun Then Exit Sub" & VBA.vbCrLf & _
            "    HasRun = True" & VBA.vbCrLf & _
            "    Application.Run """ & TST_DP_Modal_MacroName("TST_DP_ModalCall") & """" & VBA.vbCrLf & _
            "    Unload Me" & VBA.vbCrLf & _
            "End Sub"
        Set CallerModule = CallerProject.VBComponents.Add(COMPONENT_MODULE)
        CallerModule.CodeModule.AddFromString _
            "Public Sub ShowCallingForm()" & VBA.vbCrLf & _
            "    " & CallerForm.Name & ".Show 1" & VBA.vbCrLf & _
            "End Sub"

'-------------------------------------------------------------------------------
' CALL FROM THE FORM
'-------------------------------------------------------------------------------
    'Show the form; it returns when the pick is over
        mTST_DP_FormCallAnswer = False
        mTST_DP_FormCallDate = 0
        mTST_DP_FormCallError = VBA.vbNullString
        mTST_DP_FormCallArmed = True
        Excel.Application.Run "'" & CallerBook.Name & "'!" & CallerModule.Name & ".ShowCallingForm"
    'Compare what the form received
        TST_DP_AssertEqualsString "A modal form can ask for a date", _
            VBA.vbNullString, mTST_DP_FormCallError
        TST_DP_AssertTrue "The modal form receives True", mTST_DP_FormCallAnswer
        TST_DP_AssertDateEquals "The modal form receives the day", _
            VBA.DateSerial(2027, 5, 24), mTST_DP_FormCallDate

'-------------------------------------------------------------------------------
' EXIT PROCEDURE
'-------------------------------------------------------------------------------
CleanExit:
    'Close the workbook in every case
        On Error Resume Next
        mTST_DP_FormCallArmed = False
        Set CallerModule = Nothing
        Set CallerForm = Nothing
        Set CallerProject = Nothing
        CallerBook.Close SaveChanges:=False
        Set CallerBook = Nothing
        gTST_DP_HostWorkbook.Activate
        Err.Clear
        On Error GoTo 0
    'Pass an error on to the suite
        If ErrorNumber <> 0 Then Err.Raise ErrorNumber, PROC_NAME, ErrorDescription
        Exit Sub

'-------------------------------------------------------------------------------
' ERROR HANDLER
'-------------------------------------------------------------------------------
ErrorHandler:
    'Keep the error and close the workbook first
        ErrorNumber = Err.Number
        ErrorDescription = Err.Description
        Resume CleanExit

End Sub
