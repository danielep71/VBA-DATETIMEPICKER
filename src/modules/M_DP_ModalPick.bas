Attribute VB_Name = "M_DP_ModalPick"

Option Explicit
Option Private Module

'
'-------------------------------------------------------------------------------
' MODULE: M_DP_ModalPick
'-------------------------------------------------------------------------------
' PURPOSE
'   Shows the picker as a modal window and returns the chosen date to the
'   calling code
'
' WHY THIS EXISTS
'   A UserForm or a macro often needs a date for itself and not for a cell. The
'   modeless picker only writes to the worksheet (#328)
'
' INPUTS
'   None at module level
'
' RETURNS
'   Nothing at module level
'
' BEHAVIOR
'   DP_TryPickDate_Impl opens a second instance of UF_DatePicker, waits until it
'   closes and returns the choice. While it is open, the picker commands of
'   M_DP_Picker hand the choice to this module instead of the write engine
'
' ERROR POLICY
'   Each procedure documents its own policy
'
' DEPENDENCIES
'   M_DP_FormBridge
'     M_FormBridge_SetInitialDate, M_FormBridge_SetSelectedDate and the state
'     they store
'   M_DP_DateGrid (M_DateGrid_ValidateDisplayMonth)
'   M_DP_Shared (DP_FORM_NAME)
'   M_DP_Timer (M_Timer_EnsureHealthy)
'   UF_DatePicker
'
' NOTES
'   The call needs no running DatePicker. It takes no lease and registers no
'   shortcut, menu entry, event or timer
'
'   A picker that is already open stays open. Excel disables it while the modal
'   window is shown, and its form instance is never touched
'
'   Option Private Module keeps every procedure out of other VBA projects and out
'   of the macro dialog
'
' UPDATED
'   2027-01-03
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' PRIVATE STATE
'-------------------------------------------------------------------------------
    Private mDP_ModalForm           As Object       'Form instance of the open pick
    Private mDP_ModalIsActive       As Boolean      'True from the start of a call to its end
    Private mDP_ModalIncludeTime    As Boolean      'True when the caller wants the time too
    Private mDP_ModalHasTime        As Boolean      'True when the initial value has a time
    Private mDP_ModalTimeOfDay      As Date         'Time of the initial value
    Private mDP_ModalHasChoice      As Boolean      'True when the user chose a date
    Private mDP_ModalChoice         As Date         'Chosen date, with the time when wanted
    Private mDP_ModalTestProbe      As String       'Test-only: macro to run once the form is shown


Public Function DP_TryPickDate_Impl( _
    ByRef SelectedDate As Date, _
    ByRef InitialDate As Variant, _
    ByVal IncludeTime As Boolean) As Boolean
'
'-------------------------------------------------------------------------------
'                          PICK A DATE FOR THE CALLER
'-------------------------------------------------------------------------------
' PURPOSE
'   Implements the supported entry point M_DatePicker.DP_TryPickDate
'
' WHY THIS EXISTS
'   The facade keeps the supported name and signature; the implementation lives
'   in this private module so internal code never calls the facade
'
' INPUTS
'   As documented on M_DatePicker.DP_TryPickDate
'
' RETURNS
'   As documented on M_DatePicker.DP_TryPickDate
'
' BEHAVIOR
'   Keeps the date state of the picker that may be open, opens a new form
'   instance on the initial date and shows it modally. When the form closes,
'   returns the choice, unloads the instance and puts the date state back
'
' ERROR POLICY
'   Never raises. An error is written to the Immediate window, and the call
'   returns False with SelectedDate unchanged
'
' DEPENDENCIES
'   M_ModalPick_TryReadDate
'   M_ModalPick_GetLoadedPickers
'   M_ModalPick_UnloadNewPickers
'   M_FormBridge_SetInitialDate
'   M_FormBridge_SetSelectedDate
'   M_Timer_EnsureHealthy
'   UF_DatePicker
'
' NOTES
'   Only one call can be open at a time. A second one, for example from a
'   holiday callback, returns False at once
'
'   The form is a new instance and never the default one, which belongs to the
'   modeless picker
'
'   Excel may drop a tick of the live clock of the open picker while the modal
'   window is shown. The health check starts that clock again and does nothing
'   when no clock was running
'
' Author: Daniele Penza
' Updated: 2027-01-03
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME         As String = "DP_TryPickDate"

    Dim StartDate           As Date         'Date the calendar opens on
    Dim PickersBefore       As Collection   'Picker forms loaded on entry
    Dim OldInitialDate      As Date         'Pending initial date on entry
    Dim OldHasInitialDate   As Boolean      'Pending initial-date flag on entry
    Dim OldSelectedDate     As Date         'Selected date on entry
    Dim OldHasSelectedDate  As Boolean      'Selected-date flag on entry

'-------------------------------------------------------------------------------
' VALIDATE THE CALL
'-------------------------------------------------------------------------------
    'Return False unless the user chooses a date
        DP_TryPickDate_Impl = False
    'Refuse a call from inside an open one
        If mDP_ModalIsActive Then
            Debug.Print PROC_NAME & " | Refused | A modal pick is already open"
            Exit Function
        End If

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
    'Keep the date state of the picker that may be open
        OldInitialDate = gDP_InitialDate
        OldHasInitialDate = gDP_HasInitialDate
        OldSelectedDate = gDP_SelectedDate
        OldHasSelectedDate = gDP_HasSelectedDate
    'Start a pick without a choice
        mDP_ModalIsActive = True
        mDP_ModalIncludeTime = IncludeTime
        mDP_ModalHasChoice = False
    'Route failures to the error handler
        On Error GoTo ErrorHandler

'-------------------------------------------------------------------------------
' PREPARE THE INITIAL DATE
'-------------------------------------------------------------------------------
    'Open on the initial date and highlight it, or open on today
        If M_ModalPick_TryReadDate(InitialDate, StartDate) Then
            M_FormBridge_SetInitialDate StartDate, True
            M_FormBridge_SetSelectedDate StartDate, True
        Else
            M_FormBridge_SetInitialDate VBA.Date, True
            M_FormBridge_SetSelectedDate 0, False
        End If

'-------------------------------------------------------------------------------
' SHOW THE FORM AND WAIT
'-------------------------------------------------------------------------------
    'Open a separate instance, so an open picker keeps its own
        Set PickersBefore = M_ModalPick_GetLoadedPickers()
        Set mDP_ModalForm = New UF_DatePicker
        mDP_ModalForm.Show vbModal

'-------------------------------------------------------------------------------
' RETURN VALUE
'-------------------------------------------------------------------------------
    'Return the choice, or leave the caller's variable as it is
        If mDP_ModalHasChoice Then
            SelectedDate = mDP_ModalChoice
            DP_TryPickDate_Impl = True
        End If

'-------------------------------------------------------------------------------
' EXIT PROCEDURE
'-------------------------------------------------------------------------------
CleanExit:
    'Never let the cleanup raise into the caller
        On Error Resume Next
    'Unload the instance, also one that failed while it was built
        M_ModalPick_UnloadNewPickers PickersBefore
        Set PickersBefore = Nothing
        Set mDP_ModalForm = Nothing
    'Forget this pick
        mDP_ModalIsActive = False
        mDP_ModalIncludeTime = False
        mDP_ModalHasChoice = False
        mDP_ModalTestProbe = VBA.vbNullString
    'Put the date state back
        M_FormBridge_SetInitialDate OldInitialDate, OldHasInitialDate
        M_FormBridge_SetSelectedDate OldSelectedDate, OldHasSelectedDate
    'Repair a live clock whose tick Excel dropped meanwhile
        M_Timer_EnsureHealthy PROC_NAME
    'Clear any suppressed cleanup error
        Err.Clear
        On Error GoTo 0
        Exit Function

'-------------------------------------------------------------------------------
' ERROR HANDLER
'-------------------------------------------------------------------------------
ErrorHandler:
    'Report the failure and return False
        Debug.Print PROC_NAME & _
            " | Error=" & VBA.CStr(Err.Number) & _
            " | Source=" & Err.Source & _
            " | " & Err.Description
        DP_TryPickDate_Impl = False
    'Unload the form and put the state back
        Resume CleanExit

End Function

Private Function M_ModalPick_TryReadDate( _
    ByRef InitialDate As Variant, _
    ByRef StartDate As Date) As Boolean
'
'-------------------------------------------------------------------------------
'                             READ THE INITIAL DATE
'-------------------------------------------------------------------------------
' PURPOSE
'   Reads the date and the time of the caller's initial value
'
' WHY THIS EXISTS
'   The value often comes from a text box, so it may be missing, empty or no
'   date at all
'
' INPUTS
'   InitialDate
'     Value the caller passed, missing when there is none
'
'   StartDate
'     Receives the date without its time. Unchanged when the value is not a date
'
' RETURNS
'   True when the value is a date the calendar can open on
'
' BEHAVIOR
'   Accepts what VBA.IsDate accepts and splits it into a date and a time. The
'   time is kept only when the value has one, that is when it is not midnight
'
' ERROR POLICY
'   Never raises. A value that cannot be read is not a date
'
' DEPENDENCIES
'   VBA.IsDate
'   M_DateGrid_ValidateDisplayMonth
'
' NOTES
'   A time without a date is not a valid initial value, and neither is a number
'
'   The calendar cannot show January 100 and December 9999, the first and the
'   last month of all. Some workbooks use the last date as "no end", so it opens
'   on today instead of failing
'
'   A text is read with the regional settings of Windows, as VBA always does
'
' Author: Daniele Penza
' Updated: 2027-01-03
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Dim Candidate       As Variant      'Value of the argument, not an object
    Dim CandidateDate   As Date         'Argument as a date with its time
    Dim CandidateDay    As Date         'Its date alone

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
    'Assume there is no usable value
        M_ModalPick_TryReadDate = False
        mDP_ModalHasTime = False
        mDP_ModalTimeOfDay = 0
    'Treat a value that cannot be read as no date
        On Error GoTo NotADate

'-------------------------------------------------------------------------------
' READ THE VALUE
'-------------------------------------------------------------------------------
    'Leave when there is no date. A missing argument is not a date either
        Candidate = InitialDate
        If Not VBA.IsDate(Candidate) Then Exit Function
        CandidateDate = VBA.CDate(Candidate)
    'Split off the date without a detour through a text, whose year may be short
        CandidateDay = VBA.DateSerial( _
            VBA.Year(CandidateDate), _
            VBA.Month(CandidateDate), _
            VBA.Day(CandidateDate))
    'Leave when the value is only a time
        If CandidateDay = 0 Then Exit Function
    'Raise, and so leave, when the calendar cannot show the month
        M_DateGrid_ValidateDisplayMonth VBA.Year(CandidateDay), VBA.Month(CandidateDay)

'-------------------------------------------------------------------------------
' RETURN VALUE
'-------------------------------------------------------------------------------
    'Return the date and keep its time for a day the user chooses
        StartDate = CandidateDay
        mDP_ModalTimeOfDay = VBA.TimeSerial( _
            VBA.Hour(CandidateDate), _
            VBA.Minute(CandidateDate), _
            VBA.Second(CandidateDate))
        mDP_ModalHasTime = (mDP_ModalTimeOfDay <> 0)
        M_ModalPick_TryReadDate = True

'-------------------------------------------------------------------------------
' EXIT PROCEDURE
'-------------------------------------------------------------------------------
    'Exit before the error handler
        Exit Function

'-------------------------------------------------------------------------------
' ERROR HANDLER
'-------------------------------------------------------------------------------
NotADate:
    'Clear the error; the calendar opens on today
        Err.Clear

End Function

Private Function M_ModalPick_GetLoadedPickers() As Collection

'
'-------------------------------------------------------------------------------
'                            LIST THE LOADED PICKERS
'-------------------------------------------------------------------------------
' PURPOSE
'   Lists the picker forms that are loaded before a pick
'
' WHY THIS EXISTS
'   The cleanup must unload the form of this pick and never one that was there
'   before
'
' INPUTS
'   None
'
' RETURNS
'   The loaded instances of UF_DatePicker. Empty when there is none
'
' BEHAVIOR
'   Looks at the forms that are loaded and loads none
'
' ERROR POLICY
'   Lets errors reach the caller, which has not built a form yet
'
' DEPENDENCIES
'   VBA.UserForms
'   DP_FORM_NAME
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
    Dim Pickers         As Collection   'Pickers found so far

'-------------------------------------------------------------------------------
' LIST THE FORMS
'-------------------------------------------------------------------------------
    'Every instance of the picker has the same name
        Set Pickers = New Collection
        For Each LoadedForm In VBA.UserForms
            If VBA.StrComp(LoadedForm.Name, DP_FORM_NAME, vbTextCompare) = 0 Then
                Pickers.Add LoadedForm
            End If
        Next LoadedForm

'-------------------------------------------------------------------------------
' RETURN VALUE
'-------------------------------------------------------------------------------
    'Return the list
        Set M_ModalPick_GetLoadedPickers = Pickers
        Set Pickers = Nothing

End Function

Private Sub M_ModalPick_UnloadNewPickers(ByVal PickersBefore As Collection)

'
'-------------------------------------------------------------------------------
'                         UNLOAD THE FORM OF THIS PICK
'-------------------------------------------------------------------------------
' PURPOSE
'   Unloads each picker form that was not loaded before the pick
'
' WHY THIS EXISTS
'   A form that fails while it is built never reaches the variable of the
'   caller, but VBA keeps it loaded. The other procedures would then find it and
'   take it for the normal picker
'
' INPUTS
'   PickersBefore
'     Pickers that were loaded before the pick. Nothing when the pick failed
'     before it built a form
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Compares the instances themselves, because their names are the same. Does
'   nothing for a form that its close button already unloaded
'
' ERROR POLICY
'   Never raises. A form that cannot be read stays as it is
'
' DEPENDENCIES
'   VBA.UserForms
'   DP_FORM_NAME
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
    Dim FormIndex       As Long         'Position in the list of loaded forms
    Dim LoadedForm      As Object       'Loaded form under inspection
    Dim OldPicker       As Object       'Picker that was there before
    Dim FormName        As String       'Name of the loaded form
    Dim MustUnload      As Boolean      'True for a form of this pick

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
    'Leave when no form was built
        If PickersBefore Is Nothing Then Exit Sub
    'Never let the cleanup raise
        On Error Resume Next

'-------------------------------------------------------------------------------
' UNLOAD THE NEW FORMS
'-------------------------------------------------------------------------------
    'Go backwards, because unloading shortens the list
        For FormIndex = VBA.UserForms.Count - 1 To 0 Step -1
            Set LoadedForm = VBA.UserForms(FormIndex)
            FormName = VBA.vbNullString
            FormName = LoadedForm.Name
            MustUnload = (VBA.StrComp(FormName, DP_FORM_NAME, vbTextCompare) = 0)
            For Each OldPicker In PickersBefore
                If OldPicker Is LoadedForm Then MustUnload = False
            Next OldPicker
            If MustUnload Then Unload LoadedForm
        Next FormIndex

'-------------------------------------------------------------------------------
' EXIT PROCEDURE
'-------------------------------------------------------------------------------
    'Release the references and clear any suppressed error
        Set OldPicker = Nothing
        Set LoadedForm = Nothing
        Err.Clear
        On Error GoTo 0

End Sub

Public Function M_ModalPick_IsActive() As Boolean

'
'-------------------------------------------------------------------------------
'                             IS A MODAL PICK OPEN
'-------------------------------------------------------------------------------
' PURPOSE
'   Tells whether a modal pick is open
'
' WHY THIS EXISTS
'   The picker commands return the date to the caller during a pick and write it
'   to the worksheet otherwise
'
' INPUTS
'   None
'
' RETURNS
'   True from the start of DP_TryPickDate to its end
'
' BEHAVIOR
'   Returns the state of this module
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
    'Return the state
        M_ModalPick_IsActive = mDP_ModalIsActive

End Function

Public Sub M_ModalPick_Choose(ByVal ChosenDate As Date)

'
'-------------------------------------------------------------------------------
'                                 CHOOSE A DATE
'-------------------------------------------------------------------------------
' PURPOSE
'   Stores the day the user chose and ends the pick
'
' WHY THIS EXISTS
'   A day click, the Enter key and the Today button all end a modal pick in the
'   same way
'
' INPUTS
'   ChosenDate
'     Day the user chose. A time in it is ignored
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Keeps the day alone, or adds a time when the caller asked for one: the time
'   of the initial value when it had one, otherwise the current time. Then
'   closes the form
'
' ERROR POLICY
'   Lets errors reach the form, which ends the pick without a choice
'
' DEPENDENCIES
'   M_ModalPick_Close
'
' NOTES
'   Before 1900 the time of a date counts away from zero, so there the time is
'   subtracted
'
' Author: Daniele Penza
' Updated: 2027-01-03
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Dim TimeOfDay       As Date         'Time to add to the day

'-------------------------------------------------------------------------------
' BUILD THE RESULT
'-------------------------------------------------------------------------------
    'Start with the day alone
        mDP_ModalChoice = VBA.DateSerial( _
            VBA.Year(ChosenDate), _
            VBA.Month(ChosenDate), _
            VBA.Day(ChosenDate))
    'Add the time when the caller asked for it
        If mDP_ModalIncludeTime Then
            TimeOfDay = VBA.IIf(mDP_ModalHasTime, mDP_ModalTimeOfDay, VBA.Time)
            If mDP_ModalChoice < 0 Then
                mDP_ModalChoice = mDP_ModalChoice - TimeOfDay
            Else
                mDP_ModalChoice = mDP_ModalChoice + TimeOfDay
            End If
        End If

'-------------------------------------------------------------------------------
' END THE PICK
'-------------------------------------------------------------------------------
    'Mark the choice and close the form
        mDP_ModalHasChoice = True
        M_ModalPick_Close

End Sub

Public Sub M_ModalPick_ChooseNow()

'
'-------------------------------------------------------------------------------
'                           CHOOSE THE CURRENT MOMENT
'-------------------------------------------------------------------------------
' PURPOSE
'   Stores the current date, with the current time when wanted, and ends the
'   pick
'
' WHY THIS EXISTS
'   The Now button means this moment, whatever time the initial value had
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Keeps the current date and time, or the date alone when the caller did not
'   ask for the time. Then closes the form
'
' ERROR POLICY
'   Lets errors reach the form, which ends the pick without a choice
'
' DEPENDENCIES
'   M_ModalPick_Close
'
' NOTES
'   None
'
' Author: Daniele Penza
' Updated: 2027-01-03
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' END THE PICK
'-------------------------------------------------------------------------------
    'Keep the date and time, or the date alone
        If mDP_ModalIncludeTime Then
            mDP_ModalChoice = VBA.Now
        Else
            mDP_ModalChoice = VBA.Date
        End If
    'Mark the choice and close the form
        mDP_ModalHasChoice = True
        M_ModalPick_Close

End Sub

Public Sub M_ModalPick_Close()

'
'-------------------------------------------------------------------------------
'                             CLOSE THE MODAL FORM
'-------------------------------------------------------------------------------
' PURPOSE
'   Closes the form of the open pick
'
' WHY THIS EXISTS
'   Code that waits for a modal form goes on when the form is hidden
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Hides the form. Without a choice before it, the call returns False
'
' ERROR POLICY
'   Never raises
'
' DEPENDENCIES
'   UF_DatePicker
'
' NOTES
'   The form is hidden and not unloaded, because one of its own events is still
'   running. DP_TryPickDate_Impl unloads it
'
' Author: Daniele Penza
' Updated: 2027-01-03
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
    'A form that is already gone needs no closing
        On Error Resume Next

'-------------------------------------------------------------------------------
' HIDE THE FORM
'-------------------------------------------------------------------------------
    'Hide the instance of this pick
        If Not mDP_ModalForm Is Nothing Then mDP_ModalForm.Hide
    'Clear any suppressed error
        Err.Clear
        On Error GoTo 0

End Sub

Public Sub M_ModalPick_Fail( _
    ByVal ErrorSource As String, _
    ByVal ErrorNumber As Long, _
    ByVal ErrorDescription As String)
'
'-------------------------------------------------------------------------------
'                          END THE PICK AFTER AN ERROR
'-------------------------------------------------------------------------------
' PURPOSE
'   Ends the pick without a choice after an error in the form
'
' WHY THIS EXISTS
'   An error in an event of the form has no caller to reach. Without this step
'   it would stop the user's code with a run-time error box
'
' INPUTS
'   ErrorSource
'     Procedure and step that failed
'
'   ErrorNumber
'     Number of the error
'
'   ErrorDescription
'     Text of the error
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Writes the error to the Immediate window, drops a choice and closes the form
'
' ERROR POLICY
'   Never raises
'
' DEPENDENCIES
'   M_ModalPick_Close
'
' NOTES
'   None
'
' Author: Daniele Penza
' Updated: 2027-01-03
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' REPORT THE ERROR
'-------------------------------------------------------------------------------
    'Write the diagnostic
        Debug.Print "DP_TryPickDate | Error=" & VBA.CStr(ErrorNumber) & _
            " | Source=" & ErrorSource & _
            " | " & ErrorDescription

'-------------------------------------------------------------------------------
' END THE PICK
'-------------------------------------------------------------------------------
    'Return False to the caller
        mDP_ModalHasChoice = False
        M_ModalPick_Close

End Sub

Public Sub M_ModalPick_Test_SetProbe(ByVal MacroName As String)

'
'-------------------------------------------------------------------------------
'                              SET THE TEST PROBE
'-------------------------------------------------------------------------------
' PURPOSE
'   Names the macro that runs once when the next modal form is shown
'
' WHY THIS EXISTS
'   The code that calls a modal form waits for it, so a test needs another way
'   to act on the form
'
' INPUTS
'   MacroName
'     Workbook-qualified macro without arguments, or an empty text for none
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Stores the name for the next pick only
'
' ERROR POLICY
'   None
'
' DEPENDENCIES
'   None
'
' NOTES
'   Test-only. Production code never sets a probe
'
' Author: Daniele Penza
' Updated: 2027-01-03
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' STORE THE PROBE
'-------------------------------------------------------------------------------
    'Keep the name for the next pick
        mDP_ModalTestProbe = MacroName

End Sub

Public Sub M_ModalPick_RunTestProbe()

'
'-------------------------------------------------------------------------------
'                              RUN THE TEST PROBE
'-------------------------------------------------------------------------------
' PURPOSE
'   Runs the macro a test set for this pick
'
' WHY THIS EXISTS
'   It is called when the form is on screen, the only moment a test can act on
'   it
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Does nothing without a probe. Forgets the name first, so the macro runs once
'
' ERROR POLICY
'   Lets the error of the macro reach the form, which ends the pick without a
'   choice
'
' DEPENDENCIES
'   Excel.Application.Run
'
' NOTES
'   UserForm_Activate of the modal instance calls it as its last step
'
' Author: Daniele Penza
' Updated: 2027-01-03
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Dim MacroName       As String       'Macro of this pick

'-------------------------------------------------------------------------------
' RUN THE PROBE
'-------------------------------------------------------------------------------
    'Take the name and run the macro when there is one
        MacroName = mDP_ModalTestProbe
        mDP_ModalTestProbe = VBA.vbNullString
        If VBA.LenB(MacroName) > 0 Then Excel.Application.Run MacroName

End Sub

Public Function M_ModalPick_Test_Form() As Object

'
'-------------------------------------------------------------------------------
'                              GET THE MODAL FORM
'-------------------------------------------------------------------------------
' PURPOSE
'   Returns the form instance of the open pick
'
' WHY THIS EXISTS
'   A test has to act on this instance, and an open picker has the same name
'
' INPUTS
'   None
'
' RETURNS
'   The form instance, or Nothing when no pick is open
'
' BEHAVIOR
'   Returns the reference of this module
'
' ERROR POLICY
'   None
'
' DEPENDENCIES
'   None
'
' NOTES
'   Test-only
'
' Author: Daniele Penza
' Updated: 2027-01-03
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' RETURN VALUE
'-------------------------------------------------------------------------------
    'Return the instance
        Set M_ModalPick_Test_Form = mDP_ModalForm

End Function
