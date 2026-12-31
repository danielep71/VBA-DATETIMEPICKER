Attribute VB_Name = "M_cDP_Test"

Option Explicit

'
'===============================================================================
' MODULE: M_cDP_Test
'===============================================================================
' PURPOSE
'   Runs the regression harness for the VBA DatePicker project
'
' WHY THIS EXISTS
'   The DatePicker spans persisted settings, manager event orchestration,
'   worksheet write-back, UserForm bridge state, optional context-menu access,
'   optional keyboard shortcut access, optional in-grid worksheet shapes, and
'   optional WinAPI-dependent UI behavior
'
'   This module is the harness's only public surface: the macros an operator
'   runs and the callbacks Application.Run resolves. The suites and the shared
'   harness code live in Option Private Module modules, so only the intended
'   runner macros appear in the Alt+F8 macro list (#61)
'
' INPUTS
'   None at module level
'
' RETURNS
'   Nothing at module level
'
' BEHAVIOR
'   Runs grouped regression suites and writes results to:
'     - the Immediate Window
'     - a worksheet named TST_DP_RESULTS
'
'   Creates and deletes a scratch worksheet named TST_DP_SCRATCH
'
'   Captures and restores DatePicker settings, transient DatePicker state, and
'   selected Excel Application state before and after each run
'
' ERROR POLICY
'   Individual assertion failures are recorded and the run continues
'
'   Suite-level failures are recorded by TST_DP_RunSuiteSafe and the harness
'   continues with the next suite
'
'   A fatal harness failure is recorded, cleanup is attempted, and the original
'   error is re-raised to the caller
'
' DEPENDENCIES
'   M_cDP_TestSupport
'     run engine, suite registry, result recording and shared helpers
'   M_cDP_TestSettings
'     environment, settings, date-policy, holiday-policy and caption suites
'   M_cDP_TestUI
'     calendar grid, form key, form layout, settings panel, form bridge, date
'     selection and UI smoke suites
'   M_cDP_TestWriteBack
'     worksheet write-back suites
'   M_cDP_TestRuntime
'     manager, lifecycle, lease, admission, repair, timer and pre-create suites
'   M_cDP_TestIntegrations
'     grid icon, context menu, Ribbon and callback-resolution suites
'   M_cDP_TestWindow
'     Application state and window suites
'   M_cDP_TestCoexistence
'     suite with real copies of the DatePicker, side by side
'   M_cDP_TestModalPick
'     suite of the modal picker that returns a date
'   M_DatePicker
'   M_DP_Core
'   M_DP_Lease
'   M_DP_Runtime
'   M_DP_Picker
'   M_DP_FormBridge
'   M_DP_DateGrid
'   M_DP_FormKeys
'   M_DP_FormLayout
'   M_DP_SettingsPanel
'   cDatePickerManager
'   UF_DatePicker
'   Excel object model
'
' NOTES
'   Before running the harness, the DatePicker project must compile without
'   errors
'
'   TST_DP_RunAll runs all non-disruptive suites without opening UF_DatePicker
'
'   TST_DP_RunAll_WithUISmoke additionally opens and closes UF_DatePicker as a
'   minimal visual lifecycle check
'
'   TST_DP_RunSuites runs only the named suites, with the same setup and
'   teardown. It takes an argument, so it is run from the Immediate window
'
'   TST_DP_HolidayCallback, TST_DP_HolidayCallbackNonBoolean,
'   TST_DP_HolidayCallbackError, TST_DP_DemoProbeAnswersFalse, TST_DP_PeerCall,
'   TST_DP_ModalProbe, TST_DP_ModalCall and TST_DP_DoubleClickCallback must
'   remain Public in this module, which is not Option Private Module, so
'   Application.Run can resolve them. TST_DP_QualifiedMacroName qualifies the
'   first four and the last one with this module name
'
'   On Error state belongs to the procedure in which the statement executes. A
'   called routine cannot arm, disarm or replace the handler of the procedure
'   that called it, whatever it does to its own
'
'   A suite therefore re-arms On Error GoTo SuiteFail only where the suite
'   procedure itself changed its own error mode, never because of what a
'   production routine does internally
'
'   TST_DP_RunSuite_HarnessSelfCheck proves both halves of that rule, so a
'   regression restores the correct model instead of the assumption
'
'   The write-back routines are Functions returning DP_WriteResult. Bare calls
'   still compile and are kept where the outcome is not asserted, so the suite
'   covers both call forms.
'
'   The harness needs src/ only. The demo-builder suites, DemoFastMode and
'   DemoBuilder, live in demo/test/M_DEMO_TEST.bas and run when that module is
'   imported; the harness reaches them by name (#35). TST_DP_GetScratchSheet
'   and the assertion helpers they call are Public in M_cDP_TestSupport for that
'   reason
'
' UPDATED
'   2027-01-04
'===============================================================================


'
'-------------------------------------------------------------------------------
'
'                              PUBLIC ENTRY POINTS
'
'-------------------------------------------------------------------------------
'

Public Sub TST_DP_RunAll()

'
'-------------------------------------------------------------------------------
'                           RUN ALL REGRESSION TESTS
'-------------------------------------------------------------------------------
' PURPOSE
'   Runs the full non-disruptive DatePicker regression pack
'
' WHY THIS EXISTS
'   This is the standard regression entry point for development and release
'   validation checks that do not require UF_DatePicker to be opened
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Runs every registered suite except UISmoke without opening UF_DatePicker.
'   The demo suites run when demo/test/M_DEMO_TEST.bas is imported
'
' ERROR POLICY
'   Delegates setup reporting, fatal handling and cleanup to TST_DP_RunPack
'
' DEPENDENCIES
'   TST_DP_RunPack
'
' NOTES
'   Use TST_DP_RunAll_WithUISmoke when a brief UF_DatePicker open/close check
'   is also needed, and TST_DP_RunSuites to run chosen suites on their own
'
'   The suite list is TST_DP_SuiteRegistry in M_cDP_TestSupport
'
' Author: Daniele Penza
' Updated: 2026-12-08
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' RUN PACK
'-------------------------------------------------------------------------------
    'Run the standard non-disruptive regression pack without UI smoke
        TST_DP_RunPack False, False, VBA.vbNullString, "TST_DP_RunAll"

End Sub

Public Sub TST_DP_RunAll_WithUISmoke()

'
'-------------------------------------------------------------------------------
'                             RUN ALL WITH UI SMOKE
'-------------------------------------------------------------------------------
' PURPOSE
'   Runs the full DatePicker regression pack including a UF_DatePicker smoke
'   test
'
' WHY THIS EXISTS
'   UI smoke testing is useful before a release but briefly opens UF_DatePicker
'   and is therefore separated from the default regression run
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Runs every registered suite and then opens / closes UF_DatePicker as a
'   minimal visual lifecycle check
'
' ERROR POLICY
'   Delegates setup reporting, fatal handling and cleanup to TST_DP_RunPack
'
' DEPENDENCIES
'   TST_DP_RunPack
'
' NOTES
'   This routine is intentionally a distinct Public macro so it can be run
'   separately from the Macro dialog
'
' Author: Daniele Penza
' Updated: 2026-12-08
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' RUN PACK
'-------------------------------------------------------------------------------
    'Run the regression pack with the UI smoke suite included
        TST_DP_RunPack True, False, VBA.vbNullString, "TST_DP_RunAll_WithUISmoke"

End Sub

Public Sub TST_DP_RunSuites(ByVal SuiteNames As String)

'
'-------------------------------------------------------------------------------
'                              RUN SELECTED SUITES
'-------------------------------------------------------------------------------
' PURPOSE
'   Runs only the named regression suites, with the setup and teardown of a
'   full regression run
'
' WHY THIS EXISTS
'   A failing suite can be re-run and debugged on its own instead of repeating
'   the whole pack, while the run keeps preflight, cleanup verification and the
'   result sheet of a full run
'
' INPUTS
'   SuiteNames
'     Comma-separated suite names as registered in TST_DP_SuiteRegistry, for
'     example "WriteBack, AreaWriteBack". Matching ignores case and the spaces
'     around each name
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Runs the selected suites in registration order, each once. UISmoke runs
'   only when it is named. A demo suite needs demo/test/M_DEMO_TEST.bas
'
' ERROR POLICY
'   An empty selection, an unknown name, or a demo suite whose package is not
'   imported is recorded as a FAIL row, so the run cannot pass without running
'   what was asked. Setup, fatal and cleanup handling are those of
'   TST_DP_RunPack
'
' DEPENDENCIES
'   TST_DP_RunPack
'
' NOTES
'   It takes an argument, so it is not listed in the Alt+F8 macro dialog. Run
'   it from the Immediate window:
'
'       TST_DP_RunSuites "WriteBack, AreaWriteBack"
'
'   A selective run is a diagnostic, not release evidence. Certification runs
'   TST_DP_RunAll and TST_DP_RunAll_WithUISmoke
'
' Author: Daniele Penza
' Updated: 2026-12-08
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' RUN SELECTION
'-------------------------------------------------------------------------------
    'Run the named suites with the full setup and teardown
        TST_DP_RunPack False, True, SuiteNames, "TST_DP_RunSuites"

End Sub

Public Sub TST_DP_ReportEnvironment()

'
'-------------------------------------------------------------------------------
'                              REPORT ENVIRONMENT
'-------------------------------------------------------------------------------
' PURPOSE
'   Prints the host workbook conditions that decide whether the harness can set
'   itself up
'
' WHY THIS EXISTS
'   Lets the operator inspect those conditions from the Immediate window when a
'   run fails during setup, without starting another run
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Resolves the host exactly as a run does, prints its description, then
'   releases the host reference. It writes nothing to the workbook
'
' ERROR POLICY
'   Never raises. Diagnostic errors are suppressed and cleared
'
' DEPENDENCIES
'   TST_DP_PrintEnvironment
'
' NOTES
'   Run it from the Immediate window:
'
'       TST_DP_ReportEnvironment
'
' Author: Daniele Penza
' Updated: 2026-12-08
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' REPORT
'-------------------------------------------------------------------------------
    'Print the host workbook conditions
        TST_DP_PrintEnvironment

End Sub

'
'-------------------------------------------------------------------------------
'
'                             PUBLIC CALLBACK STUBS
'
'-------------------------------------------------------------------------------
'

Public Function TST_DP_HolidayCallback(ByVal CandidateDate As Date) As Boolean

'
'-------------------------------------------------------------------------------
'                             TEST HOLIDAY CALLBACK
'-------------------------------------------------------------------------------
' PURPOSE
'   Provides a deterministic Boolean holiday callback for regression tests
'
' WHY THIS EXISTS
'   M_HolidayPolicy_IsHolidayDate dispatches user callbacks through
'   Application.Run and requires a stable Public callback target during
'   regression
'
' INPUTS
'   CandidateDate
'     Candidate date supplied by the DatePicker holiday policy
'
' RETURNS
'   True only for 1 January 2026; False for all other dates
'
' BEHAVIOR
'   Compares the date-only component of CandidateDate to 1 January 2026
'
' ERROR POLICY
'   Does not raise intentional errors
'
' DEPENDENCIES
'   None
'
' NOTES
'   This function must remain Public so Application.Run can resolve it
'
' Author: Daniele Penza
' Updated: 2026-05-14
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' RETURN RESULT
'-------------------------------------------------------------------------------
    'Return True only for the deterministic test holiday date
        TST_DP_HolidayCallback = _
            (VBA.DateValue(CandidateDate) = VBA.DateSerial(2026, 1, 1))

End Function

Public Function TST_DP_HolidayCallbackNonBoolean(ByVal CandidateDate As Date) As String

'
'-------------------------------------------------------------------------------
'                       TEST NON-BOOLEAN HOLIDAY CALLBACK
'-------------------------------------------------------------------------------
' PURPOSE
'   Provides a non-Boolean callback result for holiday policy regression tests
'
' WHY THIS EXISTS
'   M_HolidayPolicy_IsHolidayDate should ignore callback results that are not
'   explicitly Boolean and return False rather than coercing a truthy string
'
' INPUTS
'   CandidateDate
'     Candidate date supplied by the DatePicker holiday policy
'
' RETURNS
'   String value "TRUE" deliberately
'
' BEHAVIOR
'   Returns a String rather than a Boolean to verify that the policy does not
'   coerce the return value
'
' ERROR POLICY
'   Does not raise intentional errors
'
' DEPENDENCIES
'   None
'
' NOTES
'   CandidateDate is intentionally unused
'
'   This function must remain Public so Application.Run can resolve it
'
' Author: Daniele Penza
' Updated: 2026-05-14
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' RETURN NON-BOOLEAN RESULT
'-------------------------------------------------------------------------------
    'Return a non-Boolean value deliberately to verify policy rejection
        TST_DP_HolidayCallbackNonBoolean = "TRUE"

End Function

Public Function TST_DP_HolidayCallbackError(ByVal CandidateDate As Date) As Variant

'
'-------------------------------------------------------------------------------
'                       TEST ERROR-VALUE HOLIDAY CALLBACK
'-------------------------------------------------------------------------------
' PURPOSE
'   Provides an Excel error value for holiday policy regression tests
'
' WHY THIS EXISTS
'   M_HolidayPolicy_IsHolidayDate should ignore callback results that are Excel
'   error values and return False rather than treating the error as a holiday
'
' INPUTS
'   CandidateDate
'     Candidate date supplied by the DatePicker holiday policy
'
' RETURNS
'   CVErr(xlErrValue) deliberately
'
' BEHAVIOR
'   Returns an Excel error value without raising a VBA runtime error
'
' ERROR POLICY
'   Does not raise intentional runtime errors
'
' DEPENDENCIES
'   CVErr
'   xlErrValue
'
' NOTES
'   CandidateDate is intentionally unused
'
'   This function must remain Public so Application.Run can resolve it
'
' Author: Daniele Penza
' Updated: 2026-05-14
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' RETURN ERROR VALUE
'-------------------------------------------------------------------------------
    'Return an Excel error value deliberately to verify policy rejection
        TST_DP_HolidayCallbackError = CVErr(xlErrValue)

End Function

Public Function TST_DP_DemoProbeAnswersFalse() As Boolean

'
'-------------------------------------------------------------------------------
'                     TEST DEMO PROBE THAT DENIES THE DEMO
'-------------------------------------------------------------------------------
' PURPOSE
'   Stands in for the demo package's probe and answers False
'
' WHY THIS EXISTS
'   M_DemoSheet_RequireDemoPackage accepts only a probe that runs and answers
'   True (#86). This function lets the RibbonDemo suite prove that a probe that
'   runs but answers anything else is read as a missing demo package
'
' INPUTS
'   None
'
' RETURNS
'   False
'
' BEHAVIOR
'   Returns False and does nothing else
'
' ERROR POLICY
'   None
'
' DEPENDENCIES
'   None
'
' NOTES
'   Must remain Public so Application.Run can resolve it
'
' Author: Daniele Penza
' Updated: 2026-12-05
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' RETURN VALUE
'-------------------------------------------------------------------------------
    'Deny that the demo package is installed
        TST_DP_DemoProbeAnswersFalse = False

End Function

Public Function TST_DP_PeerCall(ByVal ActionName As String) As String

'
'-------------------------------------------------------------------------------
'                      ANSWER ANOTHER COPY OF THIS PROJECT
'-------------------------------------------------------------------------------
' PURPOSE
'   Runs one test action in this copy and answers with text
'
' WHY THIS EXISTS
'   The TwoProviders suite runs in one VBA project and drives another. Excel
'   reaches a procedure of another project only by name, and only in this module
'   is the harness open to other projects
'
' INPUTS
'   ActionName
'     Action of TST_DP_Coexistence_RunPeerAction
'
' RETURNS
'   The answer of the action. A failed action answers with a text that starts
'   with ERROR
'
' BEHAVIOR
'   Passes the call on and does nothing else
'
' ERROR POLICY
'   None. The called procedure never raises
'
' DEPENDENCIES
'   M_cDP_TestCoexistence.TST_DP_Coexistence_RunPeerAction
'
' NOTES
'   Must remain Public so Application.Run can resolve it. It takes an argument,
'   so the Alt+F8 macro list does not show it
'
' Author: Daniele Penza
' Updated: 2027-01-02
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' RETURN VALUE
'-------------------------------------------------------------------------------
    'Return the answer of the action
        TST_DP_PeerCall = TST_DP_Coexistence_RunPeerAction(ActionName)

End Function

Public Function TST_DP_ModalProbe() As Boolean

'
'-------------------------------------------------------------------------------
'                            ANSWER THE MODAL PICKER
'-------------------------------------------------------------------------------
' PURPOSE
'   Acts on the modal picker for the ModalPick suite
'
' WHY THIS EXISTS
'   The form runs the probe by name, and only in this module can Application.Run
'   find a procedure of the harness
'
' INPUTS
'   None
'
' RETURNS
'   Always True
'
' BEHAVIOR
'   Passes the call on and does nothing else
'
' ERROR POLICY
'   None. The called procedure never raises
'
' DEPENDENCIES
'   M_cDP_TestModalPick.TST_DP_ModalPick_RunProbe
'
' NOTES
'   Must remain Public so Application.Run can resolve it. It is a function, so
'   the Alt+F8 macro list does not show it
'
' Author: Daniele Penza
' Updated: 2027-01-03
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' RUN THE PROCEDURE
'-------------------------------------------------------------------------------
    'Pass the call on
        TST_DP_ModalPick_RunProbe
        TST_DP_ModalProbe = True

End Function

Public Function TST_DP_ModalCall() As Boolean

'
'-------------------------------------------------------------------------------
'                       ASK FOR A DATE FROM A MODAL FORM
'-------------------------------------------------------------------------------
' PURPOSE
'   Calls the modal picker for the form of the ModalPick suite
'
' WHY THIS EXISTS
'   That form is in another VBA project and reaches this one only by name
'
' INPUTS
'   None
'
' RETURNS
'   Always True
'
' BEHAVIOR
'   Passes the call on and does nothing else
'
' ERROR POLICY
'   None. The called procedure never raises
'
' DEPENDENCIES
'   M_cDP_TestModalPick.TST_DP_ModalPick_RunFromForm
'
' NOTES
'   Must remain Public so Application.Run can resolve it. It is a function, so
'   the Alt+F8 macro list does not show it
'
' Author: Daniele Penza
' Updated: 2027-01-03
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' RUN THE PROCEDURE
'-------------------------------------------------------------------------------
    'Pass the call on
        TST_DP_ModalPick_RunFromForm
        TST_DP_ModalCall = True

End Function

Public Function TST_DP_DoubleClickCallback(ByVal CandidateDate As Date) As Boolean

'
'-------------------------------------------------------------------------------
'                      DOUBLE-CLICK WHILE THE PICKER OPENS
'-------------------------------------------------------------------------------
' PURPOSE
'   Repeats a double-click from inside the opening picker
'
' WHY THIS EXISTS
'   The picker calls the holiday callback for every day it draws, which is the
'   only place where a test can act while the picker opens
'
' INPUTS
'   CandidateDate
'     Day the picker asks about
'
' RETURNS
'   Always False, so no day is a holiday
'
' BEHAVIOR
'   Passes the call on and does nothing else
'
' ERROR POLICY
'   None. The called procedure never raises
'
' DEPENDENCIES
'   M_cDP_TestIntegrations.TST_DP_DoubleClick_Reenter
'
' NOTES
'   Must remain Public so Application.Run can resolve it. It takes an argument,
'   so the Alt+F8 macro list does not show it
'
' Author: Daniele Penza
' Updated: 2027-01-04
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' RUN THE PROCEDURE
'-------------------------------------------------------------------------------
    'Pass the call on
        TST_DP_DoubleClick_Reenter
    'No day is a holiday
        TST_DP_DoubleClickCallback = False

End Function
