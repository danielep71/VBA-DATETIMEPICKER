VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "cDatePickerKeyHook"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

'
'-------------------------------------------------------------------------------
' CLASS: cDatePickerKeyHook
'-------------------------------------------------------------------------------
' PURPOSE
'   Sends the keys pressed in one runtime-created control to the DatePicker
'   UserForm
'
' WHY THIS EXISTS
'   MSForms raises UserForm_KeyDown only while no control has the focus. A check
'   box, the ComboBox or a panel that has it receives the keys instead, so
'   without this class Escape and the other keys stop working there (#29)
'
' INPUTS
'   None at class level
'
' RETURNS
'   Nothing at class level
'
' BEHAVIOR
'   Initialize connects one CheckBox, ComboBox, Frame or MultiPage. Each key
'   pressed in it goes to UF_Form_HandleKey of the owner form; a key the form
'   handles is consumed, any other key keeps its normal effect in the control
'
' ERROR POLICY
'   Initialize raises when it runs twice, when a reference is missing or when
'   the control type is not supported. An error of the owner form reaches the
'   caller with the control name in its source. Termination suppresses errors
'
' DEPENDENCIES
'   MSForms.CheckBox
'   MSForms.ComboBox
'   MSForms.Frame
'   MSForms.MultiPage
'   UF_Form_HandleKey on the owner form, reached late-bound
'
' NOTES
'   The owner form stores each instance in a Collection. Otherwise it is
'   destroyed and its events stop
'
'   MSForms does not pass a key from a control to its container, so a key
'   reaches one hook only
'
' UPDATED
'   2027-01-02
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' PRIVATE CONSTANTS
'-------------------------------------------------------------------------------
    Private Const DP_ERR_ALREADY_INIT   As Long = 512               'Hook already initialized
    Private Const DP_ERR_NO_OWNER       As Long = 513               'OwnerForm is Nothing
    Private Const DP_ERR_NO_CONTROL     As Long = 514               'TargetControl is Nothing
    Private Const DP_ERR_BAD_CONTROL    As Long = 515               'Unsupported control type

'-------------------------------------------------------------------------------
' PRIVATE VARIABLES
'-------------------------------------------------------------------------------
    Private WithEvents mCheckBox        As MSForms.CheckBox         'Hooked check box
Attribute mCheckBox.VB_VarHelpID = -1
    Private WithEvents mComboBox        As MSForms.ComboBox         'Hooked ComboBox
Attribute mComboBox.VB_VarHelpID = -1
    Private WithEvents mFrame           As MSForms.Frame            'Hooked panel
Attribute mFrame.VB_VarHelpID = -1
    Private WithEvents mMultiPage       As MSForms.MultiPage        'Hooked MultiPage
Attribute mMultiPage.VB_VarHelpID = -1

    Private mOwnerForm                  As Object                   'UserForm that handles the keys
    Private mControlName                As String                   'Name of the hooked control
    Private mIsInitialized              As Boolean                  'True after successful initialization


'
'-------------------------------------------------------------------------------
'
'                                INITIALIZATION
'
'-------------------------------------------------------------------------------
'

Public Sub Initialize( _
    ByVal OwnerForm As Object, _
    ByVal TargetControl As Object)
'
'-------------------------------------------------------------------------------
'                                  INITIALIZE
'-------------------------------------------------------------------------------
' PURPOSE
'   Connects one control to the owner form
'
' WHY THIS EXISTS
'   The settings controls and the panels are created at runtime, so the form
'   cannot declare their event procedures
'
' INPUTS
'   OwnerForm
'     UserForm that declares UF_Form_HandleKey
'
'   TargetControl
'     CheckBox, ComboBox, Frame or MultiPage to hook
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Checks both references, stores the control in the variable of its type and
'   marks the hook as initialized
'
' ERROR POLICY
'   Raises a descriptive error when the hook is already initialized, when a
'   reference is missing or when the control type is not supported
'
' DEPENDENCIES
'   MSForms.CheckBox, MSForms.ComboBox, MSForms.Frame, MSForms.MultiPage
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
    Const PROC_NAME         As String = "cDatePickerKeyHook.Initialize"

'-------------------------------------------------------------------------------
' VALIDATE INPUTS
'-------------------------------------------------------------------------------
    'Reject a second initialization
        If mIsInitialized Then
            Err.Raise vbObjectError + DP_ERR_ALREADY_INIT, PROC_NAME, _
                "Key hook is already initialized"
        End If
    'Reject a missing owner form
        If OwnerForm Is Nothing Then
            Err.Raise vbObjectError + DP_ERR_NO_OWNER, PROC_NAME, _
                "OwnerForm cannot be Nothing"
        End If
    'Reject a missing control
        If TargetControl Is Nothing Then
            Err.Raise vbObjectError + DP_ERR_NO_CONTROL, PROC_NAME, _
                "TargetControl cannot be Nothing"
        End If

'-------------------------------------------------------------------------------
' STORE REFERENCES
'-------------------------------------------------------------------------------
    'Connect the events of the control type
        Select Case VBA.TypeName(TargetControl)
            Case "CheckBox"
                Set mCheckBox = TargetControl
            Case "ComboBox"
                Set mComboBox = TargetControl
            Case "Frame"
                Set mFrame = TargetControl
            Case "MultiPage"
                Set mMultiPage = TargetControl
            Case Else
                Err.Raise vbObjectError + DP_ERR_BAD_CONTROL, PROC_NAME, _
                    "Unsupported control type '" & VBA.TypeName(TargetControl) & "'"
        End Select
    'Store the owner form and the control name
        Set mOwnerForm = OwnerForm
        mControlName = TargetControl.Name
    'Mark the hook as ready
        mIsInitialized = True

End Sub

'
'-------------------------------------------------------------------------------
'
'                                 EVENT ROUTING
'
'-------------------------------------------------------------------------------
'

Private Sub mCheckBox_KeyDown( _
    ByVal KeyCode As MSForms.ReturnInteger, _
    ByVal Shift As Integer)
'
'-------------------------------------------------------------------------------
'                              CHECK BOX KEY DOWN
'-------------------------------------------------------------------------------
' PURPOSE
'   Sends a key pressed in the hooked check box to the owner form
'
' WHY THIS EXISTS
'   The form does not see the keys while the check box has the focus
'
' INPUTS
'   KeyCode
'     Pressed key code; set to 0 when the form handled the key
'
'   Shift
'     MSForms modifier mask
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Calls RouteKey and consumes the key when the form handled it
'
' ERROR POLICY
'   Errors of RouteKey reach MSForms
'
' DEPENDENCIES
'   RouteKey
'
' NOTES
'   None
'
' Author: Daniele Penza
' Updated: 2027-01-02
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' ROUTE KEY
'-------------------------------------------------------------------------------
    'Consume the key when the form handled it
        If RouteKey(KeyCode.Value, Shift) Then KeyCode = 0

End Sub

Private Sub mComboBox_KeyDown( _
    ByVal KeyCode As MSForms.ReturnInteger, _
    ByVal Shift As Integer)
'
'-------------------------------------------------------------------------------
'                               COMBOBOX KEY DOWN
'-------------------------------------------------------------------------------
' PURPOSE
'   Sends a key pressed in the hooked ComboBox to the owner form
'
' WHY THIS EXISTS
'   The form does not see the keys while the ComboBox has the focus
'
' INPUTS
'   KeyCode
'     Pressed key code; set to 0 when the form handled the key
'
'   Shift
'     MSForms modifier mask
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Calls RouteKey and consumes the key when the form handled it
'
' ERROR POLICY
'   Errors of RouteKey reach MSForms
'
' DEPENDENCIES
'   RouteKey
'
' NOTES
'   None
'
' Author: Daniele Penza
' Updated: 2027-01-02
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' ROUTE KEY
'-------------------------------------------------------------------------------
    'Consume the key when the form handled it
        If RouteKey(KeyCode.Value, Shift) Then KeyCode = 0

End Sub

Private Sub mFrame_KeyDown( _
    ByVal KeyCode As MSForms.ReturnInteger, _
    ByVal Shift As Integer)
'
'-------------------------------------------------------------------------------
'                                PANEL KEY DOWN
'-------------------------------------------------------------------------------
' PURPOSE
'   Sends a key pressed in the hooked panel to the owner form
'
' WHY THIS EXISTS
'   The form does not see the keys while the panel has the focus
'
' INPUTS
'   KeyCode
'     Pressed key code; set to 0 when the form handled the key
'
'   Shift
'     MSForms modifier mask
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Calls RouteKey and consumes the key when the form handled it
'
' ERROR POLICY
'   Errors of RouteKey reach MSForms
'
' DEPENDENCIES
'   RouteKey
'
' NOTES
'   None
'
' Author: Daniele Penza
' Updated: 2027-01-02
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' ROUTE KEY
'-------------------------------------------------------------------------------
    'Consume the key when the form handled it
        If RouteKey(KeyCode.Value, Shift) Then KeyCode = 0

End Sub

Private Sub mMultiPage_KeyDown( _
    ByVal KeyCode As MSForms.ReturnInteger, _
    ByVal Shift As Integer)
'
'-------------------------------------------------------------------------------
'                              MULTIPAGE KEY DOWN
'-------------------------------------------------------------------------------
' PURPOSE
'   Sends a key pressed in the hooked MultiPage to the owner form
'
' WHY THIS EXISTS
'   The form does not see the keys while the MultiPage has the focus
'
' INPUTS
'   KeyCode
'     Pressed key code; set to 0 when the form handled the key
'
'   Shift
'     MSForms modifier mask
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Calls RouteKey and consumes the key when the form handled it
'
' ERROR POLICY
'   Errors of RouteKey reach MSForms
'
' DEPENDENCIES
'   RouteKey
'
' NOTES
'   None
'
' Author: Daniele Penza
' Updated: 2027-01-02
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' ROUTE KEY
'-------------------------------------------------------------------------------
    'Consume the key when the form handled it
        If RouteKey(KeyCode.Value, Shift) Then KeyCode = 0

End Sub

Private Function RouteKey( _
    ByVal KeyCode As Long, _
    ByVal Shift As Integer) As Boolean
'
'-------------------------------------------------------------------------------
'                                   ROUTE KEY
'-------------------------------------------------------------------------------
' PURPOSE
'   Asks the owner form to handle one key
'
' WHY THIS EXISTS
'   Keeps the four event procedures to one statement each
'
' INPUTS
'   KeyCode
'     Pressed key code
'
'   Shift
'     MSForms modifier mask
'
' RETURNS
'   True when the form handled the key
'
' BEHAVIOR
'   Passes the key and the name of the control to UF_Form_HandleKey
'
' ERROR POLICY
'   Raises the error of the form again, keeps its number and adds the control
'   name to the source
'
' DEPENDENCIES
'   UF_Form_HandleKey on the owner form
'
' NOTES
'   The key may unload the form. Nothing of this instance is read after the
'   call returns
'
' Author: Daniele Penza
' Updated: 2027-01-02
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME         As String = "cDatePickerKeyHook.RouteKey"

    Dim RoutedOwnerForm     As Object       'Owner form snapshot
    Dim RoutedControlName   As String       'Control name snapshot
    Dim ErrorNumber         As Long         'Captured error number
    Dim ErrorDescription    As String       'Captured error description

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
    'Exit when the hook is not ready
        If Not mIsInitialized Then Exit Function
        If mOwnerForm Is Nothing Then Exit Function
    'Keep the references the call and its error report need
        Set RoutedOwnerForm = mOwnerForm
        RoutedControlName = mControlName
    'Enable controlled error handling
        On Error GoTo ErrorHandler

'-------------------------------------------------------------------------------
' ROUTE KEY
'-------------------------------------------------------------------------------
    'Let the form handle the key
        RouteKey = RoutedOwnerForm.UF_Form_HandleKey(KeyCode, Shift, RoutedControlName)

'-------------------------------------------------------------------------------
' EXIT PROCEDURE
'-------------------------------------------------------------------------------
    'Release the snapshot
        Set RoutedOwnerForm = Nothing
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
    'Release the snapshot
        Set RoutedOwnerForm = Nothing
    'Raise the error again with the control in its source
        Err.Raise ErrorNumber, PROC_NAME & " | Control=" & RoutedControlName, _
            ErrorDescription

End Function

'
'-------------------------------------------------------------------------------
'
'                                  LIFECYCLE
'
'-------------------------------------------------------------------------------
'

Private Sub Class_Terminate()

'
'-------------------------------------------------------------------------------
'                                CLASS TERMINATE
'-------------------------------------------------------------------------------
' PURPOSE
'   Releases the control and the owner form
'
' WHY THIS EXISTS
'   The form holds the hook and the hook holds the form; releasing the
'   references breaks the cycle
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Clears every reference and the initialization flag
'
' ERROR POLICY
'   Suppresses cleanup errors
'
' DEPENDENCIES
'   None
'
' NOTES
'   None
'
' Author: Daniele Penza
' Updated: 2027-01-02
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' RELEASE REFERENCES
'-------------------------------------------------------------------------------
    'Suppress cleanup errors
        On Error Resume Next
    'Release the hooked control
        Set mCheckBox = Nothing
        Set mComboBox = Nothing
        Set mFrame = Nothing
        Set mMultiPage = Nothing
    'Release the owner form
        Set mOwnerForm = Nothing
    'Clear the state
        mControlName = VBA.vbNullString
        mIsInitialized = False
    'Restore normal error handling
        On Error GoTo 0

End Sub
