VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "cDatePickerLabelHook"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

'
'-------------------------------------------------------------------------------
' CLASS: cDatePickerLabelHook
'-------------------------------------------------------------------------------
' PURPOSE
'   cDatePickerLabelHook provides the lightweight WithEvents routing layer used
'   by the DatePicker UserForm to handle Click and MouseMove events for
'   runtime-created MSForms labels.
'
' WHY THIS EXISTS
'   Runtime-created MSForms labels do not expose normal UserForm event
'   procedures. A WithEvents class is required to capture their Click and
'   MouseMove events.
'
' INPUTS
'   None at class level
'
' RETURNS
'   Nothing at class level
'
' BEHAVIOR
'   Supports:
'     - optional click-action routing via a caller-supplied handler method name
'     - day-label hover routing
'     - header-label hover routing
'     - picker-panel item hover routing
'     - footer-label hover routing
'     - settings-panel label hover routing
'     - labels with no click behavior
'     - labels with no hover behavior
'
'   Initialize validates references, normalizes action / handler / hover names,
'   validates supported hover modes, checks a click binding against the label
'   action contract of M_DP_FormBridge, stores the target label and owner form,
'   and marks the hook as initialized only after all required setup succeeds.
'
'   Initialize deliberately does not probe owner-form methods with CallByName:
'   VBA cannot test for a method without calling it. A click handler and its
'   action are checked against the registry instead (#28); the methods are
'   called only when the corresponding event is actually routed.
'
' ERROR POLICY
'   Initialization raises descriptive runtime errors if:
'     - the hook is already initialized
'     - OwnerForm is Nothing
'     - TargetLabel is Nothing
'     - HoverMode is unsupported
'     - ActionName is supplied but ClickHandlerName is blank
'     - ActionName is supplied with a click handler or an action the label
'       action contract does not register
'
'   Click routing exits when no action is assigned. Otherwise it raises
'   diagnostic runtime errors if the hook is not initialized, if required
'   references are missing, or if the configured owner-form click handler fails.
'   The raised diagnostic keeps the inner error number and names the event,
'   label, member, action, inner source and inner description.
'
'   Hover and drag routing are best-effort and suppress errors so MouseMove and
'   MouseDown cannot interrupt UserForm interaction; a suppressed failure is
'   written to the Immediate window with the event, label and member.
'
'   Termination suppresses cleanup errors.
'
' DEPENDENCIES
'   MSForms.Label
'   M_DP_FormBridge (M_FormBridge_IsKnownClickHandler,
'   M_FormBridge_IsKnownLabelAction)
'
'   Expected public hover members on OwnerForm, resolved at hover-routing time:
'     - UF_DayCell_HoverApply
'     - UF_Header_HoverApply
'     - UF_PickerPanel_HoverApply
'     - UF_Footer_HoverApply
'     - UF_SettingsPanel_HoverApply
'
'   Expected public click member on OwnerForm, resolved at click-routing time:
'     - the method name supplied through ClickHandlerName
'     - default: UF_PickerPanel_HandleAction
'
' NOTES
'   Instances of this class must be stored in a module-level Collection in the
'   UserForm. Otherwise they are destroyed and events stop firing.
'
'   The owner form is stored as Object, so the click handler and the hover and
'   drag members are reached late-bound. tools/check_source.py checks that
'   UF_DatePicker declares each of them as a public method.
'
'   The optional HoverMode default is the literal string "NONE" rather than the
'   private class constant DP_HOVER_NONE because VBA can be fragile with
'   class-level constants in public optional-argument defaults.
'
'   mHoverMode is expected to contain a normalized uppercase value after
'   successful initialization.
'
'   mIsInitialized is set to True only after every reference and validation
'   step completes successfully. It is the authoritative hook-state flag.
'
'   The owning UserForm should release the hook collection during termination.
'
' UPDATED
'   2026-12-13
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' PRIVATE CONSTANTS
'-------------------------------------------------------------------------------
    Private Const DP_HOVER_NONE         As String = "NONE"      'No hover behavior
    Private Const DP_HOVER_DAY          As String = "DAY"       'Day-label hover behavior
    Private Const DP_HOVER_HEADER       As String = "HEADER"    'Header-label hover behavior
    Private Const DP_HOVER_PICKER       As String = "PICKER"    'Picker-panel hover behavior
    Private Const DP_HOVER_FOOTER       As String = "FOOTER"    'Footer-label hover behavior
    Private Const DP_HOVER_SETTINGS     As String = "SETTINGS"  'Settings-panel hover behavior

    'Error numbers - each procedure uses a distinct block to allow log filtering
    Private Const DP_ERR_ALREADY_INIT   As Long = 512           'Hook already initialized
    Private Const DP_ERR_NO_OWNER       As Long = 513           'OwnerForm is Nothing
    Private Const DP_ERR_NO_LABEL       As Long = 514           'TargetLabel is Nothing
    Private Const DP_ERR_BAD_HOVER      As Long = 515           'Unsupported hover mode
    Private Const DP_ERR_BAD_METHOD     As Long = 516           'Blank ClickHandlerName
    Private Const DP_ERR_BAD_HANDLER    As Long = 517           'Click handler not in the registry
    Private Const DP_ERR_BAD_ACTION     As Long = 518           'Click action not in the registry
    Private Const DP_ERR_CLICK_UNINIT   As Long = 520           'Click fired before initialization
    Private Const DP_ERR_CLICK_NO_OWNER As Long = 521           'OwnerForm lost during click

'-------------------------------------------------------------------------------
' PRIVATE VARIABLES
'-------------------------------------------------------------------------------
    Private WithEvents mLabel           As MSForms.Label        'Hooked runtime label
Attribute mLabel.VB_VarHelpID = -1

    Private mOwnerForm                  As Object               'Owner UserForm exposing expected routing methods
    Private mActionName                 As String               'Normalized click action name
    Private mClickHandlerName           As String               'Normalized owner-form click handler method name
    Private mHoverMode                  As String               'Normalized hover behavior mode
    Private mIsInitialized              As Boolean              'True after successful initialization

    Private mDragEnabled                As Boolean              'True when MouseDown should start UserForm drag


'
'-------------------------------------------------------------------------------
'
'                               PUBLIC PROPERTIES
'
'-------------------------------------------------------------------------------
'

Public Property Get IsInitialized() As Boolean

'
'-------------------------------------------------------------------------------
'                                IS INITIALIZED
'-------------------------------------------------------------------------------
' PURPOSE
'   Returns True when the hook has been successfully initialized and is ready
'   to route events
'
' WHY THIS EXISTS
'   The owning UserForm collection may need to verify hook state without
'   relying on object-reference checks alone
'
' INPUTS
'   None
'
' RETURNS
'   True when Initialize has completed successfully
'   False before initialization or after a failed initialization
'
' BEHAVIOR
'   Returns the private initialization flag directly
'
' ERROR POLICY
'   None
'
' DEPENDENCIES
'   None
'
' NOTES
'   mIsInitialized is set to True only at the final step of Initialize, after
'   all validation and reference storage has succeeded
'
' Author: Daniele Penza
' Updated: 2026-05-03
'-------------------------------------------------------------------------------

    IsInitialized = mIsInitialized

End Property

Public Property Get HoverMode() As String

'
'-------------------------------------------------------------------------------
'                                  HOVER MODE
'-------------------------------------------------------------------------------
' PURPOSE
'   Returns the normalized hover mode assigned to this hook
'
' WHY THIS EXISTS
'   Allows the owning UserForm to inspect hook state for diagnostics and
'   teardown logging without coupling to private internals
'
' INPUTS
'   None
'
' RETURNS
'   Normalized uppercase hover mode string (e.g. "DAY", "NONE")
'   Empty string when not initialized
'
' BEHAVIOR
'   Returns the stored normalized hover mode directly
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
' Updated: 2026-05-03
'-------------------------------------------------------------------------------

    HoverMode = mHoverMode

End Property

Public Property Get ActionName() As String

'
'-------------------------------------------------------------------------------
'                                  ACTION NAME
'-------------------------------------------------------------------------------
' PURPOSE
'   Returns the normalized click action name assigned to this hook
'
' WHY THIS EXISTS
'   Allows the owning UserForm to inspect hook state for diagnostics and
'   teardown logging without coupling to private internals
'
' INPUTS
'   None
'
' RETURNS
'   Normalized click action name, or empty string when no action is assigned
'
' BEHAVIOR
'   Returns the stored normalized action name directly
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
' Updated: 2026-05-03
'-------------------------------------------------------------------------------

    ActionName = mActionName

End Property

Public Property Get LabelName() As String

'
'-------------------------------------------------------------------------------
'                                  LABEL NAME
'-------------------------------------------------------------------------------
' PURPOSE
'   Returns the Name of the hooked MSForms.Label
'
' WHY THIS EXISTS
'   Allows the owning UserForm to log or identify the hook target without
'   holding a separate reference to the label
'
' INPUTS
'   None
'
' RETURNS
'   Label.Name string when a label is hooked
'   Empty string when no label is attached
'
' BEHAVIOR
'   Guards against a missing label reference before accessing the Name property
'
' ERROR POLICY
'   None
'
' DEPENDENCIES
'   MSForms.Label
'
' NOTES
'   None
'
' Author: Daniele Penza
' Updated: 2026-05-03
'-------------------------------------------------------------------------------

    If Not mLabel Is Nothing Then LabelName = mLabel.Name

End Property





'-------------------------------------------------------------------------------
' PUBLIC METHODS
'-------------------------------------------------------------------------------

Public Sub Initialize( _
    ByVal OwnerForm As Object, _
    ByVal TargetLabel As MSForms.Label, _
    Optional ByVal ActionName As String = vbNullString, _
    Optional ByVal HoverMode As String = "NONE", _
    Optional ByVal ClickHandlerName As String = "UF_PickerPanel_HandleAction", _
    Optional ByVal DragEnabled As Boolean = False)
'
'-------------------------------------------------------------------------------
'                             INITIALIZE LABEL HOOK
'-------------------------------------------------------------------------------
' PURPOSE
'   Connects one runtime-created MSForms.Label to this generic DatePicker event
'   hook
'
' WHY THIS EXISTS
'   Runtime-created MSForms labels do not expose normal UserForm event
'   procedures unless their events are captured through a WithEvents class
'
' INPUTS
'   OwnerForm
'     UserForm that owns the label and exposes the routed action / hover methods
'
'   TargetLabel
'     Runtime-created MSForms.Label to monitor
'
'   ActionName
'     Optional click action name passed to the owner form click handler
'
'   HoverMode
'     Optional hover behavior
'       - NONE     (default)
'       - DAY
'       - HEADER
'       - PICKER
'       - FOOTER
'       - SETTINGS
'
'   ClickHandlerName
'     Optional name of the public method on OwnerForm that receives click
'     actions. Defaults to UF_PickerPanel_HandleAction
'
'   DragEnabled
'     Optional. True makes a left-button MouseDown on the label start a
'     UserForm drag through OwnerForm.UF_Form_BeginDrag. Defaults to False
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Rejects re-initialization of an already-live hook, clears state, validates
'   supplied references and supported hover modes, normalizes all routing names,
'   checks a non-blank click action and its handler against the label action
'   contract, and stores the owner form, target label, action, hover,
'   click-handler, and drag-enabled state
'
'   A blank ActionName is valid: it marks a hover-only or drag-only label, and
'   the click binding is then not checked
'
' ERROR POLICY
'   Raises a descriptive runtime error if:
'     - the hook is already initialized
'     - OwnerForm is Nothing
'     - TargetLabel is Nothing
'     - HoverMode is unsupported
'     - ActionName is supplied but ClickHandlerName is blank
'     - ActionName is supplied but ClickHandlerName is not a registered click
'       handler (DP_ERR_BAD_HANDLER)
'     - ActionName is supplied but is not an action the click handler routes
'       (DP_ERR_BAD_ACTION)
'
'   The binding messages name the event, owner type, label, member and action
'
' DEPENDENCIES
'   MSForms.Label
'   M_DP_FormBridge.M_FormBridge_IsKnownClickHandler
'   M_DP_FormBridge.M_FormBridge_IsKnownLabelAction
'
' NOTES
'   This routine preserves the DatePicker call pattern used throughout
'   UF_DatePicker:
'
'       LabelHook.Initialize Me, Label, ActionName, "HEADER"
'
'   Therefore the fourth positional argument is HoverMode, not ClickHandlerName
'
'   This routine deliberately does not probe OwnerForm methods with CallByName at
'   initialization time. The previous probe approach executed real hover / click
'   handlers with blank sentinel arguments, but those handlers correctly reject
'   blank action or label names. Probing therefore caused DP_Show to fail during
'   UserForm_Initialize even when the methods existed
'
'   The click binding is checked against the M_DP_FormBridge registry instead,
'   which calls nothing on OwnerForm (#28). tools/check_source.py keeps the
'   registry equal to the router of UF_DatePicker, and checks that the form
'   declares the hover and drag members this class calls
'
' Author: Daniele Penza
' Updated: 2026-12-13
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME             As String = "cDatePickerLabelHook.Initialize"

    Dim NormalizedActionName    As String       'Normalized click action name
    Dim NormalizedHoverMode     As String       'Normalized hover mode
    Dim NormalizedHandlerName   As String       'Normalized click handler method name
    Dim BindingContext          As String       'Click binding diagnostic context
    Dim ErrorNumber             As Long         'Captured error number
    Dim ErrorDescription        As String       'Captured error description

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
    'Enable controlled error handling
        On Error GoTo ErrorHandler

'-------------------------------------------------------------------------------
' GUARD AGAINST RE-INITIALIZATION
'-------------------------------------------------------------------------------
    'Reject a second Initialize call on an already-live hook
        If mIsInitialized Then
            Err.Raise vbObjectError + DP_ERR_ALREADY_INIT, PROC_NAME, _
                "Hook is already initialized. Release the existing hook before re-using it."
        End If

'-------------------------------------------------------------------------------
' CLEAR STATE
'-------------------------------------------------------------------------------
    'Clear any previous target label reference
        Set mLabel = Nothing
    'Clear any previous owner form reference
        Set mOwnerForm = Nothing
    'Clear any previous click action
        mActionName = vbNullString
    'Clear any previous click handler name
        mClickHandlerName = vbNullString
    'Reset hover mode to a safe default
        mHoverMode = DP_HOVER_NONE
    'Clear the initialization flag
        mIsInitialized = False
    'Clear drag behavior flag
        mDragEnabled = False

'-------------------------------------------------------------------------------
' VALIDATE REFERENCES
'-------------------------------------------------------------------------------
    'Reject a missing owner form
        If OwnerForm Is Nothing Then
            Err.Raise vbObjectError + DP_ERR_NO_OWNER, PROC_NAME, _
                "OwnerForm cannot be Nothing"
        End If
    'Reject a missing target label
        If TargetLabel Is Nothing Then
            Err.Raise vbObjectError + DP_ERR_NO_LABEL, PROC_NAME, _
                "TargetLabel cannot be Nothing"
        End If

'-------------------------------------------------------------------------------
' NORMALIZE INPUTS
'-------------------------------------------------------------------------------
    'Normalize the click action name
        NormalizedActionName = VBA.Trim$(ActionName)
    'Normalize the requested hover mode
        NormalizedHoverMode = VBA.UCase$(VBA.Trim$(HoverMode))
    'Default blank hover mode to NONE
        If VBA.Len(NormalizedHoverMode) = 0 Then
            NormalizedHoverMode = DP_HOVER_NONE
        End If
    'Normalize the click handler method name
        NormalizedHandlerName = VBA.Trim$(ClickHandlerName)

'-------------------------------------------------------------------------------
' VALIDATE HOVER MODE
'-------------------------------------------------------------------------------
    'Validate the normalized hover mode against the supported set
        Select Case NormalizedHoverMode
            Case DP_HOVER_NONE, DP_HOVER_DAY, DP_HOVER_HEADER, DP_HOVER_PICKER, _
                DP_HOVER_FOOTER, DP_HOVER_SETTINGS
            Case Else
                Err.Raise vbObjectError + DP_ERR_BAD_HOVER, PROC_NAME, _
                    "Unsupported HoverMode '" & HoverMode & _
                    "'. Supported values are NONE, DAY, HEADER, PICKER, FOOTER, or SETTINGS"
        End Select

'-------------------------------------------------------------------------------
' VALIDATE CLICK HANDLER NAME
'-------------------------------------------------------------------------------
    'Require a click handler name only when a click action is assigned
        If VBA.Len(NormalizedActionName) > 0 Then
            If VBA.Len(NormalizedHandlerName) = 0 Then
                Err.Raise vbObjectError + DP_ERR_BAD_METHOD, PROC_NAME, _
                    "ClickHandlerName cannot be blank when ActionName is supplied"
            End If
        End If

'-------------------------------------------------------------------------------
' VALIDATE CLICK BINDING
'-------------------------------------------------------------------------------
    'Check a click binding only when a click action is assigned
        If VBA.Len(NormalizedActionName) > 0 Then
        'Describe the binding for the diagnostic messages
            BindingContext = " | Event=Click | Owner=" & VBA.TypeName(OwnerForm) & _
                " | Label=" & TargetLabel.Name & " | Member=" & NormalizedHandlerName & _
                " | Action=" & NormalizedActionName
        'Reject a click handler the label action contract does not register
            If Not M_FormBridge_IsKnownClickHandler(NormalizedHandlerName) Then
                Err.Raise vbObjectError + DP_ERR_BAD_HANDLER, PROC_NAME, _
                    "Unknown click handler" & BindingContext
            End If
        'Reject an action the registered click handler does not route
            If Not M_FormBridge_IsKnownLabelAction(NormalizedActionName) Then
                Err.Raise vbObjectError + DP_ERR_BAD_ACTION, PROC_NAME, _
                    "Unknown click action" & BindingContext
            End If
        End If

'-------------------------------------------------------------------------------
' STORE REFERENCES
'-------------------------------------------------------------------------------
    'Store the owner form reference
        Set mOwnerForm = OwnerForm
    'Store the normalized click action name
        mActionName = NormalizedActionName
    'Store the normalized click handler method name
        mClickHandlerName = NormalizedHandlerName
    'Store the normalized hover mode
        mHoverMode = NormalizedHoverMode
    'Store the target label reference last so a partial failure cannot leave
    'a live event subscription pointing at stale state
        Set mLabel = TargetLabel
    'Store the drag behavior flag
        mDragEnabled = DragEnabled
    'Mark the hook as successfully initialized
        mIsInitialized = True

'-------------------------------------------------------------------------------
' EXIT PROCEDURE
'-------------------------------------------------------------------------------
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
    'Suppress cleanup errors
        On Error Resume Next
    'Clear the target label reference
        Set mLabel = Nothing
    'Clear the owner form reference
        Set mOwnerForm = Nothing
    'Clear the click action name
        mActionName = vbNullString
    'Clear the click handler name
        mClickHandlerName = vbNullString
    'Clear drag behavior flag
        mDragEnabled = False
    'Reset hover mode to a safe value
        mHoverMode = DP_HOVER_NONE
    'Ensure the initialization flag is cleared
        mIsInitialized = False
    'Restore normal error handling
        On Error GoTo 0
    'Raise a descriptive initialization error
        Err.Raise ErrorNumber, PROC_NAME, "Label hook initialization failed: " & _
            ErrorDescription

End Sub

Private Sub mLabel_Click()

'
'-------------------------------------------------------------------------------
'                                  LABEL CLICK
'-------------------------------------------------------------------------------
' PURPOSE
'   Routes the label click event to the owner form
'
' WHY THIS EXISTS
'   Runtime-created DatePicker labels use a shared hook class to route click
'   behavior back to the UserForm
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Exits immediately when no click action is assigned.
'
'   Validates the hook state, captures diagnostic context, and calls the owner
'   form click handler by the method name stored during initialization.
'
' ERROR POLICY
'   Raises a descriptive runtime error if the hook is not initialized, if the
'   target label is missing, if the owner form is missing, or if click-action
'   routing fails.
'
'   Error numbers in this procedure use the DP_ERR_CLICK_* block to allow
'   diagnostic log filtering without colliding with Initialize error numbers.
'   A routing failure keeps the inner error number; its source names the
'   event, label, member and action, and its description keeps the inner
'   source and description.
'
' DEPENDENCIES
'   OwnerForm.[mClickHandlerName]
'
' NOTES
'   This routine is only the event router. The click handler method name is
'   supplied by the caller during Initialize rather than being hardcoded here;
'   Initialize has already checked it against the label action contract.
'
'   Errors raised here normally originate inside the owner form action handler.
'
' Author: Daniele Penza
' Updated: 2026-12-13
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME             As String = "cDatePickerLabelHook.mLabel_Click"

    Dim RoutedActionName        As String       'Action name snapshot
    Dim RoutedHandlerName       As String       'Click handler method name snapshot
    Dim RoutedLabelName         As String       'Clicked label name snapshot
    Dim RoutedOwnerForm         As Object       'Owner form snapshot

    Dim InnerErrNumber          As Long         'Inner error number
    Dim InnerErrSource          As String       'Inner error source
    Dim InnerErrDescription     As String       'Inner error description

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
    'Enable controlled error handling
        On Error GoTo ErrorHandler

'-------------------------------------------------------------------------------
' SNAPSHOT ACTION
'-------------------------------------------------------------------------------
    'Capture the stored action name before routing (already normalized)
        RoutedActionName = mActionName
    'Capture the stored click handler method name before routing
        RoutedHandlerName = mClickHandlerName

'-------------------------------------------------------------------------------
' EXIT IF NO ACTION IS ASSIGNED
'-------------------------------------------------------------------------------
    'Exit if this label has no click action
        If VBA.Len(RoutedActionName) = 0 Then Exit Sub

'-------------------------------------------------------------------------------
' VALIDATE HOOK STATE
'-------------------------------------------------------------------------------
    'Reject a click that fires before initialization
        If Not mIsInitialized Then
            Err.Raise vbObjectError + DP_ERR_CLICK_UNINIT, PROC_NAME, _
                "Click fired on an uninitialized hook"
        End If
    'Reject a missing target label
        If mLabel Is Nothing Then
            Err.Raise vbObjectError + DP_ERR_CLICK_UNINIT, PROC_NAME, _
                "Target label reference is missing"
        End If
    'Capture the clicked label name as early diagnostic context
        RoutedLabelName = mLabel.Name
    'Reject a missing owner form
        If mOwnerForm Is Nothing Then
            Err.Raise vbObjectError + DP_ERR_CLICK_NO_OWNER, PROC_NAME, _
                "OwnerForm reference is missing | Label=" & RoutedLabelName
        End If

'-------------------------------------------------------------------------------
' SNAPSHOT REFERENCES
'-------------------------------------------------------------------------------
    'Capture the owner form reference before routing
        Set RoutedOwnerForm = mOwnerForm

'-------------------------------------------------------------------------------
' ROUTE CLICK ACTION
'-------------------------------------------------------------------------------
    'Route the click action to the owner form via the configured handler method
        CallByName RoutedOwnerForm, RoutedHandlerName, VbMethod, _
            RoutedActionName

'-------------------------------------------------------------------------------
' EXIT PROCEDURE
'-------------------------------------------------------------------------------
    'Release the owner form snapshot
        Set RoutedOwnerForm = Nothing
    'Exit before the error handler
        Exit Sub

'-------------------------------------------------------------------------------
' ERROR HANDLER
'-------------------------------------------------------------------------------
ErrorHandler:
    'Capture the inner error number
        InnerErrNumber = Err.Number
    'Capture the inner error source
        InnerErrSource = Err.Source
    'Capture the inner error description
        InnerErrDescription = Err.Description
    'Release the owner form snapshot
        Set RoutedOwnerForm = Nothing
    'Raise a diagnostic error that names the event, label, member and action;
    'the composite source is deliberate and keeps the inner error number
        Err.Raise InnerErrNumber, PROC_NAME & " | Event=Click | Label=" & _
            RoutedLabelName & " | Member=" & RoutedHandlerName & " | Action=" & _
            RoutedActionName, "InnerSource=[" & InnerErrSource & _
            "] | InnerDescription=[" & InnerErrDescription & "]"

End Sub

Private Sub mLabel_MouseDown( _
    ByVal Button As Integer, _
    ByVal Shift As Integer, _
    ByVal X As Single, _
    ByVal Y As Single)
'
'-------------------------------------------------------------------------------
'                               LABEL MOUSE DOWN
'-------------------------------------------------------------------------------
' PURPOSE
'   Starts optional UserForm drag behavior from a runtime-created label
'
' WHY THIS EXISTS
'   Borderless UserForms have no native title bar. Runtime-created labels used
'   as custom header surfaces need a WithEvents route if they should behave as a
'   draggable form surface
'
' INPUTS
'   Button
'     Standard MSForms mouse button state
'
'   Shift
'     Standard MSForms shift-key state
'
'   X
'     Mouse X position
'
'   Y
'     Mouse Y position
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Exits unless the hook is initialized, drag behavior is enabled, and the left
'   mouse button is pressed. Otherwise routes the drag request to the owner form
'   through UF_Form_BeginDrag
'
' ERROR POLICY
'   Best-effort drag routing. Suppresses errors so MouseDown cannot interrupt
'   normal UserForm interaction; a suppressed failure is written to the
'   Immediate window with the event, label and member
'
' DEPENDENCIES
'   OwnerForm.UF_Form_BeginDrag
'
' NOTES
'   Button, Shift, X, and Y are required by the MSForms MouseDown signature.
'   Shift, X, and Y are intentionally not used by this routine
'
'   Only labels initialized with DragEnabled = True will trigger form movement
'
' Author: Daniele Penza
' Updated: 2026-12-13
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME             As String = "cDatePickerLabelHook.mLabel_MouseDown"
    Const DRAG_MEMBER           As String = "UF_Form_BeginDrag"

    Dim RoutedLabelName         As String       'Label name snapshot
    Dim ErrorNumber             As Long         'Captured error number
    Dim ErrorDescription        As String       'Captured error description

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
    'Suppress drag-routing failures
        On Error GoTo SafeExit

'-------------------------------------------------------------------------------
' EXIT IF DRAG IS NOT AVAILABLE
'-------------------------------------------------------------------------------
    'Exit when the hook is not initialized
        If Not mIsInitialized Then Exit Sub
    'Exit when this label is not a drag surface
        If Not mDragEnabled Then Exit Sub
    'Exit unless the left mouse button started the event
        If Button <> 1 Then Exit Sub
    'Exit when the owner form reference is unavailable
        If mOwnerForm Is Nothing Then Exit Sub
    'Exit when the target label is unavailable
        If mLabel Is Nothing Then Exit Sub
    'Capture the label name before routing so the diagnostic has context
        RoutedLabelName = mLabel.Name

'-------------------------------------------------------------------------------
' ROUTE DRAG REQUEST
'-------------------------------------------------------------------------------
    'Ask the owner form to start native movement
        CallByName mOwnerForm, DRAG_MEMBER, VbMethod

'-------------------------------------------------------------------------------
' EXIT PROCEDURE
'-------------------------------------------------------------------------------
    'Exit before the error handler
        Exit Sub

'-------------------------------------------------------------------------------
' ERROR HANDLER
'-------------------------------------------------------------------------------
SafeExit:
    'Capture the error number
        ErrorNumber = Err.Number
    'Capture the error description
        ErrorDescription = Err.Description
    'Write drag diagnostics without interrupting the UserForm
        Debug.Print PROC_NAME & " | Event=MouseDown | Label=" & RoutedLabelName & _
            " | Member=" & DRAG_MEMBER & " | Error=" & VBA.CStr(ErrorNumber) & _
            " | " & ErrorDescription
    'Clear the suppressed drag-routing error
        Err.Clear

End Sub

Private Sub mLabel_MouseMove(ByVal Button As Integer, ByVal Shift As Integer, _
    ByVal X As Single, ByVal Y As Single)
'
'-------------------------------------------------------------------------------
'                               LABEL MOUSE MOVE
'-------------------------------------------------------------------------------
' PURPOSE
'   Routes label hover behavior to the owner form
'
' WHY THIS EXISTS
'   Runtime-created DatePicker labels use a shared hook class to route hover
'   behavior back to the UserForm
'
' INPUTS
'   Button
'     Standard MSForms mouse button state
'
'   Shift
'     Standard MSForms shift-key state
'
'   X
'     Mouse X position
'
'   Y
'     Mouse Y position
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Exits immediately when no hover behavior is assigned or when the hook is
'   not initialized.
'
'   Validates the hook state, captures diagnostic context, and routes hover
'   behavior according to the configured hover mode.
'
'   The label name is captured before any routing call so that the FailSafe
'   diagnostic always has a non-empty label identity, even if routing fails
'   on the first call into the owner form.
'
' ERROR POLICY
'   Best-effort hover routing. Suppresses hover errors so MouseMove cannot
'   interrupt UserForm interaction. A suppressed failure is written to the
'   Immediate window with the event, label, hover mode and member.
'
' DEPENDENCIES
'   OwnerForm.UF_DayCell_HoverApply
'   OwnerForm.UF_Header_HoverApply
'   OwnerForm.UF_PickerPanel_HoverApply
'   OwnerForm.UF_Footer_HoverApply
'   OwnerForm.UF_SettingsPanel_HoverApply
'
' NOTES
'   Labels with HoverMode = NONE safely exit without routing.
'
'   Button, Shift, X, and Y are required by the MSForms MouseMove event
'   signature even when this router does not use them directly.
'
'   Hover errors are intentionally suppressed because MouseMove fires at high
'   frequency and should never interrupt normal UserForm interaction.
'
' Author: Daniele Penza
' Updated: 2026-12-13
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME             As String = _
        "cDatePickerLabelHook.mLabel_MouseMove"

    Dim RoutedLabelName         As String       'Label name snapshot
    Dim RoutedHoverMode         As String       'Hover mode snapshot
    Dim RoutedMember            As String       'Hover member name snapshot
    Dim RoutedOwnerForm         As Object       'Owner form snapshot
    Dim ErrorNumber             As Long         'Captured error number
    Dim ErrorDescription        As String       'Captured error description

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
    'Suppress hover-routing failures
        On Error GoTo FailSafe

'-------------------------------------------------------------------------------
' EXIT IF NOT INITIALIZED
'-------------------------------------------------------------------------------
    'Exit when the hook has not been successfully initialized
        If Not mIsInitialized Then Exit Sub

'-------------------------------------------------------------------------------
' SNAPSHOT HOVER MODE
'-------------------------------------------------------------------------------
    'Capture the hover mode before routing
        RoutedHoverMode = mHoverMode

'-------------------------------------------------------------------------------
' EXIT IF NO HOVER IS ASSIGNED
'-------------------------------------------------------------------------------
    'Exit when this label has no hover behavior
        If RoutedHoverMode = DP_HOVER_NONE Then Exit Sub

'-------------------------------------------------------------------------------
' VALIDATE LABEL STATE
'-------------------------------------------------------------------------------
    'Exit safely when the target label is unavailable
        If mLabel Is Nothing Then Exit Sub
    'Capture the label name before routing so the FailSafe always has context
        RoutedLabelName = mLabel.Name

'-------------------------------------------------------------------------------
' VALIDATE OWNER STATE
'-------------------------------------------------------------------------------
    'Exit safely when the owner form is unavailable
        If mOwnerForm Is Nothing Then Exit Sub
    'Capture the owner form reference before routing
        Set RoutedOwnerForm = mOwnerForm

'-------------------------------------------------------------------------------
' ROUTE HOVER ACTION
'-------------------------------------------------------------------------------
    'Route hover behavior according to the configured hover mode
        Select Case RoutedHoverMode
            Case DP_HOVER_DAY
                RoutedMember = "UF_DayCell_HoverApply"
                RoutedOwnerForm.UF_DayCell_HoverApply RoutedLabelName
            Case DP_HOVER_HEADER
                RoutedMember = "UF_Header_HoverApply"
                RoutedOwnerForm.UF_Header_HoverApply RoutedLabelName
            Case DP_HOVER_PICKER
                RoutedMember = "UF_PickerPanel_HoverApply"
                RoutedOwnerForm.UF_PickerPanel_HoverApply RoutedLabelName
            Case DP_HOVER_FOOTER
                RoutedMember = "UF_Footer_HoverApply"
                RoutedOwnerForm.UF_Footer_HoverApply RoutedLabelName
            Case DP_HOVER_SETTINGS
                RoutedMember = "UF_SettingsPanel_HoverApply"
                RoutedOwnerForm.UF_SettingsPanel_HoverApply RoutedLabelName
            Case Else
                Debug.Print PROC_NAME & " | Event=MouseMove | Unsupported hover mode=" & _
                    RoutedHoverMode & " | Label=" & RoutedLabelName
        End Select

'-------------------------------------------------------------------------------
' EXIT PROCEDURE
'-------------------------------------------------------------------------------
    'Release the owner form snapshot
        Set RoutedOwnerForm = Nothing
    'Exit after successful hover routing
        Exit Sub

'-------------------------------------------------------------------------------
' ERROR HANDLER
'-------------------------------------------------------------------------------
FailSafe:
    'Capture the error number
        ErrorNumber = Err.Number
    'Capture the error description
        ErrorDescription = Err.Description
    'Release the owner form snapshot
        Set RoutedOwnerForm = Nothing
    'Write hover diagnostics without interrupting the UserForm; the label name
    'and the member are captured before the routing call, so the print names
    'them even when routing failed on the first call into the owner form
        Debug.Print PROC_NAME & " | Event=MouseMove | Label=" & RoutedLabelName & _
            " | HoverMode=" & RoutedHoverMode & " | Member=" & RoutedMember & _
            " | Error=" & VBA.CStr(ErrorNumber) & " | " & ErrorDescription
    'Clear the suppressed error
        Err.Clear

End Sub

Private Sub Class_Terminate()

'
'-------------------------------------------------------------------------------
'                                TERMINATE CLASS
'-------------------------------------------------------------------------------
' PURPOSE
'   Releases references held by the label hook
'
' WHY THIS EXISTS
'   The hook stores references to the owner form and target label while the
'   DatePicker is open. These references should be released when the hook is
'   destroyed.
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Releases object references and clears stored routing state
'
' ERROR POLICY
'   Suppresses cleanup errors because termination must never interrupt the VBA
'   runtime
'
' DEPENDENCIES
'   None
'
' NOTES
'   The owning UserForm should still explicitly release the hook collection
'   during UserForm_Terminate.
'
'   This routine is a final cleanup guard, not the primary lifecycle-management
'   mechanism.
'
' Author: Daniele Penza
' Updated: 2026-05-03
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' CLEAN UP
'-------------------------------------------------------------------------------
    'Suppress cleanup errors
        On Error Resume Next
    'Release the target label reference
        Set mLabel = Nothing
    'Release the owner form reference
        Set mOwnerForm = Nothing
    'Clear the click action name
        mActionName = vbNullString
    'Clear the click handler method name
        mClickHandlerName = vbNullString
    'Reset the hover mode to the safe inert value
        mHoverMode = DP_HOVER_NONE
    'Clear the initialization flag
        mIsInitialized = False
    'Clear any suppressed cleanup error
        Err.Clear
    'Clear drag behavior flag
        mDragEnabled = False
    'Restore normal error handling
        On Error GoTo 0

End Sub






