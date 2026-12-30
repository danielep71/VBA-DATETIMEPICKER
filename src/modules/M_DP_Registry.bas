Attribute VB_Name = "M_DP_Registry"

Option Explicit
Option Private Module

'
'-------------------------------------------------------------------------------
' MODULE: M_DP_Registry
'-------------------------------------------------------------------------------
' PURPOSE
'   Stores the list of DatePicker copies running in this Excel process, and the
'   marker that keeps releases before v1.4.0 out while one of them runs
'
' WHY THIS EXISTS
'   The provider lease was one command bar. Excel keeps a separate set of
'   command bars for each workbook window, so the lease could be absent from
'   the window in front while its owner still ran, and a VBA reset left a lease
'   nobody could prove. One environment variable of the Excel process is the
'   same value in every window and for every VBA project (#14)
'
' INPUTS
'   None at module level
'
' RETURNS
'   Nothing at module level
'
' BEHAVIOR
'   Provides:
'     - M_Registry_Read, M_Registry_TryWrite and M_Registry_Delete, the only
'       access to the stored value, and M_Registry_ReadText, which returns it
'       as it is
'     - M_Registry_IndexOfToken, M_Registry_IndexOfHost,
'       M_Registry_IndexOfServing, M_Registry_AddEntry, M_Registry_RemoveEntry
'       and M_Registry_RemoveDeadEntries, which work on a state that was read
'       and store nothing
'     - M_Registry_EnsureMarker, M_Registry_DeleteMarker and
'       M_Registry_IsLegacyLeaseVisible, the boundary with earlier releases
'
' ERROR POLICY
'   No procedure raises. A stored value that cannot be read back or parsed is
'   reported as not verified, never as empty
'
' DEPENDENCIES
'   kernel32 on Windows
'   Office CommandBars object model
'   Excel.Application.Workbooks
'
' NOTES
'   This module knows the format, and which entry of a list serves a workbook.
'   Who is admitted, whose entry may be adopted or removed, and what a refusal
'   shows belong to M_DP_Lease
'
'   The stored value is a header and one record for each copy, in the order in
'   which the copies registered. Neither separator can appear in a workbook
'   name:
'
'       v2|<generation>|<shortcut holder>/<token>|<kind>|<host name>/...
'
'   VBA runs one procedure at a time in the Excel process, so a read followed by
'   a write is not interleaved with those of another copy
'
'   The variable ends with the Excel process and is never written to disk. A
'   process that Excel starts inherits a copy of it, so it holds nothing but
'   workbook names and random tokens
'
'   On the Mac the value is kept on the marker, because the API is Windows only
'
'   Option Private Module keeps every procedure out of other VBA projects
'   and out of the macro dialog. Procedures are Public only where another
'   module of the project calls them
'
' UPDATED
'   2027-01-01
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' WINDOWS API DECLARATIONS
'-------------------------------------------------------------------------------
    #If Mac Then
    #Else
        #If VBA7 Then
            Private Declare PtrSafe Function SetEnvironmentVariable Lib "kernel32" Alias "SetEnvironmentVariableW" ( _
                ByVal lpName As LongPtr, _
                ByVal lpValue As LongPtr) As Long

            Private Declare PtrSafe Function GetEnvironmentVariable Lib "kernel32" Alias "GetEnvironmentVariableW" ( _
                ByVal lpName As LongPtr, _
                ByVal lpBuffer As LongPtr, _
                ByVal nSize As Long) As Long
        #Else
            Private Declare Function SetEnvironmentVariable Lib "kernel32" Alias "SetEnvironmentVariableW" ( _
                ByVal lpName As Long, _
                ByVal lpValue As Long) As Long

            Private Declare Function GetEnvironmentVariable Lib "kernel32" Alias "GetEnvironmentVariableW" ( _
                ByVal lpName As Long, _
                ByVal lpBuffer As Long, _
                ByVal nSize As Long) As Long
        #End If
    #End If

'-------------------------------------------------------------------------------
' PRIVATE CONSTANTS
'-------------------------------------------------------------------------------
    'Stored value
    Private Const DP_REGISTRY_VARIABLE      As String = "VBA_DATETIMEPICKER_RUNTIME_REGISTRY"           'Environment variable of the Excel process
    Private Const DP_REGISTRY_VERSION       As String = "v2"                                            'Format version, first field of the header
    Private Const DP_REGISTRY_FIELD_MARK    As String = "|"                                             'Separates the fields of one record
    Private Const DP_REGISTRY_RECORD_MARK   As String = "/"                                             'Separates the records
    Private Const DP_REGISTRY_UNREADABLE    As String = "?"                                             'Returned for a value that cannot be read back

    'Marker read by releases before v1.4.0
    Private Const DP_MARKER_BAR_NAME        As String = "__VBA_DATETIMEPICKER_RUNTIME_PROVIDER_LEASE__" 'Lease command bar of those releases
    Private Const DP_MARKER_CONTROL_TAG     As String = "VBA_DATETIMEPICKER_RUNTIME_LEASE_OWNER"        'Tag of its owner control

'-------------------------------------------------------------------------------
' PUBLIC CONSTANTS
'-------------------------------------------------------------------------------
    Public Const DP_REGISTRY_KIND_ADDIN     As String = "addin"         'Kind of a copy whose host is an add-in
    Public Const DP_REGISTRY_KIND_WORKBOOK  As String = "workbook"      'Kind of a copy embedded in a workbook

'-------------------------------------------------------------------------------
' PUBLIC TYPES
'-------------------------------------------------------------------------------
    Public Type DP_RegistryState
        IsVerified      As Boolean  'True when the stored value was read and parsed, or no value exists
        Generation      As Long     'Counter that every write increments
        ShortcutHolder  As String   'Token of the copy that holds the keyboard shortcut, or empty
        EntryCount      As Long     'Number of copies
        Tokens()        As String   'Owner token of each copy, from 1
        Kinds()         As String   'Kind of each copy, from 1
        Hosts()         As String   'Host workbook name of each copy, from 1
    End Type


'
'-------------------------------------------------------------------------------
'
'                                 STORED VALUE
'
'-------------------------------------------------------------------------------
'

Public Sub M_Registry_Read(ByRef State As DP_RegistryState)

'
'-------------------------------------------------------------------------------
'                               READ THE REGISTRY
'-------------------------------------------------------------------------------
' PURPOSE
'   Reads the stored value into a state the caller can inspect and change
'
' WHY THIS EXISTS
'   Every decision about ownership starts from one reading of the same value
'
' INPUTS
'   State
'     Receives the copies that are registered. Its earlier content is discarded
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Without a stored value the state is verified and has no copies. A value that
'   parses fills the state. Any other value leaves the state not verified, with
'   no copies
'
' ERROR POLICY
'   Does not raise. An unexpected error leaves the state not verified
'
' DEPENDENCIES
'   M_Registry_ClearState
'   M_Registry_ReadText
'   M_Registry_TryParse
'
' NOTES
'   Not verified is not the same as empty. A value this component cannot
'   interpret belongs to something, so the caller must neither replace nor
'   delete it (#37)
'
' Author: Daniele Penza
' Updated: 2026-12-31
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME     As String = "M_DP_Registry.M_Registry_Read" 'Current procedure name

    Dim StoredText          As String   'Stored value
    Dim ErrorNumber         As Long     'Captured error number
    Dim ErrorDescription    As String   'Captured error description

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
    'Report an unexpected error as a state that is not verified
        On Error GoTo Failed
    'Start from an empty state that is not verified
        M_Registry_ClearState State

'-------------------------------------------------------------------------------
' READ
'-------------------------------------------------------------------------------
    'Without a stored value nobody is registered; otherwise the value must parse
        StoredText = M_Registry_ReadText()
        If VBA.LenB(StoredText) = 0 Then
            State.IsVerified = True
        ElseIf M_Registry_TryParse(StoredText, State) Then
            State.IsVerified = True
        Else
            M_Registry_ClearState State
        End If

'-------------------------------------------------------------------------------
' EXIT PROCEDURE
'-------------------------------------------------------------------------------
    'Exit before the error handler
        Exit Sub

'-------------------------------------------------------------------------------
' ERROR HANDLER
'-------------------------------------------------------------------------------
Failed:
    'Capture the error number
        ErrorNumber = Err.Number
    'Capture the error description
        ErrorDescription = Err.Description
    'Leave the state empty and not verified, and write the diagnostic
        Err.Clear
        M_Registry_ClearState State
        Debug.Print PROC_NAME & " | Error=" & VBA.CStr(ErrorNumber) & " | " & ErrorDescription

End Sub

Public Function M_Registry_TryWrite(ByRef State As DP_RegistryState) As Boolean

'
'-------------------------------------------------------------------------------
'                         WRITE THE REGISTRY, VERIFIED
'-------------------------------------------------------------------------------
' PURPOSE
'   Stores a state and confirms it by reading it back
'
' WHY THIS EXISTS
'   A claim or a release counts only when the stored value shows it
'
' INPUTS
'   State
'     State to store. Its Generation is incremented
'
' RETURNS
'   True when the value read back is the one written
'
' BEHAVIOR
'   Increments the generation, composes the value, stores it and reads it back.
'   A state without copies deletes the variable
'
'   A value the parser would reject is not stored at all
'
' ERROR POLICY
'   Does not raise. Returns False on any failure
'
' DEPENDENCIES
'   M_Registry_ComposeText
'   M_Registry_TryParse
'   M_Registry_WriteText
'   M_Registry_ReadText
'
' NOTES
'   The generation returns to 1 after 999999999, the largest value the parser
'   accepts
'
' Author: Daniele Penza
' Updated: 2026-12-31
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME         As String = "M_DP_Registry.M_Registry_TryWrite" 'Current procedure name

    Const LAST_GENERATION   As Long = 999999999     'Largest generation that is stored

    Dim NewText             As String               'Value to store; empty deletes the variable
    Dim ParsedState         As DP_RegistryState     'State the parser reads from that value
    Dim ErrorNumber         As Long                 'Captured error number
    Dim ErrorDescription    As String               'Captured error description

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
    'Report a failure through the result
        On Error GoTo Failed

'-------------------------------------------------------------------------------
' WRITE
'-------------------------------------------------------------------------------
    'Count this write
        If State.Generation >= LAST_GENERATION Then State.Generation = 0
        State.Generation = State.Generation + 1
    'Store the copies, or nothing when none is left
        If State.EntryCount > 0 Then
            NewText = M_Registry_ComposeText(State)
            If Not M_Registry_TryParse(NewText, ParsedState) Then Exit Function
        End If
        M_Registry_WriteText NewText
    'Trust the value read back, not the call
        M_Registry_TryWrite = _
            (VBA.StrComp(M_Registry_ReadText(), NewText, vbBinaryCompare) = 0)

'-------------------------------------------------------------------------------
' EXIT PROCEDURE
'-------------------------------------------------------------------------------
    'Exit before the error handler
        Exit Function

'-------------------------------------------------------------------------------
' ERROR HANDLER
'-------------------------------------------------------------------------------
Failed:
    'Capture the error number
        ErrorNumber = Err.Number
    'Capture the error description
        ErrorDescription = Err.Description
    'Report the write as not verified, and write the diagnostic
        Err.Clear
        M_Registry_TryWrite = False
        Debug.Print PROC_NAME & " | Error=" & VBA.CStr(ErrorNumber) & " | " & ErrorDescription

End Function

Public Function M_Registry_Delete() As Boolean

'
'-------------------------------------------------------------------------------
'                              DELETE THE REGISTRY
'-------------------------------------------------------------------------------
' PURPOSE
'   Deletes the stored value and the marker, whatever they hold
'
' WHY THIS EXISTS
'   The operator needs a last resort for a value no copy may touch by itself
'
' INPUTS
'   None
'
' RETURNS
'   True when a value or a marker existed before the call
'
' BEHAVIOR
'   Records whether anything exists, then deletes the variable and the marker
'
' ERROR POLICY
'   Does not raise. Deletion errors are suppressed
'
' DEPENDENCIES
'   M_Registry_ReadText
'   M_Registry_WriteText
'   M_Registry_GetMarkerBar
'   M_Registry_DeleteMarker
'
' NOTES
'   Only DP_ForceReleaseProviderLease calls it. Every other path removes its own
'   entry through M_Registry_RemoveEntry and M_Registry_TryWrite
'
'   The marker is deleted from the active window only (#14)
'
' Author: Daniele Penza
' Updated: 2026-12-31
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME As String = "M_DP_Registry.M_Registry_Delete"   'Current procedure name

'-------------------------------------------------------------------------------
' DELETE
'-------------------------------------------------------------------------------
    'Never let a recovery action raise
        On Error Resume Next
    'Record whether there is anything to delete
        M_Registry_Delete = (VBA.LenB(M_Registry_ReadText()) > 0) Or _
            Not (M_Registry_GetMarkerBar() Is Nothing)
    'Delete the value, then the marker of the active window
        M_Registry_WriteText VBA.vbNullString
        M_Registry_DeleteMarker
    'Clear any suppressed error
        Err.Clear

End Function

Private Sub M_Registry_ClearState(ByRef State As DP_RegistryState)

'
'-------------------------------------------------------------------------------
'                                 CLEAR A STATE
'-------------------------------------------------------------------------------
' PURPOSE
'   Resets a state to no copies and not verified
'
' WHY THIS EXISTS
'   A caller may pass the same state to several readings
'
' INPUTS
'   State
'     State to reset
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Resets every member and releases the arrays
'
' ERROR POLICY
'   Has no handler. Resetting the members does not raise
'
' DEPENDENCIES
'   None
'
' NOTES
'   None
'
' Author: Daniele Penza
' Updated: 2026-12-31
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' CLEAR
'-------------------------------------------------------------------------------
    'Reset the header fields
        State.IsVerified = False
        State.Generation = 0
        State.ShortcutHolder = VBA.vbNullString
    'Drop the copies
        State.EntryCount = 0
        Erase State.Tokens
        Erase State.Kinds
        Erase State.Hosts

End Sub

Private Function M_Registry_TryParse( _
    ByVal StoredText As String, _
    ByRef State As DP_RegistryState) As Boolean
'
'-------------------------------------------------------------------------------
'                            PARSE THE STORED VALUE
'-------------------------------------------------------------------------------
' PURPOSE
'   Fills a state from a stored value, or rejects the value
'
' WHY THIS EXISTS
'   Any project of the process can change the variable. Only a value that
'   follows the format exactly may decide who owns the runtime
'
' INPUTS
'   StoredText
'     Stored value, not empty
'
'   State
'     Empty state to fill
'
' RETURNS
'   True when the whole value is valid
'
' BEHAVIOR
'   Requires the known version, a numeric generation, at least one record, three
'   non-empty fields in each record, a known kind, and no repeated token or host
'   name
'
' ERROR POLICY
'   Has no handler: an unexpected error reaches M_Registry_Read, which fails
'   closed
'
' DEPENDENCIES
'   M_Registry_AddEntry
'   M_Registry_IndexOfToken
'   M_Registry_IndexOfHost
'
' NOTES
'   A repeated host name is rejected because two open workbooks cannot have the
'   same name, so one of the two records is wrong and there is no way to tell
'   which
'
' Author: Daniele Penza
' Updated: 2026-12-31
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME     As String = "M_DP_Registry.M_Registry_TryParse" 'Current procedure name

    Dim Records()       As String       'Header and one record for each copy
    Dim Fields()        As String       'Fields of the current record
    Dim RecordIndex     As Long         'Index of the current record

'-------------------------------------------------------------------------------
' PARSE THE HEADER
'-------------------------------------------------------------------------------
    'Separate the header from the records, of which there must be one
        Records = VBA.Split(StoredText, DP_REGISTRY_RECORD_MARK)
        If UBound(Records) < 1 Then Exit Function
    'Accept only the known version and its three fields
        Fields = VBA.Split(Records(0), DP_REGISTRY_FIELD_MARK)
        If UBound(Fields) <> 2 Then Exit Function
        If VBA.StrComp(Fields(0), DP_REGISTRY_VERSION, vbBinaryCompare) <> 0 Then Exit Function
    'Accept a generation of one to nine digits
        If VBA.Len(Fields(1)) < 1 Or VBA.Len(Fields(1)) > 9 Then Exit Function
        If Fields(1) Like "*[!0-9]*" Then Exit Function
        State.Generation = VBA.CLng(Fields(1))
        State.ShortcutHolder = Fields(2)

'-------------------------------------------------------------------------------
' PARSE THE RECORDS
'-------------------------------------------------------------------------------
    'Add each copy after checking its fields against those already read
        For RecordIndex = 1 To UBound(Records)
            Fields = VBA.Split(Records(RecordIndex), DP_REGISTRY_FIELD_MARK)
            If UBound(Fields) <> 2 Then Exit Function
            If VBA.LenB(Fields(0)) = 0 Or VBA.LenB(Fields(2)) = 0 Then Exit Function
            Select Case Fields(1)
                Case DP_REGISTRY_KIND_ADDIN, DP_REGISTRY_KIND_WORKBOOK
                Case Else
                    Exit Function
            End Select
            If M_Registry_IndexOfToken(State, Fields(0)) > 0 Then Exit Function
            If M_Registry_IndexOfHost(State, Fields(2)) > 0 Then Exit Function
            M_Registry_AddEntry State, Fields(0), Fields(1), Fields(2)
        Next RecordIndex

'-------------------------------------------------------------------------------
' RETURN VALUE
'-------------------------------------------------------------------------------
    'Every part of the value is valid
        M_Registry_TryParse = True

End Function

Private Function M_Registry_ComposeText(ByRef State As DP_RegistryState) As String

'
'-------------------------------------------------------------------------------
'                           COMPOSE THE STORED VALUE
'-------------------------------------------------------------------------------
' PURPOSE
'   Builds the text to store from a state that has copies
'
' WHY THIS EXISTS
'   The format is written in one place and read in one place
'
' INPUTS
'   State
'     State to store
'
' RETURNS
'   The header and one record for each copy
'
' BEHAVIOR
'   Joins the header fields, then appends the records in registration order
'
' ERROR POLICY
'   Has no handler: an error reaches M_Registry_TryWrite
'
' DEPENDENCIES
'   DP_RegistryState
'
' NOTES
'   None
'
' Author: Daniele Penza
' Updated: 2026-12-31
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME     As String = "M_DP_Registry.M_Registry_ComposeText"  'Current procedure name

    Dim Records()       As String       'Header and one record for each copy
    Dim EntryIndex      As Long         'Index of the current copy

'-------------------------------------------------------------------------------
' COMPOSE
'-------------------------------------------------------------------------------
    'Write the header
        ReDim Records(0 To State.EntryCount)
        Records(0) = DP_REGISTRY_VERSION & DP_REGISTRY_FIELD_MARK & _
            VBA.CStr(State.Generation) & DP_REGISTRY_FIELD_MARK & _
            State.ShortcutHolder
    'Write one record for each copy
        For EntryIndex = 1 To State.EntryCount
            Records(EntryIndex) = State.Tokens(EntryIndex) & DP_REGISTRY_FIELD_MARK & _
                State.Kinds(EntryIndex) & DP_REGISTRY_FIELD_MARK & _
                State.Hosts(EntryIndex)
        Next EntryIndex
    'Join the records
        M_Registry_ComposeText = VBA.Join(Records, DP_REGISTRY_RECORD_MARK)

End Function

Public Function M_Registry_ReadText() As String

'
'-------------------------------------------------------------------------------
'                             READ THE STORED TEXT
'-------------------------------------------------------------------------------
' PURPOSE
'   Returns the stored value as text
'
' WHY THIS EXISTS
'   The Windows API and its Mac replacement stay behind one call
'
' INPUTS
'   None
'
' RETURNS
'   The stored value, an empty string when none exists, or a text the parser
'   rejects when the value exists and cannot be read back
'
' BEHAVIOR
'   Asks Windows for the length of the variable, then reads it into a buffer of
'   that length. On the Mac reads the text kept on the marker
'
' ERROR POLICY
'   Has no handler. The API reports a failure through its return value
'
' DEPENDENCIES
'   GetEnvironmentVariable
'   M_Registry_ReadMarker
'
' NOTES
'   A length of 0 means that the variable does not exist. A variable that exists
'   always needs at least its terminating character
'
'   VBA.Environ$ does not return a variable set after Excel started
'
'   Every write increments the generation in this text, so a copy that compares
'   it with the text it saw last knows whether anything changed
'
' Author: Daniele Penza
' Updated: 2027-01-01
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME         As String = "M_DP_Registry.M_Registry_ReadText" 'Current procedure name

    #If Mac Then
    #Else
        Dim VariableName    As String   'Name of the environment variable
        Dim RequiredLength  As Long     'Length of the value with its terminating character
        Dim ReadLength      As Long     'Characters read into the buffer
        Dim Buffer          As String   'Buffer that receives the value
    #End If

'-------------------------------------------------------------------------------
' READ
'-------------------------------------------------------------------------------
    #If Mac Then
        'Read the text kept on the marker
            M_Registry_ReadText = M_Registry_ReadMarker()
    #Else
        'Ask for the length; 0 means that nothing is stored
            VariableName = DP_REGISTRY_VARIABLE
            RequiredLength = GetEnvironmentVariable(StrPtr(VariableName), 0, 0)
            If RequiredLength = 0 Then Exit Function
        'Read the value into a buffer of that length
            Buffer = VBA.String$(RequiredLength, VBA.vbNullChar)
            ReadLength = GetEnvironmentVariable( _
                StrPtr(VariableName), StrPtr(Buffer), RequiredLength)
        'Return the value, or a text the parser rejects when it is incomplete
            If ReadLength = RequiredLength - 1 And ReadLength > 0 Then
                M_Registry_ReadText = VBA.Left$(Buffer, ReadLength)
            Else
                M_Registry_ReadText = DP_REGISTRY_UNREADABLE
            End If
    #End If

End Function

Private Sub M_Registry_WriteText(ByVal NewText As String)

'
'-------------------------------------------------------------------------------
'                             WRITE THE STORED TEXT
'-------------------------------------------------------------------------------
' PURPOSE
'   Stores a text as the registry value, or deletes the value
'
' WHY THIS EXISTS
'   The Windows API and its Mac replacement stay behind one call
'
' INPUTS
'   NewText
'     Text to store. Empty deletes the value
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Sets the environment variable, or passes a null pointer to delete it. On the
'   Mac writes the text on the marker, or deletes the marker
'
' ERROR POLICY
'   Has no handler. M_Registry_TryWrite verifies the outcome by reading it back
'
' DEPENDENCIES
'   SetEnvironmentVariable
'   M_Registry_WriteMarker
'   M_Registry_DeleteMarker
'
' NOTES
'   None
'
' Author: Daniele Penza
' Updated: 2026-12-31
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME         As String = "M_DP_Registry.M_Registry_WriteText"    'Current procedure name

    #If Mac Then
    #Else
        Dim VariableName    As String   'Name of the environment variable
    #End If

'-------------------------------------------------------------------------------
' WRITE
'-------------------------------------------------------------------------------
    #If Mac Then
        'Keep the text on the marker
            If VBA.LenB(NewText) = 0 Then
                M_Registry_DeleteMarker
            Else
                M_Registry_WriteMarker NewText
            End If
    #Else
        'Delete the variable, or set it
            VariableName = DP_REGISTRY_VARIABLE
            If VBA.LenB(NewText) = 0 Then
                SetEnvironmentVariable StrPtr(VariableName), 0
            Else
                SetEnvironmentVariable StrPtr(VariableName), StrPtr(NewText)
            End If
    #End If

End Sub

'
'-------------------------------------------------------------------------------
'
'                                    ENTRIES
'
'-------------------------------------------------------------------------------
'

Public Function M_Registry_IndexOfToken( _
    ByRef State As DP_RegistryState, _
    ByVal OwnerToken As String) As Long
'
'-------------------------------------------------------------------------------
'                            FIND AN ENTRY BY TOKEN
'-------------------------------------------------------------------------------
' PURPOSE
'   Returns the position of the entry with a given token
'
' WHY THIS EXISTS
'   A copy finds its own entry by the token it holds
'
' INPUTS
'   State
'     State to search
'
'   OwnerToken
'     Token to look for
'
' RETURNS
'   The position, from 1, or 0 when no entry matches
'
' BEHAVIOR
'   Compares the entries in registration order and stops at the first match
'
' ERROR POLICY
'   Has no handler. Reading the arrays within EntryCount does not raise
'
' DEPENDENCIES
'   DP_RegistryState
'
' NOTES
'   An empty token matches nothing
'
' Author: Daniele Penza
' Updated: 2026-12-31
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME     As String = "M_DP_Registry.M_Registry_IndexOfToken" 'Current procedure name

    Dim EntryIndex      As Long         'Index of the current entry

'-------------------------------------------------------------------------------
' SEARCH
'-------------------------------------------------------------------------------
    'Stop at the first entry that matches
        For EntryIndex = 1 To State.EntryCount
            If VBA.StrComp(State.Tokens(EntryIndex), OwnerToken, vbBinaryCompare) = 0 Then
                M_Registry_IndexOfToken = EntryIndex
                Exit Function
            End If
        Next EntryIndex

End Function

Public Function M_Registry_IndexOfHost( _
    ByRef State As DP_RegistryState, _
    ByVal HostName As String) As Long
'
'-------------------------------------------------------------------------------
'                          FIND AN ENTRY BY HOST NAME
'-------------------------------------------------------------------------------
' PURPOSE
'   Returns the position of the entry with a given host name
'
' WHY THIS EXISTS
'   After a VBA reset a copy has no token left, and its workbook name is what
'   still identifies its entry
'
' INPUTS
'   State
'     State to search
'
'   HostName
'     Host name to look for
'
' RETURNS
'   The position, from 1, or 0 when no entry matches
'
' BEHAVIOR
'   Compares the entries in registration order and stops at the first match
'
' ERROR POLICY
'   Has no handler. Reading the arrays within EntryCount does not raise
'
' DEPENDENCIES
'   DP_RegistryState
'   M_Registry_IsSameHost
'
' NOTES
'   M_Registry_IsSameHost defines when two names are the same
'
' Author: Daniele Penza
' Updated: 2026-12-31
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME     As String = "M_DP_Registry.M_Registry_IndexOfHost" 'Current procedure name

    Dim EntryIndex      As Long         'Index of the current entry

'-------------------------------------------------------------------------------
' SEARCH
'-------------------------------------------------------------------------------
    'Stop at the first entry that matches
        For EntryIndex = 1 To State.EntryCount
            If M_Registry_IsSameHost(State.Hosts(EntryIndex), HostName) Then
                M_Registry_IndexOfHost = EntryIndex
                Exit Function
            End If
        Next EntryIndex

End Function

Public Function M_Registry_IndexOfServing( _
    ByRef State As DP_RegistryState, _
    ByVal WorkbookName As String) As Long
'
'-------------------------------------------------------------------------------
'                     FIND THE COPY THAT SERVES A WORKBOOK
'-------------------------------------------------------------------------------
' PURPOSE
'   Returns the position of the one copy that serves a workbook
'
' WHY THIS EXISTS
'   Every running copy receives the events of every workbook. Each one works out
'   the same answer from the same list, so exactly one of them reacts and they
'   need no messages (#14)
'
' INPUTS
'   State
'     State to search, without entries of closed workbooks
'
'   WorkbookName
'     Name of the workbook, or an empty string when none is active
'
' RETURNS
'   The position of the entry, from 1, or 0 when the list is empty
'
' BEHAVIOR
'   Chooses, in this order:
'     - the copy in the workbook itself
'     - the add-in that registered first
'     - the copy that registered first
'
' ERROR POLICY
'   Has no handler: an error reaches the caller
'
' DEPENDENCIES
'   M_Registry_IndexOfHost
'   DP_REGISTRY_KIND_ADDIN
'
' NOTES
'   The caller removes the entries of closed workbooks first. This function does
'   not look at the open workbooks
'
' Author: Daniele Penza
' Updated: 2027-01-01
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME     As String = "M_DP_Registry.M_Registry_IndexOfServing"   'Current procedure name

    Dim EntryIndex      As Long             'Position being checked

'-------------------------------------------------------------------------------
' CHOOSE
'-------------------------------------------------------------------------------
    'A copy serves the workbook that contains it
        EntryIndex = M_Registry_IndexOfHost(State, WorkbookName)
        If EntryIndex > 0 Then
            M_Registry_IndexOfServing = EntryIndex
            Exit Function
        End If
    'Any other workbook goes to the first add-in
        For EntryIndex = 1 To State.EntryCount
            If VBA.StrComp( _
                State.Kinds(EntryIndex), DP_REGISTRY_KIND_ADDIN, vbBinaryCompare) = 0 Then
                M_Registry_IndexOfServing = EntryIndex
                Exit Function
            End If
        Next EntryIndex
    'Without an add-in it goes to the first copy
        If State.EntryCount > 0 Then M_Registry_IndexOfServing = 1

End Function

Public Sub M_Registry_AddEntry( _
    ByRef State As DP_RegistryState, _
    ByVal OwnerToken As String, _
    ByVal HostKind As String, _
    ByVal HostName As String)
'
'-------------------------------------------------------------------------------
'                                 ADD AN ENTRY
'-------------------------------------------------------------------------------
' PURPOSE
'   Appends one copy to a state
'
' WHY THIS EXISTS
'   The three arrays of a state must always grow together
'
' INPUTS
'   State
'     State to extend
'
'   OwnerToken
'     Token of the copy
'
'   HostKind
'     DP_REGISTRY_KIND_ADDIN or DP_REGISTRY_KIND_WORKBOOK
'
'   HostName
'     Name of the workbook that contains the copy
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Extends the arrays by one and fills the new position. Stores nothing
'
' ERROR POLICY
'   Has no handler: an error reaches the caller
'
' DEPENDENCIES
'   DP_RegistryState
'
' NOTES
'   The new entry is last, which keeps the registration order
'
' Author: Daniele Penza
' Updated: 2026-12-31
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' ADD
'-------------------------------------------------------------------------------
    'Extend the arrays together
        State.EntryCount = State.EntryCount + 1
        ReDim Preserve State.Tokens(1 To State.EntryCount)
        ReDim Preserve State.Kinds(1 To State.EntryCount)
        ReDim Preserve State.Hosts(1 To State.EntryCount)
    'Fill the new position
        State.Tokens(State.EntryCount) = OwnerToken
        State.Kinds(State.EntryCount) = HostKind
        State.Hosts(State.EntryCount) = HostName

End Sub

Public Sub M_Registry_RemoveEntry( _
    ByRef State As DP_RegistryState, _
    ByVal EntryIndex As Long)
'
'-------------------------------------------------------------------------------
'                                REMOVE AN ENTRY
'-------------------------------------------------------------------------------
' PURPOSE
'   Removes one copy from a state
'
' WHY THIS EXISTS
'   The three arrays of a state must always shrink together, and in order
'
' INPUTS
'   State
'     State to change
'
'   EntryIndex
'     Position of the copy to remove, from 1
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Moves the following entries up by one and lowers the count. Stores nothing
'
' ERROR POLICY
'   Has no handler: an error reaches the caller
'
' DEPENDENCIES
'   DP_RegistryState
'
' NOTES
'   The arrays keep their size. Only EntryCount says how many positions are in
'   use
'
'   The shortcut holder stays, also when it names the removed copy. The key can
'   still be bound to a copy that closed, and the name tells the next copy to
'   take it over or clear it (#14)
'
' Author: Daniele Penza
' Updated: 2027-01-01
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME     As String = "M_DP_Registry.M_Registry_RemoveEntry"  'Current procedure name

    Dim MoveIndex       As Long         'Index of the position being filled

'-------------------------------------------------------------------------------
' REMOVE
'-------------------------------------------------------------------------------
    'Ignore a position that is not in use
        If EntryIndex < 1 Or EntryIndex > State.EntryCount Then Exit Sub
    'Move the following entries up and keep their order
        For MoveIndex = EntryIndex To State.EntryCount - 1
            State.Tokens(MoveIndex) = State.Tokens(MoveIndex + 1)
            State.Kinds(MoveIndex) = State.Kinds(MoveIndex + 1)
            State.Hosts(MoveIndex) = State.Hosts(MoveIndex + 1)
        Next MoveIndex
        State.EntryCount = State.EntryCount - 1

End Sub

Public Sub M_Registry_RemoveDeadEntries( _
    ByRef State As DP_RegistryState, _
    ByVal OwnToken As String)
'
'-------------------------------------------------------------------------------
'                              REMOVE DEAD ENTRIES
'-------------------------------------------------------------------------------
' PURPOSE
'   Removes from a state the copies whose workbook is no longer open
'
' WHY THIS EXISTS
'   A workbook that closes without DP_Stop leaves its entry behind. Its project
'   is gone, so nobody else could ever release it (#14)
'
' INPUTS
'   State
'     State to clean
'
'   OwnToken
'     Token of the calling copy, whose entry always stays. Empty when it has
'     none
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Removes every other entry whose host workbook is not open. Stores nothing
'
' ERROR POLICY
'   Does not raise. A workbook that cannot be checked counts as open
'
' DEPENDENCIES
'   M_Registry_IsHostOpen
'   M_Registry_RemoveEntry
'
' NOTES
'   The caller is running, so its entry is not dead even when its workbook was
'   renamed a moment ago and the entry has the earlier name
'
'   A copy whose VBA project was reset looks the same as a running one, and both
'   stay: the workbook is open, so the copy can still come back to its entry
'
' Author: Daniele Penza
' Updated: 2027-01-01
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME     As String = "M_DP_Registry.M_Registry_RemoveDeadEntries"    'Current procedure name

    Dim EntryIndex      As Long             'Position being checked
    Dim OwnIndex        As Long             'Position of the calling copy, or 0

'-------------------------------------------------------------------------------
' REMOVE
'-------------------------------------------------------------------------------
    'Find the entry that always stays
        OwnIndex = M_Registry_IndexOfToken(State, OwnToken)
    'Go backwards, because a removal moves the following entries
        For EntryIndex = State.EntryCount To 1 Step -1
            If EntryIndex <> OwnIndex Then
                If Not M_Registry_IsHostOpen(State.Hosts(EntryIndex)) Then
                    M_Registry_RemoveEntry State, EntryIndex
                End If
            End If
        Next EntryIndex

End Sub

Private Function M_Registry_IsSameHost( _
    ByVal FirstName As String, _
    ByVal SecondName As String) As Boolean
'
'-------------------------------------------------------------------------------
'                          ARE TWO HOST NAMES THE SAME
'-------------------------------------------------------------------------------
' PURPOSE
'   Returns whether two workbook names are the same for Excel
'
' WHY THIS EXISTS
'   Two names that Excel can keep open together must never be taken for one, or
'   a copy would adopt the entry of another
'
' INPUTS
'   FirstName, SecondName
'     Workbook names to compare
'
' RETURNS
'   True when the names differ at most in case
'
' BEHAVIOR
'   Compares the names in lower case, character by character
'
' ERROR POLICY
'   Has no handler. The comparison does not raise
'
' DEPENDENCIES
'   None
'
' NOTES
'   vbTextCompare is not used: it also equates names that Windows keeps apart,
'   such as those that differ in one letter with a two-letter equivalent
'
' Author: Daniele Penza
' Updated: 2026-12-31
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' RETURN VALUE
'-------------------------------------------------------------------------------
    'Ignore case and nothing else
        M_Registry_IsSameHost = (VBA.StrComp( _
            VBA.LCase$(FirstName), VBA.LCase$(SecondName), vbBinaryCompare) = 0)

End Function

Private Function M_Registry_IsHostOpen(ByVal HostName As String) As Boolean

'
'-------------------------------------------------------------------------------
'                            IS A HOST WORKBOOK OPEN
'-------------------------------------------------------------------------------
' PURPOSE
'   Returns whether a workbook with a given name is open in this Excel process
'
' WHY THIS EXISTS
'   Whether another copy still exists has to be answered without running code in
'   its project
'
' INPUTS
'   HostName
'     Workbook name kept in an entry
'
' RETURNS
'   True when a workbook with exactly that name is open, or when Excel cannot
'   say
'
' BEHAVIOR
'   Asks Application.Workbooks for the name and compares the name of the answer.
'   When Excel answers with another workbook, looks for the name among the open
'   ones
'
' ERROR POLICY
'   Does not raise. Only the error for an unknown name counts as not open
'
' DEPENDENCIES
'   Excel.Application.Workbooks
'   M_Registry_IsSameHost
'
' NOTES
'   Application.Workbooks finds hidden workbooks and installed add-ins by name,
'   although it does not list the add-ins
'
'   The name is compared again because Excel can also find a workbook by its
'   name without the extension: a new Book1 and a saved Book1.xlsx can both be
'   open
'
' Author: Daniele Penza
' Updated: 2026-12-31
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME         As String = "M_DP_Registry.M_Registry_IsHostOpen"   'Current procedure name

    Const UNKNOWN_NAME      As Long = 9     'Error of a name that is not in the collection

    Dim HostWorkbook        As Excel.Workbook   'Workbook found by the name
    Dim FoundName           As String           'Its name
    Dim LookupErrNumber     As Long             'Error number of the lookup
    Dim ErrorNumber         As Long             'Captured error number
    Dim ErrorDescription    As String           'Captured error description

'-------------------------------------------------------------------------------
' LOOK UP
'-------------------------------------------------------------------------------
    'Read the workbook and its name, and keep the error
        On Error Resume Next
        Set HostWorkbook = Excel.Application.Workbooks(HostName)
        If Err.Number = 0 Then FoundName = HostWorkbook.Name
        LookupErrNumber = Err.Number
        Err.Clear
    'From here on an error counts the workbook as open
        On Error GoTo Failed

'-------------------------------------------------------------------------------
' RETURN VALUE
'-------------------------------------------------------------------------------
    'An unknown name is not open; any other failure proves nothing
        If LookupErrNumber = UNKNOWN_NAME Then
            M_Registry_IsHostOpen = False
        ElseIf LookupErrNumber <> 0 Then
            M_Registry_IsHostOpen = True
        Else
            M_Registry_IsHostOpen = M_Registry_IsSameHost(FoundName, HostName)
        End If
    'Another workbook answered: look for the exact name among the open ones
        If LookupErrNumber = 0 And Not M_Registry_IsHostOpen Then
            For Each HostWorkbook In Excel.Application.Workbooks
                If M_Registry_IsSameHost(HostWorkbook.Name, HostName) Then
                    M_Registry_IsHostOpen = True
                    Exit For
                End If
            Next HostWorkbook
        End If

'-------------------------------------------------------------------------------
' EXIT PROCEDURE
'-------------------------------------------------------------------------------
    'Release the workbook reference
        Set HostWorkbook = Nothing
    'Exit before the error handler
        Exit Function

'-------------------------------------------------------------------------------
' ERROR HANDLER
'-------------------------------------------------------------------------------
Failed:
    'Capture the error number
        ErrorNumber = Err.Number
    'Capture the error description
        ErrorDescription = Err.Description
    'Release the workbook reference
        Set HostWorkbook = Nothing
    'Keep the entry, and write the diagnostic
        Err.Clear
        M_Registry_IsHostOpen = True
        Debug.Print PROC_NAME & " | Error=" & VBA.CStr(ErrorNumber) & " | " & ErrorDescription

End Function

'
'-------------------------------------------------------------------------------
'
'                          MARKER FOR EARLIER RELEASES
'
'-------------------------------------------------------------------------------
'

Public Sub M_Registry_EnsureMarker(ByVal OwnerToken As String)

'
'-------------------------------------------------------------------------------
'                               ENSURE THE MARKER
'-------------------------------------------------------------------------------
' PURPOSE
'   Shows releases before v1.4.0 that the runtime is taken
'
' WHY THIS EXISTS
'   Those releases know only the lease command bar. Without it, a copy of one of
'   them would start beside the running copy and share its registrations (#14)
'
' INPUTS
'   OwnerToken
'     Token of the copy that is running
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Adds the lease command bar to the active window when it has none
'
' ERROR POLICY
'   Does not raise. The marker is best effort, because admission does not depend
'   on it
'
' DEPENDENCIES
'   M_Registry_GetMarkerBar
'   M_Registry_WriteMarker
'
' NOTES
'   Command bars belong to one window, so the marker protects the windows in
'   which it was added and those created from them
'
'   The version in front of the token is how this release recognizes a marker of
'   its own. An earlier release only compares the whole text, finds another
'   owner and refuses
'
'   On the Mac the marker holds the registry itself and M_Registry_WriteText
'   maintains it
'
' Author: Daniele Penza
' Updated: 2026-12-31
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME As String = "M_DP_Registry.M_Registry_EnsureMarker" 'Current procedure name

'-------------------------------------------------------------------------------
' ENSURE
'-------------------------------------------------------------------------------
    #If Mac Then
    #Else
        'Never let the marker raise into admission
            On Error Resume Next
        'Add the marker only where the window has none
            If M_Registry_GetMarkerBar() Is Nothing Then
                M_Registry_WriteMarker DP_REGISTRY_VERSION & DP_REGISTRY_FIELD_MARK & OwnerToken
            End If
        'Clear any suppressed error
            Err.Clear
    #End If

End Sub

Public Sub M_Registry_DeleteMarker()

'
'-------------------------------------------------------------------------------
'                               DELETE THE MARKER
'-------------------------------------------------------------------------------
' PURPOSE
'   Deletes the lease command bar from the active window
'
' WHY THIS EXISTS
'   The last copy to stop leaves the runtime free for every release
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Resolves the bar and deletes it when it exists
'
' ERROR POLICY
'   Does not raise. Deletion errors are suppressed
'
' DEPENDENCIES
'   M_Registry_GetMarkerBar
'
' NOTES
'   Copies of the bar in other windows stay until Excel closes. They can refuse
'   an earlier release started from there, never this one
'
' Author: Daniele Penza
' Updated: 2026-12-31
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME     As String = "M_DP_Registry.M_Registry_DeleteMarker" 'Current procedure name

    Dim MarkerBar       As Object       'Lease command bar of the active window

'-------------------------------------------------------------------------------
' DELETE
'-------------------------------------------------------------------------------
    'Never let cleanup raise
        On Error Resume Next
    'Delete the bar when the active window has one
        Set MarkerBar = M_Registry_GetMarkerBar()
        If Not MarkerBar Is Nothing Then MarkerBar.Delete
    'Release the reference and clear any suppressed error
        Set MarkerBar = Nothing
        Err.Clear

End Sub

Public Function M_Registry_IsLegacyLeaseVisible() As Boolean

'
'-------------------------------------------------------------------------------
'                   IS A LEASE OF AN EARLIER RELEASE VISIBLE
'-------------------------------------------------------------------------------
' PURPOSE
'   Returns whether the active window shows a lease that no copy of this release
'   wrote
'
' WHY THIS EXISTS
'   A copy before v1.4.0 is not in the registry. Its lease is the only sign of
'   it (#14)
'
' INPUTS
'   None
'
' RETURNS
'   True when the lease command bar exists and this release did not write it
'
' BEHAVIOR
'   Reads the marker. No bar means no lease. A bar that starts with the version
'   of this release is one of its own markers, current or left behind
'
' ERROR POLICY
'   Does not raise. A bar that cannot be read counts as a lease of an earlier
'   release
'
' DEPENDENCIES
'   M_Registry_GetMarkerBar
'   M_Registry_ReadMarker
'
' NOTES
'   The bar belongs to one window, so an earlier release started in another
'   window can go unseen. Running both together stays unsupported
'
' Author: Daniele Penza
' Updated: 2026-12-31
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME     As String = "M_DP_Registry.M_Registry_IsLegacyLeaseVisible" 'Current procedure name

    Dim OwnPrefix       As String       'Start of a marker this release writes

'-------------------------------------------------------------------------------
' COMPARE
'-------------------------------------------------------------------------------
    'No bar means that no earlier release shows itself here
        If M_Registry_GetMarkerBar() Is Nothing Then Exit Function
    'Any bar this release did not write belongs to an earlier one
        OwnPrefix = DP_REGISTRY_VERSION & DP_REGISTRY_FIELD_MARK
        M_Registry_IsLegacyLeaseVisible = (VBA.StrComp( _
            VBA.Left$(M_Registry_ReadMarker(), VBA.Len(OwnPrefix)), _
            OwnPrefix, vbBinaryCompare) <> 0)

End Function

Private Function M_Registry_GetMarkerBar() As Object

'
'-------------------------------------------------------------------------------
'                         RESOLVE THE LEASE COMMAND BAR
'-------------------------------------------------------------------------------
' PURPOSE
'   Returns the lease command bar of the active window, or Nothing
'
' WHY THIS EXISTS
'   The bar is looked up by name and is often absent, which raises in the object
'   model
'
' INPUTS
'   None
'
' RETURNS
'   The command bar, or Nothing when the active window has none
'
' BEHAVIOR
'   Looks the bar up by its fixed name
'
' ERROR POLICY
'   Does not raise. A lookup error counts as an absent bar
'
' DEPENDENCIES
'   Excel.Application.CommandBars
'
' NOTES
'   The name is shared with every release since v1.2.0, and the regression
'   harness repeats it
'
' Author: Daniele Penza
' Updated: 2026-12-31
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' RESOLVE
'-------------------------------------------------------------------------------
    'Suppress the error raised when the bar does not exist
        On Error Resume Next
    'Set safe default result
        Set M_Registry_GetMarkerBar = Nothing
    'Attempt to resolve the bar
        Set M_Registry_GetMarkerBar = Excel.Application.CommandBars(DP_MARKER_BAR_NAME)
    'Clear any suppressed lookup error
        Err.Clear

End Function

Private Function M_Registry_ReadMarker() As String

'
'-------------------------------------------------------------------------------
'                                READ THE MARKER
'-------------------------------------------------------------------------------
' PURPOSE
'   Returns the text of the owner control on the lease command bar
'
' WHY THIS EXISTS
'   A bar with no owner control, or with two, must not be mistaken for a free
'   runtime or for a marker of this release
'
' INPUTS
'   None
'
' RETURNS
'   The text, an empty string when the active window has no bar, or a text no
'   caller accepts when the bar does not hold exactly one readable owner
'
' BEHAVIOR
'   Scans the controls of the bar for the owner tag
'
' ERROR POLICY
'   Does not raise. A read error counts as an unreadable owner
'
' DEPENDENCIES
'   M_Registry_GetMarkerBar
'
' NOTES
'   None
'
' Author: Daniele Penza
' Updated: 2026-12-31
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME     As String = "M_DP_Registry.M_Registry_ReadMarker"   'Current procedure name

    Dim MarkerBar           As Object   'Lease command bar
    Dim MarkerControl       As Object   'Current control of the bar
    Dim FoundText           As String   'Text read from the owner control
    Dim FoundCount          As Long     'Owner controls found
    Dim ErrorNumber         As Long     'Captured error number
    Dim ErrorDescription    As String   'Captured error description

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
    'Report a read error as an unreadable owner
        On Error GoTo Failed
    'Without a bar there is no owner
        Set MarkerBar = M_Registry_GetMarkerBar()
        If MarkerBar Is Nothing Then Exit Function

'-------------------------------------------------------------------------------
' READ
'-------------------------------------------------------------------------------
    'Count the owner controls and keep the text
        For Each MarkerControl In MarkerBar.Controls
            If VBA.StrComp(MarkerControl.Tag, DP_MARKER_CONTROL_TAG, vbBinaryCompare) = 0 Then
                FoundCount = FoundCount + 1
                FoundText = MarkerControl.Parameter
            End If
        Next MarkerControl
    'Accept exactly one owner with a text
        If FoundCount = 1 And VBA.LenB(FoundText) > 0 Then
            M_Registry_ReadMarker = FoundText
        Else
            M_Registry_ReadMarker = DP_REGISTRY_UNREADABLE
        End If

'-------------------------------------------------------------------------------
' EXIT PROCEDURE
'-------------------------------------------------------------------------------
    'Release the object references
        Set MarkerControl = Nothing
        Set MarkerBar = Nothing
    'Exit before the error handler
        Exit Function

'-------------------------------------------------------------------------------
' ERROR HANDLER
'-------------------------------------------------------------------------------
Failed:
    'Capture the error number
        ErrorNumber = Err.Number
    'Capture the error description
        ErrorDescription = Err.Description
    'Release the object references
        Set MarkerControl = Nothing
        Set MarkerBar = Nothing
    'Report an unreadable owner, and write the diagnostic
        Err.Clear
        M_Registry_ReadMarker = DP_REGISTRY_UNREADABLE
        Debug.Print PROC_NAME & " | Error=" & VBA.CStr(ErrorNumber) & " | " & ErrorDescription

End Function

Private Sub M_Registry_WriteMarker(ByVal MarkerText As String)

'
'-------------------------------------------------------------------------------
'                               WRITE THE MARKER
'-------------------------------------------------------------------------------
' PURPOSE
'   Writes a text on the owner control of the lease command bar
'
' WHY THIS EXISTS
'   The bar must look exactly like the lease that earlier releases read
'
' INPUTS
'   MarkerText
'     Text for the owner control
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Replaces the bar of the active window with a new hidden, temporary bar that
'   has one hidden owner control
'
' ERROR POLICY
'   Does not raise. A bar that could not be completed is deleted again
'
' DEPENDENCIES
'   M_Registry_DeleteMarker
'   Excel.Application.CommandBars
'
' NOTES
'   The bar and its control are temporary, so Excel deletes them when it closes
'
'   A bar without its owner control would refuse every release, so an incomplete
'   one is never left behind
'
' Author: Daniele Penza
' Updated: 2026-12-31
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME     As String = "M_DP_Registry.M_Registry_WriteMarker"  'Current procedure name

    Dim MarkerBar           As Object   'New lease command bar
    Dim MarkerControl       As Object   'Its owner control
    Dim ErrorNumber         As Long     'Captured error number
    Dim ErrorDescription    As String   'Captured error description

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
    'Delete an incomplete bar on failure
        On Error GoTo Failed
    'Replace an earlier bar rather than adding a second owner to it
        M_Registry_DeleteMarker

'-------------------------------------------------------------------------------
' WRITE
'-------------------------------------------------------------------------------
    'Create the hidden, temporary bar
        Set MarkerBar = Excel.Application.CommandBars.Add( _
            Name:=DP_MARKER_BAR_NAME, Temporary:=True)
        MarkerBar.Visible = False
    'Add the control that carries the text
        Set MarkerControl = MarkerBar.Controls.Add(Temporary:=True)
        MarkerControl.Tag = DP_MARKER_CONTROL_TAG
        MarkerControl.Parameter = MarkerText
        MarkerControl.Visible = False

'-------------------------------------------------------------------------------
' EXIT PROCEDURE
'-------------------------------------------------------------------------------
    'Release the object references
        Set MarkerControl = Nothing
        Set MarkerBar = Nothing
    'Exit before the error handler
        Exit Sub

'-------------------------------------------------------------------------------
' ERROR HANDLER
'-------------------------------------------------------------------------------
Failed:
    'Capture the error number
        ErrorNumber = Err.Number
    'Capture the error description
        ErrorDescription = Err.Description
    'Release the object references
        Set MarkerControl = Nothing
        Set MarkerBar = Nothing
    'Leave no incomplete bar behind, and write the diagnostic
        Err.Clear
        M_Registry_DeleteMarker
        Debug.Print PROC_NAME & " | Error=" & VBA.CStr(ErrorNumber) & " | " & ErrorDescription

End Sub
