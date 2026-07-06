Attribute VB_Name = "modErrorHandler"
'==============================================================================
' Module    : modErrorHandler
' Project    : CATIA Drawing Spell Checker (POC)
' Layer      : Foundation (cross-cutting)
' Purpose    : Central place for reporting problems to the user, optional file
'              logging, and small confirmation/info dialogs. Routing everything
'              through here keeps message style consistent and means a failure is
'              always recorded and never silently lost - while still never
'              crashing the application.
'
' Dependencies : modConfig (titles, log settings), modUtilities (timestamp).
'==============================================================================
Option Explicit

'------------------------------------------------------------------------------
' Sub      : HandleError
' Purpose  : Logs an error and shows a friendly message box. Call this from the
'            error handler of any public entry point.
' Params   : source - "Module.Procedure" where the error was trapped.
'            num    - Err.Number.
'            desc   - Err.Description.
'------------------------------------------------------------------------------
Public Sub HandleError(ByVal source As String, ByVal num As Long, ByVal desc As String)
    Log "ERROR in " & source & " (#" & num & "): " & desc
    MsgBox FriendlyMessage(num, desc), vbExclamation, modConfig.APP_TITLE
End Sub

'------------------------------------------------------------------------------
' Sub      : ShowInfo
' Purpose  : Shows a neutral informational message (no error implied).
'------------------------------------------------------------------------------
Public Sub ShowInfo(ByVal message As String)
    MsgBox message, vbInformation, modConfig.APP_TITLE
End Sub

'------------------------------------------------------------------------------
' Function : Confirm
' Purpose  : Yes/No confirmation dialog. Used before any drawing modification.
' Returns  : True if the user chose Yes.
'------------------------------------------------------------------------------
Public Function Confirm(ByVal message As String) As Boolean
    Confirm = (MsgBox(message, vbQuestion + vbYesNo, modConfig.APP_TITLE) = vbYes)
End Function

'------------------------------------------------------------------------------
' Sub      : Log
' Purpose  : Appends a timestamped line to the log file when logging is enabled.
'            Completely fault-tolerant: a missing folder or locked file is
'            ignored so logging can never interrupt the application.
'------------------------------------------------------------------------------
Public Sub Log(ByVal message As String)
    Dim fileNum As Integer

    If Not modConfig.LOG_ENABLED Then Exit Sub

    On Error GoTo CleanFail
    fileNum = FreeFile
    Open modConfig.LOG_FILE_PATH For Append As #fileNum
    Print #fileNum, modUtilities.NowTimestamp() & "  " & message
    Close #fileNum
    Exit Sub

CleanFail:
    On Error Resume Next
    If fileNum <> 0 Then Close #fileNum
    On Error GoTo 0
End Sub

'==============================================================================
' PRIVATE HELPERS
'==============================================================================

'------------------------------------------------------------------------------
' Function : FriendlyMessage
' Purpose  : Turns a raw VBA/COM error into a short, user-readable sentence.
'            Specific business scenarios (no document, wrong type, Word missing)
'            are reported by the controller using the modConfig MSG_* strings;
'            this handles the unexpected/technical cases generically.
'------------------------------------------------------------------------------
Private Function FriendlyMessage(ByVal num As Long, ByVal desc As String) As String
    FriendlyMessage = "An unexpected problem occurred and was handled safely." & vbCrLf & vbCrLf & _
                      "Details: " & desc & " (code " & num & ")" & vbCrLf & vbCrLf & _
                      "The drawing has not been changed."
End Function
