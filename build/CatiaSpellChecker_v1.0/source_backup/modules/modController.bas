Attribute VB_Name = "modController"
'==============================================================================
' Module    : modController
' Project    : CATIA Drawing Spell Checker (POC)
' Layer      : Presentation (workflow)
' Purpose    : Session state and workflow logic. All display calls go to
'              modFormDisplay so the UserForm code window stays minimal.
'==============================================================================
Option Explicit

Private m_errors       As Collection
Private m_currentIndex As Long
Private m_drawingName  As String

Public Property Get Errors() As Collection
    Set Errors = m_errors
End Property

Public Sub BindForm(ByVal frm As Object)
    modFormDisplay.BindForm frm
End Sub

Public Sub Cleanup()
    On Error Resume Next
    modWordEngine.StopEngine
End Sub

'==============================================================================
' SCAN PIPELINE
'==============================================================================

Public Sub RunScan()
    Dim doc         As Object
    Dim annotations As Collection

    On Error GoTo Failed

    If Not TryGetDrawing(doc) Then Exit Sub
    m_drawingName = SafeDocName(doc)

    modFormDisplay.SetStatus modConfig.MSG_SCANNING
    DoEvents
    Set annotations = modDrawingReader.ReadAnnotations(doc)

    Set m_errors = New Collection
    m_currentIndex = 0

    If annotations.Count = 0 Then
        modFormDisplay.PopulateErrors m_errors
        modFormDisplay.ClearDisplay
        modFormDisplay.SetStatus "Completed - no readable annotations were found."
        Exit Sub
    End If

    modFormDisplay.SetStatus modConfig.MSG_CHECKING
    DoEvents
    If Not modWordEngine.StartEngine() Then
        modFormDisplay.SetStatus modConfig.MSG_WORD_UNAVAILABLE
        modErrorHandler.ShowInfo modConfig.MSG_WORD_UNAVAILABLE
        Exit Sub
    End If

    CheckAllAnnotations annotations
    modWordEngine.StopEngine

    modFormDisplay.PopulateErrors m_errors
    If m_errors.Count = 0 Then
        modFormDisplay.ClearDisplay
        modFormDisplay.SetStatus modConfig.MSG_NO_ERRORS
    Else
        modFormDisplay.SetStatus modUtilities.FormatCount(modConfig.MSG_ERRORS_FOUND, m_errors.Count)
        SelectError 0
    End If
    Exit Sub

Failed:
    modWordEngine.StopEngine
    modErrorHandler.HandleError "modController.RunScan", Err.Number, Err.Description
    modFormDisplay.SetStatus "Scan failed - see the message for details."
End Sub

Private Sub CheckAllAnnotations(ByVal annotations As Collection)
    Dim i As Long
    For i = 1 To annotations.Count
        CheckAnnotation annotations.Item(i)
    Next i
End Sub

Private Sub CheckAnnotation(ByVal ann As clsAnnotation)
    Dim words As Collection
    Dim w     As Variant
    Dim seen  As Object

    Set seen = CreateObject("Scripting.Dictionary")
    seen.CompareMode = modConfig.CompareMode

    Set words = modTokenizer.ExtractCandidateWords(ann.OriginalText)
    For Each w In words
        If Not seen.Exists(w) Then
            seen.Add w, True
            If Not modWordEngine.IsCorrect(CStr(w)) Then
                AddError ann, CStr(w)
            End If
        End If
    Next w
End Sub

Private Sub AddError(ByVal ann As clsAnnotation, ByVal word As String)
    Dim spellErr As clsSpellError
    Set spellErr = New clsSpellError
    spellErr.OriginalWord = word
    spellErr.Suggestion   = modWordEngine.Suggest(word)
    spellErr.Status       = modConfig.STATUS_PENDING
    Set spellErr.Annotation = ann
    m_errors.Add spellErr
End Sub

'==============================================================================
' NAVIGATION
'==============================================================================

Public Sub SelectError(ByVal index As Long)
    Dim spellErr As clsSpellError

    If m_errors Is Nothing Then Exit Sub
    If m_errors.Count = 0 Then
        modFormDisplay.ClearDisplay
        Exit Sub
    End If

    If index < 0 Then index = 0
    If index > m_errors.Count - 1 Then index = m_errors.Count - 1
    m_currentIndex = index

    Set spellErr = m_errors.Item(m_currentIndex + 1)
    modFormDisplay.ShowError spellErr, m_currentIndex + 1, m_errors.Count
    modNavigation.NavigateTo spellErr
End Sub

Public Sub GotoNextError()
    If m_errors Is Nothing Then Exit Sub
    SelectError m_currentIndex + 1
End Sub

Public Sub GotoPreviousError()
    If m_errors Is Nothing Then Exit Sub
    SelectError m_currentIndex - 1
End Sub

'==============================================================================
' IGNORE
'==============================================================================

Public Sub IgnoreCurrent()
    Dim spellErr As clsSpellError
    If Not TryCurrent(spellErr) Then Exit Sub
    spellErr.Status = modConfig.STATUS_IGNORED
    modFormDisplay.PopulateErrors m_errors
    modFormDisplay.SetStatus "Ignored '" & spellErr.OriginalWord & "'."
    SelectError m_currentIndex
End Sub

Public Sub IgnoreAll()
    Dim spellErr  As clsSpellError
    Dim target    As String
    Dim i         As Long
    Dim candidate As clsSpellError
    Dim count     As Long

    If Not TryCurrent(spellErr) Then Exit Sub
    target = spellErr.OriginalWord

    For i = 1 To m_errors.Count
        Set candidate = m_errors.Item(i)
        If candidate.Status = modConfig.STATUS_PENDING Then
            If modUtilities.WordsEqual(candidate.OriginalWord, target, modConfig.CaseSensitive) Then
                candidate.Status = modConfig.STATUS_IGNORED
                count = count + 1
            End If
        End If
    Next i

    modFormDisplay.PopulateErrors m_errors
    modFormDisplay.SetStatus "Ignored all " & count & " occurrence(s) of '" & target & "'."
    SelectError m_currentIndex
End Sub

'==============================================================================
' REPLACE
'==============================================================================

Public Sub ReplaceCurrent()
    Dim spellErr As clsSpellError
    Dim newWord  As String

    If Not TryCurrent(spellErr) Then Exit Sub
    newWord = Trim$(modFormDisplay.SuggestionText())
    If LenB(newWord) = 0 Then
        modErrorHandler.ShowInfo "Please enter or choose a replacement word first."
        Exit Sub
    End If

    If Not modErrorHandler.Confirm("Replace '" & spellErr.OriginalWord & _
            "' with '" & newWord & "' in this annotation?") Then Exit Sub

    If modReplaceEngine.ReplaceOne(spellErr, newWord) Then
        modFormDisplay.PopulateErrors m_errors
        modFormDisplay.SetStatus "Replaced '" & spellErr.OriginalWord & "' with '" & newWord & "'."
        SelectError m_currentIndex
    Else
        modErrorHandler.ShowInfo "This object type cannot be changed automatically." & vbCrLf & _
                                 "Please edit it manually in CATIA."
    End If
End Sub

Public Sub ReplaceAllMatching()
    Dim spellErr As clsSpellError
    Dim newWord  As String
    Dim oldWord  As String
    Dim count    As Long

    If Not TryCurrent(spellErr) Then Exit Sub
    newWord = Trim$(modFormDisplay.SuggestionText())
    If LenB(newWord) = 0 Then
        modErrorHandler.ShowInfo "Please enter or choose a replacement word first."
        Exit Sub
    End If
    oldWord = spellErr.OriginalWord

    If Not modErrorHandler.Confirm("Replace EVERY occurrence of '" & oldWord & _
            "' with '" & newWord & "' in the whole drawing?") Then Exit Sub

    count = modReplaceEngine.ReplaceAll(m_errors, oldWord, newWord)
    modFormDisplay.PopulateErrors m_errors
    modFormDisplay.SetStatus "Replaced " & count & " occurrence(s) of '" & oldWord & "'."
    SelectError m_currentIndex
End Sub

'==============================================================================
' REFRESH / EXPORT
'==============================================================================

Public Sub RefreshScan()
    modConfig.ReloadCompanyDictionary
    RunScan
End Sub

Public Sub ExportReport()
    If m_errors Is Nothing Then
        modErrorHandler.ShowInfo "There is nothing to export. Run a scan first."
        Exit Sub
    End If
    If m_errors.Count = 0 Then
        modErrorHandler.ShowInfo "There are no spelling errors to export."
        Exit Sub
    End If
    modExcelExport.ExportToExcel m_errors, m_drawingName
    modFormDisplay.SetStatus "Report exported to Excel."
End Sub

'==============================================================================
' PRIVATE HELPERS
'==============================================================================

Private Function TryGetDrawing(ByRef doc As Object) As Boolean
    On Error Resume Next
    Set doc = CATIA.ActiveDocument
    On Error GoTo 0

    If doc Is Nothing Then
        modErrorHandler.ShowInfo modConfig.MSG_NO_DOCUMENT
        modFormDisplay.SetStatus modConfig.MSG_NO_DOCUMENT
        Exit Function
    End If

    If TypeName(doc) <> "DrawingDocument" Then
        modErrorHandler.ShowInfo modConfig.MSG_NOT_A_DRAWING
        modFormDisplay.SetStatus modConfig.MSG_NOT_A_DRAWING
        Set doc = Nothing
        Exit Function
    End If

    TryGetDrawing = True
End Function

Private Function SafeDocName(ByVal doc As Object) As String
    On Error Resume Next
    SafeDocName = doc.Name
    On Error GoTo 0
    If LenB(SafeDocName) = 0 Then SafeDocName = "(unsaved drawing)"
End Function

Private Function TryCurrent(ByRef spellErr As clsSpellError) As Boolean
    If m_errors Is Nothing Then Exit Function
    If m_errors.Count = 0 Then Exit Function
    If m_currentIndex < 0 Or m_currentIndex > m_errors.Count - 1 Then Exit Function
    Set spellErr = m_errors.Item(m_currentIndex + 1)
    TryCurrent = True
End Function
