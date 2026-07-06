Attribute VB_Name = "modReplaceEngine"
'==============================================================================
' Module    : modReplaceEngine
' Project    : CATIA Drawing Spell Checker (POC)
' Layer      : Domain service
' Purpose    : Performs the ONLY write operations in the application: replacing a
'              misspelled word with a chosen correction in the live CATIA object.
'              Confirmation is handled by the controller BEFORE these routines
'              run; here we just do the replacement safely.
'
' Scope rules (matches the brief and is documented for the user):
'   * ReplaceOne  - replaces the word within the SELECTED error's annotation.
'   * ReplaceAll  - replaces the word across EVERY annotation in the drawing.
'   Both use whole-word matching so "the" never corrupts "theory".
'
' Supported writes : DrawingText (.Text), TableCell (.SetCellString).
'                    Dimensions are read-only here (returning False) because
'                    setting dimension text via automation is build-specific and
'                    risky; the user is told to edit those manually.
'
' Dependencies : clsSpellError, clsAnnotation, modConfig, modUtilities,
'                modErrorHandler.
'==============================================================================
Option Explicit

'------------------------------------------------------------------------------
' Function : ReplaceOne
' Purpose  : Replace every whole-word occurrence of the error's word within its
'            own annotation, and write the result back to CATIA.
' Returns  : True if the object was modified; False if nothing changed or the
'            object type cannot be written.
'------------------------------------------------------------------------------
Public Function ReplaceOne(ByVal spellErr As clsSpellError, ByVal newWord As String) As Boolean
    Dim ann As clsAnnotation
    Dim replaced As Long

    On Error GoTo Failed

    If spellErr Is Nothing Then Exit Function
    Set ann = spellErr.Annotation
    If ann Is Nothing Then Exit Function

    replaced = ReplaceInAnnotation(ann, spellErr.OriginalWord, newWord)
    If replaced > 0 Then
        spellErr.Status = modConfig.STATUS_REPLACED
        ReplaceOne = True
    End If
    Exit Function

Failed:
    modErrorHandler.HandleError "modReplaceEngine.ReplaceOne", Err.Number, Err.Description
End Function

'------------------------------------------------------------------------------
' Function : ReplaceAll
' Purpose  : Replace oldWord with newWord in every pending matching error across
'            the whole drawing.
' Params   : errs    - the full Collection of clsSpellError.
'            oldWord - the misspelled word to replace.
'            newWord - the correction.
' Returns  : Count of errors marked as replaced.
'------------------------------------------------------------------------------
Public Function ReplaceAll(ByVal errs As Collection, ByVal oldWord As String, _
                           ByVal newWord As String) As Long
    Dim i As Long
    Dim spellErr As clsSpellError
    Dim count As Long

    If errs Is Nothing Then Exit Function

    For i = 1 To errs.Count
        Set spellErr = errs.Item(i)
        If spellErr.Status = modConfig.STATUS_PENDING Then
            If modUtilities.WordsEqual(spellErr.OriginalWord, oldWord, modConfig.CaseSensitive) Then
                If ReplaceOne(spellErr, newWord) Then count = count + 1
            End If
        End If
    Next i

    ReplaceAll = count
End Function

'==============================================================================
' PRIVATE HELPERS
'==============================================================================

'------------------------------------------------------------------------------
' Function : ReplaceInAnnotation
' Purpose  : Computes the corrected text (whole-word) and writes it back to the
'            CATIA object. Keeps the annotation's cached OriginalText in sync so
'            later replacements operate on current content.
' Returns  : Number of occurrences replaced (0 if none or write unsupported).
'------------------------------------------------------------------------------
Private Function ReplaceInAnnotation(ByVal ann As clsAnnotation, ByVal oldWord As String, _
                                     ByVal newWord As String) As Long
    Dim newText As String
    Dim count As Long

    newText = modUtilities.ReplaceWholeWord(ann.OriginalText, oldWord, newWord, _
                                            modConfig.CaseSensitive, count)
    If count = 0 Then Exit Function

    If WriteBackText(ann, newText) Then
        ann.OriginalText = newText
        ReplaceInAnnotation = count
    End If
End Function

'------------------------------------------------------------------------------
' Function : WriteBackText
' Purpose  : Writes newText into the underlying CATIA object based on its type.
' Returns  : True on success; False for unsupported types or on any error.
'------------------------------------------------------------------------------
Private Function WriteBackText(ByVal ann As clsAnnotation, ByVal newText As String) As Boolean
    On Error GoTo Failed

    Select Case ann.ObjectType
        Case "DrawingText"
            ann.CatiaObject.text = newText
            WriteBackText = True

        Case "TableCell"
            ann.CatiaObject.SetCellString ann.RowIndex, ann.ColumnIndex, newText
            WriteBackText = True

        Case Else
            ' Dimensions (and anything else) are not written automatically.
            WriteBackText = False
    End Select
    Exit Function

Failed:
    modErrorHandler.Log "WriteBack failed for " & ann.ObjectType & ": " & Err.Description
    WriteBackText = False
End Function
