Attribute VB_Name = "modUtilities"
'==============================================================================
' Module    : modUtilities
' Project    : CATIA Drawing Spell Checker (POC)
' Layer      : Foundation
' Purpose    : Small, reusable, side-effect-free helpers used across the app:
'              safe COM release, character classification, whole-word matching
'              and replacement, and simple formatting. Keeping these here removes
'              duplicated string/COM plumbing from the domain modules.
'
' Dependencies : modConfig (for ExtraWordLetters). No upward dependencies.
'==============================================================================
Option Explicit

'------------------------------------------------------------------------------
' Sub      : ReleaseObject
' Purpose  : Releases a COM/object reference safely. Centralised so every module
'            tears references down the same fault-tolerant way.
' Params   : obj - the reference to clear (ByRef).
'------------------------------------------------------------------------------
Public Sub ReleaseObject(ByRef obj As Object)
    On Error Resume Next
    Set obj = Nothing
    On Error GoTo 0
End Sub

'------------------------------------------------------------------------------
' Function : NowTimestamp
' Purpose  : Current date+time as a sortable string for logs and reports.
'------------------------------------------------------------------------------
Public Function NowTimestamp() As String
    NowTimestamp = Format$(Now, "yyyy-mm-dd hh:nn:ss")
End Function

'------------------------------------------------------------------------------
' Function : FormatCount
' Purpose  : Replaces the "{0}" placeholder in a template with a number. Used by
'            status messages such as MSG_ERRORS_FOUND.
'------------------------------------------------------------------------------
Public Function FormatCount(ByVal template As String, ByVal value As Long) As String
    FormatCount = Replace(template, "{0}", CStr(value))
End Function

'------------------------------------------------------------------------------
' Function : IsDigitChar
' Purpose  : True if the single character is an ASCII digit 0-9.
'------------------------------------------------------------------------------
Public Function IsDigitChar(ByVal ch As String) As Boolean
    Dim code As Long
    If LenB(ch) = 0 Then Exit Function
    code = AscW(Left$(ch, 1))
    IsDigitChar = (code >= 48 And code <= 57)
End Function

'------------------------------------------------------------------------------
' Function : IsLetterChar
' Purpose  : True if the single character counts as a word letter: A-Z, a-z, or
'            one of the configured extra letters (umlauts, eszett, ...).
'------------------------------------------------------------------------------
Public Function IsLetterChar(ByVal ch As String) As Boolean
    Dim code As Long
    If LenB(ch) = 0 Then Exit Function
    code = AscW(Left$(ch, 1))
    If (code >= 65 And code <= 90) Or (code >= 97 And code <= 122) Then
        IsLetterChar = True
    ElseIf InStr(1, modConfig.ExtraWordLetters(), ch, vbBinaryCompare) > 0 Then
        IsLetterChar = True
    End If
End Function

'------------------------------------------------------------------------------
' Function : ContainsDigit
' Purpose  : True if the text contains at least one ASCII digit.
'------------------------------------------------------------------------------
Public Function ContainsDigit(ByVal text As String) As Boolean
    Dim i As Long
    For i = 1 To Len(text)
        If IsDigitChar(Mid$(text, i, 1)) Then
            ContainsDigit = True
            Exit Function
        End If
    Next i
End Function

'------------------------------------------------------------------------------
' Function : ContainsAnyChar
' Purpose  : True if the text contains any character from the supplied set.
' Params   : text     - the string to inspect.
'            charSet  - the set of characters to look for.
'------------------------------------------------------------------------------
Public Function ContainsAnyChar(ByVal text As String, ByVal charSet As String) As Boolean
    Dim i As Long
    For i = 1 To Len(charSet)
        If InStr(1, text, Mid$(charSet, i, 1), vbBinaryCompare) > 0 Then
            ContainsAnyChar = True
            Exit Function
        End If
    Next i
End Function

'------------------------------------------------------------------------------
' Function : WordsEqual
' Purpose  : Compares two words honouring the case-sensitivity flag. Used by the
'            ignore-all and replace-all logic to match occurrences of a word.
'------------------------------------------------------------------------------
Public Function WordsEqual(ByVal a As String, ByVal b As String, ByVal caseSensitive As Boolean) As Boolean
    If caseSensitive Then
        WordsEqual = (StrComp(a, b, vbBinaryCompare) = 0)
    Else
        WordsEqual = (StrComp(a, b, vbTextCompare) = 0)
    End If
End Function

'------------------------------------------------------------------------------
' Function : ReplaceWholeWord
' Purpose  : Replaces only WHOLE-WORD occurrences of oldWord with newWord, so
'            replacing "the" never corrupts "theory". Honours case-sensitivity.
' Params   : text          - source text.
'            oldWord       - word to find.
'            newWord       - replacement.
'            caseSensitive - comparison mode.
'            replacedCount - (out) number of replacements performed.
' Returns  : The resulting text.
'------------------------------------------------------------------------------
Public Function ReplaceWholeWord(ByVal text As String, _
                                 ByVal oldWord As String, _
                                 ByVal newWord As String, _
                                 ByVal caseSensitive As Boolean, _
                                 Optional ByRef replacedCount As Long) As String
    Dim compareMode As VbCompareMethod
    Dim result As String
    Dim searchStart As Long
    Dim foundPos As Long
    Dim wordLen As Long

    replacedCount = 0
    If LenB(text) = 0 Or LenB(oldWord) = 0 Then
        ReplaceWholeWord = text
        Exit Function
    End If

    If caseSensitive Then compareMode = vbBinaryCompare Else compareMode = vbTextCompare
    wordLen = Len(oldWord)
    searchStart = 1

    Do
        foundPos = InStr(searchStart, text, oldWord, compareMode)
        If foundPos = 0 Then
            result = result & Mid$(text, searchStart)
            Exit Do
        End If

        If IsWholeWordAt(text, foundPos, wordLen) Then
            result = result & Mid$(text, searchStart, foundPos - searchStart) & newWord
            searchStart = foundPos + wordLen
            replacedCount = replacedCount + 1
        Else
            ' Not a standalone word - keep the original character and move on.
            result = result & Mid$(text, searchStart, foundPos - searchStart + 1)
            searchStart = foundPos + 1
        End If
    Loop

    ReplaceWholeWord = result
End Function

'==============================================================================
' PRIVATE HELPERS
'==============================================================================

'------------------------------------------------------------------------------
' Function : IsWholeWordAt
' Purpose  : True if the match starting at startPos (length wordLen) is bounded
'            by non-word characters (or string edges) on both sides.
'------------------------------------------------------------------------------
Private Function IsWholeWordAt(ByVal text As String, _
                               ByVal startPos As Long, _
                               ByVal wordLen As Long) As Boolean
    Dim beforeOk As Boolean
    Dim afterOk As Boolean
    Dim afterPos As Long

    If startPos <= 1 Then
        beforeOk = True
    Else
        beforeOk = Not IsWordChar(Mid$(text, startPos - 1, 1))
    End If

    afterPos = startPos + wordLen
    If afterPos > Len(text) Then
        afterOk = True
    Else
        afterOk = Not IsWordChar(Mid$(text, afterPos, 1))
    End If

    IsWholeWordAt = beforeOk And afterOk
End Function

'------------------------------------------------------------------------------
' Function : IsWordChar
' Purpose  : True if the character is part of a word (letter or digit), i.e. it
'            would break whole-word boundaries.
'------------------------------------------------------------------------------
Private Function IsWordChar(ByVal ch As String) As Boolean
    IsWordChar = IsLetterChar(ch) Or IsDigitChar(ch)
End Function
