Attribute VB_Name = "modTokenizer"
'==============================================================================
' Module    : modTokenizer
' Project    : CATIA Drawing Spell Checker (POC)
' Layer      : Domain service
' Purpose    : Turns a block of annotation text into the list of plain
'              alphabetic words that are worth spell-checking, and decides which
'              tokens to ignore. This is the rules-heaviest part of the app, so
'              it lives alone.
'
' Ignore rules (all configured in modConfig):
'   * shorter than MIN_WORD_LENGTH                      -> ignore
'   * contains a digit (IGNORE_TOKENS_CONTAINING_DIGITS) -> ignore  (M8, 12mm, DIN933, part nos)
'   * contains a special symbol (Ø, degree, +/-, ...)    -> ignore  (Ø20, 45 deg)
'   * on a built-in/company ignore list                  -> ignore  (DIN, ISO, mm, MPa, ...)
'   * not purely alphabetic                              -> ignore  (anything left with punctuation)
'
' Dependencies : modConfig, modUtilities.
'==============================================================================
Option Explicit

'------------------------------------------------------------------------------
' Function : ExtractCandidateWords
' Purpose  : Splits text into tokens and returns only those that should be sent
'            to Word for checking.
' Params   : text - the annotation text.
' Returns  : A Collection of String (may be empty, never Nothing).
'------------------------------------------------------------------------------
Public Function ExtractCandidateWords(ByVal text As String) As Collection
    Dim tokens As Collection
    Dim result As Collection
    Dim tok As Variant

    Set result = New Collection
    If LenB(text) > 0 Then
        Set tokens = SplitIntoTokens(text)
        For Each tok In tokens
            If Not IsIgnorableToken(CStr(tok)) Then
                result.Add CStr(tok)
            End If
        Next tok
    End If

    Set ExtractCandidateWords = result
End Function

'------------------------------------------------------------------------------
' Function : IsIgnorableToken
' Purpose  : Applies the ignore rules to a single token.
' Returns  : True if the token must NOT be spell-checked.
'------------------------------------------------------------------------------
Public Function IsIgnorableToken(ByVal token As String) As Boolean
    token = Trim$(token)

    ' Rule 1 - too short.
    If Len(token) < modConfig.MIN_WORD_LENGTH Then
        IsIgnorableToken = True
        Exit Function
    End If

    ' Rule 2 - contains a digit (covers M8, R0.5, 12mm, DIN/ISO numbers, part nos).
    If modConfig.IGNORE_TOKENS_CONTAINING_DIGITS Then
        If modUtilities.ContainsDigit(token) Then
            IsIgnorableToken = True
            Exit Function
        End If
    End If

    ' Rule 3 - contains an engineering symbol (Ø20, 45 degrees, +/- callouts).
    If modUtilities.ContainsAnyChar(token, modConfig.SpecialSymbolChars()) Then
        IsIgnorableToken = True
        Exit Function
    End If

    ' Rule 4 - explicitly accepted standard/unit/company term.
    If modConfig.IsIgnoredExactWord(token) Then
        IsIgnorableToken = True
        Exit Function
    End If

    ' Rule 5 - only purely alphabetic words reach Word.
    If Not IsAllLetters(token) Then
        IsIgnorableToken = True
        Exit Function
    End If

    IsIgnorableToken = False
End Function

'==============================================================================
' PRIVATE HELPERS
'==============================================================================

'------------------------------------------------------------------------------
' Function : SplitIntoTokens
' Purpose  : Walks the text and groups maximal runs of "token characters"
'            (letters, digits, special symbols) into tokens, breaking on
'            whitespace and punctuation. Keeping digits and symbols attached lets
'            items like "Ø20" or "12mm" survive as one unit so the digit/symbol
'            rules can recognise and ignore them.
' Returns  : A Collection of String tokens.
'------------------------------------------------------------------------------
Private Function SplitIntoTokens(ByVal text As String) As Collection
    Dim tokens As Collection
    Dim i As Long
    Dim ch As String
    Dim current As String

    Set tokens = New Collection
    For i = 1 To Len(text)
        ch = Mid$(text, i, 1)
        If IsTokenChar(ch) Then
            current = current & ch
        Else
            If LenB(current) > 0 Then tokens.Add current
            current = vbNullString
        End If
    Next i
    If LenB(current) > 0 Then tokens.Add current

    Set SplitIntoTokens = tokens
End Function

'------------------------------------------------------------------------------
' Function : IsTokenChar
' Purpose  : True if the character may be part of a token (letter, digit, or a
'            configured special symbol).
'------------------------------------------------------------------------------
Private Function IsTokenChar(ByVal ch As String) As Boolean
    If modUtilities.IsLetterChar(ch) Then
        IsTokenChar = True
    ElseIf modUtilities.IsDigitChar(ch) Then
        IsTokenChar = True
    ElseIf InStr(1, modConfig.SpecialSymbolChars(), ch, vbBinaryCompare) > 0 Then
        IsTokenChar = True
    End If
End Function

'------------------------------------------------------------------------------
' Function : IsAllLetters
' Purpose  : True if every character of the token is a word letter.
'------------------------------------------------------------------------------
Private Function IsAllLetters(ByVal token As String) As Boolean
    Dim i As Long
    For i = 1 To Len(token)
        If Not modUtilities.IsLetterChar(Mid$(token, i, 1)) Then Exit Function
    Next i
    IsAllLetters = True
End Function
