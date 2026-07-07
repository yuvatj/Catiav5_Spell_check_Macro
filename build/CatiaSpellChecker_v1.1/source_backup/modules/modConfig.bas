Attribute VB_Name = "modConfig"
'==============================================================================
' Module    : modConfig
' Project    : CATIA Drawing Spell Checker (POC)
' Layer      : Foundation  (leaf module - depends on nothing in this project)
' Purpose    : Single source of truth for every tunable value, message, and
'              configuration list used by the application. Keeping all of this
'              here is what allows the rest of the code to contain NO magic
'              numbers and NO hard-coded literals.
'
' Configurable surface (per the project brief):
'     - Ignored words           -> IsIgnoredExactWord(), company dictionary file
'     - Company dictionary       -> ResolveDictionaryPath(), LoadCompanyDictionary()
'     - Ignored patterns         -> IGNORE_TOKENS_CONTAINING_DIGITS, SpecialSymbolChars()
'     - Case sensitivity         -> CaseSensitive property
'     - Language                  -> LanguageId property (Word WdLanguageID)
'
' Dependencies : Windows "Scripting.Dictionary" (late bound). No project module
'                dependencies, so modConfig stays a leaf in the dependency graph.
' Notes       : VBA host is Office 2016 / VBA7 inside CATIA V5 R24.
'==============================================================================
Option Explicit

'------------------------------------------------------------------------------
' SECTION 1 - Application identity
'------------------------------------------------------------------------------
Public Const APP_TITLE              As String = "CATIA Drawing Spell Checker"
Public Const APP_VERSION            As String = "1.0.0 (POC)"

'------------------------------------------------------------------------------
' SECTION 2 - Spell-check language (Microsoft Word WdLanguageID values)
'   Common engineering values:
'       1033 = English (United States)
'       2057 = English (United Kingdom)
'       1031 = German (Germany)
'   Change DEFAULT_LANGUAGE_ID to suit the drawings you check, or set it at run
'   time via the LanguageId property (e.g. from a future settings screen).
'------------------------------------------------------------------------------
Public Const DEFAULT_LANGUAGE_ID    As Long = 1033

'------------------------------------------------------------------------------
' SECTION 3 - Word-matching behaviour
'   CASE_SENSITIVE controls how the ignore lists are compared and is the default
'   for replacement matching. MIN_WORD_LENGTH lets the tokenizer drop single
'   letters (e.g. a stray "A" callout) before they ever reach Word.
'------------------------------------------------------------------------------
Public Const DEFAULT_CASE_SENSITIVE As Boolean = False
Public Const MIN_WORD_LENGTH        As Long = 2

'------------------------------------------------------------------------------
' SECTION 4 - Tokenizer / ignore-pattern rules
'   IGNORE_TOKENS_CONTAINING_DIGITS = True makes the tokenizer skip anything with
'   a digit in it. This single rule already covers the bulk of the brief's
'   examples: M8, M6, R0.5, 12mm, ISO numbers, DIN numbers, and part numbers.
'   SpecialSymbolChars() (built below) covers the symbol cases: Ø20, 45 degrees,
'   diameter/plus-minus callouts, etc.
'------------------------------------------------------------------------------
Public Const IGNORE_TOKENS_CONTAINING_DIGITS As Boolean = True

'   Pure-letter tokens that must still be ignored even though they contain no
'   digit or symbol (standards prefixes and bare units). Pipe-delimited so it is
'   trivial to extend. Comparison honours the CaseSensitive setting.
Private Const IGNORED_EXACT_WORDS As String = _
    "DIN|ISO|EN|ANSI|ASME|JIS|GOST|" & _
    "mm|cm|dm|m|km|um|nm|in|ft|" & _
    "deg|rad|kg|g|mg|N|Nm|kN|Pa|kPa|MPa|bar|" & _
    "min|max|typ|ref|qty|pcs|no|dia|rad"

'------------------------------------------------------------------------------
' SECTION 5 - Custom (company) dictionary
'   CATIA VBA has no reliable "folder of the running macro", so the deployer
'   points DEFAULT_DICTIONARY_PATH at a shared or local location. If the file is
'   missing or unreadable, custom terms are simply skipped (safe fallback) - the
'   application still runs. Set DictionaryPath at run time to override.
'------------------------------------------------------------------------------
Public Const DEFAULT_DICTIONARY_PATH As String = "C:\CATIA_SpellCheck\CompanyDictionary.txt"
Public Const DICTIONARY_COMMENT_PREFIX As String = "#"

'------------------------------------------------------------------------------
' SECTION 6 - Scripting.Dictionary compare modes (avoid magic numbers)
'   These mirror the VBA constants but are defined locally because the Scripting
'   library is late bound (no early reference required for portability).
'------------------------------------------------------------------------------
Private Const COMPARE_BINARY As Long = 0   ' case-sensitive
Private Const COMPARE_TEXT   As Long = 1   ' case-insensitive

'------------------------------------------------------------------------------
' SECTION 7 - User-facing status messages (kept here so the UI has no literals)
'------------------------------------------------------------------------------
Public Const MSG_READY            As String = "Ready."
Public Const MSG_SCANNING         As String = "Scanning drawing..."
Public Const MSG_CHECKING         As String = "Checking spelling..."
Public Const MSG_NO_ANNOTATIONS   As String = "Completed - no readable annotations were found."
Public Const MSG_NO_ERRORS        As String = "Completed - no spelling mistakes found."
Public Const MSG_ERRORS_FOUND     As String = "Completed - {0} error(s) found."   ' {0} = count
Public Const MSG_NO_DOCUMENT      As String = "No CATIA document is open."
Public Const MSG_NOT_A_DRAWING    As String = "The active document is not a CATDrawing."
Public Const MSG_WORD_UNAVAILABLE As String = "Microsoft Word could not be started - spell checking is unavailable."

'------------------------------------------------------------------------------
' SECTION 7b - Spell-error status values (used by clsSpellError and the report)
'------------------------------------------------------------------------------
Public Const STATUS_PENDING  As String = "Pending"
Public Const STATUS_IGNORED  As String = "Ignored"
Public Const STATUS_REPLACED As String = "Replaced"

'------------------------------------------------------------------------------
' SECTION 7c - Drawing reader options
'   The reader always extracts drawing Texts. Tables and Dimensions are read when
'   enabled below; both paths are fully guarded, so if your CATIA build exposes
'   them differently the scan still succeeds (those items are simply skipped).
'------------------------------------------------------------------------------
Public Const READ_TEXTS            As Boolean = True
Public Const READ_TABLES           As Boolean = True
Public Const READ_DIMENSIONS       As Boolean = True
Public Const BACKGROUND_VIEW_LABEL As String = "<Background>"

'------------------------------------------------------------------------------
' SECTION 7d - Diagnostic logging (optional, fully fault-tolerant)
'   When LOG_ENABLED is True, modErrorHandler appends timestamped lines to
'   LOG_FILE_PATH. A missing folder or locked file never interrupts the app.
'------------------------------------------------------------------------------
Public Const LOG_ENABLED   As Boolean = True
Public Const LOG_FILE_PATH As String = "C:\CATIA_SpellCheck\SpellChecker.log"

'------------------------------------------------------------------------------
' SECTION 7e - Excel export formatting (no magic numbers downstream)
'------------------------------------------------------------------------------
Public Const EXPORT_SHEET_NAME      As String = "Spelling Report"
Public Const EXPORT_HEADER_FILL_RGB As Long = 12419407   ' RGB(79,129,189) steel blue
Public Const EXPORT_HEADER_FONT_RGB As Long = 16777215   ' RGB(255,255,255) white

'------------------------------------------------------------------------------
' SECTION 8 - Module-level state (run-time overrides + lazy caches)
'------------------------------------------------------------------------------
Private m_languageId       As Long      ' 0 until first read; then DEFAULT or override
Private m_caseSensitive    As Long      ' tri-state: 0 = unset, 1 = True, -1 = False
Private m_dictionaryPath   As String    ' "" until set; then overrides the default
Private m_ignoreWords      As Object    ' cached Scripting.Dictionary of ignore terms

'==============================================================================
' PROPERTIES - run-time configurable surface
'==============================================================================

'------------------------------------------------------------------------------
' Property : LanguageId
' Purpose  : Word WdLanguageID used for spell checking. Defaults to
'            DEFAULT_LANGUAGE_ID until overridden.
'------------------------------------------------------------------------------
Public Property Get LanguageId() As Long
    If m_languageId = 0 Then m_languageId = DEFAULT_LANGUAGE_ID
    LanguageId = m_languageId
End Property
Public Property Let LanguageId(ByVal value As Long)
    m_languageId = value
End Property

'------------------------------------------------------------------------------
' Property : CaseSensitive
' Purpose  : Whether word/ignore comparisons are case sensitive. Defaults to
'            DEFAULT_CASE_SENSITIVE. Stored tri-state so the default is honoured
'            until explicitly set.
'------------------------------------------------------------------------------
Public Property Get CaseSensitive() As Boolean
    If m_caseSensitive = 0 Then
        CaseSensitive = DEFAULT_CASE_SENSITIVE
    Else
        CaseSensitive = (m_caseSensitive = 1)
    End If
End Property
Public Property Let CaseSensitive(ByVal value As Boolean)
    If value Then m_caseSensitive = 1 Else m_caseSensitive = -1
    Set m_ignoreWords = Nothing   ' compare mode changed -> rebuild ignore cache
End Property

'------------------------------------------------------------------------------
' Property : DictionaryPath
' Purpose  : Full path to the company dictionary file. Defaults to
'            DEFAULT_DICTIONARY_PATH until overridden.
'------------------------------------------------------------------------------
Public Property Get DictionaryPath() As String
    If LenB(m_dictionaryPath) = 0 Then
        DictionaryPath = DEFAULT_DICTIONARY_PATH
    Else
        DictionaryPath = m_dictionaryPath
    End If
End Property
Public Property Let DictionaryPath(ByVal value As String)
    m_dictionaryPath = value
    Set m_ignoreWords = Nothing   ' path changed -> rebuild ignore cache
End Property

'==============================================================================
' PUBLIC FUNCTIONS
'==============================================================================

'------------------------------------------------------------------------------
' Function : CompareMode
' Purpose  : Returns the Scripting.Dictionary compare mode that matches the
'            current CaseSensitive setting. Centralised so callers never embed
'            the 0/1 literal.
' Returns  : COMPARE_BINARY (case sensitive) or COMPARE_TEXT (case insensitive).
'------------------------------------------------------------------------------
Public Function CompareMode() As Long
    If CaseSensitive Then
        CompareMode = COMPARE_BINARY
    Else
        CompareMode = COMPARE_TEXT
    End If
End Function

'------------------------------------------------------------------------------
' Function : SpecialSymbolChars
' Purpose  : Returns the set of non-alphabetic symbol characters whose presence
'            in a token marks it as a code/dimension to ignore (Ø, degree, etc.).
'            Built with ChrW() so the source file stays plain ASCII and is immune
'            to .bas encoding problems (these glyphs are NOT all in Windows-1252).
' Returns  : A string containing each special character once.
'------------------------------------------------------------------------------
Public Function SpecialSymbolChars() As String
    Dim s As String
    s = ChrW(&HD8)    ' U+00D8  Ø  capital O with stroke (diameter)
    s = s & ChrW(&HF8)    ' U+00F8  ø  small o with stroke
    s = s & ChrW(&H2300)  ' U+2300  diameter sign
    s = s & ChrW(&HB0)    ' U+00B0  degree sign
    s = s & ChrW(&HB1)    ' U+00B1  plus-minus
    s = s & ChrW(&HD7)    ' U+00D7  multiplication sign
    s = s & ChrW(&HF7)    ' U+00F7  division sign
    s = s & ChrW(&H2205)  ' U+2205  empty set (sometimes used for diameter)
    s = s & ChrW(&HB5)    ' U+00B5  micro sign
    s = s & ChrW(&H3A9)   ' U+03A9  ohm (Greek capital omega)
    s = s & ChrW(&H2032)  ' U+2032  prime (feet / minutes)
    s = s & ChrW(&H2033)  ' U+2033  double prime (inches / seconds)
    SpecialSymbolChars = s
End Function

'------------------------------------------------------------------------------
' Function : ExtraWordLetters
' Purpose  : Letters beyond A-Z that should still count as part of a word, so
'            German (and similar) terms are tokenised as one word instead of
'            being split. Built with ChrW() to keep the source plain ASCII.
' Returns  : A string containing each extra word letter (both cases).
'------------------------------------------------------------------------------
Public Function ExtraWordLetters() As String
    Dim s As String
    s = ChrW(&HC4) & ChrW(&HE4)   ' U+00C4/00E4  A-umlaut / a-umlaut
    s = s & ChrW(&HD6) & ChrW(&HF6)   ' U+00D6/00F6  O-umlaut / o-umlaut
    s = s & ChrW(&HDC) & ChrW(&HFC)   ' U+00DC/00FC  U-umlaut / u-umlaut
    s = s & ChrW(&HDF)                 ' U+00DF       eszett
    ExtraWordLetters = s
End Function

'------------------------------------------------------------------------------
' Function : IsIgnoredExactWord
' Purpose  : True if the given word is on an ignore list - either the built-in
'            standards/units list or the company dictionary. Used by the
'            tokenizer to drop accepted terms before they reach Word.
' Params   : word - the candidate token (already trimmed by the caller).
' Returns  : True if the word should be treated as correct/ignored.
'------------------------------------------------------------------------------
Public Function IsIgnoredExactWord(ByVal word As String) As Boolean
    If LenB(word) = 0 Then Exit Function
    EnsureIgnoreListLoaded
    IsIgnoredExactWord = m_ignoreWords.Exists(word)
End Function

'------------------------------------------------------------------------------
' Function : ResolveDictionaryPath
' Purpose  : Returns a usable company-dictionary path, or "" if none can be
'            found. Honours a run-time override first, then the default path,
'            and verifies the file actually exists so callers get a safe answer.
' Returns  : Existing file path, or "" when no dictionary is available.
'------------------------------------------------------------------------------
Public Function ResolveDictionaryPath() As String
    Dim candidate As String
    candidate = DictionaryPath                      ' override or default
    On Error Resume Next                            ' Dir can raise on bad paths
    If LenB(candidate) > 0 Then
        If LenB(Dir(candidate)) > 0 Then ResolveDictionaryPath = candidate
    End If
    On Error GoTo 0
End Function

'------------------------------------------------------------------------------
' Sub      : ReloadCompanyDictionary
' Purpose  : Drops the cached ignore list so the next lookup re-reads the
'            dictionary file. Call after the user edits the dictionary or changes
'            the path (the "Refresh" use case).
'------------------------------------------------------------------------------
Public Sub ReloadCompanyDictionary()
    Set m_ignoreWords = Nothing
End Sub

'------------------------------------------------------------------------------
' Function : AddWordToDictionary
' Purpose  : Appends a term to the company dictionary file and updates the
'            in-memory ignore cache immediately, so the word is treated as
'            correct for the rest of this session without needing a re-scan.
' Params   : word - the term to accept (as flagged, e.g. spellErr.OriginalWord).
' Returns  : True if the word is now ignored (already known, or appended
'            successfully); False if the file could not be written.
'------------------------------------------------------------------------------
Public Function AddWordToDictionary(ByVal word As String) As Boolean
    Dim fileNum As Integer

    word = Trim$(word)
    If LenB(word) = 0 Then Exit Function

    EnsureIgnoreListLoaded
    If m_ignoreWords.Exists(word) Then
        AddWordToDictionary = True   ' already accepted - nothing to write
        Exit Function
    End If

    On Error GoTo Fail
    fileNum = FreeFile
    Open DictionaryPath For Append As #fileNum
    Print #fileNum, word
    Close #fileNum
    On Error GoTo 0

    m_ignoreWords.Add word, True
    AddWordToDictionary = True
    Exit Function

Fail:
    On Error Resume Next
    If fileNum <> 0 Then Close #fileNum
    On Error GoTo 0
End Function

'==============================================================================
' PRIVATE HELPERS
'==============================================================================

'------------------------------------------------------------------------------
' Sub      : EnsureIgnoreListLoaded
' Purpose  : Lazily builds the cached ignore dictionary the first time it is
'            needed: the built-in standards/units list plus every term from the
'            company dictionary file. Uses the configured compare mode so
'            case-sensitivity is respected.
'------------------------------------------------------------------------------
Private Sub EnsureIgnoreListLoaded()
    If Not m_ignoreWords Is Nothing Then Exit Sub

    Set m_ignoreWords = CreateObject("Scripting.Dictionary")
    m_ignoreWords.CompareMode = CompareMode()

    AddDelimitedWords m_ignoreWords, IGNORED_EXACT_WORDS, "|"
    LoadCompanyDictionary m_ignoreWords
End Sub

'------------------------------------------------------------------------------
' Sub      : AddDelimitedWords
' Purpose  : Splits a delimited string and adds each non-empty, trimmed token to
'            the target dictionary (duplicates ignored).
' Params   : target    - Scripting.Dictionary to populate.
'            list      - delimited source string.
'            delimiter - the separator character.
'------------------------------------------------------------------------------
Private Sub AddDelimitedWords(ByVal target As Object, _
                              ByVal list As String, _
                              ByVal delimiter As String)
    Dim parts() As String
    Dim i As Long
    Dim token As String

    parts = Split(list, delimiter)
    For i = LBound(parts) To UBound(parts)
        token = Trim$(parts(i))
        If LenB(token) > 0 Then
            If Not target.Exists(token) Then target.Add token, True
        End If
    Next i
End Sub

'------------------------------------------------------------------------------
' Sub      : LoadCompanyDictionary
' Purpose  : Reads the company dictionary file (one term per line, '#' comments)
'            and adds each term to the target dictionary. Fully fault-tolerant:
'            a missing or locked file leaves the target unchanged. Uses intrinsic
'            VBA file I/O so modConfig keeps no project dependencies.
' Params   : target - Scripting.Dictionary to populate.
'------------------------------------------------------------------------------
Private Sub LoadCompanyDictionary(ByVal target As Object)
    Dim path As String
    Dim fileNum As Integer
    Dim lineText As String
    Dim term As String

    path = ResolveDictionaryPath()
    If LenB(path) = 0 Then Exit Sub      ' no dictionary available - safe fallback

    On Error GoTo CleanFail
    fileNum = FreeFile
    Open path For Input As #fileNum
    Do Until EOF(fileNum)
        Line Input #fileNum, lineText
        term = Trim$(lineText)
        If LenB(term) > 0 Then
            If Left$(term, Len(DICTIONARY_COMMENT_PREFIX)) <> DICTIONARY_COMMENT_PREFIX Then
                If Not target.Exists(term) Then target.Add term, True
            End If
        End If
    Loop
    Close #fileNum
    Exit Sub

CleanFail:
    ' Never let a dictionary problem stop the application.
    On Error Resume Next
    If fileNum <> 0 Then Close #fileNum
    On Error GoTo 0
End Sub
