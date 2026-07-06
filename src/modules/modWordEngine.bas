Attribute VB_Name = "modWordEngine"
'==============================================================================
' Module    : modWordEngine
' Project    : CATIA Drawing Spell Checker (POC)
' Layer      : Domain service
' Purpose    : Uses Microsoft Word's spelling engine through COM automation,
'              completely invisibly, as a pure spell-checking service. Word is
'              created once per scan, reused for every word, and always shut down
'              and released - no orphan WINWORD.EXE.
'
' Performance : Per-word verdicts and suggestions are cached in dictionaries, so
'               a word that appears 200 times costs exactly one Word round-trip.
'
' Binding     : Late bound (CreateObject) - no Word reference required, so the
'               macro is portable across machines.
'
' Dependencies : modConfig (language, compare mode), modUtilities (release),
'                modErrorHandler (logging).
'==============================================================================
Option Explicit

' Word constants reproduced locally (late binding gives us no enum names).
Private Const WD_ALERTS_NONE       As Long = 0   ' wdAlertsNone
Private Const WD_DO_NOT_SAVE       As Long = 0   ' wdDoNotSaveChanges

Private m_wordApp      As Object   ' Word.Application
Private m_wordDoc      As Object   ' a hidden blank document for suggestion context
Private m_correctCache As Object   ' Scripting.Dictionary  word -> Boolean (is correct)
Private m_suggestCache As Object   ' Scripting.Dictionary  word -> String  (suggestion)

'------------------------------------------------------------------------------
' Function : StartEngine
' Purpose  : Launches an invisible Word instance and prepares the caches. Safe
'            to call when already started.
' Returns  : True if Word is ready; False if Word could not be launched (the
'            caller then reports that spell checking is unavailable).
'------------------------------------------------------------------------------
Public Function StartEngine() As Boolean
    On Error GoTo Failed

    If Not m_wordApp Is Nothing Then
        StartEngine = True
        Exit Function
    End If

    Set m_wordApp = CreateObject("Word.Application")
    m_wordApp.Visible = False                 ' never show Word
    m_wordApp.DisplayAlerts = WD_ALERTS_NONE  ' never prompt
    Set m_wordDoc = m_wordApp.Documents.Add    ' context for GetSpellingSuggestions

    ' Best-effort: set the proofing language on the context document.
    On Error Resume Next
    m_wordDoc.Content.LanguageID = modConfig.LanguageId
    On Error GoTo Failed

    Set m_correctCache = CreateObject("Scripting.Dictionary")
    m_correctCache.CompareMode = modConfig.CompareMode
    Set m_suggestCache = CreateObject("Scripting.Dictionary")
    m_suggestCache.CompareMode = modConfig.CompareMode

    StartEngine = True
    Exit Function

Failed:
    modErrorHandler.Log "Word engine could not start: " & Err.Description
    StopEngine                ' release whatever was partially created
    StartEngine = False
End Function

'------------------------------------------------------------------------------
' Function : IsReady
' Purpose  : True if the engine is currently started.
'------------------------------------------------------------------------------
Public Function IsReady() As Boolean
    IsReady = Not (m_wordApp Is Nothing)
End Function

'------------------------------------------------------------------------------
' Function : IsCorrect
' Purpose  : Returns True if Word considers the word correctly spelled. Cached.
'            On any transient Word error the word is treated as correct so the
'            tool never reports a false mistake.
' Params   : word - a plain alphabetic word (already filtered by the tokenizer).
'------------------------------------------------------------------------------
Public Function IsCorrect(ByVal word As String) As Boolean
    Dim ok As Boolean

    If m_wordApp Is Nothing Then
        IsCorrect = True            ' engine down -> do not flag anything
        Exit Function
    End If

    If m_correctCache.Exists(word) Then
        IsCorrect = m_correctCache(word)
        Exit Function
    End If

    On Error Resume Next
    ok = m_wordApp.CheckSpelling(word)
    If Err.Number <> 0 Then ok = True
    On Error GoTo 0

    m_correctCache(word) = ok
    IsCorrect = ok
End Function

'------------------------------------------------------------------------------
' Function : Suggest
' Purpose  : Returns Word's top spelling suggestion for a word, or "" if there
'            is none. Cached.
'------------------------------------------------------------------------------
Public Function Suggest(ByVal word As String) As String
    Dim suggestions As Object
    Dim result As String

    If m_wordApp Is Nothing Then Exit Function

    If m_suggestCache.Exists(word) Then
        Suggest = m_suggestCache(word)
        Exit Function
    End If

    On Error Resume Next
    Set suggestions = m_wordApp.GetSpellingSuggestions(word)
    If Not suggestions Is Nothing Then
        If suggestions.Count > 0 Then result = suggestions.Item(1).Name
    End If
    On Error GoTo 0

    m_suggestCache(word) = result
    Suggest = result
End Function

'------------------------------------------------------------------------------
' Sub      : StopEngine
' Purpose  : Closes the context document, quits Word without saving, and releases
'            every reference. Fault-tolerant so cleanup always completes. This is
'            what prevents orphan WINWORD.EXE processes.
'------------------------------------------------------------------------------
Public Sub StopEngine()
    On Error Resume Next
    If Not m_wordDoc Is Nothing Then m_wordDoc.Close WD_DO_NOT_SAVE
    If Not m_wordApp Is Nothing Then m_wordApp.Quit WD_DO_NOT_SAVE
    On Error GoTo 0

    modUtilities.ReleaseObject m_wordDoc
    modUtilities.ReleaseObject m_wordApp
    Set m_correctCache = Nothing
    Set m_suggestCache = Nothing
End Sub
