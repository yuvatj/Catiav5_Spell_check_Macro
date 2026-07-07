VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "clsSpellError"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
'==============================================================================
' Class      : clsSpellError
' Project    : CATIA Drawing Spell Checker (POC)
' Layer      : Foundation (data model)
' Purpose    : Represents one misspelled word found inside an annotation, plus
'              the chosen suggestion and the review status. Holds a back-
'              reference to its clsAnnotation so the UI, navigation, replace and
'              export code can reach the location and the live CATIA object
'              without passing extra parameters around.
'
' Status values are defined in modConfig (STATUS_PENDING / IGNORED / REPLACED).
'==============================================================================
Option Explicit

Public OriginalWord As String        ' the exact token flagged as misspelled
Public Suggestion   As String        ' Word's top suggestion ("" if none)
Public Status       As String        ' one of modConfig.STATUS_*
Public Annotation   As clsAnnotation  ' the item this word came from

'==============================================================================
' Read-only pass-throughs to the owning annotation, so callers never have to
' reach through .Annotation themselves (and are safe if it is missing).
'==============================================================================

Public Property Get SheetName() As String
    If Not Annotation Is Nothing Then SheetName = Annotation.SheetName
End Property

Public Property Get ViewName() As String
    If Not Annotation Is Nothing Then ViewName = Annotation.ViewName
End Property

Public Property Get ObjectType() As String
    If Not Annotation Is Nothing Then ObjectType = Annotation.ObjectType
End Property

Public Property Get OriginalText() As String
    If Not Annotation Is Nothing Then OriginalText = Annotation.OriginalText
End Property

'------------------------------------------------------------------------------
' Class teardown: drop the annotation reference.
'------------------------------------------------------------------------------
Private Sub Class_Terminate()
    Set Annotation = Nothing
End Sub
