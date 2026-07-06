VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "clsAnnotation"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
'==============================================================================
' Class      : clsAnnotation
' Project    : CATIA Drawing Spell Checker (POC)
' Layer      : Foundation (data model)
' Purpose    : Represents one extractable piece of text discovered in the
'              drawing, together with the metadata needed to (a) report its
'              location, (b) navigate to it, and (c) write a correction back to
'              the original CATIA object.
'
' Created by : modDrawingReader
' Consumed by: modTokenizer (via OriginalText), modController, modNavigation,
'              modReplaceEngine, modExcelExport.
'
' Note       : This is a plain data holder. Public fields are used deliberately
'              for readability; the only logic is the LocationDescription helper
'              and releasing the held CATIA reference on teardown.
'==============================================================================
Option Explicit

'--- Location -----------------------------------------------------------------
Public SheetName    As String   ' owning sheet's display name
Public SheetIndex   As Long     ' 1-based index into DrawingDocument.Sheets
Public ViewName     As String   ' owning view's name (or BACKGROUND_VIEW_LABEL)
Public ViewIndex    As Long     ' 1-based index into Sheet.Views

'--- Content ------------------------------------------------------------------
Public ObjectType   As String   ' "DrawingText" | "TableCell" | "Dimension"
Public OriginalText As String   ' the full, unmodified text of the item

'--- Table-cell coordinates (0 when not a table cell) -------------------------
Public RowIndex     As Long
Public ColumnIndex  As Long

'--- Live CATIA reference (used for navigation / replacement) -----------------
Public CatiaObject  As Object

'------------------------------------------------------------------------------
' Property : LocationDescription (read-only)
' Purpose  : A single human-readable string describing where this annotation
'            lives, for the status display and tool-tips.
'------------------------------------------------------------------------------
Public Property Get LocationDescription() As String
    Dim loc As String
    loc = "Sheet '" & SheetName & "', View '" & ViewName & "', " & ObjectType
    If RowIndex > 0 Then
        loc = loc & " (row " & RowIndex & ", col " & ColumnIndex & ")"
    End If
    LocationDescription = loc
End Property

'------------------------------------------------------------------------------
' Class teardown: release the COM reference so we never hold CATIA objects
' longer than necessary.
'------------------------------------------------------------------------------
Private Sub Class_Terminate()
    Set CatiaObject = Nothing
End Sub
