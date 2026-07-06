Attribute VB_Name = "modDrawingReader"
'==============================================================================
' Module    : modDrawingReader
' Project    : CATIA Drawing Spell Checker (POC)
' Layer      : Domain service
' Purpose    : Walks the active CATDrawing via the CATIA Automation API and
'              produces a flat Collection of clsAnnotation - one per readable
'              piece of text (drawing texts/notes/balloons, table cells, and
'              best-effort dimension text).
'
' Robustness : Every collection access and property read is guarded. An object
'              that the API cannot expose is skipped silently, so one bad item
'              never aborts the scan ("ignore safely").
'
' Object path: DrawingDocument -> Sheets -> Sheet -> Views -> View ->
'              Texts / Tables / Dimensions.
'
' Dependencies : clsAnnotation, modConfig.
'==============================================================================
Option Explicit

'------------------------------------------------------------------------------
' Function : ReadAnnotations
' Purpose  : Entry point - reads every sheet of the drawing.
' Params   : drawingDoc - the active DrawingDocument.
' Returns  : Collection of clsAnnotation (never Nothing; may be empty).
'------------------------------------------------------------------------------
Public Function ReadAnnotations(ByVal drawingDoc As Object) As Collection
    Dim result As Collection
    Dim sheets As Object
    Dim i As Long

    Set result = New Collection

    On Error Resume Next
    Set sheets = drawingDoc.Sheets
    If Not sheets Is Nothing Then
        For i = 1 To sheets.Count
            ReadSheet sheets.Item(i), i, result
        Next i
    End If
    On Error GoTo 0

    Set ReadAnnotations = result
End Function

'==============================================================================
' PRIVATE - one level per routine, each independently guarded.
'==============================================================================

'------------------------------------------------------------------------------
' Sub      : ReadSheet  - reads all views of a single sheet.
'------------------------------------------------------------------------------
Private Sub ReadSheet(ByVal sheet As Object, ByVal sheetIndex As Long, ByVal result As Collection)
    Dim sheetName As String
    Dim views As Object
    Dim j As Long

    On Error Resume Next
    sheetName = sheet.Name
    Set views = sheet.Views
    If Not views Is Nothing Then
        For j = 1 To views.Count
            ReadView views.Item(j), sheetName, sheetIndex, j, result
        Next j
    End If
End Sub

'------------------------------------------------------------------------------
' Sub      : ReadView  - dispatches to the per-type readers for one view.
'------------------------------------------------------------------------------
Private Sub ReadView(ByVal view As Object, ByVal sheetName As String, _
                     ByVal sheetIndex As Long, ByVal viewIndex As Long, _
                     ByVal result As Collection)
    Dim viewName As String

    On Error Resume Next
    viewName = view.Name
    If LenB(viewName) = 0 Then viewName = modConfig.BACKGROUND_VIEW_LABEL

    If modConfig.READ_TEXTS Then ReadTexts view, sheetName, sheetIndex, viewName, viewIndex, result
    If modConfig.READ_TABLES Then ReadTables view, sheetName, sheetIndex, viewName, viewIndex, result
    If modConfig.READ_DIMENSIONS Then ReadDimensions view, sheetName, sheetIndex, viewName, viewIndex, result
End Sub

'------------------------------------------------------------------------------
' Sub      : ReadTexts  - drawing texts, notes and text-based balloons.
'------------------------------------------------------------------------------
Private Sub ReadTexts(ByVal view As Object, ByVal sheetName As String, _
                      ByVal sheetIndex As Long, ByVal viewName As String, _
                      ByVal viewIndex As Long, ByVal result As Collection)
    Dim texts As Object
    Dim t As Object
    Dim s As String
    Dim k As Long

    On Error Resume Next
    Set texts = view.Texts
    If texts Is Nothing Then Exit Sub

    For k = 1 To texts.Count
        Set t = Nothing
        s = vbNullString
        Set t = texts.Item(k)
        If Not t Is Nothing Then s = t.text
        If LenB(Trim$(s)) > 0 Then
            AddAnnotation result, sheetName, sheetIndex, viewName, viewIndex, _
                          "DrawingText", s, t, 0, 0
        End If
    Next k
End Sub

'------------------------------------------------------------------------------
' Sub      : ReadTables  - every non-empty table cell.
'------------------------------------------------------------------------------
Private Sub ReadTables(ByVal view As Object, ByVal sheetName As String, _
                       ByVal sheetIndex As Long, ByVal viewName As String, _
                       ByVal viewIndex As Long, ByVal result As Collection)
    Dim tables As Object
    Dim tbl As Object
    Dim rowCount As Long, colCount As Long
    Dim r As Long, c As Long
    Dim s As String
    Dim k As Long

    On Error Resume Next
    Set tables = view.Tables
    If tables Is Nothing Then Exit Sub

    For k = 1 To tables.Count
        Set tbl = tables.Item(k)
        If Not tbl Is Nothing Then
            rowCount = tbl.NumberOfRows
            colCount = tbl.NumberOfColumns
            For r = 1 To rowCount
                For c = 1 To colCount
                    s = vbNullString
                    s = tbl.GetCellString(r, c)
                    If LenB(Trim$(s)) > 0 Then
                        AddAnnotation result, sheetName, sheetIndex, viewName, viewIndex, _
                                      "TableCell", s, tbl, r, c
                    End If
                Next c
            Next r
        End If
    Next k
End Sub

'------------------------------------------------------------------------------
' Sub      : ReadDimensions  - best-effort user/value dimension text.
'   Dimension text exposure varies between CATIA builds, so this is wrapped
'   tightly. If GetValue/GetText is not available the dimension is skipped.
'   Numeric dimension values are harmless: the tokenizer ignores them anyway.
'------------------------------------------------------------------------------
Private Sub ReadDimensions(ByVal view As Object, ByVal sheetName As String, _
                           ByVal sheetIndex As Long, ByVal viewName As String, _
                           ByVal viewIndex As Long, ByVal result As Collection)
    Dim dims As Object
    Dim oneDim As Object
    Dim dimValue As Object
    Dim s As String
    Dim k As Long

    On Error Resume Next
    Set dims = view.Dimensions
    If dims Is Nothing Then Exit Sub

    For k = 1 To dims.Count
        Set oneDim = dims.Item(k)
        Set dimValue = Nothing
        s = vbNullString
        If Not oneDim Is Nothing Then
            Set dimValue = oneDim.GetValue
            If Not dimValue Is Nothing Then s = dimValue.GetText(0)
        End If
        If LenB(Trim$(s)) > 0 Then
            AddAnnotation result, sheetName, sheetIndex, viewName, viewIndex, _
                          "Dimension", s, oneDim, 0, 0
        End If
    Next k
End Sub

'------------------------------------------------------------------------------
' Sub      : AddAnnotation  - builds a clsAnnotation and appends it to result.
'------------------------------------------------------------------------------
Private Sub AddAnnotation(ByVal result As Collection, ByVal sheetName As String, _
                          ByVal sheetIndex As Long, ByVal viewName As String, _
                          ByVal viewIndex As Long, ByVal objectType As String, _
                          ByVal text As String, ByVal catiaObject As Object, _
                          ByVal rowIndex As Long, ByVal columnIndex As Long)
    Dim ann As clsAnnotation
    Set ann = New clsAnnotation
    ann.SheetName = sheetName
    ann.SheetIndex = sheetIndex
    ann.ViewName = viewName
    ann.ViewIndex = viewIndex
    ann.ObjectType = objectType
    ann.OriginalText = text
    ann.RowIndex = rowIndex
    ann.ColumnIndex = columnIndex
    Set ann.CatiaObject = catiaObject
    result.Add ann
End Sub
