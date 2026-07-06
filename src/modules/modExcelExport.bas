Attribute VB_Name = "modExcelExport"
'==============================================================================
' Module    : modExcelExport
' Project    : CATIA Drawing Spell Checker (POC)
' Layer      : Domain service
' Purpose    : Exports the spelling results to a freshly created, auto-formatted
'              Excel worksheet (title, timestamp, bold coloured header, borders,
'              auto-fit, auto-filter, frozen header). Excel is created invisibly,
'              built, then made visible and handed to the user to review/save.
'
' COM safety : On success Excel is intentionally left open for the user, and our
'              local references are released. On failure, an invisible Excel is
'              quit so nothing is orphaned.
'
' Columns    : Date | Drawing Name | Sheet | View | Object Type |
'              Original Word | Suggested Word | Original Text | Status
'
' Dependencies : clsSpellError, modConfig, modUtilities, modErrorHandler.
'==============================================================================
Option Explicit

' Layout constants (no magic numbers below).
Private Const COL_COUNT       As Long = 9
Private Const TITLE_ROW       As Long = 1
Private Const SUBTITLE_ROW    As Long = 2
Private Const HEADER_ROW      As Long = 3
Private Const DATA_START_ROW  As Long = 4

' Excel enum values reproduced locally (late binding).
Private Const XL_CENTER       As Long = -4108   ' xlHAlignCenter
Private Const XL_CONTINUOUS   As Long = 1       ' xlContinuous
Private Const XL_THIN         As Long = 2       ' xlThin
Private Const XL_TITLE_SIZE   As Long = 14

'------------------------------------------------------------------------------
' Sub      : ExportToExcel
' Purpose  : Build and display the report.
' Params   : errs        - Collection of clsSpellError to export.
'            drawingName - the drawing's name for the report header.
'------------------------------------------------------------------------------
Public Sub ExportToExcel(ByVal errs As Collection, ByVal drawingName As String)
    Dim xlApp As Object
    Dim workbook As Object
    Dim sheet As Object
    Dim dataRows As Long

    On Error GoTo Failed

    Set xlApp = CreateObject("Excel.Application")
    xlApp.Visible = False
    Set workbook = xlApp.Workbooks.Add
    Set sheet = workbook.Worksheets(1)
    sheet.Name = modConfig.EXPORT_SHEET_NAME

    BuildHeader sheet, drawingName
    dataRows = FillData(sheet, errs, drawingName)
    FormatSheet sheet, dataRows

    xlApp.Visible = True                 ' hand the finished report to the user
    FreezeHeader xlApp, sheet            ' best-effort, needs a visible window

    ' Release our references but leave Excel open for the user to save.
    modUtilities.ReleaseObject sheet
    modUtilities.ReleaseObject workbook
    modUtilities.ReleaseObject xlApp
    Exit Sub

Failed:
    modErrorHandler.HandleError "modExcelExport.ExportToExcel", Err.Number, Err.Description
    ' Avoid an orphan invisible Excel if we failed before showing it.
    On Error Resume Next
    If Not xlApp Is Nothing Then
        If xlApp.Visible = False Then xlApp.Quit
    End If
    modUtilities.ReleaseObject sheet
    modUtilities.ReleaseObject workbook
    modUtilities.ReleaseObject xlApp
End Sub

'==============================================================================
' PRIVATE HELPERS
'==============================================================================

'------------------------------------------------------------------------------
' Sub      : BuildHeader  - writes the title, subtitle and column headers.
'------------------------------------------------------------------------------
Private Sub BuildHeader(ByVal sheet As Object, ByVal drawingName As String)
    Dim headers As Variant
    Dim c As Long

    sheet.Cells(TITLE_ROW, 1).value = modConfig.APP_TITLE & " - " & drawingName
    sheet.Cells(SUBTITLE_ROW, 1).value = "Generated: " & modUtilities.NowTimestamp()

    headers = Array("Date", "Drawing Name", "Sheet", "View", "Object Type", _
                    "Original Word", "Suggested Word", "Original Text", "Status")
    For c = 0 To UBound(headers)
        sheet.Cells(HEADER_ROW, c + 1).value = headers(c)
    Next c
End Sub

'------------------------------------------------------------------------------
' Function : FillData  - writes one row per error. Returns the row count.
'------------------------------------------------------------------------------
Private Function FillData(ByVal sheet As Object, ByVal errs As Collection, _
                          ByVal drawingName As String) As Long
    Dim i As Long
    Dim r As Long
    Dim spellErr As clsSpellError
    Dim todayText As String

    If errs Is Nothing Then Exit Function
    todayText = Format$(Date, "yyyy-mm-dd")
    r = DATA_START_ROW

    For i = 1 To errs.Count
        Set spellErr = errs.Item(i)
        sheet.Cells(r, 1).value = todayText
        sheet.Cells(r, 2).value = drawingName
        sheet.Cells(r, 3).value = spellErr.SheetName
        sheet.Cells(r, 4).value = spellErr.ViewName
        sheet.Cells(r, 5).value = spellErr.ObjectType
        sheet.Cells(r, 6).value = spellErr.OriginalWord
        sheet.Cells(r, 7).value = spellErr.Suggestion
        sheet.Cells(r, 8).value = spellErr.OriginalText
        sheet.Cells(r, 9).value = spellErr.Status
        r = r + 1
    Next i

    FillData = errs.Count
End Function

'------------------------------------------------------------------------------
' Sub      : FormatSheet  - applies the auto-formatting.
'------------------------------------------------------------------------------
Private Sub FormatSheet(ByVal sheet As Object, ByVal dataRows As Long)
    Dim lastRow As Long

    lastRow = DATA_START_ROW + dataRows - 1
    If lastRow < HEADER_ROW Then lastRow = HEADER_ROW

    ' Title row.
    With sheet.Range(sheet.Cells(TITLE_ROW, 1), sheet.Cells(TITLE_ROW, COL_COUNT))
        .Merge
        .Font.Bold = True
        .Font.Size = XL_TITLE_SIZE
    End With

    ' Subtitle row.
    sheet.Range(sheet.Cells(SUBTITLE_ROW, 1), sheet.Cells(SUBTITLE_ROW, COL_COUNT)).Merge

    ' Header row - bold, coloured fill, white text, centred.
    With sheet.Range(sheet.Cells(HEADER_ROW, 1), sheet.Cells(HEADER_ROW, COL_COUNT))
        .Font.Bold = True
        .Font.Color = modConfig.EXPORT_HEADER_FONT_RGB
        .Interior.Color = modConfig.EXPORT_HEADER_FILL_RGB
        .HorizontalAlignment = XL_CENTER
    End With

    ' Borders around the whole table (header + data).
    With sheet.Range(sheet.Cells(HEADER_ROW, 1), sheet.Cells(lastRow, COL_COUNT)).Borders
        .LineStyle = XL_CONTINUOUS
        .Weight = XL_THIN
    End With

    ' Auto-fit, then cap and wrap the long "Original Text" column.
    sheet.Columns.AutoFit
    sheet.Columns(8).ColumnWidth = 50
    sheet.Columns(8).WrapText = True

    ' Filter on the header row.
    sheet.Range(sheet.Cells(HEADER_ROW, 1), sheet.Cells(lastRow, COL_COUNT)).AutoFilter
End Sub

'------------------------------------------------------------------------------
' Sub      : FreezeHeader  - freezes rows above the data (best-effort).
'   Requires a visible window, so it runs after Visible = True and is guarded.
'------------------------------------------------------------------------------
Private Sub FreezeHeader(ByVal xlApp As Object, ByVal sheet As Object)
    On Error Resume Next
    sheet.Activate
    sheet.Cells(DATA_START_ROW, 1).Select
    xlApp.ActiveWindow.FreezePanes = True
End Sub
