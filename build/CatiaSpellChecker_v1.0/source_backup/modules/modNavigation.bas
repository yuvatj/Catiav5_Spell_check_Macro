Attribute VB_Name = "modNavigation"
'==============================================================================
' Module    : modNavigation
' Project    : CATIA Drawing Spell Checker (POC)
' Layer      : Domain service
' Purpose    : When the user selects an error, try to bring the relevant part of
'              the drawing into view: activate the correct sheet and view, then
'              select (highlight) the underlying CATIA object so the user can see
'              exactly where the misspelling is.
'
' Best-effort: all steps are guarded. If the API will not let us select a given
'              object, we still activate the sheet/view; the form always shows
'              the textual location as a fallback.
'
' Note       : Uses the global CATIA application object provided by the host.
' Dependencies : clsSpellError, clsAnnotation.
'==============================================================================
Option Explicit

'------------------------------------------------------------------------------
' Sub      : NavigateTo
' Purpose  : Activate sheet + view of the error's annotation and select its
'            CATIA object. Parameter is named spellErr to avoid shadowing the
'            VBA Err object.
'------------------------------------------------------------------------------
Public Sub NavigateTo(ByVal spellErr As clsSpellError)
    Dim ann As clsAnnotation
    Dim doc As Object
    Dim sheet As Object
    Dim view As Object
    Dim selection As Object

    On Error Resume Next

    If spellErr Is Nothing Then Exit Sub
    Set ann = spellErr.Annotation
    If ann Is Nothing Then Exit Sub

    Set doc = CATIA.ActiveDocument
    If doc Is Nothing Then Exit Sub

    ' Activate the owning sheet, then the owning view.
    Set sheet = doc.sheets.Item(ann.SheetIndex)
    If Not sheet Is Nothing Then
        sheet.Activate
        Set view = sheet.Views.Item(ann.ViewIndex)
        If Not view Is Nothing Then view.Activate
    End If

    ' Try to select/highlight the actual object.
    Set selection = doc.selection
    If Not selection Is Nothing Then
        selection.Clear
        If Not ann.CatiaObject Is Nothing Then selection.Add ann.CatiaObject
    End If
End Sub

'------------------------------------------------------------------------------
' Sub      : ReframeOn
' Purpose  : Zooms/pans the active viewer so the error's annotation is actually
'            visible on screen. NavigateTo only activates the sheet/view and
'            highlights the object - if the object sits outside the current
'            zoom/pan, the user still can't see it without this. View-only: no
'            drawing content is ever touched, so this is safe to call freely
'            (including on Dimensions, which Replace cannot write to - Reframe
'            still helps the user find one to edit by hand).
'------------------------------------------------------------------------------
Public Sub ReframeOn(ByVal spellErr As clsSpellError)
    Dim ann    As clsAnnotation
    Dim win    As Object
    Dim viewer As Object

    On Error Resume Next

    If spellErr Is Nothing Then Exit Sub
    Set ann = spellErr.Annotation
    If ann Is Nothing Then Exit Sub
    If ann.CatiaObject Is Nothing Then Exit Sub

    Set win = CATIA.ActiveWindow
    If win Is Nothing Then Exit Sub
    Set viewer = win.ActiveViewer
    If viewer Is Nothing Then Exit Sub

    viewer.ReframeOn ann.CatiaObject
End Sub
