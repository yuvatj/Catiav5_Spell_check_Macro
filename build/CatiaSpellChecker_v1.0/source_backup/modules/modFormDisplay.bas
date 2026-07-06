Attribute VB_Name = "modFormDisplay"
'==============================================================================
' Module    : modFormDisplay
' Purpose   : Thin bridge that forwards all display calls from modController to
'             the active frmSpellChecker UserForm.
'             Having a separate module means modController never holds a direct
'             object reference to the form, so a VBA environment reset only
'             silences display calls - it does not crash the macro.
'==============================================================================
Option Explicit

Private m_form As Object

'------------------------------------------------------------------------------
' BindForm - called by modController.BindForm (which frmSpellChecker calls from
' UserForm_Initialize AND from btnScan_Click so re-binding always happens).
'------------------------------------------------------------------------------
Public Sub BindForm(ByVal frm As Object)
    Set m_form = frm
End Sub

Public Sub SetStatus(ByVal text As String)
    If Not m_form Is Nothing Then m_form.SetStatus text
End Sub

Public Sub PopulateErrors(ByVal errs As Collection)
    If Not m_form Is Nothing Then m_form.PopulateErrors errs
End Sub

Public Sub ShowError(ByVal spellErr As clsSpellError, _
                     ByVal index    As Long, _
                     ByVal total    As Long)
    If Not m_form Is Nothing Then m_form.ShowError spellErr, index, total
End Sub

Public Sub ClearDisplay()
    If Not m_form Is Nothing Then m_form.ClearDisplay
End Sub

Public Function SuggestionText() As String
    If Not m_form Is Nothing Then SuggestionText = m_form.SuggestionText
End Function
