Attribute VB_Name = "modMain"
'==============================================================================
' Module    : modMain
' Project    : CATIA Drawing Spell Checker (POC)
' Layer      : Presentation (entry point)
' Purpose    : The single public macro the user runs. It shows the spell-checker
'              window. The form is shown MODELESS so the user can still interact
'              with CATIA (e.g. see the highlighted annotation) while it is open.
'
' Run it from CATIA: Tools -> Macro -> Macros... -> select modMain -> Run.
' (CATIA's Macros dialog lists project modules, not individual Subs. On Run, it
' executes the selected module's CATMain sub - that's why CATMain exists below.)
'
' Dependencies : frmSpellChecker (shown late-bound via VBA.UserForms is not used;
'                we reference the form by name), modErrorHandler.
'==============================================================================
Option Explicit

' Form display mode constant (avoids a bare 0 / magic number).
Private Const SHOW_MODELESS As Integer = 0   ' vbModeless

'------------------------------------------------------------------------------
' Sub      : CATMain
' Purpose  : Entry point for CATIA's Tools -> Macro -> Macros window.
'------------------------------------------------------------------------------
Public Sub CATMain()
    StartSpellChecker
End Sub

'------------------------------------------------------------------------------
' Sub      : StartSpellChecker
' Purpose  : Public entry point - launches the user interface.
'------------------------------------------------------------------------------
Public Sub StartSpellChecker()
    On Error GoTo Failed
    frmSpellChecker.Show SHOW_MODELESS
    Exit Sub

Failed:
    modErrorHandler.HandleError "modMain.StartSpellChecker", Err.Number, Err.Description
End Sub
