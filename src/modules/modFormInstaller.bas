Attribute VB_Name = "modFormInstaller"
'==============================================================================
' Module  : modFormInstaller
' Purpose : One-click installer that reads frmSpellChecker.frm.txt from disk
'           and injects it into the frmSpellChecker UserForm code module via
'           the VBE API.  Run InstallFormCode once, then delete this module.
'
' How to use
'   1. Import this file (modFormInstaller.bas) into the VBA project.
'   2. Tools -> Macro -> Macros -> select modFormInstaller.InstallFormCode -> Run
'   3. A message box confirms success.  The form code is now in frmSpellChecker.
'   4. Optionally remove this module afterwards (right-click -> Remove).
'==============================================================================
Option Explicit

'------------------------------------------------------------------------------
' InstallFormCode  -  the only public entry point.
'------------------------------------------------------------------------------
Public Sub InstallFormCode()

    Dim codeTxt  As String
    Dim formComp As Object   ' VBIDE.VBComponent
    Dim codeFile As String

    '-- Step 1: locate the source file ------------------------------------
    codeFile = FindCodeFile()
    If LenB(codeFile) = 0 Then
        MsgBox "Could not find frmSpellChecker.frm.txt." & vbCrLf & vbCrLf & _
               "Please make sure the project folder is at one of these locations:" & vbCrLf & _
               "  D:\Projects Aschaffenburg\Catia_V5_Spell_Check\src\forms\" & vbCrLf & _
               "  C:\CATIA_SpellCheck\src\forms\" & vbCrLf & _
               "  Desktop\Catia_V5_Spell_Check\src\forms\" & vbCrLf & vbCrLf & _
               "Or enter the full path manually in FindCodeFile() inside this module.", _
               vbExclamation, "Installer - File Not Found"
        Exit Sub
    End If

    '-- Step 2: read the file ---------------------------------------------
    codeTxt = ReadTextFile(codeFile)
    If LenB(codeTxt) = 0 Then
        MsgBox "The file was found but could not be read:" & vbCrLf & codeFile, _
               vbExclamation, "Installer - Read Error"
        Exit Sub
    End If

    '-- Step 3: find frmSpellChecker in this project ----------------------
    On Error Resume Next
    Set formComp = VBE.ActiveVBProject.VBComponents("frmSpellChecker")
    On Error GoTo 0

    If formComp Is Nothing Then
        MsgBox "frmSpellChecker was not found in this VBA project." & vbCrLf & vbCrLf & _
               "Please create the UserForm first:" & vbCrLf & _
               "  Insert -> UserForm, then set (Name) = frmSpellChecker in Properties.", _
               vbExclamation, "Installer - Form Not Found"
        Exit Sub
    End If

    '-- Step 4: clear existing code and inject new code -------------------
    On Error GoTo InjectFailed
    With formComp.CodeModule
        If .CountOfLines > 0 Then
            .DeleteLines 1, .CountOfLines
        End If
        .AddFromString codeTxt
    End With
    On Error GoTo 0

    MsgBox "Success!  The code has been installed into frmSpellChecker." & vbCrLf & vbCrLf & _
           "Next step: Debug -> Compile to verify, then run StartSpellChecker.", _
           vbInformation, "Installer - Done"

    Set formComp = Nothing
    Exit Sub

InjectFailed:
    MsgBox "Failed to inject code into frmSpellChecker." & vbCrLf & vbCrLf & _
           "Error " & Err.Number & ": " & Err.Description & vbCrLf & vbCrLf & _
           "This may mean the VBE object model is not trusted." & vbCrLf & _
           "See the 'If this fails' section in the README for the manual paste steps.", _
           vbExclamation, "Installer - Inject Error"
    On Error Resume Next
    Set formComp = Nothing
End Sub

'==============================================================================
' PRIVATE HELPERS
'==============================================================================

'------------------------------------------------------------------------------
' FindCodeFile  -  searches several likely locations and returns the first hit.
'------------------------------------------------------------------------------
Private Function FindCodeFile() As String
    Dim candidates(5) As String
    Dim i As Long

    candidates(0) = "D:\Projects Aschaffenburg\Catia_V5_Spell_Check\src\forms\frmSpellChecker.frm.txt"
    candidates(1) = "C:\CATIA_SpellCheck\src\forms\frmSpellChecker.frm.txt"
    candidates(2) = Environ("USERPROFILE") & "\Desktop\Catia_V5_Spell_Check\src\forms\frmSpellChecker.frm.txt"
    candidates(3) = Environ("USERPROFILE") & "\Documents\Catia_V5_Spell_Check\src\forms\frmSpellChecker.frm.txt"
    candidates(4) = "C:\Users\YG86140\AppData\Local\Temp\Catia_V5_Spell_Check\src\forms\frmSpellChecker.frm.txt"
    candidates(5) = ThisWorkbook_Path() & "\src\forms\frmSpellChecker.frm.txt"

    For i = 0 To UBound(candidates)
        If LenB(candidates(i)) > 0 Then
            If FileExists(candidates(i)) Then
                FindCodeFile = candidates(i)
                Exit Function
            End If
        End If
    Next i
End Function

'------------------------------------------------------------------------------
' ReadTextFile  -  reads an entire text file and returns it as one string.
'------------------------------------------------------------------------------
Private Function ReadTextFile(ByVal filePath As String) As String
    Dim fNum    As Integer
    Dim oneLine As String
    Dim result  As String

    On Error GoTo ReadFailed
    fNum = FreeFile
    Open filePath For Input As #fNum
    Do While Not EOF(fNum)
        Line Input #fNum, oneLine
        result = result & oneLine & vbCrLf
    Loop
    Close #fNum
    ReadTextFile = result
    Exit Function

ReadFailed:
    On Error Resume Next
    Close #fNum
End Function

'------------------------------------------------------------------------------
' FileExists  -  returns True if the given path points to an existing file.
'------------------------------------------------------------------------------
Private Function FileExists(ByVal path As String) As Boolean
    On Error Resume Next
    FileExists = (Len(Dir(path)) > 0)
    On Error GoTo 0
End Function

'------------------------------------------------------------------------------
' ThisWorkbook_Path  -  best-effort attempt to get the folder of the running
'                       macro file (works only in Office host, not CATIA).
'------------------------------------------------------------------------------
Private Function ThisWorkbook_Path() As String
    On Error Resume Next
    ThisWorkbook_Path = ThisWorkbook.path
    On Error GoTo 0
End Function
