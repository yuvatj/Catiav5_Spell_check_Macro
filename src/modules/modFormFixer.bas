Attribute VB_Name = "modFormFixer"
'==============================================================================
' Module  : modFormFixer  v4
' Purpose : Reads the exported frmSpellChecker.frm from the Desktop, strips
'           the broken code section, injects clean code, and writes a fixed
'           .frm file ready to import manually.
'
' HOW TO USE:
'   1. Make sure frmSpellChecker.frm and frmSpellChecker.frx are on Desktop
'      (you already did this by right-clicking Remove -> Yes -> save to Desktop)
'   2. Run -> Macros -> modFormFixer.FixFormCode -> Run
'   3. A message box tells you where the fixed file is saved
'   4. Then: File -> Import File -> select the fixed file -> OK
'==============================================================================
Option Explicit

Public Sub FixFormCode()

    Dim exportedFrm As String
    Dim exportedFrx As String
    Dim fixedFrm    As String
    Dim fixedFrx    As String
    Dim codeFile    As String
    Dim exported    As String
    Dim newCode     As String
    Dim combined    As String
    Dim cutPos      As Long
    Dim desktop     As String

    desktop = Environ("USERPROFILE") & "\Desktop\"

    '-- 1. Locate the exported .frm file on Desktop -----------------------
    exportedFrm = FindExportedFrm(desktop)
    If LenB(exportedFrm) = 0 Then
        MsgBox "Cannot find frmSpellChecker.frm on the Desktop." & vbCrLf & vbCrLf & _
               "Please right-click frmSpellChecker in the project tree," & vbCrLf & _
               "choose Remove -> Yes (export) -> save to Desktop.", _
               vbExclamation, "FixFormCode"
        Exit Sub
    End If

    exportedFrx = Left(exportedFrm, Len(exportedFrm) - 4) & ".frx"

    '-- 2. Locate the clean code file -------------------------------------
    codeFile = FindCodeFile()
    If LenB(codeFile) = 0 Then
        MsgBox "Cannot find frmSpellChecker.frm.txt." & vbCrLf & vbCrLf & _
               "Expected at:" & vbCrLf & _
               "D:\Projects Aschaffenburg\Catia_V5_Spell_Check\src\forms\frmSpellChecker.frm.txt", _
               vbExclamation, "FixFormCode"
        Exit Sub
    End If

    '-- 3. Read both files ------------------------------------------------
    exported = ReadTextFile(exportedFrm)
    newCode  = ReadTextFile(codeFile)

    If LenB(exported) = 0 Then
        MsgBox "Could not read: " & exportedFrm, vbExclamation, "FixFormCode"
        Exit Sub
    End If
    If LenB(newCode) = 0 Then
        MsgBox "Could not read: " & codeFile, vbExclamation, "FixFormCode"
        Exit Sub
    End If

    '-- 4. Find where the designer section ends and code begins -----------
    cutPos = FindCutPoint(exported)
    If cutPos = 0 Then
        MsgBox "Could not parse the form file." & vbCrLf & _
               "File: " & exportedFrm, vbExclamation, "FixFormCode"
        Exit Sub
    End If

    '-- 5. Build fixed .frm = designer header + clean code ---------------
    combined = Left(exported, cutPos) & vbCrLf & newCode

    '-- 6. Write the fixed .frm to Desktop --------------------------------
    fixedFrm = desktop & "frmSpellChecker_fixed.frm"
    fixedFrx = desktop & "frmSpellChecker_fixed.frx"
    WriteTextFile fixedFrm, combined

    '-- 7. Copy the .frx alongside it (controls are stored here) ----------
    If Len(Dir(exportedFrx)) > 0 Then
        FileCopy exportedFrx, fixedFrx
    End If

    '-- 8. Tell the user to import manually -------------------------------
    MsgBox "Fixed file written to Desktop:" & vbCrLf & vbCrLf & _
           "  frmSpellChecker_fixed.frm" & vbCrLf & _
           "  frmSpellChecker_fixed.frx" & vbCrLf & vbCrLf & _
           "NOW do this:" & vbCrLf & _
           "  File -> Import File" & vbCrLf & _
           "  Browse to Desktop, select frmSpellChecker_fixed.frm" & vbCrLf & _
           "  Click Open" & vbCrLf & vbCrLf & _
           "Your form controls will be restored from the .frx file." & vbCrLf & _
           "Then: Debug -> Compile, then run StartSpellChecker.", _
           vbInformation, "FixFormCode - Ready to Import"
End Sub

'==============================================================================
' PRIVATE HELPERS
'==============================================================================

Private Function FindExportedFrm(ByVal desktop As String) As String
    Dim candidates(5) As String
    Dim i             As Long

    candidates(0) = desktop & "frmSpellChecker.frm"
    candidates(1) = Environ("USERPROFILE") & "\Documents\frmSpellChecker.frm"
    candidates(2) = "C:\Users\YG86140\Desktop\frmSpellChecker.frm"
    candidates(3) = "C:\Users\satven\Desktop\frmSpellChecker.frm"
    candidates(4) = Environ("TEMP") & "\frmSpellChecker.frm"
    candidates(5) = "C:\frmSpellChecker.frm"

    For i = 0 To UBound(candidates)
        If LenB(candidates(i)) > 0 Then
            If Len(Dir(candidates(i))) > 0 Then
                FindExportedFrm = candidates(i)
                Exit Function
            End If
        End If
    Next i
End Function

Private Function FindCodeFile() As String
    Dim candidates(8) As String
    Dim i             As Long

    candidates(0) = Environ("USERPROFILE") & "\Desktop\frmSpellChecker.frm.txt"
    candidates(1) = "C:\Users\YG86140\Desktop\frmSpellChecker.frm.txt"
    candidates(2) = "C:\Users\satven\Desktop\frmSpellChecker.frm.txt"
    candidates(3) = "D:\Projects Aschaffenburg\Catia_V5_Spell_Check\src\forms\frmSpellChecker.frm.txt"
    candidates(4) = "C:\CATIA_SpellCheck\src\forms\frmSpellChecker.frm.txt"
    candidates(5) = Environ("USERPROFILE") & "\Desktop\Catia_V5_Spell_Check\src\forms\frmSpellChecker.frm.txt"
    candidates(6) = Environ("USERPROFILE") & "\Documents\Catia_V5_Spell_Check\src\forms\frmSpellChecker.frm.txt"
    candidates(7) = Environ("USERPROFILE") & "\Documents\frmSpellChecker.frm.txt"
    candidates(8) = Environ("TEMP") & "\frmSpellChecker.frm.txt"

    For i = 0 To UBound(candidates)
        If LenB(candidates(i)) > 0 Then
            If Len(Dir(candidates(i))) > 0 Then
                FindCodeFile = candidates(i)
                Exit Function
            End If
        End If
    Next i
End Function

Private Function FindCutPoint(ByVal content As String) As Long
    Dim searchStr As String
    Dim pos       As Long
    Dim foundPos  As Long
    Dim lineEnd   As Long

    searchStr = "Attribute VB_"
    foundPos  = 0
    pos       = 1

    Do
        pos = InStr(pos, content, searchStr)
        If pos = 0 Then Exit Do
        lineEnd  = InStr(pos, content, vbLf)
        If lineEnd = 0 Then lineEnd = Len(content)
        foundPos = lineEnd
        pos      = lineEnd + 1
    Loop

    FindCutPoint = foundPos
End Function

Private Function ReadTextFile(ByVal filePath As String) As String
    Dim fNum    As Integer
    Dim oneLine As String
    Dim result  As String

    On Error GoTo Fail
    fNum = FreeFile
    Open filePath For Input As #fNum
    Do While Not EOF(fNum)
        Line Input #fNum, oneLine
        result = result & oneLine & vbCrLf
    Loop
    Close #fNum
    ReadTextFile = result
    Exit Function
Fail:
    On Error Resume Next
    Close #fNum
End Function

Private Sub WriteTextFile(ByVal filePath As String, ByVal content As String)
    Dim fNum As Integer

    On Error GoTo Fail
    fNum = FreeFile
    Open filePath For Output As #fNum
    Print #fNum, content
    Close #fNum
    Exit Sub
Fail:
    On Error Resume Next
    Close #fNum
End Sub
