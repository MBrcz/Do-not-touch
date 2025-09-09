VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Arkusz1"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = True
Option Explicit

Public Sub ChooseTheReport()
    
    Dim strPath As String
    
    ActiveSheet.Unprotect
    strPath = Utils.SelectFileWithFileDialog
    ActiveSheet.Cells(1, 4).Value = strPath
    ActiveSheet.Protect
End Sub

Public Sub RunReport()
    On Error GoTo ErrorHandler
    
    Dim validDate As Date
    Dim pairName As String
    Dim targetPath As String
    Dim targetDir As String
    Dim reportFile As String
    Dim botFile As String
    Dim templateFile As String
    
    ' Step 1: Validate the date
    ActiveSheet.Unprotect
    validDate = ValidateDateFromCells(ActiveSheet, ActiveSheet.Range("$D$3:$K$3"))
    
    ' Step 2: Get target path and template
    targetPath = ActiveSheet.Range("D1").Value
    templateFile = BuildFilePath(Utils.GetRootFilePath(), "Wzór.xlsx")
    
    If Not Utils.DoesFileExist(targetPath) Then
        Err.Raise 1, , "Plik o œcie¿ce " & targetPath & " nie istnieje!"
    End If
    
    ' Step 3: Build filenames and directories
    pairName = FormatDateForFilename(validDate)
    targetDir = Right(pairName, 4)
    reportFile = BuildFilePath(Utils.GetRootFilePath(), targetDir, "Miesiêczne", pairName & ".xlsx")
    botFile = BuildFilePath(Utils.GetRootFilePath(), targetDir, "Raporty", "RK" & pairName & ".xlsx")
    
    ' Step 4: Handle existing files
    If HandleExistingFiles(reportFile, botFile, pairName) = False Then Exit Sub
    
    ' Step 5: Confirm creation
    If ConfirmCreation(pairName, targetPath) = False Then Exit Sub
    
    ' Step 6: Generate the report
    Report.GenerateTheReport botFile:=botFile, reportFile:=reportFile, _
                              targetFile:=targetPath, templateFile:=templateFile
    ActiveSheet.Protect
    Exit Sub

ErrorHandler:
    ActiveSheet.Protect
    MsgBox "Generowanie raportu zakoñczono z powodu b³êdu.", vbExclamation, "B³¹d"
End Sub

' ---------------- Helper Functions ----------------

Private Function FormatDateForFilename(d As Date) As String
    ' Converts date to a filename-friendly string, e.g., 2025-09-09 -> "09092025"
    FormatDateForFilename = Format(d, "ddmmyyyy")
End Function

Private Function HandleExistingFiles(reportFile As String, botFile As String, pairName As String) As Boolean
    Dim ans As VbMsgBoxResult
    
    If Utils.DoesFileExist(reportFile) Or Utils.DoesFileExist(botFile) Then
        ans = MsgBox( _
            Prompt:="UWAGA! Pliki przypisane do nazwy " & pairName & " ju¿ istniej¹!" & vbCrLf & _
                    "Czy na pewno chcesz je usun¹æ?", _
            Buttons:=vbYesNo + vbCritical, _
            Title:="Pytanie" _
        )
        If ans = vbYes Then
            On Error Resume Next
            Kill reportFile
            Kill botFile
            On Error GoTo 0
        Else
            HandleExistingFiles = False
            Exit Function
        End If
    End If
    
    HandleExistingFiles = True
End Function

Private Function ConfirmCreation(pairName As String, targetPath As String) As Boolean
    Dim ans As VbMsgBoxResult
    ans = MsgBox("Czy na pewno chcesz stworzyæ plik: " & pairName & " na bazie raportu z: " & targetPath & "?", _
                 vbYesNo + vbQuestion, "Pytanie")
    ConfirmCreation = (ans = vbYes)
End Function
