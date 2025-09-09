Attribute VB_Name = "Report"
Option Explicit
Public Sub GenerateTheReport(ByRef botFile As String, ByRef reportFile As String, ByRef targetFile As String, ByRef templateFile As String)
    Dim fso As Object
    Dim wb As Workbook
    
    On Error GoTo ErrorHandler
    
    ' Create FileSystemObject
    Set fso = CreateObject("Scripting.FileSystemObject")
    
    ' Ensure the target directories exist
    If Not fso.FolderExists(fso.GetParentFolderName(botFile)) Then
        fso.CreateFolder fso.GetParentFolderName(botFile)
    End If
    
    If Not fso.FolderExists(fso.GetParentFolderName(reportFile)) Then
        fso.CreateFolder fso.GetParentFolderName(reportFile)
    End If
    
    Application.ScreenUpdating = False
    ' Copy files
    fso.CopyFile Source:=targetFile, Destination:=botFile, OverWriteFiles:=True
    fso.CopyFile Source:=templateFile, Destination:=reportFile, OverWriteFiles:=True
    
    ' Open the report file
    Set wb = Workbooks.Open(reportFile)
    
    ' Refresh all queries and wait until finished
    wb.RefreshAll
    Application.CalculateUntilAsyncQueriesDone
    
    ' Save and close the report
    wb.Close SaveChanges:=True
    
    MsgBox "Raport zosta³ wygenerowany pomyœlnie!", vbInformation, "Sukces"
    Application.ScreenUpdating = True
    Exit Sub

ErrorHandler:
    MsgBox "Wyst¹pi³ b³¹d podczas generowania raportu: " & Err.Description, vbCritical, "B³¹d"
    If Not wb Is Nothing Then
        wb.Close SaveChanges:=False
    End If
    Application.ScreenUpdating = True
End Sub

