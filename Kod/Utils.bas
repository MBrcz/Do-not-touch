Attribute VB_Name = "Utils"
Option Explicit
Public Function SelectFileWithFileDialog() As String
    Dim fd As FileDialog
    
    Set fd = Application.FileDialog(msoFileDialogFilePicker)
  
    With fd
        .Title = "Wybierz plik z raportem: "
        .Filters.Clear
        .Filters.Add "Excel Files", "*.xls; *.xlsx; *.xlsm"
        .Filters.Add "All Files", "*.*"
        .AllowMultiSelect = False
        
        If .Show = -1 Then
            SelectFileWithFileDialog = .SelectedItems(1)
        Else
            SelectFileWithFileDialog = ""
        End If
    End With
End Function

Public Function BuildFilePath(ParamArray parts() As Variant) As String
    Dim i As Long, path As String
    path = ""
    For i = LBound(parts) To UBound(parts)
        If path = "" Then
            path = parts(i)
        Else
            path = path & "\" & parts(i)
        End If
    Next i
    BuildFilePath = path
End Function

Public Function DoesFileExist(ByRef strPath As String) As Boolean
    If Trim(strPath) = "" Then
        Err.Raise vbObjectError + 1000, , "Œcie¿ka pliku jest pusta!"
    End If
    
    DoesFileExist = (Len(Dir(strPath)) > 0)
End Function

Public Function GetRootFilePath() As String
    
    Dim varPath As Variant
    Dim msg As String
    Dim i As Long
    
    varPath = Split(ThisWorkbook.FullName, "\")
    
    For i = 0 To UBound(varPath) - 1
        msg = msg & "\" & varPath(i)
    Next i
    GetRootFilePath = Right(msg, Len(msg) - 1)
End Function

