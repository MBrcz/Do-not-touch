Attribute VB_Name = "poprawione"
Option Explicit
' -------------------------------------------
' Projekt: Wyszukiwarka spraw unikatowych.
' Wykonal: Mateusz Borcz, IAS pokoj 1110.
' Data:    08.10.2025

' Jego zadaniem jest znajdowanie duplikatow w tabelce na bazie jednej dwuelementowej kolumny (MONTHCOL_NUM).
' Dobrze sie laczy z dodatkiem Power Query.
' NIE JEST TO GENERYCZNY, TYLKO KONKRETNY SKRYPT POD JEDEN PROJEKT!
'
' -------------------------------------------

' STALE
Private Const MONTHCOL_NUM As Long = 6
Private Const KEYCOL_NUM As Long = 7

Private Const DATASHEET_NAME As String = "Sheet1"
Private Const DUMPSHEET_NAME As String = "Dump"

Private Const COLUMNS_MONTH_NAME As String = "Miesi¹c"
Private Const COLUMNS_KEY_NAME As String = "Klucz"
Private Const COLUMNS_TO_TEST As Long = 4

Private arrBlackList() As Variant
Private arrSortbyCols() As Variant

' Czarna lista, te wyrazenia beda pomijane przez skrypt.
Private Sub DeclareBlacklist()
    arrBlackList = Array("", "?", "") ' wpisz odwolanie
End Sub

' Kolumny po ktorych wynik bedzie sortowany
Private Sub DeclareSortbyCols()
    arrSortbyCols = Array(COLUMNS_KEY_NAME, COLUMNS_MONTH_NAME)
End Sub

Public Sub CallProcedure()

    With Application
        .DisplayAlerts = False
        .ScreenUpdating = False
        .EnableEvents = False
    End With
    
    Call ProcessTable
    
    With Application
        .DisplayAlerts = True
        .ScreenUpdating = True
        .EnableEvents = True
    End With
End Sub

Private Sub ProcessTable()
    Dim wsSrc As Worksheet
    Set wsSrc = ThisWorkbook.Worksheets(DATASHEET_NAME)
    
    Dim lastRow As Long, lastCol As Long
    
    Call DeclareBlacklist
    Call DeclareSortbyCols
    lastRow = wsSrc.Cells(wsSrc.Rows.count, MONTHCOL_NUM).End(xlUp).Row
    lastCol = wsSrc.Cells(1, wsSrc.Columns.count).End(xlToLeft).Column
    
    ' Read headers
    Dim headers() As Variant
    headers = GetHeaders(wsSrc, lastCol)
    
    ' Read data into array
    Dim data() As Variant
    data = wsSrc.Range(wsSrc.Cells(2, 1), wsSrc.Cells(lastRow, lastCol)).value
    
    ' Add column for "Klucz"
    ReDim Preserve data(1 To UBound(data, 1), 1 To lastCol + 1)
    
    ' Get unique months
    Dim uniqueMonths As Variant
    uniqueMonths = GetUniqueColumnValues(data, MONTHCOL_NUM)
    
    ' Assign "Klucz" values
    AssignKeys data, uniqueMonths
    
    ' Output to new sheet
    Dim wsDump As Worksheet
    Set wsDump = CreateOrResetSheet(DUMPSHEET_NAME)
    
    ' Write headers
    Dim i As Long, j As Long
    For j = 1 To UBound(headers)
        wsDump.Cells(1, j).value = headers(j)
    Next j
    wsDump.Cells(1, UBound(headers) + 1).value = COLUMNS_KEY_NAME
    
    ' Write data
    wsDump.Range(wsDump.Cells(2, 1), wsDump.Cells(UBound(data, 1) + 1, UBound(data, 2))).value = data
    
    ' Convert to table and sort
    Dim tbl As ListObject
    Set tbl = wsDump.ListObjects.Add(xlSrcRange, wsDump.Cells(1, 1).CurrentRegion, , xlYes)
    
    Dim varCol As Variant
    
    With tbl.Sort
        .SortFields.Clear
        For Each varCol In arrSortbyCols
            .SortFields.Add key:=tbl.ListColumns(varCol).DataBodyRange, _
                            SortOn:=xlSortOnValues, Order:=xlAscending, DataOption:=xlSortNormal
        Next varCol
        .Header = xlYes
        .Apply
    End With
End Sub

' -------------------------------
' Helper Functions
' -------------------------------

Private Function GetHeaders(ws As Worksheet, lastCol As Long) As Variant
    Dim arr() As Variant
    ReDim arr(1 To lastCol)
    Dim i As Long
    For i = 1 To lastCol
        arr(i) = ws.Cells(1, i).value
    Next i
    GetHeaders = arr
End Function
Private Function GetUniqueColumnValues(ByRef data() As Variant, col As Long) As Variant
    Dim uniques() As Variant
    Dim i As Long, uCount As Long
    Dim val As Variant
    
    ' Initialize
    ReDim uniques(1 To 1)
    uCount = 0
    
    ' Loop through the column
    For i = LBound(data, 1) To UBound(data, 1)
        val = data(i, col)
        If Not IsInArray(val, uniques, uCount) Then
            uCount = uCount + 1
            ReDim Preserve uniques(1 To uCount)
            uniques(uCount) = val
        End If
    Next i
    
    ' Return unique values
    GetUniqueColumnValues = uniques
End Function

' Helper function to check if value exists in array
Private Function IsInArray(val As Variant, arr As Variant, count As Long) As Boolean
    Dim i As Long
    For i = 1 To count
        If arr(i) = val Then
            IsInArray = True
            Exit Function
        End If
    Next i
    IsInArray = False
End Function

Private Function IsElementInArray(ByVal value As Variant, ByRef arr As Variant) As Boolean
    Dim i As Long
    
    ' Handle empty array
    If IsEmpty(arr) Then
        IsElementInArray = False
        Exit Function
    End If
    
    ' Loop through array
    For i = LBound(arr) To UBound(arr)
        If arr(i) = value Then
            IsElementInArray = True
            Exit Function
        End If
    Next i
    
    IsElementInArray = False
End Function

Private Sub AssignKeys(ByRef data() As Variant, uniqueMonths As Variant)
    Dim i As Long, j As Long, k As Long
    Dim month1 As Variant, month2 As Variant
    Dim rowPairs As Collection
    
    If UBound(uniqueMonths) <> 2 Then Err.Raise vbObjectError + 1, , "Expected exactly 2 unique months."
    month1 = uniqueMonths(1)
    month2 = uniqueMonths(2)
    
    ' Loop through data
    For i = LBound(data, 1) To UBound(data, 1)
        If data(i, KEYCOL_NUM) <> "" Then GoTo NextRow
        
        Dim currentMonth As Variant
        currentMonth = data(i, MONTHCOL_NUM)
        Dim oppositeMonth As Variant
        oppositeMonth = IIf(currentMonth = month1, month2, month1)
        
        ' Get rows with opposite month and empty key
        Set rowPairs = New Collection
        For j = LBound(data, 1) To UBound(data, 1)
            If data(j, MONTHCOL_NUM) = oppositeMonth And data(j, KEYCOL_NUM) = "" Then rowPairs.Add j
        Next j
        
        For k = 1 To COLUMNS_TO_TEST
            Dim val As Variant
            val = data(i, k)
            If val = IsElementInArray(val, arrBlackList) Then GoTo NextCol
            
            Dim idx As Variant
            For Each idx In rowPairs
                Dim x As Long
                For x = 1 To COLUMNS_TO_TEST
                    If val = data(idx, x) Then
                        data(i, KEYCOL_NUM) = val
                        data(idx, KEYCOL_NUM) = val
                        GoTo NextRow
                    End If
                Next x
            Next idx
NextCol:
        Next k
        
NextRow:
    Next i
End Sub

Private Function CreateOrResetSheet(sheetName As String) As Worksheet
    Dim ws As Worksheet
    On Error Resume Next
    Set ws = ThisWorkbook.Worksheets(sheetName)
    On Error GoTo 0
    
    If Not ws Is Nothing Then ws.Delete
    Set ws = ThisWorkbook.Worksheets.Add
    ws.Name = sheetName
    Set CreateOrResetSheet = ws
End Function

