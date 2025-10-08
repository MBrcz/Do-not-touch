Attribute VB_Name = "pierwotne"
Option Explicit
Private Const MONTHCOL_NUM As Long = 5
Private Const KEYCOL_NUM As Long = 6

Public Sub x()
    Dim lngTotalRows As Long
    Dim lngTotalColumns As Long
    
    With Worksheets("Sheet1")
        lngTotalRows = .Cells(.Rows.count, MONTHCOL_NUM).End(xlUp).Row   ' Ostatni wiersz
        lngTotalColumns = .Cells(1, .Columns.count).End(xlToLeft).Column ' Ostatnia kolumna
    End With
    
    Dim arrHeaders() As Variant
    Dim j As Long
    
    ReDim arrHeaders(1 To lngTotalColumns + 1)
    For j = 1 To lngTotalColumns
        arrHeaders(j) = Worksheets("Sheet1").Cells(1, j)
    Next j
    arrHeaders(lngTotalColumns + 1) = "Klucz"
    
    Dim arrTbl() As Variant
    Dim i As Long
    
    ReDim arrTbl(2 To lngTotalRows, 1 To lngTotalColumns + 1)
    
    ' Zczytaj duza tabele
    For i = 2 To lngTotalRows
        For j = 1 To lngTotalColumns
            arrTbl(i, j) = ActiveSheet.Cells(i, j).value
        Next j
        arrTbl(i, KEYCOL_NUM) = ""
    Next i
    
    Dim arrCol() As Variant
    
    ' Znajdz unikatowe elementy w miesiacach
    ReDim arrCol(2 To UBound(arrTbl, 1))
    For i = 2 To lngTotalRows
        arrCol(i) = arrTbl(i, MONTHCOL_NUM)
    Next i
    arrCol = GetUniqueElementsFromArray(arrCol)
    
    Dim expr As String
    Dim expr2 As String
    Dim key As String
    Dim month As String
    Dim arrTemp() As Variant
    Dim v As Long
    Dim x As Long
    
    ' Przypisz elementy, ktore sie powtarzaja.
    For i = LBound(arrTbl, 1) To UBound(arrTbl, 1)
        key = arrTbl(i, KEYCOL_NUM)
        month = arrTbl(i, MONTHCOL_NUM)
        
        arrTemp = GetTheOppositeArray(arrTbl, GetOtherElement(arrCol, month))
        If key <> "" Then
            GoTo NextRow
        End If
        
        ' Bo tylko te kolumny maja znaczenie
        For j = 1 To 4
            expr = arrTbl(i, j)
            If expr = "" Then
                GoTo NextCol:
            End If
            
            For v = LBound(arrTemp, 1) To UBound(arrTemp, 1)
                For x = 1 To 4
                    expr2 = arrTemp(v, x)
                    If expr = expr2 Then
                        arrTbl(i, KEYCOL_NUM) = expr
                        arrTbl(arrTemp(v, UBound(arrTemp, 2)), KEYCOL_NUM) = expr
                        Debug.Print "MATCH: " & expr & " " & expr2
                        GoTo NextRow:
                    End If
                Next x
            Next v
NextCol:
        Next j
NextRow:
    Next i
    
    Dim ws As Worksheet
        
    ' Try to set ws to "Dump" sheet
    On Error Resume Next
    Set ws = Worksheets("Dump")
    On Error GoTo 0
    
    ' If it exists, delete it
    If Not ws Is Nothing Then
        ws.Delete
    End If
    
    ' Add new sheet named "Dump"
    Set ws = ThisWorkbook.Worksheets.Add
    ws.Name = "Dump"
    
    For i = LBound(arrTbl, 1) To UBound(arrTbl, 1)
        For j = LBound(arrTbl, 2) To UBound(arrTbl, 2)
            ws.Cells(i, j).value = arrTbl(i, j)
        Next j
    Next i
    
    For j = LBound(arrHeaders) To UBound(arrHeaders)
        ws.Cells(1, j).value = arrHeaders(j)
    Next j
    
    Dim tbl As ListObject
    
    Set tbl = ws.ListObjects.Add(xlSrcRange, ws.Cells(1, 1).CurrentRegion, , xlYes)

    tbl.Sort.SortFields.Clear

    ' Primary sort: column "Klucz"
    tbl.Sort.SortFields.Add key:=tbl.ListColumns("Klucz").DataBodyRange, _
                            SortOn:=xlSortOnValues, Order:=xlAscending, DataOption:=xlSortNormal

    ' Secondary sort: column "Miesi¹ce"
    tbl.Sort.SortFields.Add key:=tbl.ListColumns("Miesi¹c").DataBodyRange, _
                            SortOn:=xlSortOnValues, Order:=xlAscending, DataOption:=xlSortNormal

    ' Apply the sort
    With tbl.Sort
        .Header = xlYes
        .MatchCase = False
        .Orientation = xlTopToBottom
        .Apply
    End With
End Sub

Private Function GetOtherElement(ByVal arr As Variant, ByVal val As Variant) As Variant
    ' Works for a 2-element array (1D)
    
    If arr(LBound(arr)) = val Then
        GetOtherElement = arr(UBound(arr))
    ElseIf arr(UBound(arr)) = val Then
        GetOtherElement = arr(LBound(arr))
    End If
End Function

Private Function GetTheOppositeArray(ByRef arrArray() As Variant, ByRef strMonth As String) As Variant()
    
    Dim arrTemp() As Variant
    Dim key As String
    Dim month As String
    Dim lngCount As Long
    Dim i As Long, j As Long
    Dim resultRow As Long
    Dim numCols As Long
    Dim lBoundRow As Long
    
    lBoundRow = LBound(arrArray, 1)
    numCols = UBound(arrArray, 2)
    
    lngCount = 0
    For i = lBoundRow To UBound(arrArray, 1)
        key = arrArray(i, KEYCOL_NUM)
        month = arrArray(i, MONTHCOL_NUM)
        If key = "" And month = strMonth Then
            lngCount = lngCount + 1
        End If
    Next i
    
    If lngCount = 0 Then
        GetTheOppositeArray = Array()
        Exit Function
    End If
    
    ReDim arrTemp(lBoundRow To lBoundRow + lngCount - 1, LBound(arrArray, 2) To UBound(arrArray, 2) + 1)
    
    resultRow = lBoundRow
    For i = lBoundRow To UBound(arrArray, 1)
        key = arrArray(i, KEYCOL_NUM)
        month = arrArray(i, MONTHCOL_NUM)
        If key = "" And month = strMonth Then
            For j = LBound(arrArray, 2) To numCols
                arrTemp(resultRow, j) = arrArray(i, j)
            Next j
            arrTemp(resultRow, numCols + 1) = i
            resultRow = resultRow + 1
        End If
    Next i
    
    GetTheOppositeArray = arrTemp
End Function

Private Function GetUniqueElementsFromArray(ByRef arrArray() As Variant) As Variant()
    Dim uniques() As Variant
    Dim i As Long, uCount As Long
    Dim temp As Variant
    
    ' Handle invalid or empty input
    If Not IsArray(arrArray) Then Exit Function
    If UBound(arrArray) < LBound(arrArray) Then Exit Function
    
    ' Initialize
    ReDim uniques(1 To 1)
    uCount = 0
    
    ' Loop through input array
    For i = LBound(arrArray) To UBound(arrArray)
        temp = arrArray(i)
        If Not IsInArray(temp, uniques, uCount) Then
            uCount = uCount + 1
            ReDim Preserve uniques(1 To uCount)
            uniques(uCount) = temp
        End If
    Next i
    
    ' Return result
    GetUniqueElementsFromArray = uniques
End Function

Private Function IsInArray(val As Variant, arr As Variant, ByVal count As Long) As Boolean
    Dim i As Long
    For i = 1 To count
        If arr(i) = val Then
            IsInArray = True
            Exit Function
        End If
    Next i
End Function


