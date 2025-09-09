Attribute VB_Name = "Dates"
Option Explicit

' Main function to return validated date
Public Function ValidateDateFromCells(ByRef wsSheet As Worksheet, ByRef rngDateRange As Range) As Date
    Dim dayNum As Integer, monthNum As Integer, yearNum As Integer
    
    ' Step 1: Validate cell contents
    ValidateDateCells rngDateRange
    
    ' Step 2: Build day, month, year from cells
    BuildDateFromCells rngDateRange, dayNum, monthNum, yearNum
    
    ' Step 3: Validate ranges for day, month, year
    ValidateDateRanges dayNum, monthNum, yearNum
    
    ' Step 4: Return actual date if valid
    ValidateDateFromCells = GetValidDate(dayNum, monthNum, yearNum)
End Function

' Step 1: Validate that cells are filled and numeric
Private Sub ValidateDateCells(ByRef dateRange As Range)
    Dim cell As Range
    For Each cell In dateRange
        If IsEmpty(cell.Value) Or Not IsNumeric(cell.Value) Then
            MsgBox "Wszystkie pola daty musz¹ byæ wype³nione cyframi (0-9). Popraw dane i spróbuj ponownie.", vbExclamation, "B³¹d danych"
            Err.Raise vbObjectError + 513, "ValidateDateCells", "B³êdne dane wejœciowe"
        End If
    Next cell
End Sub

' Step 2: Build day, month, year numbers from cell values
Private Sub BuildDateFromCells(ByRef dateRange As Range, ByRef dayNum As Integer, ByRef monthNum As Integer, ByRef yearNum As Integer)
    Dim dayStr As String, monthStr As String, yearStr As String
    
    dayStr = CStr(dateRange.Cells(1, 1).Value) & CStr(dateRange.Cells(1, 2).Value)
    monthStr = CStr(dateRange.Cells(1, 3).Value) & CStr(dateRange.Cells(1, 4).Value)
    yearStr = CStr(dateRange.Cells(1, 5).Value) & CStr(dateRange.Cells(1, 6).Value) & _
              CStr(dateRange.Cells(1, 7).Value) & CStr(dateRange.Cells(1, 8).Value)
    
    dayNum = CInt(dayStr)
    monthNum = CInt(monthStr)
    yearNum = CInt(yearStr)
End Sub

' Step 3: Validate day, month, year ranges
Private Sub ValidateDateRanges(ByVal dayNum As Integer, ByVal monthNum As Integer, ByVal yearNum As Integer)
    If monthNum < 1 Or monthNum > 12 Then
        MsgBox "Nieprawid³owy miesi¹c (" & monthNum & "). Miesi¹c musi mieœciæ siê w zakresie od 01 do 12.", vbCritical, "B³¹d daty"
        Err.Raise vbObjectError + 514, "ValidateDateRanges", "Nieprawid³owy miesi¹c"
    End If
    
    If yearNum < 1900 Or yearNum > 2099 Then
        MsgBox "Nieprawid³owy rok (" & yearNum & "). Rok musi mieœciæ siê w zakresie od 1900 do 2099.", vbCritical, "B³¹d daty"
        Err.Raise vbObjectError + 515, "ValidateDateRanges", "Nieprawid³owy rok"
    End If
    
    If dayNum < 1 Or dayNum > 31 Then
        MsgBox "Nieprawid³owy dzieñ (" & dayNum & "). Dzieñ musi mieœciæ siê w zakresie od 01 do 31.", vbCritical, "B³¹d daty"
        Err.Raise vbObjectError + 516, "ValidateDateRanges", "Nieprawid³owy dzieñ"
    End If
End Sub

' Step 4: Return valid date, raise error if date does not exist
Private Function GetValidDate(ByVal dayNum As Integer, ByVal monthNum As Integer, ByVal yearNum As Integer) As Date
    On Error GoTo InvalidDate
    GetValidDate = DateSerial(yearNum, monthNum, dayNum)
    On Error GoTo 0
    Exit Function

InvalidDate:
    MsgBox "Podane liczby nie tworz¹ prawid³owej daty: " & dayNum & "-" & monthNum & "-" & yearNum, vbCritical, "B³¹d daty"
    Err.Raise vbObjectError + 517, "GetValidDate", "Nieprawid³owa kombinacja daty"
End Function
