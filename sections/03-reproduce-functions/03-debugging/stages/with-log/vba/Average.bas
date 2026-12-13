Option Explicit

Sub CalcAverage()
    Dim lastRow As Long
    Dim i As Long
    Dim total As Long
    Dim people As Long

    lastRow = Cells(Rows.Count, 1).End(xlUp).Row
    total = 0
    people = 0
    For i = 2 To lastRow
        If Cells(i, 2).Value <> "" Then
            total = total + Cells(i, 2).Value
        End If
        people = people + 1
        Debug.Print i, total, people
    Next i
    Range("D2").Value = total / people
End Sub
