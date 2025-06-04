Private Sub Worksheet_Change(ByVal Target As Range)
    Dim logRow As Long
    logRow = Sheets("Log").Cells(Rows.Count, 1).End(xlUp).Row + 1
    With Sheets("Log")
        .Cells(logRow, 1).Value = Now
        .Cells(logRow, 2).Value = Target.Address
        .Cells(logRow, 3).Value = Target.Value
    End With
End Sub