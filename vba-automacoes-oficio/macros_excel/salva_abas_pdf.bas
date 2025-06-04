Sub ExportarAbasComoPDF()
    Dim ws As Worksheet
    For Each ws In ThisWorkbook.Sheets
        ws.ExportAsFixedFormat Type:=xlTypePDF, _
            Filename:=ThisWorkbook.Path & "\" & ws.Name & ".pdf"
    Next ws
End Sub