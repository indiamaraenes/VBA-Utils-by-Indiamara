Sub ProtegerTodas()
    Dim ws As Worksheet
    For Each ws In Worksheets
        ws.Protect Password:="senha123", AllowFiltering:=True
    Next
End Sub