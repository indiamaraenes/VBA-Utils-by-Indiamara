Sub ExportarParaAccess()
    Dim db As DAO.Database
    Set db = OpenDatabase("C:\MeuBanco.accdb")
    db.Execute "INSERT INTO TabelaDestino (Campo1, Campo2) VALUES ('Dado1', 'Dado2')"
    db.Close
End Sub