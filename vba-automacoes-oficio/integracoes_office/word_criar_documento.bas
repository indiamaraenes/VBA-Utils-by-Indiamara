Sub CriarDocWord()
    Dim WordApp As Object
    Dim Doc As Object
    Set WordApp = CreateObject("Word.Application")
    Set Doc = WordApp.Documents.Add
    WordApp.Visible = True
    Doc.Content.InsertAfter "Relatório gerado em: " & Date
End Sub