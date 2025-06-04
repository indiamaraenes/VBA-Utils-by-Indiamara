Sub EnviarEmailOutlook()
    Dim OutApp As Object
    Dim OutMail As Object
    Set OutApp = CreateObject("Outlook.Application")
    Set OutMail = OutApp.CreateItem(0)

    With OutMail
        .To = "destinatario@dominio.com"
        .Subject = "Relatório Mensal"
        .Body = "Segue em anexo o relatório."
        .Attachments.Add "C:\Relatorios\mensal.xlsx"
        .Send
    End With
End Sub