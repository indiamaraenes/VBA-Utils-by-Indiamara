Sub CopiarDados()
    Sheets("Base").Range("A1:D100").Copy
    Sheets("Resumo").Range("A1").PasteSpecial Paste:=xlPasteValues
    Application.CutCopyMode = False
End Sub