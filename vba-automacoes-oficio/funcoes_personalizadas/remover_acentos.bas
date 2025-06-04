Function RemoverAcentos(txt As String) As String
    Dim x As String
    x = txt
    x = Replace(x, "á", "a")
    x = Replace(x, "é", "e")
    x = Replace(x, "í", "i")
    x = Replace(x, "ó", "o")
    x = Replace(x, "ú", "u")
    x = Replace(x, "ç", "c")
    x = Replace(x, "ã", "a")
    x = Replace(x, "õ", "o")
    RemoverAcentos = x
End Function