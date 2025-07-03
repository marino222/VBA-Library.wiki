''vb
# 
Public Function GetDownloadPath() As String
    'Diese Funktion ermittelt den Pfad zum persönlichen Download-Ordners
    'des aktuellen Benutzers
    '
    'Argumente: keine
    'Rückgabewert: Pfad zum Download-Ordner als String

    With CreateObject("Shell.Application").Namespace("shell:Downloads")
        GetDownloadPath = .self.path & "\"
    End With
End Function