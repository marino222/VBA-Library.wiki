```vb
Public Function GetSchemaTypeFromPath(path As String) As String
    'Ermittelt um welche Art von Schema es sich handelt (Hydraulik oder Pneumatik)
    '30 = Hydraulik | 40 = Pneumatik
    'Z.b.: "...\10243.01240" --> "40"
    '
    'Argumente: Gesamter Pfad zum Schema
    'Rückgabewert: "30" oder "40"
    
    Dim filename As String
    filename = Dir(path) 'with extension
    
    filename = Right(filename, 3)
    
    GetSchemaTypeFromPath = filename

End Function
```
Blabla

```vb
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
