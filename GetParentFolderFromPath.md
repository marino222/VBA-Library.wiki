Ermittelt im PDM den übergeordneten Ornder einer Datei. Die Datei wird als gesamter Pfad spezifiziert. Die Funktion gibt den übergeordneten Ordner als IEdmFolder5-Objekt zurück.

```vb
Public Function GetParentFolderFromPath(path As String) As IEdmFolder5
    'Ermittelt den übergeordneten Ordner aus einem Dateipfad
    '
    'Argumente: gesamter Pfad zur Datei
    'Rückgabewert: Ordner als IEdmFolder5 Objekt
    
    Dim pdm As IEdmVault5
    Set pdm = New EdmVault5
    pdm.LoginAuto "00_Reiden", 0
    
    Dim parentFolderPath As String
    parentFolderPath = Left(path, InStrRev(path, "\"))

    Set GetParentFolderFromPath = pdm.GetFolderFromPath(parentFolderPath)
End Function