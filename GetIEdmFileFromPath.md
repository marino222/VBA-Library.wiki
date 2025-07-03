Ermittelt aufgrund des Pfads zu einer Datei das entsprechende IEdmFile5-Objekt aus dem PDM.

```vb
Public Function GetIEdmFileFromPath(path As String) As IEdmFile5
    'Holt das IEdmFile5 Objekt einer Datei aus dem PDM basierend
    'auf einem gegebenen Dateipfad
    '
    'Argumente: vollständiger Pfad zu Datei
    'Rückgabewert: IEdmFile5 Objekt der Datei


    Dim pdm As IEdmVault5
    Set pdm = New EdmVault5
    pdm.LoginAuto "00_Reiden", 0
    
    Dim parentFolder As IEdmFolder5
    Set parentFolder = GetParentFolderFromPath(path)
    
    Set GetIEdmFileFromPath = pdm.GetFileFromPath(path, parentFolder)
End Function