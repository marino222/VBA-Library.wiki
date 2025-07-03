Hinter jeder Datei, die im PDM abgelegt ist, steht ein IEdmFile5-Objekt. Jede dieser Dateien hat eine einzigartige DocID, welche das File eindeutig identifizieren kann. Die Funktion nimmt als Argument den gesamten Pfad zum entsprechenden File und gibt dessen DocID zurück.

```vb
Public Function GrabDocID(filePath As String) As String
    'Ermittelt die File-ID eines IEdmFile5 Objekts aus dem gesamten
    'Pfad der Datei
    '
    'Argumente: Gesamter Pfad zur Datei
    'Rückgabewert: File ID

    Dim vault As IEdmVault5
    Set vault = New EdmVault5
    vault.LoginAuto "00_Reiden", 0
    
    Dim fileName    As String
    Dim folderName  As String
    
    fileName = Right(filePath, Len(filePath) - InStrRev(filePath, "\"))
    folderName = Left(filePath, InStrRev(filePath, "\"))
    

    Dim folder As IEdmFolder5
    Dim file As IEdmFile5
    Set folder = vault.GetFolderFromPath(folderName)
    Set file = folder.GetFile(fileName)
    

    GrabDocID = CStr(file.ID)

End Function