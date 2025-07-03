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

