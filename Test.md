Extrahiert aus einem Pfad den Dateinamen ohne Extension.

```vb
Public Function GetFileNameWithoutExt(fullPath As String) As String
    Dim tmp As String
    tmp = Dir(fullPath)
    GetFileNameWithoutExt = Left(tmp, InStrRev(tmp, ".") - 1)
End Function
