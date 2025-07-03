Extrahiert den Dateinamen aus einem Pfad. Mit der Option includeFileExtension kann spezifiziert werden, ob die FileExtension auch berücksichtigt werden soll.

```vb
Public Function ExtractFileNameFromPath(path As String, includeFileExtension As Boolean) As String
    'Diese Funktion nimmt als ersten Parameter einen kompletten Pfad zu einer Datei.
    'Aus diesem Pfad wird der Name der Datei extrahiert. Mit dem zweiten Parameter kann
    'spezifiziert werden, ob die Dateiendung mit ausgegeben werden soll oder nicht
    'True = Dateiendung wird auch ausgegeben

    Dim fileNameExtension As String
    fileNameExtension = Mid(path, InStrRev(path, "\") + 1) 'Dateiname inkl. Dateiendung extrahieren

    'Prüfen, ob Dateiendung auch berücksichtigt werden soll
    If includeFileExtension = True Then
        ExtractFileNameFromPath = fileNameExtension
    Else
        'Dateiendung entfernen, indem 7 Zeichen von Rechts entfernt werden
        'Alle möglichen SolidWorks Dateiendungen sind 6 Zeichen lang plus der Punkt
        ExtractFileNameFromPath = Left(fileNameExtension, Len(fileNameExtension) - 7)
    End If

End Function