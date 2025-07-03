Diese Funktion gibt ein verschachteltes Dictionary gut lesbar auf der Konsole aus.

```vb
Public Sub PrintNestedDictionary(dict As Object, Optional level As Integer = 0)
    'Gibt ein Dictionary auf der Konsole aus

    Dim key As Variant
    Dim innerDict As Object
    Dim indent As String
    Dim i As Integer

    ' Create indentation based on the level
    indent = String(level * 4, " ")

    ' Print the opening curly bracket for the dictionary
    Debug.Print indent & "{"
    ' Iterate through each key in the dictionary
    For Each key In dict.keys
        ' Print the key and value if the value is not a dictionary
        If TypeName(dict(key)) = "Dictionary" Then
            ' Print the key and recursively call for the nested dictionary
            Debug.Print indent & "   " & key & ":"
            Set innerDict = dict(key)
            PrintNestedDictionary innerDict, level + 1
        Else
            ' Print key and value for non-dictionary items
            Debug.Print indent & "    " & key & ": " & dict(key)
        End If
    Next key

    ' Print the closing curly bracket for the dictionary
    Debug.Print indent & "}"
End Sub