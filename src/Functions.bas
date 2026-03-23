Attribute VB_Name = "Functions"
Function ColunaConsolidado(CabecalhosMarcas As Range, LinhaSimilares As Range) As String
    Dim resultado As String
    Dim i As Long
    For i = 1 To CabecalhosMarcas.Columns.count
        If LinhaSimilares.Cells(1, i).Value <> "" Then
            resultado = resultado & CabecalhosMarcas.Cells(1, i).Value & " " & LinhaSimilares.Cells(1, i).Value & ", "
        End If
    Next i
    If Len(resultado) > 0 Then
        resultado = Left(resultado, Len(resultado) - 2)
    End If
    ColunaConsolidado = resultado
End Function
Function RemoverCaracteresDuplicados(pWorkRng As Range) As String
Dim xValue As String
Dim xChar As String
Dim xOutValue As String
Set xDic = CreateObject("Scripting.Dictionary")
xValue = pWorkRng.Value
For i = 1 To VBA.Len(xValue)
    xChar = VBA.Mid(xValue, i, 1)
    If xDic.Exists(xChar) Then
    Else
        xDic(xChar) = ""
        xOutValue = xOutValue & xChar
    End If
Next
RemoverCaracteresDuplicados = xOutValue
End Function
Function RemoverTermosDuplicados(txt As String, Optional delim As String = " ") As String
    Dim x
    With CreateObject("Scripting.Dictionary")
        .CompareMode = vbTextCompare
        For Each x In Split(txt, delim)
            If Trim(x) <> "" And Not .Exists(Trim(x)) Then .Add Trim(x), Nothing
        Next
        If .count > 0 Then RemoverTermosDuplicados = Join(.Keys, delim)
    End With
End Function

