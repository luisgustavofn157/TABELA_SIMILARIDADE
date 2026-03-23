Attribute VB_Name = "Subs"
Sub AtualizarBase(control As IRibbonControl)
    Dim resposta As Integer
    Dim UltimaAtualizacao As Date
    If Not IsEmpty(ThisWorkbook.Sheets("Configurações").Range("A1")) Then
        UltimaAtualizacao = ThisWorkbook.Sheets("Configurações").Range("B1").Value
    End If
    Do
        If UltimaAtualizacao = 0 Then
            resposta = MsgBox("Atualize o banco de dados do catálogo.", vbExclamation + vbOKCancel, "Atenção!")
        Else
            resposta = MsgBox("Atualize o banco de dados do catálogo." & vbCrLf & vbCrLf & "Última atualização: " & UltimaAtualizacao, vbExclamation + vbOKCancel, "Atenção!")
        End If
        If resposta = vbOK Then
            EnderecoBase = Application.GetOpenFilename("Arquivos CSV (*.csv), *.csv", , "Selecione a base atualizada do catálogo")
            If EnderecoBase <> False Then
                UltimaAtualizacao = Now
                ThisWorkbook.Sheets("Configurações").Range("B1").Value = UltimaAtualizacao
                ThisWorkbook.Sheets("Configurações").Range("B2").Value = EnderecoBase
                MsgBox "Atualização concluída com sucesso", vbInformation, "Atualização Concluída!"
                Exit Do
            End If
        Else
            If UltimaAtualizacao = 0 Then
                resposta = MsgBox("Não é possível garantir que seu tratamento estará o mais fiel possível sem atualizar a base, apenas confirme caso tenha certeza de ter a base mais atualizada já vinculada ao arquivo", vbCritical + vbYesNo, "Risco de erro no tratamento!")
            Else
                resposta = MsgBox("Não é possível garantir que seu tratamento estará o mais fiel possível sem atualizar a base, apenas confirme caso tenha certeza de ter a base mais atualizada já vinculada ao arquivo" & vbCrLf & vbCrLf & "Última atualização: " & UltimaAtualizacao, vbCritical + vbYesNo, "Risco de erro no tratamento!")
            End If
            If resposta = vbYes Then
                Exit Sub
            End If
        End If
    Loop
End Sub
Sub TratarSimilaridade(control As IRibbonControl)
'Declaração de Variáveis
    Dim dictE As Object
    Dim dictB As Object
    Dim lastRow As Long
    Dim i As Long
    Dim keyE As Variant
    Dim keyB As Variant
    Dim cell As Range
    Dim MarcaPrincipal As String
    MarcaPrincipal = Range("A1").Value

'On Error GoTo erro:
Application.ScreenUpdating = False

'Verificação do número de linhas
    x1 = Application.WorksheetFunction.CountA(Range("A:A")): x2 = Application.WorksheetFunction.CountA(Range("B:B")): x3 = Application.WorksheetFunction.CountA(Range("C:C")): x4 = Application.WorksheetFunction.CountA(Range("D:D")): x5 = Application.WorksheetFunction.CountA(Range("E:E"))
    Let ActiveSheet.AutoFilterMode = False
    If x1 < 5 And x2 < 5 And x3 < 5 And x4 < 5 And s5 < 5 Then
        MsgBox "Base de dados insuficiente"
        Exit Sub
    End If
    X6 = Application.WorksheetFunction.CountA(Range("F:F"))
    
    If X6 > 0 Then
        MsgBox "A base deve conter informações até no máximo a coluna E"
        Exit Sub
    End If

    If Not (x1 = x2 And x1 = x3 And x1 = x4 And x1 = x5) Then
        Range("G1").Value = x1: Range("G2").Value = x2: Range("G3").Value = x3: Range("G4").Value = x4: Range("G5").Value = x5: Range("G6").FormulaR1C1 = "=LARGE(R[-5]C:R[-1]C,1)": Range("G7").FormulaR1C1 = "=SMALL(R[-6]C:R[-2]C,1)"
        xMax = Range("G6").Value
        xMin = Range("G7").Value
        Columns("G:G").Find(xMin).Activate
        xMin = ActiveCell.row
        Range("G:G").ClearContents
        Range("A:E").AutoFilter Field:=xMin, Criteria1:="="
        MsgBox "Número de linhas incorreto, possíveis células incorretas selecionadas, corrija-as e execute novamente"
        Exit Sub
    End If

'Modelagem inicial
    Let ActiveSheet.AutoFilterMode = False
    Range("A:A,C:C").Delete
    Rows("1:1").Insert
    Range("A1").Value = "Código Alternativo"
    Range("C1").Value = "Código Similar"

'Chaveamento
    Numitens = Range("a1", Range("A1048576").End(xlUp)).Rows.count
    Columns("C:C").Insert
    Range("C2:C" & Numitens).FormulaR1C1 = "=RC[-2]&RC[-1]"

    Range("C1").Value = "Concatenado"
    Columns("D:D").Insert
    Range("D2:D" & Numitens).FormulaR1C1 = "=IF(COUNTIF(R2C3:RC[-1],RC[-1])=1,"""",COUNTIF(R2C3:RC[-1],RC[-1]))"
    Columns("E:E").Insert
    Range("E2:E" & Numitens).FormulaR1C1 = "=RC[-3]&RC[-1]"
    
'Cria dicionários da coluna E e B
    Set dictE = CreateObject("Scripting.Dictionary")
    Set dictB = CreateObject("Scripting.Dictionary")

    lastRow = Cells(Rows.count, "E").End(xlUp).row

    For i = 2 To lastRow
        keyE = Cells(i, "E").Value
        keyB = Cells(i, "B").Value

        If Not dictE.Exists(keyE) Then
            dictE.Add keyE, 1
            dictB.Add keyE, keyB
        End If
    Next i
    
    Range("E1").Value = "Marca"
    Columns("E:E").Copy
    Columns("B:B").PasteSpecial Paste:=xlPasteValues, Operation:=xlNone, SkipBlanks:=False, Transpose:=False
    Columns("C:C").Copy
    Columns("C:C").PasteSpecial Paste:=xlPasteValues, Operation:=xlNone, SkipBlanks:=False, Transpose:=False
    
'Melhora na visualização dos dados
    Columns("D:E").Delete
    Range("A1:D1").AutoFilter
    Columns("A:D").AutoFit
    Columns("A:D").HorizontalAlignment = xlLeft
    
'Layout de Similaridade
    Columns("A:A").Copy
    Columns("F:F").PasteSpecial Paste:=xlPasteValues, Operation:=xlNone, SkipBlanks:=False, Transpose:=False
    Range("F:F").RemoveDuplicates Columns:=1, Header:=xlNo
    Columns("B:B").Copy
    Columns("H:H").PasteSpecial Paste:=xlPasteValues, Operation:=xlNone, SkipBlanks:=False, Transpose:=False
    Range("H:H").RemoveDuplicates Columns:=1, Header:=xlN
    Range("H1").ClearContents
    Range("F1").Value = MarcaPrincipal
    NumLin = Range("H1048576").End(xlUp).row
    Range("H2:H" & NumLin).Sort key1:=Range("H1"), order1:=xlAscending
    Range("H2:H" & NumLin).Copy
    Range("G1").PasteSpecial Paste:=xlPasteAll, Operation:=xlNone, SkipBlanks:=False, Transpose:=True
    Range("H2:H" & NumLin).ClearContents
    NumCol = Range("XFA1").End(xlToLeft).column
    NumLin = Range("F1048576").End(xlUp).row
    Range(Cells(2, 7), Cells(NumLin, NumCol)).FormulaR1C1 = "=XLOOKUP(RC6&R1C,C3,C4,""-"")"

'Melhora na visualização dos dados
    Range("F1").CurrentRegion.Select
        With Selection
            .Copy
            .PasteSpecial Paste:=xlPasteValues
            .NumberFormat = "0"
            .Replace "-", ""
            .ColumnWidth = 100
            .Columns.AutoFit
            .HorizontalAlignment = xlLeft
        End With
        
'Proc para trazer nomes corretos das Marcas
    Range("F1", Range("F1").End(xlToRight)).Select
    For Each cell In Range("F1", Range("F1").End(xlToRight))
        If dictE.Exists(cell.Value) Then
            cell.Value = dictB(cell.Value)
        End If
    Next cell

'Detalhes finais
    Range("F1").CurrentRegion.Select
    ActiveWindow.SmallScroll ToRight:=0
    Application.ScreenUpdating = True
    
    
    
    respostaUsuario = MsgBox("Deseja substituir os dados da planilha SIMILARIDADE pelas colunas selecionadas de EXTRAÇÃO SIMILARIDADE?", vbYesNo + vbQuestion, "Confirmação de Substituição")
    
    If respostaUsuario = vbYes Then
       Call TrazerParaSIMILARIDADE(Nothing)
    End If

    Exit Sub
erro:
    MsgBox "Algo fora de padrão, código não executado corretamente..."
End Sub
Sub TrazerParaSIMILARIDADE(control As IRibbonControl)
inicio:
    Dim colInicial As Integer
    Dim colFinal As Integer
    Dim linFinal As Integer
    Dim verificacaoCol As Integer
    Dim consolidadoCol As Integer
    Dim encontradoVerificacao As Boolean
    Dim encontradoConsolidado As Boolean
    Dim numColunasEntre As Integer
    Dim colunaInicio As Integer
    Dim colunaFim As Integer
    Dim respostaUsuario As Integer

    Worksheets("EXTRAÇÃO SIMILARIDADE").Activate
    Worksheets("EXTRAÇÃO SIMILARIDADE").Range("F1").CurrentRegion.Select
    
    With Selection
        colInicial = .column
        colFinal = .Columns(.Columns.count).column
        linFinal = .Rows(.Rows.count).row
    End With

    encontradoVerificacao = False
    encontradoConsolidado = False

    With Worksheets("SIMILARIDADE").Rows(1)
        For i = 1 To .Columns.count
            If .Cells(i).Value = "VERIFICAÇÃO" Then
                verificacaoCol = i
                encontradoVerificacao = True
            ElseIf .Cells(i).Value = "CONSOLIDADO" Then
                consolidadoCol = i
                encontradoConsolidado = True
            End If

            If encontradoVerificacao And encontradoConsolidado Then Exit For
        Next i
    End With

    numColunasEntre = consolidadoCol - verificacaoCol - 1
    
    If numColunasEntre = 1 Then
        Worksheets("SIMILARIDADE").Columns(verificacaoCol + 2).Insert Shift:=xlToRight
        GoTo inicio:
    End If
    
    If numColunasEntre > 1 Then
        Worksheets("SIMILARIDADE").Range(Worksheets("SIMILARIDADE").Cells(1, verificacaoCol + 2), Worksheets("SIMILARIDADE").Cells(1, consolidadoCol - 1)).EntireColumn.Delete
        Worksheets("SIMILARIDADE").Range(Worksheets("SIMILARIDADE").Cells(1, verificacaoCol + 1), Worksheets("SIMILARIDADE").Cells(linFinal, verificacaoCol + 1)).ClearContents

            For i = 1 To colFinal - colInicial
                Worksheets("SIMILARIDADE").Columns(verificacaoCol + 2).Insert Shift:=xlToRight
            Next i
    
        Selection.Copy
        Worksheets("SIMILARIDADE").Cells(1, verificacaoCol + 1).PasteSpecial xlPasteValues
    End If
    
    Worksheets("SIMILARIDADE").Rows(2).Copy
    Worksheets("SIMILARIDADE").Rows("2:" & linFinal).PasteSpecial xlPasteFormats
    Worksheets("SIMILARIDADE").Rows(linFinal + 1 & ":" & Worksheets("SIMILARIDADE").Rows.count).Clear
    Worksheets("SIMILARIDADE").Activate
    Range("A1").Select
    
    respostaUsuario = MsgBox("Deseja gerar a PLANILHA VERIFICADA?", vbYesNo + vbQuestion, "Confirmação de Substituição")
    
    If respostaUsuario = vbYes Then
       Call GerarSimilaridadeVerificada(Nothing)
    End If
    
End Sub
Sub GerarSimilaridadeVerificada(control As IRibbonControl)

'''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''
'Definir Colunas de Marca
'''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''
    Dim colInicial As Long
    Dim colFinal As Long
    Dim planilha As Worksheet
    Dim selecionouColunasInteiras As Boolean
    
    On Error Resume Next
    Set planilha = ThisWorkbook.Worksheets("SIMILARIDADE")
    If err.Number <> 0 Then
        err.Clear
        MsgBox "Para que o código rode perfeitamente é necessário que no documento exista uma planilha chamada 'SIMILARIDADE'", vbCritical, "Planilha Similaridade não encontrada"
        Exit Sub
    End If
    On Error GoTo 0
    
    planilha.Activate
    
    colInicial = Rows(1).Find("VERIFICAÇÃO", LookIn:=xlValues).column
    colFinal = Rows(1).Find("CONSOLIDADO", LookIn:=xlValues).column

    If colInicial > 0 And colFinal > 0 Then
        colInicial = colInicial + 1
        colFinal = colFinal - 1
        colMarcas = "$" & Split(Cells(1, colInicial).Address, "$")(1) & ":$" & Split(Cells(1, colFinal).Address, "$")(1)
        linFinal = planilha.Cells(planilha.Rows.count, colInicial).End(xlUp).row
        ThisWorkbook.Sheets("Configurações").Range("B3").Value = colInicial
        ThisWorkbook.Sheets("Configurações").Range("B4").Value = colFinal
        ThisWorkbook.Sheets("Configurações").Range("B5").Value = colMarcas
        ThisWorkbook.Sheets("Configurações").Range("B6").Value = linFinal
        
        Range(colMarcas).Select
        
        If MsgBox("O intervalo desejado é " & colMarcas & "?", vbYesNo, "Intervalo de Colunas") = vbNo Then
            selecionouColunasInteiras = False
            Do While Not selecionouColunasInteiras
                Cells(1, colInicial).Select
                
                On Error Resume Next
                Set colMarcas = Application.InputBox("Selecione o intervalo de colunas desejado:", "Intervalo de Colunas", Type:=8)
                If err.Number <> 0 Then
                    err.Clear
                    Exit Sub
                End If
                On Error GoTo 0
                
                If Not colMarcas Is Nothing Then
                    If colMarcas.Rows.count < planilha.Rows.count Then
                        MsgBox "Por favor, selecione apenas colunas inteiras"
                    Else
                        selecionouColunasInteiras = True
                        colInicial = colMarcas.Columns(1).column
                        colFinal = colMarcas.Columns(colMarcas.Columns.count).column
                        linFinal = planilha.Cells(planilha.Rows.count, colInicial).End(xlUp).row
                        
                    End If
                Else
                    Exit Sub
                End If
            Loop
        End If
        If TypeName(colMarcas) = "Range" Then
            colMarcas = colMarcas.Address
        End If
        
        MsgBox "O intervalo de marcas é: " & colMarcas & vbCrLf & "A última linha preenchida na primeira coluna do intervalo é: " & linFinal
        
    Else
        MsgBox "Sua planilha está fora do Layout, verifique se tem uma coluna chamada 'VERIFICAÇÃO' e outra chamada 'CONSOLIDADO' na linha 1"
    End If

'''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''
'Parte do código responsável por criar a nova guia
'''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''
    Dim sheetName As String
    sheetName = "SIMILARIDADE VERIFICADA"
    Dim sheetExists As Boolean
    sheetExists = False
    Dim answer As Integer

    Application.ScreenUpdating = False
    Application.Calculation = xlCalculationManual

    For Each Sheet In Worksheets
        If Sheet.Name = sheetName Then
            sheetExists = True
            Exit For
        End If
    Next Sheet

    If sheetExists Then
        answer = MsgBox("A planilha '" & sheetName & "' já existe. Deseja substituí-la?", vbYesNo + vbQuestion, "Planilha já existe")
        If answer = vbYes Then
            Application.DisplayAlerts = False
            Sheets(sheetName).Delete
            Application.DisplayAlerts = True
        Else
            Exit Sub
        End If
    End If

    Sheets.Add(After:=Sheets(Sheets.count)).Name = sheetName
    
'''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''
'Criar Cabeçalhos padrões
'''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''
    Dim CabeçalhosSimilaridadePadrão() As Variant
    headers = Array("ÚLTIMO NÍVEL", "CARACTERÍSTICAS", "COMPLEMENTO", "NOME PRODUTO", "DIMENSÕES", "INFORMAÇÕES COMPLEMENTARES", "APLICAÇÃO", "TIPO SISTEMA", "CÓDIGO SISTEMA", "POSIÇÃO IMAGEM", "LINHA", "CSA", "STATUS", "VERIFICAÇÃO", "CONSOLIDADO", "CONSOLIDADO CSA", "CONSOLIDADO NOVOS", "CÓDIGOS DUPLICADOS")

    Range("A1:R1").Value = headers
    
'''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''
'Criar CONSOLIDADO, CONSOLIDADO CSA, CONSOLIDADO NOVOS, CÓDIGOS DUPLICADOS, CÓDIGOS DUPLICADOS
'''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''
    Dim wsConfig As Worksheet
    Dim wsSim As Worksheet
    Dim wsSimVer As Worksheet
    Dim wbBase As Workbook
    Dim wsBase As Worksheet
    Dim i As Long
    Dim j As Long
    Dim k As Long
    Dim cabecalho As String
    Dim valorCelula As String
    Dim encontrado As Boolean
    
    Set wsConfig = ThisWorkbook.Sheets("Configurações")
    
    colInicial = wsConfig.Range("B3").Value
    colFinal = wsConfig.Range("B4").Value
    linFinal = wsConfig.Range("B6").Value
    
    Set wsSim = ThisWorkbook.Sheets("SIMILARIDADE")
    Set wsSimVer = ThisWorkbook.Sheets("SIMILARIDADE VERIFICADA")
    
    Set wbBase = Workbooks.Open(wsConfig.Range("B2").Value)
    Set wsBase = wbBase.Sheets(1)
    
    Dim dadosSim() As Variant
    dadosSim = wsSim.Range(wsSim.Cells(1, 1), wsSim.Cells(linFinal, colFinal)).Value
    
    Dim dictBase As Object
    Set dictBase = CreateObject("Scripting.Dictionary")
    
    ' Cria um dicionário para armazenar a quantidade de vezes que cada combinação de cabeçalho e valorCelula aparece na base
    Dim dictValorCelula As Object
    Set dictValorCelula = CreateObject("Scripting.Dictionary")
    
    With wsBase
        For k = 2 To .Cells(.Rows.count, "A").End(xlUp).row
            cabecalho = .Cells(k, "E").Value
            valorCelula = .Cells(k, "F").Value
            Dim chave As String
            chave = cabecalho & " " & valorCelula
    
            If Not dictBase.Exists(chave) Then
                dictBase.Add chave, k
            End If
            
            ' Verifica todas as linhas da base e armazena a quantidade de vezes que cada combinação de cabeçalho e valorCelula aparece no dicionário
            If Not dictValorCelula.Exists(chave) Then
                dictValorCelula.Add chave, 1
            Else
                dictValorCelula(chave) = dictValorCelula(chave) + 1
            End If
        Next k
    End With
        For i = 2 To linFinal
        encontrado = False

        For j = colInicial To colFinal

            cabecalho = dadosSim(1, j)
            valorCelula = dadosSim(i, j)

            If valorCelula <> "" Then

                If wsSimVer.Cells(i, "O").Value <> "" Then

                    wsSimVer.Cells(i, "O").Value = wsSimVer.Cells(i, "O").Value & ", "
                End If

                wsSimVer.Cells(i, "O").Value = wsSimVer.Cells(i, "O").Value & cabecalho & " " & valorCelula

            End If

            If dictBase.Exists(cabecalho & " " & valorCelula) Then

                encontrado = True

                If IsEmpty(wsSimVer.Cells(i, "P")) Then

                    wsSimVer.Cells(i, "P") = cabecalho & " (" & wsBase.Cells(dictBase(cabecalho & " " & valorCelula), "A") & ")"
                Else

                    wsSimVer.Cells(i, "P") = wsSimVer.Cells(i, "P") & ", " & cabecalho & " (" & wsBase.Cells(dictBase(cabecalho & " " & valorCelula), "A") & ")"
                End If
                Else

                If valorCelula <> "" Then

                    If IsEmpty(wsSimVer.Cells(i, "Q")) Then

                        wsSimVer.Cells(i, "Q") = cabecalho & " " & valorCelula
                    Else

                        wsSimVer.Cells(i, "Q") = wsSimVer.Cells(i, "Q") & ", " & cabecalho & " " & valorCelula
                    End If

                End If

            End If
            
            If dictValorCelula.Exists(cabecalho & " " & valorCelula) And dictValorCelula(cabecalho & " " & valorCelula) > 1 Then
                If IsEmpty(wsSimVer.Cells(i, "R")) Then
                    wsSimVer.Cells(i, "R") = cabecalho & " " & valorCelula
                Else
                    wsSimVer.Cells(i, "R") = wsSimVer.Cells(i, "R") & ", " & cabecalho & " " & valorCelula
                End If
            End If

        Next j

    Next i
    
'''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''
'Categorização de ATUALIZAÇÃO, CADASTRADO, DIVERGENTES, DUPLICADOS, NOVO e PARCIAL (NOVO)
'''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''
    Dim ws As Worksheet
    Dim lastRow As Long
    Dim dict As Object
    
    Set ws = ThisWorkbook.Sheets("SIMILARIDADE VERIFICADA")
    
    lastRow = ws.Cells(ws.Rows.count, "O").End(xlUp).row
    
    For i = 2 To lastRow
        Set dict = CreateObject("Scripting.Dictionary")
        Dim cellValue As String
        cellValue = ws.Cells(i, "P").Value
        
        If InStr(1, cellValue, ",") > 0 Then
            Dim items() As String
            items = Split(cellValue, ",")
            
            Dim result As String
            result = ""
            
            For Each item In items
                item = Trim(item)
                
                Dim startParenthesis As Long
                startParenthesis = InStr(1, item, "(")
                
                Dim endParenthesis As Long
                endParenthesis = InStr(1, item, ")")
                
                If startParenthesis > 0 And endParenthesis > startParenthesis Then
                    Dim key As String
                    key = Mid(item, startParenthesis + 1, endParenthesis - startParenthesis - 1)
                    
                    If Not dict.Exists(key) Then
                        dict.Add key, True
                        
                        If result <> "" Then result = result & ", "
                        result = result & item
                    End If
                End If
            Next
            
            ws.Cells(i, "P").Value = result
        End If
    Next i
    
    Set dict = Nothing
    
    For i = 2 To lastRow
        If IsEmpty(ws.Cells(i, "N").Value) Then
            If InStr(1, ws.Cells(i, "P").Value, ",") > 1 And ws.Cells(i, "R").Value <> "" Then
                ws.Cells(i, "N").Value = "DIVERGENTES/DUPLICADO"
                ThisWorkbook.Worksheets("SIMILARIDADE").Cells(i, "N").Value = "DIVERGENTES/DUPLICADO"
            ElseIf InStr(1, ws.Cells(i, "P").Value, ",") > 0 Then
                ws.Cells(i, "N").Value = "DIVERGENTES"
                ThisWorkbook.Worksheets("SIMILARIDADE").Cells(i, "N").Value = "DIVERGENTES"
            ElseIf ws.Cells(i, "R").Value <> "" Then
                ws.Cells(i, "N").Value = "DUPLICADO"
                ThisWorkbook.Worksheets("SIMILARIDADE").Cells(i, "N").Value = "DUPLICADO"
            ElseIf IsEmpty(ws.Cells(i, "P").Value) And ws.Cells(i, "O").Value = ws.Cells(i, "Q").Value Then
                ws.Cells(i, "N").Value = "NOVO"
                ThisWorkbook.Worksheets("SIMILARIDADE").Cells(i, "N").Value = "NOVO"
            ElseIf IsEmpty(ws.Cells(i, "Q").Value) And InStr(1, ws.Cells(i, "P").Value, ",") = 0 Then
                ws.Cells(i, "N").Value = "CADASTRADO"
                ThisWorkbook.Worksheets("SIMILARIDADE").Cells(i, "N").Value = "CADASTRADO"
            ElseIf Not IsEmpty(ws.Cells(i, "Q").Value) Then
                
                Dim firstComma As Long
                firstComma = InStr(1, ws.Cells(i, "O").Value, ",")
                
                If firstComma > 0 Then
                
                    Dim valueBeforeFirstComma As String
                    valueBeforeFirstComma = Left(ws.Cells(i, "O").Value, firstComma - 1)
                    
                If valueBeforeFirstComma = ws.Cells(i, "Q").Value Then
                    ws.Cells(i, "N").Value = "ATUALIZAÇÃO"
                    ThisWorkbook.Worksheets("SIMILARIDADE").Cells(i, "N").Value = "ATUALIZAÇÃO"
                Else
                    ws.Cells(i, "N").Value = "PARCIAL (NOVO)"
                    ThisWorkbook.Worksheets("SIMILARIDADE").Cells(i, "N").Value = "PARCIAL (NOVO)"
            End If
                
            Else
                If ws.Cells(i, "O").Value = ws.Cells(i, "Q").Value Then
                    ws.Cells(i, "N").Value = "ATUALIZAÇÃO"
                    ThisWorkbook.Worksheets("SIMILARIDADE").Cells(i, "N").Value = "ATUALIZAÇÃO"
                Else
                    ws.Cells(i, "N").Value = "PARCIAL (NOVO)"
                    ThisWorkbook.Worksheets("SIMILARIDADE").Cells(i, "N").Value = "PARCIAL (NOVO)"
                End If
            End If
                
                Else
                    ws.Cells(i, "N").Value = "PARCIAL (NOVO)"
                    Worksheets("SIMILARIDADE").Cells(i, "N").Value = "PARCIAL (NOVO)"
                End If
        End If
    Next i

'''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''
'Preenchimento de informações
'''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''
    Dim CSA As String
    
    lastRow = wsSimVer.Cells(wsSimVer.Rows.count, "O").End(xlUp).row
    
    For i = 2 To lastRow
        If wsSimVer.Cells(i, "N").Value = "ATUALIZAÇÃO" Or wsSimVer.Cells(i, "N").Value = "CADASTRADO" Or wsSimVer.Cells(i, "N").Value = "PARCIAL (NOVO)" Then
            CSA = Mid(wsSimVer.Cells(i, "P"), InStr(wsSimVer.Cells(i, "P"), "(") + 1, InStr(wsSimVer.Cells(i, "P"), ")") - InStr(wsSimVer.Cells(i, "P"), "(") - 1)
            
            'Último Nível
            wsSimVer.Cells(i, "A").Formula = "=VLOOKUP(""" & CSA & """,'" & wbBase.Name & "'!A:B,2,FALSE)"
            wsSimVer.Cells(i, "A").Value = wsSimVer.Cells(i, "A").Value
            
            'Característica
            wsSimVer.Cells(i, "B").Formula = "=VLOOKUP(""" & CSA & """,'" & wbBase.Name & "'!A:C,3,FALSE)"
            wsSimVer.Cells(i, "B").Value = wsSimVer.Cells(i, "B").Value
            
            'Complemento
            wsSimVer.Cells(i, "C").Formula = "=VLOOKUP(""" & CSA & """,'" & wbBase.Name & "'!A:D,4,FALSE)"
            wsSimVer.Cells(i, "C").Value = wsSimVer.Cells(i, "C").Value
            
            'Dimensões
            wsSimVer.Cells(i, "E").Formula = "=VLOOKUP(""" & CSA & """,'" & wbBase.Name & "'!A:H,8,FALSE)"
            wsSimVer.Cells(i, "E").Value = wsSimVer.Cells(i, "E").Value
            
            'Aplicação
            wsSimVer.Cells(i, "G").Formula = "=VLOOKUP(""" & CSA & """,'" & wbBase.Name & "'!A:J,10,FALSE)"
            wsSimVer.Cells(i, "G").Value = wsSimVer.Cells(i, "G").Value
            
            'Linha
            wsSimVer.Cells(i, "K").Formula = "=IF(VLOOKUP(""" & CSA & """,'" & wbBase.Name & "'!A:K,11,FALSE)=""NULL"", IF(VLOOKUP(""" & CSA & """,'" & wbBase.Name & "'!A:L,12,FALSE)=""NULL"", """", VLOOKUP(""" & CSA & """,'" & wbBase.Name & "'!A:K,10,FALSE)), VLOOKUP(""" & CSA & """,'" & wbBase.Name & "'!A:K,11,FALSE))"
            wsSimVer.Cells(i, "K").Value = wsSimVer.Cells(i, "K").Value
            
            'CSA
            wsSimVer.Cells(i, "L").Formula = "=MID(" & wsSimVer.Cells(i, "P").Address & ",FIND(""("", " & wsSimVer.Cells(i, "P").Address & ")+1,(FIND("")"", " & wsSimVer.Cells(i, "P").Address & "))-(FIND(""("", " & wsSimVer.Cells(i, "P").Address & ")+1))"
            wsSimVer.Cells(i, "L").Copy
            wsSimVer.Cells(i, "L").PasteSpecial Paste:=xlPasteValues, Operation:=xlNone, SkipBlanks:=False, Transpose:=False
            
            'STATUS
            wsSimVer.Cells(i, "M").Formula = "=VLOOKUP(""" & CSA & """,'" & wbBase.Name & "'!A:M,13,FALSE)"
            wsSimVer.Cells(i, "M").Value = wsSimVer.Cells(i, "M").Value
            
            'Apaga NULL das colunas B e C
            wsSimVer.Range("A2:M" & lastRow).Replace What:="NULL", Replacement:="", LookAt:=xlWhole
            
            'Nome Produto
            wsSimVer.Cells(i, "D").Value = wsSimVer.Cells(i, "A").Value & " " & wsSimVer.Cells(i, "B").Value & " " & wsSimVer.Cells(i, "C").Value
            
        End If
    Next i

    wbBase.Close False
'''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''
'Formatação da SIMILARIDADE VERIFICADA
'''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''

    ThisWorkbook.Sheets("SIMILARIDADE VERIFICADA").Activate

    Range("O1:R" & lastRow).Interior.Color = RGB(252, 228, 214)
    Range("A1:N" & lastRow).Interior.Color = RGB(237, 237, 237)

    With Range("A1:R" & lastRow)
        .RowHeight = 85
        .ColumnWidth = 32
        .Font.Name = "Calibri"
        .Font.Size = 18
        .Borders.Color = RGB(0, 0, 0)
        .HorizontalAlignment = xlCenter
        .VerticalAlignment = xlCenter
        .WrapText = True
    End With

    Range("O1:Q" & lastRow).ColumnWidth = 60
    Columns("H:J").Hidden = True
    
    Range("A1:R1").Font.Bold = True
    ActiveWindow.Zoom = 50
    ActiveWindow.FreezePanes = False
    Range("A2").Select
    ActiveWindow.FreezePanes = True
    Range("A1").Select
    Selection.AutoFilter
'''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''
'Formatação Condicional nos itens para Revisão
'''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''
    Dim rng As Range
    Set rng = Range("N:N")
    
    With rng.FormatConditions.Add(Type:=xlCellValue, Operator:=xlEqual, Formula1:="=""DUPLICADO""")
        .Interior.Color = RGB(192, 0, 0)
        .Font.Color = RGB(255, 255, 255)
        .Font.Bold = True
    End With
    
    With rng.FormatConditions.Add(Type:=xlCellValue, Operator:=xlEqual, Formula1:="=""DIVERGENTES""")
        .Interior.Color = RGB(192, 0, 0)
        .Font.Color = RGB(255, 255, 255)
        .Font.Bold = True
    End With
    
    With rng.FormatConditions.Add(Type:=xlCellValue, Operator:=xlEqual, Formula1:="=""DIVERGENTES/DUPLICADO""")
        .Interior.Color = RGB(192, 0, 0)
        .Font.Color = RGB(255, 255, 255)
        .Font.Bold = True
    End With
    
    
    Dim encontradoConsolidado As Boolean
    Dim consolidadoCol As Integer
    encontradoConsolidado = False
    
    With Worksheets("SIMILARIDADE").Rows(1)
        For i = 1 To .Columns.count
            If .Cells(i).Value = "CONSOLIDADO" Then
                consolidadoCol = i
                encontradoConsolidado = True
            End If
    
            If encontradoConsolidado Then Exit For
        Next i
    End With
    
    ThisWorkbook.Sheets("SIMILARIDADE VERIFICADA").Tab.Color = RGB(84, 130, 53)
        With Worksheets("SIMILARIDADE")
        .Range(.Cells(2, consolidadoCol), .Cells(linFinal, consolidadoCol)).Formula2R1C1 = "=COLUNACONSOLIDADO(R1C" & colInicial & ":R1C" & colFinal & ",R[0]C" & colInicial & ":R[0]C" & colFinal & ")"
    End With
    
'''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''
'Encerramento do código
'''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''
    Application.Calculation = xlCalculationAutomatic
    Application.ScreenUpdating = True
End Sub
Sub TabeladeRevisão(control As IRibbonControl)
Dim cols As Variant
Dim ws As Worksheet
Dim i As Integer
Application.ScreenUpdating = False
    
    'Verificação da existencia de uma planilha DIVERGENTES
    For Each ws In ActiveWorkbook.Worksheets
    If ws.Name = "TABELA REVISÃO" Then
        Application.DisplayAlerts = False
        ws.Delete
        Application.DisplayAlerts = True
        Exit For
    End If
    Next ws
   
    'Filtrar DIVERGENTES
    Sheets("SIMILARIDADE VERIFICADA").Select
    Set rngFilter = Sheets("SIMILARIDADE VERIFICADA").Range("N:N")
    rngFilter.AutoFilter Field:=14, Criteria1:=Array("DIVERGENTES", "DIVERGENTES/DUPLICADO", "DUPLICADO"), Operator:=xlFilterValues

    'Copiar e colar em nova aba
    cols = Array("N", "O", "P", "Q", "R")
    Sheets.Add(After:=Sheets(Sheets.count)).Name = "TABELA REVISÃO"
    i = 1
    
    For Each col In cols
        Set Intervalo = Sheets("SIMILARIDADE VERIFICADA").Range(col & "1:" & col & Sheets("SIMILARIDADE VERIFICADA").Cells.SpecialCells(xlCellTypeLastCell).row).SpecialCells(xlCellTypeVisible)
        
        Intervalo.Copy
        Sheets("TABELA REVISÃO").Cells(1, i).PasteSpecial xlPasteAll
        
        i = i + 1
    Next col
    Sheets("SIMILARIDADE VERIFICADA").ShowAllData
    Sheets("TABELA REVISÃO").Parent.Windows(1).Zoom = 50
    Range("B:B").Insert
    Range("B1").Value = "CNA"
    Range("1:1").RowHeight = 85
    Range("A:A").ColumnWidth = 42
    Range("B:B").ColumnWidth = 25
    Range("C:F").ColumnWidth = 75
    
    Range("A1").CurrentRegion.Select
    With Selection
        .VerticalAlignment = xlCenter
        .HorizontalAlignment = xlCenter
        .WrapText = True
    End With
    
    ActiveWindow.FreezePanes = False
    Range("A2").Select
    ActiveWindow.FreezePanes = True
    
Range("A1").Select
Range("A1").AutoFilter
Application.ScreenUpdating = True
End Sub
Sub TabelaGeralAtualizações(control As IRibbonControl)
Dim rng As Range
Dim cols As Variant
Dim ws As Worksheet
Dim i As Long
Dim j As Long
Dim cel As Range
Dim ValorEntreParenteses As String
Dim ValorOriginal As String
Dim Marca As String
Marca = "Cofap"

Application.ScreenUpdating = False
    
    'Verificação da existencia de uma planilha TABELA GERAL ATUALIZAÇÃO
    For Each ws In ActiveWorkbook.Worksheets
    If ws.Name = "TABELA GERAL ATUALIZAÇÃO" Then
        Application.DisplayAlerts = False
        ws.Delete
        Application.DisplayAlerts = True
        Exit For
    End If
    Next ws
   
    'Filtrar ATUALIZAÇÃO
    Sheets("SIMILARIDADE VERIFICADA").Select
    Set rngFilter = Sheets("SIMILARIDADE VERIFICADA").Range("N:N")
    
    Dim count As Long
    count = Application.CountIf(rngFilter, "ATUALIZAÇÃO")
    If count > 0 Then
        rngFilter.AutoFilter Field:=14, Criteria1:="ATUALIZAÇÃO"
    Else
        MsgBox "Não há Produtos de Atualização"
        Exit Sub
    End If

    'Copiar e colar em nova aba
    cols = Array("K", "L")
    Sheets.Add(After:=Sheets(Sheets.count)).Name = "TABELA GERAL ATUALIZAÇÃO"
    
    j = 1
    
    'Loop para Preenchimento de Código da Marca Principal
    Set rng = Sheets("SIMILARIDADE VERIFICADA").Range("N:N").SpecialCells(xlCellTypeVisible)
    
    For Each cell In rng
        If Sheets("SIMILARIDADE").Cells(cell.row, "O").Value <> "" Then
            Sheets("TABELA GERAL ATUALIZAÇÃO").Cells(j, "C").Value = Sheets("SIMILARIDADE").Cells(cell.row, "O").Value
            Sheets("TABELA GERAL ATUALIZAÇÃO").Cells(j, "D").Value = Sheets("SIMILARIDADE").Cells(1, "O").Value
            j = j + 1
        Else
        Exit For
        End If
    Next cell
    
    i = 1
    
    For Each col In cols
        Set Intervalo = Sheets("SIMILARIDADE VERIFICADA").Range(col & "1:" & col & Sheets("SIMILARIDADE VERIFICADA").Cells.SpecialCells(xlCellTypeLastCell).row).SpecialCells(xlCellTypeVisible)
        
        Intervalo.Copy
        Sheets("TABELA GERAL ATUALIZAÇÃO").Cells(1, i).PasteSpecial xlPasteValues
        
        i = i + 1
    Next col
    
    i = i - 2
    j = j - 1

    With Range("A:A")
        .Replace What:="Leve", Replacement:=1, LookAt:=xlWhole
        .Replace What:="Pesada", Replacement:=2, LookAt:=xlWhole
        .Replace What:="Moto", Replacement:=3, LookAt:=xlWhole
    End With
    
    Range("C:C").Insert
    
    'Adcionar Cabeçalhos
    Range("B1").Value = "CSA (GRUPO)"
    Range("C1").Value = "CNA (UNICO)"
    Range("D1").Value = "COD. PROD."
    Range("E1").Value = "MARCA"
    Range("F1").Value = "NOME PRODUTO"
    Range("G1").Value = "SIMILARES"
    Range("H1").Value = "DIMENSOES"
    Range("I1").Value = "INFORMAÇÕES COMPLEMENTARES"
    Range("J1").Value = "APLICAÇÃO"
    Range("K1").Value = "TIPO SISTEMA"
    Range("L1").Value = "COD. SISTEMA"
    Range("M1").Value = "POSIÇÃO IMAGEM"
    Range("N1").Value = "COD. BARRAS (EAN)"
    
    Range("A:N").AutoFilter
    Range("A1:N" & j).Select
    ActiveSheet.Cells.NumberFormat = "@"
    With Selection.Borders
        .LineStyle = xlContinuous
        .Weight = xlThin
    End With
    
    x1 = Application.WorksheetFunction.CountA(Range("A:A")): x2 = Application.WorksheetFunction.CountA(Range("B:B"))
    If x1 <> x2 Then

Application.ScreenUpdating = True
    MsgBox "Nem todos os produtos da coluna A vinheram com a linha específicada. Complete a informação.", vbExclamation
    
    
    Range("A1").AutoFilter Field:=1, Criteria1:="="
    Range("A1:A" & j).SpecialCells(xlCellTypeVisible).Interior.Color = 65535
    'Range("A1").Interior.Color = 65535
End If
End Sub
Sub DesmesclarColandoValores(control As IRibbonControl)
    Dim rng As Range
    Dim cell As Range
    Dim mergeArea As Range
    Dim mergeValue As Variant
    
    Set rng = ActiveSheet.UsedRange
    
    For Each cell In rng.Cells
        If cell.MergeCells Then
            Set mergeArea = cell.mergeArea
            mergeValue = cell.Value
            cell.MergeCells = False
            mergeArea.Value = mergeValue
        End If
    Next cell
End Sub
Sub ColarValoresVisiveisNoFiltro(control As IRibbonControl)
    Application.ScreenUpdating = False

    Dim selecaoInicial As Range
    Set selecaoInicial = Selection
    Dim selecaoAtual As Range
    Set selecaoAtual = Selection
    
    Dim areaAtual As Range
    For Each areaAtual In selecaoAtual.Areas
        Dim linhaAtual As Long
        Dim colunaAtual As Long
        For linhaAtual = 1 To areaAtual.Rows.count
            For colunaAtual = 1 To areaAtual.Columns.count
                If Not IsEmpty(areaAtual.Cells(linhaAtual, colunaAtual)) Then
                    areaAtual.Cells(linhaAtual, colunaAtual).Copy
                    areaAtual.Cells(linhaAtual, colunaAtual).PasteSpecial xlPasteValues
                End If
            Next colunaAtual
        Next linhaAtual
    Next areaAtual
    
    Application.CutCopyMode = False
    selecaoInicial.Select
    Application.ScreenUpdating = True
    
End Sub
Sub AcrescentarTextoEmIntervalo(control As IRibbonControl)
    Dim rng As Range
    Dim texto As String
    Dim posicao As String
    
    Set rng = Selection
    texto = InputBox("Digite o texto a ser adicionado:")
    posicao = InputBox("Digite 'D' para adicionar à direita ou 'E' para adicionar à esquerda:")
    
    For Each Celula In rng.SpecialCells(xlCellTypeVisible)
        If Celula.Value <> "" Then
            If posicao = "D" Then
                Celula.Value = Celula.Value & texto
            ElseIf posicao = "E" Then
                Celula.Value = texto & Celula.Value
            End If
        End If
    Next Celula
End Sub


