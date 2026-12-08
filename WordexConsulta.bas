Attribute VB_Name = "WordexConsulta"
Option Explicit

' =====================================================================
' WORDEX - Totais e gráficos calculados em memória (sem abas Totais*)
'
'   nomeAbaOrigem        - aba com os registros (ex.: "Produtos")
'   colunasAgrupadoras   - colunas de agrupamento separadas por vírgula;
'                          vazio = total geral (uma linha)
'   colunasTotalizadoras - colunas numéricas a totalizar (ex.: "Preço, Quantidade")
'   valoresCalcular      - operações (ex.: "Sum" ou "Count, Sum, Min, Max, Avg")
'   criterios (ParamArray) - pares opcionais NomeDaColuna, Valor
'
' Exemplos:
'   =ObterTotais("Produtos"; "ClienteId"; "Preço, Quantidade"; "Sum"; "ClienteId"; A2)
'   =ObterTotais("Produtos"; ""; "Preço, Quantidade"; "Count, Sum, Min, Max, Avg")
'   =ObterGrafico("Produtos"; "CategoriaId"; "Preço"; "Sum")
' =====================================================================

Private Const CONSULTA_FORMATO_COUNT As String = "###,###,###,##0"

Public Function ObterGrafico( _
    ByVal nomeAbaOrigem As String, _
    ByVal colunasAgrupadoras As String, _
    ByVal colunasTotalizadoras As String, _
    ByVal valoresCalcular As String, _
    ParamArray criterios() As Variant _
) As String

    Dim arrCriterios As Variant

    On Error GoTo Erro

    arrCriterios = CVar(criterios)

    ObterGrafico = Consulta_GerarJson( _
        nomeAbaOrigem, _
        colunasAgrupadoras, _
        colunasTotalizadoras, _
        valoresCalcular, _
        True, _
        arrCriterios, _
        True _
    )
    Exit Function

Erro:
    ObterGrafico = "[{""Erro"": " & JsonString(Err.Description) & "}]"
End Function

Public Function ObterTotais( _
    ByVal nomeAbaOrigem As String, _
    ByVal colunasAgrupadoras As String, _
    ByVal colunasTotalizadoras As String, _
    ByVal valoresCalcular As String, _
    ParamArray criterios() As Variant _
) As String

    Dim arrCriterios As Variant

    On Error GoTo Erro

    arrCriterios = CVar(criterios)

    ObterTotais = Consulta_RegistroParaArray(Consulta_GerarJson( _
        nomeAbaOrigem, _
        colunasAgrupadoras, _
        colunasTotalizadoras, _
        valoresCalcular, _
        False, _
        arrCriterios, _
        True _
    ))
    Exit Function

Erro:
    ObterTotais = "[{""Erro"": " & JsonString(Err.Description) & "}]"
End Function

Private Function Consulta_GerarJson( _
    ByVal nomeAbaOrigem As String, _
    ByVal colunasAgrupadoras As String, _
    ByVal colunasTotalizadoras As String, _
    ByVal valoresCalcular As String, _
    ByVal gerarParaGrafico As Boolean, _
    ByVal criterios As Variant, _
    ByVal retornarArray As Boolean _
) As String

    Dim origem As Worksheet
    Dim arrAgrupadoras As Variant
    Dim arrTotalizadoras As Variant
    Dim arrCalcular As Variant
    Dim grupos As Object
    Dim valoresGrupos As Object

    Set origem = ThisWorkbook.Worksheets(nomeAbaOrigem)

    arrAgrupadoras = Consulta_QuebrarLista(colunasAgrupadoras)
    arrTotalizadoras = Consulta_QuebrarLista(colunasTotalizadoras)
    arrCalcular = Consulta_QuebrarLista(valoresCalcular)

    criterios = Consulta_NormalizarCriterios(criterios)
    ValidarCriterios criterios

    Set grupos = CreateObject("Scripting.Dictionary")
    Set valoresGrupos = CreateObject("Scripting.Dictionary")

    Consulta_CalcularGrupos origem, arrAgrupadoras, arrTotalizadoras, criterios, grupos, valoresGrupos

    Consulta_GerarJson = Consulta_GruposParaJson( _
        origem, _
        grupos, _
        valoresGrupos, _
        arrAgrupadoras, _
        arrTotalizadoras, _
        arrCalcular, _
        gerarParaGrafico, _
        criterios, _
        retornarArray _
    )
End Function

Private Sub Consulta_CalcularGrupos( _
    ByRef origem As Worksheet, _
    ByVal colunasAgrupadoras As Variant, _
    ByVal colunasTotalizadoras As Variant, _
    ByVal criterios As Variant, _
    ByRef grupos As Object, _
    ByRef valoresGrupos As Object _
)
    Dim linha As Long
    Dim chave As String
    Dim stats As Object

    linha = K_DETAILS_ROW

    Do While origem.Cells(linha, K_REQUIRED_COL).Text <> vbNullString
        If Consulta_RegistroAtendeCriterios(origem, linha, criterios, True) Then
            chave = Consulta_ObterChaveGrupo(origem, linha, colunasAgrupadoras)

            If Not grupos.Exists(chave) Then
                Set stats = CreateObject("Scripting.Dictionary")
                grupos.Add chave, stats
                valoresGrupos.Add chave, Consulta_ObterValoresGrupo(origem, linha, colunasAgrupadoras)
            Else
                Set stats = grupos(chave)
            End If

            Consulta_AcumularLinha origem, linha, colunasTotalizadoras, stats
        End If

        linha = linha + 1
    Loop
End Sub

Private Function Consulta_GruposParaJson( _
    ByRef origem As Worksheet, _
    ByRef grupos As Object, _
    ByRef valoresGrupos As Object, _
    ByVal colunasAgrupadoras As Variant, _
    ByVal colunasTotalizadoras As Variant, _
    ByVal valoresCalcular As Variant, _
    ByVal gerarParaGrafico As Boolean, _
    ByVal criterios As Variant, _
    ByVal retornarArray As Boolean _
) As String

    Dim json As String
    Dim virgula As String
    Dim chave As Variant
    Dim stats As Object
    Dim valores As Variant
    Dim objJson As String

    If Consulta_ArrayVazio(colunasTotalizadoras) Then
        Err.Raise vbObjectError + 5100, "ObterTotais", _
            "Selecione pelo menos uma coluna para totalizar."
    End If

    If Consulta_ArrayVazio(valoresCalcular) Then
        Err.Raise vbObjectError + 5101, "ObterTotais", _
            "Selecione pelo menos um valor para calcular: Sum, Min, Max, Avg ou Count."
    End If

    Consulta_ValidarValoresCalcular valoresCalcular

    json = vbNullString
    virgula = vbNullString

    For Each chave In grupos.Keys
        Set stats = grupos(chave)
        valores = valoresGrupos(chave)

        If Consulta_GrupoAtendeCriterios( _
            origem, colunasAgrupadoras, valores, colunasTotalizadoras, valoresCalcular, stats, gerarParaGrafico, criterios _
        ) Then
            objJson = Consulta_GrupoParaJsonObject( _
                origem, colunasAgrupadoras, valores, colunasTotalizadoras, valoresCalcular, stats, gerarParaGrafico _
            )

            If Not retornarArray Then
                Consulta_GruposParaJson = objJson
                Exit Function
            End If

            json = json & virgula & objJson
            virgula = ","
        End If
    Next chave

    If retornarArray Then
        Consulta_GruposParaJson = "[" & json & "]"
    Else
        Consulta_GruposParaJson = "{}"
    End If
End Function

Private Function Consulta_GrupoParaJsonObject( _
    ByRef origem As Worksheet, _
    ByVal colunasAgrupadoras As Variant, _
    ByVal valoresGrupo As Variant, _
    ByVal colunasTotalizadoras As Variant, _
    ByVal valoresCalcular As Variant, _
    ByRef stats As Object, _
    ByVal gerarParaGrafico As Boolean _
) As String

    Dim json As String
    Dim virgula As String
    Dim i As Long
    Dim j As Long
    Dim campo As String
    Dim kind As String
    Dim tipoTotal As String
    Dim nomeTotal As String
    Dim valorTotal As Variant

    json = "{"
    virgula = vbNullString

    If Not Consulta_ArrayVazio(colunasAgrupadoras) Then
        For i = LBound(colunasAgrupadoras) To UBound(colunasAgrupadoras)
            campo = CStr(colunasAgrupadoras(i))

            json = json & virgula & JsonString(campo) & ": "
            json = json & Wordex_JsonCampoValor(origem, campo, valoresGrupo(i))

            virgula = ","
        Next i
    End If

    For i = LBound(colunasTotalizadoras) To UBound(colunasTotalizadoras)
        campo = CStr(colunasTotalizadoras(i))
        kind = Wordex_ObterKindColuna(origem, campo)

        For j = LBound(valoresCalcular) To UBound(valoresCalcular)
            tipoTotal = Consulta_NormalizarTipoTotal(CStr(valoresCalcular(j)))
            If Not Consulta_TipoTotalAplicavel(kind, tipoTotal) Then GoTo ProximoTipoTotal

            nomeTotal = campo & tipoTotal
            valorTotal = Consulta_CalcularValorTotal(stats, campo, tipoTotal)

            json = json & virgula & JsonString(nomeTotal) & ": "
            json = json & Consulta_JsonTotalFormatado(origem, campo, tipoTotal, valorTotal)
            virgula = ","
ProximoTipoTotal:
        Next j

        If gerarParaGrafico Then
            json = json & virgula & JsonString(campo & "Label") & ": "
            json = json & Wordex_JsonCampoValor(origem, campo & "Label", campo)
            virgula = ","
        End If
    Next i

    json = json & "}"
    Consulta_GrupoParaJsonObject = json
End Function

Private Function Consulta_RegistroParaArray(ByVal conteudo As String) As String
    conteudo = Trim$(conteudo)

    If conteudo = vbNullString Or conteudo = "{}" Then
        Consulta_RegistroParaArray = "[]"
    ElseIf Left$(conteudo, 1) = "[" Then
        Consulta_RegistroParaArray = conteudo
    Else
        Consulta_RegistroParaArray = "[" & conteudo & "]"
    End If
End Function

Private Function Consulta_GrupoAtendeCriterios( _
    ByRef origem As Worksheet, _
    ByVal colunasAgrupadoras As Variant, _
    ByVal valoresGrupo As Variant, _
    ByVal colunasTotalizadoras As Variant, _
    ByVal valoresCalcular As Variant, _
    ByRef stats As Object, _
    ByVal gerarParaGrafico As Boolean, _
    ByVal criterios As Variant _
) As Boolean

    Dim i As Long
    Dim qtd As Long
    Dim nomeCampo As String
    Dim valorEsperado As Variant
    Dim valorAtual As Variant
    Dim colunaEncontrada As Boolean

    qtd = QuantidadeCriterios(criterios)

    If qtd = 0 Then
        Consulta_GrupoAtendeCriterios = True
        Exit Function
    End If

    For i = LBound(criterios) To UBound(criterios) Step 2
        nomeCampo = CStr(criterios(i))
        valorEsperado = criterios(i + 1)
        valorAtual = Consulta_ObterValorCampoGrupo( _
            origem, colunasAgrupadoras, valoresGrupo, colunasTotalizadoras, valoresCalcular, stats, gerarParaGrafico, nomeCampo, colunaEncontrada _
        )

        If colunaEncontrada Then
            If Consulta_ValoresDiferentes(valorAtual, valorEsperado) Then
                Consulta_GrupoAtendeCriterios = False
                Exit Function
            End If
        End If
    Next i

    Consulta_GrupoAtendeCriterios = True
End Function

Private Function Consulta_ObterValorCampoGrupo( _
    ByRef origem As Worksheet, _
    ByVal colunasAgrupadoras As Variant, _
    ByVal valoresGrupo As Variant, _
    ByVal colunasTotalizadoras As Variant, _
    ByVal valoresCalcular As Variant, _
    ByRef stats As Object, _
    ByVal gerarParaGrafico As Boolean, _
    ByVal nomeCampo As String, _
    ByRef colunaEncontrada As Boolean _
) As Variant

    Dim i As Long
    Dim j As Long
    Dim campo As String
    Dim tipoTotal As String
    Dim nomeTotal As String
    colunaEncontrada = False

    If Not Consulta_ArrayVazio(colunasAgrupadoras) Then
        For i = LBound(colunasAgrupadoras) To UBound(colunasAgrupadoras)
            If CStr(colunasAgrupadoras(i)) = nomeCampo Then
                Consulta_ObterValorCampoGrupo = valoresGrupo(i)
                colunaEncontrada = True
                Exit Function
            End If
        Next i
    End If

    For i = LBound(colunasTotalizadoras) To UBound(colunasTotalizadoras)
        campo = CStr(colunasTotalizadoras(i))

        For j = LBound(valoresCalcular) To UBound(valoresCalcular)
            tipoTotal = Consulta_NormalizarTipoTotal(CStr(valoresCalcular(j)))
            nomeTotal = campo & tipoTotal

            If nomeCampo = nomeTotal Then
                Consulta_ObterValorCampoGrupo = Consulta_CalcularValorTotal(stats, campo, tipoTotal)
                colunaEncontrada = True
                Exit Function
            End If
        Next j

        If gerarParaGrafico Then
            If nomeCampo = campo & "Label" Then
                Consulta_ObterValorCampoGrupo = campo
                colunaEncontrada = True
                Exit Function
            End If
        End If
    Next i
End Function
Private Function Consulta_ObterFormatoTotal( _
    ByRef origem As Worksheet, _
    ByVal colunaOrigem As Long, _
    ByVal tipoTotal As String _
) As String

    Select Case tipoTotal
        Case "Count"
            Consulta_ObterFormatoTotal = CONSULTA_FORMATO_COUNT

        Case Else
            Consulta_ObterFormatoTotal = CStr(origem.Cells(K_DETAILS_ROW, colunaOrigem).NumberFormatLocal)
    End Select
End Function
Private Function Consulta_FormatoVbaDaCelula(ByRef origem As Worksheet, ByVal colunaOrigem As Long) As String
    Dim formato As String
    Dim i As Long
    Dim ch As String
    Dim emTexto As Boolean
    Dim saida As String

    formato = CStr(origem.Cells(K_DETAILS_ROW, colunaOrigem).NumberFormatLocal)
    saida = vbNullString
    emTexto = False

    For i = 1 To Len(formato)
        ch = Mid$(formato, i, 1)

        If ch = """" Then
            emTexto = Not emTexto
            saida = saida & ch
        ElseIf emTexto Then
            saida = saida & ch
        ElseIf ch = "." Then
            saida = saida & ","
        ElseIf ch = "," Then
            saida = saida & "."
        Else
            saida = saida & ch
        End If
    Next i

    Consulta_FormatoVbaDaCelula = saida
End Function

Private Function Consulta_ValorComoTexto( _
    ByRef origem As Worksheet, _
    ByVal colunaOrigem As Long, _
    ByVal valor As Variant _
) As String

    Dim formato As String

    If IsEmpty(valor) Or IsNull(valor) Then
        Consulta_ValorComoTexto = vbNullString
        Exit Function
    End If

    If VarType(valor) = vbString And Trim$(CStr(valor)) = vbNullString Then
        Consulta_ValorComoTexto = vbNullString
        Exit Function
    End If

    formato = Consulta_FormatoVbaDaCelula(origem, colunaOrigem)

    If formato = vbNullString Or LCase$(formato) = "general" Or LCase$(formato) = "geral" Then
        Consulta_ValorComoTexto = CStr(valor)
        Exit Function
    End If

    On Error GoTo SemFormato

    If IsNumeric(valor) Then
        Consulta_ValorComoTexto = Format$(CDbl(valor), formato)
    Else
        Consulta_ValorComoTexto = Format$(valor, formato)
    End If

    Exit Function

SemFormato:
    Consulta_ValorComoTexto = CStr(valor)
End Function
Private Function Consulta_JsonTotalFormatado( _
    ByRef origem As Worksheet, _
    ByVal campo As String, _
    ByVal tipoTotal As String, _
    ByVal valorTotal As Variant _
) As String

    Dim coluna As Long
    Dim texto As String
    Dim kind As String
    Dim alignment As String

    kind = Wordex_ObterKindColuna(origem, campo)
    alignment = "right"
    If tipoTotal = "Count" Then kind = "number"
    If Not Wordex_KindNumerico(kind) Then kind = "string"

    If IsEmpty(valorTotal) Or IsNull(valorTotal) Then
        Consulta_JsonTotalFormatado = "{""Kind"": " & JsonString("number") & ", ""Alignment"": " & _
            JsonString(alignment) & ", ""Value"": null}"
        Exit Function
    End If

    If VarType(valorTotal) = vbString And Trim$(CStr(valorTotal)) = vbNullString Then
        Consulta_JsonTotalFormatado = "{""Kind"": " & JsonString("number") & ", ""Alignment"": " & _
            JsonString(alignment) & ", ""Value"": null}"
        Exit Function
    End If

    If Wordex_KindNumerico(kind) Then
        texto = Wordex_FormatarNumero(valorTotal, kind)
    ElseIf VarType(valorTotal) = vbString Then
        texto = CStr(valorTotal)
    Else
        coluna = ObterNumeroColuna(origem, campo)
        texto = Consulta_ValorComoTexto(origem, coluna, valorTotal)
    End If

    Consulta_JsonTotalFormatado = "{""Kind"": " & JsonString("number") & ", ""Alignment"": " & _
            JsonString(alignment) & ", ""Value"": " & JsonString(texto) & "}"
End Function

Private Function Consulta_KindPermiteSomaMedia(ByVal kind As String) As Boolean
    kind = LCase$(Trim$(kind))
    Consulta_KindPermiteSomaMedia = Wordex_KindNumerico(kind) Or kind = "date" Or kind = "datetime"
End Function

Private Function Consulta_TipoTotalAplicavel(ByVal kind As String, ByVal tipoTotal As String) As Boolean
    ' string (e afins): Count / Min / Max. Sum e Avg so para number/date/datetime.
    If tipoTotal = "Sum" Or tipoTotal = "Avg" Then
        Consulta_TipoTotalAplicavel = Consulta_KindPermiteSomaMedia(kind)
    Else
        Consulta_TipoTotalAplicavel = True
    End If
End Function

Private Sub Consulta_AcumularLinha( _
    ByRef plan As Worksheet, _
    ByVal linha As Long, _
    ByVal colunasTotalizadoras As Variant, _
    ByRef stats As Object _
)
    Dim i As Long
    Dim campo As String
    Dim coluna As Long
    Dim cell As Range
    Dim valor As Variant
    Dim numero As Double
    Dim texto As String
    Dim kind As String
    Dim countKey As String
    Dim sumKey As String
    Dim minKey As String
    Dim maxKey As String

    For i = LBound(colunasTotalizadoras) To UBound(colunasTotalizadoras)
        campo = CStr(colunasTotalizadoras(i))
        coluna = ObterNumeroColuna(plan, campo)
        Set cell = plan.Cells(linha, coluna)

        valor = cell.Value2
        texto = Trim$(cell.Text)
        kind = Wordex_ObterKindColuna(plan, campo)

        countKey = campo & "Count"
        sumKey = campo & "Sum"
        minKey = campo & "Min"
        maxKey = campo & "Max"

        If Consulta_KindPermiteSomaMedia(kind) Then
            If Not IsEmpty(valor) _
               And texto <> vbNullString _
               And IsNumeric(valor) Then

                numero = CDbl(valor)

                If Not stats.Exists(countKey) Then
                    stats.Add countKey, 0&
                    stats.Add sumKey, 0#
                    stats.Add minKey, numero
                    stats.Add maxKey, numero
                End If

                stats(countKey) = CLng(stats(countKey)) + 1
                stats(sumKey) = CDbl(stats(sumKey)) + numero

                If numero < CDbl(stats(minKey)) Then stats(minKey) = numero
                If numero > CDbl(stats(maxKey)) Then stats(maxKey) = numero
            End If
        Else
            ' Kind string (etc.): Count / Min / Max pelo texto exibido.
            If texto <> vbNullString Then
                If Not stats.Exists(countKey) Then
                    stats.Add countKey, 0&
                    stats.Add minKey, texto
                    stats.Add maxKey, texto
                End If

                stats(countKey) = CLng(stats(countKey)) + 1

                If StrComp(texto, CStr(stats(minKey)), vbTextCompare) < 0 Then stats(minKey) = texto
                If StrComp(texto, CStr(stats(maxKey)), vbTextCompare) > 0 Then stats(maxKey) = texto
            End If
        End If
    Next i
End Sub

Private Sub Consulta_ValidarValoresCalcular(ByVal valoresCalcular As Variant)
    Dim i As Long

    For i = LBound(valoresCalcular) To UBound(valoresCalcular)
        Consulta_NormalizarTipoTotal CStr(valoresCalcular(i))
    Next i
End Sub

Private Function Consulta_NormalizarTipoTotal(ByVal tipoTotal As String) As String
    Select Case LCase$(Trim$(tipoTotal))
        Case "sum"
            Consulta_NormalizarTipoTotal = "Sum"
        Case "min"
            Consulta_NormalizarTipoTotal = "Min"
        Case "max"
            Consulta_NormalizarTipoTotal = "Max"
        Case "avg"
            Consulta_NormalizarTipoTotal = "Avg"
        Case "count"
            Consulta_NormalizarTipoTotal = "Count"
        Case Else
            Err.Raise vbObjectError + 5102, "ObterTotais", _
                "Valor a calcular inválido: '" & tipoTotal & "'. Use Sum, Min, Max, Avg ou Count."
    End Select
End Function

Private Function Consulta_CalcularValorTotal( _
    ByRef stats As Object, _
    ByVal campo As String, _
    ByVal tipoTotal As String _
) As Variant

    Dim countValue As Long
    Dim sumValue As Double

    Select Case tipoTotal
        Case "Count"
            Consulta_CalcularValorTotal = Consulta_ValorLong(stats, campo & "Count")

        Case "Sum"
            Consulta_CalcularValorTotal = Consulta_ValorDouble(stats, campo & "Sum")

        Case "Min"
            Consulta_CalcularValorTotal = Consulta_ValorOuVazio(stats, campo & "Min")

        Case "Max"
            Consulta_CalcularValorTotal = Consulta_ValorOuVazio(stats, campo & "Max")

        Case "Avg"
            countValue = Consulta_ValorLong(stats, campo & "Count")
            sumValue = Consulta_ValorDouble(stats, campo & "Sum")

            If countValue > 0 Then
                Consulta_CalcularValorTotal = sumValue / countValue
            Else
                Consulta_CalcularValorTotal = vbNullString
            End If
    End Select
End Function

Private Function Consulta_ValoresDiferentes(ByVal atual As Variant, ByVal esperado As Variant) As Boolean
    If IsNull(atual) Or IsNull(esperado) Then
        Consulta_ValoresDiferentes = (IsNull(atual) <> IsNull(esperado))
        Exit Function
    End If

    Consulta_ValoresDiferentes = (atual <> esperado)
End Function
Private Function Consulta_ObterChaveGrupo( _
    ByRef plan As Worksheet, _
    ByVal linha As Long, _
    ByVal colunasAgrupadoras As Variant _
) As String

    Dim i As Long
    Dim chave As String
    Dim coluna As Long
    Dim valor As Variant

    If Consulta_ArrayVazio(colunasAgrupadoras) Then
        Consulta_ObterChaveGrupo = "#TOTAL_GERAL#"
        Exit Function
    End If

    chave = vbNullString

    For i = LBound(colunasAgrupadoras) To UBound(colunasAgrupadoras)
        coluna = ObterNumeroColuna(plan, CStr(colunasAgrupadoras(i)))
        valor = Wordex_ValorCelulaResolvido(plan.Cells(linha, coluna))
        chave = chave & ChrW(30) & Consulta_TextoChaveGrupo(valor)
    Next i

    Consulta_ObterChaveGrupo = chave
End Function

Private Function Consulta_TextoChaveGrupo(ByVal valor As Variant) As String
    If IsError(valor) Then
        Consulta_TextoChaveGrupo = "#ERRO#"
    ElseIf IsEmpty(valor) Or IsNull(valor) Then
        Consulta_TextoChaveGrupo = vbNullString
    Else
        Consulta_TextoChaveGrupo = CStr(valor)
    End If
End Function
Private Function Consulta_ObterValoresGrupo( _
    ByRef plan As Worksheet, _
    ByVal linha As Long, _
    ByVal colunasAgrupadoras As Variant _
) As Variant

    Dim valores() As Variant
    Dim i As Long
    Dim coluna As Long

    If Consulta_ArrayVazio(colunasAgrupadoras) Then
        Consulta_ObterValoresGrupo = Array()
        Exit Function
    End If

    ReDim valores(LBound(colunasAgrupadoras) To UBound(colunasAgrupadoras))

    For i = LBound(colunasAgrupadoras) To UBound(colunasAgrupadoras)
        coluna = ObterNumeroColuna(plan, CStr(colunasAgrupadoras(i)))
        valores(i) = Wordex_ValorCelulaResolvido(plan.Cells(linha, coluna))
    Next i

    Consulta_ObterValoresGrupo = valores
End Function

Private Function Consulta_FormatoAvg(ByVal formatoOriginal As String) As String
    Dim secoes() As String
    Dim i As Long

    formatoOriginal = Trim$(formatoOriginal)

    If formatoOriginal = vbNullString Or LCase$(formatoOriginal) = "general" Then
        Consulta_FormatoAvg = "0.0"
        Exit Function
    End If

    secoes = Split(formatoOriginal, ";")

    For i = LBound(secoes) To UBound(secoes)
        secoes(i) = Consulta_FormatoAvgSecao(secoes(i))
    Next i

    Consulta_FormatoAvg = Join(secoes, ";")
End Function

Private Function Consulta_FormatoAvgSecao(ByVal secao As String) As String
    Dim i As Long
    Dim ultimoPlaceholder As Long
    Dim posDecimal As Long
    Dim ch As String

    ultimoPlaceholder = 0

    For i = Len(secao) To 1 Step -1
        ch = Mid$(secao, i, 1)

        If ch = "0" Or ch = "#" Or ch = "?" Then
            ultimoPlaceholder = i
            Exit For
        End If
    Next i

    If ultimoPlaceholder = 0 Then
        Consulta_FormatoAvgSecao = secao
        Exit Function
    End If

    posDecimal = 0

    For i = ultimoPlaceholder To 1 Step -1
        ch = Mid$(secao, i, 1)

        If ch = "." Then
            posDecimal = i
            Exit For
        End If
    Next i

    If posDecimal > 0 Then
        Consulta_FormatoAvgSecao = secao
    Else
        Consulta_FormatoAvgSecao = _
            Left$(secao, ultimoPlaceholder) & ".0" & Mid$(secao, ultimoPlaceholder + 1)
    End If
End Function

Private Function Consulta_ArrayVazio(ByVal arr As Variant) As Boolean
    On Error GoTo Vazio

    Consulta_ArrayVazio = (UBound(arr) < LBound(arr))
    Exit Function

Vazio:
    Consulta_ArrayVazio = True
End Function

Private Function Consulta_ValorLong(ByRef dic As Object, ByVal chave As String) As Long
    If dic.Exists(chave) Then
        Consulta_ValorLong = CLng(dic(chave))
    Else
        Consulta_ValorLong = 0
    End If
End Function

Private Function Consulta_ValorDouble(ByRef dic As Object, ByVal chave As String) As Double
    If dic.Exists(chave) Then
        Consulta_ValorDouble = CDbl(dic(chave))
    Else
        Consulta_ValorDouble = 0#
    End If
End Function

Private Function Consulta_ValorOuVazio(ByRef dic As Object, ByVal chave As String) As Variant
    If dic.Exists(chave) Then
        Consulta_ValorOuVazio = dic(chave)
    Else
        Consulta_ValorOuVazio = vbNullString
    End If
End Function

Private Function Consulta_QuebrarLista(ByVal texto As Variant) As Variant
    Dim bruto As Variant
    Dim itens() As String
    Dim i As Long
    Dim qtd As Long
    Dim item As String
    Dim textoLimpo As String

    If IsMissing(texto) Or IsEmpty(texto) Or IsNull(texto) Then
        Consulta_QuebrarLista = Array()
        Exit Function
    End If

    textoLimpo = Trim$(CStr(texto))

    If textoLimpo = vbNullString Then
        Consulta_QuebrarLista = Array()
        Exit Function
    End If

    bruto = Split(textoLimpo, ",")
    ReDim itens(0 To UBound(bruto))

    For i = LBound(bruto) To UBound(bruto)
        item = Trim$(CStr(bruto(i)))

        If item <> vbNullString Then
            itens(qtd) = item
            qtd = qtd + 1
        End If
    Next i

    If qtd = 0 Then
        Consulta_QuebrarLista = Array()
    Else
        ReDim Preserve itens(0 To qtd - 1)
        Consulta_QuebrarLista = itens
    End If
End Function

Private Function Consulta_NormalizarCriterios(ByVal criterios As Variant) As Variant
    On Error GoTo Vazio

    If Not IsArray(criterios) Then GoTo Vazio

    If (UBound(criterios) - LBound(criterios) + 1) = 1 Then
        If IsArray(criterios(LBound(criterios))) Then
            Consulta_NormalizarCriterios = Consulta_NormalizarCriterios(criterios(LBound(criterios)))
            Exit Function
        End If

        If IsMissing(criterios(LBound(criterios))) _
           Or IsEmpty(criterios(LBound(criterios))) Then
            GoTo Vazio
        End If
    End If

    If UBound(criterios) >= LBound(criterios) Then
        Consulta_NormalizarCriterios = criterios
        Exit Function
    End If

Vazio:
    Consulta_NormalizarCriterios = Array()
End Function

Private Function Consulta_RegistroAtendeCriterios( _
    ByRef plan As Worksheet, _
    ByVal numeroLinha As Long, _
    ByVal criterios As Variant, _
    Optional ByVal ignorarColunaAusente As Boolean = False _
) As Boolean

    Dim i As Long
    Dim qtd As Long
    Dim nomeCampo As String
    Dim valorEsperado As Variant
    Dim valorAtual As Variant
    Dim numeroColuna As Long

    qtd = QuantidadeCriterios(criterios)

    If qtd = 0 Then
        Consulta_RegistroAtendeCriterios = True
        Exit Function
    End If

    For i = LBound(criterios) To UBound(criterios) Step 2
        nomeCampo = CStr(criterios(i))
        valorEsperado = criterios(i + 1)

        If ignorarColunaAusente Then
            numeroColuna = Consulta_TentarObterNumeroColuna(plan, nomeCampo)

            If numeroColuna = 0 Then GoTo ProximoPar

            valorAtual = plan.Cells(numeroLinha, numeroColuna).Value2
        Else
            valorAtual = ObterValorColuna(plan, numeroLinha, nomeCampo)
        End If

        If Consulta_ValoresDiferentes(valorAtual, valorEsperado) Then
            Consulta_RegistroAtendeCriterios = False
            Exit Function
        End If

ProximoPar:
    Next i

    Consulta_RegistroAtendeCriterios = True
End Function

Private Function Consulta_TentarObterNumeroColuna( _
    ByRef plan As Worksheet, _
    ByVal tituloColuna As String _
) As Long

    Dim coluna As Long

    coluna = 1

    Do While plan.Cells(K_HEADERS_ROW, coluna).Text <> vbNullString
        If plan.Cells(K_HEADERS_ROW, coluna).Text = tituloColuna Then
            Consulta_TentarObterNumeroColuna = coluna
            Exit Function
        End If

        coluna = coluna + 1
    Loop
End Function



