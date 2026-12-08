Attribute VB_Name = "Wordex"
Option Explicit

' Wordex ponte: importar Wordex.bas + WordexConsulta.bas no wordex.xlsm.
' Layout de cada aba de dados:
'   Linha 1 (K_HEADERS_ROW) = nomes dos campos
'   Linha 2 (K_TYPES_ROW)   = tipos: string, number, date, datetime, boolean,
'                               details, object, totals, graph, image, ...
'   Linha 3+ (K_DETAILS_ROW) = registros

Public Const K_HEADERS_ROW As Long = 1
Public Const K_TYPES_ROW As Long = 2
Public Const K_DETAILS_ROW As Long = 3
Public Const K_REQUIRED_COL As Long = 1

Public Sub GerarJson()
    Dim json As String
    json = ObterRegistros("ROOT")
    SalvarJsonEmDisco json
End Sub

Public Sub LerImagem()
    Dim dlg As FileDialog
    Dim caminho As String

    Set dlg = Application.FileDialog(msoFileDialogFilePicker)

    With dlg
        .Title = "Selecionar imagem"
        .AllowMultiSelect = False
        .Filters.Clear
        .Filters.Add "Imagens", "*.png;*.jpg;*.jpeg;*.gif;*.webp;*.bmp;*.tif;*.tiff"
        .Filters.Add "Todos os arquivos", "*.*"

        If .Show <> -1 Then Exit Sub

        caminho = .SelectedItems(1)
    End With

    ActiveCell.Value = caminho

    MsgBox "Caminho da imagem colocado na célula ativa:" & vbCrLf & caminho, vbInformation, "Wordex"
End Sub

Private Sub SalvarJsonEmDisco(ByVal json As String)
    Dim caminhoJson As Variant
    Dim nomePadrao As String
    Dim caminhoInicial As String

    nomePadrao = NomeArquivoSemExtensao(ThisWorkbook.Name) & ".json"

    If ThisWorkbook.Path <> vbNullString Then
        caminhoInicial = ThisWorkbook.Path & Application.PathSeparator & nomePadrao
    Else
        caminhoInicial = nomePadrao
    End If

    caminhoJson = Application.GetSaveAsFilename( _
        InitialFileName:=caminhoInicial, _
        FileFilter:="JSON (*.json), *.json", _
        Title:="Salvar JSON")

    If caminhoJson = False Then Exit Sub

    caminhoJson = Wordex_CaminhoComExtensaoJson(CStr(caminhoJson))

    On Error GoTo Erro
    SalvarTextoUtf8 CStr(caminhoJson), json

    MsgBox "JSON salvo em:" & vbCrLf & caminhoJson, vbInformation, "Wordex"
    Exit Sub

Erro:
    MsgBox "Não foi possível salvar o JSON:" & vbCrLf & Err.Description, vbCritical, "Wordex"
End Sub

Private Function NomeArquivoSemExtensao(ByVal nomeArquivo As String) As String
    Dim pos As Long
    
    pos = InStrRev(nomeArquivo, ".")
    
    If pos > 0 Then
        NomeArquivoSemExtensao = Left$(nomeArquivo, pos - 1)
    Else
        NomeArquivoSemExtensao = nomeArquivo
    End If
End Function

Private Function Wordex_CaminhoComExtensaoJson(ByVal caminhoCompleto As String) As String
    Dim pasta As String
    Dim nomeArquivo As String
    Dim pos As Long

    pos = InStrRev(caminhoCompleto, Application.PathSeparator)

    If pos > 0 Then
        pasta = Left$(caminhoCompleto, pos)
        nomeArquivo = Mid$(caminhoCompleto, pos + 1)
    Else
        pasta = vbNullString
        nomeArquivo = caminhoCompleto
    End If

    Wordex_CaminhoComExtensaoJson = pasta & NomeArquivoSemExtensao(nomeArquivo) & ".json"
End Function

Private Sub SalvarTextoUtf8(ByVal caminhoArquivo As String, ByVal texto As String)
    Dim stream As New ADODB.stream
    
    With stream
        .Type = 2
        .Charset = "utf-8"
        .Open
        .WriteText texto
        .SaveToFile caminhoArquivo, 2
        .Close
    End With
End Sub

Public Function ObterValor(ByVal nomeAba As String, ByVal nomeColuna As String, ParamArray criterios() As Variant) As Variant
    On Error GoTo Erro

    Dim plan As Worksheet
    Dim numeroLinha As Long
    Dim arrCriterios As Variant

    Set plan = Application.Worksheets(nomeAba)

    arrCriterios = CVar(criterios)
    numeroLinha = ObterNumeroLinha(plan, K_DETAILS_ROW, arrCriterios)

    If numeroLinha <= 0 Then
        ObterValor = vbNullString
        Exit Function
    End If

    ObterValor = ObterValorColuna(plan, numeroLinha, nomeColuna)
    Exit Function

Erro:
    ObterValor = CVErr(xlErrValue)
End Function

Public Function ObterRegistros(ByVal nomeAba As String, ParamArray criterios() As Variant) As String
    On Error GoTo Erro

    Dim plan As Worksheet
    Dim numeroLinha As Long
    Dim json As String
    Dim virgula As String
    Dim arrCriterios As Variant
    Dim daCelula As Boolean

    daCelula = False
    On Error Resume Next
    daCelula = (TypeName(Application.Caller) = "Range")
    On Error GoTo Erro

    Set plan = Application.Worksheets(nomeAba)

    arrCriterios = CVar(criterios)
    ValidarCriterios arrCriterios

    json = "["
    virgula = vbNullString
    numeroLinha = K_DETAILS_ROW

    Do While plan.Cells(numeroLinha, K_REQUIRED_COL).Text <> vbNullString
        If RegistroAtendeCriterios(plan, numeroLinha, arrCriterios) Then
            json = json & virgula & ObterRegistroJSON(plan, numeroLinha)
            virgula = ","
        End If

        numeroLinha = numeroLinha + 1
    Loop

    json = json & "]"

    ' Celula Excel ~32k; acima disso vira #VALOR!. VBA/GerarJson recebe completo.
    If daCelula Then
        ObterRegistros = Left$(json, 32000)
    Else
        ObterRegistros = json
    End If
    Exit Function

Erro:
    ObterRegistros = "[{""Erro"": " & JsonString(Err.Description) & "}]"
End Function

Private Function ObterNumeroLinha(ByRef plan As Worksheet, ByVal numeroLinhaInicial As Long, ByVal criterios As Variant) As Long
    Dim numeroLinha As Long

    ValidarCriterios criterios

    numeroLinha = numeroLinhaInicial

    Do While plan.Cells(numeroLinha, K_REQUIRED_COL).Text <> vbNullString
        If RegistroAtendeCriterios(plan, numeroLinha, criterios) Then
            ObterNumeroLinha = numeroLinha
            Exit Function
        End If

        numeroLinha = numeroLinha + 1
    Loop

    ObterNumeroLinha = 0
End Function

Private Function RegistroAtendeCriterios(ByRef plan As Worksheet, ByVal numeroLinha As Long, ByVal criterios As Variant) As Boolean
    Dim i As Long
    Dim qtd As Long
    Dim nomeCampo As String
    Dim valorEsperado As Variant
    Dim valorAtual As Variant

    qtd = QuantidadeCriterios(criterios)

    If qtd = 0 Then
        RegistroAtendeCriterios = True
        Exit Function
    End If

    For i = LBound(criterios) To UBound(criterios) Step 2
        nomeCampo = CStr(criterios(i))
        valorEsperado = criterios(i + 1)
        valorAtual = ObterValorColuna(plan, numeroLinha, nomeCampo)

        If valorAtual <> valorEsperado Then
            RegistroAtendeCriterios = False
            Exit Function
        End If
    Next i

    RegistroAtendeCriterios = True
End Function

Private Function Wordex_ValorDaFormulaColecao(ByVal celula As Range) As String
    Dim formula As String
    Dim nome As String
    Dim argumentos As Collection
    Dim valores As Collection
    Dim argumento As Variant
    Dim avaliado As Variant
    Dim executado As String

    Wordex_ValorDaFormulaColecao = vbNullString

    If celula Is Nothing Then Exit Function
    If Not celula.HasFormula Then Exit Function

    formula = Trim$(celula.formula)

    ' Nao usar Value2 de UDF: Excel corta ~32k na celula e o JSON vem null/vazio.
    If Wordex_SepararChamada(formula, nome, argumentos) Then
        On Error Resume Next
        Set valores = New Collection
        For Each argumento In argumentos
            valores.Add Wordex_ResolverArgumento(celula, CStr(argumento))
        Next argumento
        executado = Wordex_ChamarRun(nome, valores)
        On Error GoTo 0
        If executado <> vbNullString Then
            Wordex_ValorDaFormulaColecao = executado
            Exit Function
        End If
    End If

    avaliado = celula.Value2
    If IsError(avaliado) Then Exit Function
    If IsEmpty(avaliado) Or IsNull(avaliado) Then Exit Function
    If IsArray(avaliado) Then Exit Function

    Wordex_ValorDaFormulaColecao = CStr(avaliado)
End Function

Private Function Wordex_SepararChamada( _
    ByVal formula As String, _
    ByRef nome As String, _
    ByRef argumentos As Collection _
) As Boolean

    Dim corpo As String
    Dim posAbre As Long
    Dim pos As Long
    Dim atual As String
    Dim emTexto As Boolean
    Dim caractere As String
    Dim profundidade As Long

    Set argumentos = New Collection
    formula = Trim$(formula)

    If Left$(formula, 1) <> "=" Then Exit Function

    corpo = Trim$(Mid$(formula, 2))
    If Left$(corpo, 1) = "@" Then corpo = Trim$(Mid$(corpo, 2))

    posAbre = InStr(corpo, "(")
    If posAbre < 2 Then Exit Function
    If Right$(corpo, 1) <> ")" Then Exit Function

    nome = Trim$(Left$(corpo, posAbre - 1))
    If InStr(nome, "!") > 0 Then nome = Mid$(nome, InStrRev(nome, "!") + 1)
    If Not Wordex_NomeDeFuncao(nome) Then Exit Function

    corpo = Mid$(corpo, posAbre + 1, Len(corpo) - posAbre - 1)
    atual = vbNullString
    profundidade = 0

    For pos = 1 To Len(corpo)
        caractere = Mid$(corpo, pos, 1)

        If emTexto Then
            atual = atual & caractere
            If caractere = """" Then
                If pos < Len(corpo) Then
                    If Mid$(corpo, pos + 1, 1) = """" Then
                        atual = atual & """"
                        pos = pos + 1
                    Else
                        emTexto = False
                    End If
                Else
                    emTexto = False
                End If
            End If
        ElseIf caractere = """" Then
            emTexto = True
            atual = atual & caractere
        ElseIf caractere = "(" Then
            profundidade = profundidade + 1
            atual = atual & caractere
        ElseIf caractere = ")" Then
            If profundidade = 0 Then Exit Function
            profundidade = profundidade - 1
            atual = atual & caractere
        ElseIf caractere = "," And profundidade = 0 Then
            argumentos.Add Trim$(atual)
            atual = vbNullString
        Else
            atual = atual & caractere
        End If
    Next pos

    If Trim$(atual) <> vbNullString Or argumentos.Count > 0 Then
        argumentos.Add Trim$(atual)
    End If

    Wordex_SepararChamada = (profundidade = 0 And Not emTexto)
End Function

Private Function Wordex_NomeDeFuncao(ByVal nome As String) As Boolean
    Dim pos As Long
    Dim caractere As String

    If Len(nome) = 0 Then Exit Function

    caractere = Mid$(nome, 1, 1)
    If Not (caractere Like "[A-Za-z_]") Then Exit Function

    For pos = 2 To Len(nome)
        caractere = Mid$(nome, pos, 1)
        If Not (caractere Like "[A-Za-z0-9_]") Then Exit Function
    Next pos

    Wordex_NomeDeFuncao = True
End Function

Private Function Wordex_ResolverArgumento(ByVal celula As Range, ByVal argumento As String) As Variant
    Dim texto As String
    Dim alvo As Range

    texto = Trim$(argumento)

    If Len(texto) >= 2 Then
        If Left$(texto, 1) = """" And Right$(texto, 1) = """" Then
            Wordex_ResolverArgumento = Replace$(Mid$(texto, 2, Len(texto) - 2), """""", """")
            Exit Function
        End If
    End If

    On Error Resume Next
    Set alvo = celula.Worksheet.Range(texto)
    If Err.Number = 0 Then
        If Not alvo Is Nothing Then
            Wordex_ResolverArgumento = alvo.Value2
            Exit Function
        End If
    End If
    Err.Clear
    On Error GoTo 0

    Wordex_ResolverArgumento = celula.Worksheet.Evaluate(texto)
End Function

Private Function Wordex_ChamarRun(ByVal nome As String, ByVal valores As Collection) As String
    Select Case valores.Count
        Case 0
            Wordex_ChamarRun = CStr(Application.Run(nome))
        Case 1
            Wordex_ChamarRun = CStr(Application.Run(nome, valores(1)))
        Case 2
            Wordex_ChamarRun = CStr(Application.Run(nome, valores(1), valores(2)))
        Case 3
            Wordex_ChamarRun = CStr(Application.Run(nome, valores(1), valores(2), valores(3)))
        Case 4
            Wordex_ChamarRun = CStr(Application.Run(nome, valores(1), valores(2), valores(3), valores(4)))
        Case 5
            Wordex_ChamarRun = CStr(Application.Run(nome, valores(1), valores(2), valores(3), valores(4), valores(5)))
        Case 6
            Wordex_ChamarRun = CStr(Application.Run(nome, valores(1), valores(2), valores(3), valores(4), valores(5), valores(6)))
        Case 7
            Wordex_ChamarRun = CStr(Application.Run(nome, valores(1), valores(2), valores(3), valores(4), valores(5), valores(6), valores(7)))
        Case 8
            Wordex_ChamarRun = CStr(Application.Run(nome, valores(1), valores(2), valores(3), valores(4), valores(5), valores(6), valores(7), valores(8)))
        Case 9
            Wordex_ChamarRun = CStr(Application.Run(nome, valores(1), valores(2), valores(3), valores(4), valores(5), valores(6), valores(7), valores(8), valores(9)))
        Case 10
            Wordex_ChamarRun = CStr(Application.Run(nome, valores(1), valores(2), valores(3), valores(4), valores(5), valores(6), valores(7), valores(8), valores(9), valores(10)))
    End Select
End Function

Public Function Wordex_ValorCelulaResolvido(ByVal celula As Range) As Variant
    Dim valor As Variant
    Dim texto As String

    If celula Is Nothing Then
        Wordex_ValorCelulaResolvido = Empty
        Exit Function
    End If

    valor = celula.Value2
    If Not IsError(valor) Then
        Wordex_ValorCelulaResolvido = valor
        Exit Function
    End If

    ' UDF aninhada (ex.: CategoriaNome=ObterValor) devolve erro no Value2
    ' no meio do calculo — isso quebrava o grupo e o NomeCount ficava 10.
    If celula.HasFormula Then
        On Error Resume Next
        valor = celula.Worksheet.Evaluate(celula.formula)
        On Error GoTo 0
        If Not IsError(valor) Then
            If Not IsEmpty(valor) And Not IsNull(valor) Then
                Wordex_ValorCelulaResolvido = valor
                Exit Function
            End If
        End If

        texto = Trim$(celula.Text)
        If texto <> vbNullString And Left$(texto, 1) <> "#" Then
            Wordex_ValorCelulaResolvido = texto
            Exit Function
        End If
    End If

    Wordex_ValorCelulaResolvido = celula.Value2
End Function

Private Function ObterRegistroJSON(ByRef plan As Worksheet, ByVal numeroLinha As Long, Optional ByVal Vazio As Boolean = False) As String
    Dim numeroColuna As Long
    Dim json As String
    Dim virgula As String
    Dim tituloColuna As String
    Dim valorTexto As String
    Dim cell As Range
    Dim kindJson As String
    Dim formulaExecutada As Boolean

    numeroColuna = 1
    json = "{"
    virgula = vbNullString

    Do While plan.Cells(K_HEADERS_ROW, numeroColuna).Text <> vbNullString
        tituloColuna = plan.Cells(K_HEADERS_ROW, numeroColuna).Text
        Set cell = plan.Cells(numeroLinha, numeroColuna)
        formulaExecutada = False

        If LCase$(Right$(Trim$(tituloColuna), 5)) = "_kind" Then
            GoTo ProximaColuna
        End If

        If Vazio Then
            valorTexto = vbNullString
        ElseIf cell.HasFormula Then
            valorTexto = Wordex_ValorDaFormulaColecao(cell)
            formulaExecutada = True
        Else
            valorTexto = cell.Text
        End If

        If Not Vazio And InStr(valorTexto, """ChartTitle""") > 0 Then
            GoTo ProximaColuna
        End If

        If Not Vazio And InStr(valorTexto, """Erro""") > 0 And Left$(Trim$(valorTexto), 1) = "{" Then
            GoTo ProximaColuna
        End If

        json = json & virgula & JsonString(tituloColuna) & ": "

        If Not Vazio And IsJsonRaw(valorTexto) Then
            kindJson = Wordex_ObterKindColuna(plan, tituloColuna)

            If Wordex_DeveEmbalarJsonRaw(kindJson) Then
                json = json & Wordex_EmbalarJsonColuna(tituloColuna, valorTexto, kindJson)
            ElseIf kindJson = "object" Then
                json = json & Wordex_EmbalarJsonObject(valorTexto)
            Else
                json = json & valorTexto
            End If
        ElseIf formulaExecutada Then
            If Wordex_KindNumerico(Wordex_ObterKindColuna(plan, tituloColuna)) Then
                json = json & Wordex_JsonCampoTipado(plan, numeroLinha, tituloColuna, cell, Vazio)
            Else
                json = json & Wordex_JsonCampoValor(plan, tituloColuna, valorTexto, Nothing)
            End If
        Else
            json = json & Wordex_JsonCampoTipado(plan, numeroLinha, tituloColuna, cell, Vazio)
        End If

        virgula = ","
ProximaColuna:
        numeroColuna = numeroColuna + 1
    Loop

    json = json & "}"

    ObterRegistroJSON = json
End Function

Public Function Wordex_JsonCampoTipado( _
    ByRef plan As Worksheet, _
    ByVal numeroLinha As Long, _
    ByVal tituloColuna As String, _
    ByVal cel As Range, _
    ByVal Vazio As Boolean _
) As String
    Dim kind As String

    If Vazio Then
        kind = Wordex_ObterKindColuna(plan, tituloColuna)
        Wordex_JsonCampoTipado = "{""Kind"": " & JsonString(Wordex_KindJson(kind)) & ", ""Alignment"": " & _
            JsonString(Wordex_ObterAlignmentColuna(plan, tituloColuna)) & ", ""Value"": null}"
    Else
        Wordex_JsonCampoTipado = Wordex_JsonCampoValor(plan, tituloColuna, cel.Value2, cel)
    End If
End Function

' Campo {Kind, Value} usando o tipo da linha 2 da aba informada.
Public Function Wordex_JsonCampoValor( _
    ByRef plan As Worksheet, _
    ByVal tituloColuna As String, _
    ByVal valor As Variant, _
    Optional ByVal cel As Range = Nothing _
) As String
    Dim kind As String
    Dim valueJson As String
    Dim alignment As String

    ' Labels de grafico sao sinteticos (PrecoLabel / Preco_Label) e nao existem na aba origem.
    If Right$(LCase$(Trim$(tituloColuna)), 5) = "label" Then
        kind = "string"
        alignment = "left"
    Else
        kind = Wordex_ObterKindColuna(plan, tituloColuna)
        alignment = Wordex_ObterAlignmentColuna(plan, tituloColuna)
    End If

    valueJson = Wordex_JsonValorPorKind(kind, valor, cel)
    Wordex_JsonCampoValor = "{""Kind"": " & JsonString(Wordex_KindJson(kind)) & ", ""Alignment"": " & _
        JsonString(alignment) & ", ""Value"": " & valueJson & "}"
End Function

Public Function Wordex_KindNumerico(ByVal kind As String) As Boolean
    Dim sufixo As String
    kind = LCase$(Trim$(kind))
    If Left$(kind, 6) <> "number" Then Exit Function
    sufixo = Mid$(kind, 7)
    Wordex_KindNumerico = (sufixo = vbNullString Or Not sufixo Like "*[!0-9]*")
End Function

Public Function Wordex_KindJson(ByVal kind As String) As String
    If Wordex_KindNumerico(kind) Then
        Wordex_KindJson = "number"
    Else
        Wordex_KindJson = kind
    End If
End Function

Public Function Wordex_FormatarNumero(ByVal valor As Variant, ByVal kind As String) As String
    Dim casas As Long
    Dim formato As String
    If Len(kind) > 6 Then casas = CLng(Mid$(kind, 7))
    formato = "#,##0"
    If casas > 0 Then formato = formato & "." & String$(casas, "0")
    Wordex_FormatarNumero = Format$(valor, formato)
End Function

Public Function Wordex_ObterKindColuna( _
    ByRef plan As Worksheet, _
    ByVal tituloColuna As String _
) As String
    Dim numeroColuna As Long
    Dim kind As String

    numeroColuna = ObterNumeroColuna(plan, tituloColuna)
    kind = Trim$(plan.Cells(K_TYPES_ROW, numeroColuna).Text)
    If InStr(kind, "/") > 0 Then kind = Trim$(Left$(kind, InStr(kind, "/") - 1))

    If kind = vbNullString Then
        Err.Raise vbObjectError + 1002, "Wordex_ObterKindColuna", _
            "Defina o tipo na linha " & K_TYPES_ROW & " da aba '" & plan.Name & _
            "' para a coluna '" & tituloColuna & "'."
    End If

    Wordex_ObterKindColuna = Wordex_NormalizarKind(kind)
End Function

Public Function Wordex_ObterAlignmentColuna( _
    ByRef plan As Worksheet, _
    ByVal tituloColuna As String _
) As String
    Dim numeroColuna As Long
    Dim metadado As String
    Dim pos As Long
    Dim alignment As String

    Wordex_ObterAlignmentColuna = "left"
    numeroColuna = ObterNumeroColuna(plan, tituloColuna)
    metadado = LCase$(Trim$(plan.Cells(K_TYPES_ROW, numeroColuna).Text))
    pos = InStr(metadado, "/")
    If pos = 0 Then Exit Function
    alignment = Trim$(Mid$(metadado, pos + 1))
    Select Case alignment
        Case "left", "center", "right"
            Wordex_ObterAlignmentColuna = alignment
        Case Else
            Err.Raise vbObjectError + 1003, "Wordex_ObterAlignmentColuna", _
                "Alignment invalido na aba '" & plan.Name & "', coluna '" & tituloColuna & "'. Use left, center ou right."
    End Select
End Function

Private Function Wordex_NormalizarKind(ByVal kind As String) As String
    kind = LCase$(Trim$(kind))

    ' Vocabulário da planilha (linha 2) ? Kind do JSON consumido pelo Wordex.
    Select Case kind
        Case "collection", "details"
            Wordex_NormalizarKind = "details"
        Case "text"
            Wordex_NormalizarKind = "string"
        Case "totals", "total"
            Wordex_NormalizarKind = "totals"
        Case "graph", "histogram"
            Wordex_NormalizarKind = "graph"
        Case Else
            Wordex_NormalizarKind = kind
    End Select
End Function

Private Function Wordex_ValorVazio(ByVal valor As Variant, Optional ByVal cel As Range = Nothing) As Boolean
    If IsEmpty(valor) Or IsNull(valor) Then
        Wordex_ValorVazio = True
        Exit Function
    End If

    If Not cel Is Nothing Then
        Wordex_ValorVazio = Trim$(cel.Text) = vbNullString
        Exit Function
    End If

    If VarType(valor) = vbString Then
        Wordex_ValorVazio = Trim$(CStr(valor)) = vbNullString
    End If
End Function

Private Function Wordex_JsonValorPorKind( _
    ByVal kind As String, _
    ByVal valor As Variant, _
    Optional ByVal cel As Range = Nothing _
) As String
    Dim valorTexto As String

    If Wordex_ValorVazio(valor, cel) Then
        Wordex_JsonValorPorKind = "null"
        Exit Function
    End If

    If Wordex_KindNumerico(kind) Then
        If Not cel Is Nothing Then
            Wordex_JsonValorPorKind = JsonString(cel.Text)
        ElseIf IsNumeric(valor) Then
            Wordex_JsonValorPorKind = JsonString(Wordex_FormatarNumero(valor, kind))
        Else
            Wordex_JsonValorPorKind = JsonString(CStr(valor))
        End If
        Exit Function
    End If

    Select Case kind
        Case "boolean"
            If Not cel Is Nothing Then
                Wordex_JsonValorPorKind = LCase$(CStr(CBool(cel.Value)))
            Else
                Wordex_JsonValorPorKind = LCase$(CStr(CBool(valor)))
            End If

        Case "datetime", "date"
            If Not cel Is Nothing Then
                Wordex_JsonValorPorKind = """" & Format$(CDate(cel.Value), "yyyy-mm-dd") & """"
            Else
                Wordex_JsonValorPorKind = """" & Format$(CDate(valor), "yyyy-mm-dd") & """"
            End If

        Case "object"
            If Not cel Is Nothing Then
                valorTexto = Trim$(cel.Text)

                If IsJsonRaw(valorTexto) Then
                    Wordex_JsonValorPorKind = valorTexto
                Else
                    Wordex_JsonValorPorKind = JsonString(valorTexto)
                End If
            ElseIf VarType(valor) = vbString And IsJsonRaw(CStr(valor)) Then
                Wordex_JsonValorPorKind = Trim$(CStr(valor))
            Else
                Wordex_JsonValorPorKind = JsonString(CStr(valor))
            End If

        Case "image"
            If Not cel Is Nothing Then
                Wordex_JsonValorPorKind = Wordex_JsonValorImagem(Trim$(cel.Text))
            Else
                Wordex_JsonValorPorKind = Wordex_JsonValorImagem(Trim$(CStr(valor)))
            End If

        Case Else
            If Not cel Is Nothing Then
                Wordex_JsonValorPorKind = JsonString(Trim$(cel.Text))
            Else
                Wordex_JsonValorPorKind = JsonString(CStr(valor))
            End If
    End Select
End Function

Private Function Wordex_DeveEmbalarJsonRaw(ByVal kind As String) As Boolean
    Select Case kind
        Case "details", "totals", "graph"
            Wordex_DeveEmbalarJsonRaw = True
        Case Else
            Wordex_DeveEmbalarJsonRaw = False
    End Select
End Function

Private Function Wordex_EmbalarJsonObject(ByVal valorTexto As String) As String
    Dim conteudo As String

    conteudo = Trim$(valorTexto)

    If Wordex_JaEmbaladoComoCampoTipado(conteudo) Then
        Wordex_EmbalarJsonObject = conteudo
        Exit Function
    End If

    Wordex_EmbalarJsonObject = "{""Kind"": ""object"", ""Value"": " & conteudo & "}"
End Function

Private Function Wordex_JaEmbaladoComoCampoTipado(ByVal conteudo As String) As Boolean
    Dim texto As String
    Dim posValue As Long

    texto = LCase$(Trim$(conteudo))

    If Left$(texto, 1) <> "{" Then Exit Function

    ' Wrapper raiz {Kind, Value}. Objetos aninhados (ObterRegistro) também
    ' contêm "Kind"/"Value" nos campos — não podem ser confundidos com wrapper.
    If Left$(texto, 8) <> "{""kind"":" Then Exit Function

    posValue = InStr(1, texto, """value"":", vbBinaryCompare)

    Wordex_JaEmbaladoComoCampoTipado = (posValue > 8)
End Function

Private Function Wordex_EmbalarJsonColuna( _
    ByVal tituloColuna As String, _
    ByVal valorTexto As String, _
    ByVal kind As String _
) As String
    Dim conteudo As String

    conteudo = Trim$(valorTexto)

    If Wordex_JaEmbaladoComoDatasource(conteudo) Then
        Wordex_EmbalarJsonColuna = conteudo
        Exit Function
    End If

    If Left$(conteudo, 1) = "[" Then
        Wordex_EmbalarJsonColuna = "{""Kind"": """ & kind & """, ""Items"": " & conteudo & "}"
    ElseIf Left$(conteudo, 1) = "{" Then
        Wordex_EmbalarJsonColuna = "{""Kind"": """ & kind & """, ""Items"": [" & conteudo & "]}"
    Else
        Wordex_EmbalarJsonColuna = conteudo
    End If
End Function

Private Function Wordex_JaEmbaladoComoDatasource(ByVal conteudo As String) As Boolean
    Dim texto As String

    texto = LCase$(Trim$(conteudo))

    If Left$(texto, 1) <> "{" Then Exit Function

    Wordex_JaEmbaladoComoDatasource = _
        InStr(texto, """kind""") > 0 And _
        InStr(texto, """items""") > 0
End Function

Public Function Wordex_JsonValorSemFormatacao(ByVal cel As Range) As String
    Dim valor As Variant
    Dim valorTexto As String
    Dim numeroJson As String

    valor = cel.Value

    Select Case VarType(valor)
        Case vbEmpty, vbNull
            Wordex_JsonValorSemFormatacao = "null"

        Case vbBoolean
            Wordex_JsonValorSemFormatacao = LCase$(CStr(CBool(valor)))

        Case vbByte, vbInteger, vbLong, vbSingle, vbDouble, vbCurrency, vbDecimal
            Wordex_JsonValorSemFormatacao = Wordex_JsonNumeroInvariant(valor)

        Case vbDate
            Wordex_JsonValorSemFormatacao = """" & Format$(CDate(valor), "yyyy-mm-dd") & """"

        Case vbString
            valorTexto = Trim$(CStr(valor))

            If valorTexto = vbNullString Then
                Wordex_JsonValorSemFormatacao = "null"
            ElseIf Wordex_JsonNormalizarNumeroTexto(valorTexto, numeroJson) Then
                Wordex_JsonValorSemFormatacao = numeroJson
            Else
                Wordex_JsonValorSemFormatacao = """" & Wordex_JsonEscapeTexto(valorTexto) & """"
            End If

        Case vbError
            Wordex_JsonValorSemFormatacao = "null"

        Case Else
            valorTexto = Trim$(CStr(valor))

            If valorTexto = vbNullString Then
                Wordex_JsonValorSemFormatacao = "null"
            ElseIf Wordex_JsonNormalizarNumeroTexto(valorTexto, numeroJson) Then
                Wordex_JsonValorSemFormatacao = numeroJson
            Else
                Wordex_JsonValorSemFormatacao = """" & Wordex_JsonEscapeTexto(valorTexto) & """"
            End If
    End Select
End Function

Private Function Wordex_JsonNumeroInvariant(ByVal valor As Variant) As String
    Dim texto As String
    Dim sepMilhar As String
    Dim sepDecimal As String

    texto = CStr(valor)

    sepMilhar = Application.International(xlThousandsSeparator)
    sepDecimal = Application.International(xlDecimalSeparator)

    If sepMilhar <> vbNullString Then
        texto = Replace$(texto, sepMilhar, vbNullString)
    End If

    If sepDecimal <> "." Then
        texto = Replace$(texto, sepDecimal, ".")
    End If

    Wordex_JsonNumeroInvariant = texto
End Function

Private Function Wordex_JsonNormalizarNumeroTexto(ByVal texto As String, ByRef numeroJson As String) As Boolean
    Dim s As String
    Dim posVirgula As Long
    Dim posPonto As Long

    s = Trim$(texto)

    If s = vbNullString Then Exit Function

    If Left$(s, 1) = "+" Then
        s = Mid$(s, 2)
    End If

    posVirgula = InStrRev(s, ",")
    posPonto = InStrRev(s, ".")

    If posVirgula > 0 And posPonto > 0 Then
        If posVirgula > posPonto Then
            s = Replace$(s, ".", vbNullString)
            s = Replace$(s, ",", ".")
        Else
            s = Replace$(s, ",", vbNullString)
        End If
    ElseIf posVirgula > 0 Then
        s = Replace$(s, ".", vbNullString)
        s = Replace$(s, ",", ".")
    ElseIf posPonto > 0 Then
        s = Replace$(s, ",", vbNullString)
    End If

    s = Wordex_JsonAjustarZerosEsquerdaNumero(s)

    If Wordex_JsonNumeroValido(s) Then
        numeroJson = s
        Wordex_JsonNormalizarNumeroTexto = True
    End If
End Function

Private Function Wordex_JsonAjustarZerosEsquerdaNumero(ByVal numero As String) As String
    Dim sinal As String
    Dim parteInteira As String
    Dim parteDecimal As String
    Dim posPonto As Long

    If Left$(numero, 1) = "-" Then
        sinal = "-"
        numero = Mid$(numero, 2)
    End If

    posPonto = InStr(1, numero, ".", vbBinaryCompare)

    If posPonto > 0 Then
        parteInteira = Left$(numero, posPonto - 1)
        parteDecimal = Mid$(numero, posPonto)
    Else
        parteInteira = numero
        parteDecimal = vbNullString
    End If

    Do While Len(parteInteira) > 1 And Left$(parteInteira, 1) = "0"
        parteInteira = Mid$(parteInteira, 2)
    Loop

    If parteInteira = vbNullString Then
        parteInteira = "0"
    End If

    Wordex_JsonAjustarZerosEsquerdaNumero = sinal & parteInteira & parteDecimal
End Function

Private Function Wordex_JsonNumeroValido(ByVal numero As String) As Boolean
    Dim i As Long
    Dim inicio As Long
    Dim ch As String
    Dim temDigito As Boolean
    Dim temPonto As Boolean

    If numero = vbNullString Then Exit Function

    If Left$(numero, 1) = "-" Then
        If Len(numero) = 1 Then Exit Function
        inicio = 2
    Else
        inicio = 1
    End If

    For i = inicio To Len(numero)
        ch = Mid$(numero, i, 1)

        Select Case ch
            Case "0" To "9"
                temDigito = True
            Case "."
                If temPonto Then Exit Function
                temPonto = True
            Case Else
                Exit Function
        End Select
    Next i

    If Not temDigito Then Exit Function
    If Right$(numero, 1) = "." Then Exit Function
    If Mid$(numero, inicio, 1) = "." Then Exit Function

    Wordex_JsonNumeroValido = True
End Function

Private Function Wordex_JsonEscapeTexto(ByVal texto As String) As String
    texto = Replace$(texto, "\", "\\")
    texto = Replace$(texto, Chr$(34), Chr$(92) & Chr$(34))
    texto = Replace$(texto, vbCrLf, "")
    texto = Replace$(texto, vbCr, "")
    texto = Replace$(texto, vbLf, "")

    Wordex_JsonEscapeTexto = texto
End Function

Private Function IsJsonRaw(ByVal valor As String) As Boolean
    valor = Trim$(valor)

    If Len(valor) < 2 Then
        IsJsonRaw = False
        Exit Function
    End If

    IsJsonRaw = _
        (Left$(valor, 1) = "{" And Right$(valor, 1) = "}") Or _
        (Left$(valor, 1) = "[" And Right$(valor, 1) = "]")
End Function

Private Function Wordex_JsonValorImagem(ByVal valorTexto As String) As String
    Dim caminho As String
    Dim dataUri As String

    valorTexto = Trim$(valorTexto)

    If valorTexto = vbNullString Then
        Wordex_JsonValorImagem = "null"
        Exit Function
    End If

    If Left$(LCase$(valorTexto), 5) = "data:" Then
        Wordex_JsonValorImagem = JsonString(valorTexto)
        Exit Function
    End If

    If Wordex_PareceUrlHttp(valorTexto) Then
        Wordex_JsonValorImagem = JsonString(valorTexto)
        Exit Function
    End If

    caminho = Wordex_ResolverCaminhoImagem(valorTexto)

    On Error GoTo Falha
    dataUri = Wordex_ImageFileToDataUri(caminho)
    Wordex_JsonValorImagem = JsonString(dataUri)
    Exit Function

Falha:
    Wordex_JsonValorImagem = JsonString(valorTexto)
End Function

Private Function Wordex_PareceUrlHttp(ByVal valorTexto As String) As Boolean
    Dim texto As String

    texto = LCase$(Trim$(valorTexto))
    Wordex_PareceUrlHttp = (Left$(texto, 7) = "http://" Or Left$(texto, 8) = "https://")
End Function

Private Function Wordex_ResolverCaminhoImagem(ByVal caminho As String) As String
    Dim relativo As String

    caminho = Trim$(caminho)

    If caminho = vbNullString Then
        Wordex_ResolverCaminhoImagem = vbNullString
        Exit Function
    End If

    If Len(Dir$(caminho, vbNormal)) > 0 Then
        Wordex_ResolverCaminhoImagem = caminho
        Exit Function
    End If

    If ThisWorkbook.Path <> vbNullString Then
        relativo = ThisWorkbook.Path & Application.PathSeparator & caminho

        If Len(Dir$(relativo, vbNormal)) > 0 Then
            Wordex_ResolverCaminhoImagem = relativo
            Exit Function
        End If
    End If

    Wordex_ResolverCaminhoImagem = caminho
End Function

Private Function Wordex_EncodeFileBase64(ByVal filePath As String) As String
    Dim stream As Object
    Dim xmlDoc As Object
    Dim node As Object

    Set stream = CreateObject("ADODB.Stream")
    stream.Type = 1
    stream.Open
    stream.LoadFromFile filePath

    Set xmlDoc = CreateObject("MSXML2.DOMDocument.3.0")
    Set node = xmlDoc.createElement("b64")
    node.DataType = "bin.base64"
    node.nodeTypedValue = stream.Read

    Wordex_EncodeFileBase64 = node.Text
    stream.Close
End Function

Private Function Wordex_ImageMimePorExtensao(ByVal filePath As String) As String
    Dim ext As String

    ext = LCase$(Mid$(filePath, InStrRev(filePath, ".") + 1))

    Select Case ext
        Case "png": Wordex_ImageMimePorExtensao = "image/png"
        Case "jpg", "jpeg": Wordex_ImageMimePorExtensao = "image/jpeg"
        Case "gif": Wordex_ImageMimePorExtensao = "image/gif"
        Case "webp": Wordex_ImageMimePorExtensao = "image/webp"
        Case "bmp": Wordex_ImageMimePorExtensao = "image/bmp"
        Case "tif", "tiff": Wordex_ImageMimePorExtensao = "image/tiff"
        Case Else: Wordex_ImageMimePorExtensao = "application/octet-stream"
    End Select
End Function

Private Function Wordex_ImageFileToDataUri(ByVal filePath As String) As String
    Wordex_ImageFileToDataUri = "data:" & Wordex_ImageMimePorExtensao(filePath) & _
        ";base64," & Wordex_EncodeFileBase64(filePath)
End Function


