Attribute VB_Name = "modPainel"
' ==========================================================================
' Painel Gerencial de Qualidade dos Embarques - LCE Ubu
' Módulo principal:
'   - AtualizarDados: cria as consultas do Power Query (se ainda não
'     existirem), atualiza cada uma e copia o resultado para as tabelas
'     fixas usadas pelas fórmulas (tbLog, fEmbarque, dEmbarque);
'   - ExportarPDF: exporta o Painel em A4 paisagem;
'   - LimparFiltros, segmentação de navios e ajuste dos gráficos.
' Nenhum endereço de SharePoint fica neste código: as consultas leem a
' origem nas células nomeadas da aba Config.
' ==========================================================================
Option Explicit

Private Const ABA_PAINEL As String = "Painel"
Private Const ABA_LOG As String = "Log"
Private Const ABA_CALC As String = "Calc"
Private Const ABA_M As String = "M"
Private Const ABA_CARGA As String = "Carga"
Private Const TAB_EMBARQUES As String = "dEmbarque"
Private Const TAB_LOG As String = "tbLog"
Private Const CACHE_NAVIO As String = "SegNavio"

' --------------------------------------------------------------------------
' Botão "Atualizar dados"
' --------------------------------------------------------------------------
Public Sub AtualizarDados()
    Dim etapa As String
    Dim resumo As String
    Dim ok As Boolean

    On Error GoTo Falha
    Application.ScreenUpdating = False
    Application.StatusBar = "Atualizando dados dos embarques. Aguarde..."

    etapa = "criar as consultas do Power Query"
    GarantirConsultas

    ' 1) Carga: lê os arquivos da pasta UMA ÚNICA VEZ (tabela stg_Carga, aba Carga, oculta).
    ' 2) Log, fEmbarque e dEmbarque partem de stg_Carga (sem acessar o SharePoint de novo);
    '    cada uma é carregada numa tabela auxiliar e copiada para a tabela fixa do painel,
    '    para que as fórmulas nunca percam a referência.
    etapa = "leitura dos arquivos (consulta Carga)"
    CarregarConsulta "Carga", 1, Nothing
    etapa = "consulta Log"
    CarregarConsulta "Log", 22, ThisWorkbook.Worksheets(ABA_LOG).ListObjects(TAB_LOG)
    etapa = "consulta fEmbarque"
    CarregarConsulta "fEmbarque", 34, ThisWorkbook.Worksheets("Dados").ListObjects("fEmbarque")
    etapa = "consulta dEmbarque"
    CarregarConsulta "dEmbarque", 54, ThisWorkbook.Worksheets("DadosEmb").ListObjects(TAB_EMBARQUES)

    etapa = "recalcular"
    Application.CalculateFull
    ThisWorkbook.Names("cfgUltimaAtualizacao").RefersToRange.Value = Now

    etapa = "segmentação de navios"
    GarantirSegmentacaoNavio
    AjustarGraficos

    resumo = ResumoLog()
    ok = True

Sair:
    Application.StatusBar = False
    Application.ScreenUpdating = True
    If ok Then MsgBox resumo, vbInformation, "Atualizar dados"
    Exit Sub

Falha:
    Application.StatusBar = False
    Application.ScreenUpdating = True
    MsgBox "Não foi possível concluir a atualização." & vbCrLf & vbCrLf & _
           "Etapa: " & etapa & vbCrLf & _
           "Erro " & Err.Number & ": " & Err.Description & vbCrLf & vbCrLf & _
           "Se a mensagem citar 'Formula.Firewall', faça o passo 1 da aba Instruções " & _
           "(Ignorar os níveis de privacidade). Confira também o endereço na aba Config.", _
           vbExclamation, "Atualizar dados"
End Sub

' Cria as consultas que ainda não existem, a partir da tabela tbConsultasM
' (aba M, oculta). Consultas já existentes não são alteradas: ajustes feitos
' no Editor do Power Query são preservados.
Private Sub GarantirConsultas()
    Dim lo As ListObject
    Dim i As Long
    Dim nome As String, codigo As String

    Set lo = ThisWorkbook.Worksheets(ABA_M).ListObjects("tbConsultasM")
    For i = 1 To lo.ListRows.Count
        nome = Trim$(CStr(lo.ListColumns("Consulta").DataBodyRange.Cells(i, 1).Value))
        codigo = CStr(lo.ListColumns("Código M").DataBodyRange.Cells(i, 1).Value)
        If nome <> "" And Not ConsultaExiste(nome) Then
            ThisWorkbook.Queries.Add nome, codigo
        End If
    Next i
End Sub

Private Function ConsultaExiste(ByVal nome As String) As Boolean
    Dim q As WorkbookQuery
    For Each q In ThisWorkbook.Queries
        If StrComp(q.Name, nome, vbTextCompare) = 0 Then
            ConsultaExiste = True
            Exit Function
        End If
    Next q
End Function

' Atualiza a tabela auxiliar da consulta (criando-a na primeira vez) e, se houver
' destino, copia os valores para a tabela fixa, coluna a coluna pelo nome do cabeçalho.
Private Sub CarregarConsulta(ByVal nome As String, ByVal coluna As Long, ByVal destino As ListObject)
    Dim ws As Worksheet
    Dim aux As ListObject
    Dim qt As QueryTable

    Set ws = ThisWorkbook.Worksheets(ABA_CARGA)
    On Error Resume Next
    Set aux = ws.ListObjects("stg_" & nome)
    On Error GoTo 0

    If aux Is Nothing Then
        Set qt = ws.ListObjects.Add(SourceType:=0, _
            Source:="OLEDB;Provider=Microsoft.Mashup.OleDb.1;Data Source=$Workbook$;Location=" & nome & _
                    ";Extended Properties=""""", _
            Destination:=ws.Cells(1, coluna)).QueryTable
        With qt
            .CommandType = xlCmdSql
            .CommandText = Array("SELECT * FROM [" & nome & "]")
            .RowNumbers = False
            .FillAdjacentFormulas = False
            .PreserveFormatting = True
            .RefreshOnFileOpen = False
            .BackgroundQuery = False
            .RefreshStyle = xlInsertDeleteCells
            .SavePassword = False
            .SaveData = True
            .AdjustColumnWidth = False
            .PreserveColumnInfo = True
            .ListObject.DisplayName = "stg_" & nome
            .Refresh BackgroundQuery:=False
        End With
        Set aux = qt.ListObject
    Else
        aux.QueryTable.BackgroundQuery = False
        aux.QueryTable.Refresh BackgroundQuery:=False
    End If

    If Not destino Is Nothing Then CopiarTabela aux, destino
End Sub

' Copia os dados da tabela auxiliar para a tabela de destino, ajustando o
' número de linhas. As colunas são associadas pelo nome do cabeçalho.
Private Sub CopiarTabela(ByVal origem As ListObject, ByVal destino As ListObject)
    Dim n As Long, j As Long, k As Long
    Dim ws As Worksheet
    Dim ultimaAntiga As Long, ultimaNova As Long

    If origem.DataBodyRange Is Nothing Then n = 0 Else n = origem.ListRows.Count
    Set ws = destino.Range.Worksheet
    ultimaAntiga = destino.Range.Row + destino.Range.Rows.Count - 1

    If Not destino.DataBodyRange Is Nothing Then destino.DataBodyRange.ClearContents
    destino.Resize destino.HeaderRowRange.Resize(IIf(n < 1, 1, n) + 1)
    ultimaNova = destino.Range.Row + destino.Range.Rows.Count - 1

    ' Se a tabela diminuiu, limpa as sobras logo abaixo dela
    If ultimaAntiga > ultimaNova Then
        ws.Range(ws.Cells(ultimaNova + 1, destino.Range.Column), _
                 ws.Cells(ultimaAntiga, destino.Range.Column + destino.Range.Columns.Count - 1)).Clear
    End If
    If n = 0 Then Exit Sub

    ' Mesmas colunas na mesma ordem: copia o bloco inteiro de uma vez
    If destino.ListColumns.Count = origem.ListColumns.Count Then
        k = 1
        For j = 1 To destino.ListColumns.Count
            If destino.ListColumns(j).Name <> origem.ListColumns(j).Name Then k = 0
        Next j
        If k = 1 Then
            destino.DataBodyRange.Value = origem.DataBodyRange.Value
            Exit Sub
        End If
    End If

    For j = 1 To destino.ListColumns.Count
        k = 0
        On Error Resume Next
        k = origem.ListColumns(destino.ListColumns(j).Name).Index
        On Error GoTo 0
        If k > 0 Then
            destino.ListColumns(j).DataBodyRange.Value = origem.ListColumns(k).DataBodyRange.Value
        End If
    Next j
End Sub

' Monta o texto de resumo a partir da tabela de Log (contagem por situação).
Private Function ResumoLog() As String
    Dim rg As Range
    Dim nOk As Long, nAviso As Long, nErro As Long, nIgn As Long, nDup As Long
    Dim txt As String

    Set rg = ThisWorkbook.Worksheets(ABA_LOG).ListObjects(TAB_LOG).ListColumns("Situação").DataBodyRange
    If Not rg Is Nothing Then
        nOk = Application.WorksheetFunction.CountIf(rg, "OK")
        nAviso = Application.WorksheetFunction.CountIf(rg, "OK com aviso")
        nErro = Application.WorksheetFunction.CountIf(rg, "Erro")
        nIgn = Application.WorksheetFunction.CountIf(rg, "Ignorado")
        nDup = Application.WorksheetFunction.CountIf(rg, "Duplicado")
    End If

    txt = "Atualização concluída em " & Format(Now, "dd/mm/yyyy hh:nn") & "." & vbCrLf & vbCrLf & _
          "Arquivos na pasta: " & (nOk + nAviso + nErro + nIgn + nDup) & vbCrLf & _
          "  Embarques carregados: " & (nOk + nAviso) & IIf(nAviso > 0, " (" & nAviso & " com aviso)", "") & vbCrLf & _
          "  Com erro: " & nErro & vbCrLf & _
          "  Duplicados (não contados): " & nDup & vbCrLf & _
          "  Ignorados (temporários ou outro formato): " & nIgn
    If nErro + nAviso + nDup > 0 Then txt = txt & vbCrLf & vbCrLf & "Confira os detalhes na aba Log."
    ResumoLog = txt
End Function

' --------------------------------------------------------------------------
' Botão "Exportar PDF": exporta a aba Painel em uma folha A4 paisagem.
' --------------------------------------------------------------------------
Public Sub ExportarPDF()
    Dim ws As Worksheet
    Dim arquivo As Variant
    Dim shp As Shape

    On Error GoTo Falha
    Set ws = ThisWorkbook.Worksheets(ABA_PAINEL)
    arquivo = Application.GetSaveAsFilename( _
        InitialFileName:="Painel_Qualidade_Embarques_" & Format(Now, "yyyy-mm-dd_hhnn") & ".pdf", _
        FileFilter:="Arquivo PDF (*.pdf), *.pdf", Title:="Salvar o Painel em PDF")
    If VarType(arquivo) = vbBoolean Then Exit Sub   ' usuário cancelou

    ' Os botões não saem no PDF
    ' (Type 8 = controle de formulário, ou seja, os botões)
    For Each shp In ws.Shapes
        If shp.Type = 8 Then
            shp.ControlFormat.PrintObject = False
        End If
    Next shp
    With ws.PageSetup
        .Orientation = xlLandscape
        .PaperSize = xlPaperA4
        .Zoom = False
        .FitToPagesWide = 1
        .FitToPagesTall = 1
    End With
    ws.ExportAsFixedFormat Type:=xlTypePDF, Filename:=CStr(arquivo), Quality:=xlQualityStandard, _
        IncludeDocProperties:=True, IgnorePrintAreas:=False, OpenAfterPublish:=True
    Exit Sub

Falha:
    MsgBox "Não foi possível exportar o PDF." & vbCrLf & "Erro " & Err.Number & ": " & Err.Description & _
           vbCrLf & vbCrLf & "Se o arquivo estiver aberto em outro programa, feche-o e tente de novo.", _
           vbExclamation, "Exportar PDF"
End Sub

' --------------------------------------------------------------------------
' Segmentação de dados "Navio" (seleção múltipla) ligada à tabela dEmbarque.
' --------------------------------------------------------------------------
Public Sub GarantirSegmentacaoNavio()
    Dim sc As SlicerCache
    Dim area As Range

    On Error Resume Next
    Set sc = ThisWorkbook.SlicerCaches(CACHE_NAVIO)
    On Error GoTo Falha
    If Not sc Is Nothing Then Exit Sub

    Set area = ThisWorkbook.Names("areaSegNavio").RefersToRange
    Set sc = ThisWorkbook.SlicerCaches.Add2( _
        ThisWorkbook.Worksheets("DadosEmb").ListObjects(TAB_EMBARQUES), "Navio", CACHE_NAVIO)
    sc.Slicers.Add ThisWorkbook.Worksheets(ABA_PAINEL), , "SegNavioPainel", "Navio (seleção múltipla)", _
                   area.Top, area.Left, area.Width, area.Height
    Exit Sub

Falha:
    ' Sem a segmentação o painel funciona com todos os navios.
    Debug.Print "Segmentação de navios não criada: " & Err.Description
End Sub

' --------------------------------------------------------------------------
' Botão "Limpar filtros"
' --------------------------------------------------------------------------
Public Sub LimparFiltros()
    Dim sc As SlicerCache

    On Error GoTo Falha
    ThisWorkbook.Names("fDataIniEntrada").RefersToRange.MergeArea.ClearContents
    ThisWorkbook.Names("fDataFimEntrada").RefersToRange.MergeArea.ClearContents
    ThisWorkbook.Names("fProduto").RefersToRange.Value = "Todos"
    ThisWorkbook.Names("fCliente").RefersToRange.Value = "Todos"
    On Error Resume Next
    Set sc = ThisWorkbook.SlicerCaches(CACHE_NAVIO)
    On Error GoTo Falha
    If Not sc Is Nothing Then sc.ClearManualFilter
    Application.Calculate
    AjustarGraficos
    Exit Sub

Falha:
    MsgBox "Não foi possível limpar os filtros: " & Err.Description, vbExclamation, "Limpar filtros"
End Sub

' --------------------------------------------------------------------------
' Ajusta o tamanho das séries dos gráficos de evolução mensal e de resultados
' por embarque ao número de pontos do filtro atual (aba Calc). Chamado ao
' abrir, depois de atualizar, ao limpar filtros e quando um filtro muda.
' (Ao mudar só a segmentação de navios, clique em Limpar filtros ou
' altere outro filtro para reajustar o tamanho dos gráficos.)
' --------------------------------------------------------------------------
Public Sub AjustarGraficos()
    Static ocupado As Boolean
    Dim wsP As Worksheet, wsC As Worksheet
    Dim nM As Long, nS As Long, nP As Long, nC As Long, i As Long

    If ocupado Then Exit Sub
    ocupado = True
    On Error GoTo Sair
    Set wsP = ThisWorkbook.Worksheets(ABA_PAINEL)
    Set wsC = ThisWorkbook.Worksheets(ABA_CALC)
    nM = Contagem(wsC.Range("O2"))
    nS = Contagem(wsC.Range("V2"))
    nP = Contagem(wsC.Range("AV2"))
    nC = Contagem(wsC.Range("BM2"))
    If nC > 8 Then nC = 8

    DefinirSerie wsP, "grfMensal", 1, wsC.Range("K2").Resize(nM), wsC.Range("M2").Resize(nM)
    DefinirSerie wsP, "grfMensal", 2, wsC.Range("K2").Resize(nM), wsC.Range("N2").Resize(nM)
    For i = 1 To 4
        DefinirSerie wsP, "grfSerie", i, wsC.Range("Q2").Resize(nS), wsC.Range("R2").Offset(0, i - 1).Resize(nS)
    Next i
    DefinirSerie wsP, "grfProduto", 1, wsC.Range("BJ2").Resize(nP), wsC.Range("BK2").Resize(nP)
    DefinirSerie wsP, "grfCliente", 1, wsC.Range("CA2").Resize(nC), wsC.Range("CB2").Resize(nC)

Sair:
    ocupado = False
End Sub

Private Function Contagem(ByVal celula As Range) As Long
    Contagem = 1
    If IsNumeric(celula.Value) Then
        If celula.Value >= 1 Then Contagem = CLng(celula.Value)
    End If
End Function

Private Sub DefinirSerie(ByVal ws As Worksheet, ByVal grafico As String, ByVal indice As Long, _
                         ByVal categorias As Range, ByVal valores As Range)
    Dim s As Series
    Set s = ws.ChartObjects(grafico).Chart.SeriesCollection(indice)
    ' Só altera quando o tamanho mudou (evita trabalho a cada recálculo)
    If InStr(1, s.Formula, valores.Address, vbTextCompare) = 0 Then
        s.Values = valores
        s.XValues = categorias
    End If
End Sub
