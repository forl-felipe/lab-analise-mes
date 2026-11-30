Attribute VB_Name = "modPainel"
' ==========================================================================
' Painel de Qualidade dos Embarques - LCE Ubu (versão 3, "modo sistema")
' - AtualizarDados: cria as consultas do Power Query (se faltarem), lê os
'   arquivos uma única vez (consulta Carga) e copia Log, fEmbarque e
'   dEmbarque para as tabelas fixas usadas pelas fórmulas.
' - Modo sistema: telas protegidas, abas técnicas muito ocultas, sem barra
'   de abas nem barra de fórmulas; navegação pelos botões do topo.
' - Modo administrador (senha): libera tudo para manutenção.
' Nenhum endereço de SharePoint fica neste código (ele está na tela
' Configurações, lido pelo Power Query).
' ==========================================================================
Option Explicit

' Senha do modo administrador e da proteção das telas. É gravada pelo gerador
' (construir_v3.py --senha); para trocar, gere o arquivo de novo com outra senha.
Public Const SENHA As String = "TROCAR-ESTA-SENHA"

Public Const TELAS As String = "Visão geral|Produtos e clientes|Ficha do embarque|Parâmetros|Qualidade dos dados|Configurações"
Private Const TECNICAS As String = "Dados|DadosEmb|Calc|M|Carga|Tabelas"
Private Const ABA_CARGA As String = "Carga"
' Filtros comuns às telas Visão geral e Produtos e clientes (mesmos endereços nas duas)
Private Const FILTROS As String = "H5,M5,T5,AA5,AH5"

Public modoAdmin As Boolean

' --------------------------------------------------------------------------
' Botão "Atualizar dados"
' --------------------------------------------------------------------------
Public Sub AtualizarDados()
    Dim etapa As String
    Dim resumo As String
    Dim ok As Boolean

    On Error GoTo Falha
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Application.StatusBar = "Atualizando dados dos embarques. Aguarde..."
    DesprotegerTelas

    etapa = "criar as consultas do Power Query"
    GarantirConsultas

    ' 1) Carga: lê os arquivos da pasta UMA ÚNICA VEZ (tabela stg_Carga).
    ' 2) Log, fEmbarque e dEmbarque partem de stg_Carga e são copiados para
    '    as tabelas fixas do painel (as fórmulas nunca perdem a referência).
    etapa = "leitura dos arquivos (consulta Carga)"
    CarregarConsulta "Carga", 1, Nothing
    etapa = "consulta Log"
    CarregarConsulta "Log", 22, ThisWorkbook.Worksheets("Dados").ListObjects("tbLog")
    etapa = "consulta fEmbarque"
    CarregarConsulta "fEmbarque", 34, ThisWorkbook.Worksheets("Dados").ListObjects("fEmbarque")
    etapa = "consulta dEmbarque"
    CarregarConsulta "dEmbarque", 54, ThisWorkbook.Worksheets("DadosEmb").ListObjects("dEmbarque")

    etapa = "recalcular"
    ThisWorkbook.Names("cfgUltimaAtualizacao").RefersToRange.Value = Now
    Application.CalculateFull
    AjustarGraficos

    resumo = ResumoLog()
    ok = True

Sair:
    ProtegerTelas
    Application.StatusBar = False
    Application.EnableEvents = True
    Application.ScreenUpdating = True
    If ok Then MsgBox resumo, vbInformation, "Atualizar dados"
    Exit Sub

Falha:
    resumo = "Não foi possível concluir a atualização." & vbCrLf & vbCrLf & _
             "Etapa: " & etapa & vbCrLf & _
             "Erro " & Err.Number & ": " & Err.Description & vbCrLf & vbCrLf & _
             "Se a mensagem citar 'Formula.Firewall', marque uma vez: Dados > Obter Dados > " & _
             "Opções de Consulta > Pasta de Trabalho Atual > Privacidade > Ignorar os níveis de privacidade. " & _
             "Confira também o endereço na tela Configurações."
    ok = False
    ProtegerTelas
    Application.StatusBar = False
    Application.EnableEvents = True
    Application.ScreenUpdating = True
    MsgBox resumo, vbExclamation, "Atualizar dados"
End Sub

' Cria as consultas que ainda não existem, a partir da tabela tbConsultasM
' (aba técnica M). Consultas já existentes não são alteradas.
Private Sub GarantirConsultas()
    Dim lo As ListObject
    Dim i As Long
    Dim nome As String, codigo As String

    Set lo = ThisWorkbook.Worksheets("M").ListObjects("tbConsultasM")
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
' destino, copia os valores para a tabela fixa.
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

' Copia os dados da tabela auxiliar para a tabela de destino (colunas pelo nome).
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
    If ultimaAntiga > ultimaNova Then
        ws.Range(ws.Cells(ultimaNova + 1, destino.Range.Column), _
                 ws.Cells(ultimaAntiga, destino.Range.Column + destino.Range.Columns.Count - 1)).Clear
    End If
    If n = 0 Then Exit Sub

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
        If k > 0 Then destino.ListColumns(j).DataBodyRange.Value = origem.ListColumns(k).DataBodyRange.Value
    Next j
End Sub

Private Function ResumoLog() As String
    Dim rg As Range
    Dim nOk As Long, nAviso As Long, nErro As Long, nIgn As Long, nDup As Long
    Dim txt As String

    Set rg = ThisWorkbook.Worksheets("Dados").ListObjects("tbLog").ListColumns("Situação").DataBodyRange
    If Not rg Is Nothing Then
        nOk = Application.WorksheetFunction.CountIf(rg, "OK")
        nAviso = Application.WorksheetFunction.CountIf(rg, "OK com aviso")
        nErro = Application.WorksheetFunction.CountIf(rg, "Erro")
        nIgn = Application.WorksheetFunction.CountIf(rg, "Ignorado")
        nDup = Application.WorksheetFunction.CountIf(rg, "Duplicado")
    End If
    txt = "Atualização concluída em " & Format(Now, "dd/mm/yyyy hh:nn") & "." & vbCrLf & vbCrLf & _
          "Arquivos na pasta: " & (nOk + nAviso + nErro + nIgn + nDup) & vbCrLf & _
          "  Lidos sem problema: " & nOk & vbCrLf & _
          "  Lidos com aviso: " & nAviso & vbCrLf & _
          "  Com erro: " & nErro & vbCrLf & _
          "  Duplicados (não contados): " & nDup & vbCrLf & _
          "  Ignorados: " & nIgn
    If nErro + nAviso + nDup > 0 Then txt = txt & vbCrLf & vbCrLf & "Veja o que fazer na tela Qualidade dos dados."
    ResumoLog = txt
End Function

' --------------------------------------------------------------------------
' Botão "Exportar PDF": exporta a tela atual em uma folha A4 paisagem.
' --------------------------------------------------------------------------
Public Sub ExportarPDF()
    Dim ws As Worksheet
    Dim arquivo As Variant

    On Error GoTo Falha
    Set ws = ActiveSheet
    arquivo = Application.GetSaveAsFilename( _
        InitialFileName:="Qualidade_Embarques_" & Format(Now, "yyyy-mm-dd_hhnn") & ".pdf", _
        FileFilter:="Arquivo PDF (*.pdf), *.pdf", Title:="Salvar a tela em PDF")
    If VarType(arquivo) = vbBoolean Then Exit Sub
    ws.ExportAsFixedFormat Type:=xlTypePDF, Filename:=CStr(arquivo), Quality:=xlQualityStandard, _
        IncludeDocProperties:=True, IgnorePrintAreas:=False, OpenAfterPublish:=True
    Exit Sub
Falha:
    MsgBox "Não foi possível exportar o PDF." & vbCrLf & "Erro " & Err.Number & ": " & Err.Description, _
           vbExclamation, "Exportar PDF"
End Sub

' --------------------------------------------------------------------------
' Botão "Limpar filtros" (e abertura do arquivo)
' --------------------------------------------------------------------------
Public Sub LimparFiltros()
    Dim ev As Boolean
    On Error GoTo Falha
    ev = Application.EnableEvents
    Application.EnableEvents = False
    ThisWorkbook.Names("fDataIniEntrada").RefersToRange.MergeArea.ClearContents
    ThisWorkbook.Names("fDataFimEntrada").RefersToRange.MergeArea.ClearContents
    ThisWorkbook.Names("fProduto").RefersToRange.Value = "Todos"
    ThisWorkbook.Names("fCliente").RefersToRange.Value = "Todos"
    ThisWorkbook.Names("fNavio").RefersToRange.Value = "Todos"
    CopiarFiltros ThisWorkbook.Worksheets("Visão geral"), ThisWorkbook.Worksheets("Produtos e clientes")
    Application.EnableEvents = ev
    Application.Calculate
    AjustarGraficos
    Exit Sub
Falha:
    Application.EnableEvents = True
End Sub

' Mantém os filtros iguais nas telas Visão geral e Produtos e clientes.
Public Sub SincronizarFiltros(ByVal Sh As Object, ByVal Target As Range)
    Dim outra As Worksheet
    If Sh.Name = "Visão geral" Then
        Set outra = ThisWorkbook.Worksheets("Produtos e clientes")
    ElseIf Sh.Name = "Produtos e clientes" Then
        Set outra = ThisWorkbook.Worksheets("Visão geral")
    Else
        Exit Sub
    End If
    If Intersect(Target, Sh.Range(FILTROS)) Is Nothing Then Exit Sub
    Application.EnableEvents = False
    CopiarFiltros Sh, outra
    Application.EnableEvents = True
End Sub

Private Sub CopiarFiltros(ByVal de As Worksheet, ByVal para As Worksheet)
    Dim c As Variant
    On Error Resume Next
    For Each c In Split(FILTROS, ",")
        para.Range(c).Value = de.Range(c).Value
    Next c
End Sub

' --------------------------------------------------------------------------
' Modo sistema e modo administrador
' --------------------------------------------------------------------------
Public Sub AplicarModoSistema()
    Dim nome As Variant
    On Error Resume Next
    For Each nome In Split(TECNICAS, "|")
        ThisWorkbook.Worksheets(nome).Visible = xlSheetVeryHidden
    Next nome
    ProtegerTelas
    ThisWorkbook.Protect Password:=SENHA, Structure:=True
    Application.DisplayFormulaBar = False
    ActiveWindow.DisplayWorkbookTabs = False
    ActiveWindow.DisplayHeadings = False
    modoAdmin = False
End Sub

Public Sub RestaurarExcel()
    On Error Resume Next
    Application.DisplayFormulaBar = True
End Sub

Public Sub ProtegerTelas()
    Dim nome As Variant
    On Error Resume Next
    If modoAdmin Then Exit Sub
    For Each nome In Split(TELAS, "|")
        With ThisWorkbook.Worksheets(nome)
            .Protect Password:=SENHA, UserInterfaceOnly:=True, DrawingObjects:=True, Contents:=True
            .EnableSelection = xlUnlockedCells
        End With
    Next nome
End Sub

Private Sub DesprotegerTelas()
    Dim nome As Variant
    On Error Resume Next
    For Each nome In Split(TELAS, "|")
        ThisWorkbook.Worksheets(nome).Unprotect Password:=SENHA
    Next nome
End Sub

Public Sub ModoAdministrador()
    Dim s As String, nome As Variant
    If modoAdmin Then
        SairModoAdministrador
        Exit Sub
    End If
    s = InputBox("Senha do administrador:", "Modo administrador")
    If s = "" Then Exit Sub
    If s <> SENHA Then
        MsgBox "Senha incorreta.", vbExclamation, "Modo administrador"
        Exit Sub
    End If
    On Error Resume Next
    ThisWorkbook.Unprotect Password:=SENHA
    DesprotegerTelas
    For Each nome In Split(TECNICAS, "|")
        ThisWorkbook.Worksheets(nome).Visible = xlSheetVisible
    Next nome
    Application.DisplayFormulaBar = True
    ActiveWindow.DisplayWorkbookTabs = True
    modoAdmin = True
    ThisWorkbook.Worksheets("Configurações").Activate
    MsgBox "Modo administrador ativo: telas desprotegidas, abas técnicas e barra de fórmulas visíveis." & vbCrLf & _
           "Clique de novo em 'Modo administrador' para voltar ao modo sistema.", vbInformation, "Modo administrador"
End Sub

Public Sub SairModoAdministrador()
    modoAdmin = False
    AplicarModoSistema
    ThisWorkbook.Worksheets("Configurações").Activate
End Sub

' Ajusta o zoom para a área principal da tela (nome areaTela da aba) caber na janela.
Public Sub AjustarZoom(ByVal Sh As Object)
    Dim area As Range, z As Long, zl As Double, za As Double
    On Error Resume Next
    Set area = Sh.Range("areaTela")
    If area Is Nothing Then Exit Sub
    zl = ActiveWindow.UsableWidth / area.Width
    za = ActiveWindow.UsableHeight / area.Height
    If za < zl Then zl = za
    z = Int(zl * 100) - 1
    If z < 40 Then z = 40
    If z > 150 Then z = 150
    ActiveWindow.Zoom = z
    ActiveWindow.ScrollRow = 1
    ActiveWindow.ScrollColumn = 1
End Sub

' --------------------------------------------------------------------------
' Ajusta o tamanho das séries dos gráficos ao filtro atual (aba Calc).
' --------------------------------------------------------------------------
Public Sub AjustarGraficos()
    Static ocupado As Boolean
    Dim wsV As Worksheet, wsP As Worksheet, wsC As Worksheet
    Dim nM As Long, nS As Long, i As Long

    If ocupado Then Exit Sub
    ocupado = True
    On Error GoTo Sair
    Set wsV = ThisWorkbook.Worksheets("Visão geral")
    Set wsP = ThisWorkbook.Worksheets("Parâmetros")
    Set wsC = ThisWorkbook.Worksheets("Calc")
    nM = Contagem(wsC.Range("O2"))
    nS = Contagem(wsC.Range("V2"))
    For i = 1 To 3
        DefinirSerie wsV, "grfMensal", i, wsC.Range("K2").Resize(nM), wsC.Range("DM2").Offset(0, i - 1).Resize(nM)
    Next i
    For i = 1 To 4
        DefinirSerie wsP, "grfSerie", i, wsC.Range("Q2").Resize(nS), wsC.Range("R2").Offset(0, i - 1).Resize(nS)
    Next i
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
    If InStr(1, s.Formula, valores.Address, vbTextCompare) = 0 Then
        s.Values = valores
        s.XValues = categorias
    End If
End Sub
