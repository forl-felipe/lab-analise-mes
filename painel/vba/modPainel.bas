Attribute VB_Name = "modPainel"
' ==========================================================================
' Painel Gerencial de Qualidade dos Embarques - LCE Ubu
' Módulo principal: atualização dos dados, exportação do Painel em PDF,
' segmentação de dados (seleção múltipla de navios) e limpeza de filtros.
' Nenhum endereço de SharePoint fica neste código: a origem dos dados é
' lida pelo Power Query nas células nomeadas da aba Config.
' ==========================================================================
Option Explicit

Private Const ABA_PAINEL As String = "Painel"
Private Const ABA_DADOS As String = "Dados"
Private Const ABA_LOG As String = "Log"
Private Const TAB_EMBARQUES As String = "dEmbarque"
Private Const TAB_LOG As String = "tbLog"
Private Const CACHE_NAVIO As String = "SegNavio"

' --------------------------------------------------------------------------
' Botão "Atualizar dados": atualiza todas as consultas, uma por vez (sem
' segundo plano, para que um erro seja percebido aqui), recalcula a pasta,
' registra a data e hora da última atualização e mostra o resumo do Log.
' --------------------------------------------------------------------------
Public Sub AtualizarDados()
    Dim ws As Worksheet
    Dim lo As ListObject
    Dim etapa As String
    Dim resumo As String
    Dim calcAnterior As XlCalculation

    On Error GoTo Falha
    calcAnterior = Application.Calculation
    Application.ScreenUpdating = False
    Application.Cursor = xlWait
    Application.StatusBar = "Atualizando dados dos embarques. Aguarde..."

    ' Atualiza cada tabela carregada pelo Power Query (Log, fEmbarque, dEmbarque)
    For Each ws In ThisWorkbook.Worksheets
        For Each lo In ws.ListObjects
            If lo.SourceType = xlSrcQuery Then
                etapa = "tabela " & lo.Name
                Application.StatusBar = "Atualizando " & lo.Name & "..."
                ' Sem segundo plano, para que um erro seja capturado nesta macro
                lo.QueryTable.BackgroundQuery = False
                lo.QueryTable.Refresh BackgroundQuery:=False
            End If
        Next lo
    Next ws

    etapa = "recalcular"
    Application.CalculateFull
    ThisWorkbook.Names("cfgUltimaAtualizacao").RefersToRange.Value = Now

    etapa = "segmentação de navios"
    GarantirSegmentacaoNavio

    resumo = ResumoLog()
    GoTo Sair

Falha:
    resumo = ""
    MsgBox "Não foi possível concluir a atualização." & vbCrLf & vbCrLf & _
           "Etapa: " & etapa & vbCrLf & _
           "Erro " & Err.Number & ": " & Err.Description & vbCrLf & vbCrLf & _
           "Verifique a conexão com o SharePoint, o endereço na aba Config e a aba Log. " & _
           "Veja a aba Instruções, item 'Problemas comuns'.", vbExclamation, "Atualizar dados"

Sair:
    Application.StatusBar = False
    Application.Cursor = xlDefault
    Application.ScreenUpdating = True
    Application.Calculation = calcAnterior
    If resumo <> "" Then MsgBox resumo, vbInformation, "Atualizar dados"
End Sub

' Monta o texto de resumo a partir da tabela de Log (contagem por situação).
Private Function ResumoLog() As String
    Dim lo As ListObject
    Dim rg As Range
    Dim nOk As Long, nAviso As Long, nErro As Long, nIgn As Long, nDup As Long, nTotal As Long
    Dim txt As String

    Set lo = ThisWorkbook.Worksheets(ABA_LOG).ListObjects(TAB_LOG)
    Set rg = lo.ListColumns("Situação").DataBodyRange
    If Not rg Is Nothing Then
        nOk = Application.WorksheetFunction.CountIf(rg, "OK")
        nAviso = Application.WorksheetFunction.CountIf(rg, "OK com aviso")
        nErro = Application.WorksheetFunction.CountIf(rg, "Erro")
        nIgn = Application.WorksheetFunction.CountIf(rg, "Ignorado")
        nDup = Application.WorksheetFunction.CountIf(rg, "Duplicado")
    End If
    nTotal = nOk + nAviso + nErro + nIgn + nDup

    txt = "Atualização concluída em " & Format(Now, "dd/mm/yyyy hh:nn") & "." & vbCrLf & vbCrLf & _
          "Arquivos na pasta: " & nTotal & vbCrLf & _
          "  Embarques carregados: " & (nOk + nAviso) & IIf(nAviso > 0, " (" & nAviso & " com aviso)", "") & vbCrLf & _
          "  Com erro: " & nErro & vbCrLf & _
          "  Duplicados (não contados): " & nDup & vbCrLf & _
          "  Ignorados (temporários ou outro formato): " & nIgn
    If nErro + nAviso + nDup > 0 Then
        txt = txt & vbCrLf & vbCrLf & "Confira os detalhes na aba Log."
    End If
    ResumoLog = txt
End Function

' --------------------------------------------------------------------------
' Botão "Exportar PDF": exporta a aba Painel em uma folha A4 paisagem.
' --------------------------------------------------------------------------
Public Sub ExportarPDF()
    Dim ws As Worksheet
    Dim arquivo As Variant
    Dim sugestao As String

    On Error GoTo Falha
    Set ws = ThisWorkbook.Worksheets(ABA_PAINEL)
    sugestao = "Painel_Qualidade_Embarques_" & Format(Now, "yyyy-mm-dd_hhnn") & ".pdf"
    arquivo = Application.GetSaveAsFilename(InitialFileName:=sugestao, _
              FileFilter:="Arquivo PDF (*.pdf), *.pdf", Title:="Salvar o Painel em PDF")
    If VarType(arquivo) = vbBoolean Then Exit Sub   ' usuário cancelou

    Application.ScreenUpdating = False
    ' Garante A4 paisagem em uma única página
    With ws.PageSetup
        .Orientation = xlLandscape
        .PaperSize = xlPaperA4
        .Zoom = False
        .FitToPagesWide = 1
        .FitToPagesTall = 1
        .CenterHorizontally = True
    End With
    ws.ExportAsFixedFormat Type:=xlTypePDF, Filename:=CStr(arquivo), _
        Quality:=xlQualityStandard, IncludeDocProperties:=True, _
        IgnorePrintAreas:=False, OpenAfterPublish:=True
    Application.ScreenUpdating = True
    Exit Sub

Falha:
    Application.ScreenUpdating = True
    MsgBox "Não foi possível exportar o PDF." & vbCrLf & _
           "Erro " & Err.Number & ": " & Err.Description & vbCrLf & vbCrLf & _
           "Se o arquivo estiver aberto em outro programa, feche-o e tente de novo.", _
           vbExclamation, "Exportar PDF"
End Sub

' --------------------------------------------------------------------------
' Cria, se ainda não existir, a segmentação de dados "Navio" (seleção
' múltipla) ligada à tabela dEmbarque, na área reservada do Painel.
' --------------------------------------------------------------------------
Public Sub GarantirSegmentacaoNavio()
    Dim sc As SlicerCache
    Dim lo As ListObject
    Dim area As Range

    ' Já existe? Então não faz nada.
    On Error Resume Next
    Set sc = ThisWorkbook.SlicerCaches(CACHE_NAVIO)
    On Error GoTo Falha
    If Not sc Is Nothing Then Exit Sub

    Set lo = ThisWorkbook.Worksheets(ABA_DADOS).ListObjects(TAB_EMBARQUES)
    Set area = ThisWorkbook.Names("areaSegNavio").RefersToRange
    Set sc = ThisWorkbook.SlicerCaches.Add2(lo, "Navio", CACHE_NAVIO)
    With sc.Slicers.Add(ThisWorkbook.Worksheets(ABA_PAINEL), , "SegNavioPainel", "Navio (seleção múltipla)", _
                        area.Top, area.Left, area.Width, area.Height)
        .NumberOfColumns = 1
        .RowHeight = 15
    End With
    sc.CrossFilterType = xlSlicerNoCrossFilter
    Exit Sub

Falha:
    ' Não interrompe o uso do painel: sem a segmentação, todos os navios entram.
    Debug.Print "Segmentação de navios não criada: " & Err.Description
End Sub

' --------------------------------------------------------------------------
' Botão "Limpar filtros": volta o Painel para todo o período, todos os
' produtos e todos os navios.
' --------------------------------------------------------------------------
Public Sub LimparFiltros()
    Dim sc As SlicerCache

    On Error GoTo Falha
    ThisWorkbook.Names("fDataIniEntrada").RefersToRange.ClearContents
    ThisWorkbook.Names("fDataFimEntrada").RefersToRange.ClearContents
    ThisWorkbook.Names("fProduto").RefersToRange.Value = "Todos"
    On Error Resume Next
    Set sc = ThisWorkbook.SlicerCaches(CACHE_NAVIO)
    On Error GoTo Falha
    If Not sc Is Nothing Then sc.ClearManualFilter
    Exit Sub

Falha:
    MsgBox "Não foi possível limpar os filtros: " & Err.Description, vbExclamation, "Limpar filtros"
End Sub
