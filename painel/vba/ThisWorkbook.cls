' ==========================================================================
' EstaPastaDeTrabalho: ao abrir, garante a segmentação de navios no Painel
' e ajusta os gráficos ao filtro atual.
' Não atualiza os dados automaticamente (use o botão "Atualizar dados").
' ==========================================================================
Option Explicit

Private Sub Workbook_Open()
    On Error Resume Next
    GarantirSegmentacaoNavio
    AjustarGraficos
End Sub
