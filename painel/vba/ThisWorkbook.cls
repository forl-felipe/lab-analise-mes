' ==========================================================================
' EstaPastaDeTrabalho: modo sistema ao abrir, filtros sincronizados entre as
' telas, zoom ajustado à janela e Excel restaurado ao fechar.
' ==========================================================================
Option Explicit

Private Sub Workbook_Open()
    On Error Resume Next
    Application.EnableEvents = False
    AplicarModoSistema
    LimparFiltros
    ThisWorkbook.Worksheets("Visão geral").Activate
    AjustarZoom ActiveSheet
    Application.EnableEvents = True
End Sub

Private Sub Workbook_BeforeClose(Cancel As Boolean)
    RestaurarExcel
End Sub

Private Sub Workbook_WindowActivate(ByVal Wn As Window)
    On Error Resume Next
    If Not modoAdmin Then Application.DisplayFormulaBar = False
End Sub

Private Sub Workbook_WindowDeactivate(ByVal Wn As Window)
    RestaurarExcel
End Sub

Private Sub Workbook_SheetActivate(ByVal Sh As Object)
    AjustarZoom Sh
End Sub

Private Sub Workbook_SheetChange(ByVal Sh As Object, ByVal Target As Range)
    On Error Resume Next
    SincronizarFiltros Sh, Target
    AjustarGraficos
End Sub
