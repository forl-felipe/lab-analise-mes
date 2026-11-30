// fxCfg: lê o valor de uma célula nomeada da aba Config (ex.: "cfgSite").
// Devolve null quando o nome não existe ou a célula está vazia.
(Nome as text) as any =>
let
    Item = Excel.CurrentWorkbook(){[Name = Nome]}?,
    Valor = if Item = null then null else Item[Content]{0}?[Column1]?,
    Limpo = if Valor is text and Text.Trim(Valor) = "" then null else Valor
in
    Limpo
