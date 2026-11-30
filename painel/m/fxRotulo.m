// fxRotulo: normaliza um rótulo para comparação (maiúsculas, sem espaços e sem ":").
// Ex.: "NAVIO :" -> "NAVIO"; "Lim. Inf." -> "LIM.INF."; "CaO (%)" -> "CAO(%)".
(Valor as any) as text =>
let
    Texto = if Valor = null then "" else try Text.From(Valor, "pt-BR") otherwise "",
    Normal = Text.Upper(Text.Remove(Text.Trim(Texto), {" ", ":"}))
in
    Normal
