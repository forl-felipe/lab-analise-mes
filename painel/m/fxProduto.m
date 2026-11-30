// fxProduto: padroniza o nome do produto ("PDR - STD" -> "PDR/STD", "pbf/mb45" -> "PBF/MB45",
// "PDRSTD" -> "PDR/STD"). Devolve null para vazio ou para rótulos (texto terminado em ":").
(Valor as any) as nullable text =>
let
    Texto = if Valor = null then "" else Text.Upper(Text.Trim(Text.From(Valor, "pt-BR"))),
    Partes = List.Select(Text.SplitAny(Texto, " /-_"), each _ <> ""),
    Unico = if List.Count(Partes) = 1 and Text.Length(Partes{0}) > 3
                and List.Contains({"PBF", "PDR"}, Text.Start(Partes{0}, 3))
            then {Text.Start(Partes{0}, 3), Text.Middle(Partes{0}, 3)} else Partes,
    Resultado =
        if Texto = "" or Text.EndsWith(Texto, ":") or List.Count(Unico) = 0 then null
        else if List.Count(Unico) = 1 then Unico{0}
        else Unico{0} & "/" & Unico{1} & (if List.Count(Unico) > 2 then " " & Text.Combine(List.Skip(Unico, 2), " ") else "")
in
    Resultado
