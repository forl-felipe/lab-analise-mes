// fxProdutoNome: procura o produto no nome do arquivo (ex.: "001 - PDR - STD - ...", "020 - PDRSTD - ...",
// "123 - CX 58 - PBF MB45 - ..."): pega o primeiro pedaço que começa com PBF ou PDR e o seguinte.
(NomeArquivo as text) as nullable text =>
let
    Pedacos = List.Select(Text.SplitAny(Text.Upper(NomeArquivo), " -_/"), each _ <> ""),
    Pos = List.PositionOf(List.Transform(Pedacos, each Text.StartsWith(_, "PBF") or Text.StartsWith(_, "PDR")), true),
    Bruto = if Pos < 0 then null
            else if Text.Length(Pedacos{Pos}) > 3 then Pedacos{Pos}
            else if Pos + 1 < List.Count(Pedacos) then Pedacos{Pos} & "/" & Pedacos{Pos + 1}
            else null
in
    fxProduto(Bruto)
