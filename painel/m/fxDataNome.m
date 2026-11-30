// fxDataNome: procura uma data no nome do arquivo (ex.: "... - 02-01-2026.xlsx", "... 05.03.2026.xlsx").
// Usada somente quando a aba NAVIO não tem data de início nem de fim válidas.
(NomeArquivo as text) as nullable date =>
let
    SemExtensao = Text.BeforeDelimiter(NomeArquivo, ".", {0, RelativePosition.FromEnd}),
    Pedacos = List.Select(Text.SplitAny(SemExtensao, " _"), each _ <> ""),
    Datas = List.RemoveNulls(List.Transform(Pedacos, each if List.Count(Text.SplitAny(_, "/.-")) = 3 then fxData(_) else null))
in
    List.Last(Datas, null)
