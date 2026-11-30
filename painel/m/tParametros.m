// tParametros: tabela de parâmetros da aba Config (tbParametros), uma linha por rótulo aceito.
// O nome padronizado, a unidade e as casas decimais do arredondamento vêm daqui.
let
    Fonte = Excel.CurrentWorkbook(){[Name = "tbParametros"]}[Content],
    Tipos = Table.TransformColumnTypes(Fonte, {
        {"Parâmetro", type text}, {"Rótulos na planilha", type text}, {"Unidade", type text},
        {"Casas decimais", Int64.Type}, {"Ordem", Int64.Type}}, "pt-BR"),
    Validos = Table.SelectRows(Tipos, each [Parâmetro] <> null and Text.Trim([Parâmetro]) <> ""),
    ListaRotulos = Table.AddColumn(Validos, "Rótulo", each
        List.Select(List.Transform(Text.Split([#"Rótulos na planilha"] ?? [Parâmetro], ";"), Text.Trim), each _ <> ""),
        type list),
    UmPorLinha = Table.ExpandListColumn(ListaRotulos, "Rótulo"),
    Chave = Table.AddColumn(UmPorLinha, "Chave", each fxRotulo([Rótulo]), type text),
    Final = Table.Buffer(Table.SelectColumns(Chave, {"Chave", "Parâmetro", "Unidade", "Casas decimais", "Ordem"}))
in
    Final
