// Log: uma linha por arquivo encontrado na pasta (lido da tabela stg_Carga, sem acessar o SharePoint).
// Situação: OK | OK com aviso | Erro | Ignorado | Duplicado.
// Conferência: arquivos na pasta = OK + OK com aviso + Erro + Ignorado + Duplicado;
//              embarques carregados = OK + OK com aviso.
let
    Fonte = Excel.CurrentWorkbook(){[Name = "stg_Carga"]}[Content],
    Tipos = Table.TransformColumnTypes(Fonte, {{"Arquivo", type text}, {"Pasta", type text},
        {"Modificado", type datetime}, {"Situação", type text}, {"Motivo", type text}, {"Navio", type text},
        {"Cliente", type text}, {"Produto", type text}, {"Data", type date}, {"Parâmetro", type text}}),
    Agrupa = Table.Group(Tipos, {"Arquivo", "Pasta", "Modificado", "Situação", "Motivo", "Navio", "Cliente", "Produto", "Data"},
        {{"Parâmetros lidos", each
            if List.Contains({"OK", "OK com aviso"}, [Situação]{0}) then List.NonNullCount([Parâmetro]) else null,
            Int64.Type}}),
    Ordena = Table.Sort(Agrupa, {{"Pasta", Order.Ascending}, {"Arquivo", Order.Ascending}})
in
    Ordena
