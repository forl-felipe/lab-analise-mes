// Log: uma linha por arquivo encontrado na pasta, com a situação da leitura (R8).
// Situação: OK | OK com aviso | Erro | Ignorado | Duplicado.
// Conferência (RF2): arquivos na pasta = OK + OK com aviso + Erro + Ignorado + Duplicado;
//                    embarques carregados = OK + OK com aviso.
let
    Fonte = Leitura,
    Parametros = Table.AddColumn(Fonte, "Parâmetros lidos", each
        if [Dados] = null then null else Table.RowCount(Table.SelectRows([Dados], each [Parâmetro] <> null)), Int64.Type),
    Colunas = Table.SelectColumns(Parametros,
        {"Arquivo", "Modificado", "SituaçãoFinal", "MotivoFinal", "Navio", "Produto", "Data", "Parâmetros lidos"}),
    Renomeia = Table.RenameColumns(Colunas, {{"SituaçãoFinal", "Situação"}, {"MotivoFinal", "Motivo"}}),
    Tipos = Table.TransformColumnTypes(Renomeia, {{"Arquivo", type text}, {"Modificado", type datetime},
        {"Situação", type text}, {"Motivo", type text}, {"Navio", type text}, {"Produto", type text}, {"Data", type date}}),
    Ordena = Table.Sort(Tipos, {{"Arquivo", Order.Ascending}})
in
    Ordena
