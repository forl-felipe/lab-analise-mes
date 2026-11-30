// fEmbarque: tabela fato em formato longo, uma linha por embarque e parâmetro.
// Regras aplicadas:
//   R2  ValorComparado = valor arredondado com as casas decimais de tbParametros
//       (arredondamento comercial: 0,5 sobe; decisão do usuário em 30/11/2026).
//       Sem casas definidas, compara o valor como registrado.
//   R1  Status: "Sem especificação" (sem LIE e sem LSE) | "Sem resultado" (valor ausente) |
//       "Fora" (abaixo do LIE ou acima do LSE) | "Dentro" (LIE <= valor <= LSE; igual ao limite é Dentro).
//   R5  Afastamento = ValorComparado - limite violado (negativo abaixo do LIE, positivo acima do LSE).
let
    // Parte da tabela stg_Carga (carregada pela consulta Carga), sem acessar o SharePoint
    Fonte = Excel.CurrentWorkbook(){[Name = "stg_Carga"]}[Content],
    Tipos0 = Table.TransformColumnTypes(Fonte, {{"Arquivo", type text}, {"Situação", type text},
        {"IdEmbarque", type text}, {"Navio", type text}, {"Cliente", type text}, {"Produto", type text},
        {"Data", type date}, {"Massa", type number}, {"Parâmetro", type text}, {"Unidade", type text},
        {"Casas decimais", Int64.Type}, {"Ordem", Int64.Type}, {"Valor", type number}, {"LIE", type number},
        {"LSE", type number}}),
    Reconhecidos = Table.SelectRows(Tipos0, each ([Situação] = "OK" or [Situação] = "OK com aviso") and [Parâmetro] <> null),
    Arred = Table.AddColumn(Reconhecidos, "ValorComparado", each
        if [Valor] = null then null
        else if [Casas decimais] = null then [Valor]
        else Number.Round(Decimal.From([Valor]), [Casas decimais], RoundingMode.AwayFromZero), type number),
    Status = Table.AddColumn(Arred, "Status", each
        if [LIE] = null and [LSE] = null then "Sem especificação"
        else if [Valor] = null then "Sem resultado"
        else if [LIE] <> null and [ValorComparado] < [LIE] then "Fora"
        else if [LSE] <> null and [ValorComparado] > [LSE] then "Fora"
        else "Dentro", type text),
    Limite = Table.AddColumn(Status, "LimiteViolado", each
        if [Status] <> "Fora" then null
        else if [LIE] <> null and [ValorComparado] < [LIE] then "LIE" else "LSE", type text),
    Afast = Table.AddColumn(Limite, "Afastamento", each
        if [LimiteViolado] = "LIE" then Number.Round(Decimal.From([ValorComparado] - [LIE]), 6)
        else if [LimiteViolado] = "LSE" then Number.Round(Decimal.From([ValorComparado] - [LSE]), 6)
        else null, type number),
    Colunas = Table.SelectColumns(Afast, {"IdEmbarque", "Arquivo", "Navio", "Cliente", "Produto", "Data", "Massa",
        "Parâmetro", "Unidade", "Ordem", "Valor", "Casas decimais", "ValorComparado", "LIE", "LSE",
        "Status", "LimiteViolado", "Afastamento"}),
    Tipos = Table.TransformColumnTypes(Colunas, {{"IdEmbarque", type text}, {"Arquivo", type text}, {"Navio", type text},
        {"Cliente", type text}, {"Produto", type text}, {"Data", type date}, {"Massa", type number},
        {"Parâmetro", type text}, {"Unidade", type text}, {"Ordem", Int64.Type}, {"Valor", type number},
        {"Casas decimais", Int64.Type}, {"ValorComparado", type number}, {"LIE", type number}, {"LSE", type number},
        {"Status", type text}, {"LimiteViolado", type text}, {"Afastamento", type number}}),
    Ordena = Table.Sort(Tipos, {{"Data", Order.Ascending}, {"Navio", Order.Ascending}, {"Ordem", Order.Ascending}})
in
    Ordena
