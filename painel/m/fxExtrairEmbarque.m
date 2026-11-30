// fxExtrairEmbarque: extrai os dados de UMA planilha de embarque.
// Lê somente duas abas, localizando tudo por RÓTULO (não por posição fixa):
//   - NAVIO: navio ("NAVIO :"), cliente ("CLIENTE :"), produto ("PRODUTO:") e data ("INÍCIO:");
//   - aba cujo nome começa com "Farol" (modelos antigo e novo): a linha de cabeçalho é a que
//     contém "Inf" ou "Lim. Inf."; o rótulo do parâmetro fica na coluna à esquerda, o LSE à direita
//     e o valor duas colunas à direita. A massa é a célula abaixo do rótulo "Carga TMN"/"CARGA (TMN)";
//     massa vazia vira 0 (decisão do usuário em 30/11/2026).
// Devolve uma tabela com uma linha por parâmetro reconhecido. Rótulos sem correspondência em
// tbParametros voltam com Parâmetro = null (viram aviso no Log). Falhas geram erro com o motivo.
// SE O MODELO DA PLANILHA MUDAR, AJUSTE SOMENTE ESTA FUNÇÃO e registre a mudança na aba Instruções.
(Conteudo as binary) as table =>
let
    Livro = Excel.Workbook(Conteudo, null, true),
    Abas = Table.SelectRows(Livro, each [Kind] = "Sheet"),
    AbasNavio = Table.SelectRows(Abas, each fxRotulo([Name]) = "NAVIO"),
    AbasFarol = Table.SelectRows(Abas, each Text.StartsWith(fxRotulo([Name]), "FAROL")),
    Verifica =
        if Table.RowCount(AbasNavio) = 0 then error Error.Record("Modelo", "Aba NAVIO não encontrada")
        else if Table.RowCount(AbasFarol) = 0 then error Error.Record("Modelo", "Aba 'Farol automático' não encontrada")
        else if Table.RowCount(AbasFarol) > 1 then error Error.Record("Modelo", "Mais de uma aba 'Farol automático'")
        else true,

    // Recorta a área útil e troca células com erro (#N/D, #REF! ...) por null
    Recorte = (Tabela as table, Linhas as number, Colunas as number) as list =>
        let
            Cols = List.FirstN(Table.ColumnNames(Tabela), Colunas),
            Parte = Table.SelectColumns(Table.FirstN(Tabela, Linhas), Cols),
            SemErro = Table.ReplaceErrorValues(Parte, List.Transform(Cols, each {_, null}))
        in
            List.Buffer(Table.ToRows(SemErro)),

    // Primeiro valor não vazio à direita do rótulo procurado
    ValorApos = (Linhas as list, Rotulo as text) as any =>
        let
            PorLinha = List.Transform(Linhas, (L) =>
                let
                    P = List.PositionOf(List.Transform(L, fxRotulo), Rotulo)
                in
                    if P < 0 then null
                    else List.First(List.Select(List.Skip(L, P + 1),
                        each _ <> null and Text.Trim(Text.From(_, "pt-BR")) <> ""), null)),
            Achado = List.First(List.Select(PorLinha, each _ <> null), null)
        in
            Achado,

    Navio = if Verifica then Recorte(AbasNavio{0}[Data], 15, 60) else null,
    NavioNome = ValorApos(Navio, "NAVIO"),
    Cliente = ValorApos(Navio, "CLIENTE"),
    Produto = ValorApos(Navio, "PRODUTO"),
    DataInicio = fxData(ValorApos(Navio, "INÍCIO")),
    VerificaCab =
        if NavioNome = null then error Error.Record("Modelo", "Nome do navio não encontrado na aba NAVIO (rótulo 'NAVIO :')")
        else if Produto = null then error Error.Record("Modelo", "Produto não encontrado na aba NAVIO (rótulo 'PRODUTO:')")
        else if DataInicio = null then error Error.Record("Modelo", "Data de início ausente ou inválida na aba NAVIO (rótulo 'INÍCIO:')")
        else true,

    Farol = Recorte(AbasFarol{0}[Data], 60, 30),
    PosCab = List.PositionOf(List.Transform(Farol, (L) =>
        List.ContainsAny(List.Transform(L, fxRotulo), {"INF", "LIM.INF."})), true),
    ColLIE = if PosCab < 0
        then error Error.Record("Modelo", "Cabeçalho de limites ('Inf' ou 'Lim. Inf.') não encontrado na aba Farol")
        else List.PositionOfAny(List.Transform(Farol{PosCab}, fxRotulo), {"INF", "LIM.INF."}),
    VerificaCol = if ColLIE < 1 then error Error.Record("Modelo", "Coluna de rótulos à esquerda de 'Inf' não encontrada") else true,

    // Massa: célula logo abaixo do rótulo que contém "CARGA"
    PosCarga = List.First(List.Select(
        List.Transform({0 .. List.Count(Farol) - 2}, (i) =>
            let C = List.PositionOf(List.Transform(Farol{i}, (v) => Text.Contains(fxRotulo(v), "CARGA")), true)
            in if C < 0 then null else {i, C}),
        each _ <> null), null),
    Massa = if PosCarga = null then 0 else fxNum(Farol{PosCarga{0} + 1}{PosCarga{1}}) ?? 0,

    Linhas = List.Skip(Farol, PosCab + 1),
    Brutas = Table.FromRecords(List.Transform(Linhas, (L) => [
        Rótulo = L{ColLIE - 1}?,
        LIE = fxNum(L{ColLIE}?),
        LSE = fxNum(L{ColLIE + 1}?),
        Valor = fxNum(L{ColLIE + 2}?)
    ]), type table [Rótulo = any, LIE = nullable number, LSE = nullable number, Valor = nullable number]),
    ComRotulo = Table.SelectRows(Brutas, each [Rótulo] <> null and Text.Trim(Text.From([Rótulo], "pt-BR")) <> ""),
    ComChave = Table.AddColumn(ComRotulo, "Chave", each fxRotulo([Rótulo]), type text),
    Juntas = Table.NestedJoin(ComChave, {"Chave"}, tParametros, {"Chave"}, "P", JoinKind.LeftOuter),
    Expande = Table.ExpandTableColumn(Juntas, "P", {"Parâmetro", "Unidade", "Casas decimais", "Ordem"}),
    // Mantém os reconhecidos e os não reconhecidos que trazem algum número (estes viram aviso)
    Uteis = Table.SelectRows(Expande, each [Parâmetro] <> null or [LIE] <> null or [LSE] <> null or [Valor] <> null),
    VerificaParam = if Table.RowCount(Table.SelectRows(Uteis, each [Parâmetro] <> null)) = 0
        then error Error.Record("Modelo", "Nenhum parâmetro reconhecido na aba Farol") else true,
    Cabecalho = Table.AddColumn(
        Table.AddColumn(
            Table.AddColumn(
                Table.AddColumn(
                    Table.AddColumn(Uteis, "Navio", each Text.Trim(Text.From(NavioNome, "pt-BR")), type text),
                "Cliente", each if Cliente = null then null else Text.Trim(Text.From(Cliente, "pt-BR")), type text),
            "Produto", each Text.Trim(Text.From(Produto, "pt-BR")), type text),
        "Data", each DataInicio, type date),
    "Massa", each Massa, type number),
    Final =
        if Verifica and VerificaCab and VerificaCol and VerificaParam
        then Table.Buffer(Table.TransformColumns(
            Table.SelectColumns(Cabecalho, {"Navio", "Cliente", "Produto", "Data", "Massa",
                "Rótulo", "Parâmetro", "Unidade", "Casas decimais", "Ordem", "Valor", "LIE", "LSE"}),
            {{"Rótulo", each Text.Trim(Text.From(_, "pt-BR")), type text}}))
        else error Error.Record("Modelo", "Falha na verificação do modelo")
in
    Final
