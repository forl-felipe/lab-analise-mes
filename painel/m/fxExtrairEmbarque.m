// fxExtrairEmbarque: extrai os dados de UMA planilha de embarque.
// Lê somente duas abas e localiza tudo por RÓTULO (não por posição fixa):
//   - NAVIO: navio ("NAVIO :"), cliente ("CLIENTE :"), produto ("PRODUTO:"), data ("INÍCIO:");
//   - aba cujo nome começa com "Farol" (modelos antigo e novo): a linha de cabeçalho é a que
//     contém "Inf" ou "Lim. Inf."; o rótulo do parâmetro fica na coluna à esquerda, o LSE à direita
//     e o valor duas colunas à direita. A massa é a célula abaixo de "Carga TMN"/"CARGA (TMN)";
//     massa vazia vira 0.
// Buscas de reserva (registradas como aviso no Log):
//   - produto: NAVIO -> aba Farol -> nome do arquivo;
//   - data: INÍCIO -> FIM/FINAL -> nome do arquivo (só datas plausíveis).
// Devolve uma linha por parâmetro; rótulos sem correspondência em tbParametros voltam com
// Parâmetro = null (viram aviso no Log). Falhas de modelo geram erro com Reason = "Modelo".
// SE O MODELO DA PLANILHA MUDAR, AJUSTE SOMENTE ESTA FUNÇÃO e registre a mudança na aba Config.
(Conteudo as binary, NomeArquivo as text) as table =>
let
    Falha = (Mensagem as text) => error Error.Record("Modelo", Mensagem),
    Livro = Excel.Workbook(Conteudo, [UseHeaders = false, DelayTypes = true, InferSheetDimensions = true]),
    Abas = Table.SelectRows(Livro, each [Kind] = "Sheet"),
    AbasNavio = Table.SelectRows(Abas, each fxRotulo([Name]) = "NAVIO"),
    AbasFarol = Table.SelectRows(Abas, each Text.StartsWith(fxRotulo([Name]), "FAROL")),
    Verifica =
        if Table.RowCount(AbasNavio) = 0 then Falha("Aba NAVIO não encontrada")
        else if Table.RowCount(AbasFarol) = 0 then Falha("Aba 'Farol automático' não encontrada")
        else if Table.RowCount(AbasFarol) > 1 then Falha("Mais de uma aba 'Farol automático'")
        else true,

    // Recorta a área útil e troca células com erro (#N/D, #REF! ...) por null
    Recorte = (Tabela as table, Linhas as number, Colunas as number) as list =>
        let
            Cols = List.FirstN(Table.ColumnNames(Tabela), Colunas),
            Parte = Table.SelectColumns(Table.FirstN(Tabela, Linhas), Cols),
            SemErro = Table.ReplaceErrorValues(Parte, List.Transform(Cols, each {_, null}))
        in
            List.Buffer(Table.ToRows(SemErro)),

    Vazio = (v) => v = null or Text.Trim(Text.From(v, "pt-BR")) = "",
    EhRotulo = (v) => v is text and Text.EndsWith(Text.Trim(v), ":"),

    // Primeiro valor não vazio à direita do rótulo, parando no próximo rótulo (texto terminado em ":")
    ValorApos = (Linhas as list, Rotulos as list) as any =>
        let
            PorLinha = List.Transform(Linhas, (L) =>
                let
                    P = List.PositionOfAny(List.Transform(L, fxRotulo), Rotulos)
                in
                    if P < 0 then null
                    else List.First(List.Select(
                        List.FirstN(List.Skip(L, P + 1), each not EhRotulo(_)),
                        each not Vazio(_)), null)),
            Achado = List.First(List.Select(PorLinha, each _ <> null), null)
        in
            Achado,

    Navio = if Verifica then Recorte(AbasNavio{0}[Data], 15, 60) else null,
    NavioNome = ValorApos(Navio, {"NAVIO"}),
    Cliente = ValorApos(Navio, {"CLIENTE"}),

    Farol = Recorte(AbasFarol{0}[Data], 60, 30),

    // Valor logo abaixo de um rótulo da aba Farol (ex.: "PRODUTO" e "CARGA (TMN)" no modelo novo).
    // Exato = true exige o rótulo inteiro (evita o título "... LIMITES DE PRODUTO").
    Abaixo = (Contem as text, Exato as logical) as any =>
        let
            Confere = (v) => if Exato then fxRotulo(v) = Contem else Text.Contains(fxRotulo(v), Contem),
            Pos = List.First(List.Select(
                List.Transform({0 .. List.Count(Farol) - 2}, (i) =>
                    let C = List.PositionOf(List.Transform(Farol{i}, Confere), true)
                    in if C < 0 then null else {i, C}),
                each _ <> null), null)
        in
            if Pos = null then null else Farol{Pos{0} + 1}{Pos{1}},

    // Produto: NAVIO -> Farol (modelo novo: abaixo de "PRODUTO"; antigo: texto "Produto: X Indicadores") -> nome
    ProdutoNavio = fxProduto(ValorApos(Navio, {"PRODUTO"})),
    TextoAntigo = List.First(List.Select(List.Combine(Farol), each _ is text and Text.StartsWith(fxRotulo(_), "PRODUTO")
        and Text.Contains(Text.Upper(_), "INDICADORES")), null),
    ProdutoFarol =
        let
            Novo = fxProduto(Abaixo("PRODUTO", true)),
            Antigo = if TextoAntigo = null then null
                     else fxProduto(Text.BetweenDelimiters(Text.Upper(TextoAntigo), "PRODUTO:", "INDICADORES"))
        in
            Novo ?? Antigo,
    ProdutoNome = fxProdutoNome(NomeArquivo),
    Produto = ProdutoNavio ?? ProdutoFarol ?? ProdutoNome,
    AvisoProduto = if ProdutoNavio <> null then null
                   else if ProdutoFarol <> null then "produto lido da aba Farol"
                   else if ProdutoNome <> null then "produto lido do nome do arquivo" else null,

    // Data: INÍCIO -> FIM/FINAL -> nome do arquivo
    DataInicio = fxData(ValorApos(Navio, {"INÍCIO", "INICIO"})),
    DataFim = fxData(ValorApos(Navio, {"FIM", "FINAL"})),
    DataNome = fxDataNome(NomeArquivo),
    DataEmbarque = DataInicio ?? DataFim ?? DataNome,
    AvisoData = if DataInicio <> null then null
                else if DataFim <> null then "data de início ausente: usada a data de fim"
                else if DataNome <> null then "data de início ausente: usada a data do nome do arquivo" else null,

    VerificaCab =
        if NavioNome = null then Falha("Nome do navio não encontrado na aba NAVIO (rótulo 'NAVIO :')")
        else if Produto = null then Falha("Produto não encontrado (aba NAVIO, aba Farol e nome do arquivo)")
        else if DataEmbarque = null then Falha("Data não encontrada (INÍCIO, FIM/FINAL e nome do arquivo)")
        else true,

    PosCab = List.PositionOf(List.Transform(Farol, (L) =>
        List.ContainsAny(List.Transform(L, fxRotulo), {"INF", "LIM.INF."})), true),
    ColLIE = if PosCab < 0
        then Falha("Cabeçalho de limites ('Inf' ou 'Lim. Inf.') não encontrado na aba Farol")
        else List.PositionOfAny(List.Transform(Farol{PosCab}, fxRotulo), {"INF", "LIM.INF."}),
    VerificaCol = if ColLIE < 1 then Falha("Coluna de rótulos à esquerda de 'Inf' não encontrada") else true,

    Massa = fxNum(Abaixo("CARGA", false)) ?? 0,

    Linhas = List.Skip(Farol, PosCab + 1),
    Brutas = Table.FromRecords(List.Transform(Linhas, (L) => [
        Rótulo = L{ColLIE - 1}?,
        LIE = fxNum(L{ColLIE}?),
        LSE = fxNum(L{ColLIE + 1}?),
        Valor = fxNum(L{ColLIE + 2}?)
    ]), type table [Rótulo = any, LIE = nullable number, LSE = nullable number, Valor = nullable number]),
    ComRotulo = Table.SelectRows(Brutas, each not Vazio([Rótulo])),
    ComChave = Table.AddColumn(ComRotulo, "Chave", each fxRotulo([Rótulo]), type text),
    Juntas = Table.NestedJoin(ComChave, {"Chave"}, tParametros, {"Chave"}, "P", JoinKind.LeftOuter),
    Expande = Table.ExpandTableColumn(Juntas, "P", {"Parâmetro", "Unidade", "Casas decimais", "Ordem"}),
    // Mantém os reconhecidos e os não reconhecidos que trazem algum número (estes viram aviso)
    Uteis = Table.SelectRows(Expande, each [Parâmetro] <> null or [LIE] <> null or [LSE] <> null or [Valor] <> null),
    VerificaParam = if Table.RowCount(Table.SelectRows(Uteis, each [Parâmetro] <> null)) = 0
        then Falha("Nenhum parâmetro reconhecido na aba Farol") else true,

    Avisos = Text.Combine(List.RemoveNulls({AvisoProduto, AvisoData}), "; "),
    Cabecalho = Table.AddColumn(Uteis, "Cab", each [
        Navio = Text.Trim(Text.From(NavioNome, "pt-BR")),
        Cliente = if Vazio(Cliente) then "NÃO INFORMADO" else Text.Upper(Text.Trim(Text.From(Cliente, "pt-BR"))),
        Produto = Produto,
        Data = DataEmbarque,
        Massa = Massa,
        Aviso = if Avisos = "" then null else Avisos]),
    ComCab = Table.ExpandRecordColumn(Cabecalho, "Cab", {"Navio", "Cliente", "Produto", "Data", "Massa", "Aviso"}),
    Final =
        if Verifica and VerificaCab and VerificaCol and VerificaParam
        then Table.Buffer(Table.TransformColumns(
            Table.SelectColumns(ComCab, {"Navio", "Cliente", "Produto", "Data", "Massa", "Aviso",
                "Rótulo", "Parâmetro", "Unidade", "Casas decimais", "Ordem", "Valor", "LIE", "LSE"}),
            {{"Rótulo", each Text.Trim(Text.From(_, "pt-BR")), type text}}))
        else Falha("Falha na verificação do modelo")
in
    Final
