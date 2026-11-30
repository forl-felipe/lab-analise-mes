// Carga: LÊ OS ARQUIVOS UMA ÚNICA VEZ. Aplica fxExtrairEmbarque a cada planilha .xlsx (R8: um
// arquivo com problema é registrado e não interrompe os demais), marca duplicados (R7) e devolve
// uma tabela achatada: uma linha por parâmetro dos embarques lidos e uma linha por arquivo
// ignorado, com erro ou duplicado. A macro carrega esta consulta na tabela stg_Carga (aba Carga),
// e as consultas Log, fEmbarque e dEmbarque partem dela, sem ler o SharePoint de novo.
// Duplicado: mesmo navio + produto + data; fica o arquivo modificado mais recentemente.
let
    Fonte = Arquivos,
    Tenta = Table.AddColumn(Fonte, "Resultado", each
        if [Tipo] = "Planilha" then try fxExtrairEmbarque([Content], [Arquivo]) else null),
    SemConteudo = Table.RemoveColumns(Tenta, {"Content"}),
    Dados = Table.AddColumn(SemConteudo, "Dados", each
        if [Resultado] = null or [Resultado][HasError] then null else [Resultado][Value]),
    Situacao = Table.AddColumn(Dados, "Situação", each
        if [Tipo] = "Temporário" or [Tipo] = "Outro formato" then "Ignorado"
        else if [Dados] = null then "Erro"
        else if [Dados]{0}[Aviso] <> null or Table.RowCount(Table.SelectRows([Dados], each [Parâmetro] = null)) > 0
            then "OK com aviso"
        else "OK", type text),
    Motivo = Table.AddColumn(Situacao, "Motivo", each
        if [Tipo] = "Temporário" then "Arquivo temporário do Excel (~$)"
        else if [Tipo] = "Outro formato" then "Formato diferente de .xlsx"
        else if [Situação] = "Erro" then
            (if [Resultado][Error][Reason] = "Modelo" then [Resultado][Error][Message]
             else "Arquivo corrompido, aberto ou ilegível (" & ([Resultado][Error][Message] ?? "sem detalhe") & ")")
        else if [Situação] = "OK com aviso" then
            Text.Combine(List.RemoveNulls({
                [Dados]{0}[Aviso],
                let N = Table.SelectRows([Dados], each [Parâmetro] = null)[Rótulo]
                in if List.IsEmpty(N) then null else "rótulo não mapeado em tbParametros: " & Text.Combine(N, ", ")}), "; ")
        else null, type text),
    Cab = Table.AddColumn(Motivo, "Cab", each
        if [Dados] = null then [Navio = null, Cliente = null, Produto = null, Data = null, Massa = null]
        else [Navio = [Dados]{0}[Navio], Cliente = [Dados]{0}[Cliente], Produto = [Dados]{0}[Produto],
              Data = [Dados]{0}[Data], Massa = [Dados]{0}[Massa]]),
    ExpandeCab = Table.ExpandRecordColumn(Cab, "Cab", {"Navio", "Cliente", "Produto", "Data", "Massa"}),
    Chave = Table.AddColumn(ExpandeCab, "IdEmbarque", each
        if [Dados] = null then null
        else Text.Upper([Navio]) & "|" & Text.Upper([Produto]) & "|" & Date.ToText([Data], [Format = "yyyy-MM-dd"]),
        type text),
    Buffer = Table.Buffer(Table.RemoveColumns(Chave, {"Resultado"})),
    // R7: dentro de cada grupo (mesmo IdEmbarque), posição 1 = arquivo mantido (modificado mais recente)
    Agrupa = Table.Group(Buffer, {"IdEmbarque"}, {{"G", (T) =>
        let
            Ordenada = Table.Sort(T, {{"Modificado", Order.Descending}, {"Arquivo", Order.Ascending}}),
            ComPos = Table.AddIndexColumn(Ordenada, "Pos", 1, 1),
            Primeiro = Ordenada{0}[Arquivo]
        in
            Table.AddColumn(ComPos, "ArquivoMantido", each Primeiro, type text), type table}}),
    Juntos = Table.Combine(Agrupa[G]),
    SituacaoFinal = Table.AddColumn(Juntos, "SituaçãoFinal", each
        if [IdEmbarque] <> null and [Pos] > 1 then "Duplicado" else [Situação], type text),
    MotivoFinal = Table.AddColumn(SituacaoFinal, "MotivoFinal", each
        if [SituaçãoFinal] = "Duplicado"
        then "Mesmo embarque (navio + produto + data) do arquivo '" & [ArquivoMantido] & "'; não contado"
        else [Motivo], type text),
    ColsLinha = {"Rótulo", "Parâmetro", "Unidade", "Casas decimais", "Ordem", "Valor", "LIE", "LSE"},
    Linhas = Table.AddColumn(MotivoFinal, "Linhas", each
        if [Dados] <> null and [SituaçãoFinal] <> "Duplicado" then Table.SelectColumns([Dados], ColsLinha)
        else #table(ColsLinha, {List.Repeat({null}, List.Count(ColsLinha))})),
    Base = Table.SelectColumns(Linhas, {"Arquivo", "Pasta", "Modificado", "SituaçãoFinal", "MotivoFinal",
        "IdEmbarque", "Navio", "Cliente", "Produto", "Data", "Massa", "Linhas"}),
    Expande = Table.ExpandTableColumn(Base, "Linhas", ColsLinha),
    Renomeia = Table.RenameColumns(Expande, {{"SituaçãoFinal", "Situação"}, {"MotivoFinal", "Motivo"}}),
    Tipos = Table.TransformColumnTypes(Renomeia, {{"Arquivo", type text}, {"Pasta", type text},
        {"Modificado", type datetime}, {"Situação", type text}, {"Motivo", type text}, {"IdEmbarque", type text},
        {"Navio", type text}, {"Cliente", type text}, {"Produto", type text}, {"Data", type date},
        {"Massa", type number}, {"Rótulo", type text}, {"Parâmetro", type text}, {"Unidade", type text},
        {"Casas decimais", Int64.Type}, {"Ordem", Int64.Type}, {"Valor", type number}, {"LIE", type number},
        {"LSE", type number}})
in
    Tipos
