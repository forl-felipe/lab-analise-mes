// Leitura: aplica fxExtrairEmbarque a cada planilha .xlsx da pasta (R8: um arquivo com problema
// é registrado e não interrompe a carga dos demais) e marca duplicados (R7).
// Critério de duplicado: mesmo navio + produto + data de início. Mantém o arquivo modificado
// mais recentemente; os demais ficam com Situação = "Duplicado" e não entram nos cálculos.
let
    Fonte = Arquivos,
    Tenta = Table.AddColumn(Fonte, "Resultado", each
        if [Tipo] = "Planilha" then try fxExtrairEmbarque([Content]) else null),
    SemConteudo = Table.RemoveColumns(Tenta, {"Content"}),
    Situacao = Table.AddColumn(SemConteudo, "Situação", each
        if [Tipo] = "Temporário" then "Ignorado"
        else if [Tipo] = "Outro formato" then "Ignorado"
        else if [Resultado][HasError] then "Erro"
        else if Table.RowCount(Table.SelectRows([Resultado][Value], each [Parâmetro] = null)) > 0
            then "OK com aviso"
        else "OK", type text),
    // Erros com Reason "Modelo" são verificações da fxExtrairEmbarque; os demais vêm do próprio Excel/arquivo
    Motivo = Table.AddColumn(Situacao, "Motivo", each
        if [Tipo] = "Temporário" then "Arquivo temporário do Excel (~$)"
        else if [Tipo] = "Outro formato" then "Formato diferente de .xlsx"
        else if [Situação] = "Erro" then
            (if [Resultado][Error][Reason] = "Modelo" then [Resultado][Error][Message]
             else "Arquivo corrompido, aberto ou ilegível (" & ([Resultado][Error][Message] ?? "sem detalhe") & ")")
        else if [Situação] = "OK com aviso" then
            "Rótulo não mapeado em tbParametros: " & Text.Combine(
                Table.SelectRows([Resultado][Value], each [Parâmetro] = null)[Rótulo], "; ")
        else null, type text),
    Dados = Table.AddColumn(Motivo, "Dados", each
        if [Situação] = "OK" or [Situação] = "OK com aviso" then [Resultado][Value] else null),
    Info = Table.AddColumn(Dados, "Cab", each
        if [Dados] = null then [Navio = null, Produto = null, Data = null]
        else [Navio = [Dados]{0}[Navio], Produto = [Dados]{0}[Produto], Data = [Dados]{0}[Data]]),
    Expande = Table.ExpandRecordColumn(Info, "Cab", {"Navio", "Produto", "Data"}),
    Chave = Table.AddColumn(Expande, "IdEmbarque", each
        if [Dados] = null then null
        else Text.Upper([Navio]) & "|" & Text.Upper([Produto]) & "|" & Date.ToText([Data], [Format = "yyyy-MM-dd"]),
        type text),
    Buffer = Table.Buffer(Chave),
    // R7: dentro de cada grupo (mesmo IdEmbarque), posição 1 = arquivo mantido (modificado mais recente)
    Agrupa = Table.Group(Buffer, {"IdEmbarque"}, {{"G", (T) =>
        let
            Ordenada = Table.Sort(T, {{"Modificado", Order.Descending}, {"Arquivo", Order.Ascending}}),
            ComPos = Table.AddIndexColumn(Ordenada, "Pos", 1, 1),
            Primeiro = Ordenada{0}[Arquivo]
        in
            Table.AddColumn(ComPos, "ArquivoMantido", each Primeiro, type text), type table}}),
    Mantido = Table.Combine(Agrupa[G]),
    SituacaoFinal = Table.AddColumn(Mantido, "SituaçãoFinal", each
        if [IdEmbarque] <> null and [Pos] > 1 then "Duplicado" else [Situação], type text),
    MotivoFinal = Table.AddColumn(SituacaoFinal, "MotivoFinal", each
        if [SituaçãoFinal] = "Duplicado"
        then "Mesmo embarque (navio + produto + data) do arquivo '" & [ArquivoMantido] & "'; não contado"
        else [Motivo], type text),
    Final = Table.Buffer(Table.SelectColumns(MotivoFinal,
        {"Arquivo", "Modificado", "SituaçãoFinal", "MotivoFinal", "Navio", "Produto", "Data", "IdEmbarque", "Dados"}))
in
    Final
