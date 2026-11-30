// dEmbarque: uma linha por embarque (sem duplicados), com a classificação do embarque (R3).
//   "Em andamento"  nenhum parâmetro com resultado (não entra no cálculo; aparece nas pendências);
//   "Não conforme"  pelo menos um parâmetro "Fora";
//   "Pendente"      nenhum "Fora", mas algum parâmetro com especificação está "Sem resultado"
//                   (não entra no cálculo; aparece nas pendências);
//   "Conforme"      todos os parâmetros com especificação estão "Dentro".
let
    Fonte = fEmbarque,
    Agrupa = Table.Group(Fonte, {"IdEmbarque", "Arquivo", "Navio", "Cliente", "Produto", "Data", "Massa"}, {
        {"Avaliados", each List.Count(List.Select([Status], (s) => s = "Dentro" or s = "Fora")), Int64.Type},
        {"Fora", each List.Count(List.Select([Status], (s) => s = "Fora")), Int64.Type},
        {"SemResultado", each List.Count(List.Select([Status], (s) => s = "Sem resultado")), Int64.Type},
        {"ComValor", each List.NonNullCount([Valor]), Int64.Type}}),
    StatusEmb = Table.AddColumn(Agrupa, "StatusEmbarque", each
        if [ComValor] = 0 then "Em andamento"
        else if [Fora] > 0 then "Não conforme"
        else if [SemResultado] > 0 then "Pendente"
        else "Conforme", type text),
    Rotulo = Table.AddColumn(StatusEmb, "Embarque", each [Navio] & " " & Date.ToText([Data], [Format = "dd/MM/yyyy"]), type text),
    Mes = Table.AddColumn(Rotulo, "Mês", each Date.StartOfMonth([Data]), type date),
    Colunas = Table.SelectColumns(Mes, {"IdEmbarque", "Embarque", "Arquivo", "Navio", "Cliente", "Produto", "Data", "Mês",
        "Massa", "Avaliados", "Fora", "SemResultado", "StatusEmbarque"}),
    Ordena = Table.Sort(Colunas, {{"Data", Order.Ascending}, {"Navio", Order.Ascending}})
in
    Ordena
