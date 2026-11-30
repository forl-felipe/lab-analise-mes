// fxData: converte o conteúdo de uma célula (ou um trecho de texto) em data, sem hora.
// Aceita data/hora do Excel, número de série e texto "dd/mm/aaaa", "dd/mm/aa", "dd.mm.aaaa",
// "dd-mm-aaaa", inclusive seguido de hora ("19/08/2026 - 08:55").
// Só aceita datas plausíveis (de 01/01/2015 até 90 dias após hoje); fora disso devolve null.
(Valor as any) as nullable date =>
let
    Bruta =
        if Valor = null then null
        else if Valor is datetime then DateTime.Date(Valor)
        else if Valor is date then Valor
        else if Valor is datetimezone then DateTime.Date(DateTimeZone.RemoveZone(Valor))
        else if Valor is number then (try Date.From(Valor) otherwise null)
        else
            let
                Texto = Text.Trim(Text.From(Valor, "pt-BR")),
                Primeiro = if Texto = "" then "" else Text.Split(Texto, " "){0},
                Partes = List.Select(Text.SplitAny(Primeiro, "/.-"), each _ <> ""),
                Numeros = List.Transform(Partes, each try Number.From(_) otherwise null),
                Ano = if List.Count(Numeros) = 3 and Numeros{2} <> null
                      then (if Numeros{2} < 100 then 2000 + Numeros{2} else Numeros{2}) else null,
                Data = if Ano = null or List.Contains(Numeros, null) then null
                       else try #date(Ano, Numeros{1}, Numeros{0}) otherwise null
            in
                Data,
    Hoje = DateTime.Date(DateTime.LocalNow()),
    Valida = if Bruta <> null and Bruta >= #date(2015, 1, 1) and Bruta <= Date.AddDays(Hoje, 90) then Bruta else null
in
    Valida
