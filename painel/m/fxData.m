// fxData: converte o conteúdo da célula INÍCIO em data (sem hora).
// Aceita data/hora do Excel, número de série e texto "dd/mm/aaaa" ou "dd/mm/aaaa - hh:mm".
(Valor as any) as nullable date =>
let
    Resultado =
        if Valor = null then null
        else if Valor is datetime then DateTime.Date(Valor)
        else if Valor is date then Valor
        else if Valor is datetimezone then DateTime.Date(DateTimeZone.RemoveZone(Valor))
        else if Valor is number then try Date.From(Valor) otherwise null
        else
            let
                Texto = Text.Trim(Text.From(Valor))
            in
                try Date.FromText(Text.Start(Texto, 10), [Format = "dd/MM/yyyy", Culture = "pt-BR"])
                otherwise try DateTime.Date(DateTime.FromText(Texto, "pt-BR")) otherwise null
in
    Resultado
