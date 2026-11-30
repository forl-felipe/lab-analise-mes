// fxNum: converte o conteúdo de uma célula em número.
// - número: devolvido como está (sem arredondar);
// - texto com vírgula: lido em pt-BR ("9,15" -> 9,15; "1.234,5" -> 1234,5);
// - texto só com ponto: lido como decimal com ponto ("9.15" -> 9,15);
// - vazio, "-" ou texto não numérico: null.
(Valor as any) as nullable number =>
let
    Resultado =
        if Valor = null then null
        else if Valor is number then Valor
        else
            let
                Texto = Text.Trim(Text.From(Valor, "pt-BR"))
            in
                if Texto = "" or Texto = "-" then null
                else if Text.Contains(Texto, ",") then try Number.FromText(Texto, "pt-BR") otherwise null
                else try Number.FromText(Texto, "en-US") otherwise null
in
    Resultado
