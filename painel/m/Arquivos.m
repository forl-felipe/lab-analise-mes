// Arquivos: lista os arquivos da pasta configurada na aba Config.
//   cfgOrigem = "SharePoint"  -> cfgSite (endereço do site) + cfgPasta (biblioteca/pasta/subpasta)
//   cfgOrigem = "Pasta local" -> cfgPastaLocal (ex.: C:\Testes\Embarques), útil para testes
//   cfgSubpastas = "Sim"      -> também lê as subpastas (padrão: "Não", só a própria pasta)
// Nenhum endereço fica gravado aqui: trocar a pasta exige alterar somente a aba Config.
let
    Origem = fxCfg("cfgOrigem") ?? "SharePoint",
    IncluirSubpastas = Text.Upper(Text.From(fxCfg("cfgSubpastas") ?? "Não")) = "SIM",
    Raiz =
        if Origem = "Pasta local" then
            let
                Caminho = fxCfg("cfgPastaLocal")
            in
                if Caminho = null then error "Preencha a pasta local na aba Config (cfgPastaLocal)"
                else Folder.Contents(Caminho)
        else
            let
                Site = fxCfg("cfgSite"),
                Pasta = fxCfg("cfgPasta"),
                Segmentos = if Pasta = null then {}
                    else List.Select(List.Transform(Text.Split(Text.Replace(Pasta, "\", "/"), "/"), Text.Trim), each _ <> ""),
                Inicio = if Site = null then error "Preencha o endereço do site do SharePoint na aba Config (cfgSite)"
                         else SharePoint.Contents(Site, [ApiVersion = 15]),
                Navega = List.Accumulate(Segmentos, Inicio, (Atual, Nome) =>
                    let Item = Table.SelectRows(Atual, each Text.Lower(Text.Trim([Name])) = Text.Lower(Nome))
                    in if Table.RowCount(Item) = 0
                       then error ("Pasta '" & Nome & "' não encontrada. Confira cfgPasta na aba Config.")
                       else Item{0}[Content])
            in
                Navega,
    // Lista os arquivos de uma pasta e, se pedido, das subpastas (recursivo)
    Listar = (T as table, Caminho as text) as table =>
        let
            Arqs = Table.AddColumn(Table.SelectRows(T, each [Content] is binary), "Pasta", each Caminho, type text),
            Subs = if IncluirSubpastas then Table.ToRecords(Table.SelectRows(T, each [Content] is table)) else {},
            DeSubs = List.Transform(Subs, (r) => @Listar(r[Content], if Caminho = "" then r[Name] else Caminho & "/" & r[Name]))
        in
            Table.Combine({Arqs} & DeSubs),
    Todos = Listar(Raiz, ""),
    Colunas = Table.SelectColumns(Todos, {"Name", "Extension", "Date modified", "Content", "Pasta"}),
    Renomeia = Table.RenameColumns(Colunas, {{"Name", "Arquivo"}, {"Extension", "Extensão"}, {"Date modified", "Modificado"}}),
    Classifica = Table.AddColumn(Renomeia, "Tipo", each
        if Text.StartsWith([Arquivo], "~$") then "Temporário"
        else if Text.Lower([Extensão] ?? "") <> ".xlsx" then "Outro formato"
        else "Planilha", type text)
in
    Classifica
