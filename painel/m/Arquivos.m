// Arquivos: lista os arquivos da pasta configurada na aba Config.
//   cfgOrigem = "SharePoint"  -> cfgSite (endereço do site) + cfgPasta (biblioteca/pasta/subpasta)
//   cfgOrigem = "Pasta local" -> cfgPastaLocal (ex.: C:\Testes\Embarques), útil para testes
// Nenhum endereço fica gravado aqui: trocar a pasta exige alterar somente a aba Config.
// Lê apenas os arquivos da própria pasta (não entra em subpastas).
let
    Origem = fxCfg("cfgOrigem") ?? "SharePoint",
    Fonte =
        if Origem = "Pasta local" then
            let
                Caminho = fxCfg("cfgPastaLocal"),
                Lista = if Caminho = null then error "Preencha a pasta local na aba Config (cfgPastaLocal)"
                        else Folder.Contents(Caminho)
            in
                Lista
        else
            let
                Site = fxCfg("cfgSite"),
                Pasta = fxCfg("cfgPasta"),
                Segmentos = if Pasta = null then {}
                    else List.Select(List.Transform(Text.Split(Text.Replace(Pasta, "\", "/"), "/"), Text.Trim), each _ <> ""),
                Raiz = if Site = null then error "Preencha o endereço do site do SharePoint na aba Config (cfgSite)"
                       else SharePoint.Contents(Site, [ApiVersion = 15]),
                Navega = List.Accumulate(Segmentos, Raiz, (Atual, Nome) =>
                    let Item = Table.SelectRows(Atual, each Text.Lower(Text.Trim([Name])) = Text.Lower(Nome))
                    in if Table.RowCount(Item) = 0
                       then error ("Pasta '" & Nome & "' não encontrada. Confira cfgPasta na aba Config.")
                       else Item{0}[Content])
            in
                Navega,
    SoArquivos = Table.SelectRows(Fonte, each [Content] is binary),
    Colunas = Table.SelectColumns(SoArquivos, {"Name", "Extension", "Date modified", "Content"}),
    Renomeia = Table.RenameColumns(Colunas, {{"Name", "Arquivo"}, {"Extension", "Extensão"}, {"Date modified", "Modificado"}}),
    Classifica = Table.AddColumn(Renomeia, "Tipo", each
        if Text.StartsWith([Arquivo], "~$") then "Temporário"
        else if Text.Lower([Extensão] ?? "") <> ".xlsx" then "Outro formato"
        else "Planilha", type text)
in
    Classifica
