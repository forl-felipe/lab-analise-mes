# Nota de implantação para a TI – Painel de Qualidade dos Embarques (LCE Ubu)

**Arquivo:** `Painel_Qualidade_Embarques.xlsm` (Excel Microsoft 365 para desktop, com macros)
**Versão:** 1.0 – 30/11/2026

## 1. Macros (VBA)

- O arquivo tem um módulo (`modPainel`), o evento `Workbook_Open` e o evento `Worksheet_Calculate` da aba Painel. As macros:
  - criam as consultas do Power Query na primeira atualização (`ThisWorkbook.Queries.Add`), com o código M guardado na aba oculta M;
  - atualizam essas consultas e copiam os resultados para as tabelas do painel;
  - criam uma segmentação de dados, ajustam os gráficos e exportam PDF.
- Elas não gravam nada na pasta do SharePoint e não acessam rede por conta própria: o acesso é feito pelo Power Query.
- **Opção recomendada:** assinar o projeto VBA com o certificado de assinatura de código da empresa (Ferramentas > Assinatura Digital, no Editor do VBA) e distribuir como editor confiável.
- **Alternativa:** publicar o arquivo em um **local confiável** definido por política (Central de Confiabilidade > Locais Confiáveis). Arquivos baixados da internet ou do e-mail recebem a "Marca da Web" e têm macros bloqueadas. Nesse caso, desbloquear em Propriedades > Desbloquear ou distribuir pelo local confiável.
- O código-fonte está em `docs/Codigo_M_e_VBA.txt` para revisão.

## 2. Power Query e SharePoint

- **Origem:** uma pasta de biblioteca do SharePoint Online. O endereço do site e o caminho da pasta ficam somente na aba **Config** (células `cfgSite` e `cfgPasta`). Não há endereço gravado no código M nem no VBA.
- **Conector:** `SharePoint.Contents` (API v15) com **conta organizacional** (Microsoft Entra ID). Não exige gateway, suplemento nem biblioteca externa.
- **Permissão:** quem for atualizar o painel precisa de **leitura** na pasta de embarques. O painel não altera as planilhas de origem.
- **Privacidade:** o painel combina valores da própria pasta de trabalho (aba Config) com o SharePoint. Para evitar o erro `Formula.Firewall`, cada usuário marca uma única vez, no arquivo: Dados > Obter Dados > Opções de Consulta > Pasta de Trabalho Atual > Privacidade > **Ignorar os níveis de privacidade**. Se a política da empresa não permitir isso, defina os níveis de privacidade das duas fontes como **Organizacional**.
- **Excel para a Web:** a visualização, as segmentações e as fórmulas funcionam. A atualização das consultas com origem SharePoint e os botões (VBA) exigem o Excel para desktop.

## 3. Armazenamento e compartilhamento do painel

- **Local sugerido:** uma biblioteca do SharePoint da área, separada da pasta de embarques, com leitura para os gestores e edição para quem atualiza (titular e substituto: PENDENTE).
- Se o painel ficar no SharePoint ou no OneDrive, abra-o no aplicativo da área de trabalho para atualizar ("Abrir no Aplicativo da Área de Trabalho").
- **Dados no arquivo:** depois de atualizado, o arquivo guarda uma cópia dos resultados de qualidade. Aplique a mesma classificação de informação das planilhas de embarque.

## 4. Requisitos

| Item | Requisito |
|---|---|
| Excel | Microsoft 365 Apps para desktop (matrizes dinâmicas, LET, FILTRO, PROCX, EMPILHARH) |
| Macros | Habilitadas por assinatura digital ou local confiável |
| Rede | Acesso ao SharePoint Online da empresa |
| Conta | Conta organizacional com leitura na pasta de embarques |
| Instalação | Nenhuma (sem suplementos nem bibliotecas externas) |

## 5. Observações técnicas

- O arquivo foi gerado por script (`painel/build/construir.py`). As consultas e os módulos foram validados quanto à sintaxe (analisador oficial de M da Microsoft, tokenizador de fórmulas e oletools para o VBA), mas **a primeira abertura e atualização no Excel desktop precisam ser conferidas** com o roteiro de `docs/Relatorio_Verificacao.md`.
- As consultas são criadas pela macro, e não gravadas prontas dentro do arquivo, para evitar que o Excel "repare" o arquivo ao abrir. Os resultados passam por uma aba oculta de carga (Carga) e são copiados para tabelas fixas (tbLog, fEmbarque, dEmbarque), das quais dependem as fórmulas.
- O projeto VBA é gravado sem cache compilado; o Excel compila o código na primeira abertura. Se a assinatura digital for aplicada, faça isso depois dessa primeira abertura e salve.
