# Painel de Qualidade dos Embarques (Excel + Power Query + VBA)

Painel gerencial que lê todas as planilhas de embarque de uma pasta do SharePoint, consolida os resultados e classifica cada navio e parâmetro como dentro ou fora dos limites de especificação da própria planilha.

## Conteúdo

| Caminho | O que é |
|---|---|
| `Painel_Qualidade_Embarques.xlsm` | Pasta de trabalho pronta, com macros. Abas: Painel, Gestão (por produto e por cliente), Estatísticas, Log, Instruções e Config; ocultas: Dados, DadosEmb, Calc, M (código das consultas, instalado pela macro) e Carga (leitura única dos arquivos). Vem com dados **fictícios** e origem "Pasta local", sem endereço de SharePoint. |
| `Painel_Qualidade_Embarques.xlsx` | Mesma pasta sem macros (reserva): importe `vba/importar/modPainel.bas`, cole os dois .txt (EstaPastaDeTrabalho e planilha Painel) e salve como `.xlsm` (passo 1 da aba Instruções). |
| `m/*.m` | Consultas do Power Query, uma por arquivo. A extração de uma planilha fica em `fxExtrairEmbarque.m`. |
| `vba/` | Fontes `modPainel.bas` e `ThisWorkbook.cls`; `vba/importar/` tem as versões prontas para importar/colar no Editor do VBA (ANSI). |
| `docs/Codigo_M_e_VBA.txt` | Todo o código M e VBA em um único arquivo texto. |
| `docs/Relatorio_Verificacao.md` | Contagens, casos de borda, conferência manual de um embarque e valores esperados (calculados por caminho independente). |
| `docs/Nota_Implantacao_TI.md` | Macros, conexão com o SharePoint, permissões e armazenamento. |
| `testes/gerar_pasta_teste.py` e `testes/pasta_teste/` | Planilhas fictícias nos dois modelos (antigo e novo), com os casos de borda. |
| `build/` | Scripts que geram o `.xlsm` (`construir.py`), a referência independente (`referencia.py`) e o gerador do projeto VBA (`vba_bin.py`). |

## Indicadores gerenciais

- Painel: 8 cartões (avaliados, conformidade por embarque e por massa, massa embarcada, não conformes, resultados fora, meta e linha de base), resumo de 10 linhas, Pareto, evolução mensal, conformidade por produto e por cliente, resultados por embarque, distribuição e não conformes recentes. Filtros: período, produto, cliente, navios e parâmetro.
- Gestão: desempenho por produto e por cliente, matriz produto × parâmetro (% fora) e maiores afastamentos relativos ao limite.

## Estrutura lida de cada planilha de embarque

- **Aba NAVIO:** navio (`NAVIO :`), cliente (`CLIENTE :`), produto (`PRODUTO:`) e data de início (`INÍCIO:`), localizados pelo rótulo. Na falta do produto, ele é buscado na aba Farol e depois no nome do arquivo; na falta da data de início, usa-se a data de fim (`FIM:`/`FINAL:`) e depois a data do nome do arquivo. Cada busca de reserva aparece como aviso no Log.
- **Aba que começa com "Farol automático":** modelo antigo (linhas 8 a 16) ou novo (linhas 11 a 21). Colunas parâmetro, Lim. Inf., Lim. Sup. e Valor. A massa é a célula abaixo de "Carga TMN" ou "CARGA (TMN)".

## Como gerar o arquivo de novo

```bash
cd painel/build && npm install
```

```bash
cd painel/build && python3 construir.py --saida ../Painel_Qualidade_Embarques.xlsx --vba-dir ../vba/importar
```

```bash
cd painel/build && python3 gerar_docs.py
```

Para gerar uma cópia já apontada para o SharePoint, use `--site` e `--pasta`. Não grave essa cópia neste repositório, que é público.

Requisitos: Python 3 com `xlsxwriter` e `openpyxl`; Node.js (pacote `cfb`).
