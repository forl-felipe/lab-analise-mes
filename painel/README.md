# Painel de Qualidade dos Embarques (Excel + Power Query + VBA)

Painel gerencial que lê todas as planilhas de embarque de uma pasta do SharePoint, consolida os resultados e classifica cada navio e parâmetro como dentro ou fora dos limites de especificação da própria planilha.

## Conteúdo

| Caminho | O que é |
|---|---|
| `Painel_Qualidade_Embarques.xlsm` | Versão 3 ("modo sistema"), com macros: telas Visão geral, Produtos e clientes, Ficha do embarque, Parâmetros, Qualidade dos dados e Configurações; abas técnicas muito ocultas (Dados, DadosEmb, Calc, M, Carga, Tabelas). Dados **fictícios**, origem "Pasta local", sem endereço de SharePoint e com senha de exemplo (`TROCAR-ESTA-SENHA`). |
| `Painel_Qualidade_Embarques.xlsx` | Mesma pasta sem macros, para instalação manual: importe `vba/importar/modPainel.bas`, cole `Colar_em_EstaPastaDeTrabalho.txt` em EstaPastaDeTrabalho e salve como `.xlsm`. |
| `m/*.m` | Consultas do Power Query, uma por arquivo. A extração de uma planilha fica em `fxExtrairEmbarque.m`. |
| `vba/` | Fontes `modPainel.bas` e `ThisWorkbook.cls`; `vba/importar/` tem as versões prontas para importar/colar no Editor do VBA (ANSI). |
| `docs/Codigo_M_e_VBA.txt` | Todo o código M e VBA em um único arquivo texto. |
| `docs/Relatorio_Verificacao.md` | Contagens, casos de borda, conferência manual de um embarque e valores esperados (calculados por caminho independente). |
| `docs/Nota_Implantacao_TI.md` | Macros, conexão com o SharePoint, permissões e armazenamento. |
| `testes/gerar_pasta_teste.py` e `testes/pasta_teste/` | Planilhas fictícias nos dois modelos (antigo e novo), com os casos de borda. |
| `build/` | Scripts que geram o `.xlsm` (`construir.py`), a referência independente (`referencia.py`) e o gerador do projeto VBA (`vba_bin.py`). |

## Telas (versão 3, conforme protótipo aprovado)

1. **Visão geral:** 6 indicadores, conformidade mensal com meta, onde estão os desvios (Pareto), conformidade por produto, clientes com menor conformidade e não conformes recentes.
2. **Produtos e clientes:** cartão por produto, ranking de clientes e mapa produto × parâmetro.
3. **Ficha do embarque:** todos os parâmetros de um embarque contra os limites, folga até o limite, histórico do produto e origem do dado.
4. **Parâmetros:** indicadores do parâmetro escolhido, resultados por embarque, distribuição e estatísticas de todos os parâmetros.
5. **Qualidade dos dados:** contagens, arquivos que precisam de atenção com "o que fazer", pendências e lista completa de arquivos.
6. **Configurações:** origem dos dados, metas, parâmetros, proteção e guia de uso. Modo administrador com senha.

A senha do modo administrador e da proteção das telas é definida na geração (`--senha`) e não fica neste repositório (o código guarda o marcador `{{SENHA}}`).

## Estrutura lida de cada planilha de embarque

- **Aba NAVIO:** navio (`NAVIO :`), cliente (`CLIENTE :`), produto (`PRODUTO:`) e data de início (`INÍCIO:`), localizados pelo rótulo. Na falta do produto, ele é buscado na aba Farol e depois no nome do arquivo; na falta da data de início, usa-se a data de fim (`FIM:`/`FINAL:`) e depois a data do nome do arquivo. Cada busca de reserva aparece como aviso no Log.
- **Aba que começa com "Farol automático":** modelo antigo (linhas 8 a 16) ou novo (linhas 11 a 21). Colunas parâmetro, Lim. Inf., Lim. Sup. e Valor. A massa é a célula abaixo de "Carga TMN" ou "CARGA (TMN)".

## Como gerar o arquivo de novo

```bash
cd painel/build && npm install
```

```bash
cd painel/build && python3 construir_v3.py --saida ../Painel_Qualidade_Embarques.xlsx --vba-dir ../vba/importar --senha "<senha>"
```

```bash
cd painel/build && python3 gerar_docs.py
```

Para gerar uma cópia já apontada para o SharePoint, use `--site` e `--pasta`. Não grave essa cópia neste repositório, que é público.

Requisitos: Python 3 com `xlsxwriter` e `openpyxl`; Node.js (pacote `cfb`).
