# Relatório de verificação (dados fictícios)

Gerado por `build/gerar_docs.py` com a implementação de referência em Python (`build/referencia.py`), que é um caminho independente do Excel. A pasta usada é `testes/pasta_teste`, com planilhas **fictícias** (navios "NAVIO TESTE nn").

Para conferir no Excel: na aba Config, escolha Origem = Pasta local, informe a pasta `pasta_teste`, clique em **Atualizar dados** e compare os números abaixo com o Painel, sem filtros e com o parâmetro Umidade.

## 1. Contagens: pasta × Log × tabelas

| Item | Esperado |
|---|---|
| Arquivos na pasta (linhas do Log) | 25 |
| OK | 16 |
| OK com aviso | 3 |
| Erro | 3 |
| Duplicado | 1 |
| Ignorado | 2 |
| Embarques carregados (OK + aviso) = linhas de dEmbarque | 19 = 19 |
| Linhas da tabela fato (fEmbarque) | 188 |

## 2. Casos de borda (seção 13)

| Arquivo | Caso | Resultado esperado |
|---|---|---|
| 110 - PBF-MB45 - NAVIO TESTE 10 - 09-09-2026.xlsx | Embarque duplicado (cópia com outro nome) | Duplicado: Mesmo embarque (navio + produto + data) do arquivo '110 - PBF-MB45 - NAVIO TESTE 10 - 09-09-2026 - copia.xlsx'; não contado |
| 111 - PBF-STD - NAVIO TESTE 11 - 21-09-2026.xlsx | Rótulo não mapeado (Mn) | OK com aviso: rótulo não mapeado em tbParametros: Mn (%) |
| 118 - FORA DO MODELO.xlsx | Arquivo fora do modelo (sem aba Farol) | Erro: Aba 'Farol automático' não encontrada |
| 119 - CORROMPIDO.xlsx | Arquivo corrompido | Erro: Arquivo corrompido, aberto ou ilegível |
| Leia-me.txt | Outro formato | Ignorado: Formato diferente de .xlsx |
| ~$101 - PBF-MB45 - NAVIO TESTE 01.xlsx | Arquivo temporário do Excel | Ignorado: Arquivo temporário do Excel (~$) |
| 102 - PDR-STD - NAVIO TESTE 02 - 14-06-2026.xlsx | Valor igual ao limite (2,80 = LSE 2,8) | Umidade: valor 2,8, comparado 2,8, LIE vazio, LSE 2,8 → **Dentro**; embarque Conforme |
| 103 - PBF-STD - NAVIO TESTE 03 - 19-06-2026.xlsx | 2,84 → 2,8 (1 casa) = LSE → Dentro; data gravada como texto "19/06/2026 - 08:55" | Umidade: valor 2,84, comparado 2,8, LIE vazio, LSE 2,8 → **Dentro**; embarque Conforme |
| 104 - PBF-MB45 - NAVIO TESTE 04 - 02-07-2026.xlsx | 2,85 → 2,9 (1 casa) > LSE 2,8 → Fora | Umidade: valor 2,85, comparado 2,9, LIE vazio, LSE 2,8 → **Fora**; embarque Não conforme |
| 104 - PBF-MB45 - NAVIO TESTE 04 - 02-07-2026.xlsx | Limite bilateral 0,45–0,55; 0,56 → Fora acima do LSE | B2: valor 0,56, comparado 0,56, LIE 0,45, LSE 0,55 → **Fora**; embarque Não conforme |
| 105 - PDR-STD - NAVIO TESTE 05 - 15-07-2026.xlsx | Limite unilateral inferior; 66,94 → 66,9 < 67,0 → Fora | Fe: valor 66,94, comparado 66,9, LIE 67, LSE vazio → **Fora**; embarque Não conforme |
| 107 - PBF-MB45 - NAVIO TESTE 07 - 06-08-2026.xlsx | Número gravado como texto "2,75" (vírgula) → lido 2,75, não 275 | Umidade: valor 2,75, comparado 2,8, LIE vazio, LSE 2,8 → **Dentro**; embarque Conforme |
| 109 - PDR-STD - NAVIO TESTE 09 - 30-08-2026.xlsx | Resultado em branco → Sem resultado (embarque Pendente) | CaO: valor vazio, comparado vazio, LIE 0,75, LSE vazio → **Sem resultado**; embarque Pendente |
| 113 - PBF-MB45 - NAVIO TESTE 13 - 17-10-2026.xlsx | Massa vazia → 0; umidade fica fora da média ponderada (aviso no resumo) | Umidade: valor 2,41, comparado 2,4, LIE vazio, LSE 2,8 → **Dentro**; embarque Conforme |
| 114 - PBF-STD - NAVIO TESTE 14 - 29-10-2026.xlsx | 65,36 → 65,4 = LIE → Dentro | Fe: valor 65,36, comparado 65,4, LIE 65,4, LSE vazio → **Dentro**; embarque Não conforme |
| 114 - PBF-STD - NAVIO TESTE 14 - 29-10-2026.xlsx | 0,0725 → 0,073 (3 casas) > LSE 0,072 → Fora | P: valor 0,0725, comparado 0,073, LIE vazio, LSE 0,072 → **Fora**; embarque Não conforme |
| 117 - PBF-MB45 - NAVIO TESTE 17 - 29-11-2026.xlsx | Nenhum resultado no embarque → Em andamento | Fe: valor vazio, comparado vazio, LIE 65,5, LSE vazio → **Sem resultado**; embarque Em andamento |

## 3. Conferência manual de um embarque: NAVIO TESTE 04 (PBF/MB45, 02/07/2026)

Cada linha pode ser conferida abrindo a planilha e olhando a aba Farol automático.

| Parâmetro | Unidade | Valor no Farol | Casas | Valor comparado | LIE | LSE | Regra | Status |
|---|---|---|---|---|---|---|---|---|
| Fe | % | 66,62 | 1 | 66,6 | 65,5 | vazio | 65,5 ≤ 66,6 | Dentro |
| SiO2 | % | 2,41 | 2 | 2,41 | vazio | 3 | 2,41 ≤ 3 | Dentro |
| P | % | 0,058 | 3 | 0,058 | vazio | 0,07 | 0,058 ≤ 0,07 | Dentro |
| CaO | % | 1,21 | 2 | 1,21 | vazio | vazio | sem LIE e sem LSE | Sem especificação |
| B2 | adim. | 0,56 | 2 | 0,56 | 0,45 | 0,55 | 0,56 > 0,55 (afastamento 0,01) | Fora |
| Compressão -12,5+10,0 mm | kgf | 246,3 | 1 | 246,3 | 240 | vazio | 240 ≤ 246,3 | Dentro |
| Compressão -16,0+12,5 mm | kgf | 279,6 | 1 | 279,6 | 260 | vazio | 260 ≤ 279,6 | Dentro |
| Tamboramento | % | 93,42 | 1 | 93,4 | 93,1 | vazio | 93,1 ≤ 93,4 | Dentro |
| Finos -6,3 mm | % | 1,77 | 1 | 1,8 | vazio | 2,5 | 1,8 ≤ 2,5 | Dentro |
| Umidade | % | 2,85 | 1 | 2,9 | vazio | 2,8 | 2,9 > 2,8 (afastamento 0,1) | Fora |

Resultado do embarque: **Não conforme** (2 parâmetro(s) fora).

## 4. Conformidade e umidade ponderada por caminho independente

### Conformidade de embarques (sem filtros)

| Embarque | Situação |
|---|---|
| NAVIO TESTE 01 03/06/2026 | Conforme |
| NAVIO TESTE 02 14/06/2026 | Conforme |
| NAVIO TESTE 03 19/06/2026 | Conforme |
| NAVIO TESTE 04 02/07/2026 | Não conforme |
| NAVIO TESTE 05 15/07/2026 | Não conforme |
| NAVIO TESTE 06 28/07/2026 | Conforme |
| NAVIO TESTE 07 06/08/2026 | Conforme |
| NAVIO TESTE 08 19/08/2026 | Não conforme |
| NAVIO TESTE 09 30/08/2026 | Pendente |
| NAVIO TESTE 10 09/09/2026 | Não conforme |
| NAVIO TESTE 20 14/09/2026 | Conforme |
| NAVIO TESTE 11 21/09/2026 | Conforme |
| NAVIO TESTE 12 04/10/2026 | Conforme |
| NAVIO TESTE 13 17/10/2026 | Conforme |
| NAVIO TESTE 21 23/10/2026 | Não conforme |
| NAVIO TESTE 14 29/10/2026 | Não conforme |
| NAVIO TESTE 15 08/11/2026 | Conforme |
| NAVIO TESTE 16 20/11/2026 | Não conforme |
| NAVIO TESTE 17 29/11/2026 | Em andamento |

Conformidade = 10 ÷ 17 × 100 = **58,8%** (Em andamento e Pendente ficam fora do cálculo).

### Umidade média ponderada pela massa

| Embarque | Massa (t) | Umidade (%) | Massa × umidade |
|---|---|---|---|
| NAVIO TESTE 01 03/06/2026 | 78.350 | 2,41 | 188.823,50 |
| NAVIO TESTE 02 14/06/2026 | 64.006 | 2,80 | 179.216,80 |
| NAVIO TESTE 03 19/06/2026 | 170.816 | 2,84 | 485.117,44 |
| NAVIO TESTE 04 02/07/2026 | 80.291 | 2,85 | 228.829,35 |
| NAVIO TESTE 05 15/07/2026 | 65.120 | 2,36 | 153.683,20 |
| NAVIO TESTE 06 28/07/2026 | 150.300 | 2,52 | 378.756,00 |
| NAVIO TESTE 07 06/08/2026 | 76.540 | 2,75 | 210.485,00 |
| NAVIO TESTE 08 19/08/2026 | 168.900 | 2,93 | 494.877,00 |
| NAVIO TESTE 09 30/08/2026 | 63.000 | 2,36 | 148.680,00 |
| NAVIO TESTE 10 09/09/2026 | 79.010 | 2,41 | 190.414,10 |
| NAVIO TESTE 20 14/09/2026 | 152.400 | 2,47 | 376.428,00 |
| NAVIO TESTE 11 21/09/2026 | 171.200 | 2,52 | 431.424,00 |
| NAVIO TESTE 12 04/10/2026 | 64.800 | 2,68 | 173.664,00 |
| NAVIO TESTE 13 17/10/2026 | 0 | 2,41 | 0 (sem massa: fora da média) |
| NAVIO TESTE 21 23/10/2026 | 149.800 | 2,98 | 446.404,00 |
| NAVIO TESTE 14 29/10/2026 | 169.500 | 2,52 | 427.140,00 |
| NAVIO TESTE 15 08/11/2026 | 64.100 | 2,36 | 151.276,00 |
| NAVIO TESTE 16 20/11/2026 | 78.900 | 2,41 | 190.149,00 |

Σ(massa × umidade) = 4.855.367,39; Σ(massa) = 1.847.033 t → média ponderada = **2,6287 %** (o Painel mostra com 2 casas: 2,63 %).
Só para comparação (não é usada como indicador): média simples = 2,5878 %.

## 5. Valores esperados no Painel (sem filtros, parâmetro Umidade)

| Indicador | Esperado |
|---|---|
| Embarques avaliados | 17 |
| Conformidade de embarques | 58,8% |
| Embarques não conformes | 7 |
| Resultados fora dos limites | 9 |
| Meta | PENDENTE |
| Pareto (1º lugar) | Umidade (3 ocorrências) |
| Umidade ponderada | 2,63 % (1 embarque sem massa) |

Conformidade por mês: 06/2026 = 100,0% (n = 3); 07/2026 = 33,3% (n = 3); 08/2026 = 50,0% (n = 2); 09/2026 = 66,7% (n = 3); 10/2026 = 50,0% (n = 4); 11/2026 = 50,0% (n = 2).

Estatísticas por parâmetro:

| Parâmetro | n | Média | DP amostral | Mín. | Máx. | Fora | % fora |
|---|---|---|---|---|---|---|---|
| Fe (%) | 18 | 66,4256 | 0,6007 | 65,360 | 67,180 | 1 | 5,6% |
| SiO2 (%) | 18 | 2,4144 | 0,3193 | 1,980 | 3,040 | 1 | 5,6% |
| P (%) | 18 | 0,0601 | 0,0052 | 0,055 | 0,072 | 1 | 5,6% |
| CaO (%) | 17 | 1,5982 | 0,6334 | 0,960 | 2,710 | 0 | 0,0% |
| B2 (adim.) | 16 | 0,6544 | 0,1979 | 0,470 | 1,020 | 1 | 8,3% |
| Compressão -12,5+10,0 mm (kgf) | 18 | 250,8778 | 7,2982 | 245,200 | 262,000 | 0 | 0,0% |
| Compressão -16,0+12,5 mm (kgf) | 18 | 279,3611 | 12,5236 | 258,400 | 296,500 | 1 | 5,6% |
| Tamboramento (%) | 18 | 93,5050 | 0,1839 | 93,330 | 93,780 | 0 | 0,0% |
| Finos -6,3 mm (%) | 18 | 1,7917 | 0,2110 | 1,680 | 2,620 | 1 | 5,6% |
| Umidade (%) | 18 | 2,5878 | 0,2160 | 2,360 | 2,980 | 3 | 16,7% |

## 6. Leitura das 5 planilhas reais de exemplo

As planilhas reais enviadas em 30/11/2026 foram lidas apenas no ambiente de desenvolvimento, sem gravar dados reais no repositório. Resultado: 5 arquivos, 5 OK (modelos antigo e novo), 48 linhas na tabela fato, 4 embarques avaliados e 1 em andamento (sem resultados). A data em texto ("19/08/2026 - 08:55") foi lida corretamente. Repita a conferência no Excel com os dados reais no ambiente corporativo.

