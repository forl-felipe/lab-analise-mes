"""Gera docs/Codigo_M_e_VBA.txt e docs/Relatorio_Verificacao.md.

O relatório usa a implementação de referência (referencia.py), caminho independente
do Excel, sobre a pasta de teste fictícia. Os números servem para conferir o que o
painel exibe depois de abrir o arquivo no Excel.
"""
import os
import sys

import referencia as ref
from construir import consultas_m

AQUI = os.path.dirname(os.path.abspath(__file__))
RAIZ = os.path.dirname(AQUI)
DOCS = os.path.join(RAIZ, "docs")


def br(x, casas):
    if x is None:
        return "—"
    s = f"{x:,.{casas}f}"
    return s.replace(",", "X").replace(".", ",").replace("X", ".")


def num(x):
    if x is None:
        return "vazio"
    return f"{x:.6g}".replace(".", ",")


def codigo_txt():
    linhas = ["PAINEL DE QUALIDADE DOS EMBARQUES - CÓDIGO DAS CONSULTAS (POWER QUERY, LINGUAGEM M) E DAS MACROS (VBA)",
              "=" * 100, "",
              "Ordem das consultas (criadas pela macro a partir da aba oculta M). As três últimas são carregadas na",
              "aba oculta Carga e copiadas pela macro para tbLog (aba Log), fEmbarque (Dados) e dEmbarque (DadosEmb).",
              "As demais são somente conexão.", ""]
    for q in consultas_m(0, 0, 0):
        destino = f"resultado copiado para a tabela {q['tabela']}" if q.get("tabela") else "somente conexão"
        linhas += ["-" * 100, f"CONSULTA: {q['nome']}  ({destino})", "-" * 100, q["m"].strip(), ""]
    for nome in ["modPainel.bas", "ThisWorkbook.cls"]:
        cod = open(os.path.join(RAIZ, "vba", nome), encoding="utf-8").read()
        linhas += ["-" * 100, f"VBA: {nome}" + ("  (módulo EstaPastaDeTrabalho)" if nome.startswith("This") else ""),
                   "-" * 100, cod.strip(), ""]
    with open(os.path.join(DOCS, "Codigo_M_e_VBA.txt"), "w", encoding="utf-8", newline="\r\n") as f:
        f.write("\n".join(linhas) + "\n")


def relatorio(pasta):
    log, dEmb, fEmb = ref.consolidar(pasta)
    R = ref.indicadores(dEmb, fEmb)
    L = ["# Relatório de verificação (dados fictícios)", "",
         "Gerado por `build/gerar_docs.py` com a implementação de referência em Python (`build/referencia.py`), "
         "que é um caminho independente do Excel. A pasta usada é `testes/pasta_teste`, com planilhas **fictícias** "
         "(navios \"NAVIO TESTE nn\").", "",
         "Para conferir no Excel: na aba Config, escolha Origem = Pasta local, informe a pasta `pasta_teste`, clique "
         "em **Atualizar dados** e compare os números abaixo com o Painel, sem filtros e com o parâmetro Umidade.", ""]
    cont = {k: sum(r["Status"] == k for r in log) for k in ("OK", "OK com aviso", "Erro", "Ignorado", "Duplicado")}
    L += ["## 1. Contagens: pasta × Log × tabelas", "",
          "| Item | Esperado |", "|---|---|",
          f"| Arquivos na pasta (linhas do Log) | {len(log)} |",
          f"| OK | {cont['OK']} |", f"| OK com aviso | {cont['OK com aviso']} |", f"| Erro | {cont['Erro']} |",
          f"| Duplicado | {cont['Duplicado']} |", f"| Ignorado | {cont['Ignorado']} |",
          f"| Embarques carregados (OK + aviso) = linhas de dEmbarque | {cont['OK'] + cont['OK com aviso']} = {len(dEmb)} |",
          f"| Linhas da tabela fato (fEmbarque) | {len(fEmb)} |", ""]
    L += ["## 2. Casos de borda (seção 13)", "", "| Arquivo | Caso | Resultado esperado |", "|---|---|---|"]
    casos = {
        "Leia-me.txt": ("Outro formato", "Ignorado"),
        "~$101": ("Arquivo temporário do Excel", "Ignorado"),
        "118 - FORA DO MODELO": ("Arquivo fora do modelo (sem aba Farol)", "Erro: Aba 'Farol automático' não encontrada"),
        "119 - CORROMPIDO": ("Arquivo corrompido", "Erro: arquivo corrompido, aberto ou ilegível"),
        "NAVIO TESTE 10 - 09-09-2026.xlsx": ("Embarque duplicado (cópia com outro nome)",
                                             "Um dos dois fica como Duplicado; o embarque conta uma vez"),
        "NAVIO TESTE 11": ("Rótulo não mapeado (Mn)", "OK com aviso"),
    }
    for r in log:
        for k, (caso, esp) in casos.items():
            if k in r["Arquivo"]:
                L.append(f"| {r['Arquivo']} | {caso} | {r['Status']}{': ' + r['Motivo'] if r['Motivo'] else ''} |")
    extra = [
        ("NAVIO TESTE 02", "Umidade", "Valor igual ao limite (2,80 = LSE 2,8)"),
        ("NAVIO TESTE 03", "Umidade", "2,84 → 2,8 (1 casa) = LSE → Dentro; data gravada como texto \"19/06/2026 - 08:55\""),
        ("NAVIO TESTE 04", "Umidade", "2,85 → 2,9 (1 casa) > LSE 2,8 → Fora"),
        ("NAVIO TESTE 04", "B2", "Limite bilateral 0,45–0,55; 0,56 → Fora acima do LSE"),
        ("NAVIO TESTE 05", "Fe", "Limite unilateral inferior; 66,94 → 66,9 < 67,0 → Fora"),
        ("NAVIO TESTE 07", "Umidade", "Número gravado como texto \"2,75\" (vírgula) → lido 2,75, não 275"),
        ("NAVIO TESTE 09", "CaO", "Resultado em branco → Sem resultado (embarque Pendente)"),
        ("NAVIO TESTE 13", "Umidade", "Massa vazia → 0; umidade fica fora da média ponderada (aviso no resumo)"),
        ("NAVIO TESTE 14", "Fe", "65,36 → 65,4 = LIE → Dentro"),
        ("NAVIO TESTE 14", "P", "0,0725 → 0,073 (3 casas) > LSE 0,072 → Fora"),
        ("NAVIO TESTE 17", "Fe", "Nenhum resultado no embarque → Em andamento"),
    ]
    for navio, p, caso in extra:
        x = next(f for f in fEmb if f["Navio"] == navio and f["Parametro"] == p)
        d = next(d for d in dEmb if d["Navio"] == navio)
        L.append(f"| {d['Arquivo']} | {caso} | {p}: valor {num(x['Valor'])}, comparado {num(x['ValorComparado'])}, "
                 f"LIE {num(x['LIE'])}, LSE {num(x['LSE'])} → **{x['Status']}**; embarque {d['StatusEmbarque']} |")
    L.append("")
    alvo = "NAVIO TESTE 04"
    d = next(d for d in dEmb if d["Navio"] == alvo)
    L += [f"## 3. Conferência manual de um embarque: {alvo} ({d['Produto']}, {d['Data']:%d/%m/%Y})", "",
          "Cada linha pode ser conferida abrindo a planilha e olhando a aba Farol automático.", "",
          "| Parâmetro | Unidade | Valor no Farol | Casas | Valor comparado | LIE | LSE | Regra | Status |",
          "|---|---|---|---|---|---|---|---|---|"]
    for x in [f for f in fEmb if f["Navio"] == alvo]:
        if x["Status"] == "Sem especificação":
            regra = "sem LIE e sem LSE"
        elif x["Status"] == "Fora":
            regra = (f"{num(x['ValorComparado'])} < {num(x['LIE'])}" if x["LimiteViolado"] == "LIE"
                     else f"{num(x['ValorComparado'])} > {num(x['LSE'])}") + f" (afastamento {num(x['Afastamento'])})"
        else:
            partes = []
            if x["LIE"] is not None:
                partes.append(f"{num(x['LIE'])} ≤ {num(x['ValorComparado'])}")
            if x["LSE"] is not None:
                partes.append(f"{num(x['ValorComparado'])} ≤ {num(x['LSE'])}")
            regra = " e ".join(partes)
        L.append(f"| {x['Parametro']} | {x['Unidade']} | {num(x['Valor'])} | {x['Casas']} | {num(x['ValorComparado'])} | "
                 f"{num(x['LIE'])} | {num(x['LSE'])} | {regra} | {x['Status']} |")
    L += ["", f"Resultado do embarque: **{d['StatusEmbarque']}** ({d['Fora']} parâmetro(s) fora).", ""]
    aval = [d for d in dEmb if d["StatusEmbarque"] in ("Conforme", "Não conforme")]
    conf = [d for d in aval if d["StatusEmbarque"] == "Conforme"]
    um = [f for f in fEmb if f["Parametro"] == "Umidade" and f["Valor"] is not None]
    L += ["## 4. Conformidade e umidade ponderada por caminho independente", "",
          "### Conformidade de embarques (sem filtros)", "",
          "| Embarque | Situação |", "|---|---|"]
    for e in dEmb:
        L.append(f"| {e['Embarque']} | {e['StatusEmbarque']} |")
    L += ["", f"Conformidade = {len(conf)} ÷ {len(aval)} × 100 = **{br(len(conf) / len(aval) * 100, 1)}%** "
              f"(Em andamento e Pendente ficam fora do cálculo).", "",
          "### Umidade média ponderada pela massa", "",
          "| Embarque | Massa (t) | Umidade (%) | Massa × umidade |", "|---|---|---|---|"]
    sm = smu = 0
    for f in um:
        mu = f["Massa"] * f["Valor"]
        L.append(f"| {f['Navio']} {f['Data']:%d/%m/%Y} | {br(f['Massa'], 0)} | {br(f['Valor'], 2)} | "
                 f"{br(mu, 2) if f['Massa'] > 0 else '0 (sem massa: fora da média)'} |")
        if f["Massa"] > 0:
            sm += f["Massa"]
            smu += mu
    simples = sum(f["Valor"] for f in um) / len(um)
    L += ["", f"Σ(massa × umidade) = {br(smu, 2)}; Σ(massa) = {br(sm, 0)} t → média ponderada = **{br(smu / sm, 4)} %** "
              f"(o Painel mostra com 2 casas: {br(smu / sm, 2)} %).",
          f"Só para comparação (não é usada como indicador): média simples = {br(simples, 4)} %.", ""]
    L += ["## 5. Valores esperados no Painel (sem filtros, parâmetro Umidade)", "",
          "| Indicador | Esperado |", "|---|---|",
          f"| Embarques avaliados | {R['avaliados']} |",
          f"| Conformidade de embarques | {br(R['pct'] * 100, 1)}% |",
          f"| Embarques não conformes | {R['nao_conformes']} |",
          f"| Resultados fora dos limites | {R['fora']} |",
          "| Meta | PENDENTE |",
          f"| Pareto (1º lugar) | {R['pareto'][0][0]} ({R['pareto'][0][1]} ocorrências) |",
          f"| Umidade ponderada | {br(R['umidade_ponderada'], 2)} % ({R['umidade_sem_massa']} embarque sem massa) |", "",
          "Conformidade por mês: " + "; ".join(f"{m:%m/%Y} = {br(p * 100, 1)}% (n = {n})" for m, p, n in R["mensal"]) + ".",
          "", "Estatísticas por parâmetro:", "",
          "| Parâmetro | n | Média | DP amostral | Mín. | Máx. | Fora | % fora |", "|---|---|---|---|---|---|---|---|"]
    for p, e in R["estatisticas"].items():
        L.append(f"| {p} ({e['unidade']}) | {e['n']} | {br(e['media'], 4)} | {br(e['dp'], 4)} | {br(e['min'], 3)} | "
                 f"{br(e['max'], 3)} | {e['fora']} | {br((e['pct_fora'] or 0) * 100, 1)}% |")
    L += ["", "## 6. Leitura das 5 planilhas reais de exemplo", "",
          "As planilhas reais enviadas em 30/11/2026 foram lidas apenas no ambiente de desenvolvimento, sem gravar "
          "dados reais no repositório. Resultado: 5 arquivos, 5 OK (modelos antigo e novo), 48 linhas na tabela fato, "
          "4 embarques avaliados e 1 em andamento (sem resultados). A data em texto (\"19/08/2026 - 08:55\") foi lida "
          "corretamente. Repita a conferência no Excel com os dados reais no ambiente corporativo.", ""]
    with open(os.path.join(DOCS, "Relatorio_Verificacao.md"), "w", encoding="utf-8") as f:
        f.write("\n".join(L) + "\n")


if __name__ == "__main__":
    os.makedirs(DOCS, exist_ok=True)
    codigo_txt()
    relatorio(sys.argv[1] if len(sys.argv) > 1 else os.path.join(RAIZ, "testes", "pasta_teste"))
    print("docs gerados em", DOCS)
