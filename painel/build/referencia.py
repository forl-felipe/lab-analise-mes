"""Implementação de REFERÊNCIA (caminho independente) das regras do painel.

Lê as planilhas de embarque com openpyxl, aplica as mesmas regras das consultas
Power Query (extração por rótulos, R1, R2, R3, R5, R7, R8) e calcula os
indicadores do painel. Serve para:
  1. conferir, por caminho independente, os números que o Excel exibir;
  2. preencher as tabelas do arquivo entregue com os dados fictícios de teste;
  3. gerar a prévia visual do painel (o LibreOffice não calcula LET/FILTRO).
"""
import datetime as dt
import os
import statistics
import unicodedata
from decimal import Decimal, ROUND_HALF_UP

import openpyxl

# Tabela de parâmetros (mesma da aba Config): nome, rótulos aceitos, unidade, casas, ordem
PARAMETROS = [
    ("Fe", ["Fe (%)", "Fe"], "%", 1, 1),
    ("SiO2", ["SiO2 (%)", "SiO2"], "%", 2, 2),
    ("P", ["P (%)", "P"], "%", 3, 3),
    ("CaO", ["CaO (%)", "CaO(%)", "CaO"], "%", 2, 4),
    ("B2", ["B2"], "adim.", 2, 5),
    ("Compressão -12,5+10,0 mm", ["Compressão -12,5+10 (kgf)"], "kgf", 1, 6),
    ("Compressão -16,0+12,5 mm", ["Compressão -16,0+12,5 (kgf)"], "kgf", 1, 7),
    ("Tamboramento", ["Tamboramento (%)"], "%", 1, 8),
    ("Finos -6,3 mm", ["Finos (%)"], "%", 1, 9),
    ("Umidade", ["Umidade (%)"], "%", 1, 10),
]
PARAM_UMIDADE = "Umidade"


def norm(v):
    """Rótulo normalizado: maiúsculas, sem espaços e sem dois-pontos."""
    if v is None:
        return ""
    return str(v).strip().upper().replace(" ", "").replace(":", "")


MAPA = {norm(r): (p, u, c, o) for p, rots, u, c, o in PARAMETROS for r in rots}


def num(v):
    """Converte para número; texto com vírgula é lido como pt-BR (9,15 -> 9.15)."""
    if v is None or isinstance(v, bool):
        return None
    if isinstance(v, (int, float)):
        return float(v)
    t = str(v).strip()
    if t in ("", "-"):
        return None
    try:
        if "," in t:
            return float(t.replace(".", "").replace(",", "."))
        return float(t)
    except ValueError:
        return None


def data(v):
    if v is None:
        return None
    if isinstance(v, dt.datetime):
        return v.date()
    if isinstance(v, dt.date):
        return v
    if isinstance(v, (int, float)):
        return (dt.datetime(1899, 12, 30) + dt.timedelta(days=v)).date()
    t = str(v).strip()
    try:
        return dt.datetime.strptime(t[:10], "%d/%m/%Y").date()
    except ValueError:
        return None


def arred(v, casas):
    """Arredondamento comercial (0,5 sobe) sobre o valor com 15 algarismos significativos."""
    if v is None or casas is None:
        return v
    d = Decimal(format(v, ".15g"))
    return float(d.quantize(Decimal(1).scaleb(-int(casas)), rounding=ROUND_HALF_UP))


def valor_apos(linhas, rotulo):
    for r in linhas:
        ns = [norm(c) for c in r]
        if rotulo in ns:
            p = ns.index(rotulo)
            for c in r[p + 1:]:
                if c is not None and str(c).strip() != "":
                    return c
    return None


def extrair(caminho):
    """Devolve (cabecalho, linhas, avisos) ou levanta ValueError com o motivo."""
    wb = openpyxl.load_workbook(caminho, data_only=True, read_only=True)
    abas = {norm(n): n for n in wb.sheetnames}
    if "NAVIO" not in abas:
        raise ValueError("Aba NAVIO não encontrada")
    farois = [n for n in wb.sheetnames if norm(n).startswith("FAROL")]
    if not farois:
        raise ValueError("Aba 'Farol automático' não encontrada")
    if len(farois) > 1:
        raise ValueError("Mais de uma aba 'Farol automático'")
    nav = [list(r) for r in wb[abas["NAVIO"]].iter_rows(max_row=15, max_col=60, values_only=True)]
    cab = {"Navio": valor_apos(nav, "NAVIO"), "Cliente": valor_apos(nav, "CLIENTE"),
           "Produto": valor_apos(nav, "PRODUTO"), "Data": data(valor_apos(nav, "INÍCIO"))}
    if cab["Navio"] is None:
        raise ValueError("Nome do navio não encontrado na aba NAVIO (rótulo 'NAVIO :')")
    if cab["Produto"] is None:
        raise ValueError("Produto não encontrado na aba NAVIO (rótulo 'PRODUTO:')")
    if cab["Data"] is None:
        raise ValueError("Data de início ausente ou inválida na aba NAVIO (rótulo 'INÍCIO:')")
    cab["Navio"] = str(cab["Navio"]).strip()
    cab["Produto"] = str(cab["Produto"]).strip()
    cab["Cliente"] = None if cab["Cliente"] is None else str(cab["Cliente"]).strip()
    far = [list(r) for r in wb[farois[0]].iter_rows(max_row=60, max_col=30, values_only=True)]
    pos = next((i for i, r in enumerate(far) if {"INF", "LIM.INF."} & {norm(c) for c in r}), None)
    if pos is None:
        raise ValueError("Cabeçalho de limites ('Inf' ou 'Lim. Inf.') não encontrado na aba Farol")
    ns = [norm(c) for c in far[pos]]
    col_lie = next(i for i, c in enumerate(ns) if c in ("INF", "LIM.INF."))
    massa = 0.0
    for i, r in enumerate(far):
        for j, c in enumerate(r):
            if "CARGA" in norm(c) and i + 1 < len(far):
                m = num(far[i + 1][j])
                massa = m if m is not None else 0.0
                break
        else:
            continue
        break
    cab["Massa"] = massa
    linhas, avisos = [], []
    for r in far[pos + 1:]:
        rot = r[col_lie - 1] if col_lie >= 1 else None
        if rot is None or str(rot).strip() == "":
            continue
        lie, lse, val = num(r[col_lie]), num(r[col_lie + 1]), num(r[col_lie + 2])
        m = MAPA.get(norm(rot))
        if m is None:
            if any(x is not None for x in (lie, lse, val)):
                avisos.append(str(rot).strip())
            continue
        p, u, c, o = m
        linhas.append({"Parametro": p, "Unidade": u, "Casas": c, "Ordem": o,
                       "Valor": val, "LIE": lie, "LSE": lse})
    if not linhas:
        raise ValueError("Nenhum parâmetro reconhecido na aba Farol")
    return cab, linhas, avisos


def classificar(l):
    vc = arred(l["Valor"], l["Casas"])
    l["ValorComparado"] = vc
    l["LimiteViolado"], l["Afastamento"] = None, None
    if l["LIE"] is None and l["LSE"] is None:
        l["Status"] = "Sem especificação"
    elif l["Valor"] is None:
        l["Status"] = "Sem resultado"
    elif l["LIE"] is not None and vc < l["LIE"]:
        l["Status"], l["LimiteViolado"], l["Afastamento"] = "Fora", "LIE", vc - l["LIE"]
    elif l["LSE"] is not None and vc > l["LSE"]:
        l["Status"], l["LimiteViolado"], l["Afastamento"] = "Fora", "LSE", vc - l["LSE"]
    else:
        l["Status"] = "Dentro"
    if l["Afastamento"] is not None:
        l["Afastamento"] = arred(l["Afastamento"], 6)


def status_embarque(linhas):
    if all(l["Valor"] is None for l in linhas):
        return "Em andamento"
    if any(l["Status"] == "Fora" for l in linhas):
        return "Não conforme"
    if any(l["Status"] == "Sem resultado" for l in linhas):
        return "Pendente"
    return "Conforme"


def consolidar(pasta):
    """Lê a pasta e devolve (log, dEmbarque, fEmbarque) como listas de dicionários."""
    log, lidos = [], []
    for nome in sorted(os.listdir(pasta)):
        cam = os.path.join(pasta, nome)
        if not os.path.isfile(cam):
            continue
        mod = dt.datetime.fromtimestamp(os.path.getmtime(cam)).replace(microsecond=0)
        reg = {"Arquivo": nome, "Modificado": mod, "Status": None, "Motivo": None,
               "Navio": None, "Produto": None, "Data": None, "Parametros": None}
        if nome.startswith("~$"):
            reg.update(Status="Ignorado", Motivo="Arquivo temporário do Excel (~$)")
        elif not nome.lower().endswith(".xlsx"):
            reg.update(Status="Ignorado", Motivo="Formato diferente de .xlsx")
        else:
            try:
                cab, linhas, avisos = extrair(cam)
                reg.update(Status="OK com aviso" if avisos else "OK",
                           Motivo=("Rótulo não mapeado em tbParametros: " + "; ".join(avisos)) if avisos else None,
                           Navio=cab["Navio"], Produto=cab["Produto"], Data=cab["Data"], Parametros=len(linhas))
                lidos.append((reg, cab, linhas))
            except Exception as e:  # noqa: BLE001 - qualquer falha vira registro no Log
                msg = str(e) if isinstance(e, ValueError) else "Arquivo corrompido, aberto ou ilegível"
                reg.update(Status="Erro", Motivo=msg)
        log.append(reg)

    # R7: duplicados por navio + produto + data; mantém o modificado mais recente
    grupos = {}
    for item in lidos:
        reg, cab, _ = item
        chave = f"{cab['Navio'].upper()}|{cab['Produto'].upper()}|{cab['Data']:%Y-%m-%d}"
        grupos.setdefault(chave, []).append(item)
    dEmb, fEmb = [], []
    for chave, itens in grupos.items():
        itens.sort(key=lambda x: (-x[0]["Modificado"].timestamp(), x[0]["Arquivo"]))
        mantido = itens[0]
        for reg, _, _ in itens[1:]:
            reg.update(Status="Duplicado",
                       Motivo=f"Mesmo embarque (navio + produto + data) do arquivo '{mantido[0]['Arquivo']}'; não contado")
        reg, cab, linhas = mantido
        for l in linhas:
            classificar(l)
        st = status_embarque(linhas)
        dEmb.append({"IdEmbarque": chave, "Embarque": f"{cab['Navio']} {cab['Data']:%d/%m/%Y}",
                     "Arquivo": reg["Arquivo"], "Navio": cab["Navio"], "Cliente": cab["Cliente"],
                     "Produto": cab["Produto"], "Data": cab["Data"], "Mes": cab["Data"].replace(day=1),
                     "Massa": cab["Massa"],
                     "Avaliados": sum(l["Status"] in ("Dentro", "Fora") for l in linhas),
                     "Fora": sum(l["Status"] == "Fora" for l in linhas),
                     "SemResultado": sum(l["Status"] == "Sem resultado" for l in linhas),
                     "StatusEmbarque": st})
        for l in sorted(linhas, key=lambda x: x["Ordem"]):
            fEmb.append({"IdEmbarque": chave, "Arquivo": reg["Arquivo"], "Navio": cab["Navio"], "Cliente": cab["Cliente"],
                         "Produto": cab["Produto"], "Data": cab["Data"], "Massa": cab["Massa"], **l})
    dEmb.sort(key=lambda d: (d["Data"], d["Navio"]))
    fEmb.sort(key=lambda f: (f["Data"], f["Navio"], f["Ordem"]))
    return log, dEmb, fEmb


def indicadores(dEmb, fEmb, ini=None, fim=None, produto="Todos", navios=None, parametro=PARAM_UMIDADE):
    """Indicadores do painel para os filtros dados (caminho independente)."""
    sel = [d for d in dEmb
           if (ini is None or d["Data"] >= ini) and (fim is None or d["Data"] <= fim)
           and (produto == "Todos" or d["Produto"] == produto)
           and (navios is None or d["Navio"] in navios)]
    ids = {d["IdEmbarque"] for d in sel}
    fsel = [f for f in fEmb if f["IdEmbarque"] in ids]
    aval = [d for d in sel if d["StatusEmbarque"] in ("Conforme", "Não conforme")]
    conf = [d for d in aval if d["StatusEmbarque"] == "Conforme"]
    r = {"avaliados": len(aval), "conformes": len(conf), "nao_conformes": len(aval) - len(conf),
         "pct": len(conf) / len(aval) if aval else None,
         "fora": sum(f["Status"] == "Fora" for f in fsel)}
    # Pareto
    par = {}
    for f in fsel:
        if f["Status"] == "Fora":
            par[f["Parametro"]] = par.get(f["Parametro"], 0) + 1
    r["pareto"] = sorted(par.items(), key=lambda kv: (-kv[1], kv[0]))
    # Estatísticas por parâmetro (R4)
    est = {}
    for p, _, u, _, _ in PARAMETROS:
        vs = [f["Valor"] for f in fsel if f["Parametro"] == p and f["Valor"] is not None]
        av = [f for f in fsel if f["Parametro"] == p and f["Status"] in ("Dentro", "Fora")]
        fo = [f for f in av if f["Status"] == "Fora"]
        est[p] = {"n": len(vs), "media": statistics.mean(vs) if vs else None,
                  "dp": statistics.stdev(vs) if len(vs) > 1 else None,
                  "min": min(vs) if vs else None, "max": max(vs) if vs else None,
                  "fora": len(fo), "pct_fora": len(fo) / len(av) if av else None,
                  "maior_afast": max((abs(f["Afastamento"]) for f in fo), default=None), "unidade": u}
    um = [f for f in fsel if f["Parametro"] == PARAM_UMIDADE and f["Valor"] is not None]
    com_massa = [f for f in um if f["Massa"] > 0]
    sm = sum(f["Massa"] for f in com_massa)
    r["umidade_ponderada"] = sum(f["Massa"] * f["Valor"] for f in com_massa) / sm if sm else None
    r["umidade_sem_massa"] = len(um) - len(com_massa)
    r["estatisticas"] = est
    # Conformidade por mês
    meses = {}
    for d in aval:
        m = meses.setdefault(d["Mes"], [0, 0])
        m[0] += d["StatusEmbarque"] == "Conforme"
        m[1] += 1
    r["mensal"] = sorted((k, v[0] / v[1], v[1]) for k, v in meses.items())
    r["nao_conformes_lista"] = sorted([f for f in fsel if f["Status"] == "Fora"],
                                      key=lambda f: (f["Data"], f["Navio"]), reverse=True)
    r["serie"] = [f for f in fsel if f["Parametro"] == parametro]
    r["sel"] = sel
    return r


if __name__ == "__main__":
    import sys
    pasta = sys.argv[1]
    log, dEmb, fEmb = consolidar(pasta)
    print(f"Arquivos na pasta: {len(log)}")
    for k in ("OK", "OK com aviso", "Erro", "Ignorado", "Duplicado"):
        print(f"  {k}: {sum(r['Status'] == k for r in log)}")
    print(f"Embarques: {len(dEmb)} | linhas fato: {len(fEmb)}")
    for r in log:
        print(f"  [{r['Status']}] {r['Arquivo']} :: {r['Motivo'] or ''}")
    for d in dEmb:
        print(f"  {d['Data']:%d/%m/%Y} {d['Navio']:<16} {d['Produto']:<9} massa={d['Massa']:>9,.0f} "
              f"{d['StatusEmbarque']:<13} fora={d['Fora']} semres={d['SemResultado']}")
    for f in fEmb:
        if f["Status"] in ("Fora", "Sem resultado") or f["Parametro"] == "Umidade":
            print(f"    {f['Navio']:<16} {f['Parametro']:<26} v={f['Valor']} vc={f['ValorComparado']} "
                  f"LIE={f['LIE']} LSE={f['LSE']} {f['Status']} {f['LimiteViolado'] or ''} {f['Afastamento'] or ''}")
    i = indicadores(dEmb, fEmb)
    print({k: i[k] for k in ("avaliados", "conformes", "nao_conformes", "pct", "fora",
                             "umidade_ponderada", "umidade_sem_massa", "pareto")})
