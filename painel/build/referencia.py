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
import re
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


def data(v, hoje=None):
    """Data plausível (01/01/2015 a hoje + 90 dias) a partir de data, número de série ou texto."""
    hoje = hoje or dt.date.today()
    d = None
    if v is None:
        return None
    if isinstance(v, dt.datetime):
        d = v.date()
    elif isinstance(v, dt.date):
        d = v
    elif isinstance(v, (int, float)):
        try:
            d = (dt.datetime(1899, 12, 30) + dt.timedelta(days=v)).date()
        except OverflowError:
            d = None
    else:
        t = str(v).strip()
        primeiro = t.split(" ")[0] if t else ""
        partes = [x for x in re.split(r"[/.\-]", primeiro) if x != ""]
        try:
            n = [int(x) for x in partes]
            if len(n) == 3:
                ano = n[2] + 2000 if n[2] < 100 else n[2]
                d = dt.date(ano, n[1], n[0])
        except ValueError:
            d = None
    if d is not None and dt.date(2015, 1, 1) <= d <= hoje + dt.timedelta(days=90):
        return d
    return None


def data_nome(nome):
    sem_ext = nome.rsplit(".", 1)[0]
    achadas = [data(p) for p in re.split(r"[ _]", sem_ext) if p and len(re.split(r"[/.\-]", p)) == 3]
    achadas = [d for d in achadas if d]
    return achadas[-1] if achadas else None


def produto(v):
    t = "" if v is None else str(v).strip().upper()
    partes = [x for x in re.split(r"[ /\-_]", t) if x]
    if len(partes) == 1 and len(partes[0]) > 3 and partes[0][:3] in ("PBF", "PDR"):
        partes = [partes[0][:3], partes[0][3:]]
    if not t or t.endswith(":") or not partes:
        return None
    if len(partes) == 1:
        return partes[0]
    return partes[0] + "/" + partes[1] + ((" " + " ".join(partes[2:])) if len(partes) > 2 else "")


def produto_nome(nome):
    partes = [x for x in re.split(r"[ \-_/]", nome.upper()) if x]
    for i, x in enumerate(partes):
        if x.startswith("PBF") or x.startswith("PDR"):
            if len(x) > 3:
                return produto(x)
            if i + 1 < len(partes):
                return produto(x + "/" + partes[i + 1])
            return None
    return None


def arred(v, casas):
    """Arredondamento comercial (0,5 sobe) sobre o valor com 15 algarismos significativos."""
    if v is None or casas is None:
        return v
    d = Decimal(format(v, ".15g"))
    return float(d.quantize(Decimal(1).scaleb(-int(casas)), rounding=ROUND_HALF_UP))


def vazio(v):
    return v is None or str(v).strip() == ""


def eh_rotulo(v):
    return isinstance(v, str) and v.strip().endswith(":")


def valor_apos(linhas, rotulos):
    """Primeiro valor não vazio à direita do rótulo, parando no próximo rótulo (texto terminado em ':')."""
    if isinstance(rotulos, str):
        rotulos = [rotulos]
    for r in linhas:
        ns = [norm(c) for c in r]
        pos = next((i for i, c in enumerate(ns) if c in rotulos), None)
        if pos is None:
            continue
        for c in r[pos + 1:]:
            if eh_rotulo(c):
                break
            if not vazio(c):
                return c
    return None


def extrair(caminho):
    """Devolve (cabecalho, linhas, avisos_rotulo) ou levanta ValueError com o motivo."""
    nome = os.path.basename(caminho)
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
    far = [list(r) for r in wb[farois[0]].iter_rows(max_row=60, max_col=30, values_only=True)]

    def abaixo(contem, exato):
        for i in range(len(far) - 1):
            for j, c in enumerate(far[i]):
                if (norm(c) == contem) if exato else (contem in norm(c)):
                    return far[i + 1][j] if j < len(far[i + 1]) else None
        return None

    navio = valor_apos(nav, "NAVIO")
    cliente = valor_apos(nav, "CLIENTE")
    p_nav = produto(valor_apos(nav, "PRODUTO"))
    antigo = next((c for r in far for c in r if isinstance(c, str) and norm(c).startswith("PRODUTO")
                   and "INDICADORES" in c.upper()), None)
    p_far = produto(abaixo("PRODUTO", True))
    if p_far is None and antigo:
        u = antigo.upper()
        p_far = produto(u.split("PRODUTO:", 1)[1].split("INDICADORES", 1)[0]) if "PRODUTO:" in u else None
    p_nome = produto_nome(nome)
    prod = p_nav or p_far or p_nome
    av_prod = (None if p_nav else "produto lido da aba Farol" if p_far
               else "produto lido do nome do arquivo" if p_nome else None)
    d_ini = data(valor_apos(nav, ["INÍCIO", "INICIO"]))
    d_fim = data(valor_apos(nav, ["FIM", "FINAL"]))
    d_nome = data_nome(nome)
    dataemb = d_ini or d_fim or d_nome
    av_data = (None if d_ini else "data de início ausente: usada a data de fim" if d_fim
               else "data de início ausente: usada a data do nome do arquivo" if d_nome else None)
    if navio is None:
        raise ValueError("Nome do navio não encontrado na aba NAVIO (rótulo 'NAVIO :')")
    if prod is None:
        raise ValueError("Produto não encontrado (aba NAVIO, aba Farol e nome do arquivo)")
    if dataemb is None:
        raise ValueError("Data não encontrada (INÍCIO, FIM/FINAL e nome do arquivo)")
    cab = {"Navio": str(navio).strip(),
           "Cliente": "NÃO INFORMADO" if vazio(cliente) else str(cliente).strip().upper(),
           "Produto": prod, "Data": dataemb,
           "Aviso": "; ".join(x for x in (av_prod, av_data) if x) or None}
    pos = next((i for i, r in enumerate(far) if {"INF", "LIM.INF."} & {norm(c) for c in r}), None)
    if pos is None:
        raise ValueError("Cabeçalho de limites ('Inf' ou 'Lim. Inf.') não encontrado na aba Farol")
    ns = [norm(c) for c in far[pos]]
    col_lie = next(i for i, c in enumerate(ns) if c in ("INF", "LIM.INF."))
    m = num(abaixo("CARGA", False))
    cab["Massa"] = m if m is not None else 0.0
    linhas, avisos = [], []
    for r in far[pos + 1:]:
        rot = r[col_lie - 1] if col_lie >= 1 else None
        if vazio(rot):
            continue
        g = lambda k: r[k] if k < len(r) else None
        lie, lse, val = num(g(col_lie)), num(g(col_lie + 1)), num(g(col_lie + 2))
        mp = MAPA.get(norm(rot))
        if mp is None:
            if any(x is not None for x in (lie, lse, val)):
                avisos.append(str(rot).strip())
            continue
        p, u, c, o = mp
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
               "Navio": None, "Cliente": None, "Produto": None, "Data": None, "Parametros": None, "Pasta": ""}
        if nome.startswith("~$"):
            reg.update(Status="Ignorado", Motivo="Arquivo temporário do Excel (~$)")
        elif not nome.lower().endswith(".xlsx"):
            reg.update(Status="Ignorado", Motivo="Formato diferente de .xlsx")
        else:
            try:
                cab, linhas, avisos = extrair(cam)
                motivo = "; ".join(x for x in (cab["Aviso"], ("rótulo não mapeado em tbParametros: " + ", ".join(avisos))
                                                  if avisos else None) if x) or None
                reg.update(Status="OK com aviso" if motivo else "OK", Motivo=motivo, Cliente=cab["Cliente"],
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


def agregado(grupo_emb, grupo_fato):
    """Indicadores de um grupo de embarques (por produto ou por cliente)."""
    aval = [d for d in grupo_emb if d["StatusEmbarque"] in ("Conforme", "Não conforme")]
    conf = [d for d in aval if d["StatusEmbarque"] == "Conforme"]
    m_aval = sum(d["Massa"] for d in aval)
    m_conf = sum(d["Massa"] for d in conf)
    fora = [f for f in grupo_fato if f["Status"] == "Fora"]
    cont = {}
    for f in fora:
        cont[f["Parametro"]] = cont.get(f["Parametro"], 0) + 1
    ordem = {p[0]: p[4] for p in PARAMETROS}
    critico = sorted(cont.items(), key=lambda kv: (-kv[1], ordem[kv[0]]))[0] if cont else None
    um = [f for f in grupo_fato if f["Parametro"] == PARAM_UMIDADE and f["Valor"] is not None and f["Massa"] > 0]
    sm = sum(f["Massa"] for f in um)
    return {"n": len(grupo_emb), "aval": len(aval), "conf": len(conf),
            "pct": len(conf) / len(aval) if aval else None,
            "massa": sum(d["Massa"] for d in grupo_emb), "massa_aval": m_aval, "massa_conf": m_conf,
            "pct_massa": m_conf / m_aval if m_aval else None, "fora": len(fora),
            "pend": sum(d["StatusEmbarque"] in ("Pendente", "Em andamento") for d in grupo_emb),
            "critico": critico, "umid": sum(f["Massa"] * f["Valor"] for f in um) / sm if sm else None}


def indicadores(dEmb, fEmb, ini=None, fim=None, produto="Todos", navios=None, parametro=PARAM_UMIDADE,
                cliente="Todos"):
    """Indicadores do painel para os filtros dados (caminho independente)."""
    sel = [d for d in dEmb
           if (ini is None or d["Data"] >= ini) and (fim is None or d["Data"] <= fim)
           and (produto == "Todos" or d["Produto"] == produto)
           and (cliente == "Todos" or d["Cliente"] == cliente)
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
    # Gestão: massa, por produto, por cliente, matriz e maiores afastamentos
    g = agregado(sel, fsel)
    r.update(massa_total=g["massa"], massa_aval=g["massa_aval"], massa_conf=g["massa_conf"], pct_massa=g["pct_massa"])
    for chave, campo in (("por_produto", "Produto"), ("por_cliente", "Cliente")):
        nomes = {d[campo] for d in sel}
        lista = []
        for nm in nomes:
            ge = [d for d in sel if d[campo] == nm]
            ids_g = {d["IdEmbarque"] for d in ge}
            lista.append((nm, agregado(ge, [f for f in fsel if f["IdEmbarque"] in ids_g])))
        r[chave] = sorted(lista, key=lambda kv: (-kv[1]["n"], kv[0]))
    r["matriz"] = {}
    for nm, _ in r["por_produto"]:
        for p in PARAMETROS:
            av = [f for f in fsel if f["Produto"] == nm and f["Parametro"] == p[0] and f["Status"] in ("Dentro", "Fora")]
            r["matriz"][(nm, p[0])] = (sum(f["Status"] == "Fora" for f in av) / len(av)) if av else None
    fora = [f for f in fsel if f["Status"] == "Fora"]
    for f in fora:
        lim = f["LIE"] if f["LimiteViolado"] == "LIE" else f["LSE"]
        f["AfastRel"] = f["Afastamento"] / abs(lim) if lim else None
    r["top_afast"] = sorted(fora, key=lambda f: -abs(f["AfastRel"] or 0))[:10]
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
