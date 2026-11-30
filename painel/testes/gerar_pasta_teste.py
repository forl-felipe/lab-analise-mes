"""Gera uma pasta de planilhas de embarque FICTÍCIAS para testar o painel.

Os arquivos imitam apenas as partes do modelo real que o painel lê:
  - aba NAVIO: cabeçalho (NAVIO :, CLIENTE :, PRODUTO:, INÍCIO:) nas mesmas células;
  - aba Farol automático, em dois modelos (antigo: linhas 8-16, carga em E6;
    novo: "Farol automático (3)", linhas 11-21, carga em F6).
Todos os navios se chamam "NAVIO TESTE nn" e os valores são inventados.
Inclui os casos de borda da seção 13 da especificação.

Uso: python gerar_pasta_teste.py <pasta_destino>
"""
import datetime as dt
import os
import shutil
import sys

import openpyxl

# Limites fictícios por produto: parâmetro -> (LIE, LSE); None = sem limite
LIMITES = {
    "PBF/MB45": {"Fe (%)": (65.5, None), "SiO2 (%)": (None, 3.0), "P (%)": (None, 0.07),
                 "CaO": (None, None), "B2": (0.45, 0.55),
                 "Compressão -12,5+10 (kgf)": (240, None), "Compressão -16,0+12,5 (kgf)": (260, None),
                 "Tamboramento (%)": (93.1, None), "Finos (%)": (None, 2.5), "Umidade (%)": (None, 2.8)},
    "PDR/STD": {"Fe (%)": (67.0, None), "SiO2 (%)": (None, 2.18), "P (%)": (None, 0.07),
                "CaO": (0.75, None), "B2": (None, None),
                "Compressão -12,5+10 (kgf)": (245, None), "Compressão -16,0+12,5 (kgf)": (275, None),
                "Tamboramento (%)": (93.2, None), "Finos (%)": (None, 2.2), "Umidade (%)": (None, 2.8)},
    "PBF/HB": {"Fe (%)": (65.4, None), "SiO2 (%)": (None, 2.8), "P (%)": (None, 0.07),
               "CaO": (None, None), "B2": (0.95, None),
               "Compressão -12,5+10 (kgf)": (240, None), "Compressão -16,0+12,5 (kgf)": (260, None),
               "Tamboramento (%)": (93.1, None), "Finos (%)": (None, 2.5), "Umidade (%)": (None, 2.8)},
    "PBF/STD": {"Fe (%)": (65.4, None), "SiO2 (%)": (None, 3.0), "P (%)": (None, 0.072),
                "CaO": (None, None), "B2": (0.75, None),
                "Compressão -12,5+10 (kgf)": (240, None), "Compressão -16,0+12,5 (kgf)": (260, None),
                "Tamboramento (%)": (93.1, None), "Finos (%)": (None, 2.5), "Umidade (%)": (None, 2.8)},
}
ORDEM_NOVO = ["Fe (%)", "SiO2 (%)", "P (%)", "CaO", "B2", None,
              "Compressão -12,5+10 (kgf)", "Compressão -16,0+12,5 (kgf)", "Tamboramento (%)",
              "Finos (%)", "Umidade (%)"]
ORDEM_ANTIGO = ["Fe (%)", "SiO2 (%)", "P (%)", "CaO(%)", "Compressão -12,5+10 (kgf)",
                "Compressão -16,0+12,5 (kgf)", "Tamboramento (%)", "Finos (%)", "Umidade (%)"]

# Valores típicos (dentro) por produto
BASE = {
    "PBF/MB45": {"Fe (%)": 66.62, "SiO2 (%)": 2.41, "P (%)": 0.058, "CaO": 1.21, "B2": 0.51,
                 "Compressão -12,5+10 (kgf)": 246.3, "Compressão -16,0+12,5 (kgf)": 279.6,
                 "Tamboramento (%)": 93.42, "Finos (%)": 1.77, "Umidade (%)": 2.41},
    "PDR/STD": {"Fe (%)": 67.18, "SiO2 (%)": 1.98, "P (%)": 0.055, "CaO": 0.96, "B2": 0.47,
                "Compressão -12,5+10 (kgf)": 262.0, "Compressão -16,0+12,5 (kgf)": 296.5,
                "Tamboramento (%)": 93.78, "Finos (%)": 1.78, "Umidade (%)": 2.36},
    "PBF/HB": {"Fe (%)": 65.92, "SiO2 (%)": 2.51, "P (%)": 0.061, "CaO": 2.71, "B2": 1.02,
               "Compressão -12,5+10 (kgf)": 251.0, "Compressão -16,0+12,5 (kgf)": 271.4,
               "Tamboramento (%)": 93.51, "Finos (%)": 1.74, "Umidade (%)": 2.47},
    "PBF/STD": {"Fe (%)": 65.77, "SiO2 (%)": 2.69, "P (%)": 0.066, "CaO": 2.13, "B2": 0.79,
                "Compressão -12,5+10 (kgf)": 245.2, "Compressão -16,0+12,5 (kgf)": 266.8,
                "Tamboramento (%)": 93.33, "Finos (%)": 1.68, "Umidade (%)": 2.52},
}

# Embarques fictícios: (nº, navio, cliente, produto, data, massa, modelo, ajustes, extras)
# ajustes: {rótulo: valor} sobrepõe o valor base (None = resultado em branco)
EMBARQUES = [
    (101, "NAVIO TESTE 01", "CLIENTE A", "PBF/MB45", dt.datetime(2026, 6, 3, 8, 0), 78350, "antigo", {}, {}),
    (102, "NAVIO TESTE 02", "CLIENTE B", "PDR/STD", dt.datetime(2026, 6, 14, 13, 0), 64006, "antigo",
     {"Umidade (%)": 2.80}, {}),                                   # igual ao limite -> Dentro
    (103, "NAVIO TESTE 03", "CLIENTE C", "PBF/STD", "19/06/2026 - 08:55", 170816, "novo",
     {"Umidade (%)": 2.84}, {}),                                   # data como texto; 2,84 -> 2,8 Dentro
    (104, "NAVIO TESTE 04", "CLIENTE A", "PBF/MB45", dt.datetime(2026, 7, 2), 80291, "novo",
     {"B2": 0.56, "Umidade (%)": 2.85}, {}),                       # B2 acima de LSE; 2,85 -> 2,9 Fora
    (105, "NAVIO TESTE 05", "CLIENTE B", "PDR/STD", dt.datetime(2026, 7, 15), 65120, "novo",
     {"Fe (%)": 66.94}, {}),                                       # Fe 66,94 -> 66,9 < 67,0 Fora
    (106, "NAVIO TESTE 06", "CLIENTE D", "PBF/STD", dt.datetime(2026, 7, 28), 150300, "novo", {}, {}),
    (107, "NAVIO TESTE 07", "CLIENTE A", "PBF/MB45", dt.datetime(2026, 8, 6), 76540, "novo",
     {"Umidade (%)": "2,75"}, {}),                                 # número gravado como texto com vírgula
    (108, "NAVIO TESTE 08", "CLIENTE C", "PBF/STD", dt.datetime(2026, 8, 19), 168900, "novo",
     {"Compressão -16,0+12,5 (kgf)": 258.4, "Umidade (%)": 2.93}, {}),
    (109, "NAVIO TESTE 09", "CLIENTE B", "PDR/STD", dt.datetime(2026, 8, 30), 63000, "novo",
     {"CaO": None}, {}),                                           # resultado em branco -> Pendente
    (110, "NAVIO TESTE 10", "CLIENTE A", "PBF/MB45", dt.datetime(2026, 9, 9), 79010, "novo",
     {"Finos (%)": 2.62}, {}),
    (111, "NAVIO TESTE 11", "CLIENTE D", "PBF/STD", dt.datetime(2026, 9, 21), 171200, "novo", {},
     {"rotulo_extra": ("Mn (%)", 0.07)}),                          # rótulo não mapeado -> aviso no Log
    (112, "NAVIO TESTE 12", "CLIENTE B", "PDR/STD", dt.datetime(2026, 10, 4), 64800, "novo",
     {"Umidade (%)": 2.68}, {}),
    (113, "NAVIO TESTE 13", "CLIENTE A", "PBF/MB45", dt.datetime(2026, 10, 17), None, "novo", {}, {}),  # massa vazia -> 0
    (114, "NAVIO TESTE 14", "CLIENTE C", "PBF/STD", dt.datetime(2026, 10, 29), 169500, "novo",
     {"Fe (%)": 65.36, "P (%)": 0.0725}, {}),                      # 65,36 -> 65,4 = LIE Dentro; P 0,0725 -> 0,073 Fora
    (115, "NAVIO TESTE 15", "CLIENTE B", "PDR/STD", dt.datetime(2026, 11, 8), 64100, "novo", {}, {}),
    (116, "NAVIO TESTE 16", "CLIENTE A", "PBF/MB45", dt.datetime(2026, 11, 20), 78900, "novo",
     {"SiO2 (%)": 3.04}, {}),                                      # 3,04 -> 3,04 > 3,0 Fora (2 casas)
    (117, "NAVIO TESTE 17", "CLIENTE D", "PBF/MB45", dt.datetime(2026, 11, 29), None, "novo",
     "EM_ANDAMENTO", {}),                                          # sem nenhum resultado
    (120, "NAVIO TESTE 20", "CLIENTE E", "PBF/HB", dt.datetime(2026, 9, 14), 152400, "novo", {},
     {"produto_so_no_farol": True, "sem_inicio": True, "final": 152400}),  # produto na aba Farol; FINAL: = número
    (121, "NAVIO TESTE 21", "CLIENTE E", "PBF/HB", dt.datetime(2026, 10, 22), 149800, "novo",
     {"Umidade (%)": 2.98}, {"produto_so_no_nome": True, "sem_inicio": True,
                             "final": "23/10/2026 - 04:10"}),      # produto só no nome; data do FIM
    (122, "NAVIO TESTE 22", "CLIENTE C", "PDR/STD", dt.datetime(2026, 11, 2), 63900, "novo", {},
     {"sem_inicio": True, "nome_sem_data": True}),                 # nenhuma data -> Erro
]


def nome_arquivo(n, navio, produto, data, extras=None):
    extras = extras or {}
    d = data if isinstance(data, str) else data.strftime("%d-%m-%Y")
    d = d[:10].replace("/", "-")
    if extras.get("nome_sem_data"):
        return f"{n:03d} - {produto.replace('/', '-')} - {navio}.xlsx"
    if extras.get("produto_so_no_nome"):
        return f"{n:03d} - CX 9 - {produto.replace('/', ' ')} - {navio}.xlsx"   # sem data no nome
    return f"{n:03d} - {produto.replace('/', '-')} - {navio} - {d}.xlsx"


def aba_navio(wb, navio, cliente, produto, data, massa, extras=None):
    extras = extras or {}
    ws = wb.create_sheet("NAVIO")
    ws["A1"] = "LABORATÓRIO DE CONTROLE DE EMBARQUE (DADOS FICTÍCIOS)"
    ws["A5"], ws["C5"] = "NAVIO :", navio
    ws["N5"], ws["R5"] = "TMN:", massa
    ws["AB5"], ws["AD5"] = "INÍCIO:", (None if extras.get("sem_inicio") else data)
    ws["A6"], ws["C6"] = "CLIENTE :", cliente
    ws["U6"], ws["Y6"] = "PRODUTO:", (None if extras.get("produto_so_no_farol") or extras.get("produto_so_no_nome")
                                     else produto)
    ws["AB6"], ws["AD6"] = "FINAL:", extras.get("final")      # rótulo logo depois do produto vazio
    ws["A8"] = "MÉDIAS"


def valores(produto, ajustes):
    v = dict(BASE[produto])
    if ajustes == "EM_ANDAMENTO":
        return {k: None for k in v}
    for k, x in ajustes.items():
        v[k] = x
    return v


def farol_antigo(wb, navio, cliente, produto, massa, vals):
    ws = wb.create_sheet("Farol automático")
    ws["B1"] = "EMBARQUES"
    ws["C4"] = "Conformidade Embarque - Atendimento aos Limites de Produto"
    ws["B5"], ws["C5"], ws["E5"] = f"NAVIO {navio} p/ {cliente}", " Limites", "Carga  TMN"
    ws["B6"], ws["C6"], ws["D6"], ws["E6"] = "Produto:      Indicadores", "Inf", "Sup", massa
    lim = LIMITES[produto]
    for i, rot in enumerate(ORDEM_ANTIGO):
        chave = "CaO" if rot == "CaO(%)" else rot
        r = 8 + i
        lie, lse = lim[chave]
        ws.cell(r, 2, rot)
        if lie is not None:
            ws.cell(r, 3, lie)
        if lse is not None:
            ws.cell(r, 4, lse)
        if vals[chave] is not None:
            ws.cell(r, 5, vals[chave])


def farol_novo(wb, navio, cliente, produto, massa, vals, extras, nome_aba="Farol automático (3)"):
    ws = wb.create_sheet(nome_aba)
    ws["B2"] = cliente
    ws["B3"] = "CONFORMIDADE DE EMBARQUE — ATENDIMENTO AOS LIMITES DE PRODUTO"
    ws["B5"], ws["D5"], ws["F5"] = "NAVIO", "PRODUTO", "CARGA (TMN)"
    ws["B6"], ws["D6"] = navio, (None if extras.get("produto_so_no_nome") else produto)
    ws["F6"] = massa if massa is not None else ""      # fórmula do modelo devolve "" quando vazio
    ws["B8"] = "FAROL DE CONFORMIDADE"
    ws["B9"], ws["C9"], ws["D9"], ws["E9"], ws["F9"] = "Indicador", "Lim. Inf.", "Lim. Sup.", "Valor", "Status"
    ws["B10"] = "QUÍMICO"
    lim = LIMITES[produto]
    r = 11
    for rot in ORDEM_NOVO:
        if rot is None:
            ws.cell(r, 2, "FÍSICO")
            r += 1
            continue
        lie, lse = lim[rot]
        ws.cell(r, 2, rot)
        ws.cell(r, 3, lie if lie is not None else "")   # o modelo novo grava "" quando não há limite
        ws.cell(r, 4, lse if lse is not None else "")
        if vals[rot] is not None:
            ws.cell(r, 5, vals[rot])
        ws.cell(r, 6, "●")
        r += 1
    if "rotulo_extra" in extras:
        rot, v = extras["rotulo_extra"]
        ws.cell(r, 2, rot)
        ws.cell(r, 5, v)
        r += 1
    ws.cell(r, 2, "● Conforme   ● Não conforme")


def gerar(destino):
    if os.path.isdir(destino):
        shutil.rmtree(destino)
    os.makedirs(destino)
    criados = []
    for n, navio, cliente, produto, data, massa, modelo, ajustes, extras in EMBARQUES:
        wb = openpyxl.Workbook()
        wb.remove(wb.active)
        aba_navio(wb, navio, cliente, produto, data, massa, extras)
        wb.create_sheet("Repasse")
        vals = valores(produto, ajustes)
        if modelo == "antigo":
            farol_antigo(wb, navio, cliente, produto, massa, vals)
        else:
            nome = "Farol automático " if n == 106 else "Farol automático (3)"   # espaço no fim, como no 078
            farol_novo(wb, navio, cliente, produto, massa, vals, extras, nome)
        wb.create_sheet("limites")
        caminho = os.path.join(destino, nome_arquivo(n, navio, produto, data, extras))
        wb.save(caminho)
        criados.append(caminho)

    # Duplicado: mesmo embarque (navio + produto + data) com outro nome de arquivo
    orig = [c for c in criados if "NAVIO TESTE 10" in c][0]
    shutil.copy(orig, orig.replace(".xlsx", " - copia.xlsx"))
    # Arquivo fora do modelo: sem aba Farol
    wb = openpyxl.Workbook()
    wb.active.title = "NAVIO"
    wb.active["A1"] = "Planilha que não segue o modelo"
    wb.save(os.path.join(destino, "118 - FORA DO MODELO.xlsx"))
    # Subpasta (só é lida com cfgSubpastas = Sim)
    os.makedirs(os.path.join(destino, "Arquivo morto"))
    shutil.copy(criados[0], os.path.join(destino, "Arquivo morto", "001 - copia antiga.xlsx"))
    # Arquivo corrompido
    with open(os.path.join(destino, "119 - CORROMPIDO.xlsx"), "wb") as f:
        f.write(b"isto nao e um arquivo xlsx valido" * 10)
    # Arquivo temporário do Excel (deve ser ignorado)
    with open(os.path.join(destino, "~$101 - PBF-MB45 - NAVIO TESTE 01.xlsx"), "wb") as f:
        f.write(b"\x00" * 165)
    # Outro formato (deve ser ignorado)
    with open(os.path.join(destino, "Leia-me.txt"), "w", encoding="utf-8") as f:
        f.write("Pasta de teste com dados fictícios.\n")
    print(f"{len(os.listdir(destino))} arquivos gerados em {destino}")


if __name__ == "__main__":
    gerar(sys.argv[1] if len(sys.argv) > 1 else os.path.join(os.path.dirname(__file__), "pasta_teste"))
