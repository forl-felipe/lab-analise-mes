#!/usr/bin/env python3
"""Gera o material de cobertura (agenda .ics + guia HTML) a partir da line-up
do Porto de Ubu e do POP SMIN-POP-GEA-001 rev. 13 (Limites de Processo).

Para atualizar: edite NAVIOS (e, se o POP mudar, PRODUTOS) e rode
    python3 gerar.py
"""
from datetime import datetime, timedelta, timezone
from html import escape
from pathlib import Path

AQUI = Path(__file__).parent
LINEUP_DATA = "05/12/2026 ~11:00"
COBERTURA = ("05/12/2026", "13/12/2026")
FUSO = timezone(timedelta(hours=-3))  # America/Sao_Paulo (sem horário de verão)

# ---------------------------------------------------------------------------
# Limites de EMBARQUE (GPO) e PROCESSO (GPU) — POP SMIN-POP-GEA-001 rev. 13
# linha = (parâmetro, mín, alvo, máx, faixa 1 IPP, faixa 2 IPP)
# ---------------------------------------------------------------------------
PRODUTOS = {
    "PDR/STD": {
        "nome": "Pelota Redução Direta – Standard",
        "concentrado": "CNS (SiO₂ alvo 1,65 / máx 1,99 · Pc alvo 0,065 / máx 0,075)",
        "cor": "#0f766e",
        "embarque": [
            ("Fe (%)", "67,00", "67,22", "–", "67,11 – 67,33", "67,00 – 67,44"),
            ("SiO₂ (%)", "–", "1,87", "2,18", "1,71 – 2,03", "1,56 – 2,18"),
            ("P (%)", "–", "0,065", "0,070", "0,062 – 0,068", "0,060 – 0,070"),
            ("CaO (%)", "0,75", "0,80", "–", "0,77 – 0,83", "0,75 – 0,85"),
            ("Tamboramento (%)", "93,2", "93,3", "–", "93,2 – 93,4", "93,2 – 93,4"),
            ("CCS 12,5+10,0 (kgf/pel.)", "245", "260", "–", "252 – 268", "245 – 275"),
            ("CCS 16+12,5 (kgf/pel.)", "275", "285", "–", "280 – 290", "275 – 295"),
            ("Finos (%)", "–", "1,5", "2,2", "< 1,86", "1,86 – 2,2"),
            ("Umidade (%)", "–", "1,8", "2,8", "< 2,31", "2,31 – 2,8"),
            ("CLI 850 °C (%)", "–", "9,5", "13", "< 11,3", "11,3 – 13"),
            ("CLI 950 °C (%)", "–", "18", "32", "< 25,1", "25,1 – 32"),
        ],
        "processo": [
            ("Fe (%)", "67,19", "67,42", "–", "67,30 – 67,54", "67,19 – 67,65"),
            ("SiO₂ (%)", "–", "1,80", "2,05", "1,67 – 1,93", "1,55 – 2,05"),
            ("P (%)", "–", "0,065", "0,074", "0,060 – 0,070", "0,056 – 0,074"),
            ("CaO (%)", "0,65", "0,80", "–", "0,72 – 0,88", "0,65 – 0,95"),
            ("Tamboramento (%)", "93,0", "93,5", "–", "93,2 – 93,8", "93,0 – 94,0"),
            ("CCS 12,5+10,0 (kgf/pel.)", "245", "270", "–", "257 – 283", "245 – 295"),
            ("CCS 16+12,5 (kgf/pel.)", "275", "290", "–", "282 – 298", "275 – 305"),
            ("Finos (%)", "–", "1,35", "1,80", "< 1,58", "1,58 – 1,80"),
            ("Relação granul.", "0,5", "0,8", "1,2", "0,65 – 0,95", "0,5 – 1,2"),
        ],
        "atencao": [
            "Fe mín 67,00 com alvo 67,22: folga de só 0,22 p.p. É o químico mais apertado.",
            "Tamboramento mín 93,2 com alvo 93,3: folga de 0,1. Faixa 1 e faixa 2 são iguais (93,2–93,4), então qualquer queda já preocupa.",
            "CaO mín 0,75 (alvo 0,80): acompanhar a dosagem de calcário.",
            "SiO₂ do embarque sai acima do produzido por causa do coating (alvo 1,87 no embarque x 1,80 no forno). Máx 2,18.",
            "CLI 850 °C (máx 13) e CLI 950 °C (máx 32) só existem no embarque.",
            "CCS 16+12,5 mín 275 (alvo 285): folga de 10 kgf.",
            "Coating de serpentinito + bentonita ou bauxita + bentonita até 3,3 kg/t, salvo se o cliente pediu sem coating.",
            "Produção só com coque (ou coque + moinha) e aglomerante orgânico.",
        ],
    },
    "PBF/STD": {
        "nome": "Pelota Alto-Forno – Standard",
        "concentrado": "CHS (SiO₂ alvo 2,10 / máx 2,80 · Pc alvo 0,065 / máx 0,075)",
        "cor": "#1d4ed8",
        "embarque": [
            ("Fe (%)", "65,40", "66,20", "–", "65,79 – 66,61", "65,4 – 67,0"),
            ("SiO₂ (%)", "–", "2,30", "3,00", "1,94 – 2,66", "1,6 – 3,0"),
            ("P (%)", "–", "0,065", "0,070", "0,062 – 0,068", "0,060 – 0,070"),
            ("B2", "0,75", "0,80", "–", "0,77 – 0,83", "0,75 – 0,85"),
            ("Tamboramento (%)", "93,1", "93,2", "–", "93,1 – 93,3", "93,1 – 93,3"),
            ("CCS 12,5+10,0 (kgf/pel.)", "240", "250", "–", "245 – 255", "240 – 260"),
            ("CCS 16+12,5 (kgf/pel.)", "260", "265", "–", "262 – 268", "260 – 270"),
            ("Finos (%)", "–", "1,50", "2,50", "< 2,01", "2,01 – 2,5"),
            ("Umidade (%)", "–", "1,80", "2,80", "< 2,31", "2,31 – 2,8"),
        ],
        "processo": [
            ("Fe (%)", "65,1", "66,2", "–", "65,64 – 66,76", "65,1 – 67,3"),
            ("SiO₂ (%)", "–", "2,30", "3,20", "1,84 – 2,76", "1,4 – 3,2"),
            ("P (%)", "–", "0,065", "0,074", "0,060 – 0,070", "0,056 – 0,074"),
            ("B2", "0,75", "0,80", "–", "0,77 – 0,83", "0,75 – 0,85"),
            ("Tamboramento (%)", "92,8", "93,4", "–", "93,1 – 93,7", "92,8 – 94,0"),
            ("CCS 12,5+10,0 (kgf/pel.)", "240", "260", "–", "250 – 270", "240 – 280"),
            ("CCS 16+12,5 (kgf/pel.)", "260", "280", "–", "270 – 291", "260 – 301"),
            ("Finos (%)", "–", "1,35", "2,10", "< 1,73", "1,73 – 2,1"),
            ("Relação granul.", "0,5", "0,8", "1,2", "0,65 – 0,95", "0,5 – 1,2"),
        ],
        "atencao": [
            "B2 mín 0,75 com alvo 0,80: folga de 0,05. A basicidade é o ponto crítico.",
            "Tamboramento mín 93,1 com alvo 93,2: folga de 0,1.",
            "Fe mín 65,40 · SiO₂ máx 3,00 · P máx 0,070.",
            "Não confundir com a PBF/MB45: B2 alvo 0,80 aqui x 0,45 (máx 0,55) lá. Atenção a pilha e transição.",
        ],
    },
    "PBF/MB45": {
        "nome": "Pelota Alto-Forno – Média Basicidade 0,45",
        "concentrado": "CHS (SiO₂ alvo 2,10 / máx 2,80 · Pc alvo 0,065 / máx 0,075)",
        "cor": "#7c3aed",
        "embarque": [
            ("Fe (%)", "66,10", "66,80", "–", "66,44 – 67,16", "66,1 – 67,5"),
            ("SiO₂ (%)", "–", "2,20", "3,00", "1,79 – 2,61", "1,4 – 3,0"),
            ("P (%)", "–", "0,065", "0,070", "0,062 – 0,068", "0,060 – 0,070"),
            ("B2", "–", "0,45", "0,55", "0,40 – 0,50", "0,35 – 0,55"),
            ("Tamboramento (%)", "93,1", "93,3", "–", "93,2 – 93,4", "93,1 – 93,5"),
            ("CCS 12,5+10,0 (kgf/pel.)", "240", "250", "–", "245 – 255", "240 – 260"),
            ("CCS 16+12,5 (kgf/pel.)", "260", "265", "–", "262 – 268", "260 – 270"),
            ("Finos (%)", "–", "1,50", "2,50", "< 2,01", "2,01 – 2,5"),
            ("Umidade (%)", "–", "1,80", "2,80", "< 2,31", "2,31 – 2,8"),
        ],
        "processo": [
            ("Fe (%)", "66,0", "66,8", "–", "66,39 – 67,21", "66,0 – 67,6"),
            ("SiO₂ (%)", "–", "2,20", "3,00", "1,79 – 2,61", "1,4 – 3,0"),
            ("P (%)", "–", "0,065", "0,074", "0,060 – 0,070", "0,056 – 0,074"),
            ("B2", "–", "0,45", "0,55", "0,40 – 0,50", "0,35 – 0,55"),
            ("Tamboramento (%)", "92,8", "93,4", "–", "93,1 – 93,7", "92,8 – 94,0"),
            ("CCS 12,5+10,0 (kgf/pel.)", "240", "260", "–", "250 – 270", "240 – 280"),
            ("CCS 16+12,5 (kgf/pel.)", "260", "280", "–", "270 – 291", "260 – 301"),
            ("Finos (%)", "–", "1,35", "2,10", "< 1,73", "1,73 – 2,1"),
            ("Relação granul.", "0,5", "0,8", "1,2", "0,65 – 0,95", "0,5 – 1,2"),
        ],
        "atencao": [
            "B2 MÁXIMO de 0,55 (alvo 0,45): é o inverso da PBF/STD. Uma transição de PBF/STD para MB45 pode estourar o B2.",
            "Valores novos na rev. 13: Fe mín de embarque subiu de 65,50 para 66,10 e SiO₂ máx caiu de 3,25 para 3,00. Cuidado com planilhas antigas.",
            "Tamboramento mín 93,1 (alvo 93,3).",
        ],
    },
    "PFN/STD": {
        "nome": "Pellet Feed Normal Sílica (PFN)",
        "concentrado": "Produto fino. Só tem limite de embarque (mín/máx), sem alvo nem faixa de IPP no POP.",
        "cor": "#b45309",
        "embarque": [
            ("Fe (%)", "65,17", "–", "–", "–", "–"),
            ("SiO₂ (%)", "–", "–", "2,20", "–", "–"),
            ("P (%)", "–", "–", "0,070", "–", "–"),
            ("S (%)", "–", "–", "0,025", "–", "–"),
            ("PPC (%)", "–", "–", "3,90", "–", "–"),
            ("Umidade (%)", "–", "–", "TML*", "–", "–"),
            ("Superfície específica (cm²/g)", "–", "–", "2100", "–", "–"),
            ("-325# (%)", "85", "–", "–", "–", "–"),
        ],
        "processo": [],
        "atencao": [
            "UMIDADE x TML: o limite é o TML do material, medido em laboratório. A capabilidade média é 10,94%, acima da faixa de 10,50–10,70% sugerida pelo Marketing Técnico para evitar problemas de manuseio.",
            "O desidratante ainda está em homologação. Vale confirmar se será usado.",
            "SiO₂ máx 2,20 · Fe mín 65,17 · PPC máx 3,90 · S máx 0,025.",
            "Superfície específica máx 2100 cm²/g · -325# mín 85%.",
        ],
    },
}

REGRAS = [
    ("Embarque", "O limite de embarque vale para o <b>fechamento do embarque</b>. Se um parâmetro fechar fora, é <b>anomalia</b>."),
    ("Igual ao limite", "Valor igual ao limite está dentro. Só é fora o que for “menor que” ou “maior que”."),
    ("Pelotização (GPU)", "Fe, SiO₂, CaO, B2, P, compressões, tamboramento e finos: até <b>3 valores consecutivos</b> fora está sob controle. O <b>4º consecutivo</b> é evento de qualidade."),
    ("Mina / Concentrador", "PPCc, Pc, SiO₂, +100#, -325#, SE e sólidos: até 2 consecutivos fora. O <b>3º</b> é evento."),
    ("Mineroduto", "pH do batch: alvo 11,50, mín 11,30, máx 11,90. Cal/geocálcio: média diária mín 700 g/tms (alvo 900). <i>Atenção: o item 5 do POP diz que o evento é no 8º valor consecutivo e o item 10.3 diz que é no 6º.</i>"),
    ("IPP", "Faixa 1: menos de 0,84 desvio-padrão do alvo. Faixa 2: entre 0,84 e 1,65 desvio-padrão. <b>IPP abaixo de 90% dispara alerta.</b>"),
    ("Incorporação", "Com incorporação de terceiros ou interna, o alvo e o limite de SiO₂ do concentrado podem cair 0,10 p.p."),
]

# ---------------------------------------------------------------------------
# Line-up (horários locais). Campos de data: "dd/mm/aaaa hh:mm"
# ---------------------------------------------------------------------------
NAVIOS = [
    dict(navio="PAN HOPE", status="ATRACADO", cliente="Hyundai Steel", carga=169180, produto="PBF/STD",
         loa="291,80", boca="45,00", laydays="01/12 – 10/12", flags=[],
         chegada="03/12/2026 08:30", atracacao="04/12/2026 18:50", inicio="04/12/2026 20:36",
         termino="06/12/2026 03:36", desatracacao="06/12/2026 13:19",
         notas=["Maior carga de PBF/STD do período. O embarque começou na véspera da cobertura e <b>fecha na madrugada de 06/12, às 03:36</b>. A previsão inicial era 05/12 às 23:00.",
                "Pegue na passagem de bastão a média parcial dos porões e a projeção de fechamento, principalmente B2 e tamboramento.",
                "Logo em seguida vem a Blue Bosporus (PDR/STD). Atenção à troca de produto e à segregação no pátio e no carregador."]),
    dict(navio="BLUE BOSPORUS", status="FUNDEADO", cliente="Siderca", carga=45900, produto="PDR/STD",
         loa="225,00", boca="32,00", laydays="28/11 – 07/12", flags=[],
         chegada="28/11/2026 08:10", atracacao="06/12/2026 15:00", inicio="06/12/2026 15:30",
         termino="07/12/2026 04:30", desatracacao="07/12/2026 06:00",
         notas=["Fundeado desde 28/11, com laydays até 07/12: tem pressão de prazo.",
                "Primeiro PDR/STD logo depois do PBF/STD da Pan Hope. Embarque de 13 h, da tarde de 06/12 até o <b>fechamento às 04:30 de 07/12</b>."]),
    dict(navio="CHRISEA", status="ANUNCIADO", cliente="Acindar", carga=39500, produto="PDR/STD",
         loa="224,98", boca="32,26", laydays="26/11 – 05/12", flags=[1, 3],
         chegada="06/12/2026 19:00", atracacao="07/12/2026 08:00", inicio="07/12/2026 08:30",
         termino="07/12/2026 18:30", desatracacao="07/12/2026 20:00",
         notas=["ETA fora dos laydays e aguardando liberação de autoridades: a data pode mudar.",
                "Operação diurna em 07/12, com fechamento às 18:30."]),
    dict(navio="CLARABELLE", status="ANUNCIADO", cliente="Vibrantz Minerals", carga=15000, produto="PFN/STD",
         loa="179,97", boca="30,04", laydays="05/12 – 14/12", flags=[3],
         chegada="08/12/2026 12:00", atracacao="08/12/2026 13:30", inicio="08/12/2026 14:00",
         termino="08/12/2026 19:00", desatracacao="08/12/2026 20:30",
         notas=["<b>Único pellet feed do período</b> e de outra família de limites: veja a ficha PFN.",
                "O ponto crítico é a <b>umidade x TML</b>. Confirme o TML do lote e a umidade do material antes de atracar.",
                "Operação curta (5 h) e navio pequeno: não sobra tempo para corrigir nada durante o embarque."]),
    dict(navio="PENGLAI", status="ANUNCIADO", cliente="Nu-Iron", carga=81700, produto="PDR/STD",
         loa="228,90", boca="32,31", laydays="01/12 – 10/12", flags=[3],
         chegada="09/12/2026 13:00", atracacao="09/12/2026 16:00", inicio="09/12/2026 16:30",
         termino="10/12/2026 10:30", desatracacao="10/12/2026 12:00",
         notas=["81,7 kt de PDR/STD, aguardando liberação de autoridades.",
                "Laydays terminam em 10/12, o mesmo dia do fechamento."]),
    dict(navio="EASTERN ZINNIA", status="ANUNCIADO", cliente="Siderca", carga=46370, produto="PDR/STD",
         loa="230,00", boca="32,00", laydays="10/12 – 19/12", flags=[3],
         chegada="12/12/2026 07:00", atracacao="12/12/2026 08:30", inicio="12/12/2026 09:00",
         termino="13/12/2026 05:00", desatracacao="13/12/2026 06:30",
         notas=["Aguardando liberação de autoridades. A liberação comercial/financeira saiu na line-up das 14:10 de 04/12.",
                "Fecha em 13/12, 05:00, no último dia da cobertura."]),
    dict(navio="MARAN VIRTUE", status="ANUNCIADO", cliente="Green Steel", carga=154300, produto="PDR/STD",
         loa="292,00", boca="45,00", laydays="12/12 – 21/12", flags=[3],
         chegada="14/12/2026 12:00", atracacao="14/12/2026 13:30", inicio="14/12/2026 14:00",
         termino="15/12/2026 20:00", desatracacao="16/12/2026 07:55",
         notas=["Embarca depois do retorno do supervisor, mas a <b>pilha de 154 kt é formada durante a cobertura</b>.",
                "Deixe registrada na passagem de volta a qualidade da pilha (Fe, tamboramento, CaO)."]),
    dict(navio="ULTRA SERVAL", status="ANUNCIADO", cliente="Nucor", carga=75000, produto="PDR/STD",
         loa="228,94", boca="32,24", laydays="18/12 – 27/12", flags=[1, 3, 4], radar=True,
         chegada="17/12/2026 12:00", atracacao="18/12/2026 01:00", inicio="18/12/2026 01:30",
         termino="18/12/2026 15:30", desatracacao="18/12/2026 17:00",
         notas=["No radar, depois da cobertura."]),
    dict(navio="YH ODYSSEY", status="ANUNCIADO", cliente="POSCO", carga=180000, produto="PBF/STD",
         loa="291,80", boca="45,00", laydays="18/12 – 27/12", flags=[3, 4], radar=True,
         chegada="18/12/2026 10:00", atracacao="18/12/2026 19:30", inicio="18/12/2026 20:00",
         termino="20/12/2026 08:00", desatracacao="20/12/2026 12:21",
         notas=["180 kt de PBF/STD, que exige campanha de concentrado CHS. A formação de pilha provavelmente começa durante a cobertura: <b>confirmar com o PCP quando a campanha muda de CNS para CHS</b>."]),
    dict(navio="ADRIANA ROSE", status="ANUNCIADO", cliente="AM Gent", carga=75000, produto="PBF/MB45",
         loa="228,99", boca="32,30", laydays="02/12 – 11/12", flags=[1, 3], radar=True,
         chegada="19/12/2026 18:00", atracacao="20/12/2026 14:00", inicio="20/12/2026 14:30",
         termino="21/12/2026 04:30", desatracacao="21/12/2026 06:00",
         notas=["ETA muito fora dos laydays (02–11/12).",
                "MB45 vem logo depois do PBF/STD da YH Odyssey. O B2 máx é 0,55 contra alvo 0,80 da PBF/STD, então a transição exige cuidado."]),
]

FORA_DO_CALENDARIO = [
    "SARAH H (Ternium México, 63 kt PDR/STD): atracada, com término às 12:36 e desatracação às 14:30 de 04/12. Fecha antes da cobertura.",
    "SCHINOUSA (Beshay Steel, 150 kt PDR/STD, laydays 17–26/12): ex-TBN. Embarque de 23/12 14:30 a 24/12 18:30.",
    "TRIDENT UNITY (Samarco, PETCOKE, berço Leste, 23–24/12): descarga de insumo, não é embarque de pelota.",
    "ULTRA COUGAR (Nucor, 75 kt PDR/STD): ex-TBN, embarque de 04/01 a 05/01/2027.",
    "Demais TBN (Lisco, AM Gent, Tosyali, Ternium, China Steel PBF/SF): laydays a partir de 30/12.",
]

LEGENDA = {1: "ETA fora de laydays", 2: "Restrição p/ atracação noturna",
           3: "Aguardando liberação de autoridades", 4: "Aguardando liberação comercial/financeira"}


def dt(s):
    return datetime.strptime(s, "%d/%m/%Y %H:%M").replace(tzinfo=FUSO)


def fmt(s):
    d = dt(s)
    dias = ["seg", "ter", "qua", "qui", "sex", "sáb", "dom"]
    return f"{dias[d.weekday()]} {d:%d/%m %H:%M}"


def kt(t):
    return f"{t/1000:.1f}".replace(".", ",") + " kt"


# ---------------------------------------------------------------------------
# ICS
# ---------------------------------------------------------------------------
def ics_esc(s):
    return s.replace("\\", "\\\\").replace(";", "\\;").replace(",", "\\,").replace("\n", "\\n")


def fold(line):
    out, cur = [], b""
    for ch in line:
        c = ch.encode()
        if len(cur) + len(c) > (75 if not out else 74):
            out.append(cur)
            cur = b""
        cur += c
    out.append(cur)
    return "\r\n ".join(x.decode() for x in out)


def utc(d):
    return d.astimezone(timezone.utc).strftime("%Y%m%dT%H%M%SZ")


def strip_tags(s):
    import re
    return re.sub(r"<[^>]+>", "", s)


def gerar_ics(so=None, arquivo="navios_embarque_cobertura.ics"):
    now = utc(datetime.now(timezone.utc))
    L = ["BEGIN:VCALENDAR", "VERSION:2.0", "PRODID:-//cobertura-ubu//lineup//PT",
         "CALSCALE:GREGORIAN", "METHOD:PUBLISH", "X-WR-CALNAME:Line-up Ubu – Cobertura",
         "X-WR-TIMEZONE:America/Sao_Paulo"]

    def ev(uid, ini, fim, titulo, desc, alarmes, allday=False):
        L.extend(["BEGIN:VEVENT", f"UID:{uid}@cobertura-ubu", f"DTSTAMP:{now}"])
        if allday:
            L.extend([f"DTSTART;VALUE=DATE:{ini}", f"DTEND;VALUE=DATE:{fim}"])
        else:
            L.extend([f"DTSTART:{utc(ini)}", f"DTEND:{utc(fim)}"])
        L.extend([fold("SUMMARY:" + ics_esc(titulo)), fold("DESCRIPTION:" + ics_esc(desc)),
                  "LOCATION:Porto de Ubu – Anchieta/ES"])
        for trig, txt in alarmes:
            L.extend(["BEGIN:VALARM", "ACTION:DISPLAY", f"TRIGGER{trig}",
                      fold("DESCRIPTION:" + ics_esc(txt)), "END:VALARM"])
        L.append("END:VEVENT")

    if not so:
      ev("cobertura-supervisor-2026-12", "20261205", "20261214",
       "🟦 Cobertura do supervisor (05–13/12)",
       "Período de cobertura. Guia de limites: guia_embarque.html.\n\nRegras-chave:\n"
       + "\n".join(f"• {t}: {strip_tags(x)}" for t, x in REGRAS), [], allday=True)

    for n in NAVIOS:
        if so and n["navio"] not in so:
            continue
        p = PRODUTOS[n["produto"]]
        slug = n["navio"].lower().replace(" ", "-")
        flags = ", ".join(LEGENDA[f] for f in n["flags"]) or "—"
        lim = "\n".join(f"• {r[0]}: mín {r[1]} | alvo {r[2]} | máx {r[3]}" for r in p["embarque"])
        desc = (f"{n['navio']} · {n['cliente']} · {kt(n['carga'])} {n['produto']}\n"
                f"Status (line-up {LINEUP_DATA}): {n['status']} · Pendências: {flags}\n"
                f"LOA {n['loa']} m · Boca {n['boca']} m · Laydays {n['laydays']}\n\n"
                f"Chegada: {fmt(n['chegada'])}\nAtracação: {fmt(n['atracacao'])}\n"
                f"Início operação: {fmt(n['inicio'])}\nTérmino operação: {fmt(n['termino'])}\n"
                f"Desatracação: {fmt(n['desatracacao'])}\n\n"
                "⚠️ PONTOS DO NAVIO\n" + "\n".join("• " + strip_tags(x) for x in n["notas"]) +
                f"\n\n⚠️ PONTOS DO PRODUTO {n['produto']}\n" + "\n".join("• " + strip_tags(x) for x in p["atencao"]) +
                f"\n\nLIMITES DE EMBARQUE (GPO), valem no fechamento\n{lim}\n\n"
                "Fonte: POP SMIN-POP-GEA-001 rev.13. Os horários são previsão da line-up.")
        prefixo = "🔭 " if n.get("radar") else "🚢 "
        ev(f"{slug}-operacao", dt(n["atracacao"]), dt(n["desatracacao"]),
           f"{prefixo}{n['navio']} · {n['produto']} {kt(n['carga'])} ({n['cliente']})", desc,
           [(":-P1D", f"Amanhã atraca {n['navio']} ({n['produto']})"),
            (":-PT2H", f"{n['navio']} atraca em 2 h. Revisar limites {n['produto']}")])
        fim = dt(n["termino"])
        ev(f"{slug}-fechamento", fim - timedelta(minutes=30), fim,
           f"🔒 Fechamento {n['navio']} ({n['produto']}): conferir limites",
           f"Previsão de término da operação: {fmt(n['termino'])}.\n"
           "O limite de embarque vale no FECHAMENTO. Fora do limite = anomalia.\n\n" + lim,
           [(":-PT6H", f"Faltam ~6 h para fechar {n['navio']}. Projetar a média final x limites {n['produto']}")])

    L.append("END:VCALENDAR")
    (AQUI / arquivo).write_text("\r\n".join(L) + "\r\n", encoding="utf-8")


# ---------------------------------------------------------------------------
# HTML
# ---------------------------------------------------------------------------
def tabela(linhas, com_faixas=True):
    h = ["<table><thead><tr><th>Parâmetro</th><th>Mín</th><th>Alvo</th><th>Máx</th>"]
    if com_faixas:
        h.append("<th>Faixa 1</th><th>Faixa 2</th>")
    h.append("</tr></thead><tbody>")
    for r in linhas:
        cels = r if com_faixas else r[:4]
        h.append("<tr>" + "".join(
            f"<td>{escape(c)}</td>" if i == 0 else
            f"<td class='{'lim' if i in (1, 3) and c not in ('–',) else ''}'>{escape(c)}</td>"
            for i, c in enumerate(cels)) + "</tr>")
    h.append("</tbody></table>")
    return "".join(h)


def gerar_html():
    css = """
:root{--bg:#f4f6f9;--card:#fff;--ink:#0f172a;--mut:#64748b;--line:#e2e8f0;--navy:#1e3a5f;--warn:#b91c1c}
*{box-sizing:border-box}body{margin:0;font:15px/1.45 system-ui,-apple-system,Segoe UI,Roboto,sans-serif;background:var(--bg);color:var(--ink)}
header{background:var(--navy);color:#fff;padding:18px 16px 14px}header h1{margin:0;font-size:20px}header p{margin:4px 0 0;opacity:.8;font-size:13px}
nav{position:sticky;top:0;z-index:5;background:var(--navy);display:flex;gap:4px;padding:0 8px 8px;overflow-x:auto}
nav a{color:#fff;text-decoration:none;font-size:13px;padding:6px 12px;border-radius:999px;background:rgba(255,255,255,.12);white-space:nowrap}
main{max-width:860px;margin:0 auto;padding:12px}
h2{font-size:17px;margin:22px 4px 10px;color:var(--navy)}
.card{background:var(--card);border-radius:12px;border:1px solid var(--line);margin-bottom:10px;overflow:hidden}
.card summary{list-style:none;cursor:pointer;padding:12px 14px;display:grid;grid-template-columns:58px 1fr;gap:10px;align-items:center}
.card summary::-webkit-details-marker{display:none}
.data{text-align:center;border-right:1px solid var(--line);padding-right:8px}.data b{display:block;font-size:20px}.data span{font-size:11px;color:var(--mut);text-transform:uppercase}
.tit{font-weight:700;font-size:16px}.sub{color:var(--mut);font-size:13px}
.badge{display:inline-block;color:#fff;font-size:11px;font-weight:700;border-radius:6px;padding:2px 7px;margin-right:4px;vertical-align:middle}
.flag{display:inline-block;font-size:11px;border-radius:6px;padding:1px 6px;margin:3px 4px 0 0;background:#fef3c7;color:#92400e}
.st{font-size:11px;font-weight:700;padding:1px 6px;border-radius:6px;background:#e0f2fe;color:#075985}.st.FUNDEADO{background:#fee2e2;color:#991b1b}
.prox{background:#16a34a;color:#fff;font-size:11px;font-weight:700;padding:1px 6px;border-radius:6px;margin-left:4px;display:none}
.card.next .prox{display:inline-block}.card.next{border:2px solid #16a34a}.card.past{opacity:.55}
.radar{opacity:.85}.radar .tit:after{content:" · pós-cobertura";font-weight:400;font-size:12px;color:var(--mut)}
.body{padding:0 14px 14px}
.tl{display:grid;grid-template-columns:auto 1fr;gap:2px 12px;font-size:13px;margin:6px 0 10px}.tl dt{color:var(--mut)}.tl dd{margin:0}
ul{margin:6px 0;padding-left:18px}li{margin:3px 0}
.box{background:#fff7ed;border-left:4px solid #f97316;border-radius:6px;padding:8px 10px;margin:8px 0;font-size:14px}
.box.prod{background:#eff6ff;border-color:#3b82f6}
table{width:100%;border-collapse:collapse;font-size:13px;margin:6px 0 4px}th,td{padding:5px 6px;border-bottom:1px solid var(--line);text-align:center}
th{background:#f1f5f9;font-size:12px}td:first-child,th:first-child{text-align:left}td{white-space:nowrap}td:first-child{white-space:normal}td.lim{font-weight:700;color:var(--warn)}
.tw{overflow-x:auto}.small{font-size:12px;color:var(--mut)}
.regra{background:#fff;border:1px solid var(--line);border-radius:10px;padding:10px 12px;margin-bottom:8px;font-size:14px}.regra b:first-child{color:var(--navy)}
.resumo{display:grid;grid-template-columns:repeat(auto-fit,minmax(150px,1fr));gap:8px}
.kpi{background:#fff;border:1px solid var(--line);border-radius:10px;padding:10px 12px}.kpi b{font-size:20px;display:block}.kpi span{font-size:12px;color:var(--mut)}
"""
    # resumo
    cob = [n for n in NAVIOS if not n.get("radar")]
    tot = {}
    for n in cob:
        tot[n["produto"]] = tot.get(n["produto"], 0) + n["carga"]
    kpis = f"<div class='kpi'><b>{len(cob)}</b><span>navios de 04/12 a 15/12</span></div>" + "".join(
        f"<div class='kpi'><b>{kt(v)}</b><span>{k}</span></div>" for k, v in tot.items())

    cards = []
    for n in NAVIOS:
        p = PRODUTOS[n["produto"]]
        d = dt(n["inicio"])
        flags = "".join(f"<span class='flag'>{f}) {LEGENDA[f]}</span>" for f in n["flags"])
        cards.append(f"""
<details class="card{' radar' if n.get('radar') else ''}" data-fim="{dt(n['desatracacao']).isoformat()}">
<summary><div class="data"><b>{d:%d/%m}</b><span>{fmt(n['inicio'])[:3]}</span></div>
<div><div class="tit"><span class="badge" style="background:{p['cor']}">{n['produto']}</span>{n['navio']}<span class="prox">PRÓXIMO</span></div>
<div class="sub">{escape(n['cliente'])} · {kt(n['carga'])} · <span class="st {n['status']}">{n['status']}</span></div>{flags}</div></summary>
<div class="body">
<dl class="tl"><dt>Chegada</dt><dd>{fmt(n['chegada'])}</dd><dt>Atracação</dt><dd>{fmt(n['atracacao'])}</dd>
<dt>Início op.</dt><dd>{fmt(n['inicio'])}</dd><dt>Término op.</dt><dd><b>{fmt(n['termino'])}</b> (fechamento)</dd>
<dt>Desatracação</dt><dd>{fmt(n['desatracacao'])}</dd><dt>Navio</dt><dd>LOA {n['loa']} · Boca {n['boca']} · Laydays {n['laydays']}</dd></dl>
<div class="box"><b>Pontos do navio</b><ul>{''.join(f'<li>{x}</li>' for x in n['notas'])}</ul></div>
<div class="box prod"><b>Pontos do produto {n['produto']}</b><ul>{''.join(f'<li>{escape(x)}</li>' for x in p['atencao'])}</ul></div>
<b>Limites de embarque (GPO), valem no fechamento</b>
<div class="tw">{tabela(p['embarque'], com_faixas=False)}</div>
<a class="small" href="#{n['produto'].replace('/', '-')}">ver ficha completa do {n['produto']} →</a>
</div></details>""")

    fichas = []
    for k, p in PRODUTOS.items():
        proc = (f"<h3 style='font-size:14px'>Processo (GPU): mín/máx horário, alvo na média diária</h3>"
                f"<div class='tw'>{tabela(p['processo'])}</div>") if p["processo"] else ""
        fichas.append(f"""
<details class="card" id="{k.replace('/', '-')}"><summary><div class="data"><span class="badge" style="background:{p['cor']}">{k}</span></div>
<div><div class="tit">{p['nome']}</div><div class="sub">Concentrado: {escape(p['concentrado'])}</div></div></summary>
<div class="body"><div class="box prod"><b>Onde ficar atento</b><ul>{''.join(f'<li>{escape(x)}</li>' for x in p['atencao'])}</ul></div>
<h3 style="font-size:14px">Embarque (GPO): limite vale no fechamento</h3><div class="tw">{tabela(p['embarque'], bool(p['processo']))}</div>
{proc}<p class="small">Em vermelho: limites mín/máx (não podem ser excedidos). Faixas 1 e 2 = faixas do IPP.</p></div></details>""")

    regras = "".join(f"<div class='regra'><b>{t}.</b> {x}</div>" for t, x in REGRAS)
    fora = "".join(f"<li>{escape(x)}</li>" for x in FORA_DO_CALENDARIO)
    leg = "".join(f"<li>{k}) {v}</li>" for k, v in LEGENDA.items())

    html = f"""<!DOCTYPE html><html lang="pt-BR"><head><meta charset="utf-8">
<meta name="viewport" content="width=device-width,initial-scale=1"><title>Guia de embarque – Cobertura Ubu</title>
<style>{css}</style></head><body>
<header><h1>Guia de Embarque · Porto de Ubu</h1>
<p>Cobertura {COBERTURA[0]} → {COBERTURA[1]} · Line-up de {LINEUP_DATA} · Limites: POP SMIN-POP-GEA-001 rev. 13</p></header>
<nav><a href="#agenda">Navios</a><a href="#produtos">Limites por produto</a><a href="#regras">Regras</a><a href="#fora">Fora da agenda</a></nav>
<main>
<section class="resumo">{kpis}</section>
<h2 id="agenda">Navios (toque para abrir)</h2>{''.join(cards)}
<h2 id="produtos">Limites por produto</h2>{''.join(fichas)}
<h2 id="regras">Regras do POP</h2>{regras}
<h2 id="fora">Fora da agenda / legenda</h2><div class="regra"><ul>{fora}</ul><b>Legenda da line-up</b><ul>{leg}</ul></div>
<p class="small">Os horários são previsão da line-up e mudam. Confira sempre a line-up mais recente. Documento de uso interno.</p>
</main>
<script>
const now=new Date();let marcado=false;
document.querySelectorAll('#agenda ~ details.card[data-fim]').forEach(c=>{{const f=new Date(c.dataset.fim);
 if(f<now)c.classList.add('past');else if(!marcado){{c.classList.add('next');c.open=true;marcado=true;}}}});
</script></body></html>"""
    (AQUI / "guia_embarque.html").write_text(html, encoding="utf-8")


if __name__ == "__main__":
    gerar_ics()
    gerar_ics(so={"PAN HOPE", "EASTERN ZINNIA", "MARAN VIRTUE"}, arquivo="atualizacao_lineup_05dez_1100.ics")
    gerar_html()
    print("ok:", ", ".join(p.name for p in AQUI.glob("*") if p.suffix in (".ics", ".html")))
