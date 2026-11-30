"""Painel de Qualidade dos Embarques – versão 3 ("modo sistema"), fiel ao protótipo aprovado.

Telas: Visão geral | Produtos e clientes | Ficha do embarque | Parâmetros | Qualidade dos dados | Configurações.
Abas técnicas (muito ocultas): Dados, DadosEmb, Calc, M, Carga, Tabelas.

Reaproveita de construir.py os cálculos já validados (leitura, regras, agregações) e redesenha
as telas sobre uma grade fina de 48 colunas.

Uso: python construir_v3.py --saida <arquivo.xlsm|.xlsx> [--site URL --pasta CAMINHO]
                            [--vba-dir PASTA] [--previa arquivo.xlsx]
"""
import argparse
import datetime as dt
import os
import re
import tempfile
import zipfile

from xlsxwriter.utility import xl_rowcol_to_cell, xl_col_to_name

import construir as base
import referencia as ref
from construir import (AQUI, RAIZ, AZUL, AZUL_MEDIO, AZUL_TITULO, AZUL_CINZA, CINZA, BRANCO, LARANJA, AMARELO,
                       FUNDO, TEXTO, TEXTO_SUAVE, FONTE, fx, dtxt, serial, fmt_num, fmt_data, consultas_m)
from vba_bin import build_vba_project

TELAS = ["Visão geral", "Produtos e clientes", "Ficha do embarque", "Parâmetros", "Qualidade dos dados",
         "Configurações"]
TECNICAS = ["Dados", "DadosEmb", "Calc", "M", "Carga", "Tabelas"]
CODINOMES = {n: f"Sheet{i + 1}" for i, n in enumerate(TELAS + TECNICAS)}
SENHA = "TROCAR-ESTA-SENHA"   # substituída por --senha na geração
LINHA = "#EEF1F4"
AZUL_CLARO_BG = "#E6EDF2"
LARANJA_BG = "#FDE3D3"
LARANJA_TXT = "#A8410A"
AMARELO_BG = "#FFF2CC"
AMARELO_TXT = "#6B5200"
NAV_TXT = "#D7E1E8"
SIGLAS = {"Fe": "Fe", "SiO2": "SiO2", "P": "P", "CaO": "CaO", "B2": "B2",
          "Compressão -12,5+10,0 mm": "Compr. −12,5", "Compressão -16,0+12,5 mm": "Compr. −16",
          "Tamboramento": "Tamb.", "Finos -6,3 mm": "Finos", "Umidade": "Umidade"}
MES = ["jan", "fev", "mar", "abr", "mai", "jun", "jul", "ago", "set", "out", "nov", "dez"]


class Sistema(base.Painel):
    MASK_EXTRA = '*(((fProdutoParam="Todos")+(fEmbarque[Produto]=fProdutoParam))>0)'

    def __init__(self, *a, **k):
        super().__init__(*a, **k)
        self._fmts = {}
        self.wb.set_size(1600, 1000)

    # ------------------------------------------------------------------ formatos sob demanda
    def S(self, **kw):
        base_f = {"font_name": FONTE, "font_size": 9, "font_color": TEXTO, "valign": "vcenter", "bg_color": BRANCO}
        base_f.update(kw)
        chave = tuple(sorted(base_f.items()))
        if chave not in self._fmts:
            self._fmts[chave] = self.wb.add_format(base_f)
        return self._fmts[chave]

    # ------------------------------------------------------------------ rótulos dos meses (gráfico)
    def rotulo_mes_formula(self, linha):
        return (f'=IF(ISNA(J{linha}),"",CHOOSE(MONTH(J{linha}),"jan","fev","mar","abr","mai","jun","jul","ago",'
                f'"set","out","nov","dez")&CHAR(10)&"n="&L{linha})')

    def rotulo_mes_valor(self, mv, mm):
        if not mv:
            return ""
        n = mm.get(mv, (None, 0))[1]
        return f"{MES[mv.month - 1]}\nn={n}"

    # ------------------------------------------------------------------ estrutura
    def construir(self, pasta_teste):
        self.carregar_referencia(pasta_teste)
        self.R = ref.indicadores(self.dEmb, self.fEmb)
        self.ws = {}
        for nome in TELAS + TECNICAS:
            self.ws[nome] = self.wb.add_worksheet(nome)
        self.ws["Log"] = self.ws["Dados"]          # compatibilidade com nomes usados na classe base
        self.tabelas()
        self.aba_dados()
        self.aba_m()
        self.nomes()
        self.aba_calc()
        self.calc_gestao()
        self.calc_v3()
        self.tela_visao()
        self.tela_produtos()
        self.tela_ficha()
        self.tela_parametros()
        self.tela_qualidade()
        self.tela_config()
        for nome in TECNICAS:
            self.ws[nome].very_hidden()
        self.ws["Visão geral"].activate()
        self.ws["Visão geral"].set_first_sheet()
        if not self.previa and self.saida.lower().endswith(".xlsm"):
            self.wb.set_vba_name("ThisWorkbook")
            for nome, cod in CODINOMES.items():
                self.ws[nome].set_vba_name(cod)
            vba = os.path.join(tempfile.mkdtemp(), "vbaProject.bin")
            build_vba_project(
                vba, {"modPainel": codigo_vba("modPainel.bas")},
                open(os.path.join(RAIZ, "vba", "ThisWorkbook.cls"), encoding="utf-8").read(),
                {cod: "Option Explicit\n" for cod in CODINOMES.values()}, os.path.join(AQUI, "cfb_write.js"))
            self.wb.add_vba_project(vba)
        self.wb.close()
        self.pos_v3()

    # ------------------------------------------------------------------ tabelas técnicas (Tabelas, Dados)
    def tabelas(self):
        ws, f = self.ws["Tabelas"], self.f
        ws.set_column("A:A", 26)
        ws.set_column("B:B", 14)
        ws.set_column("C:C", 40)
        ws.set_column("D:F", 12)
        ws.write("A1", "Tabelas de configuração (editáveis no modo administrador)", f["h2"])
        dados = [[p, SIGLAS.get(p, p), ";".join(rots), u, c, o] for p, rots, u, c, o in self.params]
        ws.add_table(2, 0, 2 + len(dados), 5, {
            "name": "tbParametros", "style": "Table Style Light 9",
            "columns": [{"header": h} for h in ["Parâmetro", "Sigla", "Rótulos na planilha", "Unidade",
                                                "Casas decimais", "Ordem"]], "data": dados})
        self.wb.define_name("lstParametros", "=tbParametros[Parâmetro]")
        r0 = 5 + len(dados)
        ws.write(r0 - 1, 0, "Histórico de mudanças", f["h2"])
        hist = [[dt.datetime(2026, 11, 30), "Versão 1.0: leitura das abas NAVIO e Farol automático.", "PENDENTE"],
                [dt.datetime(2026, 11, 30), "Versão 2.0: leitura única, buscas de reserva, filtro de cliente.", "PENDENTE"],
                [dt.datetime(2026, 11, 30), "Versão 3.0: modo sistema com 6 telas (protótipo aprovado).", "PENDENTE"]]
        ws.add_table(r0, 0, r0 + len(hist), 2, {
            "name": "tbHistorico", "style": "Table Style Light 9",
            "columns": [{"header": "Data", "format": f["data"]}, {"header": "O que mudou"}, {"header": "Responsável"}],
            "data": hist})
        # tbLog fica na aba Dados (à direita de fEmbarque)
        wd = self.ws["Dados"]
        L = self.log
        dados = [[r["Arquivo"], r["Pasta"], r["Modificado"], r["Status"], r["Motivo"], r["Navio"], r["Cliente"],
                  r["Produto"], self._dt(r["Data"]), r["Parametros"]] for r in sorted(L, key=lambda x: x["Arquivo"])]
        c0 = len(self.COLS_FATO) + 2
        wd.add_table(0, c0, len(dados), c0 + len(self.COLS_LOG) - 1, {
            "name": "tbLog", "style": "Table Style Light 9",
            "columns": [{"header": c, "format": {"Modificado": f["datahora"], "Data": f["data"]}.get(c)}
                        for c in self.COLS_LOG], "data": dados})

    # ------------------------------------------------------------------ nomes
    def nomes(self):
        n = self.nome
        n("dIni", 'IF(fDataIniEntrada="",MIN(dEmbarque[Data]),fDataIniEntrada)')
        n("dFim", 'IF(fDataFimEntrada="",MAX(dEmbarque[Data]),fDataFimEntrada)')
        n("stEmb", "dEmbarque[StatusEmbarque]")
        n("selEmb", 'LET(v_d,dEmbarque[Data],(v_d>=dIni)*(v_d<=dFim)*'
                    '(((fProduto="Todos")+(dEmbarque[Produto]=fProduto))>0)*'
                    '(((fCliente="Todos")+(dEmbarque[Cliente]=fCliente))>0)*'
                    '(((fNavio="Todos")+(dEmbarque[Navio]=fNavio))>0)*(dEmbarque[IdEmbarque]<>""))')
        n("selFato", "XLOOKUP(fEmbarque[IdEmbarque],dEmbarque[IdEmbarque],selEmb,0)")
        n("kEmbFiltro", "SUM(selEmb)")
        n("kAval", 'SUM(selEmb*((stEmb="Conforme")+(stEmb="Não conforme")))')
        n("kConf", 'SUM(selEmb*(stEmb="Conforme"))')
        n("kPct", 'IF(kAval=0,"",kConf/kAval)')
        n("kNC", "kAval-kConf")
        n("kFora", 'SUM(selFato*(fEmbarque[Status]="Fora"))')
        n("kResAval", 'SUM(selFato*((fEmbarque[Status]="Dentro")+(fEmbarque[Status]="Fora")))')
        n("kPend", 'SUM(selEmb*((stEmb="Pendente")+(stEmb="Em andamento")))')
        n("kSemRes", 'SUM(selFato*(fEmbarque[Status]="Sem resultado"))')
        n("kUmidMask", 'selFato*(fEmbarque[Parâmetro]=cfgParamUmidade)*(fEmbarque[Valor]<>"")')
        n("kMassa", "SUM(selEmb*dEmbarque[Massa])")
        n("kMassaAval", 'SUM(selEmb*((stEmb="Conforme")+(stEmb="Não conforme"))*dEmbarque[Massa])')
        n("kMassaConf", 'SUM(selEmb*(stEmb="Conforme")*dEmbarque[Massa])')
        n("kPctMassa", 'IF(kMassaAval=0,"",kMassaConf/kMassaAval)')
        n("kNavSel", "IFERROR(ROWS(UNIQUE(FILTER(dEmbarque[Navio],selEmb=1))),0)")
        n("kCliSel", "IFERROR(ROWS(UNIQUE(FILTER(dEmbarque[Cliente],selEmb=1))),0)")
        n("kRotFicha", 'dEmbarque[Embarque]&" · "&dEmbarque[Produto]')
        n("kFicha", 'IF(AND(fFicha<>"",ISNUMBER(XMATCH(fFicha,Calc!$DE$2#))),fFicha,Calc!$DF$2)')
        n("kFichaId", 'XLOOKUP(kFicha,kRotFicha,dEmbarque[IdEmbarque],"")')
        n("kUnidParam", 'XLOOKUP(fParametro,tbParametros[Parâmetro],tbParametros[Unidade],"")')
        n("kMaskParam", '(selFato*(fEmbarque[Parâmetro]=fParametro)*(fEmbarque[Valor]<>"")' + self.MASK_EXTRA + ')')

    # ------------------------------------------------------------------ Calc (blocos da versão 3)
    def calc_v3(self):
        ws, R = self.ws["Calc"], self.R
        sel = R["sel"]
        cP, cC = self.cP, self.cC
        # navios (filtro)
        navios = ["Todos"] + sorted({d["Navio"] for d in self.dEmb})
        ws.write(0, 104, "Navios")
        self.spill(ws, 1, 104, 'VSTACK("Todos",SORT(UNIQUE(FILTER(dEmbarque[Navio],dEmbarque[Navio]<>""))))',
                   [[x] for x in navios])
        self.wb.define_name("lstNavios", "=" + fx("Calc!$DA$2#"))
        # lista de embarques da ficha (mais recente primeiro) e padrão (mais recente com resultado)
        ordem = sorted(sel, key=lambda d: d["Data"], reverse=True)
        rot = lambda d: f"{d['Embarque']} · {d['Produto']}"
        ws.write(0, 108, "Ficha")
        self.spill(ws, 1, 108, 'IFERROR(LET(v_m,selEmb=1,SORTBY(FILTER(kRotFicha,v_m),FILTER(dEmbarque[Data],v_m),-1)),"")',
                   [[rot(d)] for d in ordem] or [[""]])
        self.wb.define_name("lstFicha", "=" + fx("Calc!$DE$2#"))
        padrao = next((d for d in ordem if d["StatusEmbarque"] != "Em andamento"), None)
        self.ficha = padrao
        self.formula(ws, "DF2", 'IFERROR(LET(v_m,(selEmb=1)*(stEmb<>"Em andamento"),INDEX(SORTBY(FILTER(kRotFicha,v_m=1),'
                                'FILTER(dEmbarque[Data],v_m=1),-1),1)),"")', None, rot(padrao) if padrao else "")
        # embarques não conformes recentes (6)
        nc = sorted([d for d in sel if d["StatusEmbarque"] == "Não conforme"], key=lambda d: d["Data"], reverse=True)[:6]
        self.nc_rec = nc
        ws.write(0, 112, "NC recentes")
        self.spill(ws, 1, 112, 'IFERROR(LET(v_m,(selEmb=1)*(stEmb="Não conforme"),v_t,FILTER(HSTACK(dEmbarque[Navio],'
                               'dEmbarque[Data],dEmbarque[Produto],dEmbarque[IdEmbarque]),v_m=1),'
                               'TAKE(SORTBY(v_t,INDEX(v_t,0,2),-1),6)),"")',
                   [[d["Navio"], self._dt(d["Data"]), d["Produto"], d["IdEmbarque"]] for d in nc] or [[""]])
        self.wf(ws, 1, 111, '=IF(INDEX(DI2#,1,1)="",0,ROWS(DI2#))', None, len(nc))
        # séries do gráfico mensal: dentro da meta | abaixo da meta | meta
        for k in range(12):
            r = k + 2
            self.wf(ws, r - 1, 116, f'=IF(ISNUMBER(M{r}),IF(OR(cfgMeta="",M{r}>=cfgMeta),M{r},NA()),NA())', None,
                    self._mens_val(k))
            self.wf(ws, r - 1, 117, f'=IF(ISNUMBER(M{r}),IF(AND(cfgMeta<>"",M{r}<cfgMeta),M{r},NA()),NA())', None, "#N/A")
            self.wf(ws, r - 1, 118, f"=N{r}", None, "#N/A")
        # clientes ordenados pela conformidade (menor primeiro)
        cli = [(nm, g) for nm, g in self.cli if g["pct"] is not None]
        cli.sort(key=lambda x: (x[1]["pct"], -x[1]["aval"]))
        self.cli_ord = cli
        rng = lambda c: f"Calc!${c}$2:${c}$41"
        ws.write(0, 121, "Clientes por conformidade")
        self.spill(ws, 1, 121,
                   f'IFERROR(LET(v_n,{rng("BN")},v_a,{rng(cC["aval"])},v_p,{rng(cC["pct"])},v_c,{rng(cC["conf"])},'
                   f'v_ms,{rng(cC["massa"])},v_cr,{rng(cC["critico"])},v_ok,ISNUMBER(v_p),'
                   f'SORTBY(FILTER(HSTACK(v_n,v_a,v_p,v_ms,v_a-v_c,v_cr),v_ok),FILTER(v_p,v_ok),1,FILTER(v_a,v_ok),-1)),"")',
                   [[nm, g["aval"], g["pct"], g["massa"], g["aval"] - g["conf"],
                     f"{g['critico'][0]} ({g['critico'][1]})" if g["critico"] else "–"] for nm, g in cli] or [[""]])
        self.wf(ws, 1, 120, '=IF(INDEX(DR2#,1,1)="",0,ROWS(DR2#))', None, len(cli))
        # arquivos que precisam de atenção (Erro > aviso > duplicado > ignorado)
        pri = {"Erro": 1, "OK com aviso": 2, "Duplicado": 3, "Ignorado": 4}
        at = sorted([r for r in self.log if r["Status"] != "OK"], key=lambda r: (pri[r["Status"]], r["Arquivo"]))
        self.atencao = at
        ws.write(0, 128, "Atenção")
        self.spill(ws, 1, 128, 'IFERROR(LET(v_s,tbLog[Situação],v_m,(v_s<>"OK")*(tbLog[Arquivo]<>""),'
                               'v_p,IF(v_s="Erro",1,IF(v_s="OK com aviso",2,IF(v_s="Duplicado",3,4))),'
                               'SORTBY(FILTER(HSTACK(tbLog[Arquivo],v_s,tbLog[Motivo]),v_m=1),FILTER(v_p,v_m=1),1,'
                               'FILTER(tbLog[Arquivo],v_m=1),1)),"")',
                   [[r["Arquivo"], r["Status"], r["Motivo"] or ""] for r in at] or [[""]])
        self.wf(ws, 1, 127, '=IF(INDEX(DY2#,1,1)="",0,ROWS(DY2#))', None, len(at))
        # o que fazer, por palavra-chave do motivo
        self.acoes = [
            ("produto lido", "Opcional: preencher o produto na aba NAVIO."),
            ("data de início ausente", "Conferir a data e preencher INÍCIO na aba NAVIO."),
            ("rótulo não mapeado", "Se for parâmetro de especificação, incluir o rótulo em Configurações (administrador)."),
            ("Mesmo embarque", "Apagar ou mover a cópia da pasta."),
            ("temporário", "Nenhuma ação (arquivo temporário do Excel)."),
            ("Formato diferente", "Nenhuma ação."),
            ("Data não encontrada", "Preencher a data de INÍCIO na aba NAVIO (célula ao lado de \"INÍCIO:\")."),
            ("Mais de uma aba", "Deixar só uma aba Farol automático na planilha."),
            ("Aba 'Farol", "Conferir se a planilha segue o modelo: a aba Farol automático precisa existir."),
            ("Aba NAVIO", "Conferir se a planilha segue o modelo: a aba NAVIO precisa existir."),
            ("Nome do navio", "Preencher o navio na aba NAVIO; se for o modelo em branco, mover para outra pasta."),
            ("Produto não encontrado", "Preencher o produto na aba NAVIO (célula ao lado de \"PRODUTO:\")."),
            ("Cabeçalho de limites", "Conferir a aba Farol: a linha de cabeçalho precisa ter Inf / Lim. Inf."),
            ("Nenhum parâmetro", "Conferir os rótulos da aba Farol ou incluí-los em Configurações (administrador)."),
            ("corrompido", "Fechar o arquivo se estiver aberto, conferir se abre no Excel e salvar de novo."),
        ]
        ws.write(0, 132, "Palavra-chave")
        ws.write(0, 133, "O que fazer")
        for i, (k, a) in enumerate(self.acoes):
            ws.write(1 + i, 132, k)
            ws.write(1 + i, 133, a)
        # pendências (embarques em andamento ou com resultado faltando)
        pend = []
        for d in sorted(sel, key=lambda d: d["Data"], reverse=True):
            if d["StatusEmbarque"] in ("Pendente", "Em andamento"):
                faltam = [x["Parametro"] for x in self.fEmb if x["IdEmbarque"] == d["IdEmbarque"]
                          and x["Status"] == "Sem resultado"]
                pend.append([d["Embarque"], d["Produto"], d["StatusEmbarque"], d["IdEmbarque"],
                             "Todos (embarque em andamento)" if d["StatusEmbarque"] == "Em andamento" else ", ".join(faltam)])
        self.pend = pend
        ws.write(0, 136, "Pendências")
        self.spill(ws, 1, 136, 'IFERROR(LET(v_m,selEmb*((stEmb="Pendente")+(stEmb="Em andamento")),'
                               'v_e,FILTER(HSTACK(dEmbarque[Embarque],dEmbarque[Produto],dEmbarque[StatusEmbarque],'
                               'dEmbarque[IdEmbarque]),v_m=1),SORTBY(v_e,FILTER(dEmbarque[Data],v_m=1),-1)),"")',
                   [p[:4] for p in pend] or [[""]])
        self.wf(ws, 1, 135, '=IF(INDEX(EG2#,1,1)="",0,ROWS(EG2#))', None, len(pend))
        # últimos embarques do produto da ficha
        fp = self.ficha["Produto"] if self.ficha else None
        ult = sorted([d for d in self.dEmb if d["Produto"] == fp], key=lambda d: d["Data"], reverse=True)[:6]
        self.ult_prod = ult
        ws.write(0, 141, "Últimos do produto")
        self.spill(ws, 1, 141, 'IFERROR(LET(v_p,XLOOKUP(kFichaId,dEmbarque[IdEmbarque],dEmbarque[Produto],""),'
                               'v_m,(dEmbarque[Produto]=v_p)*(dEmbarque[IdEmbarque]<>""),'
                               'v_t,FILTER(HSTACK(dEmbarque[Navio],dEmbarque[Data],dEmbarque[StatusEmbarque],'
                               'dEmbarque[IdEmbarque]),v_m=1),TAKE(SORTBY(v_t,INDEX(v_t,0,2),-1),6)),"")',
                   [[d["Navio"], self._dt(d["Data"]), d["StatusEmbarque"], d["IdEmbarque"]] for d in ult] or [[""]])
        self.wf(ws, 1, 140, '=IF(INDEX(EL2#,1,1)="",0,ROWS(EL2#))', None, len(ult))

    def _mens_val(self, k):
        mm = {m: p for m, p, n in self.R["mensal"]}
        ms = sorted(mm)[-12:]
        return mm[ms[k]] if k < len(ms) else "#N/A"

    # ------------------------------------------------------------------ peças comuns das telas
    def grade(self, ws, alturas, n_linhas):
        ws.hide_gridlines(2)
        ws.hide_row_col_headers()
        fundo = self.S(bg_color=FUNDO)
        ws.set_column(0, 0, 1.8, fundo)
        ws.set_column(1, 48, 3.3, fundo)
        ws.set_column(49, 49, 1.8, fundo)
        ws.set_column(50, 60, 3.3, fundo)
        for r in range(n_linhas):
            ws.set_row(r, alturas.get(r, 15), fundo)
        ws.set_default_row(hide_unused_rows=False)

    def caixa(self, ws, r0, c0, r1, c1, cor=BRANCO):
        """Fundo de um painel (células brancas)."""
        fm = self.S(bg_color=cor)
        for r in range(r0, r1 + 1):
            for c in range(c0, c1 + 1):
                ws.write_blank(r, c, None, fm)

    def cel(self, ws, r, c0, c1, valor=None, formula=None, cache=None, r1=None, **estilo):
        """Escreve um texto/valor ou fórmula numa célula (mesclada de c0 a c1)."""
        fm = self.S(**estilo)
        r1 = r if r1 is None else r1
        if c1 > c0 or r1 > r:
            ws.merge_range(r, c0, r1, c1, "", fm)
        if formula is not None:
            self.formula(ws, xl_rowcol_to_cell(r, c0), formula, fm, cache)
        elif valor is None:
            ws.write_blank(r, c0, None, fm)
        elif isinstance(valor, (dt.date, dt.datetime)):
            ws.write_datetime(r, c0, valor if isinstance(valor, dt.datetime) else dt.datetime(valor.year, valor.month, valor.day), fm)
        else:
            ws.write(r, c0, valor, fm)

    def px_linhas(self, alturas, r0, r1):
        return round(sum(alturas.get(r, 15) for r in range(r0, r1 + 1)) * 4 / 3)

    def caixa_texto(self, ws, r, c, texto, largura, altura, x=0, y=0, fundo=None, linha=None, cor=BRANCO,
                    negrito=False, tamanho=10, url=None, macro=None, desc="nav", alinhar="center"):
        op = {"width": largura, "height": altura, "x_offset": x, "y_offset": y, "object_position": 3,
              "font": {"name": FONTE, "size": tamanho, "color": cor, "bold": negrito},
              "align": {"vertical": "middle", "horizontal": alinhar},
              "fill": {"color": fundo} if fundo else {"none": True},
              "line": {"color": linha, "width": 1} if linha else {"none": True},
              "description": ("macro:" + macro) if macro else desc}
        if url:
            op["url"] = url
        ws.insert_textbox(r, c, texto, op)

    def cabecalho(self, ws, tela, alturas, filtros_altura=True):
        """Faixa azul com logo, título, botões e a barra de navegação."""
        for r in (0, 1, 2):
            for c in range(0, 61):
                ws.write_blank(r, c, None, self.S(bg_color=AZUL))
        for c in range(0, 61):
            ws.write_blank(3, c, None, self.S(bg_color=AZUL_MEDIO))
        ws.insert_image(0, 1, os.path.join(AQUI, "logo", "samarco-logo-fundo-escuro.png"),
                        {"x_offset": 2, "y_offset": 9, "x_scale": 26 / 412, "y_scale": 26 / 412, "object_position": 3,
                         "description": "Logo Samarco"})
        self.cel(ws, 0, 8, 30, "Qualidade dos Embarques", bg_color=AZUL, font_color=BRANCO, bold=True, font_size=15,
                 valign="bottom")
        ult = ('"Laboratório de Controle de Embarque · Unidade Ubu · "&IF(cfgUltimaAtualizacao="","dados ainda não '
               'atualizados","atualizado em "&' + dtxt("cfgUltimaAtualizacao") + '&" "&RIGHT("0"&HOUR(cfgUltimaAtualizacao),2)'
               '&":"&RIGHT("0"&MINUTE(cfgUltimaAtualizacao),2))')
        self.cel(ws, 1, 8, 30, formula=ult, cache="Laboratório de Controle de Embarque · Unidade Ubu · dados ainda não "
                 "atualizados", bg_color=AZUL, font_color=CINZA, font_size=9, valign="top")
        # separador vertical entre logo e título
        self.caixa_texto(ws, 0, 7, "", 1, 34, x=8, y=8, fundo=AZUL_CINZA, desc="nav")
        if tela == "Configurações":
            self.caixa_texto(ws, 0, 38, "Modo administrador", 170, 34, x=0, y=8, fundo=AZUL, linha=AMARELO,
                             cor=AMARELO, negrito=True, macro="ModoAdministrador")
        else:
            self.caixa_texto(ws, 0, 36, "Atualizar dados", 132, 34, x=0, y=8, fundo=AMARELO, cor=AZUL, negrito=True,
                             macro="AtualizarDados")
            self.caixa_texto(ws, 0, 41, "Exportar PDF", 120, 34, x=10, y=8, fundo=AZUL, linha=AZUL_CINZA, cor=BRANCO,
                             macro="ExportarPDF")
        # navegação
        abas = [("Visão geral", 118), ("Produtos e clientes", 158), ("Ficha do embarque", 150), ("Parâmetros", 112),
                ("Qualidade dos dados", 168)]
        x = 0
        for nome, larg in abas:
            self._aba(ws, nome, tela, x, larg)
            x += larg + 4
        self._aba(ws, "Configurações", tela, 0, 130, col=43)
        self.wb.define_name(f"'{tela}'!areaTela", f"='{tela}'!$A$1:$AX${self.ult_linha + 1}")

    def _aba(self, ws, nome, tela, x, larg, col=1):
        ativo = nome == tela
        self.caixa_texto(ws, 3, col, nome, larg, 32, x=x, y=0, fundo=AZUL_MEDIO, cor=BRANCO if ativo else NAV_TXT,
                         negrito=ativo, tamanho=10, url=f"internal:'{nome}'!A1")
        if ativo:
            self.caixa_texto(ws, 3, col, "", larg - 24, 3, x=x + 12, y=29, fundo=AMARELO)

    def rotulo_filtro(self, ws, r, c0, c1, texto):
        self.cel(ws, r, c0, c1, texto, font_color=TEXTO_SUAVE, font_size=9, align="right", indent=1)

    def entrada(self, ws, r, c0, c1, valor, nome=None, data=False, lista=None):
        estilo = dict(border=1, border_color=CINZA, font_color=AZUL_TITULO, align="center", locked=False, font_size=9)
        if data:
            estilo["num_format"] = "dd/mm/yyyy"
        self.cel(ws, r, c0, c1, valor, **estilo)
        cel = xl_rowcol_to_cell(r, c0)
        if nome:
            ws_nome = ws.get_name()
            self.wb.define_name(nome, f"='{ws_nome}'!{xl_rowcol_to_cell(r, c0, True, True)}")
        if data:
            ws.data_validation(cel, {"validate": "date", "criteria": ">=", "value": dt.date(2000, 1, 1),
                                     "error_message": "Informe uma data (dd/mm/aaaa) ou deixe vazio (todo o histórico)."})
        if lista:
            ws.data_validation(cel, {"validate": "list", "source": "=" + lista})

    def faixa_filtros(self, ws, com_navio=True):
        r = 4
        self.caixa(ws, r, 0, r, 60)
        self.cel(ws, r, 1, 3, "FILTROS", font_color=TEXTO_SUAVE, bold=True, font_size=9)
        self.rotulo_filtro(ws, r, 4, 6, "Período")
        mestre = ws.get_name() == "Visão geral"
        self.entrada(ws, r, 7, 10, None, "fDataIniEntrada" if mestre else None, data=True)
        self.cel(ws, r, 11, 11, "a", font_color=TEXTO_SUAVE, align="center")
        self.entrada(ws, r, 12, 15, None, "fDataFimEntrada" if mestre else None, data=True)
        self.rotulo_filtro(ws, r, 16, 18, "Produto")
        self.entrada(ws, r, 19, 22, "Todos", "fProduto" if mestre else None, lista="lstProdutos")
        self.rotulo_filtro(ws, r, 23, 25, "Cliente")
        self.entrada(ws, r, 26, 30, "Todos", "fCliente" if mestre else None, lista="lstClientes")
        if com_navio:
            self.rotulo_filtro(ws, r, 31, 32, "Navio")
            self.entrada(ws, r, 33, 36, "Todos", "fNavio" if mestre else None, lista="lstNavios")
        self.caixa_texto(ws, r, 37, "Limpar filtros", 96, 26, x=6, y=4, fundo=BRANCO, linha=CINZA, cor=AZUL_TITULO,
                         tamanho=9, macro="LimparFiltros")
        R = self.R
        self.cel(ws, r, 41, 48, formula='kEmbFiltro&" embarques no filtro · "&kAval&" avaliados"',
                 cache=f"{len(R['sel'])} embarques no filtro · {R['avaliados']} avaliados",
                 font_color=TEXTO_SUAVE, font_size=9, align="right")

    def titulo_painel(self, ws, r, c0, c1, texto, formula=None, cache=None):
        self.cel(ws, r, c0, c1, texto, formula=formula, cache=cache, bold=True, font_size=11, font_color=AZUL_TITULO,
                 indent=1, valign="bottom")

    def sub_painel(self, ws, r, c0, c1, texto, formula=None, cache=None):
        self.cel(ws, r, c0, c1, texto, formula=formula, cache=cache, font_color=TEXTO_SUAVE, font_size=8.5, indent=1)

    def kpi(self, ws, r, c0, c1, titulo, formula, cache, fmt, sub_f, sub_c, cor=AZUL, laranja_se=None, borda=AZUL,
            tit_formula=None):
        self.cel(ws, r, c0, c1, titulo, formula=tit_formula, cache=titulo, font_color=TEXTO_SUAVE, bold=True,
                 font_size=8, indent=1, top=2, top_color=borda, valign="bottom")
        self.cel(ws, r + 1, c0, c1, formula=formula, cache=cache, font_color=cor, bold=True, font_size=20, indent=1,
                 num_format=fmt)
        self.cel(ws, r + 2, c0, c1, formula=sub_f, cache=sub_c, font_color=TEXTO_SUAVE, font_size=8.5, indent=1,
                 valign="top")
        self.cel(ws, r + 3, c0, c1)
        if laranja_se:
            ws.conditional_format(r + 1, c0, r + 1, c0, {"type": "formula", "criteria": "=" + fx(laranja_se),
                                                         "format": self.S(font_color=LARANJA, bold=True)})

    def cartoes(self, n):
        """Colunas (c0, c1) de n cartões lado a lado na grade 1..48, com 1 coluna de intervalo."""
        larg = (48 - (n - 1)) // n
        resto = 48 - (n - 1) - larg * n
        pos, c = [], 1
        for i in range(n):
            w = larg + (1 if i >= n - resto else 0)
            pos.append((c, c + w - 1))
            c += w + 1
        return pos

    def impressao(self, ws):
        ws.set_landscape()
        ws.set_paper(9)
        ws.fit_to_pages(1, 1)
        ws.print_area(0, 0, self.ult_linha, 49)
        ws.set_margins(left=0.2, right=0.2, top=0.25, bottom=0.25)
        ws.center_horizontally()

    def proteger(self, ws):
        ws.protect(SENHA, {"select_locked_cells": False, "select_unlocked_cells": True, "objects": True})

    # ------------------------------------------------------------------ 1. Visão geral
    def tela_visao(self):
        ws, R = self.ws["Visão geral"], self.R
        alt = {0: 26, 1: 18, 2: 6, 3: 24, 4: 28, 5: 8, 6: 15, 7: 30, 8: 15, 9: 6, 10: 10, 11: 20, 12: 15,
               27: 10, 28: 20, 35: 8, 36: 10}
        for r in range(13, 27):
            alt[r] = 17
        for r in range(29, 35):
            alt[r] = 18
        self.ult_linha = 36
        self.grade(ws, alt, 40)
        self.cabecalho(ws, "Visão geral", alt)
        self.faixa_filtros(ws)
        # cartões
        sel = R["sel"]
        pend = sum(d["StatusEmbarque"] in ("Pendente", "Em andamento") for d in sel)
        res_aval = sum(1 for x in self.fEmb if x["Status"] in ("Dentro", "Fora"))
        cards = [
            ("CONFORMIDADE DOS EMBARQUES", "kPct", R["pct"], "0.0%",
             'IF(cfgMeta="","Meta não definida (Configurações)","Meta "&FIXED(cfgMeta*100,1)&"% · "&'
             'IF(kAval=0,"sem avaliados",IF(kPct>=cfgMeta,"acima ","abaixo ")&FIXED(ABS(kPct-cfgMeta)*100,1)&" p.p."))',
             "Meta não definida (Configurações)", 'AND(cfgMeta<>"",ISNUMBER(kPct),kPct<cfgMeta)'),
            ("CONFORMIDADE POR MASSA", "kPctMassa", R["pct_massa"], "0.0%",
             'FIXED(kMassaConf/1000,0)&" de "&FIXED(kMassaAval/1000,0)&" kt conformes"',
             f"{fmt_num(R['massa_conf'] / 1000, 0)} de {fmt_num(R['massa_aval'] / 1000, 0)} kt conformes",
             'AND(cfgMeta<>"",ISNUMBER(kPctMassa),kPctMassa<cfgMeta)'),
            ("EMBARQUES AVALIADOS", "kAval", R["avaliados"], "#,##0",
             'kPend&" pendente(s), fora do cálculo"', f"{pend} pendente(s), fora do cálculo", None),
            ("MASSA EMBARCADA", "kMassa/1000", R["massa_total"] / 1000, '#,##0" kt"',
             'kNavSel&" navios · "&kCliSel&" clientes"',
             f"{len({d['Navio'] for d in sel})} navios · {len({d['Cliente'] for d in sel})} clientes", None),
            ("EMBARQUES NÃO CONFORMES", "kNC", R["nao_conformes"], "#,##0", '"com ao menos 1 parâmetro fora"',
             "com ao menos 1 parâmetro fora", "kNC>0"),
            ("RESULTADOS DE PARÂMETRO FORA", "kFora", R["fora"], "#,##0",
             'IF(kResAval=0,"sem resultados avaliados","de "&FIXED(kResAval,0)&" resultados ("&FIXED(kFora/kResAval*100,1)&"%)")',
             f"de {fmt_num(res_aval, 0)} resultados ({fmt_num(R['fora'] / res_aval * 100, 1)}%)", "kFora>0"),
        ]
        for (c0, c1), (tit, form, val, fmt, sub, subc, lar) in zip(self.cartoes(6), cards):
            self.kpi(ws, 6, c0, c1, tit, form, val, fmt, sub, subc, laranja_se=lar)
        # gráfico mensal
        self.caixa(ws, 11, 1, 26, 29)
        self.titulo_painel(ws, 11, 1, 20, "Conformidade dos embarques por mês")
        self.cel(ws, 11, 21, 29, formula='IF(cfgMeta="","","- - Meta "&FIXED(cfgMeta*100,0)&"%")', cache="",
                 font_color=AMARELO_TXT, font_size=8.5, align="right", indent=1, valign="bottom")
        self.sub_painel(ws, 12, 1, 29, "% de embarques com todos os parâmetros dentro dos limites")
        self.grafico_mensal(ws, alt)
        # onde estão os desvios
        self.caixa(ws, 11, 31, 26, 48)
        self.titulo_painel(ws, 11, 31, 48, "Onde estão os desvios")
        self.sub_painel(ws, 12, 31, 48, "Resultados de parâmetro fora do limite, por parâmetro (um embarque pode ter "
                                        "mais de um)")
        cont = dict(R["pareto"])
        par = sorted(([p[0], cont.get(p[0], 0), p[4]] for p in self.params), key=lambda x: (-x[1], x[2]))
        tot = sum(c for _, c, _ in par)
        ac = 0
        for k in range(10):
            r = 14 + k
            nm, cnt, _ = par[k] if k < len(par) else ("", 0, 0)
            ac += cnt
            vis = cnt > 0
            self.cel(ws, r, 32, 38, formula=f'IF(INDEX(Calc!$A$2#,{k + 1},2)=0,"",INDEX(Calc!$A$2#,{k + 1},1))',
                     cache=nm if vis else "", font_size=9.5)
            mx = max((c for _, c, _ in par), default=0) or 1
            self.cel(ws, r, 39, 44, formula=f'IF(INDEX(Calc!$A$2#,{k + 1},2)=0,"",REPT("█",ROUND(INDEX(Calc!$A$2#,{k + 1},2)'
                                            f'/MAX(Calc!$B$2:$B$11)*20,0)))',
                     cache=("█" * round(cnt / mx * 20)) if vis else "", font_color=LARANJA, font_size=9)
            self.cel(ws, r, 45, 47, formula=f'IF(INDEX(Calc!$A$2#,{k + 1},2)=0,"",INDEX(Calc!$A$2#,{k + 1},2)&" · "&'
                                            f'FIXED(Calc!$C${k + 2}*100,0)&"%")',
                     cache=f"{cnt} · {round(ac / tot * 100) if tot else 0}%" if vis else "", font_color=TEXTO_SUAVE,
                     align="right", font_size=9)
        self.sub_painel(ws, 25, 31, 48, "Número de resultados fora · % acumulado (Pareto).")
        # conformidade por produto
        self.caixa(ws, 28, 1, 35, 13)
        self.titulo_painel(ws, 28, 1, 13, "Conformidade por produto")
        cP = self.cP
        for k in range(6):
            r = 29 + k
            g = self.prod[k] if k < len(self.prod) else None
            L = f"Calc!$AW${k + 2}"
            self.cel(ws, r, 2, 4, formula=f'IF({L}="","",{L})', cache=g[0] if g else "", bold=True,
                     font_color=AZUL_TITULO, font_size=9)
            self.cel(ws, r, 5, 9, formula=f'IF({L}="","",Calc!${cP["pct"]}${k + 2})',
                     cache=(g[1]["pct"] if g[1]["pct"] is not None else "–") if g else "", font_size=1,
                     font_color=BRANCO)
            pct = g[1]["pct"] if g else None
            self.cel(ws, r, 10, 12, formula=f'IF({L}="","",IF(ISNUMBER(Calc!${cP["pct"]}${k + 2}),'
                                            f'FIXED(Calc!${cP["pct"]}${k + 2}*100,0)&"%","–")&" · "&Calc!${cP["n"]}${k + 2}&" emb.")',
                     cache=(f"{round(pct * 100) if pct is not None else '–'}% · {g[1]['n']} emb." if pct is not None
                            else f"– · {g[1]['n']} emb.") if g else "", font_color=TEXTO_SUAVE, align="right", font_size=9)
            ws.conditional_format(r, 10, r, 10, {"type": "formula",
                                                 "criteria": f'=AND(cfgMeta<>"",ISNUMBER(Calc!${cP["pct"]}${k + 2}),'
                                                             f'Calc!${cP["pct"]}${k + 2}<cfgMeta)',
                                                 "format": self.S(font_color=LARANJA, bold=True)})
        ws.conditional_format(29, 5, 34, 5, {"type": "data_bar", "bar_color": AZUL, "bar_solid": True, "bar_only": True,
                                             "min_type": "num", "min_value": 0, "max_type": "num", "max_value": 1,
                                             "bar_no_border": True})
        # clientes com menor conformidade
        self.caixa(ws, 28, 15, 35, 27)
        self.titulo_painel(ws, 28, 15, 27, "Clientes com menor conformidade")
        for k in range(5):
            r = 29 + k
            g = self.cli_ord[k] if k < len(self.cli_ord) else None
            linha = dict(bottom=1, bottom_color=LINHA)
            self.cel(ws, r, 16, 21, formula=f'IF({k + 1}>Calc!$DQ$2,"",INDEX(Calc!$DR$2#,{k + 1},1))',
                     cache=g[0] if g else "", font_size=9.5, **linha)
            self.cel(ws, r, 22, 24, formula=f'IF({k + 1}>Calc!$DQ$2,"",INDEX(Calc!$DR$2#,{k + 1},3))',
                     cache=g[1]["pct"] if g else "", bold=True, font_color=AZUL, align="right", num_format="0%", **linha)
            self.cel(ws, r, 25, 26, formula=f'IF({k + 1}>Calc!$DQ$2,"",INDEX(Calc!$DR$2#,{k + 1},2)&" emb.")',
                     cache=f"{g[1]['aval']} emb." if g else "", font_color=TEXTO_SUAVE, align="right", font_size=8.5,
                     **linha)
            ws.conditional_format(r, 22, r, 22, {"type": "formula",
                                                 "criteria": f'=AND(cfgMeta<>"",ISNUMBER(W{r + 1}),W{r + 1}<cfgMeta)',
                                                 "format": self.S(font_color=LARANJA, bold=True)})
        # embarques não conformes recentes
        self.caixa(ws, 28, 29, 35, 48)
        self.titulo_painel(ws, 28, 29, 42, "Embarques não conformes recentes")
        self.caixa_texto(ws, 28, 43, "ver ficha →", 120, 22, x=0, y=4, fundo=BRANCO, cor=AZUL_TITULO, tamanho=9,
                         url="internal:'Ficha do embarque'!A1", alinhar="right")
        for k in range(5):
            r = 29 + k
            d = self.nc_rec[k] if k < len(self.nc_rec) else None
            linha = dict(bottom=1, bottom_color=LINHA)
            cond = f'IF({k + 1}>Calc!$DH$2,"",'
            self.cel(ws, r, 30, 34, formula=cond + f'INDEX(Calc!$DI$2#,{k + 1},1))', cache=d["Navio"] if d else "",
                     bold=True, font_size=9.5, **linha)
            self.cel(ws, r, 35, 37, formula=cond + f'INDEX(Calc!$DI$2#,{k + 1},2))',
                     cache=self._dt(d["Data"]) if d else "", font_color=TEXTO_SUAVE, num_format="dd/mm/yyyy", **linha)
            self.cel(ws, r, 38, 40, formula=cond + f'INDEX(Calc!$DI$2#,{k + 1},3))', cache=d["Produto"] if d else "",
                     font_color=TEXTO_SUAVE, **linha)
            desv = ""
            if d:
                desv = " · ".join(f"{SIGLAS[x['Parametro']]} {'+' if x['Afastamento'] > 0 else ''}"
                                  f"{fmt_num(x['Afastamento'], 3).rstrip('0').rstrip(',')} {x['Unidade']}"
                                  for x in self.fEmb if x["IdEmbarque"] == d["IdEmbarque"] and x["Status"] == "Fora")
            self.cel(ws, r, 41, 48, formula=cond + f'TEXTJOIN(" · ",TRUE,FILTER(XLOOKUP(fEmbarque[Parâmetro],'
                     f'tbParametros[Parâmetro],tbParametros[Sigla],fEmbarque[Parâmetro])&" "&IF(fEmbarque[Afastamento]>0,"+","")'
                     f'&fEmbarque[Afastamento]&" "&fEmbarque[Unidade],(fEmbarque[IdEmbarque]=INDEX(Calc!$DI$2#,{k + 1},4))*'
                     f'(fEmbarque[Status]="Fora"),"")))', cache=desv, font_color=LARANJA, bold=True, font_size=8.5, **linha)
        self.impressao(ws)
        self.proteger(ws)

    def grafico_mensal(self, ws, alt):
        n = self.n_meses
        fonte = {"name": FONTE, "size": 8, "color": TEXTO_SUAVE}
        rng = lambda c: f"=Calc!${c}$2:${c}${1 + max(n, 1)}"
        ch = self.wb.add_chart({"type": "column", "name": "grfMensal"})
        for nome, col, cor in [("Dentro da meta", "DM", AZUL), ("Abaixo da meta", "DN", AZUL_CINZA)]:
            ch.add_series({"name": nome, "categories": rng("K"), "values": rng(col), "fill": {"color": cor},
                           "gap": 55, "overlap": 100,
                           "data_labels": {"value": True, "num_format": "0%", "font": {**fonte, "bold": True}}})
        lm = self.wb.add_chart({"type": "line"})
        lm.add_series({"name": "Meta", "categories": rng("K"), "values": rng("DO"),
                       "line": {"color": AMARELO, "width": 2, "dash_type": "dash"}})
        ch.combine(lm)
        ch.set_y_axis({"num_format": "0%", "min": 0, "max": 1, "num_font": fonte,
                       "major_gridlines": {"visible": True, "line": {"color": LINHA}}, "line": {"none": True}})
        ch.set_x_axis({"num_font": fonte, "line": {"color": CINZA}})
        ch.set_legend({"none": True})
        ch.set_chartarea({"border": {"none": True}, "fill": {"color": BRANCO}})
        ch.set_plotarea({"layout": {"x": 0.06, "y": 0.04, "width": 0.92, "height": 0.78}})
        ch.set_size({"width": 29 * 28 - 10, "height": self.px_linhas(alt, 13, 26) - 6})
        ws.insert_chart(13, 1, ch, {"x_offset": 6, "y_offset": 2, "object_position": 3})

    # ------------------------------------------------------------------ 2. Produtos e clientes
    def tela_produtos(self):
        ws, R = self.ws["Produtos e clientes"], self.R
        alt = {0: 26, 1: 18, 2: 6, 3: 24, 4: 28, 5: 8, 6: 18, 7: 30, 8: 12, 9: 8, 10: 13, 11: 16, 12: 13, 13: 16,
               14: 6, 15: 10, 16: 22, 17: 15, 18: 18, 33: 8}
        for r in range(19, 33):
            alt[r] = 17
        self.ult_linha = 33
        self.grade(ws, alt, 36)
        self.cabecalho(ws, "Produtos e clientes", alt)
        self.faixa_filtros(ws, com_navio=False)
        cP = self.cP
        pos = self.cartoes(6)
        for k, (c0, c1) in enumerate(pos):
            g = self.prod[k] if k < len(self.prod) else None
            self.caixa(ws, 6, c0, 14, c1)
            L = f"Calc!$AW${k + 2}"
            ref_ = lambda col: f"Calc!${cP[col]}${k + 2}"
            se = lambda expr: f'IF({L}="","",{expr})'
            m = c0 + 3
            self.cel(ws, 6, c0, m, formula=se(L), cache=g[0] if g else "", bold=True, font_size=12,
                     font_color=AZUL_TITULO, indent=1)
            self.cel(ws, 6, m + 1, c1, formula=se(f'{ref_("n")}&" embarques"'), cache=f"{g[1]['n']} embarques" if g else "",
                     font_color=TEXTO_SUAVE, font_size=8, align="right")
            self.cel(ws, 7, c0, m, formula=se(ref_("pct")), cache=(g[1]["pct"] if g[1]["pct"] is not None else "–") if g else "",
                     bold=True, font_size=20, font_color=AZUL, num_format="0%", indent=1)
            self.cel(ws, 7, m + 1, c1, formula=se(ref_("pct_massa")),
                     cache=(g[1]["pct_massa"] if g[1]["pct_massa"] is not None else "–") if g else "", bold=True,
                     font_size=13, font_color=AZUL, num_format="0%")
            self.cel(ws, 8, c0, m, "conformidade" if g else None, formula=se('"conformidade"'), cache="conformidade" if g else "",
                     font_color=TEXTO_SUAVE, font_size=8, indent=1)
            self.cel(ws, 8, m + 1, c1, formula=se('"por massa"'), cache="por massa" if g else "", font_color=TEXTO_SUAVE,
                     font_size=8)
            self.cel(ws, 9, c0, c1, formula=se(f'IF(ISNUMBER({ref_("pct")}),{ref_("pct")},0)'),
                     cache=(g[1]["pct"] or 0) if g else "", font_size=1, font_color=BRANCO)
            ws.conditional_format(9, c0, 9, c0, {"type": "data_bar", "bar_color": AZUL, "bar_solid": True,
                                                 "bar_only": True, "min_type": "num", "min_value": 0,
                                                 "max_type": "num", "max_value": 1, "bar_no_border": True})
            ws.conditional_format(7, c0, 7, c0, {"type": "formula",
                                                 "criteria": f'=AND(cfgMeta<>"",ISNUMBER({ref_("pct")}),{ref_("pct")}<cfgMeta)',
                                                 "format": self.S(font_color=LARANJA, bold=True)})
            rot = dict(font_color=TEXTO_SUAVE, font_size=8, indent=1)
            self.cel(ws, 10, c0, m, formula=se('"Massa"'), cache="Massa" if g else "", **rot)
            self.cel(ws, 10, m + 1, c1, formula=se('"Não conformes"'), cache="Não conformes" if g else "", **rot)
            self.cel(ws, 11, c0, m, formula=se(f'{ref_("massa")}/1000'), cache=(g[1]["massa"] / 1000) if g else "",
                     bold=True, font_size=10, num_format='#,##0" kt"', indent=1, align="left")
            self.cel(ws, 11, m + 1, c1, formula=se(f'{ref_("aval")}-{ref_("conf")}'),
                     cache=(g[1]["aval"] - g[1]["conf"]) if g else "", bold=True, font_size=10, indent=1, align="left")
            self.cel(ws, 12, c0, m, formula=se('"Mais crítico"'), cache="Mais crítico" if g else "", **rot)
            self.cel(ws, 12, m + 1, c1, formula=se('"Umidade pond."'), cache="Umidade pond." if g else "", **rot)
            crit = (f"{g[1]['critico'][0]} ({g[1]['critico'][1]})" if g[1]["critico"] else "–") if g else ""
            self.cel(ws, 13, c0, m, formula=se(ref_("critico")), cache=crit, bold=True, font_size=9,
                     font_color=LARANJA, indent=1)
            self.cel(ws, 13, m + 1, c1, formula=se(ref_("umid")),
                     cache=(g[1]["umid"] if g[1]["umid"] is not None else "–") if g else "", bold=True, font_size=10,
                     num_format='0.00" %"', indent=1, align="left")
        # clientes
        self.caixa(ws, 16, 1, 33, 23)
        self.titulo_painel(ws, 16, 1, 12, "Clientes")
        self.cel(ws, 16, 13, 23, "ordenados pela conformidade (menor primeiro)", font_color=TEXTO_SUAVE, font_size=8.5,
                 valign="bottom", align="right")
        cab = dict(bold=True, font_size=8, font_color=TEXTO_SUAVE, bottom=2, bottom_color=AZUL)
        colunas = [("CLIENTE", 2, 5, "left"), ("EMB.", 6, 7, "right"), ("CONFORMIDADE", 8, 13, "left"),
                   ("MASSA", 14, 16, "right"), ("NÃO CONF.", 17, 18, "right"), ("DESVIO PRINCIPAL", 19, 22, "left")]
        for t, a, b, al in colunas:
            self.cel(ws, 18, a, b, t, align=al, **cab)
        for k in range(14):
            r = 19 + k
            g = self.cli_ord[k] if k < len(self.cli_ord) else None
            cond = f'IF({k + 1}>Calc!$DQ$2,"",'
            ln = dict(bottom=1, bottom_color=LINHA, font_size=9)
            self.cel(ws, r, 2, 5, formula=cond + f'INDEX(Calc!$DR$2#,{k + 1},1))', cache=g[0] if g else "", bold=True, **ln)
            self.cel(ws, r, 6, 7, formula=cond + f'INDEX(Calc!$DR$2#,{k + 1},2))', cache=g[1]["aval"] if g else "",
                     align="right", font_color=TEXTO_SUAVE, **ln)
            self.cel(ws, r, 8, 11, formula=cond + f'INDEX(Calc!$DR$2#,{k + 1},3))', cache=g[1]["pct"] if g else "",
                     font_color=BRANCO, **{**ln, "font_size": 1})
            self.cel(ws, r, 12, 13, formula=cond + f'INDEX(Calc!$DR$2#,{k + 1},3))', cache=g[1]["pct"] if g else "",
                     bold=True, font_color=AZUL, num_format="0%", align="right", **ln)
            self.cel(ws, r, 14, 16, formula=cond + f'INDEX(Calc!$DR$2#,{k + 1},4)/1000)',
                     cache=(g[1]["massa"] / 1000) if g else "", num_format='#,##0" kt"', align="right",
                     font_color=TEXTO_SUAVE, **ln)
            self.cel(ws, r, 17, 18, formula=cond + f'INDEX(Calc!$DR$2#,{k + 1},5))',
                     cache=(g[1]["aval"] - g[1]["conf"]) if g else "", align="right", font_color=TEXTO_SUAVE, **ln)
            self.cel(ws, r, 19, 22, formula=cond + f'INDEX(Calc!$DR$2#,{k + 1},6))',
                     cache=(f"{g[1]['critico'][0]} ({g[1]['critico'][1]})" if g[1]["critico"] else "–") if g else "",
                     font_color=TEXTO_SUAVE, indent=1, **ln)
            ws.conditional_format(r, 12, r, 12, {"type": "formula",
                                                 "criteria": f'=AND(cfgMeta<>"",ISNUMBER(M{r + 1}),M{r + 1}<cfgMeta)',
                                                 "format": self.S(font_color=LARANJA, bold=True)})
        ws.conditional_format(19, 8, 32, 8, {"type": "data_bar", "bar_color": AZUL, "bar_solid": True, "bar_only": True,
                                             "min_type": "num", "min_value": 0, "max_type": "num", "max_value": 1,
                                             "bar_no_border": True})
        # mapa produto x parâmetro
        self.caixa(ws, 16, 25, 33, 48)
        self.titulo_painel(ws, 16, 25, 48, "Mapa de desvios: produto × parâmetro")
        self.sub_painel(ws, 17, 25, 48, "% dos resultados avaliados que ficaram fora do limite · quanto mais laranja, "
                                        "mais desvios")
        nomes_p = [p[0] for p in self.params]
        for j, p in enumerate(nomes_p):
            c = 28 + 2 * j
            self.cel(ws, 18, c, c + 1, formula=f'IFERROR(INDEX(SORTBY(tbParametros[Sigla],tbParametros[Ordem]),{j + 1}),"")',
                     cache=SIGLAS[p], bold=True, font_size=8, font_color=TEXTO_SUAVE, align="center", text_wrap=True)
        for k in range(6):
            r0 = 19 + 2 * k
            g = self.prod[k] if k < len(self.prod) else None
            self.cel(ws, r0, 25, 27, formula=f'IF(Calc!$AW${k + 2}="","",Calc!$AW${k + 2})', cache=g[0] if g else "",
                     r1=r0 + 1, bold=True, font_color=AZUL_TITULO, font_size=9, indent=1)
            for j, p in enumerate(nomes_p):
                c = 28 + 2 * j
                H = xl_rowcol_to_cell(18, c, row_abs=True)
                v = ""
                if g:
                    m = self.R["matriz"].get((g[0], p))
                    v = "–" if m is None else m
                P = f"$Z${r0 + 1}"
                self.cel(ws, r0, c, c + 1, r1=r0 + 1,
                         formula=f'IF({P}="","",LET(v_p,INDEX(SORTBY(tbParametros[Parâmetro],tbParametros[Ordem]),{j + 1}),'
                                 f'v_m,selFato*(fEmbarque[Produto]={P})*(fEmbarque[Parâmetro]=v_p),'
                                 f'v_a,SUM(v_m*((fEmbarque[Status]="Dentro")+(fEmbarque[Status]="Fora"))),'
                                 f'IF(v_a=0,"–",SUM(v_m*(fEmbarque[Status]="Fora"))/v_a)))',
                         cache=v, num_format="0.0%", align="center", font_size=9, bold=True, border=1,
                         border_color=BRANCO)
        ws.conditional_format(19, 28, 30, 47, {"type": "2_color_scale", "min_type": "num", "min_value": 0,
                                               "max_type": "num", "max_value": 0.1, "min_color": "#FFFFFF",
                                               "max_color": LARANJA})
        ws.conditional_format(19, 28, 30, 47, {"type": "cell", "criteria": "==", "value": '"–"',
                                               "format": self.S(bg_color=FUNDO, font_color="#7B8A95", bold=False)})
        ws.conditional_format(19, 28, 30, 47, {"type": "cell", "criteria": "==", "value": 0,
                                               "format": self.S(font_color="#7B8A95", bold=False)})
        self.sub_painel(ws, 32, 25, 48, "“–” = parâmetro sem especificação para o produto (ou sem resultado avaliado).")
        self.impressao(ws)
        self.proteger(ws)

    # ------------------------------------------------------------------ 3. Ficha do embarque
    def tela_ficha(self):
        ws, R = self.ws["Ficha do embarque"], self.R
        alt = {0: 26, 1: 18, 2: 6, 3: 24, 4: 28, 5: 8, 6: 24, 7: 20, 8: 8, 9: 10, 10: 22, 11: 18, 22: 15, 23: 8}
        for r in range(12, 22):
            alt[r] = 21
        self.ult_linha = 24
        self.grade(ws, alt, 28)
        self.cabecalho(ws, "Ficha do embarque", alt)
        self.caixa(ws, 4, 0, 4, 60)
        self.cel(ws, 4, 1, 5, "EMBARQUE", font_color=TEXTO_SUAVE, bold=True, font_size=9)
        d = self.ficha
        rot = f"{d['Embarque']} · {d['Produto']}" if d else ""
        self.entrada(ws, 4, 6, 19, "", "fFicha", lista="lstFicha")
        self.cel(ws, 4, 21, 46, "Escolha na lista (mais recentes primeiro). Vazio = o embarque mais recente com "
                                "resultados. A lista segue os filtros de período, produto e cliente.",
                 font_color=TEXTO_SUAVE, font_size=8.5)
        dd = lambda campo: f'XLOOKUP(kFichaId,dEmbarque[IdEmbarque],dEmbarque[{campo}],"")'
        # cartão do embarque
        self.caixa(ws, 6, 1, 8, 34)
        self.cel(ws, 6, 1, 12, formula=dd("Navio"), cache=d["Navio"] if d else "", bold=True, font_size=16,
                 font_color=AZUL_TITULO, indent=1)
        n_fora = d["Fora"] if d else 0
        chip = (f"Não conforme · {n_fora} parâmetro(s) fora" if d and d["StatusEmbarque"] == "Não conforme"
                else (d["StatusEmbarque"] if d else ""))
        self.cel(ws, 7, 1, 10, formula=f'LET(v_s,{dd("StatusEmbarque")},IF(v_s="Não conforme","Não conforme · "&'
                                       f'{dd("Fora")}&" parâmetro(s) fora",v_s))', cache=chip, bold=True, font_size=9,
                 align="center")
        for txt, cor_bg, cor_fg in [("Não conforme", LARANJA_BG, LARANJA_TXT), ("Conforme", AZUL_CLARO_BG, AZUL_TITULO),
                                    ("Pendente", AMARELO_BG, AMARELO_TXT), ("Em andamento", AMARELO_BG, AMARELO_TXT)]:
            ws.conditional_format(7, 1, 7, 1, {"type": "text", "criteria": "begins with", "value": txt,
                                               "format": self.S(bg_color=cor_bg, font_color=cor_fg, bold=True)})
        campos = [("Cliente", "Cliente", 14, 18, None), ("Produto", "Produto", 19, 23, None),
                  ("Início do embarque", "Data", 24, 28, "dd/mm/yyyy"), ("Massa (carga TMN)", "Massa", 29, 33, '#,##0" t"')]
        for rotulo, campo, a, b, nf in campos:
            self.cel(ws, 6, a, b, rotulo, font_color=TEXTO_SUAVE, font_size=8.5, valign="bottom")
            val = (self._dt(d["Data"]) if campo == "Data" else d[campo]) if d else ""
            self.cel(ws, 7, a, b, formula=dd(campo), cache=val, bold=True, font_size=11, num_format=nf or "General",
                     align="left")
        self.formula(ws, "BA1", "kFichaId", self.S(bg_color=FUNDO, font_color=FUNDO), d["IdEmbarque"] if d else "")
        # tabela de resultados
        self.caixa(ws, 10, 1, 23, 34)
        self.titulo_painel(ws, 10, 1, 34, "Resultados × limites de especificação")
        cab = dict(bold=True, font_size=8, font_color=TEXTO_SUAVE, bottom=2, bottom_color=AZUL)
        cols = [("PARÂMETRO", 2, 8, "left"), ("UNID.", 9, 10, "left"), ("LIE", 11, 12, "right"), ("LSE", 13, 14, "right"),
                ("RESULTADO", 15, 17, "right"), ("FOLGA ATÉ O LIMITE", 18, 25, "left"), ("SITUAÇÃO", 26, 29, "center"),
                ("AFASTAMENTO", 30, 33, "right")]
        for t, a, b, al in cols:
            self.cel(ws, 11, a, b, t, align=al, **cab)
        linhas = {x["Parametro"]: x for x in self.fEmb if d and x["IdEmbarque"] == d["IdEmbarque"]}
        for k, p in enumerate(self.params):
            r = 12 + k
            x = linhas.get(p[0])
            ln = dict(bottom=1, bottom_color=LINHA, font_size=9.5)
            pr = f"$C${r + 1}"
            m = f'XMATCH(1,(fEmbarque[IdEmbarque]=kFichaId)*(fEmbarque[Parâmetro]={pr}))'
            campo = lambda c: (f'LET(v_i,{m},IF(ISNA(v_i),"–",IF(INDEX(fEmbarque[{c}],v_i)="","–",'
                               f'INDEX(fEmbarque[{c}],v_i))))')
            self.cel(ws, r, 2, 8, formula=f'IFERROR(INDEX(SORTBY(tbParametros[Parâmetro],tbParametros[Ordem]),{k + 1}),"")',
                     cache=p[0], bold=True, **ln)
            self.cel(ws, r, 9, 10, formula=f'XLOOKUP({pr},tbParametros[Parâmetro],tbParametros[Unidade],"")', cache=p[2],
                     font_color=TEXTO_SUAVE, **ln)
            g = lambda v: "–" if v is None else v
            self.cel(ws, r, 11, 12, formula=campo("LIE"), cache=g(x["LIE"]) if x else "–", align="right",
                     font_color=TEXTO_SUAVE, num_format="#,##0.0##", **ln)
            self.cel(ws, r, 13, 14, formula=campo("LSE"), cache=g(x["LSE"]) if x else "–", align="right",
                     font_color=TEXTO_SUAVE, num_format="#,##0.0##", **ln)
            self.cel(ws, r, 15, 17, formula=campo("ValorComparado"), cache=g(x["ValorComparado"]) if x else "–",
                     align="right", bold=True, num_format="#,##0.0##", **ln)
            folga = ""
            if x and x["Status"] in ("Dentro", "Fora"):
                fs = []
                if x["LSE"] is not None:
                    fs.append((x["LSE"] - x["ValorComparado"]) / abs(x["LSE"]))
                if x["LIE"] is not None:
                    fs.append((x["ValorComparado"] - x["LIE"]) / abs(x["LIE"]))
                folga = min(fs)
            self.cel(ws, r, 18, 25,
                     formula=f'LET(v_v,P{r + 1},v_lie,L{r + 1},v_lse,N{r + 1},IF(NOT(ISNUMBER(v_v)),"",'
                             f'IF(AND(NOT(ISNUMBER(v_lie)),NOT(ISNUMBER(v_lse))),"",MIN(IF(ISNUMBER(v_lse),'
                             f'(v_lse-v_v)/ABS(v_lse),9E+99),IF(ISNUMBER(v_lie),(v_v-v_lie)/ABS(v_lie),9E+99)))))',
                     cache=folga, num_format='+0.0%;-0.0%;0.0%', font_color=TEXTO_SUAVE, font_size=8.5, **{
                         k_: v_ for k_, v_ in ln.items() if k_ != "font_size"})
            self.cel(ws, r, 26, 29, formula=campo("Status"), cache=x["Status"] if x else "–", align="center", bold=True,
                     font_size=8.5, **{k_: v_ for k_, v_ in ln.items() if k_ != "font_size"})
            af = ""
            if x and x["Status"] == "Fora":
                af = f"{'+' if x['Afastamento'] > 0 else ''}{fmt_num(x['Afastamento'], 3).rstrip('0').rstrip(',')} {x['Unidade']}"
            self.cel(ws, r, 30, 33, formula=f'IF(AA{r + 1}<>"Fora","",LET(v_i,{m},v_a,INDEX(fEmbarque[Afastamento],v_i),'
                                            f'IF(v_a>0,"+","")&v_a&" "&J{r + 1}))',
                     cache=af, align="right", bold=True, font_color=LARANJA, **ln)
        for txt, bg, fg in [("Fora", LARANJA_BG, LARANJA_TXT), ("Dentro", AZUL_CLARO_BG, AZUL_TITULO),
                            ("Sem especificação", FUNDO, TEXTO_SUAVE), ("Sem resultado", AMARELO_BG, AMARELO_TXT)]:
            ws.conditional_format(12, 26, 21, 26, {"type": "cell", "criteria": "==", "value": f'"{txt}"',
                                                   "format": self.S(bg_color=bg, font_color=fg, bold=True)})
        ws.conditional_format(12, 18, 21, 18, {"type": "data_bar", "bar_color": AZUL_CINZA, "bar_solid": True,
                                               "bar_negative_color": LARANJA, "bar_axis_position": "middle",
                                               "bar_no_border": True, "min_type": "num", "min_value": -0.2,
                                               "max_type": "num", "max_value": 0.2})
        self.sub_painel(ws, 22, 1, 34, "Folga = distância até o limite mais próximo, em % do limite (barra laranja = "
                                       "fora). Resultado comparado após o arredondamento definido em Configurações.")
        # lateral: últimos embarques do produto
        self.caixa(ws, 6, 36, 17, 48)
        self.titulo_painel(ws, 6, 36, 48, "Últimos embarques do produto")
        self.sub_painel(ws, 7, 36, 48, "", formula=f'{dd("Produto")}&" · para comparar com o histórico"',
                        cache=f"{d['Produto']} · para comparar com o histórico" if d else "")
        for k in range(6):
            r = 10 + k
            u = self.ult_prod[k] if k < len(self.ult_prod) else None
            cond = f'IF({k + 1}>Calc!$EK$2,"",'
            ln = dict(bottom=1, bottom_color=LINHA, font_size=9)
            self.cel(ws, r, 37, 41, formula=cond + f'INDEX(Calc!$EL$2#,{k + 1},1))', cache=u["Navio"] if u else "", **ln)
            self.cel(ws, r, 42, 44, formula=cond + f'INDEX(Calc!$EL$2#,{k + 1},2))', cache=self._dt(u["Data"]) if u else "",
                     num_format="dd/mm/yyyy", font_color=TEXTO_SUAVE, **ln)
            self.cel(ws, r, 45, 47, formula=cond + f'INDEX(Calc!$EL$2#,{k + 1},3))', cache=u["StatusEmbarque"] if u else "",
                     align="center", bold=True, font_size=8, bottom=1, bottom_color=LINHA)
            # (formatação condicional não aceita listas despejadas nem referências de tabela:
            #  compara a 4ª coluna da lista na aba Calc com o Id guardado em BA1 desta tela)
            ws.conditional_format(r, 37, r, 37, {"type": "formula",
                                                 "criteria": f'=Calc!$EO${k + 2}=$BA$1',
                                                 "format": self.S(bold=True, font_color=AZUL_TITULO)})
        for txt, bg, fg in [("Não conforme", LARANJA_BG, LARANJA_TXT), ("Conforme", AZUL_CLARO_BG, AZUL_TITULO),
                            ("Pendente", AMARELO_BG, AMARELO_TXT), ("Em andamento", AMARELO_BG, AMARELO_TXT)]:
            ws.conditional_format(10, 45, 15, 45, {"type": "cell", "criteria": "==", "value": f'"{txt}"',
                                                   "format": self.S(bg_color=bg, font_color=fg, bold=True)})
        # origem do dado
        self.caixa(ws, 18, 36, 23, 48)
        self.titulo_painel(ws, 18, 36, 48, "Origem do dado")
        arq = d["Arquivo"] if d else ""
        lg = next((r for r in self.log if r["Arquivo"] == arq), None)
        self.cel(ws, 19, 37, 47, formula=dd("Arquivo"), cache=arq, font_size=9, text_wrap=True, r1=20)
        lgf = lambda c: f'XLOOKUP({dd("Arquivo")},tbLog[Arquivo],tbLog[{c}],"")'
        self.cel(ws, 21, 37, 47, formula=f'"Pasta "&IF({lgf("Pasta")}="","principal",{lgf("Pasta")})&" · modificado em "&'
                                         + dtxt(lgf("Modificado")),
                 cache=f"Pasta principal · modificado em {lg['Modificado']:%d/%m/%Y}" if lg else "",
                 font_color=TEXTO_SUAVE, font_size=8.5)
        self.cel(ws, 22, 37, 40, formula=f'IF({lgf("Situação")}="OK","Leitura OK",{lgf("Situação")})',
                 cache="Leitura OK" if lg and lg["Status"] == "OK" else (lg["Status"] if lg else ""), bold=True,
                 font_size=8.5, align="center", bg_color=AZUL_CLARO_BG, font_color=AZUL_TITULO)
        self.impressao(ws)
        self.proteger(ws)

    # ------------------------------------------------------------------ 4. Parâmetros
    def tela_parametros(self):
        ws, R = self.ws["Parâmetros"], self.R
        alt = {0: 26, 1: 18, 2: 6, 3: 24, 4: 28, 5: 8, 6: 15, 7: 26, 8: 15, 9: 6, 10: 10, 11: 20, 12: 14, 25: 10,
               26: 20, 27: 16}
        for r in range(13, 25):
            alt[r] = 17
        for r in range(28, 38):
            alt[r] = 16
        alt[38] = 8
        self.ult_linha = 38
        self.grade(ws, alt, 42)
        self.cabecalho(ws, "Parâmetros", alt)
        self.caixa(ws, 4, 0, 4, 60)
        self.cel(ws, 4, 1, 5, "PARÂMETRO", font_color=TEXTO_SUAVE, bold=True, font_size=9)
        self.entrada(ws, 4, 6, 12, ref.PARAM_UMIDADE, "fParametro", lista="lstParametros")
        self.rotulo_filtro(ws, 4, 13, 15, "Produto")
        self.entrada(ws, 4, 16, 20, "Todos", "fProdutoParam", lista="lstProdutos")
        self.cel(ws, 4, 22, 47, "Os limites mudam por produto: escolha um produto para ver a faixa correta. Período e "
                                "cliente seguem a Visão geral.", font_color=TEXTO_SUAVE, font_size=8.5)
        serie = [s for s in R["serie"] if s["Valor"] is not None]
        vals = [s["Valor"] for s in serie]
        est = R["estatisticas"][ref.PARAM_UMIDADE]
        mp = "kMaskParam"
        vf = f"FILTER(fEmbarque[Valor],{mp}=1)"
        un = 'kUnidParam'
        umid = R["umidade_ponderada"]
        fo = [s for s in serie if s["Status"] == "Fora"]
        av = [s for s in serie if s["Status"] in ("Dentro", "Fora")]
        mx = max(serie, key=lambda s: s["Valor"]) if serie else None
        ma = max(fo, key=lambda s: abs(s["Afastamento"])) if fo else None
        cards = [
            (None, 'IF(fParametro=cfgParamUmidade,"MÉDIA PONDERADA PELA MASSA","MÉDIA")', "MÉDIA PONDERADA PELA MASSA",
             f'IF(SUM({mp})=0,"–",IF(fParametro=cfgParamUmidade,LET(v_m,{mp}*(fEmbarque[Massa]>0),v_w,SUM(v_m*fEmbarque[Massa]),'
             f'IF(v_w=0,"–",SUM(v_m*fEmbarque[Massa]*fEmbarque[Valor])/v_w)),AVERAGE({vf})))',
             umid, '#,##0.00#', f'IF(SUM({mp})=0,"",IF(fParametro=cfgParamUmidade,"média simples "&FIXED(AVERAGE({vf}),2),'
                                 f'"n = "&SUM({mp})&" embarques")&" "&{un})',
             f"média simples {fmt_num(est['media'], 2)} %"),
            ("RESULTADOS FORA", None, None,
             f'SUM({mp}*(fEmbarque[Status]="Fora"))&" de "&SUM({mp}*((fEmbarque[Status]="Dentro")+(fEmbarque[Status]="Fora")))',
             f"{len(fo)} de {len(av)}", "@",
             f'LET(v_a,SUM({mp}*((fEmbarque[Status]="Dentro")+(fEmbarque[Status]="Fora"))),IF(v_a=0,"sem resultados avaliados",'
             f'FIXED(SUM({mp}*(fEmbarque[Status]="Fora"))/v_a*100,1)&"% dos embarques avaliados"))',
             f"{fmt_num(len(fo) / len(av) * 100, 1)}% dos embarques avaliados" if av else ""),
            ("DESVIO PADRÃO (AMOSTRAL)", None, None, f'IF(SUM({mp})<2,"–",STDEV.S({vf}))', est["dp"], '#,##0.00#',
             f'"n = "&SUM({mp})&" embarques · "&{un}', f"n = {est['n']} embarques · %"),
            ("MAIOR VALOR", None, None, f'IF(SUM({mp})=0,"–",MAX({vf}))', mx["Valor"] if mx else "–", '#,##0.00#',
             f'IF(SUM({mp})=0,"",XLOOKUP(MAX({vf}),{vf},FILTER(fEmbarque[Navio]&" · "&' + dtxt("fEmbarque[Data]") + f',{mp}=1),""))',
             f"{mx['Navio']} · {mx['Data']:%d/%m/%Y}" if mx else ""),
            ("MAIOR AFASTAMENTO", None, None,
             f'LET(v_m,{mp}*(fEmbarque[Status]="Fora"),IF(SUM(v_m)=0,"–",LET(v_a,FILTER(fEmbarque[Afastamento],v_m=1),'
             f'INDEX(v_a,XMATCH(MAX(ABS(v_a)),ABS(v_a))))))', ma["Afastamento"] if ma else "–",
             '+#,##0.0##;-#,##0.0##',
             f'LET(v_m,{mp}*(fEmbarque[Status]="Fora"),IF(SUM(v_m)=0,"nenhum resultado fora",LET(v_a,FILTER(fEmbarque[Afastamento],v_m=1),'
             f'v_i,XMATCH(MAX(ABS(v_a)),ABS(v_a)),IF(INDEX(FILTER(fEmbarque[LimiteViolado],v_m=1),v_i)="LSE","acima do LSE de ",'
             f'"abaixo do LIE de ")&INDEX(FILTER(IF(fEmbarque[LimiteViolado]="LSE",fEmbarque[LSE],fEmbarque[LIE]),v_m=1),v_i)&" "&{un})))',
             (f"acima do LSE de {fmt_num(ma['LSE'], 1)} %" if ma and ma["LimiteViolado"] == "LSE" else "") if ma else
             "nenhum resultado fora"),
        ]
        for (c0, c1), (tit, tit_f, tit_c, form, val, nf, sub, subc) in zip(self.cartoes(5), cards):
            self.kpi(ws, 6, c0, c1, tit or tit_c, form, val, nf, sub, subc,
                     cor=LARANJA if (tit or "").startswith(("RESULTADOS FORA", "MAIOR")) else AZUL, tit_formula=tit_f)
        # TEXT com "dd/mm/yyyy" depende do idioma; o subtítulo do MAIOR VALOR usa dtxt em vez de TEXT
        # gráfico de resultados por embarque
        self.caixa(ws, 11, 1, 24, 29)
        self.titulo_painel(ws, 11, 1, 18, "", formula='fParametro&" por embarque (ordem cronológica)"',
                           cache="Umidade por embarque (ordem cronológica)")
        self.cel(ws, 11, 19, 29, "- - LIE / LSE (especificação)   ● Fora", font_color=TEXTO_SUAVE, font_size=8.5,
                 align="right", valign="bottom", indent=1)
        self.sub_painel(ws, 12, 1, 29, "", formula='"Últimos "&MIN(30,Calc!$V$2)&" embarques · "&IF(fProdutoParam="Todos",'
                                                   '"todos os produtos",fProdutoParam)&" · limites da própria planilha (não '
                                                   'são limites de controle)"',
                        cache=f"Últimos {len(serie[-30:])} embarques · todos os produtos · limites da própria planilha "
                              f"(não são limites de controle)")
        self.grafico_serie(ws, alt)
        self.caixa(ws, 11, 31, 24, 48)
        self.titulo_painel(ws, 11, 31, 48, "", formula='"Distribuição: "&fParametro', cache="Distribuição: Umidade")
        self.sub_painel(ws, 12, 31, 48, "Frequência de embarques por faixa de valor; linhas = LIE/LSE do embarque mais recente")
        self.grafico_hist(ws, alt)
        # tabela de todos os parâmetros
        self.caixa(ws, 26, 1, 38, 48)
        self.titulo_painel(ws, 26, 1, 48, "Todos os parâmetros no período")
        cab = dict(bold=True, font_size=8, font_color=TEXTO_SUAVE, bottom=2, bottom_color=AZUL)
        cols = [("PARÂMETRO", 2, 9, "left"), ("UNID.", 10, 11, "left"), ("EMBARQUES", 12, 15, "right"),
                ("MÉDIA", 16, 19, "right"), ("DESVIO PADRÃO", 20, 24, "right"), ("MÍNIMO", 25, 28, "right"),
                ("MÁXIMO", 29, 32, "right"), ("FORA", 33, 38, "right"), ("MAIOR AFASTAMENTO", 39, 47, "right")]
        for t, a, b, al in cols:
            self.cel(ws, 27, a, b, t, align=al, **cab)
        for k, p in enumerate(self.params):
            r = 28 + k
            e = R["estatisticas"][p[0]]
            P = f"$C${r + 1}"
            m = f'(selFato*(fEmbarque[Parâmetro]={P})*(fEmbarque[Valor]<>""){self.MASK_EXTRA})'
            v = f"FILTER(fEmbarque[Valor],{m}=1)"
            ln = dict(bottom=1, bottom_color=LINHA, font_size=9)
            self.cel(ws, r, 2, 9, formula=f'IFERROR(INDEX(SORTBY(tbParametros[Parâmetro],tbParametros[Ordem]),{k + 1}),"")',
                     cache=p[0], **ln)
            self.cel(ws, r, 10, 11, formula=f'XLOOKUP({P},tbParametros[Parâmetro],tbParametros[Unidade],"")', cache=p[2],
                     font_color=TEXTO_SUAVE, **ln)
            self.cel(ws, r, 12, 15, formula=f"SUM({m})", cache=e["n"], align="right", **ln)
            self.cel(ws, r, 16, 19, formula=f'IF(SUM({m})=0,"–",AVERAGE({v}))', cache=e["media"] if e["n"] else "–",
                     align="right", num_format="#,##0.00#", **ln)
            self.cel(ws, r, 20, 24, formula=f'IF(SUM({m})<2,"–",STDEV.S({v}))', cache=e["dp"] if e["dp"] is not None else "–",
                     align="right", num_format="#,##0.00#", **ln)
            self.cel(ws, r, 25, 28, formula=f'IF(SUM({m})=0,"–",MIN({v}))', cache=e["min"] if e["n"] else "–",
                     align="right", num_format="#,##0.0##", **ln)
            self.cel(ws, r, 29, 32, formula=f'IF(SUM({m})=0,"–",MAX({v}))', cache=e["max"] if e["n"] else "–",
                     align="right", num_format="#,##0.0##", **ln)
            fm = f'SUM({m}*(fEmbarque[Status]="Fora"))'
            am = f'SUM({m}*((fEmbarque[Status]="Dentro")+(fEmbarque[Status]="Fora")))'
            self.cel(ws, r, 33, 38, formula=f'{fm}&IF({am}=0,""," ("&FIXED({fm}/{am}*100,1)&"%)")',
                     cache=f"{e['fora']}" + (f" ({fmt_num(e['pct_fora'] * 100, 1)}%)" if e["pct_fora"] is not None else ""),
                     align="right", **ln)
            mf = f'{m}*(fEmbarque[Status]="Fora")'
            self.cel(ws, r, 39, 47, formula=f'IF(SUM({mf})=0,"",LET(v_a,FILTER(fEmbarque[Afastamento],{mf}=1),'
                                            f'INDEX(v_a,XMATCH(MAX(ABS(v_a)),ABS(v_a)))))',
                     cache=e["maior_afast"] if e["fora"] else "", align="right", num_format="+#,##0.0##;-#,##0.0##",
                     font_color=LARANJA, bold=True, **{k_: v_ for k_, v_ in ln.items()})
            ws.conditional_format(r, 33, r, 33, {"type": "formula", "criteria": f'=LEFT($AH{r + 1},1)<>"0"',
                                                 "format": self.S(font_color=LARANJA, bold=True)})
            for c in range(2, 48):
                pass
        ws.conditional_format(28, 2, 37, 47, {"type": "formula", "criteria": "=$C29=fParametro",
                                              "format": self.S(bg_color=FUNDO, bold=True)})
        self.impressao(ws)
        self.proteger(ws)

    def grafico_serie(self, ws, alt):
        n = len([s for s in self.R["serie"] if s["Valor"] is not None][-30:])
        fonte = {"name": FONTE, "size": 8, "color": TEXTO_SUAVE}
        rng = lambda c: f"=Calc!${c}$2:${c}${1 + max(n, 1)}"
        ch = self.wb.add_chart({"type": "line", "name": "grfSerie"})
        ch.add_series({"name": "Resultado", "categories": rng("Q"), "values": rng("R"),
                       "line": {"color": AZUL_CINZA, "width": 2},
                       "marker": {"type": "circle", "size": 5, "fill": {"color": AZUL}, "border": {"color": BRANCO}}})
        ch.add_series({"name": "LIE", "categories": rng("Q"), "values": rng("S"),
                       "line": {"color": AZUL, "width": 1.5, "dash_type": "dash"}})
        ch.add_series({"name": "LSE", "categories": rng("Q"), "values": rng("T"),
                       "line": {"color": AZUL, "width": 1.5, "dash_type": "dash"}})
        ch.add_series({"name": "Fora", "categories": rng("Q"), "values": rng("U"), "line": {"none": True},
                       "marker": {"type": "circle", "size": 8, "fill": {"color": LARANJA}, "border": {"color": BRANCO}}})
        ch.show_na_as_empty_cell()
        ch.set_x_axis({"num_font": {**fonte, "rotation": -45}, "line": {"color": CINZA}})
        ch.set_y_axis({"num_font": fonte, "num_format": "#,##0.0#", "major_gridlines": {"visible": True,
                       "line": {"color": LINHA}}, "line": {"none": True}})
        ch.set_legend({"none": True})
        ch.set_chartarea({"border": {"none": True}, "fill": {"color": BRANCO}})
        ch.set_size({"width": 29 * 28 - 10, "height": self.px_linhas(alt, 13, 24) - 6})
        ws.insert_chart(13, 1, ch, {"x_offset": 6, "y_offset": 2, "object_position": 3})

    def grafico_hist(self, ws, alt):
        fonte = {"name": FONTE, "size": 8, "color": TEXTO_SUAVE}
        ch = self.wb.add_chart({"type": "scatter", "name": "grfHist"})
        ch.add_series({"name": "Frequência", "categories": "=Calc!$AB$2:$AB$11", "values": "=Calc!$AC$2:$AC$11",
                       "marker": {"type": "none"},
                       "y_error_bars": {"type": "percentage", "value": 100, "direction": "minus", "end_style": 0,
                                        "line": {"color": AZUL_CINZA, "width": 16}}})
        ch.add_series({"name": "LIE", "categories": "=Calc!$AE$2:$AE$3", "values": "=Calc!$AF$2:$AF$3",
                       "marker": {"type": "none"}, "line": {"color": AZUL, "width": 1.75, "dash_type": "dash"}})
        ch.add_series({"name": "LSE", "categories": "=Calc!$AG$2:$AG$3", "values": "=Calc!$AH$2:$AH$3",
                       "marker": {"type": "none"}, "line": {"color": AZUL, "width": 1.75, "dash_type": "dash"}})
        ch.set_x_axis({"num_font": fonte, "num_format": "#,##0.0#", "line": {"color": CINZA},
                       "major_gridlines": {"visible": False}})
        ch.set_y_axis({"num_font": fonte, "min": 0, "major_gridlines": {"visible": True, "line": {"color": LINHA}},
                       "line": {"none": True}})
        ch.set_legend({"none": True})
        ch.set_chartarea({"border": {"none": True}, "fill": {"color": BRANCO}})
        ch.set_size({"width": 18 * 28 - 10, "height": self.px_linhas(alt, 13, 24) - 6})
        ws.insert_chart(13, 31, ch, {"x_offset": 6, "y_offset": 2, "object_position": 3})

    # ------------------------------------------------------------------ 5. Qualidade dos dados
    def tela_qualidade(self):
        ws = self.ws["Qualidade dos dados"]
        n_full = 300
        alt = {0: 26, 1: 18, 2: 6, 3: 24, 4: 8, 5: 8, 6: 15, 7: 30, 8: 15, 9: 6, 10: 10, 11: 34, 12: 10, 13: 22, 14: 18,
               27: 16, 28: 10, 29: 22, 30: 18, 41: 10, 42: 22, 43: 16, 44: 18}
        for r in range(15, 27):
            alt[r] = 24
        for r in range(31, 41):
            alt[r] = 17
        for r in range(45, 45 + n_full):
            alt[r] = 15
        self.ult_linha = 28
        self.grade(ws, alt, 45 + n_full + 2)
        self.cabecalho(ws, "Qualidade dos dados", alt)
        self.caixa(ws, 4, 0, 4, 60, cor=FUNDO)
        L = self.log
        cont = {k: sum(r["Status"] == k for r in L) for k in ("OK", "OK com aviso", "Erro", "Ignorado", "Duplicado")}
        cards = [
            ("ARQUIVOS NA PASTA", '=COUNTIFS(tbLog[Arquivo],"?*")', len(L),
             '"última leitura "&IF(cfgUltimaAtualizacao="","–",' + dtxt("cfgUltimaAtualizacao") + ')', "última leitura –",
             AZUL, AZUL),
            ("LIDOS SEM PROBLEMA", '=COUNTIFS(tbLog[Situação],"OK")', cont["OK"],
             'IF(COUNTIFS(tbLog[Arquivo],"?*")=0,"",FIXED(COUNTIFS(tbLog[Situação],"OK")/COUNTIFS(tbLog[Arquivo],"?*")*100,0)&"% dos arquivos")',
             f"{round(cont['OK'] / len(L) * 100)}% dos arquivos", AZUL, AZUL),
            ("LIDOS COM AVISO", '=COUNTIFS(tbLog[Situação],"OK com aviso")', cont["OK com aviso"],
             '"entram no painel; conferir"', "entram no painel; conferir", AMARELO_TXT, AMARELO),
            ("COM ERRO", '=COUNTIFS(tbLog[Situação],"Erro")', cont["Erro"], '"fora do painel até corrigir"',
             "fora do painel até corrigir", LARANJA, LARANJA),
            ("DUPLICADOS", '=COUNTIFS(tbLog[Situação],"Duplicado")', cont["Duplicado"], '"contados uma vez"',
             "contados uma vez", TEXTO_SUAVE, CINZA),
            ("IGNORADOS", '=COUNTIFS(tbLog[Situação],"Ignorado")', cont["Ignorado"], '"não são planilhas .xlsx"',
             "não são planilhas .xlsx", TEXTO_SUAVE, CINZA),
        ]
        for (c0, c1), (t, form, val, sub, subc, cor, borda) in zip(self.cartoes(6), cards):
            self.kpi(ws, 6, c0, c1, t, form[1:], val, "#,##0", sub, subc, cor=cor, borda=borda)
        self.cel(ws, 11, 1, 48, "ⓘ  Corrigiu uma planilha? Salve-a na pasta do SharePoint e clique em Atualizar dados. "
                                "Todos os arquivos são lidos de novo; o arquivo corrigido sai desta lista e entra nos "
                                "indicadores.", bg_color=AZUL_CLARO_BG, font_color=AZUL, font_size=10, indent=1,
                 text_wrap=True)
        # arquivos que precisam de atenção
        self.caixa(ws, 13, 1, 27, 48)
        self.titulo_painel(ws, 13, 1, 48, "Arquivos que precisam de atenção")
        cab = dict(bold=True, font_size=8, font_color=TEXTO_SUAVE, bottom=2, bottom_color=AZUL)
        cols = [("ARQUIVO", 2, 14), ("SITUAÇÃO", 15, 18), ("O QUE O PAINEL ENCONTROU", 19, 33), ("O QUE FAZER", 34, 47)]
        for t, a, b in cols:
            self.cel(ws, 14, a, b, t, **cab)
        acao_py = lambda m: next((a for k, a in self.acoes if k.lower() in (m or "").lower()), "Conferir a planilha de origem.")
        for k in range(12):
            r = 15 + k
            a = self.atencao[k] if k < len(self.atencao) else None
            cond = f'IF({k + 1}>Calc!$DX$2,"",'
            ln = dict(bottom=1, bottom_color=LINHA, font_size=9, text_wrap=True)
            self.cel(ws, r, 2, 14, formula=cond + f'INDEX(Calc!$DY$2#,{k + 1},1))', cache=a["Arquivo"] if a else "",
                     bold=True, **ln)
            self.cel(ws, r, 15, 18, formula=cond + f'INDEX(Calc!$DY$2#,{k + 1},2))', cache=a["Status"] if a else "",
                     align="center", bold=True, font_size=8.5, bottom=1, bottom_color=LINHA)
            self.cel(ws, r, 19, 33, formula=cond + f'INDEX(Calc!$DY$2#,{k + 1},3))', cache=(a["Motivo"] or "") if a else "",
                     font_color=TEXTO_SUAVE, **ln)
            self.cel(ws, r, 34, 47, formula=cond + f'LET(v_m,INDEX(Calc!$DY$2#,{k + 1},3),v_i,XMATCH(TRUE,'
                                                   f'ISNUMBER(SEARCH(Calc!$EC$2:$EC$16,v_m))),IF(ISNA(v_i),'
                                                   f'"Conferir a planilha de origem.",INDEX(Calc!$ED$2:$ED$16,v_i))))',
                     cache=acao_py(a["Motivo"]) if a else "", **ln)
        for txt, bg, fg in [("Erro", LARANJA_BG, LARANJA_TXT), ("OK com aviso", AMARELO_BG, AMARELO_TXT),
                            ("Duplicado", AMARELO_BG, AMARELO_TXT), ("Ignorado", FUNDO, TEXTO_SUAVE)]:
            ws.conditional_format(15, 15, 26, 15, {"type": "cell", "criteria": "==", "value": f'"{txt}"',
                                                   "format": self.S(bg_color=bg, font_color=fg, bold=True)})
        self.sub_painel(ws, 27, 1, 48, "", formula='"Mostrando "&MIN(12,Calc!$DX$2)&" de "&Calc!$DX$2&" arquivos com atenção. '
                                                   'Role a tela para ver os embarques pendentes e a lista completa de arquivos."',
                        cache=f"Mostrando {min(12, len(self.atencao))} de {len(self.atencao)} arquivos com atenção. Role a "
                              f"tela para ver os embarques pendentes e a lista completa de arquivos.")
        # pendências
        self.caixa(ws, 29, 1, 41, 48)
        self.titulo_painel(ws, 29, 1, 48, "Embarques pendentes (fora do cálculo de conformidade)")
        for t, a, b in [("EMBARQUE", 2, 14), ("PRODUTO", 15, 18), ("SITUAÇÃO", 19, 23), ("PARÂMETROS SEM RESULTADO", 24, 47)]:
            self.cel(ws, 30, a, b, t, **cab)
        for k in range(10):
            r = 31 + k
            p = self.pend[k] if k < len(self.pend) else None
            cond = f'IF({k + 1}>Calc!$EF$2,"",'
            ln = dict(bottom=1, bottom_color=LINHA, font_size=9)
            self.cel(ws, r, 2, 14, formula=cond + f'INDEX(Calc!$EG$2#,{k + 1},1))', cache=p[0] if p else "", bold=True, **ln)
            self.cel(ws, r, 15, 18, formula=cond + f'INDEX(Calc!$EG$2#,{k + 1},2))', cache=p[1] if p else "",
                     font_color=TEXTO_SUAVE, **ln)
            self.cel(ws, r, 19, 23, formula=cond + f'INDEX(Calc!$EG$2#,{k + 1},3))', cache=p[2] if p else "", **ln)
            self.cel(ws, r, 24, 47, formula=cond + f'IF(INDEX(Calc!$EG$2#,{k + 1},3)="Em andamento","Todos (embarque em '
                                                   f'andamento)",TEXTJOIN(", ",TRUE,FILTER(fEmbarque[Parâmetro],(fEmbarque['
                                                   f'IdEmbarque]=INDEX(Calc!$EG$2#,{k + 1},4))*(fEmbarque[Status]="Sem '
                                                   f'resultado"),""))))', cache=p[4] if p else "", font_color=TEXTO_SUAVE, **ln)
        # lista completa
        self.caixa(ws, 42, 1, 45 + n_full, 48)
        self.titulo_painel(ws, 42, 1, 30, "Todos os arquivos lidos")
        carregados = cont["OK"] + cont["OK com aviso"]
        soma = sum(r["Parametros"] or 0 for r in L if r["Status"] in ("OK", "OK com aviso"))
        ok = carregados == len(self.dEmb) and soma == len(self.fEmb)
        self.cel(ws, 42, 31, 47, formula='IF(AND(COUNTIFS(tbLog[Situação],"OK")+COUNTIFS(tbLog[Situação],"OK com aviso")='
                                         'COUNTIFS(dEmbarque[IdEmbarque],"?*"),SUMIFS(tbLog[Parâmetros lidos],tbLog[Situação],'
                                         '"OK")+SUMIFS(tbLog[Parâmetros lidos],tbLog[Situação],"OK com aviso")=COUNTIFS('
                                         'fEmbarque[IdEmbarque],"?*")),"✓ Conferência: contagens de arquivos, embarques e '
                                         'resultados conferem","ATENÇÃO: contagens não conferem")',
                 cache="✓ Conferência: contagens de arquivos, embarques e resultados conferem" if ok
                 else "ATENÇÃO: contagens não conferem", font_color=AZUL, font_size=8.5, align="right", valign="bottom")
        for t, a, b in [("ARQUIVO", 2, 16), ("PASTA", 17, 20), ("MODIFICADO", 21, 24), ("SITUAÇÃO", 25, 28),
                        ("NAVIO", 29, 34), ("PRODUTO", 35, 38), ("DATA", 39, 42), ("PARÂMETROS", 43, 47)]:
            self.cel(ws, 43, a, b, t, **cab)
        Ls = sorted(L, key=lambda x: x["Arquivo"])
        campos = [("Arquivo", 2, 16, None), ("Pasta", 17, 20, None), ("Modificado", 21, 24, "dd/mm/yyyy hh:mm"),
                  ("Situação", 25, 28, None), ("Navio", 29, 34, None), ("Produto", 35, 38, None),
                  ("Data", 39, 42, "dd/mm/yyyy"), ("Parâmetros lidos", 43, 47, "0")]
        chave = {"Arquivo": "Arquivo", "Pasta": "Pasta", "Modificado": "Modificado", "Situação": "Status",
                 "Navio": "Navio", "Produto": "Produto", "Data": "Data", "Parâmetros lidos": "Parametros"}
        for k in range(n_full):
            r = 44 + k
            x = Ls[k] if k < len(Ls) else None
            for campo, a, b, nf in campos:
                v = ""
                if x:
                    v = x[chave[campo]]
                    v = "" if v is None else (self._dt(v) if campo == "Data" else v)
                self.cel(ws, r, a, b, formula=f'IF({k + 1}>ROWS(tbLog[Arquivo]),"",IF(INDEX(tbLog[{campo}],{k + 1})="","",'
                                              f'INDEX(tbLog[{campo}],{k + 1})))',
                         cache=v, font_size=8.5, num_format=nf or "General", bottom=1, bottom_color=LINHA,
                         font_color=TEXTO if campo == "Arquivo" else TEXTO_SUAVE)
        self.sub_painel(ws, 44 + n_full, 1, 48, f"Mostra até {n_full} arquivos. No modo administrador, a lista completa "
                                                "está na aba técnica Dados (tabela tbLog).")
        self.ult_linha_print = 44 + n_full
        self.impressao(ws)
        ws.fit_to_pages(1, 0)
        ws.print_area(0, 0, 44 + n_full, 49)
        self.proteger(ws)

    # ------------------------------------------------------------------ 6. Configurações
    def tela_config(self):
        ws = self.ws["Configurações"]
        alt = {0: 26, 1: 18, 2: 6, 3: 24, 4: 8, 5: 8, 6: 22, 12: 10, 13: 22, 19: 10, 20: 22, 21: 18}
        for r in list(range(7, 12)) + list(range(14, 19)):
            alt[r] = 22
        for r in range(22, 32):
            alt[r] = 17
        self.ult_linha = 33
        guia = self.guia()
        self.grade(ws, alt, 36 + len(guia) + 4)
        self.cabecalho(ws, "Configurações", alt)
        self.caixa(ws, 4, 0, 4, 60, cor=FUNDO)
        # origem
        self.caixa(ws, 6, 1, 11, 27)
        self.titulo_painel(ws, 6, 1, 27, "Origem dos dados")
        inp = dict(border=1, border_color=AZUL_CINZA, font_color=AZUL_TITULO, font_size=9, indent=1)
        campos = [("Origem", "cfgOrigem", "SharePoint" if self.site else "Pasta local", ["SharePoint", "Pasta local"]),
                  ("Endereço do site", "cfgSite", self.site or "", None),
                  ("Biblioteca e pasta", "cfgPasta", self.pasta or "", None),
                  ("Pasta local (testes)", "cfgPastaLocal", "", None),
                  ("Ler também as subpastas", "cfgSubpastas", "Não", ["Não", "Sim"])]
        for i, (rot, nome, val, lista) in enumerate(campos):
            r = 7 + i
            self.cel(ws, r, 2, 9, rot, font_color=TEXTO_SUAVE, font_size=9)
            self.cel(ws, r, 10, 26, val, **inp)
            self.wb.define_name(nome, f"='Configurações'!{xl_rowcol_to_cell(r, 10, True, True)}")
            if lista:
                ws.data_validation(r, 10, r, 10, {"validate": "list", "source": lista})
        # metas e responsáveis
        self.caixa(ws, 13, 1, 18, 27)
        self.titulo_painel(ws, 13, 1, 27, "Metas e responsáveis")
        itens = [("Meta de conformidade (%)", "cfgMeta", None, "0.0%"),
                 ("Responsável (titular)", None, "PENDENTE", None), ("Substituto", None, "PENDENTE", None),
                 ("Parâmetro da média ponderada", "cfgParamUmidade", ref.PARAM_UMIDADE, None),
                 ("Última atualização dos dados", "cfgUltimaAtualizacao", None, "dd/mm/yyyy hh:mm")]
        for i, (rot, nome, val, nf) in enumerate(itens):
            r = 14 + i
            self.cel(ws, r, 2, 9, rot, font_color=TEXTO_SUAVE, font_size=9)
            estilo = dict(inp)
            if nf:
                estilo["num_format"] = nf
            if nome == "cfgUltimaAtualizacao":
                estilo.update(bg_color=FUNDO, border_color=CINZA)
            self.cel(ws, r, 10, 26, val, **estilo)
            if nome:
                self.wb.define_name(nome, f"='Configurações'!{xl_rowcol_to_cell(r, 10, True, True)}")
        self.cel(ws, 14, 27, 27, formula='IF(cfgMeta="","!","")', cache="!", font_color=LARANJA, bold=True,
                 align="center")
        # parâmetros (visão da tabela tbParametros)
        self.caixa(ws, 20, 1, 32, 27)
        self.titulo_painel(ws, 20, 1, 27, "Parâmetros e arredondamento")
        cab = dict(bold=True, font_size=8, font_color=TEXTO_SUAVE, bottom=2, bottom_color=AZUL)
        for t, a, b in [("PARÂMETRO", 2, 9), ("RÓTULOS NA ABA FAROL", 10, 19), ("UNIDADE", 20, 22), ("CASAS", 23, 26)]:
            self.cel(ws, 21, a, b, t, **cab)
        for k, p in enumerate(self.params):
            r = 22 + k
            ln = dict(bottom=1, bottom_color=LINHA, font_size=9)
            idx = lambda col: f'IFERROR(INDEX(SORTBY(tbParametros[{col}],tbParametros[Ordem]),{k + 1}),"")'
            self.cel(ws, r, 2, 9, formula=idx("Parâmetro"), cache=p[0], bold=True, **ln)
            self.cel(ws, r, 10, 19, formula=idx("Rótulos na planilha"), cache="; ".join(p[1]), font_color=TEXTO_SUAVE, **ln)
            self.cel(ws, r, 20, 22, formula=idx("Unidade"), cache=p[2], font_color=TEXTO_SUAVE, **ln)
            self.cel(ws, r, 23, 26, formula=idx("Casas decimais"), cache=p[3], align="right", **ln)
        self.sub_painel(ws, 32, 1, 27, "Para alterar parâmetros, rótulos ou casas decimais: modo administrador > aba "
                                       "Tabelas (tabela tbParametros).")
        # proteção
        self.caixa(ws, 6, 29, 32, 48)
        self.titulo_painel(ws, 6, 29, 48, "Como o arquivo fica protegido (“modo sistema”)")
        prot = [
            ("Navegação só por botões", "Barra de abas, cabeçalhos, linhas de grade e barra de fórmulas ficam ocultos."),
            ("Abas técnicas “muito ocultas”", "Dados, cálculos, carga do Power Query e código M não aparecem em Reexibir."),
            ("Estrutura da pasta protegida", "Ninguém insere, exclui, renomeia ou reexibe abas."),
            ("Telas protegidas", "Só os filtros aceitam digitação; o resto é somente leitura."),
            ("Atualização protegida", "Atualizar dados desprotege, atualiza e protege de novo, sem pedir senha."),
            ("Modo administrador com senha", "Libera Configurações, abas técnicas, Power Query e VBA; ao sair, tudo trava."),
            ("Projeto VBA bloqueado", "Proteja o código com senha em Ferramentas > Propriedades do VBAProject."),
            ("Abre sempre na Visão geral", "Com os filtros limpos e a tela ajustada à janela."),
        ]
        rr = 8
        for t, dsc in prot:
            self.cel(ws, rr, 30, 31, "✓", font_color=AZUL, bold=True, font_size=11, align="center")
            self.cel(ws, rr, 32, 47, t, bold=True, font_color=AZUL_TITULO, font_size=9.5)
            self.cel(ws, rr + 1, 32, 47, dsc, font_color=TEXTO_SUAVE, font_size=8.5, valign="top")
            rr += 2
        self.cel(ws, 26, 30, 47, "A proteção do Excel evita alterações acidentais, mas não é segurança forte: quem tiver "
                                 "o arquivo e conhecimento técnico consegue removê-la. A senha do administrador fica com "
                                 "o responsável pela manutenção.", r1=29, bg_color=AMARELO_BG, font_color="#4A3A00",
                 font_size=8.5, text_wrap=True, indent=1, valign="vcenter")
        # guia de uso (abaixo)
        r = 35
        self.cel(ws, r, 1, 48, "Como usar o painel", bold=True, font_size=12, font_color=AZUL_TITULO, bg_color=FUNDO)
        for tipo, txt in guia:
            r += 1
            if tipo == "h":
                ws.set_row(r, 20, self.S(bg_color=FUNDO))
                self.cel(ws, r, 1, 48, txt, bold=True, font_size=10, font_color=AZUL_TITULO, bg_color=FUNDO, valign="bottom")
            else:
                ws.set_row(r, 30 if len(txt) > 170 else 16, self.S(bg_color=FUNDO))
                self.cel(ws, r, 1, 48, "• " + txt, font_size=9, bg_color=FUNDO, text_wrap=True, valign="top")
        self.impressao(ws)
        ws.fit_to_pages(1, 0)
        ws.print_area(0, 0, r, 49)
        self.proteger(ws)

    def guia(self):
        return [
            ("h", "Primeira utilização"),
            ("t", "Abra o arquivo e clique em Habilitar Conteúdo. Se o Windows bloquear as macros, clique com o botão "
                  "direito no arquivo > Propriedades > Desbloquear."),
            ("t", "Uma vez por computador: Dados > Obter Dados > Opções de Consulta > Pasta de Trabalho Atual > Privacidade > "
                  "Ignorar os níveis de privacidade (no modo administrador). Evita o erro Formula.Firewall."),
            ("t", "No primeiro Atualizar dados o Excel pede credenciais: escolha Conta organizacional."),
            ("h", "Atualizar e navegar"),
            ("t", "Atualizar dados lê todos os arquivos da pasta (uma única leitura) e recalcula todas as telas. Faça isso a "
                  "cada novo embarque e antes das reuniões de resultado."),
            ("t", "Filtros de período, produto, cliente e navio valem para todas as telas; Limpar filtros volta ao padrão."),
            ("t", "Ficha do embarque: escolha um embarque na lista para ver todos os parâmetros contra os limites."),
            ("t", "Parâmetros: escolha o parâmetro e, para ver a faixa correta dos limites, o produto."),
            ("h", "Regras de cálculo"),
            ("t", "Valor comparado = valor do Farol arredondado com as casas decimais da tabela de parâmetros (0,5 sobe). "
                  "Dentro: LIE ≤ valor ≤ LSE (igual ao limite é Dentro); limite unilateral compara só o limite existente."),
            ("t", "Embarque Conforme: todos os parâmetros com especificação Dentro. Não conforme: ao menos um Fora. "
                  "Em andamento (sem resultados) e Pendente (resultado faltando) ficam fora do cálculo."),
            ("t", "Conformidade dos embarques = conformes ÷ avaliados. Conformidade por massa = toneladas conformes ÷ "
                  "toneladas avaliadas. Resultados de parâmetro fora = resultados (embarque × parâmetro) fora do limite."),
            ("t", "Umidade média ponderada = Σ(massa × umidade) ÷ Σ(massa); embarques sem massa ficam fora."),
            ("t", "Duplicado: mesmo navio + produto + data em mais de um arquivo; conta uma vez (o modificado mais recente)."),
            ("h", "Manutenção"),
            ("t", "Modo administrador (botão no topo desta tela, senha com o responsável): libera abas técnicas, tabela de "
                  "parâmetros (aba Tabelas) e as consultas do Power Query. Clique de novo para voltar ao modo sistema."),
            ("t", "Se o modelo da planilha de embarque mudar, ajuste somente a consulta fxExtrairEmbarque e registre a "
                  "mudança na tabela de histórico (aba Tabelas)."),
        ]

    # ------------------------------------------------------------------ pós-processamento
    def pos_v3(self):
        with zipfile.ZipFile(self.saida) as z:
            arquivos = {n: z.read(n) for n in z.namelist()}
        for n in list(arquivos):
            if n.startswith("xl/drawings/drawing"):
                x = arquivos[n].decode()

                def troca(m):
                    bloco = m.group(0)
                    mac = re.search(r'descr="macro:(\w+)"', bloco)
                    if mac:
                        bloco = bloco.replace('<xdr:sp macro=""', f'<xdr:sp macro="[0]!{mac.group(1)}"', 1)
                        bloco = re.sub(r' descr="macro:\w+"', "", bloco)
                    if mac or 'descr="nav"' in bloco:
                        bloco = bloco.replace(' descr="nav"', "")
                        bloco = bloco.replace("<xdr:clientData/>", '<xdr:clientData fPrintsWithSheet="0"/>')
                    return bloco
                x = re.sub(r"<xdr:twoCellAnchor[^>]*>.*?</xdr:twoCellAnchor>", troca, x, flags=re.S)
                arquivos[n] = x.encode()
        wbx = arquivos["xl/workbook.xml"].decode()
        if not self.previa:
            wbx = wbx.replace("<workbookView ", '<workbookView showSheetTabs="0" ', 1)
        arquivos["xl/workbook.xml"] = wbx.encode()
        with zipfile.ZipFile(self.saida, "w", zipfile.ZIP_DEFLATED) as z:
            for n, b in arquivos.items():
                z.writestr(n, b)


def codigo_vba(nome):
    """Código VBA com a senha definida na geração (o repositório guarda só o marcador)."""
    return open(os.path.join(RAIZ, "vba", nome), encoding="utf-8").read().replace("{{SENHA}}", SENHA)


def exportar_vba_v3(pasta):
    """modPainel.bas para importar e o código de EstaPastaDeTrabalho para colar (ANSI, CRLF)."""
    os.makedirs(pasta, exist_ok=True)
    for nome, destino in [("modPainel.bas", "modPainel.bas"), ("ThisWorkbook.cls", "Colar_em_EstaPastaDeTrabalho.txt")]:
        texto = codigo_vba(nome).replace("\r\n", "\n").replace("\n", "\r\n")
        with open(os.path.join(pasta, destino), "wb") as f:
            f.write(texto.encode("cp1252"))


def main():
    global SENHA
    ap = argparse.ArgumentParser()
    ap.add_argument("--saida", required=True)
    ap.add_argument("--site")
    ap.add_argument("--pasta")
    ap.add_argument("--previa")
    ap.add_argument("--vba-dir")
    ap.add_argument("--senha", default=SENHA, help="senha do modo administrador e da proteção das telas")
    ap.add_argument("--pasta-teste", default=os.path.join(RAIZ, "testes", "pasta_teste"))
    a = ap.parse_args()
    SENHA = a.senha
    Sistema(a.saida, a.site, a.pasta).construir(a.pasta_teste)
    print("gerado:", a.saida)
    if a.vba_dir:
        exportar_vba_v3(a.vba_dir)
        print("VBA para importar:", a.vba_dir)
    if a.previa:
        Sistema(a.previa, a.site, a.pasta, previa=True).construir(a.pasta_teste)
        print("prévia:", a.previa)


if __name__ == "__main__":
    main()
