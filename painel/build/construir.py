"""Constrói o Painel_Qualidade_Embarques.xlsm.

Uso:
  python construir.py --saida <arquivo.xlsm> [--site URL --pasta CAMINHO] [--previa <arquivo.xlsx>]

- As tabelas de dados saem preenchidas com os embarques FICTÍCIOS da pasta de teste
  (substituídos pelos dados reais no primeiro "Atualizar dados").
- Toda célula com fórmula recebe também um valor calculado pela implementação de
  referência (referencia.py); o Excel recalcula tudo ao abrir.
- --previa gera uma cópia sem VBA/Power Query e com gráficos em intervalos fixos,
  usada apenas para conferir o layout no LibreOffice.
"""
import argparse
import datetime as dt
import os
import re
import shutil
import tempfile
import zipfile

import xlsxwriter
from xlsxwriter.utility import xl_rowcol_to_cell, xl_col_to_name, xl_cell_to_rowcol

import referencia as ref
from vba_bin import build_vba_project

AQUI = os.path.dirname(os.path.abspath(__file__))
ABAS = {"Painel": "shPainel", "Estatísticas": "shEstatisticas", "Log": "shLog", "Instruções": "shInstrucoes",
        "Config": "shConfig", "Dados": "shDados", "DadosEmb": "shDadosEmb", "Calc": "shCalc", "M": "shM",
        "Carga": "shCarga"}
# Módulo de aba sem código: o VBA não carrega módulos de documento só com atributos quando o
# arquivo não traz o cache compilado ("Ocorreu um erro ao carregar ..."). Por isso todos têm Option Explicit.
CODIGO_ABA = "Option Explicit\n"
CODIGO_PAINEL = (
    "' Quando um filtro do Painel muda (datas, produto ou parâmetro), ajusta o tamanho das séries dos gráficos.\n"
    "' (Worksheet_Change só dispara por ação do usuário, nunca durante a abertura do arquivo.)\n"
    "Option Explicit\n\nPrivate Sub Worksheet_Change(ByVal Target As Range)\n"
    "    If Not Intersect(Target, Me.Range(\"I5:Z5\")) Is Nothing Then AjustarGraficos\nEnd Sub\n")
RAIZ = os.path.dirname(AQUI)

# ------------------------------------------------------------------ paleta (kit visual Samarco)
AZUL = "#00335A"
AZUL_MEDIO = "#004070"
AZUL_TITULO = "#003B6C"
AZUL_CINZA = "#61889B"
CINZA = "#B5BEC4"
BRANCO = "#FFFFFF"
LARANJA = "#F37021"
AMARELO = "#FFC000"
FUNDO = "#F3F5F7"
BORDA = "#DDE3E8"
TEXTO = "#1D2B36"
TEXTO_SUAVE = "#4A5A66"
FONTE = "Segoe UI"

# ------------------------------------------------------------------ fórmulas
_FX = ["LET", "SEQUENCE", "XLOOKUP", "XMATCH", "SORTBY", "UNIQUE", "HSTACK", "VSTACK", "TAKE", "DROP",
       "CHOOSECOLS", "STDEV.S", "TEXTJOIN", "IFNA", "BYROW", "LAMBDA"]
_XLWS = ["FILTER", "SORT"]


def fx(f):
    """Acrescenta os prefixos de arquivo das funções novas (_xlfn, _xlws, _xlpm)."""
    for n in _XLWS:
        f = re.sub(r"(?<![\w.])" + re.escape(n) + r"\(", "_xlfn._xlws." + n + "(", f)
    for n in _FX:
        f = re.sub(r"(?<![\w.])" + re.escape(n) + r"\(", "_xlfn." + n + "(", f)
    f = re.sub(r"(?<![\w.\[])(v_\w+)", r"_xlpm.\1", f)
    # Referência de despejo A1# é gravada no arquivo como _xlfn.ANCHORARRAY(A1)
    f = re.sub(r"((?:[A-Za-z_][\w.]*!)?\$?[A-Z]{1,3}\$?\d+)#", r"_xlfn.ANCHORARRAY(\1)", f)
    return f


def dtxt(e):
    """Expressão Excel que formata a data e como dd/mm/aaaa sem depender do idioma (sem TEXTO)."""
    return f'RIGHT("0"&DAY({e}),2)&"/"&RIGHT("0"&MONTH({e}),2)&"/"&YEAR({e})'


def serial(v):
    """Valor de referência para célula com fórmula: datas viram número de série do Excel."""
    if isinstance(v, (dt.datetime, dt.date)):
        d = v if isinstance(v, dt.datetime) else dt.datetime(v.year, v.month, v.day)
        return (d - dt.datetime(1899, 12, 30)).total_seconds() / 86400
    return v


def fmt_data(d):
    return d.strftime("%d/%m/%Y")


def fmt_num(x, casas):
    s = f"{x:,.{casas}f}"
    return s.replace(",", "X").replace(".", ",").replace("X", ".")


# ------------------------------------------------------------------ construtor
class Painel:
    def __init__(self, saida, site=None, pasta=None, previa=False):
        self.saida = saida
        self.previa = previa
        self.site = site
        self.pasta = pasta
        self.wb = xlsxwriter.Workbook(saida, {"strings_to_numbers": False})
        self.wb.set_size(1920, 1040)
        self.f = {}
        self._formatos()

    # ---------------------------------------------------------- formatos
    def F(self, nome, **kw):
        base = {"font_name": FONTE, "font_size": 9, "font_color": TEXTO, "valign": "vcenter"}
        base.update(kw)
        self.f[nome] = self.wb.add_format(base)
        return self.f[nome]

    def _formatos(self):
        F = self.F
        F("fundo", bg_color=FUNDO)
        F("barra", bg_color=AZUL)
        F("titulo", bg_color=AZUL, font_color=BRANCO, bold=True, font_size=16)
        F("subtitulo", bg_color=AZUL, font_color="#D7E1E8", font_size=9)
        F("rotulo_filtro", bg_color=FUNDO, font_color=TEXTO_SUAVE, bold=True, align="right", indent=1)
        F("entrada_data", bg_color=BRANCO, border=1, border_color=AZUL_CINZA, num_format="dd/mm/yyyy",
          align="center", locked=False, font_color=AZUL)
        F("entrada", bg_color=BRANCO, border=1, border_color=AZUL_CINZA, align="center", locked=False, font_color=AZUL)
        F("dica", bg_color=FUNDO, font_color=TEXTO_SUAVE, italic=True, font_size=8)
        F("sec", bg_color=AZUL_MEDIO, font_color=BRANCO, bold=True, indent=1)
        F("card_tit", bg_color=BRANCO, font_color=TEXTO_SUAVE, bold=True, font_size=8, indent=1,
          top=2, top_color=AZUL, left=1, left_color=BORDA, right=1, right_color=BORDA)
        F("card_val", bg_color=BRANCO, font_color=AZUL, bold=True, font_size=20, indent=1, num_format="#,##0",
          left=1, left_color=BORDA, right=1, right_color=BORDA)
        F("card_pct", bg_color=BRANCO, font_color=AZUL, bold=True, font_size=20, indent=1, num_format="0.0%",
          left=1, left_color=BORDA, right=1, right_color=BORDA)
        F("card_sub", bg_color=BRANCO, font_color=TEXTO_SUAVE, font_size=8, indent=1,
          left=1, left_color=BORDA, right=1, right_color=BORDA)
        F("card_fim", bg_color=BRANCO, bottom=1, bottom_color=BORDA, left=1, left_color=BORDA, right=1, right_color=BORDA)
        F("painel_branco", bg_color=BRANCO)
        F("resumo", bg_color=BRANCO, font_size=9, indent=1, left=1, left_color=BORDA, right=1, right_color=BORDA)
        F("resumo_fim", bg_color=BRANCO, left=1, left_color=BORDA, right=1, right_color=BORDA, bottom=1, bottom_color=BORDA)
        F("tab_cab", bg_color=AZUL, font_color=BRANCO, bold=True, font_size=8, align="center", text_wrap=True)
        F("tab_txt", bg_color=BRANCO, bottom=1, bottom_color=BORDA, indent=1)
        F("tab_data", bg_color=BRANCO, bottom=1, bottom_color=BORDA, num_format="dd/mm/yyyy", align="center")
        F("tab_num", bg_color=BRANCO, bottom=1, bottom_color=BORDA, num_format="#,##0.0##", align="right")
        F("tab_afast", bg_color=BRANCO, bottom=1, bottom_color=BORDA, num_format="+#,##0.0##;-#,##0.0##;0",
          align="right", font_color=LARANJA, bold=True)
        F("tab_ctr", bg_color=BRANCO, bottom=1, bottom_color=BORDA, align="center")
        F("rodape", bg_color=FUNDO, font_color=TEXTO_SUAVE, font_size=8, italic=True)
        F("legenda", bg_color=BRANCO, font_size=8, indent=1, text_wrap=True, valign="top",
          left=1, left_color=BORDA, right=1, right_color=BORDA)
        F("leg_dentro", bg_color=BRANCO, font_size=8, bold=True, font_color=AZUL, indent=1,
          left=1, left_color=BORDA, right=1, right_color=BORDA)
        F("leg_fora", bg_color=BRANCO, font_size=8, bold=True, font_color=LARANJA, indent=1,
          left=1, left_color=BORDA, right=1, right_color=BORDA)
        # Abas de saída comuns
        F("h1", bold=True, font_size=14, font_color=AZUL_TITULO)
        F("h2", bold=True, font_size=11, font_color=AZUL_TITULO)
        F("txt")
        F("txt_wrap", text_wrap=True, valign="top")
        F("txt_suave", font_color=TEXTO_SUAVE, italic=True)
        F("cab", bg_color=AZUL, font_color=BRANCO, bold=True, text_wrap=True, align="center")
        F("num", num_format="#,##0.0##")
        F("num_dp", num_format="#,##0.0###")
        F("int", num_format="#,##0", align="center")
        F("pct", num_format="0.0%", align="center")
        F("data", num_format="dd/mm/yyyy", align="center")
        F("datahora", num_format="dd/mm/yyyy hh:mm", align="center")
        F("afast", num_format="+#,##0.0##;-#,##0.0##;0", font_color=LARANJA, bold=True)
        F("ok", font_color=AZUL, bold=True)
        F("rotulo", bold=True, font_color=TEXTO_SUAVE)
        F("cfg_in", bg_color=BRANCO, border=1, border_color=AZUL_CINZA, locked=False, font_color=AZUL)
        F("cfg_pct", bg_color=BRANCO, border=1, border_color=AZUL_CINZA, locked=False, font_color=AZUL, num_format="0.0%")
        F("cfg_dh", bg_color="#E9EDF0", border=1, border_color=CINZA, num_format="dd/mm/yyyy hh:mm")
        F("pendente", font_color=LARANJA, bold=True)
        F("cf_fora", font_color=LARANJA, bold=True)
        F("cf_dentro", font_color=AZUL)
        F("cf_alerta", bg_color="#FDE3D3", font_color=TEXTO)
        F("cf_aviso", bg_color="#FFF2CC", font_color=TEXTO)
        F("cf_cinza", font_color="#7B8A95")

    # ---------------------------------------------------------- utilidades de escrita
    def _valor(self, ws, row, col, v, fmt):
        """Prévia: grava só o valor de referência (o LibreOffice não calcula LET/FILTRO)."""
        if v is None or v == "" or v == "#N/A":
            ws.write_blank(row, col, None, fmt)
        elif isinstance(v, (dt.date, dt.datetime)):
            ws.write_number(row, col, serial(v), fmt)
        else:
            ws.write(row, col, v, fmt)

    def wf(self, ws, *a):
        """write_formula com valor de referência; na prévia grava apenas o valor."""
        if isinstance(a[0], str):
            (row, col), resto = xl_cell_to_rowcol(a[0]), a[1:]
        else:
            row, col, resto = a[0], a[1], a[2:]
        form = resto[0]
        fmt = resto[1] if len(resto) > 1 else None
        val = resto[2] if len(resto) > 2 else 0
        if self.previa:
            self._valor(ws, row, col, val, fmt)
        else:
            ws.write_formula(row, col, fx(form), fmt, serial(val))

    def formula(self, ws, cel, f, fmt=None, valor=None):
        """Grava fórmula de matriz dinâmica (sem interseção implícita) com valor de referência."""
        if valor is None:
            valor = ""
        if self.previa:
            row, col = xl_cell_to_rowcol(cel.split(":")[0])
            self._valor(ws, row, col, valor, fmt)
            return
        ws.write_dynamic_array_formula(cel + ":" + cel if ":" not in cel else cel, "=" + fx(f), fmt, serial(valor))

    def spill(self, ws, row, col, f, valores, fmts=None):
        """Fórmula que se espalha (spill) a partir de (row, col); grava os valores de referência."""
        nl = max(len(valores), 1)
        nc = max((len(r) for r in valores), default=1)
        rng = f"{xl_rowcol_to_cell(row, col)}:{xl_rowcol_to_cell(row + nl - 1, col + nc - 1)}"
        primeiro = valores[0][0] if valores and valores[0] else ""
        fmt0 = fmts[0] if fmts else None
        if self.previa:
            self._valor(ws, row, col, primeiro, fmt0)
        else:
            ws.write_dynamic_array_formula(rng, "=" + fx(f), fmt0, "" if primeiro is None else serial(primeiro))
        for i, linha in enumerate(valores):
            for j, v in enumerate(linha):
                if i == 0 and j == 0:
                    continue
                fm = fmts[j] if fmts else None
                self._valor(ws, row + i, col + j, v, fm)

    def nome(self, n, f):
        self.wb.define_name(n, "=" + fx(f))

    # ---------------------------------------------------------- dados de referência
    def carregar_referencia(self, pasta_teste):
        self.log, self.dEmb, self.fEmb = ref.consolidar(pasta_teste)
        self.R = ref.indicadores(self.dEmb, self.fEmb)
        self.params = sorted(ref.PARAMETROS, key=lambda p: p[4])

    # ---------------------------------------------------------- construção
    def construir(self, pasta_teste):
        self.carregar_referencia(pasta_teste)
        self.ws = {}
        for nome in ABAS:
            self.ws[nome] = self.wb.add_worksheet(nome)
        self.aba_config()
        self.aba_dados()
        self.aba_log()
        self.nomes()
        self.aba_calc()
        self.aba_painel()
        self.aba_estatisticas()
        self.aba_instrucoes()
        self.aba_m()
        for nome in ["Dados", "DadosEmb", "Calc", "M", "Carga"]:
            self.ws[nome].hide()
        self.ws["Painel"].activate()
        self.ws["Painel"].set_first_sheet()
        if not self.previa and self.saida.lower().endswith(".xlsm"):
            self.wb.set_vba_name("ThisWorkbook")
            for nome, cod in ABAS.items():
                self.ws[nome].set_vba_name(cod)
            vba = os.path.join(tempfile.mkdtemp(), "vbaProject.bin")
            build_vba_project(
                vba,
                {"modPainel": open(os.path.join(RAIZ, "vba", "modPainel.bas"), encoding="utf-8").read()},
                open(os.path.join(RAIZ, "vba", "ThisWorkbook.cls"), encoding="utf-8").read(),
                {cod: (CODIGO_PAINEL if cod == "shPainel" else CODIGO_ABA) for cod in ABAS.values()},
                os.path.join(AQUI, "cfb_write.js"))
            self.wb.add_vba_project(vba)
        self.wb.close()
        self.pos_processar()

    # ---------------------------------------------------------- Config
    def aba_config(self):
        ws, f = self.ws["Config"], self.f
        ws.hide_gridlines(2)
        ws.set_column("A:A", 2)
        ws.set_column("B:B", 46)
        ws.set_column("C:C", 62)
        ws.set_column("D:D", 18)
        ws.set_column("E:E", 12)
        ws.set_column("F:F", 10)
        ws.set_column("G:G", 40)
        ws.write("B1", "Configuração do painel", f["h1"])
        ws.write("B2", "Células com borda azul são entradas. Trocar a pasta de dados exige alterar somente esta aba.",
                 f["txt_suave"])
        ws.write("B4", "Origem dos dados", f["h2"])
        linhas = [
            ("Origem (SharePoint ou Pasta local)", "cfgOrigem", "SharePoint" if self.site else "Pasta local"),
            ("Endereço do site do SharePoint", "cfgSite", self.site or ""),
            ("Biblioteca e pasta dentro do site (separe com /)", "cfgPasta", self.pasta or ""),
            ("Pasta local (somente para testes; ex.: C:\\Testes\\Embarques)", "cfgPastaLocal", ""),
        ]
        for i, (rot, nome, val) in enumerate(linhas):
            r = 4 + i
            ws.write(r, 1, rot, f["rotulo"])
            ws.write_string(r, 2, val, f["cfg_in"])
            self.wb.define_name(nome, f"=Config!$C${r + 1}")
        ws.data_validation("C5", {"validate": "list", "source": ["SharePoint", "Pasta local"]})
        self.wf(ws, "D6", '=IF(C6="","PENDENTE: informar","")', f["pendente"], "" if self.site else "PENDENTE: informar")
        self.wf(ws, "D7", '=IF(AND(C5="SharePoint",C7=""),"PENDENTE: informar","")', f["pendente"],
                         "" if self.site else "")
        ws.write("B10", "Metas e parâmetros de cálculo", f["h2"])
        ws.write("B11", "Meta de conformidade de embarques (%)", f["rotulo"])
        ws.write_blank("C11", None, f["cfg_pct"])
        self.wb.define_name("cfgMeta", "=Config!$C$11")
        self.wf(ws, "D11", '=IF(C11="","PENDENTE: informar","")', f["pendente"], "PENDENTE: informar")
        ws.write("B12", "Parâmetro usado na média ponderada de umidade", f["rotulo"])
        ws.write_string("C12", ref.PARAM_UMIDADE, f["cfg_in"])
        self.wb.define_name("cfgParamUmidade", "=Config!$C$12")
        ws.write("B13", "Última atualização dos dados (gravada pela macro)", f["rotulo"])
        ws.write_blank("C13", None, f["cfg_dh"])
        self.wb.define_name("cfgUltimaAtualizacao", "=Config!$C$13")
        ws.write("B15", "Sustentação", f["h2"])
        ws.write("B16", "Responsável pela manutenção (titular)", f["rotulo"])
        ws.write("C16", "PENDENTE", f["cfg_in"])
        ws.write("B17", "Substituto (férias e ausências)", f["rotulo"])
        ws.write("C17", "PENDENTE", f["cfg_in"])

        ws.write("B19", "Parâmetros (rótulos da aba Farol, unidade e arredondamento antes da comparação)", f["h2"])
        ws.write("B20", "Vários rótulos para o mesmo parâmetro: separe com ponto e vírgula. Casas decimais vazias = "
                        "compara o valor como registrado.", f["txt_suave"])
        dados = [[p, ";".join(rots), u, c, o] for p, rots, u, c, o in self.params]
        ws.add_table(20, 1, 20 + len(dados), 5, {
            "name": "tbParametros", "style": "Table Style Light 9",
            "columns": [{"header": "Parâmetro"}, {"header": "Rótulos na planilha"}, {"header": "Unidade"},
                        {"header": "Casas decimais"}, {"header": "Ordem"}],
            "data": dados})
        self.wb.define_name("lstParametros", "=tbParametros[Parâmetro]")

        r0 = 22 + len(dados) + 1
        ws.write(r0, 1, "Histórico de mudanças do modelo da planilha de embarque e do painel", f["h2"])
        ws.add_table(r0 + 1, 1, r0 + 2, 3, {
            "name": "tbHistorico", "style": "Table Style Light 9",
            "columns": [{"header": "Data"}, {"header": "O que mudou"}, {"header": "Responsável"}],
            "data": [[dt.datetime(2026, 11, 30), "Versão 1.0: leitura das abas NAVIO e Farol automático "
                      "(modelos antigo e novo); arredondamento por parâmetro.", "PENDENTE"]]})
        ws.write_datetime(r0 + 2, 1, dt.datetime(2026, 11, 30), f["data"])

    # ---------------------------------------------------------- Dados (tabelas do Power Query)
    COLS_FATO = ["IdEmbarque", "Arquivo", "Navio", "Cliente", "Produto", "Data", "Massa", "Parâmetro", "Unidade",
                 "Ordem", "Valor", "Casas decimais", "ValorComparado", "LIE", "LSE", "Status", "LimiteViolado",
                 "Afastamento"]
    COLS_EMB = ["IdEmbarque", "Embarque", "Arquivo", "Navio", "Cliente", "Produto", "Data", "Mês", "Massa",
                "Avaliados", "Fora", "SemResultado", "StatusEmbarque"]
    COLS_LOG = ["Arquivo", "Modificado", "Situação", "Motivo", "Navio", "Produto", "Data", "Parâmetros lidos"]

    @staticmethod
    def _dt(d):
        return None if d is None else dt.datetime(d.year, d.month, d.day)

    def aba_dados(self):
        ws, f = self.ws["Dados"], self.f
        fato = [[r["IdEmbarque"], r["Arquivo"], r["Navio"], r["Cliente"], r["Produto"], self._dt(r["Data"]),
                 r["Massa"], r["Parametro"], r["Unidade"], r["Ordem"], r["Valor"], r["Casas"], r["ValorComparado"],
                 r["LIE"], r["LSE"], r["Status"], r["LimiteViolado"], r["Afastamento"]] for r in self.fEmb]
        fmts = {"Data": f["data"], "Massa": self.wb.add_format({"num_format": "#,##0"}),
                "Valor": f["num_dp"], "ValorComparado": f["num_dp"], "LIE": f["num_dp"], "LSE": f["num_dp"],
                "Afastamento": f["num_dp"], "Mês": self.wb.add_format({"num_format": "mm/yyyy"})}
        ws.add_table(0, 0, len(fato), len(self.COLS_FATO) - 1, {
            "name": "fEmbarque", "style": "Table Style Light 9",
            "columns": [{"header": c, "format": fmts.get(c)} for c in self.COLS_FATO], "data": fato})
        emb = [[d["IdEmbarque"], d["Embarque"], d["Arquivo"], d["Navio"], d["Cliente"], d["Produto"],
                self._dt(d["Data"]), self._dt(d["Mes"]), d["Massa"], d["Avaliados"], d["Fora"], d["SemResultado"],
                d["StatusEmbarque"]] for d in self.dEmb]
        c0 = len(self.COLS_FATO) + 1
        ws.set_column(0, len(self.COLS_FATO), 14)
        we = self.ws["DadosEmb"]
        we.add_table(0, 0, len(emb), len(self.COLS_EMB) - 1, {
            "name": "dEmbarque", "style": "Table Style Light 9",
            "columns": [{"header": c, "format": fmts.get(c)} for c in self.COLS_EMB], "data": emb})
        we.set_column(0, len(self.COLS_EMB), 14)
        self.ws["Carga"].write("A1", "Área de carga do Power Query (preenchida pela macro Atualizar dados). Não edite.")

    # ---------------------------------------------------------- M (código das consultas, instalado pela macro)
    def aba_m(self):
        ws, f = self.ws["M"], self.f
        ws.set_column("A:A", 8)
        ws.set_column("B:B", 22)
        ws.set_column("C:C", 120)
        dados = [[i + 1, q["nome"], q["m"].strip().replace("\r\n", "\n")] for i, q in enumerate(consultas_m(0, 0, 0))]
        ws.add_table(0, 0, len(dados), 2, {
            "name": "tbConsultasM", "style": "Table Style Light 9",
            "columns": [{"header": "Ordem"}, {"header": "Consulta"}, {"header": "Código M"}], "data": dados})

    # ---------------------------------------------------------- Log
    def aba_log(self):
        ws, f = self.ws["Log"], self.f
        ws.hide_gridlines(2)
        ws.set_column("A:A", 2)
        ws.set_column("B:B", 52)
        ws.set_column("C:C", 16)
        ws.set_column("D:D", 14)
        ws.set_column("E:E", 70)
        ws.set_column("F:F", 18)
        ws.set_column("G:G", 11)
        ws.set_column("H:H", 12)
        ws.set_column("I:I", 10)
        ws.write("B1", "Log da carga dos arquivos de embarque", f["h1"])
        ws.write("B2", "Uma linha por arquivo encontrado na pasta. Arquivos com problema são registrados aqui e "
                       "não interrompem a carga dos demais (regra R8).", f["txt_suave"])
        L = self.log
        cont = {k: sum(r["Status"] == k for r in L) for k in ("OK", "OK com aviso", "Erro", "Ignorado", "Duplicado")}
        carregados = cont["OK"] + cont["OK com aviso"]
        soma_param = sum(r["Parametros"] or 0 for r in L if r["Status"] in ("OK", "OK com aviso"))
        itens = [
            ("Arquivos encontrados na pasta", '=COUNTIFS(tbLog[Arquivo],"?*")', len(L)),
            ("Embarques carregados (OK + OK com aviso)",
             '=COUNTIFS(tbLog[Situação],"OK")+COUNTIFS(tbLog[Situação],"OK com aviso")', carregados),
            ("   dos quais com aviso", '=COUNTIFS(tbLog[Situação],"OK com aviso")', cont["OK com aviso"]),
            ("Arquivos com erro", '=COUNTIFS(tbLog[Situação],"Erro")', cont["Erro"]),
            ("Duplicados (não contados)", '=COUNTIFS(tbLog[Situação],"Duplicado")', cont["Duplicado"]),
            ("Ignorados (temporários ~$ ou outro formato)", '=COUNTIFS(tbLog[Situação],"Ignorado")', cont["Ignorado"]),
            ("Embarques na tabela dEmbarque", '=COUNTIFS(dEmbarque[IdEmbarque],"?*")', len(self.dEmb)),
            ("Linhas na tabela fato (fEmbarque)", '=COUNTIFS(fEmbarque[IdEmbarque],"?*")', len(self.fEmb)),
            ("Parâmetros lidos nos embarques carregados (soma do Log)",
             '=SUMIFS(tbLog[Parâmetros lidos],tbLog[Situação],"OK")+SUMIFS(tbLog[Parâmetros lidos],tbLog[Situação],"OK com aviso")',
             soma_param),
        ]
        ws.write("B4", "Conferência de contagens", f["h2"])
        for i, (rot, form, val) in enumerate(itens):
            ws.write(4 + i, 1, rot, f["rotulo"])
            self.wf(ws, 4 + i, 2, form, f["int"], val)
        ok = (carregados == len(self.dEmb) and soma_param == len(self.fEmb)
              and len(L) == sum(cont.values()))
        ws.write(4 + len(itens), 1, "Resultado da conferência", f["rotulo"])
        self.wf(ws, 4 + len(itens), 2,
                         '=IF(AND(C6=C11,C12=C13,C5=C6+C8+C9+C10),"Contagens conferem","ATENÇÃO: contagens não conferem")',
                         f["ok"], "Contagens conferem" if ok else "ATENÇÃO: contagens não conferem")
        ws.conditional_format(4 + len(itens), 2, 4 + len(itens), 2, {
            "type": "text", "criteria": "begins with", "value": "ATENÇÃO", "format": f["cf_fora"]})
        r0 = 6 + len(itens)
        ws.write(r0 - 1, 1, "Arquivos lidos", f["h2"])
        dados = [[r["Arquivo"], r["Modificado"], r["Status"], r["Motivo"], r["Navio"], r["Produto"],
                  self._dt(r["Data"]), r["Parametros"]] for r in sorted(L, key=lambda x: x["Arquivo"])]
        ws.add_table(r0, 1, r0 + len(dados), 8, {
            "name": "tbLog", "style": "Table Style Light 9",
            "columns": [{"header": c, "format": {"Modificado": f["datahora"], "Data": f["data"]}.get(c)}
                        for c in self.COLS_LOG], "data": dados})
        rng = f"D{r0 + 2}:D{r0 + 500}"
        ws.conditional_format(rng, {"type": "cell", "criteria": "==", "value": '"Erro"', "format": f["cf_alerta"]})
        ws.conditional_format(rng, {"type": "cell", "criteria": "==", "value": '"Duplicado"', "format": f["cf_aviso"]})
        ws.conditional_format(rng, {"type": "cell", "criteria": "==", "value": '"OK com aviso"', "format": f["cf_aviso"]})
        ws.conditional_format(rng, {"type": "cell", "criteria": "==", "value": '"Ignorado"', "format": f["cf_cinza"]})
        ws.freeze_panes(r0 + 1, 0)

    # ---------------------------------------------------------- nomes (filtros e indicadores)
    def nomes(self):
        n = self.nome
        n("dIni", 'IF(fDataIniEntrada="",MIN(dEmbarque[Data]),fDataIniEntrada)')
        n("dFim", 'IF(fDataFimEntrada="",MAX(dEmbarque[Data]),fDataFimEntrada)')
        n("stEmb", "dEmbarque[StatusEmbarque]")
        # selEmb: 1 se o embarque está visível na segmentação de navios e dentro dos filtros de período e produto
        n("selEmb", 'LET(v_vis,SUBTOTAL(103,OFFSET(dEmbarque[[#Headers],[Navio]],SEQUENCE(ROWS(dEmbarque[Navio])),0)),'
                    'v_d,dEmbarque[Data],(v_vis>0)*(v_d>=dIni)*(v_d<=dFim)*'
                    '(((fProduto="Todos")+(dEmbarque[Produto]=fProduto))>0)*(dEmbarque[IdEmbarque]<>""))')
        n("selFato", "XLOOKUP(fEmbarque[IdEmbarque],dEmbarque[IdEmbarque],selEmb,0)")
        n("kAval", 'SUM(selEmb*((stEmb="Conforme")+(stEmb="Não conforme")))')
        n("kConf", 'SUM(selEmb*(stEmb="Conforme"))')
        n("kPct", 'IF(kAval=0,"",kConf/kAval)')
        n("kNC", "kAval-kConf")
        n("kFora", 'SUM(selFato*(fEmbarque[Status]="Fora"))')
        n("kPend", 'SUM(selEmb*((stEmb="Pendente")+(stEmb="Em andamento")))')
        n("kSemRes", 'SUM(selFato*(fEmbarque[Status]="Sem resultado"))')
        n("kBaseAval", 'COUNTIFS(dEmbarque[StatusEmbarque],"Conforme")+COUNTIFS(dEmbarque[StatusEmbarque],"Não conforme")')
        n("kBaseConf", 'COUNTIFS(dEmbarque[StatusEmbarque],"Conforme")')
        n("kBasePct", 'IF(kBaseAval=0,"",kBaseConf/kBaseAval)')
        n("kUmidMask", 'selFato*(fEmbarque[Parâmetro]=cfgParamUmidade)*(fEmbarque[Valor]<>"")')
        n("kUmidPond", 'LET(v_m,kUmidMask*(fEmbarque[Massa]>0),v_w,SUM(v_m*fEmbarque[Massa]),'
                       'IF(v_w=0,"",SUM(v_m*fEmbarque[Massa]*fEmbarque[Valor])/v_w))')
        n("kUmidSemMassa", "SUM(kUmidMask*(fEmbarque[Massa]<=0))")
        n("kNavSel", "IFERROR(ROWS(UNIQUE(FILTER(dEmbarque[Navio],selEmb=1))),0)")
        n("kNavTot", 'IFERROR(ROWS(UNIQUE(FILTER(dEmbarque[Navio],dEmbarque[Navio]<>""))),0)')
        n("kLogErro", 'COUNTIFS(tbLog[Situação],"Erro")')
        n("kLogDup", 'COUNTIFS(tbLog[Situação],"Duplicado")')
        n("kLogAviso", 'COUNTIFS(tbLog[Situação],"OK com aviso")')

    # ---------------------------------------------------------- Calc (auxiliar dos gráficos)
    def aba_calc(self):
        ws, f, R = self.ws["Calc"], self.f, self.R
        ws.set_column(0, 40, 12)
        for c, t in [(0, "Pareto: parâmetro"), (1, "Fora"), (2, "% acumulado"), (7, "Produtos"),
                     (9, "Mês"), (10, "Rótulo"), (11, "Avaliados"), (12, "% conformidade"), (13, "Meta"),
                     (14, "nMeses"), (15, "Série: data"), (16, "Rótulo"), (17, "Valor"), (18, "LIE"), (19, "LSE"),
                     (20, "Fora"), (21, "nSérie"), (25, "Histograma"), (27, "Centro"), (28, "Frequência"),
                     (30, "LIE x"), (31, "LIE y"), (32, "LSE x"), (33, "LSE y"), (34, "nNC"), (35, "Não conformes")]:
            ws.write(0, c, t)
        # --- Pareto (todos os parâmetros, ordenados por ocorrências fora)
        cont = dict(R["pareto"])
        par = sorted(([p[0], cont.get(p[0], 0), p[4]] for p in self.params), key=lambda x: (-x[1], x[2]))
        self.n_param = len(par)
        self.spill(ws, 1, 0, 'LET(v_p,tbParametros[Parâmetro],v_c,MMULT(--(v_p=TRANSPOSE(fEmbarque[Parâmetro])),'
                             'selFato*(fEmbarque[Status]="Fora")),SORTBY(HSTACK(v_p,v_c),v_c,-1,tbParametros[Ordem],1))',
                   [[p, c] for p, c, _ in par])
        tot = sum(c for _, c, _ in par)
        acum = 0
        last = 1 + self.n_param
        for i, (_, c, _) in enumerate(par):
            acum += c
            self.wf(ws, 1 + i, 2, f"=IF(SUM($B$2:$B${last})=0,NA(),SUM($B$2:B{2 + i})/SUM($B$2:$B${last}))",
                             None, acum / tot if tot else "#N/A")
        # --- lista de produtos (validação)
        prods = ["Todos"] + sorted({d["Produto"] for d in self.dEmb})
        self.spill(ws, 1, 7, 'VSTACK("Todos",SORT(UNIQUE(FILTER(dEmbarque[Produto],dEmbarque[Produto]<>""))))',
                   [[p] for p in prods])
        self.wb.define_name("lstProdutos", "=" + fx("Calc!$H$2#"))
        # --- conformidade mensal (até 12 meses dentro do período)
        meses = R["mensal"]
        ini = min(d["Data"] for d in self.dEmb).replace(day=1)
        fim = max(d["Data"] for d in self.dEmb).replace(day=1)
        lista_m = []
        m = ini
        while m <= fim:
            lista_m.append(m)
            m = (m.replace(day=28) + dt.timedelta(days=4)).replace(day=1)
        lista_m = lista_m[-12:]
        mm = {k: (p, n) for k, p, n in meses}
        for k in range(12):
            r = 1 + k
            mv = lista_m[k] if k < len(lista_m) else None
            self.wf(ws, r, 9, fx(f"=LET(v_i,DATE(YEAR(dIni),MONTH(dIni),1),v_f,DATE(YEAR(dFim),MONTH(dFim),1),"
                                      f"v_s,MAX(v_i,EDATE(v_f,-11)),v_m,EDATE(v_s,{k}),IF(v_m<=v_f,v_m,NA()))"),
                             f["data"], serial(mv) if mv else "#N/A")
            self.wf(ws, r, 10, f'=IF(ISNA(J{r + 1}),"",RIGHT("0"&MONTH(J{r + 1}),2)&"/"&YEAR(J{r + 1}))', None,
                             mv.strftime("%m/%Y") if mv else "")
            p_n = mm.get(mv) if mv else None
            self.formula(ws, f"L{r + 1}", f'IF(ISNA(J{r + 1}),NA(),SUM(selEmb*((stEmb="Conforme")+(stEmb="Não conforme"))'
                                         f'*(dEmbarque[Mês]=J{r + 1})))', None,
                         (p_n[1] if p_n else 0) if mv else "#N/A")
            self.formula(ws, f"M{r + 1}", f'IF(ISNA(J{r + 1}),NA(),IF(L{r + 1}=0,NA(),SUM(selEmb*(stEmb="Conforme")'
                                         f'*(dEmbarque[Mês]=J{r + 1}))/L{r + 1}))', None,
                         p_n[0] if p_n else "#N/A")
            self.wf(ws, r, 13, f'=IF(OR(ISNA(J{r + 1}),cfgMeta=""),NA(),cfgMeta)', None, "#N/A")
        self.wf(ws, "O2", "=COUNT(J2:J13)", None, len(lista_m))
        self.n_meses = len(lista_m)
        # --- série do parâmetro selecionado (últimos 30 embarques)
        serie = [s for s in R["serie"] if s["Valor"] is not None][-30:]
        self.serie = serie
        vals = [[self._dt(s["Data"]), f"{s['Navio']} {s['Data']:%d/%m}", s["Valor"],
                 s["LIE"] if s["LIE"] is not None else "", s["LSE"] if s["LSE"] is not None else "",
                 s["Valor"] if s["Status"] == "Fora" else ""] for s in serie]
        self.spill(ws, 1, 15,
                   'LET(v_m,selFato*(fEmbarque[Parâmetro]=fParametro)*(fEmbarque[Valor]<>""),v_d,fEmbarque[Data],'
                   'v_l,fEmbarque[Navio]&" "&RIGHT("0"&DAY(v_d),2)&"/"&RIGHT("0"&MONTH(v_d),2),'
                   'v_lie,IF(fEmbarque[LIE]="",NA(),fEmbarque[LIE]),v_lse,IF(fEmbarque[LSE]="",NA(),fEmbarque[LSE]),'
                   'v_fo,IF(fEmbarque[Status]="Fora",fEmbarque[Valor],NA()),'
                   'v_t,FILTER(HSTACK(v_d,v_l,fEmbarque[Valor],v_lie,v_lse,v_fo),v_m=1),'
                   'IFERROR(TAKE(SORTBY(v_t,INDEX(v_t,0,1),1),-30),NA()))',
                   vals, [f["data"], None, None, None, None, None])
        self.wf(ws, "V2", "=IF(ISNUMBER(INDEX(P2#,1,1)),ROWS(P2#),0)", None, len(serie))
        # --- histograma do parâmetro selecionado (10 classes; limites do embarque mais recente)
        v_all = [s["Valor"] for s in R["serie"] if s["Valor"] is not None]
        lie = serie[-1]["LIE"] if serie else None
        lse = serie[-1]["LSE"] if serie else None
        mask = 'selFato*(fEmbarque[Parâmetro]=fParametro)*(fEmbarque[Valor]<>"")'
        lo = min(v_all + [x for x in (lie, lse) if x is not None])
        hi = max(v_all + [x for x in (lie, lse) if x is not None])
        w = (hi - lo) / 10 if hi != lo else max(abs(lo), 1) * 0.01
        lo2 = lo if hi != lo else lo - 5 * w
        ws.write("Y2", "LIE (último embarque)")
        self.wf(ws, "Z2", "=IF($V$2=0,NA(),INDEX(P2#,$V$2,4))", None, lie if lie is not None else "#N/A")
        ws.write("Y3", "LSE (último embarque)")
        self.wf(ws, "Z3", "=IF($V$2=0,NA(),INDEX(P2#,$V$2,5))", None, lse if lse is not None else "#N/A")
        ws.write("Y4", "n valores")
        self.formula(ws, "Z4", f"SUM({mask})", None, len(v_all))
        ws.write("Y5", "mín. (com limites)")
        self.formula(ws, "Z5", f'IF(Z4=0,NA(),LET(v_v,FILTER(fEmbarque[Valor],{mask}=1),'
                               f'MIN(v_v,IF(ISNUMBER(Z2),Z2,MIN(v_v)),IF(ISNUMBER(Z3),Z3,MIN(v_v)))))', None, lo)
        ws.write("Y6", "máx. (com limites)")
        self.formula(ws, "Z6", f'IF(Z4=0,NA(),LET(v_v,FILTER(fEmbarque[Valor],{mask}=1),'
                               f'MAX(v_v,IF(ISNUMBER(Z2),Z2,MAX(v_v)),IF(ISNUMBER(Z3),Z3,MAX(v_v)))))', None, hi)
        ws.write("Y7", "largura")
        self.wf(ws, "Z7", "=IF(ISNA(Z5),NA(),IF(Z6=Z5,MAX(ABS(Z5),1)*0.01,(Z6-Z5)/10))", None, w)
        ws.write("Y8", "início")
        self.wf(ws, "Z8", "=IF(ISNA(Z7),NA(),IF(Z6=Z5,Z5-5*Z7,Z5))", None, lo2)
        cont_h = []
        for k in range(1, 11):
            a, b = lo2 + (k - 1) * w, lo2 + k * w
            c = sum(1 for v in v_all if v >= a and (v <= b + 1e-9 if k == 10 else v < b))
            cont_h.append(c)
            self.wf(ws, k, 27, f"=IF(ISNA($Z$7),NA(),$Z$8+({k}-0.5)*$Z$7)", None, lo2 + (k - 0.5) * w)
            sup = f'(fEmbarque[Valor]<=$Z$8+{k}*$Z$7+1E-9)' if k == 10 else f'(fEmbarque[Valor]<$Z$8+{k}*$Z$7)'
            self.formula(ws, f"AC{k + 1}", f"IF(ISNA($Z$7),NA(),SUM({mask}*(fEmbarque[Valor]>=$Z$8+({k}-1)*$Z$7)*{sup}))",
                         None, c)
        ymax = max(cont_h) * 1.15 + 0.5
        ws.write("Y9", "y máx.")
        self.wf(ws, "Z9", "=IF(ISNA(Z7),NA(),MAX(AC2:AC11)*1.15+0.5)", None, ymax)
        for r, (xv, yv) in enumerate([(lie, 0), (lie, ymax)]):
            self.wf(ws, 1 + r, 30, "=$Z$2", None, xv if xv is not None else "#N/A")
            self.wf(ws, 1 + r, 31, "=IF(ISNUMBER($Z$2),0,NA())" if r == 0 else "=IF(ISNUMBER($Z$2),$Z$9,NA())",
                             None, yv if xv is not None else "#N/A")
        for r, (xv, yv) in enumerate([(lse, 0), (lse, ymax)]):
            self.wf(ws, 1 + r, 32, "=$Z$3", None, xv if xv is not None else "#N/A")
            self.wf(ws, 1 + r, 33, "=IF(ISNUMBER($Z$3),0,NA())" if r == 0 else "=IF(ISNUMBER($Z$3),$Z$9,NA())",
                             None, yv if xv is not None else "#N/A")
        self.hist = (lo2, w, cont_h, lie, lse, ymax)
        # --- lista de não conformes (resultados fora) para o Painel e a aba Estatísticas
        nc = R["nao_conformes_lista"]
        self.nc_vals = [[f["Navio"], self._dt(f["Data"]), f["Parametro"], f["ValorComparado"], f["Unidade"],
                         f["LimiteViolado"], f["LIE"] if f["LimiteViolado"] == "LIE" else f["LSE"], f["Afastamento"],
                         f["Produto"]] for f in nc]
        self.spill(ws, 1, 35,
                   'LET(v_m,(selFato=1)*(fEmbarque[Status]="Fora"),'
                   'v_lim,IF(fEmbarque[LimiteViolado]="LIE",fEmbarque[LIE],fEmbarque[LSE]),'
                   'v_t,FILTER(HSTACK(fEmbarque[Navio],fEmbarque[Data],fEmbarque[Parâmetro],fEmbarque[ValorComparado],'
                   'fEmbarque[Unidade],fEmbarque[LimiteViolado],v_lim,fEmbarque[Afastamento],fEmbarque[Produto]),v_m=1),'
                   'IFERROR(SORTBY(v_t,INDEX(v_t,0,2),-1,INDEX(v_t,0,1),1),""))',
                   self.nc_vals, [None, f["data"]] + [None] * 7)
        self.wf(ws, "AI2", '=IF(INDEX(AJ2#,1,1)="",0,ROWS(AJ2#))', None, len(nc))

    # ---------------------------------------------------------- Painel
    LARG = {"A": 1.5, "BE": 9.0, "F": 1.5, "G": 7.6, "AE": 1.5}

    def aba_painel(self):
        ws, f, R = self.ws["Painel"], self.f, self.R
        ws.hide_gridlines(2)
        ws.set_zoom(85)
        ws.set_column("A:A", 1.5, f["fundo"])
        ws.set_column("B:E", 9.0, f["fundo"])
        ws.set_column("F:F", 1.5, f["fundo"])
        ws.set_column("G:AD", 7.6, f["fundo"])
        ws.set_column("AE:AE", 1.5, f["fundo"])
        ws.set_column("AF:AZ", 7.6)
        alturas = {0: 30, 1: 18, 2: 6, 3: 8, 4: 22, 5: 8, 6: 16, 7: 30, 8: 16, 9: 6, 10: 8, 11: 20}
        for r in range(12, 22):
            alturas[r] = 18
        alturas.update({22: 6, 23: 8})
        for r in range(24, 38):
            alturas[r] = 20
        alturas.update({38: 8, 39: 20, 40: 24})
        for r in range(41, 49):
            alturas[r] = 17
        alturas[49] = 16
        for r in range(0, 50):
            ws.set_row(r, alturas.get(r, 15), f["fundo"])
        # --- barra de título
        for r in range(0, 3):
            for c in range(0, 31):
                ws.write_blank(r, c, None, f["barra"])
        ws.merge_range("G1:T1", "Painel de Qualidade dos Embarques", f["titulo"])
        ult = '"Laboratório de Controle de Embarque – Unidade Ubu  |  Última atualização: "&IF(cfgUltimaAtualizacao="",' \
              '"ainda não atualizado (botão Atualizar dados)",' + dtxt("cfgUltimaAtualizacao") + \
              '&" "&RIGHT("0"&HOUR(cfgUltimaAtualizacao),2)&":"&RIGHT("0"&MINUTE(cfgUltimaAtualizacao),2))'
        ws.merge_range("G2:T2", "", f["subtitulo"])
        self.wf(ws, "G2", "=" + ult, f["subtitulo"],
                         "Laboratório de Controle de Embarque – Unidade Ubu  |  Última atualização: ainda não atualizado "
                         "(botão Atualizar dados)")
        ws.insert_image("B1", os.path.join(AQUI, "logo", "samarco-logo-fundo-escuro.png"),
                        {"x_offset": 4, "y_offset": 8, "x_scale": 150 / 1880, "y_scale": 150 / 1880,
                         "object_position": 3, "description": "Logo Samarco"})
        if not self.previa:
            bx = 0
            for texto, macro, larg in [("Atualizar dados", "AtualizarDados", 112), ("Exportar PDF", "ExportarPDF", 100),
                                       ("Limpar filtros", "LimparFiltros", 100)]:
                ws.insert_button("V1", {"macro": macro, "caption": texto, "width": larg, "height": 30,
                                        "x_offset": bx + 4, "y_offset": 9})
                bx += larg + 8
        # --- filtros
        ws.merge_range("B5:E5", "NAVIO (seleção múltipla)", f["sec"])
        ws.merge_range("G5:H5", "Data inicial", f["rotulo_filtro"])
        ws.merge_range("I5:J5", "", f["entrada_data"])
        ws.merge_range("K5:L5", "Data final", f["rotulo_filtro"])
        ws.merge_range("M5:N5", "", f["entrada_data"])
        ws.merge_range("O5:P5", "Produto", f["rotulo_filtro"])
        ws.merge_range("Q5:S5", "Todos", f["entrada"])
        ws.merge_range("T5:V5", "Parâmetro (gráficos)", f["rotulo_filtro"])
        ws.merge_range("W5:Z5", ref.PARAM_UMIDADE, f["entrada"])
        ws.merge_range("AA5:AD5", "Datas vazias = todo o histórico", f["dica"])
        self.wb.define_name("fDataIniEntrada", "=Painel!$I$5")
        self.wb.define_name("fDataFimEntrada", "=Painel!$M$5")
        self.wb.define_name("fProduto", "=Painel!$Q$5")
        self.wb.define_name("fParametro", "=Painel!$W$5")
        self.wb.define_name("areaSegNavio", "=Painel!$B$7:$E$38")
        ws.data_validation("I5", {"validate": "date", "criteria": ">=", "value": dt.date(2000, 1, 1),
                                  "error_message": "Informe uma data (dd/mm/aaaa) ou deixe vazio."})
        ws.data_validation("M5", {"validate": "date", "criteria": ">=", "value": dt.date(2000, 1, 1),
                                  "error_message": "Informe uma data (dd/mm/aaaa) ou deixe vazio."})
        ws.data_validation("Q5", {"validate": "list", "source": "=lstProdutos"})
        ws.data_validation("W5", {"validate": "list", "source": "=lstParametros"})
        # área da segmentação (criada pela macro)
        for r in range(5, 38):
            for c in range(1, 5):
                ws.write_blank(r, c, None, f["painel_branco"])
        ws.merge_range("B8:E11", "A lista de navios aparece aqui depois de clicar em \"Atualizar dados\" "
                                 "(é preciso habilitar as macros). Sem ela, todos os navios entram.", f["legenda"])
        # --- cartões
        cards = [
            ("EMBARQUES AVALIADOS", "kAval", R["avaliados"], "card_val",
             'IF(kPend>0,kPend&" em andamento/pendente(s), fora do cálculo","Todos os embarques do filtro avaliados")',
             (f"{len([d for d in R['sel'] if d['StatusEmbarque'] in ('Pendente', 'Em andamento')])} em andamento/"
              f"pendente(s), fora do cálculo")),
            ("CONFORMIDADE DE EMBARQUES", "kPct", R["pct"], "card_pct",
             '"Conformes: "&kConf&" de "&kAval', f"Conformes: {R['conformes']} de {R['avaliados']}"),
            ("EMBARQUES NÃO CONFORMES", "kNC", R["nao_conformes"], "card_val",
             '"Com ao menos um parâmetro fora"', "Com ao menos um parâmetro fora"),
            ("RESULTADOS FORA DOS LIMITES", "kFora", R["fora"], "card_val",
             '"Em "&kNC&" embarque(s) | "&kSemRes&" sem resultado"',
             f"Em {R['nao_conformes']} embarque(s) | "
             f"{sum(1 for x in self.fEmb if x['Status'] == 'Sem resultado')} sem resultado"),
            ("META DE CONFORMIDADE", 'IF(cfgMeta="","PENDENTE",cfgMeta)', "PENDENTE", "card_pct",
             'IF(cfgMeta="","Informe a meta na aba Config",IF(kAval=0,"Sem embarques avaliados",'
             'IF(kPct>=cfgMeta,"Atende: +","Abaixo da meta: ")&FIXED((kPct-cfgMeta)*100,1)&" p.p."))',
             "Informe a meta na aba Config"),
            ("LINHA DE BASE (HISTÓRICO)", "kBasePct",
             (sum(d["StatusEmbarque"] == "Conforme" for d in self.dEmb) /
              max(1, sum(d["StatusEmbarque"] in ("Conforme", "Não conforme") for d in self.dEmb))), "card_pct",
             '"Todos os "&kBaseAval&" embarques avaliados da pasta"',
             f"Todos os {sum(d['StatusEmbarque'] in ('Conforme', 'Não conforme') for d in self.dEmb)} "
             f"embarques avaliados da pasta"),
        ]
        for i, (tit, form, val, fv, sub, subv) in enumerate(cards):
            c0 = 6 + 4 * i
            c1 = c0 + 3
            rng = lambda r: f"{xl_col_to_name(c0)}{r}:{xl_col_to_name(c1)}{r}"
            ws.merge_range(rng(7), tit, f["card_tit"])
            ws.merge_range(rng(8), "", f[fv])
            self.formula(ws, f"{xl_col_to_name(c0)}8", form, f[fv], val)
            ws.merge_range(rng(9), "", f["card_sub"])
            self.formula(ws, f"{xl_col_to_name(c0)}9", sub, f["card_sub"], subv)
            ws.merge_range(rng(10), "", f["card_fim"])
        ws.conditional_format("K8", {"type": "formula", "criteria": "=AND(cfgMeta<>\"\",ISNUMBER(kPct),kPct<cfgMeta)",
                                     "format": f["cf_fora"]})
        ws.conditional_format("W8", {"type": "formula", "criteria": '=cfgMeta=""', "format": f["cf_cinza"]})
        # --- resumo gerencial (10 linhas, por fórmula)
        ws.merge_range("G12:R12", "RESUMO GERENCIAL", f["sec"])
        for i, (form, val) in enumerate(self.linhas_resumo()):
            r = 13 + i
            ws.merge_range(f"G{r}:R{r}", "", f["resumo"])
            self.formula(ws, f"G{r}", form, f["resumo"], val)
        ws.merge_range("G23:R23", "", f["resumo_fim"])
        # --- painéis brancos atrás dos gráficos
        for (r0, r1, c0, c1) in [(11, 22, 18, 29), (24, 37, 6, 13), (24, 37, 14, 21), (24, 37, 22, 29)]:
            for r in range(r0, r1 + 1):
                for c in range(c0, c1 + 1):
                    ws.write_blank(r, c, None, f["painel_branco"])
        self.graficos(ws)
        # --- tabela de não conformes (8 mais recentes)
        ws.merge_range("G40:AD40", "", f["sec"])
        self.formula(ws, "G40", '"EMBARQUES NÃO CONFORMES – RESULTADOS FORA DOS LIMITES (mais recentes; '
                                '"&IF(Calc!$AI$2>8,"8 de "&Calc!$AI$2&" – lista completa na aba Estatísticas",'
                                'Calc!$AI$2&" no período")&")"',
                     f["sec"], f"EMBARQUES NÃO CONFORMES – RESULTADOS FORA DOS LIMITES (mais recentes; "
                               + (f"8 de {len(self.nc_vals)} – lista completa na aba Estatísticas" if len(self.nc_vals) > 8
                                  else f"{len(self.nc_vals)} no período") + ")")
        colunas = [("Navio", 6, 9, 1, "tab_txt"), ("Data", 10, 11, 2, "tab_data"), ("Parâmetro", 12, 15, 3, "tab_txt"),
                   ("Valor comparado", 16, 17, 4, "tab_num"), ("Unidade", 18, 18, 5, "tab_ctr"),
                   ("Limite violado", 19, 20, 6, "tab_ctr"), ("Valor do limite", 21, 22, 7, "tab_num"),
                   ("Afastamento", 23, 24, 8, "tab_afast"), ("Produto", 25, 29, 9, "tab_ctr")]
        for tit, c0, c1, _, _ in colunas:
            if c0 == c1:
                ws.write(40, c0, tit, f["tab_cab"])
            else:
                ws.merge_range(40, c0, 40, c1, tit, f["tab_cab"])
        for k in range(1, 9):
            r = 40 + k
            for tit, c0, c1, j, fm in colunas:
                v = self.nc_vals[k - 1][j - 1] if k <= len(self.nc_vals) else ""
                if c0 != c1:
                    ws.merge_range(r, c0, r, c1, "", f[fm])
                cel = xl_rowcol_to_cell(r, c0)
                if k == 1 and not self.nc_vals and j == 1:
                    form = 'IF(Calc!$AI$2=0,"Nenhum resultado fora dos limites no período selecionado.",' \
                           f'INDEX(Calc!$AJ$2#,{k},{j}))'
                else:
                    form = f'IF({k}>Calc!$AI$2,"",INDEX(Calc!$AJ$2#,{k},{j}))'
                self.formula(ws, cel, form, f[fm], v)
        ws.write(49, 6, "Fontes e fórmulas de cada indicador: aba Instruções. Período, produto e navios: filtros "
                        "acima. LIE/LSE = limites de especificação da própria planilha de embarque (não são limites "
                        "de controle). Valores comparados após o arredondamento definido na aba Config.", f["rodape"])
        # legenda (coluna esquerda)
        ws.merge_range("B40:E40", "LEGENDA", f["sec"])
        ws.merge_range("B41:E41", "■ Dentro dos limites", f["leg_dentro"])
        ws.merge_range("B42:E42", "■ Fora dos limites", f["leg_fora"])
        ws.merge_range("B43:E49", "Igual ao limite = Dentro. Sem resultado e Sem especificação não entram na "
                                  "conformidade. Embarques em andamento ou pendentes aparecem na aba Estatísticas.",
                       f["legenda"])
        # impressão: A4 paisagem, uma página
        ws.set_landscape()
        ws.set_paper(9)
        ws.fit_to_pages(1, 1)
        ws.print_area("A1:AE50")
        ws.set_margins(left=0.25, right=0.25, top=0.3, bottom=0.3)
        ws.center_horizontally()
        ws.set_header("")
        ws.set_footer("")

    def linhas_resumo(self):
        R = self.R
        ini = min(d["Data"] for d in self.dEmb)
        fim = max(d["Data"] for d in self.dEmb)
        par = R["pareto"]
        um = R["umidade_ponderada"]
        mens = [m for m in R["mensal"]]
        nc_emb = sorted([d for d in R["sel"] if d["StatusEmbarque"] == "Não conforme"], key=lambda d: d["Data"],
                        reverse=True)
        L = []
        L.append(('"Período: "&' + dtxt("dIni") + '&" a "&' + dtxt("dFim") + '&"  |  Produto: "&fProduto&'
                  '"  |  Navios: "&IF(kNavSel=kNavTot,"todos ("&kNavTot&")",kNavSel&" de "&kNavTot)',
                  f"Período: {fmt_data(ini)} a {fmt_data(fim)}  |  Produto: Todos  |  Navios: todos "
                  f"({len({d['Navio'] for d in self.dEmb})})"))
        L.append(('IF(kAval=0,"Nenhum embarque com resultados no período selecionado.",kConf&" de "&kAval&'
                  '" embarques avaliados ("&FIXED(kPct*100,1)&"%) ficaram com todos os parâmetros dentro dos limites.")',
                  f"{R['conformes']} de {R['avaliados']} embarques avaliados ({fmt_num(R['pct'] * 100, 1)}%) ficaram "
                  f"com todos os parâmetros dentro dos limites."))
        L.append(('IF(cfgMeta="","Meta de conformidade: PENDENTE (informar na aba Config).",IF(kAval=0,'
                  '"Meta de conformidade: "&FIXED(cfgMeta*100,1)&"%.","Meta de conformidade: "&FIXED(cfgMeta*100,1)&'
                  '"% – resultado "&IF(kPct>=cfgMeta,"atende (+","não atende (")&FIXED((kPct-cfgMeta)*100,1)&" p.p.)."))',
                  "Meta de conformidade: PENDENTE (informar na aba Config)."))
        base_av = sum(d["StatusEmbarque"] in ("Conforme", "Não conforme") for d in self.dEmb)
        base_c = sum(d["StatusEmbarque"] == "Conforme" for d in self.dEmb)
        L.append(('IF(kBaseAval=0,"Linha de base: sem embarques avaliados na pasta.","Linha de base (todo o histórico '
                  'da pasta): "&FIXED(kBasePct*100,1)&"% de "&kBaseAval&" embarques avaliados.")',
                  f"Linha de base (todo o histórico da pasta): {fmt_num(base_c / base_av * 100, 1)}% de {base_av} "
                  f"embarques avaliados."))
        top = par[0] if par else None
        emp = [p for p in par[1:] if top and p[1] == top[1]]
        L.append(('IF(kFora=0,"Nenhum resultado fora dos limites no período.","Parâmetro com mais desvios: "&'
                  'INDEX(Calc!$A$2#,1,1)&" ("&INDEX(Calc!$A$2#,1,2)&" ocorrência(s) de "&kFora&" resultado(s) fora)"&'
                  'IF(INDEX(Calc!$A$2#,2,2)=INDEX(Calc!$A$2#,1,2),", empatado com "&INDEX(Calc!$A$2#,2,1),"")&".")',
                  ("Nenhum resultado fora dos limites no período." if not top else
                   f"Parâmetro com mais desvios: {top[0]} ({top[1]} ocorrência(s) de {R['fora']} resultado(s) fora)"
                   + (f", empatado com {emp[0][0]}" if emp else "") + ".")))
        lista = ", ".join(d["Embarque"] for d in nc_emb[:2])
        L.append(('IF(kNC=0,"Embarques não conformes: nenhum.","Não conformes (mais recentes): "&TEXTJOIN(", ",TRUE,'
                  'TAKE(SORTBY(FILTER(dEmbarque[Embarque],selEmb*(stEmb="Não conforme")),'
                  'FILTER(dEmbarque[Data],selEmb*(stEmb="Não conforme")),-1),2))&IF(kNC>2," e mais "&(kNC-2),"")&".")',
                  "Embarques não conformes: nenhum." if not nc_emb else
                  f"Não conformes (mais recentes): {lista}" + (f" e mais {len(nc_emb) - 2}" if len(nc_emb) > 2 else "") + "."))
        L.append(('"Umidade média ponderada pela massa: "&IF(kUmidPond="","não calculada (sem massa embarcada)",'
                  'FIXED(kUmidPond,2)&" %")&IF(kUmidSemMassa>0," – "&kUmidSemMassa&" embarque(s) sem massa ficaram fora '
                  'da média.",".")',
                  "Umidade média ponderada pela massa: " + ("não calculada (sem massa embarcada)" if um is None
                                                             else fmt_num(um, 2) + " %")
                  + (f" – {R['umidade_sem_massa']} embarque(s) sem massa ficaram fora da média."
                     if R["umidade_sem_massa"] else ".")))
        if len(mens) >= 2:
            (m1, p1, _), (m2, p2, _) = mens[-2], mens[-1]
            tend = (f"Tendência: conformidade de {m2:%m/%Y} = {fmt_num(p2 * 100, 1)}% contra "
                    f"{fmt_num(p1 * 100, 1)}% em {m1:%m/%Y} ("
                    + ("melhora" if p2 > p1 else "piora" if p2 < p1 else "estável") + ").")
        else:
            tend = "Tendência: menos de dois meses com embarques avaliados no período."
        L.append(('LET(v_ok,ISNUMBER(Calc!$M$2:$M$13),v_p,FILTER(Calc!$M$2:$M$13,v_ok,""),v_r,FILTER(Calc!$K$2:$K$13,'
                  'v_ok,""),v_n,SUM(--v_ok),IF(v_n<2,"Tendência: menos de dois meses com embarques avaliados no período.",'
                  '"Tendência: conformidade de "&INDEX(v_r,v_n)&" = "&FIXED(INDEX(v_p,v_n)*100,1)&"% contra "&'
                  'FIXED(INDEX(v_p,v_n-1)*100,1)&"% em "&INDEX(v_r,v_n-1)&" ("&IF(INDEX(v_p,v_n)>INDEX(v_p,v_n-1),'
                  '"melhora",IF(INDEX(v_p,v_n)<INDEX(v_p,v_n-1),"piora","estável"))&")."))', tend))
        pend = sum(1 for d in R["sel"] if d["StatusEmbarque"] in ("Pendente", "Em andamento"))
        erros = sum(r["Status"] == "Erro" for r in self.log)
        dups = sum(r["Status"] == "Duplicado" for r in self.log)
        L.append(('"Pendências: "&kPend&" embarque(s) em andamento ou com resultado faltando; "&kLogErro&'
                  '" arquivo(s) com erro e "&kLogDup&" duplicado(s) no Log."',
                  f"Pendências: {pend} embarque(s) em andamento ou com resultado faltando; {erros} arquivo(s) com erro e "
                  f"{dups} duplicado(s) no Log."))
        L.append(('"Ação sugerida: priorizar a análise de causa dos parâmetros no topo do Pareto e dos embarques não conformes."',
                  "Ação sugerida: priorizar a análise de causa dos parâmetros no topo do Pareto e dos embarques não "
                  "conformes."))
        return L

    # ---------------------------------------------------------- gráficos
    def _fixo(self, col, n):
        return f"=Calc!${col}$2:${col}${1 + max(n, 1)}"

    def graficos(self, ws):
        wb = self.wb
        fonte = {"name": FONTE, "size": 8, "color": TEXTO_SUAVE}
        tit = lambda t: {"name": t, "name_font": {"name": FONTE, "size": 9, "bold": True, "color": AZUL_TITULO}}
        prev = self.previa
        # 1) Pareto
        ch = wb.add_chart({"type": "column", "name": "grfPareto"})
        ch.add_series({"name": "Resultados fora", "categories": self._fixo("A", self.n_param),
                       "values": self._fixo("B", self.n_param), "fill": {"color": LARANJA}, "gap": 60,
                       "data_labels": {"value": True, "font": fonte}})
        ln = wb.add_chart({"type": "line"})
        ln.add_series({"name": "% acumulado", "categories": self._fixo("A", self.n_param),
                       "values": self._fixo("C", self.n_param), "y2_axis": True,
                       "line": {"color": AZUL, "width": 1.5}, "marker": {"type": "circle", "size": 4,
                                                                          "fill": {"color": AZUL}, "border": {"color": AZUL}}})
        ch.combine(ln)
        ch.set_title(tit("Pareto de resultados fora por parâmetro"))
        ch.set_x_axis({"num_font": {**fonte, "rotation": -35}, "line": {"color": CINZA}})
        ch.set_y_axis({"name": "ocorrências", "name_font": fonte, "num_font": fonte, "min": 0,
                       "major_gridlines": {"visible": True, "line": {"color": BORDA}}, "line": {"none": True}})
        ln.set_y2_axis({"num_format": "0%", "min": 0, "max": 1, "num_font": fonte, "line": {"none": True}})
        ch.set_legend({"position": "top", "font": fonte})
        ch.set_chartarea({"border": {"none": True}, "fill": {"color": BRANCO}})
        ch.set_size({"width": 12 * 58 - 8, "height": 20 + 18 * 10 + 6 + 2})
        ws.insert_chart("S12", ch, {"x_offset": 4, "y_offset": 2, "object_position": 3})
        # 2) Evolução mensal
        n = self.n_meses
        cat_m = self._fixo("K", n)
        ch = wb.add_chart({"type": "column", "name": "grfMensal"})
        ch.add_series({"name": "Conformidade (%)", "categories": cat_m,
                       "values": self._fixo("M", n),
                       "fill": {"color": AZUL}, "gap": 80,
                       "data_labels": {"value": True, "num_format": "0%", "font": fonte}})
        lm = wb.add_chart({"type": "line"})
        lm.add_series({"name": "Meta", "categories": cat_m,
                       "values": self._fixo("N", n),
                       "line": {"color": AMARELO, "width": 2, "dash_type": "dash"}})
        ch.combine(lm)
        ch.set_title(tit("Conformidade de embarques por mês"))
        ch.set_y_axis({"num_format": "0%", "min": 0, "max": 1, "num_font": fonte,
                       "major_gridlines": {"visible": True, "line": {"color": BORDA}}, "line": {"none": True}})
        ch.set_x_axis({"num_font": fonte, "line": {"color": CINZA}})
        ch.set_legend({"position": "top", "font": fonte})
        ch.set_chartarea({"border": {"none": True}, "fill": {"color": BRANCO}})
        ch.set_size({"width": 8 * 58 - 8, "height": 14 * 20 - 4})
        ws.insert_chart("G25", ch, {"x_offset": 4, "y_offset": 2, "object_position": 3})
        # 3) Resultados por navio em ordem cronológica com LIE e LSE
        n = len(self.serie)
        cat_s = self._fixo("Q", n)
        ch = wb.add_chart({"type": "line", "name": "grfSerie"})
        ch.add_series({"name": "Resultado", "categories": cat_s,
                       "values": self._fixo("R", n),
                       "line": {"color": AZUL_CINZA, "width": 1.75},
                       "marker": {"type": "circle", "size": 5, "fill": {"color": AZUL}, "border": {"color": AZUL}}})
        ch.add_series({"name": "LIE (especificação)", "categories": cat_s,
                       "values": self._fixo("S", n),
                       "line": {"color": AZUL, "width": 1.25, "dash_type": "dash"}})
        ch.add_series({"name": "LSE (especificação)", "categories": cat_s,
                       "values": self._fixo("T", n),
                       "line": {"color": AZUL, "width": 1.25, "dash_type": "long_dash"}})
        ch.add_series({"name": "Fora", "categories": cat_s,
                       "values": self._fixo("U", n),
                       "line": {"none": True},
                       "marker": {"type": "circle", "size": 7, "fill": {"color": LARANJA}, "border": {"color": LARANJA}}})
        ch.show_na_as_empty_cell()
        ch.set_title(tit("Resultados por embarque (parâmetro selecionado)"))
        ch.set_x_axis({"num_font": {**fonte, "rotation": -45}, "line": {"color": CINZA}})
        ch.set_y_axis({"num_font": fonte, "major_gridlines": {"visible": True, "line": {"color": BORDA}},
                       "line": {"none": True}, "num_format": "#,##0.0##"})
        ch.set_legend({"position": "top", "font": fonte})
        ch.set_chartarea({"border": {"none": True}, "fill": {"color": BRANCO}})
        ch.set_size({"width": 8 * 58 - 8, "height": 14 * 20 - 4})
        ws.insert_chart("O25", ch, {"x_offset": 4, "y_offset": 2, "object_position": 3})
        # 4) Histograma com limites marcados
        ch = wb.add_chart({"type": "scatter", "name": "grfHist"})
        ch.add_series({"name": "Frequência", "categories": "=Calc!$AB$2:$AB$11", "values": "=Calc!$AC$2:$AC$11",
                       "marker": {"type": "none"},
                       "y_error_bars": {"type": "percentage", "value": 100, "direction": "minus", "end_style": 0,
                                        "line": {"color": AZUL_CINZA, "width": 20}}})
        ch.add_series({"name": "LIE (especificação)", "categories": "=Calc!$AE$2:$AE$3", "values": "=Calc!$AF$2:$AF$3",
                       "marker": {"type": "none"}, "line": {"color": AZUL, "width": 1.75, "dash_type": "dash"}})
        ch.add_series({"name": "LSE (especificação)", "categories": "=Calc!$AG$2:$AG$3", "values": "=Calc!$AH$2:$AH$3",
                       "marker": {"type": "none"}, "line": {"color": AZUL, "width": 1.75, "dash_type": "long_dash"}})
        ch.set_title(tit("Distribuição do parâmetro selecionado"))
        ch.set_x_axis({"num_font": fonte, "num_format": "#,##0.0##", "line": {"color": CINZA},
                       "major_gridlines": {"visible": False}})
        ch.set_y_axis({"name": "embarques", "name_font": fonte, "num_font": fonte, "min": 0,
                       "major_gridlines": {"visible": True, "line": {"color": BORDA}}, "line": {"none": True}})
        ch.set_legend({"position": "top", "font": fonte})
        ch.set_chartarea({"border": {"none": True}, "fill": {"color": BRANCO}})
        ch.set_size({"width": 8 * 58 - 8, "height": 14 * 20 - 4})
        ws.insert_chart("W25", ch, {"x_offset": 4, "y_offset": 2, "object_position": 3})

    # ---------------------------------------------------------- Estatísticas
    def aba_estatisticas(self):
        ws, f, R = self.ws["Estatísticas"], self.f, self.R
        ws.hide_gridlines(2)
        ws.set_column("A:A", 2)
        ws.set_column("B:B", 26)
        ws.set_column("C:C", 25)
        ws.set_column("D:M", 13)
        ws.set_column("N:N", 3)
        ws.set_column("O:S", 16)
        ws.write("B1", "Estatísticas por parâmetro", f["h1"])
        self.formula(ws, "B2", '"Filtros do Painel: "&' + dtxt("dIni") + '&" a "&' + dtxt("dFim") +
                     '&" | produto: "&fProduto&" | navios selecionados: "&kNavSel&" de "&kNavTot',
                     f["txt_suave"], "Filtros do Painel: " + fmt_data(min(d["Data"] for d in self.dEmb)) + " a "
                     + fmt_data(max(d["Data"] for d in self.dEmb)) + f" | produto: Todos | navios selecionados: "
                     f"{len({d['Navio'] for d in self.dEmb})} de {len({d['Navio'] for d in self.dEmb})}")
        cab = ["Parâmetro", "Unidade", "Nº de embarques com resultado", "Média", "Média ponderada pela massa",
               "Desvio padrão amostral", "Mínimo", "Máximo", "Resultados avaliados (com especificação)",
               "Resultados fora", "% fora", "Maior afastamento do limite"]
        ws.set_row(3, 42)
        for j, t in enumerate(cab):
            ws.write(3, 1 + j, t, f["cab"])
        est = R["estatisticas"]
        for k in range(12):
            r = 4 + k
            B = f"$B{r + 1}"
            p = self.params[k][0] if k < len(self.params) else None
            e = est.get(p) if p else None
            m = f'selFato*(fEmbarque[Parâmetro]={B})'
            self.formula(ws, f"B{r + 1}", f'IFERROR(INDEX(SORTBY(tbParametros[Parâmetro],tbParametros[Ordem]),{k + 1}),"")',
                         f["rotulo"], p or "")
            self.formula(ws, f"C{r + 1}", f'IF({B}="","",XLOOKUP({B},tbParametros[Parâmetro],tbParametros[Unidade],""))',
                         self.f["int"], self.params[k][2] if p else "")
            self.formula(ws, f"D{r + 1}", f'IF({B}="","",SUM({m}*(fEmbarque[Valor]<>"")))', f["int"],
                         e["n"] if e else "")
            vals_f = f'FILTER(fEmbarque[Valor],{m}*(fEmbarque[Valor]<>"")=1)'
            self.formula(ws, f"E{r + 1}", f'IF({B}="","",IF($D{r + 1}=0,"–",AVERAGE({vals_f})))', f["num_dp"],
                         (e["media"] if e["n"] else "–") if e else "")
            pond = ""
            if e:
                pond = "–" if p != ref.PARAM_UMIDADE else (R["umidade_ponderada"] if R["umidade_ponderada"] is not None
                                                            else "Sem massa")
            self.formula(ws, f"F{r + 1}", f'IF({B}="","",IF({B}<>cfgParamUmidade,"–",IF(kUmidPond="","Sem massa",kUmidPond)))',
                         f["num_dp"], pond)
            self.formula(ws, f"G{r + 1}", f'IF({B}="","",IF($D{r + 1}<2,"–",STDEV.S({vals_f})))', f["num_dp"],
                         (e["dp"] if e["dp"] is not None else "–") if e else "")
            self.formula(ws, f"H{r + 1}", f'IF({B}="","",IF($D{r + 1}=0,"–",MIN({vals_f})))', f["num_dp"],
                         (e["min"] if e["n"] else "–") if e else "")
            self.formula(ws, f"I{r + 1}", f'IF({B}="","",IF($D{r + 1}=0,"–",MAX({vals_f})))', f["num_dp"],
                         (e["max"] if e["n"] else "–") if e else "")
            n_av = sum(1 for x in self.fEmb if x["Parametro"] == p and x["Status"] in ("Dentro", "Fora")
                       and x["IdEmbarque"] in {d["IdEmbarque"] for d in R["sel"]}) if p else ""
            self.formula(ws, f"J{r + 1}", f'IF({B}="","",SUM({m}*((fEmbarque[Status]="Dentro")+(fEmbarque[Status]="Fora"))))',
                         f["int"], n_av)
            self.formula(ws, f"K{r + 1}", f'IF({B}="","",SUM({m}*(fEmbarque[Status]="Fora")))', f["int"],
                         e["fora"] if e else "")
            self.formula(ws, f"L{r + 1}", f'IF({B}="","",IF($J{r + 1}=0,"–",$K{r + 1}/$J{r + 1}))', f["pct"],
                         (e["pct_fora"] if e["pct_fora"] is not None else "–") if e else "")
            ma = ""
            if e:
                fo = [x for x in self.fEmb if x["Parametro"] == p and x["Status"] == "Fora"]
                ma = max((x["Afastamento"] for x in fo), key=abs) if fo else "–"
            self.formula(ws, f"M{r + 1}", f'IF({B}="","",IF($K{r + 1}=0,"–",LET(v_a,FILTER(fEmbarque[Afastamento],'
                                          f'{m}*(fEmbarque[Status]="Fora")=1),INDEX(v_a,MATCH(MAX(ABS(v_a)),ABS(v_a),0)))))',
                         f["afast"], ma)
        ws.conditional_format("K5:K16", {"type": "cell", "criteria": ">", "value": 0, "format": f["cf_fora"]})
        ws.conditional_format("L5:L16", {"type": "cell", "criteria": ">", "value": 0, "format": f["cf_fora"]})
        notas = [
            "Como ler: cada embarque contribui com um resultado por parâmetro (o valor do Farol, média do embarque).",
            "Média, desvio padrão (amostral, n−1), mínimo e máximo usam o valor como registrado; a classificação "
            "Dentro/Fora usa o valor arredondado (casas decimais da aba Config).",
            "Média ponderada (somente umidade) = Σ(massa × umidade) / Σ(massa); embarques com massa 0 ou vazia ficam "
            "fora e são avisados no resumo do Painel. Média simples de umidade não é usada como indicador.",
            "Afastamento = valor comparado − limite violado, na unidade do parâmetro (negativo: abaixo do LIE; positivo: "
            "acima do LSE).",
            "Cpk/Ppk não são exibidos: só devem ser calculados se solicitados, após avaliar estabilidade (carta de "
            "valores individuais) e normalidade. LIE/LSE são limites de especificação, não limites de controle.",
        ]
        for i, t in enumerate(notas):
            ws.write(17 + i, 1, t, f["txt_suave"])
        # Resultados fora (lista completa) e pendências
        ws.write("B24", "Resultados fora dos limites (lista completa, mais recentes primeiro)", f["h2"])
        cab_nc = ["Navio", "Parâmetro", "Data", "Valor comparado", "Unidade", "Limite violado", "Valor do limite",
                  "Afastamento", "Produto"]
        for j, t in enumerate(cab_nc):
            ws.write(24, 1 + j, t, f["cab"])
        self.spill(ws, 25, 1, 'IF(Calc!$AI$2=0,"Nenhum resultado fora dos limites no período selecionado.",'
                              'CHOOSECOLS(Calc!$AJ$2#,1,3,2,4,5,6,7,8,9))',
                   [[v[0], v[2], v[1]] + v[3:] for v in self.nc_vals]
                   or [["Nenhum resultado fora dos limites no período selecionado."]],
                   [None, None, f["data"], f["num_dp"], None, None, f["num_dp"], f["afast"], None])
        ws.write("O24", "Pendências (embarques em andamento ou com resultado faltando)", f["h2"])
        for j, t in enumerate(["Embarque", "Produto", "Situação", "Parâmetros sem resultado"]):
            ws.write(24, 14 + j, t, f["cab"])
        ws.set_column("R:R", 48)
        pend = []
        for d in sorted(R["sel"], key=lambda d: d["Data"], reverse=True):
            if d["StatusEmbarque"] in ("Pendente", "Em andamento"):
                faltam = [x["Parametro"] for x in self.fEmb if x["IdEmbarque"] == d["IdEmbarque"]
                          and x["Status"] == "Sem resultado"]
                pend.append([d["Embarque"], d["Produto"], d["StatusEmbarque"],
                             "Todos (embarque em andamento)" if d["StatusEmbarque"] == "Em andamento" else ", ".join(faltam)])
        self.spill(ws, 25, 14,
                   'LET(v_m,selEmb*((stEmb="Pendente")+(stEmb="Em andamento")),'
                   'v_e,FILTER(HSTACK(dEmbarque[Embarque],dEmbarque[Produto],dEmbarque[StatusEmbarque],dEmbarque[IdEmbarque],'
                   'dEmbarque[Data]),v_m=1),'
                   'v_f,BYROW(INDEX(v_e,0,4),LAMBDA(v_x,TEXTJOIN(", ",TRUE,FILTER(fEmbarque[Parâmetro],'
                   '(fEmbarque[IdEmbarque]=v_x)*(fEmbarque[Status]="Sem resultado"),"")))),'
                   'v_s,IF(INDEX(v_e,0,3)="Em andamento","Todos (embarque em andamento)",v_f),'
                   'IFERROR(SORTBY(HSTACK(CHOOSECOLS(v_e,1,2,3),v_s),INDEX(v_e,0,5),-1),'
                   '"Nenhuma pendência no período selecionado."))',
                   pend or [["Nenhuma pendência no período selecionado."]])
        ws.set_landscape()
        ws.set_paper(9)
        ws.fit_to_pages(1, 0)

    # ---------------------------------------------------------- Instruções
    def aba_instrucoes(self):
        ws, f = self.ws["Instruções"], self.f
        ws.hide_gridlines(2)
        ws.set_column("A:A", 2)
        ws.set_column("B:B", 34)
        ws.set_column("C:C", 70)
        ws.set_column("D:D", 46)
        ws.set_column("E:E", 26)
        ws.write("B1", "Instruções de uso (guia de uma página)", f["h1"])
        r = 2
        blocos = [
            ("1. Primeira utilização", [
                "Instalar as macros (uma vez, no arquivo .xlsx entregue): Alt+F11 > Arquivo > Importar arquivo > "
                "modPainel.bas. Clique duas vezes em EstaPastaDeTrabalho e cole o conteúdo de "
                "Colar_em_EstaPastaDeTrabalho.txt; clique duas vezes na planilha Painel e cole Colar_na_Planilha_Painel.txt. "
                "Feche o editor e use Arquivo > Salvar como > Pasta de Trabalho Habilitada para Macro (.xlsm).",
                "Salve o .xlsm em local confiável (definido pela TI) ou assine o projeto; ao abrir, clique em "
                "Habilitar Conteúdo para permitir as macros.",
                "Dados > Obter Dados > Opções de Consulta > Pasta de Trabalho Atual > Privacidade: marque 'Ignorar os "
                "níveis de privacidade'. Isso evita o erro 'Formula.Firewall' (o painel combina a aba Config com o "
                "SharePoint).",
                "No primeiro 'Atualizar dados', o Excel pede credenciais: escolha 'Conta organizacional', entre com sua "
                "conta da empresa e selecione o nível do site (endereço da aba Config).",
            ]),
            ("2. Como atualizar", [
                "Clique em 'Atualizar dados' no Painel. Na primeira vez, a macro cria as consultas do Power Query "
                "(código guardado na aba oculta M). Depois, atualiza as consultas, copia os resultados para as tabelas "
                "do painel, registra a data e hora e mostra quantos arquivos foram lidos, com erro, duplicados e ignorados.",
                "Faça isso a cada novo embarque e antes das reuniões de resultado. O painel só lê as planilhas: nada é "
                "alterado na pasta do SharePoint.",
                "A atualização exige o Excel para desktop. No Excel para a Web, os botões (VBA) e a atualização do Power "
                "Query com SharePoint não funcionam; a consulta ao painel e os filtros funcionam.",
            ]),
            ("3. Como usar os filtros", [
                "Data inicial e Data final (vazias = todo o histórico); Produto (lista); Navio (segmentação de seleção "
                "múltipla: Ctrl+clique); Parâmetro: escolhe o parâmetro dos gráficos de série e de distribuição.",
                "Todos os cartões, o resumo, os gráficos, a tabela de não conformes e a aba Estatísticas respondem aos "
                "filtros. 'Limpar filtros' volta ao padrão.",
            ]),
            ("4. Como trocar a pasta dos arquivos", [
                "Altere somente a aba Config: Origem = SharePoint, 'Endereço do site' (ex.: https://empresa.sharepoint.com/"
                "sites/site) e 'Biblioteca e pasta' (caminho dentro do site, separado por /). Depois clique em "
                "'Atualizar dados'.",
                "Para testar com arquivos no computador: Origem = Pasta local e informe a pasta. A pasta 'testes/"
                "pasta_teste' tem planilhas fictícias com todos os casos de borda.",
            ]),
            ("5. O que fazer quando um arquivo aparece no Log", [
                "Erro: leia o motivo. 'Aba ... não encontrada' ou 'Cabeçalho ... não encontrado' = planilha fora do modelo; "
                "corrija a planilha na origem ou ajuste a função de extração (item 8). 'Arquivo corrompido, aberto ou "
                "ilegível' = feche o arquivo, verifique se abre no Excel e atualize de novo.",
                "OK com aviso: a aba Farol tem um rótulo que não está na tabela de parâmetros (aba Config). Se for um "
                "parâmetro de especificação, inclua o rótulo em tbParametros.",
                "Duplicado: dois arquivos com o mesmo navio, produto e data de início. Só o modificado mais recentemente "
                "é contado; remova ou renomeie a cópia na origem.",
                "Ignorado: arquivo temporário (~$) ou formato diferente de .xlsx; não precisa de ação.",
            ]),
            ("6. Regras de classificação", [
                "Valor comparado = valor do Farol arredondado com as casas decimais da aba Config (0,5 sobe). "
                "Dentro: LIE ≤ valor ≤ LSE (igual ao limite é Dentro); limite unilateral compara só o limite existente.",
                "Sem especificação: parâmetro sem LIE e sem LSE (não entra na conformidade). Sem resultado: valor vazio "
                "(não entra no cálculo e aparece em Pendências).",
                "Embarque Conforme: todos os parâmetros com especificação Dentro. Não conforme: pelo menos um Fora. "
                "Em andamento: nenhum resultado. Pendente: nenhum Fora, mas algum resultado faltando. Em andamento e "
                "Pendente ficam fora do cálculo de conformidade.",
                "Duplicado: mesmo navio + produto + data de início em mais de um arquivo; conta-se uma vez.",
            ]),
            ("7. Problemas comuns", [
                "Formula.Firewall: faça o passo 1 (Ignorar os níveis de privacidade) e atualize de novo.",
                "Pasta '...' não encontrada: confira o caminho na aba Config (nomes da biblioteca e das pastas como "
                "aparecem no endereço do SharePoint, sem %20).",
                "Acesso negado: confirme que sua conta tem permissão de leitura na pasta; em Dados > Obter Dados > "
                "Configurações da Fonte de Dados, limpe a permissão e entre de novo com a conta organizacional.",
                "Gráficos ou cartões com #NOME?: o arquivo foi aberto em versão do Excel sem matrizes dinâmicas; use o "
                "Microsoft 365 para desktop.",
            ]),
            ("8. Manutenção", [
                "Responsável e substituto: aba Config (PENDENTE até a definição).",
                "Se o modelo da planilha de embarque mudar, ajuste somente a consulta fxExtrairEmbarque (Dados > Consultas "
                "e Conexões > Editar) e registre data e mudança na tabela de histórico da aba Config. A macro só cria "
                "consultas que não existem; ajustes feitos no Editor do Power Query são mantidos. Parâmetros novos ou "
                "rótulos diferentes: apenas a tabela tbParametros.",
                "O código das consultas e das macros também está no arquivo Codigo_M_e_VBA.txt.",
            ]),
        ]
        for tit, itens in blocos:
            ws.write(r, 1, tit, f["h2"])
            r += 1
            for t in itens:
                ws.merge_range(r, 1, r, 4, "• " + t, f["txt_wrap"])
                ws.set_row(r, 30 if len(t) > 130 else 15)
                r += 1
            r += 1
        ws.write(r, 1, "9. Indicadores: fórmula, fonte e período (regra R9)", f["h2"])
        r += 1
        for j, t in enumerate(["Indicador", "Fórmula", "Fonte", "Período"]):
            ws.write(r, 1 + j, t, f["cab"])
        r += 1
        ind = [
            ("Embarques avaliados", "Nº de embarques Conforme + Não conforme", "dEmbarque (aba Farol de cada planilha)",
             "Filtros do Painel (datas, produto, navios)"),
            ("Conformidade de embarques (%)", "Embarques Conforme ÷ embarques avaliados × 100", "dEmbarque",
             "Filtros do Painel"),
            ("Embarques não conformes", "Nº de embarques com ao menos um parâmetro Fora", "dEmbarque", "Filtros do Painel"),
            ("Resultados fora dos limites", "Nº de resultados (embarque × parâmetro) com status Fora", "fEmbarque",
             "Filtros do Painel"),
            ("Meta de conformidade", "Valor informado na aba Config; diferença = conformidade − meta (p.p.)", "Config",
             "—"),
            ("Linha de base", "Conformidade de todo o histórico da pasta, sem filtros", "dEmbarque", "Todo o histórico"),
            ("Pareto", "Nº de resultados Fora por parâmetro, em ordem decrescente, com % acumulado", "fEmbarque",
             "Filtros do Painel"),
            ("Conformidade por mês", "Conformidade (%) dos embarques do mês (data de início); até 12 meses", "dEmbarque",
             "Filtros do Painel"),
            ("Resultados por embarque", "Valor do parâmetro selecionado por embarque, em ordem cronológica (últimos 30), "
             "com LIE e LSE de cada embarque", "fEmbarque", "Filtros do Painel"),
            ("Distribuição", "Histograma de 10 classes do parâmetro selecionado; LIE e LSE do embarque mais recente",
             "fEmbarque", "Filtros do Painel"),
            ("Umidade média ponderada", "Σ(massa × umidade) ÷ Σ(massa); massa = carga (TMN) do Farol; massa 0 fica fora",
             "fEmbarque", "Filtros do Painel"),
            ("Estatísticas por parâmetro", "n, média, desvio padrão amostral, mínimo, máximo, nº e % fora, maior "
             "afastamento", "fEmbarque", "Filtros do Painel"),
        ]
        for linha in ind:
            for j, t in enumerate(linha):
                ws.write(r, 1 + j, t, f["txt_wrap"])
            ws.set_row(r, 26)
            r += 1
        ws.set_landscape()
        ws.set_paper(9)
        ws.fit_to_pages(1, 0)

    # ---------------------------------------------------------- pós-processamento do pacote
    def pos_processar(self):
        """Nada a pós-processar: o arquivo sai exatamente como o XlsxWriter grava."""
        return


def consultas_m(n_log, n_fato, n_emb):
    pasta = os.path.join(RAIZ, "m")

    def m(nome):
        return open(os.path.join(pasta, nome + ".m"), encoding="utf-8").read()
    return [
        {"nome": "fxCfg", "m": m("fxCfg"), "funcao": True},
        {"nome": "fxNum", "m": m("fxNum"), "funcao": True},
        {"nome": "fxData", "m": m("fxData"), "funcao": True},
        {"nome": "fxRotulo", "m": m("fxRotulo"), "funcao": True},
        {"nome": "tParametros", "m": m("tParametros")},
        {"nome": "fxExtrairEmbarque", "m": m("fxExtrairEmbarque"), "funcao": True},
        {"nome": "Arquivos", "m": m("Arquivos")},
        {"nome": "Leitura", "m": m("Leitura")},
        {"nome": "Log", "m": m("Log"), "tabela": "tbLog", "colunas": Painel.COLS_LOG, "linhas": n_log},
        {"nome": "fEmbarque", "m": m("fEmbarque"), "tabela": "fEmbarque", "colunas": Painel.COLS_FATO, "linhas": n_fato},
        {"nome": "dEmbarque", "m": m("dEmbarque"), "tabela": "dEmbarque", "colunas": Painel.COLS_EMB, "linhas": n_emb},
    ]


def exportar_vba(pasta):
    """Arquivos para importar/colar no Editor do VBA (ANSI/cp1252 e CRLF, como o VBA espera)."""
    os.makedirs(pasta, exist_ok=True)

    def grava(nome, texto):
        texto = texto.replace("\r\n", "\n").replace("\n", "\r\n")
        with open(os.path.join(pasta, nome), "wb") as f:
            f.write(texto.encode("cp1252"))
    grava("modPainel.bas", open(os.path.join(RAIZ, "vba", "modPainel.bas"), encoding="utf-8").read())
    grava("Colar_em_EstaPastaDeTrabalho.txt", open(os.path.join(RAIZ, "vba", "ThisWorkbook.cls"), encoding="utf-8").read())
    grava("Colar_na_Planilha_Painel.txt", CODIGO_PAINEL)


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--saida", required=True)
    ap.add_argument("--site")
    ap.add_argument("--pasta")
    ap.add_argument("--previa")
    ap.add_argument("--vba-dir", help="pasta onde gravar os arquivos de VBA para importar")
    ap.add_argument("--pasta-teste", default=os.path.join(RAIZ, "testes", "pasta_teste"))
    a = ap.parse_args()
    p = Painel(a.saida, a.site, a.pasta)
    p.construir(a.pasta_teste)
    print("gerado:", a.saida)
    if a.vba_dir:
        exportar_vba(a.vba_dir)
        print("VBA para importar:", a.vba_dir)
    if a.previa:
        q = Painel(a.previa, a.site, a.pasta, previa=True)
        q.construir(a.pasta_teste)
        print("prévia:", a.previa)


if __name__ == "__main__":
    main()
