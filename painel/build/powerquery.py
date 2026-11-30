"""Embute consultas do Power Query (DataMashup) em um .xlsx/.xlsm já gerado.

Formato baseado no MS-QDEFF e no modelo da biblioteca oficial
@microsoft/connected-workbooks (estendido para várias consultas):
  customXml/item1.xml  -> DataMashup (pacote com Formulas/Section1.m + metadados)
  xl/connections.xml   -> uma conexão OLE DB "Microsoft.Mashup" por consulta carregada
  xl/queryTables/*     -> liga cada tabela de destino à sua conexão
"""
import base64
import datetime as dt
import io
import re
import struct
import uuid
import zipfile
from xml.sax.saxutils import escape

# Bloco de "permission bindings" do modelo da Microsoft. Quando não confere com o
# pacote, o Excel apenas redefine as permissões para o padrão (comportamento documentado).
_BINDINGS_B64 = None  # preenchido por carregar_bindings()


def carregar_bindings(arquivo_b64):
    """Lê o bloco final (bindings) extraído do modelo da Microsoft (pq_bindings.b64)."""
    global _BINDINGS_B64
    with open(arquivo_b64, encoding="ascii") as f:
        _BINDINGS_B64 = f.read().strip()


def _pacote(section_m: str) -> bytes:
    buf = io.BytesIO()
    with zipfile.ZipFile(buf, "w", zipfile.ZIP_STORED) as z:
        z.writestr("[Content_Types].xml",
                   '﻿<?xml version="1.0" encoding="utf-8"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
                   '<Default Extension="xml" ContentType="text/xml" /><Default Extension="m" ContentType="application/x-ms-m" /></Types>')
        z.writestr("Config/Package.xml",
                   '﻿<?xml version="1.0" encoding="utf-8"?><Package xmlns:xsd="http://www.w3.org/2001/XMLSchema" '
                   'xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance"><Version>2.99.202.0</Version>'
                   '<MinVersion>2.21.0.0</MinVersion><Culture>pt-BR</Culture></Package>')
        z.writestr("Formulas/Section1.m", section_m)
    return buf.getvalue()


def _entradas(d):
    return "".join(f'<Entry Type="{k}" Value="{escape(v, {chr(34): "&quot;"})}"/>' for k, v in d)


def _metadados(consultas, agora):
    itens = ['<Item><ItemLocation><ItemType>AllFormulas</ItemType><ItemPath/></ItemLocation><StableEntries/></Item>']
    for q in consultas:
        comum = [("IsPrivate", "l0"), ("BufferNextRefresh", "l1"), ("NameUpdatedAfterFill", "l0"),
                 ("NavigationStepName", "sNavigation"), ("FillErrorCode", "sUnknown"),
                 ("FillLastUpdated", "d" + agora), ("FillStatus", "sComplete"), ("AddedToDataModel", "l0"),
                 ("FillToDataModelEnabled", "l0")]
        if q.get("tabela"):
            cols = "[" + ",".join('"' + c + '"' for c in q["colunas"]) + "]"
            ent = comum + [("FillEnabled", "l1"), ("FillObjectType", "sTable"), ("ResultType", "sTable"),
                           ("FillTarget", "s" + q["tabela"]), ("FilledCompleteResultToWorksheet", "l1"),
                           ("FillCount", f"l{q.get('linhas', 0)}"), ("FillErrorCount", "l0"),
                           ("FillColumnNames", "s" + cols)]
        else:
            ent = comum + [("FillEnabled", "l0"), ("FillObjectType", "sConnectionOnly"),
                           ("ResultType", "sFunction" if q.get("funcao") else "sTable")]
        itens.append(f'<Item><ItemLocation><ItemType>Formula</ItemType><ItemPath>Section1/{escape(q["nome"])}</ItemPath>'
                     f'</ItemLocation><StableEntries>{_entradas(ent)}</StableEntries></Item>')
    xml = ('﻿<?xml version="1.0" encoding="utf-8"?><LocalPackageMetadataFile xmlns:xsd="http://www.w3.org/2001/XMLSchema" '
           'xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance"><Items>' + "".join(itens) + "</Items></LocalPackageMetadataFile>")
    xb = xml.encode("utf-8")
    vazio = b"PK\x05\x06" + b"\x00" * 18          # zip vazio (conteúdo de metadados)
    return b"\x00\x00\x00\x00" + struct.pack("<i", len(xb)) + xb + struct.pack("<i", len(vazio)) + vazio


def montar_section(consultas):
    partes = ["section Section1;\r\n"]
    for q in consultas:
        corpo = q["m"].strip().replace("\r\n", "\n").replace("\n", "\r\n")
        partes.append(f"\r\nshared {q['nome']} = \r\n{corpo};\r\n")
    return "".join(partes)


def datamashup(consultas):
    agora = dt.datetime.now(dt.timezone.utc).strftime("%Y-%m-%dT%H:%M:%S.0000000Z")
    pacote = _pacote(montar_section(consultas))
    perm = ('﻿<?xml version="1.0" encoding="utf-8"?><PermissionList xmlns:xsd="http://www.w3.org/2001/XMLSchema" '
            'xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance"><CanEvaluateFuturePackages>false</CanEvaluateFuturePackages>'
            '<FirewallEnabled>true</FirewallEnabled></PermissionList>').encode("utf-8")
    meta = _metadados(consultas, agora)
    fim = base64.b64decode(_BINDINGS_B64)
    binario = (b"\x00\x00\x00\x00" + struct.pack("<i", len(pacote)) + pacote + struct.pack("<i", len(perm)) + perm
               + struct.pack("<i", len(meta)) + meta + fim)
    xml = ('<?xml version="1.0" encoding="utf-16"?><DataMashup xmlns="http://schemas.microsoft.com/DataMashup">'
           + base64.b64encode(binario).decode() + "</DataMashup>")
    return xml.encode("utf-16")  # com BOM, como o Excel grava


def _guid():
    return "{" + str(uuid.uuid4()).upper() + "}"


def injetar(caminho, consultas):
    """consultas: lista de dicts {nome, m, tabela?, colunas?, funcao?}. Altera o arquivo no lugar."""
    with zipfile.ZipFile(caminho) as z:
        arquivos = {n: z.read(n) for n in z.namelist()}

    carregadas = [q for q in consultas if q.get("tabela")]
    # --- tabelas de destino: localizar o XML de cada tabela pelo nome
    mapa = {}
    for n, b in arquivos.items():
        if re.match(r"xl/tables/table\d+\.xml$", n):
            nome = re.search(r'displayName="([^"]+)"', b.decode()).group(1)
            mapa[nome] = n
    conexoes = []
    for i, q in enumerate(carregadas, start=1):
        tnome = mapa[q["tabela"]]
        x = arquivos[tnome].decode()
        x = x.replace("<table ", '<table tableType="queryTable" ', 1) if 'tableType=' not in x else x
        k = [0]

        def _col(m):
            k[0] += 1
            return m.group(0).replace("<tableColumn ", f'<tableColumn queryTableFieldId="{k[0]}" ', 1)
        x = re.sub(r"<tableColumn [^>]*?/?>", _col, x)
        arquivos[tnome] = x.encode()
        num = re.search(r"table(\d+)\.xml", tnome).group(1)
        qt = f"xl/queryTables/queryTable{i}.xml"
        campos = "".join(f'<queryTableField id="{j}" name="{escape(c, {chr(34): "&quot;"})}" tableColumnId="{j}"/>'
                         for j, c in enumerate(q["colunas"], start=1))
        arquivos[qt] = (
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
            '<queryTable xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" '
            f'name="ExternalData_{i}" connectionId="{i}" autoFormatId="16" applyNumberFormats="0" '
            'applyBorderFormats="0" applyFontFormats="0" applyPatternFormats="0" applyAlignmentFormats="0" '
            'applyWidthHeightFormats="0">'
            f'<queryTableRefresh nextId="{len(q["colunas"]) + 1}"><queryTableFields count="{len(q["colunas"])}">'
            f'{campos}</queryTableFields></queryTableRefresh></queryTable>').encode()
        arquivos[f"xl/tables/_rels/table{num}.xml.rels"] = (
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
            '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
            f'<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/queryTable" '
            f'Target="../queryTables/queryTable{i}.xml"/></Relationships>').encode()
        conexoes.append(
            f'<connection id="{i}" xr16:uid="{_guid()}" keepAlive="1" name="Consulta - {escape(q["nome"])}" '
            f'description="Conexão com a consulta \'{escape(q["nome"])}\' na pasta de trabalho." type="5" '
            'refreshedVersion="8" background="0" saveData="1">'
            f'<dbPr connection="Provider=Microsoft.Mashup.OleDb.1;Data Source=$Workbook$;Location=&quot;{escape(q["nome"])}&quot;;'
            f'Extended Properties=&quot;&quot;" command="SELECT * FROM [{escape(q["nome"])}]"/></connection>')

    arquivos["xl/connections.xml"] = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
        '<connections xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" '
        'xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" mc:Ignorable="xr16" '
        'xmlns:xr16="http://schemas.microsoft.com/office/spreadsheetml/2017/revision16">'
        + "".join(conexoes) + "</connections>").encode()

    # --- customXml com o DataMashup
    arquivos["customXml/item1.xml"] = datamashup(consultas)
    item_id = _guid()
    arquivos["customXml/itemProps1.xml"] = (
        '<?xml version="1.0" encoding="UTF-8" standalone="no"?>\n'
        f'<ds:datastoreItem ds:itemID="{item_id}" xmlns:ds="http://schemas.openxmlformats.org/officeDocument/2006/customXml">'
        '<ds:schemaRefs><ds:schemaRef ds:uri="http://schemas.microsoft.com/DataMashup"/></ds:schemaRefs></ds:datastoreItem>').encode()
    arquivos["customXml/_rels/item1.xml.rels"] = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/customXmlProps" '
        'Target="itemProps1.xml"/></Relationships>').encode()

    # --- relações do workbook
    rels = arquivos["xl/_rels/workbook.xml.rels"].decode()
    ids = [int(x) for x in re.findall(r'Id="rId(\d+)"', rels)]
    n1, n2 = max(ids) + 1, max(ids) + 2
    rels = rels.replace("</Relationships>",
                        f'<Relationship Id="rId{n1}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/connections" Target="connections.xml"/>'
                        f'<Relationship Id="rId{n2}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/customXml" Target="../customXml/item1.xml"/>'
                        "</Relationships>")
    arquivos["xl/_rels/workbook.xml.rels"] = rels.encode()

    # --- tipos de conteúdo
    ct = arquivos["[Content_Types].xml"].decode()
    extra = ('<Override PartName="/xl/connections.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.connections+xml"/>'
             '<Override PartName="/customXml/itemProps1.xml" ContentType="application/vnd.openxmlformats-officedocument.customXmlProperties+xml"/>')
    for i in range(1, len(carregadas) + 1):
        extra += (f'<Override PartName="/xl/queryTables/queryTable{i}.xml" '
                  'ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.queryTable+xml"/>')
    arquivos["[Content_Types].xml"] = ct.replace("</Types>", extra + "</Types>").encode()

    # --- regrava o pacote (mesma ordem, [Content_Types].xml primeiro)
    ordem = ["[Content_Types].xml"] + [n for n in arquivos if n != "[Content_Types].xml"]
    with zipfile.ZipFile(caminho, "w", zipfile.ZIP_DEFLATED) as z:
        for n in ordem:
            z.writestr(n, arquivos[n])
