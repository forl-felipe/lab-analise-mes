"""Gera um vbaProject.bin (MS-OVBA) a partir do código-fonte dos módulos.

O projeto é gravado sem cache compilado (_VBA_PROJECT com versão 0xFFFF, como
manda a especificação MS-OVBA 2.3.4.1); o Excel recompila o código-fonte ao abrir.
O contêiner OLE (CFB) é montado pelo pacote npm "cfb" (script cfb_write.js).
"""
import base64
import json
import os
import subprocess
import uuid

CODEPAGE = "cp1252"


# ---------------------------------------------------------------- compressão
def _compress_chunk(chunk: bytes) -> bytes:
    out = bytearray()
    n = len(chunk)
    index = {}
    i = 0
    while i < n:
        flag_pos = len(out)
        out.append(0)
        flag = 0
        for bit in range(8):
            if i >= n:
                break
            best_len, best_off = 0, 0
            if i > 0 and i + 3 <= n:
                bitcount = max((i - 1).bit_length(), 4)
                max_len = (0xFFFF >> bitcount) + 3
                for j in reversed(index.get(chunk[i:i + 3], [])):
                    length = 0
                    lim = min(max_len, n - i)
                    while length < lim and chunk[j + length] == chunk[i + length]:
                        length += 1
                    if length > best_len:
                        best_len, best_off = length, i - j
                        if length == lim:
                            break
            if best_len >= 3:
                bitcount = max((i - 1).bit_length(), 4)
                token = ((best_off - 1) << (16 - bitcount)) | (best_len - 3)
                out += token.to_bytes(2, "little")
                flag |= 1 << bit
                step = best_len
            else:
                out.append(chunk[i])
                step = 1
            for k in range(i, i + step):
                if k + 3 <= n:
                    index.setdefault(chunk[k:k + 3], []).append(k)
            i += step
        out[flag_pos] = flag
    return bytes(out)


def compress(data: bytes) -> bytes:
    """Compressão MS-OVBA 2.4.1 (CompressedContainer)."""
    out = bytearray([0x01])
    for p in range(0, len(data), 4096):
        chunk = data[p:p + 4096]
        comp = _compress_chunk(chunk)
        if len(comp) <= 4096:
            out += (0xB000 | (len(comp) + 2 - 3)).to_bytes(2, "little") + comp
        else:
            assert len(chunk) == 4096, "bloco sem compressão precisa ter 4096 bytes"
            out += (0x3000 | (4096 + 2 - 3)).to_bytes(2, "little") + chunk
    return bytes(out)


# ---------------------------------------------------------------- criptografia (CMG/DPB/GC)
def _encrypt(data: bytes, project_key: int, seed: int) -> str:
    """Data Encryption, MS-OVBA 2.4.3.2 (ofuscação usada em CMG, DPB e GC)."""
    version = 2
    out = bytearray([seed, seed ^ version, seed ^ project_key])
    unenc1, enc1, enc2 = project_key, seed ^ project_key, seed ^ version
    ignored = (seed & 6) // 2
    for _ in range(ignored):
        temp = 0x07
        b = temp ^ ((enc2 + unenc1) & 0xFF)
        out.append(b)
        enc2, enc1, unenc1 = enc1, b, temp
    for byte in len(data).to_bytes(4, "little") + data:
        b = byte ^ ((enc2 + unenc1) & 0xFF)
        out.append(b)
        enc2, enc1, unenc1 = enc1, b, byte
    return out.hex().upper()


# ---------------------------------------------------------------- registros do stream "dir"
def _rec(rid: int, payload: bytes) -> bytes:
    return rid.to_bytes(2, "little") + len(payload).to_bytes(4, "little") + payload


def _u16(s: str) -> bytes:
    return s.encode("utf-16-le")


def _mb(s: str) -> bytes:
    return s.encode(CODEPAGE)


def _dir_stream(modules):
    d = bytearray()
    d += _rec(0x0001, (1).to_bytes(4, "little"))              # SysKind = Win32
    d += _rec(0x0002, (0x0409).to_bytes(4, "little"))         # LCID
    d += _rec(0x0014, (0x0409).to_bytes(4, "little"))         # LCIDINVOKE
    d += _rec(0x0003, (1252).to_bytes(2, "little"))           # CodePage
    d += _rec(0x0004, _mb("VBAProject"))                       # Name
    d += _rec(0x0005, b"") + _rec(0x0040, b"")                 # DocString
    d += _rec(0x0006, b"") + _rec(0x003D, b"")                 # HelpFilePath
    d += _rec(0x0007, (0).to_bytes(4, "little"))              # HelpContext
    d += _rec(0x0008, (0).to_bytes(4, "little"))              # LibFlags
    d += (0x0009).to_bytes(2, "little") + (4).to_bytes(4, "little") + \
        (0x5A0F8F6B).to_bytes(4, "little") + (0x0011).to_bytes(2, "little")  # Version
    d += _rec(0x000C, b"") + _rec(0x003C, b"")                 # Constants
    # Referência: OLE Automation (stdole)
    nome = "stdole"
    d += _rec(0x0016, _mb(nome)) + _rec(0x003E, _u16(nome))
    libid = _mb("*\\G{00020430-0000-0000-C000-000000000046}#2.0#0#C:\\Windows\\System32\\stdole2.tlb#OLE Automation")
    reg = len(libid).to_bytes(4, "little") + libid + (0).to_bytes(4, "little") + (0).to_bytes(2, "little")
    d += _rec(0x000D, reg)
    # Módulos
    d += _rec(0x000F, len(modules).to_bytes(2, "little"))
    d += _rec(0x0013, (0xFFFF).to_bytes(2, "little"))
    for m in modules:
        d += _rec(0x0019, _mb(m["name"]))
        d += _rec(0x0047, _u16(m["name"]))
        d += _rec(0x001A, _mb(m["name"])) + _rec(0x0032, _u16(m["name"]))
        d += _rec(0x001C, b"") + _rec(0x0048, b"")
        d += _rec(0x0031, (0).to_bytes(4, "little"))          # TextOffset = 0 (sem cache)
        d += _rec(0x001E, (0).to_bytes(4, "little"))
        d += _rec(0x002C, (0xFFFF).to_bytes(2, "little"))
        d += _rec(0x0021 if m["type"] == "std" else 0x0022, b"")
        d += (0x002B).to_bytes(2, "little") + (0).to_bytes(4, "little")
    d += (0x0010).to_bytes(2, "little") + (0).to_bytes(4, "little")
    return bytes(d)


DOC_ATTRS = (
    'Attribute VB_Name = "{name}"\r\n'
    'Attribute VB_Base = "0{{{clsid}}}"\r\n'
    "Attribute VB_GlobalNameSpace = False\r\n"
    "Attribute VB_Creatable = False\r\n"
    "Attribute VB_PredeclaredId = True\r\n"
    "Attribute VB_Exposed = True\r\n"
    "Attribute VB_TemplateDerived = False\r\n"
    "Attribute VB_Customizable = True\r\n"
)


def build_vba_project(out_path, std_modules, workbook_code, sheet_codenames, cfb_script):
    """std_modules: {nome: código com 'Attribute VB_Name'}; workbook_code: código do ThisWorkbook;
    sheet_codenames: {codinome da planilha: código do módulo da planilha ('' = vazio)}."""
    modules = [{"name": "ThisWorkbook", "type": "doc",
                "code": DOC_ATTRS.format(name="ThisWorkbook", clsid="00020819-0000-0000-C000-000000000046")
                + workbook_code}]
    for s, cod in sheet_codenames.items():
        modules.append({"name": s, "type": "doc",
                        "code": DOC_ATTRS.format(name=s, clsid="00020820-0000-0000-C000-000000000046") + cod})
    for name, code in std_modules.items():
        modules.append({"name": name, "type": "std", "code": code})
    for m in modules:
        m["code"] = m["code"].replace("\r\n", "\n").replace("\n", "\r\n")
        if not m["code"].endswith("\r\n"):
            m["code"] += "\r\n"

    project_id = "{" + str(uuid.uuid5(uuid.NAMESPACE_URL, "painel-qualidade-embarques")).upper() + "}"
    key = sum(project_id.encode("ascii")) & 0xFF
    lines = [f'ID="{project_id}"']
    for m in modules:
        if m["type"] == "doc":
            lines.append(f"Document={m['name']}/&H00000000")
        else:
            lines.append(f"Module={m['name']}")
    lines += ['Name="VBAProject"', 'HelpContextID="0"', 'VersionCompatible32="393222000"',
              f'CMG="{_encrypt(bytes(4), key, 0x05)}"',
              f'DPB="{_encrypt(bytes(1), key, 0x0B)}"',
              f'GC="{_encrypt(bytes([0xFF]), key, 0x0F)}"',
              "", "[Host Extender Info]",
              "&H00000001={3832D640-CF90-11CF-8E43-00A0C911005A};VBE;&H00000000",
              "", "[Workspace]"]
    lines += [f"{m['name']}=0, 0, 0, 0, C" for m in modules]
    project = ("\r\n".join(lines) + "\r\n").encode(CODEPAGE)
    wm = b"".join(_mb(m["name"]) + b"\x00" + _u16(m["name"]) + b"\x00\x00" for m in modules) + b"\x00\x00"

    streams = {
        "PROJECT": project,
        "PROJECTwm": wm,
        "VBA/_VBA_PROJECT": bytes([0xCC, 0x61, 0xFF, 0xFF, 0x00, 0x00, 0x00]),
        "VBA/dir": compress(_dir_stream(modules)),
    }
    for m in modules:
        streams["VBA/" + m["name"]] = compress(m["code"].encode(CODEPAGE))
    payload = {k: base64.b64encode(v).decode() for k, v in streams.items()}
    subprocess.run(["node", cfb_script, out_path], input=json.dumps(payload).encode(), check=True)
    return out_path
