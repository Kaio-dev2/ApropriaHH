"""Descobre arquivos, interpreta a aba Dados e devolve um registro por lançamento."""

import os
import re
import unicodedata
from datetime import date, datetime

import openpyxl
from classificador import classificar

RE_DATA_NOME = re.compile("(\\d{2})[-.](\\d{2})[-.](\\d{2,4})")
PAD_SEMANA = re.compile("semana\\s*0?(\\d{1,2})\\s*[-_ ]?\\s*(\\d{4})", re.I)


def extrair_data_nome(nome):
    """Extrai a data do nome do arquivo (dd-mm-aaaa, dd.mm.aaaa, dd-mm-aa, dd.mm.aa).
    Retorna date ou None."""
    m = RE_DATA_NOME.search(nome)
    if not m:
        return None
    d, mo, y = m.groups()
    y = int(y)
    if y < 100:
        y += 2000
    try:
        return date(y, int(mo), int(d))
    except ValueError:
        return None


def rotulo_arquivo(nome):
    """Parte do nome antes da data, para rotulo/cliente de arquivo."""
    m = RE_DATA_NOME.search(nome)
    base = nome[: m.start()] if m else nome
    base = base.strip(" .-_")
    if not base:
        base = os.path.splitext(nome)[0]
    return base


def sem_acento(s):
    return "".join(
        c for c in unicodedata.normalize("NFD", s) if unicodedata.category(c) != "Mn"
    )


def texto(v):
    if v is None:
        return ""
    if isinstance(v, float) and v.is_integer():
        return str(int(v))
    return str(v).strip()


def numero(v):
    if v is None:
        return 0.0
    if isinstance(v, (int, float)):
        return float(v)
    try:
        return float(str(v).strip().replace(",", "."))
    except ValueError:
        return 0.0


def normaliza_ot(v):
    """OT sempre como texto limpo: '436.' e '436.0' viram '436'; vazio vira N/A."""
    s = texto(v).strip().rstrip(". ").strip()
    m = re.fullmatch("(\\d+)\\.0+", s)
    if m:
        s = m.group(1)
    return s or "N/A"


def data_iso(d):
    iso = d.isocalendar()
    return f"{iso[1]:02d}-{iso[0]}"


def semana_da_pasta(caminho):
    m = PAD_SEMANA.search(caminho)
    if m:
        return f"{int(m.group(1)):02d}-{m.group(2)}"
    return ""


def br(v):
    return f"{v:,.2f}".replace(",", "X").replace(".", ",").replace("X", ".")


def parse_data(s):
    return datetime.strptime(s.strip(), "%d-%m-%Y").date()


def parse_mes(s):
    """Aceita 2026-12 ou 12-2026."""
    p = re.split("[-/]", s.strip())
    if len(p[0]) == 4:
        ano, mes = int(p[0]), int(p[1])
    else:
        ano, mes = int(p[1]), int(p[0])
    de = date(ano, mes, 1)
    ate = date(ano + (1 if mes == 12 else 0), (mes % 12) + 1, 1)
    from datetime import timedelta

    return (de, (ate - timedelta(days=1)), f"{ano:04d}-{mes:02d}")


def achar_arquivos(raiz, de, ate, cliente=None):
    """Varre a raiz recursivamente e seleciona pelo periodo (data do nome).
    Aceita qualquer .xlsx cujo nome tenha data; o filtro por cliente fica para depois da leitura."""
    achados = []
    for dp, dn, fn in os.walk(raiz):
        dn[:] = [d for d in dn if not (d.startswith("."))]
        for f in fn:
            if f.startswith("~$") or not f.lower().endswith(".xlsx"):
                continue
            d = extrair_data_nome(f)
            if d is None:
                continue
            if not (de <= d <= ate):
                continue
            rel = os.path.join(os.path.relpath(dp, raiz), f)
            try:
                mtime = os.path.getmtime(os.path.join(dp, f))
            except OSError:
                mtime = 0
            achados.append(
                dict(
                    caminho=os.path.join(dp, f),
                    rel=rel,
                    pasta=os.path.relpath(dp, raiz),
                    arquivo=f,
                    data_nome=d,
                    cli_nome=rotulo_arquivo(f),
                    mtime=mtime,
                )
            )
    achados.sort(key=(lambda a: (a["data_nome"], a["cli_nome"].lower(), (-a["mtime"]))))
    return achados


NS_MAIN = "{http://schemas.openxmlformats.org/spreadsheetml/2006/main}"


def _ler_arquivo_xml(item):
    """Leitura rapida da aba Dados direto do XML do .xlsx (sem carregar estilos)."""
    import xml.etree.ElementTree as ET
    import zipfile
    from datetime import timedelta

    NS = "{http://schemas.openxmlformats.org/spreadsheetml/2006/main}"
    with zipfile.ZipFile(item["caminho"]) as z:
        nomes = set(z.namelist())
        wbx = z.read("xl/workbook.xml").decode("utf-8", "replace")
        rels = z.read("xl/_rels/workbook.xml.rels").decode("utf-8", "replace")
        rid = None
        for tag in re.findall(r"<(?:[a-zA-Z0-9_]+:)?sheet\b[^>]*>", wbx):
            nm = re.search(r'\bname="([^"]*)"', tag)
            if not nm or nm.group(1) != "Dados":
                continue
            rr = re.search(r'\br:id="([^"]*)"', tag)
            if rr:
                rid = rr.group(1)
            break
        if not rid:
            raise ValueError("aba Dados nao encontrada")
        tgt = None
        for tag in re.findall(r"<Relationship\b[^>]*>", rels):
            if f'Id="{rid}"' not in tag:
                continue
            tt = re.search(r'\bTarget="([^"]*)"', tag)
            if tt:
                tgt = tt.group(1)
            break
        if not tgt:
            raise ValueError("aba Dados nao encontrada")
        tgt = tgt.lstrip("/")
        if not tgt.startswith("xl/"):
            tgt = "xl/" + tgt
        shared = []
        if "xl/sharedStrings.xml" in nomes:
            raiz_s = ET.fromstring(z.read("xl/sharedStrings.xml"))
            for si in raiz_s:
                shared.append("".join((t.text or "") for t in si.iter(NS + "t")))
        raiz = ET.fromstring(z.read(tgt))
        sd = raiz.find(NS + "sheetData")
        if sd is None:
            raise ValueError("aba Dados sem dados")
        rows = {}
        maxr = 0
        for row in sd:
            rn = int(row.get("r", "0"))
            if rn > maxr:
                maxr = rn
            dic = {}
            for c in row:
                ref = c.get("r", "")
                col = 0
                for ch in ref:
                    if ch.isalpha():
                        col = col * 26 + (ord(ch.upper()) - 64)
                    else:
                        break
                if col < 1 or col > 7:
                    continue
                t = c.get("t")
                if t == "s":
                    ve = c.find(NS + "v")
                    idx = int(ve.text) if (ve is not None and ve.text) else 0
                    dic[col - 1] = shared[idx] if 0 <= idx < len(shared) else None
                elif t == "inlineStr":
                    is_ = c.find(NS + "is")
                    dic[col - 1] = (
                        "".join((t.text or "") for t in is_.iter(NS + "t"))
                        if is_ is not None
                        else None
                    )
                elif t == "str":
                    ve = c.find(NS + "v")
                    dic[col - 1] = ve.text if (ve is not None) else None
                elif t == "b":
                    ve = c.find(NS + "v")
                    dic[col - 1] = ve is not None and ve.text == "1"
                elif t == "e":
                    ve = c.find(NS + "v")
                    dic[col - 1] = None
                else:
                    ve = c.find(NS + "v")
                    if ve is None or not ve.text:
                        dic[col - 1] = None
                    else:
                        try:
                            dic[col - 1] = float(ve.text)
                        except ValueError:
                            dic[col - 1] = ve.text
            if rn:
                rows[rn] = dic

    def cel(r, i):
        return rows.get(r, {}).get(i)

    g1 = cel(1, 6)
    g2 = cel(2, 6)
    setor = texto(g2).upper()
    if not setor:
        setor = item["cli_nome"].upper()
    data = item["data_nome"]
    g1_data = None
    if isinstance(g1, (int, float)) and 20000 <= g1 <= 80000:
        base = datetime(1904, 1, 1) if 'date1904="1"' in wbx else datetime(1899, 12, 30)
        try:
            g1_data = (base + timedelta(days=float(g1))).date()
        except (OverflowError, ValueError):
            g1_data = None
    elif isinstance(g1, str):
        # tenta parsear data string
        try:
            g1_data = datetime.strptime(g1.strip(), "%d/%m/%Y").date()
        except ValueError:
            try:
                g1_data = datetime.strptime(g1.strip(), "%Y-%m-%d").date()
            except ValueError:
                g1_data = None
    linhas = []
    # G1 e G2 descrevem o arquivo. A linha 3 contém os títulos e a 4 inicia os lançamentos.
    for rn in range(4, maxr + 1):
        r = rows.get(rn)
        if not r:
            continue
        nome = texto(r.get(0))
        if not nome or nome == "0":
            continue
        cdo = texto(r.get(3))
        ot = normaliza_ot(r.get(2))
        desc = texto(r.get(4))
        if desc == "0":
            desc = ""
        hhn = numero(r.get(5))
        hhe = numero(r.get(6))
        status = classificar(cdo, desc)
        linhas.append(
            dict(
                setor=setor,
                data=data,
                arquivo=item["arquivo"],
                pasta=item["pasta"],
                nome=nome,
                matr=texto(r.get(1)),
                ot=ot,
                cdo=cdo or "(sem CDO)",
                desc=desc,
                hhn=hhn,
                hhe=hhe,
                status=status,
            )
        )
    return dict(data=data, setor=setor, linhas=linhas, g1_data=g1_data)


def ler_arquivo(item):
    """Le a aba Dados (rapido; cai para openpyxl se o XML nao for o esperado)."""
    try:
        return _ler_arquivo_xml(item)
    except Exception:
        return _ler_arquivo_openpyxl(item)


def _ler_arquivo_openpyxl(item):
    """Le a aba Dados de um arquivo XLSX. Retorna info + linhas."""
    wb = openpyxl.load_workbook(item["caminho"], read_only=True, data_only=True)
    if "Dados" not in wb.sheetnames:
        wb.close()
        raise ValueError("aba Dados nao encontrada")
    ws = wb["Dados"]
    it = ws.iter_rows(values_only=True)

    def cel(r, i):
        if len(r) > i:
            return r[i]

    h1 = next(it, ())
    g1 = cel(h1, 6)
    h2 = next(it, ())
    g2 = cel(h2, 6)
    next(it, ())
    setor = texto(g2).upper()
    if not setor:
        setor = item["cli_nome"].upper()
    data = item["data_nome"]
    if isinstance(g1, datetime):
        g1_data = g1.date()
    elif isinstance(g1, date):
        g1_data = g1
    else:
        g1_data = None
    linhas = []
    for r in it:
        r = list(r) + ([None] * 7)
        nome = texto(r[0])
        if not nome or nome == "0":
            continue
        cdo = texto(r[3])
        ot = normaliza_ot(r[2])
        desc = texto(r[4])
        if desc == "0":
            desc = ""
        hhn, hhe = numero(r[5]), numero(r[6])
        status = classificar(cdo, desc)
        linhas.append(
            dict(
                setor=setor,
                data=data,
                arquivo=item["arquivo"],
                pasta=item["pasta"],
                nome=nome,
                matr=texto(r[1]),
                ot=ot,
                cdo=(cdo or "(sem CDO)"),
                desc=desc,
                hhn=hhn,
                hhe=hhe,
                status=status,
            )
        )
    wb.close()
    return dict(data=data, setor=setor, linhas=linhas, g1_data=g1_data)
