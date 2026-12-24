"""Consolida lançamentos diários da aba Dados e exporta resumos para Excel e Power BI."""

import argparse
import os
import sys
from collections import defaultdict
from datetime import date

import xlsxwriter
from exportador_powerbi import exportar
from leitor_excel import (
    achar_arquivos,
    br,
    data_iso,
    ler_arquivo,
    parse_data,
    parse_mes,
    sem_acento,
    semana_da_pasta,
)

RAIZ_PADRAO = "exemplos"
NAVY = "#1F3864"
BLUE = "#2E75B6"
LBLUE = "#DDEBF7"
TEAL = "#31859C"
GREEN = "#548235"
ORANGE = "#C55A11"
GRAY = "#595959"
LGRAY = "#F2F2F2"
BORDER = "#BFBFBF"
WHITE = "#FFFFFF"


def main():
    ap = argparse.ArgumentParser(
        description="Consolidado de apropriacoes de horas por periodo."
    )
    ap.add_argument("--raiz", default=RAIZ_PADRAO, help="pasta geral (varre subpastas)")
    ap.add_argument("--mes", help="mes no formato AAAA-MM (ex.: 2026-12)")
    ap.add_argument("--de", help="data inicial DD-MM-AAAA")
    ap.add_argument("--ate", help="data final DD-MM-AAAA")
    ap.add_argument("--cliente", help="filtra um cliente (ex.: Aurora)")
    ap.add_argument("--saida", help="arquivo .xlsx de saida")
    ap.add_argument(
        "--sem-cache",
        action="store_true",
        help="nao reutiliza arquivos ja lidos (reprocessa tudo)",
    )
    ap.add_argument(
        "--limpar-cache", action="store_true", help="apaga o cache de leitura e sai"
    )
    a = ap.parse_args()
    if a.de and a.ate:
        de, ate = parse_data(a.de), parse_data(a.ate)
        rotulo = f"{de:%d-%m-%Y} a {ate:%d-%m-%Y}"
    elif a.mes:
        de, ate, rotulo = parse_mes(a.mes)
    else:
        hoje = date.today()
        de, ate, rotulo = parse_mes(f"{hoje.year}-{hoje.month:02d}")
    saida = a.saida or f"relatorio_{rotulo}.xlsx"
    if os.path.splitext(saida)[1].lower() != ".xlsx":
        saida += ".xlsx"
    pasta_saida = os.path.dirname(os.path.abspath(saida)) or "."
    if not os.path.isdir(pasta_saida):
        sys.exit(f"A pasta de saida nao existe: {pasta_saida}")

    def _bloqueado(caminho):
        if not os.path.exists(caminho):
            return False
        try:
            with open(caminho, "r+b"):
                pass
            return False
        except PermissionError:
            return True
        except OSError:
            return False

    if _bloqueado(saida):
        base_n, ext = os.path.splitext(saida)
        k = 2
        while _bloqueado(f"{base_n} ({k}){ext}") or os.path.exists(
            f"{base_n} ({k}){ext}"
        ):
            k += 1
        novo = f"{base_n} ({k}){ext}"
        print(f"aviso: {saida} esta aberto/bloqueado; salvando em {novo}", flush=True)
        saida = novo
    cache_path = os.path.join(a.raiz, ".apropriahh_cache.json")
    usar_cache = not a.sem_cache
    if a.limpar_cache:
        try:
            if os.path.exists(cache_path):
                os.remove(cache_path)
                print("cache removido:", cache_path, flush=True)
            else:
                print("sem cache para remover", flush=True)
        except Exception as e:
            print("erro ao remover cache:", e, flush=True)
        sys.exit(0)
    cache = {}
    cache_dirty = False
    if usar_cache and os.path.exists(cache_path):
        try:
            import json as _json

            with open(cache_path, "r", encoding="utf-8") as _f:
                cache = _json.load(_f).get("files", {}) or {}
            print(f"cache: {len(cache)} arquivos em cache", flush=True)
        except Exception as e:
            print("aviso: cache ilegivel, ignorando:", e, flush=True)
            cache = {}
    print(f"pasta: {a.raiz}")
    print(f"periodo: {de} a {ate} | saida: {saida}", flush=True)
    achados = achar_arquivos(a.raiz, de, ate, a.cliente)
    if not achados:
        sys.exit("Nenhum arquivo com data no nome encontrado no periodo.")
    lidos, info_arqs, ignorados = [], [], []
    resultados = [None] * len(achados)
    cache_hits = 0
    to_read = []
    for idx, it in enumerate(achados):
        c = cache.get(it["caminho"]) if usar_cache else None
        if c and c.get("mtime") == it["mtime"]:
            try:
                linhas = []
                for lr in c.get("linhas") or []:
                    lr2 = dict(lr)
                    lr2["data"] = date.fromisoformat(lr["data"])
                    linhas.append(lr2)
                res = {
                    "data": date.fromisoformat(c["data"]),
                    "setor": c["setor"],
                    "g1_data": (
                        date.fromisoformat(c["g1_data"]) if c.get("g1_data") else None
                    ),
                    "linhas": linhas,
                }
                resultados[idx] = (it, res, None)
                cache_hits += 1
                print(f"  [{idx + 1}/{len(achados)}] {it['rel']} (cache)", flush=True)
                continue
            except Exception:
                pass
        to_read.append(idx)
    from concurrent.futures import ThreadPoolExecutor, as_completed

    def _ler(it):
        print(f"  [{achados.index(it) + 1}/{len(achados)}] {it['rel']}", flush=True)
        try:
            res = ler_arquivo(it)
            if usar_cache:
                cache[it["caminho"]] = {
                    "mtime": it["mtime"],
                    "data": res["data"].isoformat(),
                    "setor": res["setor"],
                    "g1_data": (
                        res["g1_data"].isoformat() if res.get("g1_data") else None
                    ),
                    "linhas": [
                        {
                            **r,
                            "data": (
                                r["data"].isoformat()
                                if hasattr(r["data"], "isoformat")
                                else r["data"]
                            ),
                        }
                        for r in res["linhas"]
                    ],
                }
                nonlocal cache_dirty
                cache_dirty = True
            return (it, res, None)
        except Exception as e:
            return (it, None, e)

    with ThreadPoolExecutor(max_workers=8) as ex:
        futs = {ex.submit(_ler, achados[idx]): idx for idx in to_read}
        for f in as_completed(futs):
            idx = futs[f]
            resultados[idx] = f.result()
    print(f"cache: {cache_hits} reutilizados, {len(to_read)} lidos", flush=True)
    # Um arquivo pode substituir uma revisão anterior. Dentro dele, preserve todas as OTs de cada pessoa.
    vistos = {}
    for it, res, err in resultados:
        if err is not None:
            info_arqs.append(
                dict(
                    item=it,
                    linhas=0,
                    hhn=0.0,
                    hhe=0.0,
                    setor="",
                    data=it["data_nome"],
                    obs=f"ERRO: {err}",
                    erro=True,
                )
            )
        else:
            setor = (res["setor"] or it["cli_nome"]).strip()
            if (
                a.cliente
                and sem_acento(a.cliente).upper()
                not in sem_acento((setor + " ") + it["cli_nome"]).upper()
            ):
                info_arqs.append(
                    dict(
                        item=it,
                        linhas=len(res["linhas"]),
                        hhn=sum(r["hhn"] for r in res["linhas"]),
                        hhe=sum(r["hhe"] for r in res["linhas"]),
                        setor=setor,
                        data=res["data"],
                        obs="Ignorado: cliente fora do filtro",
                        erro=True,
                    )
                )
            else:
                chave = (sem_acento(setor).upper(), it["data_nome"])
                if chave in vistos:
                    prev_it, prev_res = vistos[chave]
                    if (
                        it["mtime"] > prev_it["mtime"]
                        or it["mtime"] == prev_it["mtime"]
                        and it["rel"] < prev_it["rel"]
                    ):
                        vistos[chave] = (it, res)
                        ignorados.append((prev_it, it))
                    else:
                        ignorados.append((it, prev_it))
                        continue
                else:
                    vistos[chave] = (it, res)
    rows = []
    for it, res in vistos.values():
        lidos.append(it)
        rows.extend(res["linhas"])
        n = len(res["linhas"])
        hhn = sum(r["hhn"] for r in res["linhas"])
        hhe = sum(r["hhe"] for r in res["linhas"])
        setor = (res["setor"] or it["cli_nome"]).strip()
        obs = []
        if res["g1_data"] and res["g1_data"] != it["data_nome"]:
            obs.append(
                f"data no arquivo (G1={res['g1_data']:%d-%m-%Y}) != nome; vale o nome"
            )
        sp = semana_da_pasta(it["pasta"])
        sd = data_iso(res["data"])
        if sp and sp != sd:
            obs.append(f"pasta Semana {sp} != semana {sd}")
        info_arqs.append(
            dict(
                item=it,
                linhas=n,
                hhn=hhn,
                hhe=hhe,
                setor=setor,
                data=res["data"],
                obs=("; ".join(obs) or "OK"),
                erro=False,
            )
        )
    info_arqs.sort(key=(lambda x: (x["data"], x["setor"])))
    for it, fica in ignorados:
        info_arqs.append(
            dict(
                item=it,
                linhas=0,
                hhn=0.0,
                hhe=0.0,
                setor="",
                data=it["data_nome"],
                obs=f"Duplicado ignorado (ficou {fica['rel']})",
                erro=True,
            )
        )
    if not rows:
        if a.cliente:
            disponiveis = sorted(
                {
                    (res["setor"] or it["cli_nome"]).strip()
                    for it, res, err in resultados
                    if err is None and res and res["linhas"]
                }
            )
            sys.exit(
                f"Nenhuma linha para o cliente '{a.cliente}'. Clientes com dados: {(', '.join(disponiveis) or '(nenhum)')}"
            )
        sys.exit("Nenhuma linha lida.")
    tot_hhn = sum(r["hhn"] for r in rows)
    tot_hhe = sum(r["hhe"] for r in rows)
    tot_geral = tot_hhn + tot_hhe
    tot_aprop = sum((r["hhn"] + r["hhe"]) for r in rows if r["status"] == "Apropriada")
    tot_nao = tot_geral - tot_aprop
    n_aus = sum(1 for r in rows if r["status"] == "Ausência")
    n_arquivos = len([x for x in info_arqs if not (x["erro"])])
    n_clientes = len({r["setor"] for r in rows})
    dmin = min(r["data"] for r in rows)
    dmax = max(r["data"] for r in rows)
    # Os acumuladores guardam horas normais, extras e quantidade de lançamentos, nessa ordem.
    by_ot = defaultdict(lambda: [0.0, 0.0, 0])
    for r in rows:
        b = by_ot[r["ot"]]
        b[0] += r["hhn"]
        b[1] += r["hhe"]
        b[2] += 1

    def ot_key(ot):
        if not ot.isdigit():
            return (1, ot)
        return (0, int(ot))

    ots = sorted(by_ot, key=ot_key)
    ots_desc = sorted(ots, key=(lambda o: -(by_ot[o][0] + by_ot[o][1])))
    by_dia = defaultdict(lambda: [0.0, 0.0, 0])
    for r in rows:
        b = by_dia[r["data"]]
        b[0] += r["hhn"]
        b[1] += r["hhe"]
        b[2] += 1
    dias = sorted(by_dia)
    by_cdo = defaultdict(lambda: [0.0, 0.0, "", set(), set()])
    for r in rows:
        b = by_cdo[r["cdo"]]
        b[0] += r["hhn"]
        b[1] += r["hhe"]
        b[2] = r["desc"]
        b[3].add(r["ot"])
        b[4].add(r["setor"])
    cdos = sorted(by_cdo, key=(lambda c: -(by_cdo[c][0] + by_cdo[c][1])))
    by_cli = defaultdict(lambda: [0.0, 0.0, 0, 0.0])
    for r in rows:
        b = by_cli[r["setor"]]
        hh = r["hhn"] + r["hhe"]
        b[0] += r["hhn"]
        b[1] += r["hhe"]
        b[2] += 1
        if not r["status"] == "Apropriada":
            continue
        b[3] += hh
    clis = sorted(by_cli, key=(lambda c: -(by_cli[c][0] + by_cli[c][1])))
    print(
        f"linhas={len(rows)} total={tot_geral:.2f} aprop={tot_aprop:.2f} nao={tot_nao:.2f} ausencias={n_aus} arquivos={n_arquivos} clientes={n_clientes} OTs={len(ots)} dias={len(dias)} CDOs={len(cdos)} {dmin}..{dmax}",
        flush=True,
    )
    wb = xlsxwriter.Workbook(saida)
    wb.set_properties(
        {
            "title": "ApropriaHH | Apropriação de horas",
            "subject": "Apropriações por OT, cliente e CDO",
            "author": "ApropriaHH",
        }
    )
    base = {"font_name": "Calibri", "font_size": 10, "valign": "vcenter"}

    def F(**kw):
        return wb.add_format({**base, **kw})

    f_title = F(
        bold=True, font_size=18, font_color=WHITE, bg_color=NAVY, align="left", indent=1
    )
    f_sub = F(
        italic=True,
        font_size=10,
        font_color=GRAY,
        bg_color=LBLUE,
        align="left",
        indent=1,
    )
    f_hdr = F(
        bold=True,
        font_color=WHITE,
        bg_color=NAVY,
        align="center",
        border=1,
        border_color=WHITE,
        text_wrap=True,
    )
    f_hdr_left = F(
        bold=True,
        font_color=WHITE,
        bg_color=NAVY,
        align="left",
        border=1,
        border_color=WHITE,
        text_wrap=True,
        indent=1,
    )
    f_txt = F(border=1, border_color=BORDER, align="left", indent=1)
    f_txt_b = F(border=1, border_color=BORDER, align="left", indent=1, bold=True)
    f_ctr = F(border=1, border_color=BORDER, align="center")
    f_num = F(border=1, border_color=BORDER, num_format="#,##0.00")
    f_pct = F(border=1, border_color=BORDER, num_format="0.0%", align="center")
    f_int = F(border=1, border_color=BORDER, num_format="#,##0", align="center")
    f_date = F(border=1, border_color=BORDER, num_format="dd/mm/yyyy", align="center")
    f_tot_lbl = F(
        bold=True,
        bg_color=NAVY,
        font_color=WHITE,
        border=1,
        border_color=BORDER,
        indent=1,
    )
    f_tot_num = F(
        bold=True,
        bg_color=NAVY,
        font_color=WHITE,
        border=1,
        border_color=BORDER,
        num_format="#,##0.00",
    )
    f_tot_pct = F(
        bold=True,
        bg_color=NAVY,
        font_color=WHITE,
        border=1,
        border_color=BORDER,
        num_format="0.0%",
        align="center",
    )
    f_tot_int = F(
        bold=True,
        bg_color=NAVY,
        font_color=WHITE,
        border=1,
        border_color=BORDER,
        num_format="#,##0",
        align="center",
    )
    f_note = F(
        italic=True,
        font_size=9,
        font_color=GRAY,
        text_wrap=True,
        align="left",
        valign="top",
    )
    f_ok = F(
        border=1,
        border_color=BORDER,
        align="center",
        bg_color="#C6EFCE",
        font_color="#006100",
    )
    f_bad = F(
        border=1,
        border_color=BORDER,
        align="center",
        bg_color="#FFC7CE",
        font_color="#9C0006",
    )
    f_wait = F(
        border=1,
        border_color=BORDER,
        align="center",
        bg_color="#FFEB9C",
        font_color="#7F6000",
    )

    def kpi_fmt(color, size=20, italic=False):
        return F(
            bold=True,
            font_size=size,
            font_color=WHITE,
            bg_color=color,
            align="center",
            italic=italic,
        )

    def kpi_label(color):
        return F(
            bold=True, font_size=9, font_color=WHITE, bg_color=color, align="center"
        )

    colunas_br = [
        ("Cliente", 16, "txt"),
        ("Data", 11, "date"),
        ("Arquivo", 40, "txt"),
        ("Funcionário", 30, "txt"),
        ("Matrícula", 11, "ctr"),
        ("OT", 8, "ctr"),
        ("CDO", 13, "ctr"),
        ("Descrição", 60, "txt"),
        ("HH Normal", 11, "num"),
        ("HH Extras", 11, "num"),
        ("Total HH", 11, "num"),
        ("Status", 16, "ctr"),
    ]
    ws = wb.add_worksheet("Dados Brutos")
    ws.set_tab_color(GRAY)
    ws.freeze_panes(1, 0)
    for i, (_, larg, _) in enumerate(colunas_br):
        ws.set_column(i, i, larg)
    ws.set_zoom(90)
    fmts = {"txt": f_txt, "date": f_date, "ctr": f_ctr, "num": f_num}
    tbl_cols = []
    for header, _, tipo in colunas_br:
        c = {"header": header, "format": fmts[tipo]}
        if header == "Total HH":
            c["formula"] = "=[@[HH Normal]]+[@[HH Extras]]"
        tbl_cols.append(c)
    # A tabela inicializa as fórmulas com zero. Escrevemos os valores calculados depois,
    # para que a prévia do relatório também mostre o total de cada lançamento.
    ws.add_table(
        0,
        0,
        len(rows),
        11,
        {
            "name": "tblDados",
            "style": "Table Style Medium 2",
            "autofilter": True,
            "columns": tbl_cols,
            "banded_rows": True,
        },
    )
    for i, r in enumerate(rows, start=1):
        ws.write_string(i, 0, r["setor"], f_txt)
        ws.write_datetime(i, 1, r["data"], f_date)
        ws.write_string(i, 2, r["arquivo"], f_txt)
        ws.write_string(i, 3, r["nome"], f_txt)
        ws.write_string(i, 4, r["matr"], f_ctr)
        ws.write_string(i, 5, r["ot"], f_ctr)
        ws.write_string(i, 6, r["cdo"], f_ctr)
        ws.write_string(i, 7, r["desc"], f_txt)
        ws.write_number(i, 8, r["hhn"], f_num)
        ws.write_number(i, 9, r["hhe"], f_num)
        ws.write_formula(
            i,
            10,
            f"=I{i + 1}+J{i + 1}",
            f_num,
            round((r["hhn"] + r["hhe"]), 2),
        )
        ws.write_string(i, 11, r["status"], f_ctr)
    ws.conditional_format(
        1,
        11,
        len(rows),
        11,
        {"type": "cell", "criteria": "==", "value": '"Apropriada"', "format": f_ok},
    )
    ws.conditional_format(
        1,
        11,
        len(rows),
        11,
        {"type": "cell", "criteria": "==", "value": '"Ausência"', "format": f_wait},
    )
    ws.conditional_format(
        1,
        11,
        len(rows),
        11,
        {
            "type": "cell",
            "criteria": "==",
            "value": '"Não apropriada"',
            "format": f_bad,
        },
    )
    ws_ot = wb.add_worksheet("Resumo por OT")
    ws_ot.set_tab_color(BLUE)
    ws_ot.hide_gridlines(2)
    ws_ot.set_column("A:A", 18)
    ws_ot.set_column("B:D", 13)
    ws_ot.set_column("E:E", 11)
    ws_ot.set_column("F:F", 15)
    ws_ot.set_column("G:G", 17)
    ws_ot.set_column("I:I", 20)
    ws_ot.set_column("J:J", 14)
    ws_ot.merge_range("A1:G1", "RESUMO POR OT", f_title)
    ws_ot.set_row(0, 30)
    ws_ot.merge_range(
        "A2:G2",
        "Clique em uma OT para abrir o detalhamento por serviço.",
        f_sub,
    )
    ws_ot.set_row(1, 20)
    for c, h in enumerate(
        [
            "OT",
            "HH Normal",
            "HH Extras",
            "Total HH",
            "% do Total",
            "Lançamentos",
            "Média h/Lanç.",
        ]
    ):
        ws_ot.write(3, c, h, f_hdr_left if c == 0 else f_hdr)
    ws_ot.set_row(3, 24)
    r0 = 4
    for i, ot in enumerate(ots_desc):
        rw = r0 + i
        hhn, hhe, n = by_ot[ot]
        tot = hhn + hhe
        ws_ot.write_string(rw, 0, ot, f_ctr)
        ws_ot.write_formula(
            rw,
            1,
            f"=SUMIFS(tblDados[HH Normal],tblDados[OT],$A{(rw + 1)})",
            f_num,
            round(hhn, 2),
        )
        ws_ot.write_formula(
            rw,
            2,
            f"=SUMIFS(tblDados[HH Extras],tblDados[OT],$A{(rw + 1)})",
            f_num,
            round(hhe, 2),
        )
        ws_ot.write_formula(
            rw, 3, f"=SUM(B{(rw + 1)}:C{(rw + 1)})", f_num, round(tot, 2)
        )
        ws_ot.write_formula(
            rw,
            4,
            f"=IFERROR(D{(rw + 1)}/$D${((r0 + len(ots)) + 1)},0)",
            f_pct,
            (tot / tot_geral) if tot_geral else 0,
        )
        ws_ot.write_formula(
            rw, 5, "=COUNTIFS(tblDados[OT],$A{})".format(rw + 1), f_int, n
        )
        ws_ot.write_formula(
            rw, 6, f"=IFERROR(D{(rw + 1)}/F{(rw + 1)},0)", f_num, (tot / n) if n else 0
        )
    rlast = (r0 + len(ots)) - 1
    rt = rlast + 1
    ws_ot.write(rt, 0, "TOTAL", f_tot_lbl)
    ws_ot.write_formula(
        rt, 1, f"=SUM(B{(r0 + 1)}:B{(rlast + 1)})", f_tot_num, round(tot_hhn, 2)
    )
    ws_ot.write_formula(
        rt, 2, f"=SUM(C{(r0 + 1)}:C{(rlast + 1)})", f_tot_num, round(tot_hhe, 2)
    )
    ws_ot.write_formula(
        rt, 3, f"=SUM(D{(r0 + 1)}:D{(rlast + 1)})", f_tot_num, round(tot_geral, 2)
    )
    ws_ot.write_formula(rt, 4, f"=SUM(E{(r0 + 1)}:E{(rlast + 1)})", f_tot_pct, 1.0)
    ws_ot.write_formula(
        rt, 5, f"=SUM(F{(r0 + 1)}:F{(rlast + 1)})", f_tot_int, len(rows)
    )
    ws_ot.write_formula(
        rt,
        6,
        f"=IFERROR(D{(rt + 1)}/F{(rt + 1)},0)",
        f_tot_num,
        (tot_geral / len(rows)) if rows else 0,
    )
    ws_ot.conditional_format(
        r0, 3, rlast, 3, {"type": "data_bar", "bar_color": BLUE, "bar_solid": True}
    )
    ws_ot.freeze_panes(4, 1)
    ws_ot.write_string(3, 8, "Situação", f_hdr)
    ws_ot.write_string(3, 9, "Horas", f_hdr)
    ws_ot.write_string(4, 8, "Apropriadas", f_txt)
    ws_ot.write_formula(
        4,
        9,
        '=SUMIFS(tblDados[Total HH],tblDados[Status],"Apropriada")',
        f_num,
        round(tot_aprop, 2),
    )
    horas_ausentes = sum(r["hhn"] + r["hhe"] for r in rows if r["status"] == "Ausência")
    pendentes = tot_nao - horas_ausentes
    ws_ot.write_string(6, 8, "Ausências", f_txt)
    ws_ot.write_formula(
        6,
        9,
        '=SUMIFS(tblDados[Total HH],tblDados[Status],"Ausência")',
        f_num,
        horas_ausentes,
    )
    ws_ot.write_string(5, 8, "Pendentes", f_txt)
    ws_ot.write_formula(
        5,
        9,
        "=SUM(tblDados[Total HH])-J5-J7",
        f_num,
        round(pendentes, 2),
    )
    ws_ot.merge_range(
        (rt + 2),
        0,
        (rt + 3),
        6,
        "Esta tabela recalcula sozinha quando os dados da aba Dados Brutos mudam. Uma OT nova só aparece aqui depois de gerar o relatório de novo.",
        f_note,
    )
    ws_d = wb.add_worksheet("Resumo Diário")
    ws_d.set_tab_color(BLUE)
    ws_d.hide_gridlines(2)
    ws_d.set_column("A:A", 12)
    ws_d.set_column("B:B", 10)
    ws_d.set_column("C:E", 13)
    ws_d.set_column("F:F", 11)
    ws_d.set_column("G:G", 15)
    ws_d.merge_range("A1:G1", "RESUMO DIÁRIO", f_title)
    ws_d.set_row(0, 30)
    ws_d.merge_range(
        "A2:G2", "Horas por dia (soma de todos os arquivos e clientes)", f_sub
    )
    ws_d.set_row(1, 20)
    for c, h in enumerate(
        [
            "Data",
            "Dia",
            "HH Normal",
            "HH Extras",
            "Total HH",
            "% do Total",
            "Lançamentos",
        ]
    ):
        ws_d.write(3, c, h, f_hdr_left if c == 0 else f_hdr)
    ws_d.set_row(3, 24)
    r0d = 4
    for i, d in enumerate(dias):
        rw = r0d + i
        hhn, hhe, n = by_dia[d]
        tot = hhn + hhe
        ws_d.write_datetime(rw, 0, d, f_date)
        ws_d.write_string(rw, 1, d.strftime("%d/%m"), f_ctr)
        ws_d.write_formula(
            rw,
            2,
            f"=SUMIFS(tblDados[HH Normal],tblDados[Data],$A{(rw + 1)})",
            f_num,
            round(hhn, 2),
        )
        ws_d.write_formula(
            rw,
            3,
            f"=SUMIFS(tblDados[HH Extras],tblDados[Data],$A{(rw + 1)})",
            f_num,
            round(hhe, 2),
        )
        ws_d.write_formula(
            rw, 4, f"=SUM(C{(rw + 1)}:D{(rw + 1)})", f_num, round(tot, 2)
        )
        ws_d.write_formula(
            rw,
            5,
            f"=IFERROR(E{(rw + 1)}/$E${((r0d + len(dias)) + 1)},0)",
            f_pct,
            (tot / tot_geral) if tot_geral else 0,
        )
        ws_d.write_formula(rw, 6, f"=COUNTIFS(tblDados[Data],$A{(rw + 1)})", f_int, n)
    rlastd = (r0d + len(dias)) - 1
    rtd = rlastd + 1
    ws_d.write(rtd, 0, "TOTAL", f_tot_lbl)
    ws_d.write(rtd, 1, "", f_tot_lbl)
    ws_d.write_formula(
        rtd, 2, f"=SUM(C{(r0d + 1)}:C{(rlastd + 1)})", f_tot_num, round(tot_hhn, 2)
    )
    ws_d.write_formula(
        rtd, 3, f"=SUM(D{(r0d + 1)}:D{(rlastd + 1)})", f_tot_num, round(tot_hhe, 2)
    )
    ws_d.write_formula(
        rtd, 4, f"=SUM(E{(r0d + 1)}:E{(rlastd + 1)})", f_tot_num, round(tot_geral, 2)
    )
    ws_d.write_formula(rtd, 5, f"=SUM(F{(r0d + 1)}:F{(rlastd + 1)})", f_tot_pct, 1.0)
    ws_d.write_formula(
        rtd, 6, f"=SUM(G{(r0d + 1)}:G{(rlastd + 1)})", f_tot_int, len(rows)
    )
    ws_d.conditional_format(
        r0d, 4, rlastd, 4, {"type": "data_bar", "bar_color": TEAL, "bar_solid": True}
    )
    ws_c = wb.add_worksheet("Resumo por CDO")
    ws_c.set_tab_color(BLUE)
    ws_c.hide_gridlines(2)
    ws_c.set_column("A:A", 20)
    ws_c.set_column("B:B", 72)
    ws_c.set_column("C:E", 12)
    ws_c.set_column("F:F", 11)
    ws_c.set_column("G:G", 18)
    ws_c.merge_range("A1:G1", "RESUMO POR CDO / SERVIÇO", f_title)
    ws_c.set_row(0, 30)
    ws_c.merge_range(
        "A2:G2", "Soma de todas as OTs e clientes por código de serviço (CDO)", f_sub
    )
    ws_c.set_row(1, 20)
    for c, h in enumerate(
        ["CDO", "Descrição", "HH Normal", "HH Extras", "Total HH", "% do Total", "OTs"]
    ):
        ws_c.write(3, c, h, f_hdr_left if c in (0, 1) else f_hdr)
    ws_c.set_row(3, 24)
    r0c = 4
    for i, cdo in enumerate(cdos):
        rw = r0c + i
        hhn, hhe, desc, otset, _ = by_cdo[cdo]
        tot = hhn + hhe
        ws_c.write_string(rw, 0, cdo, f_ctr)
        ws_c.write_string(rw, 1, desc, f_txt)
        ws_c.write_formula(
            rw,
            2,
            f"=SUMIFS(tblDados[HH Normal],tblDados[CDO],$A{(rw + 1)})",
            f_num,
            round(hhn, 2),
        )
        ws_c.write_formula(
            rw,
            3,
            f"=SUMIFS(tblDados[HH Extras],tblDados[CDO],$A{(rw + 1)})",
            f_num,
            round(hhe, 2),
        )
        ws_c.write_formula(
            rw, 4, f"=SUM(C{(rw + 1)}:D{(rw + 1)})", f_num, round(tot, 2)
        )
        ws_c.write_formula(
            rw,
            5,
            f"=IFERROR(E{(rw + 1)}/$E${((r0c + len(cdos)) + 1)},0)",
            f_pct,
            (tot / tot_geral) if tot_geral else 0,
        )
        ws_c.write_string(rw, 6, ", ".join(sorted(otset, key=ot_key)), f_ctr)
    rlastc = (r0c + len(cdos)) - 1
    rtc = rlastc + 1
    ws_c.write(rtc, 0, "TOTAL", f_tot_lbl)
    ws_c.write(rtc, 1, "", f_tot_lbl)
    ws_c.write_formula(
        rtc, 2, f"=SUM(C{(r0c + 1)}:C{(rlastc + 1)})", f_tot_num, round(tot_hhn, 2)
    )
    ws_c.write_formula(
        rtc, 3, f"=SUM(D{(r0c + 1)}:D{(rlastc + 1)})", f_tot_num, round(tot_hhe, 2)
    )
    ws_c.write_formula(
        rtc, 4, f"=SUM(E{(r0c + 1)}:E{(rlastc + 1)})", f_tot_num, round(tot_geral, 2)
    )
    ws_c.write_formula(rtc, 5, f"=SUM(F{(r0c + 1)}:F{(rlastc + 1)})", f_tot_pct, 1.0)
    ws_c.write(rtc, 6, "", f_tot_lbl)
    ws_c.conditional_format(
        r0c, 4, rlastc, 4, {"type": "data_bar", "bar_color": BLUE, "bar_solid": True}
    )
    ws_c.autofilter(3, 0, rlastc, 6)
    ws_c.freeze_panes(4, 2)
    ws_cl = wb.add_worksheet("Resumo por Cliente")
    ws_cl.set_tab_color(BLUE)
    ws_cl.hide_gridlines(2)
    ws_cl.set_column("A:A", 22)
    ws_cl.set_column("B:E", 13)
    ws_cl.set_column("F:F", 13)
    ws_cl.set_column("G:H", 13)
    ws_cl.merge_range("A1:H1", "RESUMO POR CLIENTE / SETOR", f_title)
    ws_cl.set_row(0, 30)
    ws_cl.merge_range("A2:H2", "Horas por cliente", f_sub)
    ws_cl.set_row(1, 20)
    for c, h in enumerate(
        [
            "Cliente",
            "HH Normal",
            "HH Extras",
            "Total HH",
            "% do Total",
            "Lançamentos",
            "Média h/Lanç.",
            "% Apropriado",
        ]
    ):
        ws_cl.write(3, c, h, f_hdr_left if c == 0 else f_hdr)
    ws_cl.set_row(3, 24)
    r0l = 4
    for i, cli in enumerate(clis):
        rw = r0l + i
        hhn, hhe, n, apr = by_cli[cli]
        tot = hhn + hhe
        ws_cl.write_string(rw, 0, cli, f_txt_b)
        ws_cl.write_formula(
            rw,
            1,
            f"=SUMIFS(tblDados[HH Normal],tblDados[Cliente],$A{(rw + 1)})",
            f_num,
            round(hhn, 2),
        )
        ws_cl.write_formula(
            rw,
            2,
            f"=SUMIFS(tblDados[HH Extras],tblDados[Cliente],$A{(rw + 1)})",
            f_num,
            round(hhe, 2),
        )
        ws_cl.write_formula(
            rw, 3, f"=SUM(B{(rw + 1)}:C{(rw + 1)})", f_num, round(tot, 2)
        )
        ws_cl.write_formula(
            rw,
            4,
            f"=IFERROR(D{(rw + 1)}/$D${((r0l + len(clis)) + 1)},0)",
            f_pct,
            (tot / tot_geral) if tot_geral else 0,
        )
        ws_cl.write_formula(
            rw, 5, f"=COUNTIFS(tblDados[Cliente],$A{(rw + 1)})", f_int, n
        )
        ws_cl.write_formula(
            rw, 6, f"=IFERROR(D{(rw + 1)}/F{(rw + 1)},0)", f_num, (tot / n) if n else 0
        )
        ws_cl.write_formula(
            rw,
            7,
            f'=IFERROR(SUMIFS(tblDados[Total HH],tblDados[Cliente],$A{(rw + 1)},tblDados[Status],"Apropriada")/D{(rw + 1)},0)',
            f_pct,
            (apr / tot) if tot else 0,
        )
    rlastl = (r0l + len(clis)) - 1
    rtl = rlastl + 1
    ws_cl.write(rtl, 0, "TOTAL", f_tot_lbl)
    ws_cl.write_formula(
        rtl, 1, f"=SUM(B{(r0l + 1)}:B{(rlastl + 1)})", f_tot_num, round(tot_hhn, 2)
    )
    ws_cl.write_formula(
        rtl, 2, f"=SUM(C{(r0l + 1)}:C{(rlastl + 1)})", f_tot_num, round(tot_hhe, 2)
    )
    ws_cl.write_formula(
        rtl, 3, f"=SUM(D{(r0l + 1)}:D{(rlastl + 1)})", f_tot_num, round(tot_geral, 2)
    )
    ws_cl.write_formula(rtl, 4, f"=SUM(E{(r0l + 1)}:E{(rlastl + 1)})", f_tot_pct, 1.0)
    ws_cl.write_formula(
        rtl, 5, f"=SUM(F{(r0l + 1)}:F{(rlastl + 1)})", f_tot_int, len(rows)
    )
    ws_cl.write_formula(
        rtl,
        6,
        f"=IFERROR(D{(rtl + 1)}/F{(rtl + 1)},0)",
        f_tot_num,
        (tot_geral / len(rows)) if rows else 0,
    )
    ws_cl.write_formula(
        rtl,
        7,
        f'=IFERROR(SUMIFS(tblDados[Total HH],tblDados[Status],"Apropriada")/D{(rtl + 1)},0)',
        f_tot_pct,
        (tot_aprop / tot_geral) if tot_geral else 0,
    )
    ws_cl.conditional_format(
        r0l, 3, rlastl, 3, {"type": "data_bar", "bar_color": BLUE, "bar_solid": True}
    )
    ws_cl.freeze_panes(4, 1)
    ot_sheets = {}
    usados_abas = set()
    for ot in ots:
        nome = f"OT {ot}".replace("/", "-")
        for ch in "\\[]:*?":
            nome = nome.replace(ch, "-")
        nome = nome[:31].strip("'")
        base_nome = nome or "OT"
        k = 2
        while nome.lower() in usados_abas:
            suf = f" ({k})"
            nome = base_nome[: (31 - len(suf))] + suf
            k += 1
        usados_abas.add(nome.lower())
        w = wb.add_worksheet(nome)
        w.set_tab_color(TEAL)
        w.hide_gridlines(2)
        w.set_column("A:A", 20)
        w.set_column("B:B", 64)
        w.set_column("C:E", 12)
        w.set_column("F:F", 11)
        w.set_column("G:G", 22)
        hhn, hhe, n = by_ot[ot]
        por_status = defaultdict(float)
        ag = defaultdict(lambda: [0.0, 0.0, 0, "", set()])
        for r in rows:
            if not r["ot"] == ot:
                continue
            por_status[r["status"]] += r["hhn"] + r["hhe"]
            a = ag[r["cdo"]]
            a[0] += r["hhn"]
            a[1] += r["hhe"]
            a[2] += 1
            a[3] = r["desc"]
            a[4].add(r["setor"])
        itens = sorted(ag, key=(lambda c: -(ag[c][0] + ag[c][1])))
        tot_ot = hhn + hhe
        w.merge_range("A1:G1", f"OT {ot} — DETALHAMENTO POR CDO", f_title)
        w.set_row(0, 30)
        w.merge_range(
            "A2:G2",
            f"{br(tot_ot)} h no total  ·  {n} lançamentos  ·  Apropriadas {br(por_status['Apropriada'])} h  ·  Pendentes {br(por_status['Não apropriada'])} h  ·  Ausências {br(por_status['Ausência'])} h",
            f_sub,
        )
        w.set_row(1, 20)
        for i, h in enumerate(
            [
                "CDO",
                "Descrição",
                "HH Normal",
                "HH Extras",
                "Total HH",
                "% da OT",
                "Clientes",
            ]
        ):
            w.write(3, i, h, f_hdr_left if i in (0, 1) else f_hdr)
        w.set_row(3, 24)
        r0o = 4
        ot_esc = ot.replace('"', '""')
        for i, cdo in enumerate(itens):
            rw = r0o + i
            a = ag[cdo]
            tot = a[0] + a[1]
            w.write_string(rw, 0, cdo, f_ctr)
            w.write_string(rw, 1, a[3], f_txt)
            w.write_formula(
                rw,
                2,
                f'=SUMIFS(tblDados[HH Normal],tblDados[OT],"{ot_esc}",tblDados[CDO],$A{(rw + 1)})',
                f_num,
                round(a[0], 2),
            )
            w.write_formula(
                rw,
                3,
                f'=SUMIFS(tblDados[HH Extras],tblDados[OT],"{ot_esc}",tblDados[CDO],$A{(rw + 1)})',
                f_num,
                round(a[1], 2),
            )
            w.write_formula(
                rw, 4, f"=SUM(C{(rw + 1)}:D{(rw + 1)})", f_num, round(tot, 2)
            )
            w.write_formula(
                rw,
                5,
                f"=IFERROR(E{(rw + 1)}/$E${((r0o + len(itens)) + 1)},0)",
                f_pct,
                (tot / tot_ot) if tot_ot else 0,
            )
            w.write_string(rw, 6, ", ".join(sorted(a[4])), f_txt)
        rlo = (r0o + len(itens)) - 1
        rto = rlo + 1
        w.write(rto, 0, "TOTAL", f_tot_lbl)
        w.write(rto, 1, "", f_tot_lbl)
        w.write_formula(
            rto, 2, f"=SUM(C{(r0o + 1)}:C{(rlo + 1)})", f_tot_num, round(hhn, 2)
        )
        w.write_formula(
            rto, 3, f"=SUM(D{(r0o + 1)}:D{(rlo + 1)})", f_tot_num, round(hhe, 2)
        )
        w.write_formula(
            rto, 4, f"=SUM(E{(r0o + 1)}:E{(rlo + 1)})", f_tot_num, round(tot_ot, 2)
        )
        w.write_formula(rto, 5, f"=SUM(F{(r0o + 1)}:F{(rlo + 1)})", f_tot_pct, 1.0)
        w.write(rto, 6, "", f_tot_lbl)
        w.conditional_format(
            r0o, 4, rlo, 4, {"type": "data_bar", "bar_color": TEAL, "bar_solid": True}
        )
        w.conditional_format(
            r0o,
            0,
            rlo,
            0,
            {
                "type": "formula",
                "criteria": f'=ISERROR(FIND("-",$A{(r0o + 1)}))',
                "format": wb.add_format(
                    {
                        "bg_color": "#FFEB9C",
                        "font_color": "#7F6000",
                        "border": 1,
                        "border_color": BORDER,
                        "align": "center",
                    }
                ),
            },
        )
        w.freeze_panes(4, 2)
        ot_sheets[ot] = nome

    # Os atalhos usam o nome final da aba, inclusive se o Excel exigiu abreviação.
    for pos, ot in enumerate(ots_desc, start=r0):
        destino = ot_sheets[ot].replace("'", "''")
        ws_ot.write_url(pos, 0, f"internal:'{destino}'!A1", string=ot)
    w
    ws_q = wb.add_worksheet("Arquivos")
    ws_q.set_tab_color(GRAY)
    ws_q.hide_gridlines(2)
    ws_q.set_column("A:A", 40)
    ws_q.set_column("B:B", 48)
    ws_q.set_column("C:C", 11)
    ws_q.set_column("D:D", 16)
    ws_q.set_column("E:E", 8)
    ws_q.set_column("F:G", 11)
    ws_q.set_column("H:H", 12)
    ws_q.set_column("I:I", 12)
    ws_q.set_column("J:J", 46)
    ws_q.merge_range("A1:J1", "ARQUIVOS LIDOS — CONFERÊNCIA", f_title)
    ws_q.set_row(0, 30)
    ws_q.merge_range(
        "A2:J2",
        f"{n_arquivos} arquivos lidos de {len(achados)} encontrados no período  ·  a semana da pasta é ignorada: vale a data do arquivo  ·  duplicados: fica o mais recente",
        f_sub,
    )
    ws_q.set_row(1, 20)
    for c, h in enumerate(
        [
            "Pasta",
            "Arquivo",
            "Data",
            "Cliente",
            "Linhas",
            "HH Normal",
            "HH Extras",
            "Semana da pasta",
            "Semana da data",
            "Situação",
        ]
    ):
        ws_q.write(3, c, h, f_hdr_left if c in (0, 1, 9) else f_hdr)
    ws_q.set_row(3, 24)
    r0q = 4
    for i, x in enumerate(info_arqs):
        rw = r0q + i
        it = x["item"]
        ws_q.write_string(rw, 0, (it["pasta"] or "(raiz)"), f_txt)
        ws_q.write_string(rw, 1, it["arquivo"], f_txt)
        ws_q.write_datetime(rw, 2, x["data"], f_date)
        ws_q.write_string(rw, 3, x["setor"], f_txt)
        ws_q.write_number(rw, 4, x["linhas"], f_int)
        ws_q.write_number(rw, 5, round(x["hhn"], 2), f_num)
        ws_q.write_number(rw, 6, round(x["hhe"], 2), f_num)
        ws_q.write_string(rw, 7, (semana_da_pasta(it["pasta"]) or "-"), f_ctr)
        ws_q.write_string(rw, 8, data_iso(x["data"]), f_ctr)
        ws_q.write_string(rw, 9, x["obs"], f_txt)
    rlastq = (r0q + len(info_arqs)) - 1
    ws_q.conditional_format(
        r0q,
        9,
        rlastq,
        9,
        {"type": "text", "criteria": "containing", "value": "OK", "format": f_ok},
    )
    ws_q.conditional_format(
        r0q,
        9,
        rlastq,
        9,
        {
            "type": "formula",
            "criteria": f'=LEFT($J{(r0q + 1)},5)<>"OK"',
            "format": f_wait,
        },
    )
    ws_q.conditional_format(
        r0q,
        9,
        rlastq,
        9,
        {"type": "text", "criteria": "containing", "value": "ERRO", "format": f_bad},
    )
    ws_q.conditional_format(
        r0q,
        9,
        rlastq,
        9,
        {
            "type": "text",
            "criteria": "containing",
            "value": "Duplicado",
            "format": f_bad,
        },
    )
    ws_q.autofilter(3, 0, rlastq, 9)
    ws_q.freeze_panes(4, 2)
    ws = wb.add_worksheet("Dashboard")
    ws.set_tab_color(NAVY)
    ws.hide_gridlines(2)
    ws.set_zoom(90)
    for col in range(0, 16):
        ws.set_column(col, col, 10.6 if col else 2.5)
    ws.set_row(0, 8)
    ws.set_row(1, 34)
    ws.set_row(2, 22)
    ws.merge_range("B2:O2", "ApropriaHH   |   Horas lançadas no período", f_title)
    corte = f"{dmin:%d/%m/%Y} a {dmax:%d/%m/%Y}  ·  {n_arquivos} arquivos  ·  {n_clientes} clientes  ·  {len(rows)} lançamentos"
    ws.merge_range("B3:O3", corte, f_sub)
    ws.set_row(4, 18)
    ws.set_row(5, 34)
    ws.set_row(6, 18)
    kpis = [
        (
            "TOTAL DE HORAS",
            "=SUM(tblDados[HH Normal])+SUM(tblDados[HH Extras])",
            tot_geral,
            "#,##0.00",
            NAVY,
            f"{n_arquivos} arquivos",
        ),
        (
            "APROPRIADAS",
            '=SUMIFS(tblDados[Total HH],tblDados[Status],"Apropriada")',
            tot_aprop,
            "#,##0.00",
            BLUE,
            "CDO com hífen",
        ),
        (
            "PENDENTES",
            "='Resumo por OT'!J6",
            pendentes,
            "#,##0.00",
            ORANGE,
            "Sem apropriação",
        ),
        (
            "% APROPRIADO",
            "=IFERROR(D6/B6,0)",
            (tot_aprop / tot_geral) if tot_geral else 0,
            "0.0%",
            GREEN,
            "Do total lançado",
        ),
        (
            "LANÇAMENTOS",
            "=COUNTA(tblDados[OT])",
            len(rows),
            "#,##0",
            GRAY,
            f"em {len(ots)} OTs",
        ),
        (
            "HORAS EXTRAS",
            "=SUM(tblDados[HH Extras])",
            tot_hhe,
            "#,##0.00",
            TEAL,
            "Incluídas no total",
        ),
    ]
    kpis.append(
        (
            "AUSÊNCIAS",
            "='Resumo por OT'!J7",
            horas_ausentes,
            "#,##0.00",
            "#755493",
            "Horas registradas",
        )
    )
    for i, (lbl, formula, v, nfmt, color, sub) in enumerate(kpis):
        c1 = 1 + (i * 2)
        ca = xlsxwriter.utility.xl_col_to_name(c1)
        cb = xlsxwriter.utility.xl_col_to_name(c1 + 1)
        ws.merge_range(f"{ca}5:{cb}5", lbl, kpi_label(color))
        fk = F(
            bold=True,
            font_size=20,
            font_color=WHITE,
            bg_color=color,
            align="center",
            num_format=nfmt,
        )
        ws.merge_range(f"{ca}6:{cb}6", "", fk)
        ws.write_formula(f"{ca}6", formula, fk, v)
        ws.merge_range(f"{ca}7:{cb}7", sub, kpi_fmt(color, size=9, italic=True))
    ws.set_row(7, 10)
    ch1 = wb.add_chart({"type": "column"})
    ch1.add_series(
        {
            "name": "Horas por OT",
            "categories": ["Resumo por OT", r0, 0, rlast, 0],
            "values": ["Resumo por OT", r0, 3, rlast, 3],
            "fill": {"color": BLUE},
            "border": {"none": True},
            "data_labels": {
                "value": True,
                "num_format": "#,##0.00",
                "font": {"size": 8, "color": GRAY},
            },
            "gap": 60,
        }
    )
    ch1.set_title(
        {"name": "Horas por OT", "name_font": {"size": 12, "bold": True, "color": NAVY}}
    )
    ch1.set_legend({"none": True})
    ch1.set_plotarea({"border": {"none": True}})
    ch1.set_chartarea({"border": {"none": True}})
    ch1.set_x_axis({"line": {"none": True}, "font": {"size": 9}})
    ch1.set_y_axis(
        {
            "min": 0,
            "major_gridlines": {"visible": True, "line": {"color": "#E7E6E6"}},
            "font": {"size": 9},
            "num_format": "#,##0",
            "line": {"none": True},
        }
    )
    ch1.set_size({"width": 519, "height": 285})
    ws.insert_chart("B9", ch1)
    ch2 = wb.add_chart({"type": "line"})
    ch2.add_series(
        {
            "name": "Total HH",
            "categories": ["Resumo Diário", r0d, 1, rlastd, 1],
            "values": ["Resumo Diário", r0d, 4, rlastd, 4],
            "line": {"color": TEAL, "width": 2.5},
            "marker": {
                "type": "circle",
                "size": 6,
                "fill": {"color": TEAL},
                "border": {"color": WHITE},
            },
            "data_labels": {
                "value": True,
                "num_format": "#,##0.00",
                "position": "above",
                "font": {"size": 8, "color": GRAY},
            },
        }
    )
    ch2.set_title(
        {
            "name": "Horas por dia",
            "name_font": {"size": 12, "bold": True, "color": NAVY},
        }
    )
    ch2.set_legend({"none": True})
    ch2.set_plotarea({"border": {"none": True}})
    ch2.set_chartarea({"border": {"none": True}})
    ch2.set_x_axis({"line": {"none": True}, "font": {"size": 9}})
    ch2.set_y_axis(
        {
            "major_gridlines": {"visible": True, "line": {"color": "#E7E6E6"}},
            "font": {"size": 9},
            "num_format": "#,##0",
            "line": {"none": True},
            "min": 0,
        }
    )
    ch2.set_size({"width": 519, "height": 285})
    ws.insert_chart("I9", ch2)
    top_n = min(10, len(cdos))
    ch3 = wb.add_chart({"type": "bar"})
    ch3.add_series(
        {
            "name": "Total HH",
            "categories": ["Resumo por CDO", r0c, 0, ((r0c + top_n) - 1), 0],
            "values": ["Resumo por CDO", r0c, 4, ((r0c + top_n) - 1), 4],
            "fill": {"color": NAVY},
            "border": {"none": True},
            "data_labels": {
                "value": True,
                "num_format": "#,##0.00",
                "font": {"size": 8, "color": GRAY},
            },
            "gap": 40,
        }
    )
    ch3.set_title(
        {
            "name": "Serviços com mais horas (até 10 CDOs)",
            "name_font": {"size": 12, "bold": True, "color": NAVY},
        }
    )
    ch3.set_legend({"none": True})
    ch3.set_plotarea({"border": {"none": True}})
    ch3.set_chartarea({"border": {"none": True}})
    ch3.set_x_axis(
        {
            "min": 0,
            "major_gridlines": {"visible": True, "line": {"color": "#E7E6E6"}},
            "font": {"size": 9},
            "num_format": "#,##0",
            "line": {"none": True},
        }
    )
    ch3.set_y_axis({"font": {"size": 8}, "line": {"none": True}, "reverse": True})
    ch3.set_size({"width": 519, "height": 350})
    ws.insert_chart("B25", ch3)
    ch4 = wb.add_chart({"type": "doughnut"})
    ch4.add_series(
        {
            "name": "Situação",
            "categories": ["Resumo por OT", 4, 8, 6, 8],
            "values": ["Resumo por OT", 4, 9, 6, 9],
            "points": [
                {"fill": {"color": BLUE}},
                {"fill": {"color": ORANGE}},
                {"fill": {"color": "#755493"}},
            ],
            "data_labels": {
                "percentage": True,
                "num_format": "0.0%",
                "font": {"size": 9, "bold": True, "color": WHITE},
            },
            "border": {"color": WHITE, "width": 1.5},
        }
    )
    ch4.set_title(
        {
            "name": "Distribuição das horas por situação",
            "name_font": {"size": 12, "bold": True, "color": NAVY},
        }
    )
    ch4.set_legend({"position": "bottom", "font": {"size": 9}})
    ch4.show_hidden_data()
    ch4.set_chartarea({"border": {"none": True}})
    ch4.set_size({"width": 519, "height": 350})
    ws.insert_chart("I25", ch4)
    # 5) Horas por setor ou cliente (barras horizontais, maior no topo)
    ch5 = wb.add_chart({"type": "bar"})
    ch5.add_series(
        {
            "name": "Total HH",
            "categories": ["Resumo por Cliente", r0l, 0, r0l + len(clis) - 1, 0],
            "values": ["Resumo por Cliente", r0l, 3, r0l + len(clis) - 1, 3],
            "fill": {"color": GREEN},
            "border": {"none": True},
            "data_labels": {
                "value": True,
                "num_format": "#,##0.00",
                "font": {"size": 8, "color": GRAY},
            },
            "gap": 40,
        }
    )
    ch5.set_title(
        {
            "name": "Horas por setor ou cliente",
            "name_font": {"size": 12, "bold": True, "color": NAVY},
        }
    )
    ch5.set_legend({"none": True})
    ch5.set_plotarea({"border": {"none": True}})
    ch5.set_chartarea({"border": {"none": True}})
    ch5.set_x_axis(
        {
            "min": 0,
            "major_gridlines": {"visible": True, "line": {"color": "#E7E6E6"}},
            "font": {"size": 9},
            "num_format": "#,##0",
            "line": {"none": True},
        }
    )
    ch5.set_y_axis({"font": {"size": 8}, "line": {"none": True}, "reverse": True})
    ch5.set_size({"width": 1037, "height": 260})
    ws.insert_chart("B44", ch5)
    nota_row = 57
    ws.merge_range(
        nota_row,
        1,
        nota_row,
        14,
        "Em Resumo por OT, clique no código para abrir o detalhe. Pendências e ausências são separadas. O percentual usa todas as horas lançadas.",
        f_note,
    )
    ws.set_row(nota_row, 30)
    ordem = [
        "Dashboard",
        "Resumo por OT",
        "Resumo Diário",
        "Resumo por CDO",
        "Resumo por Cliente",
        "Dados Brutos",
        "Arquivos",
    ] + [ot_sheets[o] for o in ots]
    por_nome = {w.name: w for w in wb.worksheets_objs}
    wb.worksheets_objs[:] = [por_nome[n] for n in ordem]
    for i, w in enumerate(wb.worksheets_objs):
        w.index = i
    ws.activate()
    try:
        wb.close()
    except Exception as e:
        sys.exit(
            f"Nao foi possivel gravar {saida}: {e}. Feche o arquivo no Excel e tente de novo."
        )
    # garante que o Excel abra na aba Dashboard
    try:
        import os as _os
        import zipfile as _zf

        _tmp = saida + ".tmp"
        _zin = _zf.ZipFile(saida)
        _zout = _zf.ZipFile(_tmp, "w", _zf.ZIP_DEFLATED)
        for _info in _zin.infolist():
            _data = _zin.read(_info.filename)
            if _info.filename == "xl/workbook.xml":
                _s = _data.decode("utf-8")
                if "activeTab=" not in _s:
                    _s = _s.replace("<workbookView ", '<workbookView activeTab="0" ', 1)
                _data = _s.encode("utf-8")
            _zout.writestr(_info, _data)
        _zout.close()
        _zin.close()
        _os.replace(_tmp, saida)
    except Exception:
        try:
            _os.remove(_tmp)
        except Exception:
            pass
    if usar_cache and cache_dirty:
        try:
            import json as _json

            with open(cache_path, "w", encoding="utf-8") as _f:
                _json.dump({"version": 1, "files": cache}, _f, ensure_ascii=False)
            print("cache salvo:", len(cache), "arquivos", flush=True)
        except Exception as e:
            print("aviso: nao foi possivel salvar cache:", e, flush=True)
    print("gerado:", saida, flush=True)
    print(f"abas: {len(ordem)} | OTs: {', '.join(ots)}")
    exportar(saida, rows, de, ate)


if __name__ == "__main__":
    main()
