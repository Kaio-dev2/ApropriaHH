"""Valida a demonstração sem tocar nas planilhas do usuário."""

import csv
import subprocess
import sys
import tempfile
import unittest
from collections import Counter
from pathlib import Path
from zipfile import ZipFile

import openpyxl

RAIZ = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(RAIZ / "python"))
from classificador import classificar
from leitor_excel import extrair_data_nome, ler_arquivo, achar_arquivos, parse_mes


def conferir_resultado(arquivo):
    """Compara o relatório e a exportação com valores calculados à mão."""
    arquivo = Path(arquivo)
    teste = unittest.TestCase()
    with ZipFile(arquivo) as pacote:
        teste.assertIsNone(pacote.testzip())
        graficos = [
            x
            for x in pacote.namelist()
            if x.startswith("xl/") and "/charts/chart" in x and x.endswith(".xml")
        ]
        teste.assertEqual(len(graficos), 5)
    wb = openpyxl.load_workbook(arquivo, read_only=True)
    try:
        teste.assertEqual(
            wb.sheetnames,
            [
                "Dashboard",
                "Resumo por OT",
                "Resumo Diário",
                "Resumo por CDO",
                "Resumo por Cliente",
                "Dados Brutos",
                "Arquivos",
                "OT 110",
                "OT 220",
                "OT 330",
            ],
        )
        linhas = list(wb["Dados Brutos"].iter_rows(min_row=2, values_only=True))
        teste.assertEqual(len(linhas), 24)
        teste.assertEqual(sum(r[8] for r in linhas), 160)
        teste.assertEqual(sum(r[9] for r in linhas), 4)
        teste.assertEqual(
            Counter(r[11] for r in linhas),
            {"Apropriada": 18, "Ausência": 2, "Não apropriada": 4},
        )
        teste.assertIn("-J5-J7", wb["Resumo por OT"]["J6"].value)
        teste.assertIn("Ausência", wb["Resumo por OT"]["J7"].value)
        teste.assertEqual(wb["Dashboard"]["F5"].value, "PENDENTES")
        teste.assertEqual(wb["Dashboard"]["N5"].value, "AUSÊNCIAS")
        for ot in ("110", "220", "330"):
            teste.assertIn("Pendentes", wb["OT " + ot]["A2"].value)
        teste.assertIn("$D$8", wb["Resumo por OT"]["E5"].value)
        teste.assertRegex(wb["Resumo por CDO"]["C5"].value, r"\$G\$2|\[CDO\]")
    finally:
        wb.close()
    # O modo somente leitura não carrega links internos.
    import warnings

    with warnings.catch_warnings():
        warnings.filterwarnings("ignore", message=".*extension is not supported.*")
        completo = openpyxl.load_workbook(arquivo)
    try:
        for linha in range(5, 8):
            celula = completo["Resumo por OT"].cell(linha, 1)
            teste.assertEqual(celula.hyperlink.location, f"'OT {celula.value}'!A1")
    finally:
        completo.close()
    pasta = arquivo.parent / (arquivo.stem + "_PowerBI")
    with (pasta / "fato_lancamentos.csv").open(encoding="utf-8-sig") as arq:
        fato = list(csv.DictReader(arq, delimiter=";"))
    teste.assertEqual(len(fato), 24)
    horas = Counter()
    for linha in fato:
        horas[linha["Status"]] += float(linha["Total HH"].replace(",", "."))
    teste.assertEqual(horas, {"Apropriada": 116, "Ausência": 16, "Não apropriada": 32})
    with (pasta / "dim_calendario.csv").open(encoding="utf-8-sig") as arq:
        teste.assertEqual(len(list(arq)), 31)


class Demonstracao(unittest.TestCase):
    def test_data_no_nome(self):
        self.assertEqual(str(extrair_data_nome("Aurora 08.06.26.xlsx")), "2026-06-08")
        self.assertIsNone(extrair_data_nome("Aurora 31-02-2026.xlsx"))

    def test_classificacao(self):
        self.assertEqual(classificar("10-1", "Falta"), "Apropriada")
        self.assertEqual(classificar("", "Férias"), "Ausência")
        self.assertEqual(classificar("", "Aguardando código"), "Não apropriada")

    def test_duas_ots_mesma_pessoa(self):
        de, ate, _ = parse_mes("2026-06")
        itens = achar_arquivos(str(RAIZ / "exemplos"), de, ate)
        self.assertEqual(len(itens), 4)
        linhas = ler_arquivo(itens[0])["linhas"]
        self.assertEqual(linhas[0]["matr"], linhas[1]["matr"])
        self.assertNotEqual(linhas[0]["ot"], linhas[1]["ot"])

    def test_relatorio(self):
        with tempfile.TemporaryDirectory() as pasta:
            saida = Path(pasta) / "demo.xlsx"
            subprocess.run(
                [
                    sys.executable,
                    "python/gerar_relatorio.py",
                    "--raiz",
                    "exemplos",
                    "--mes",
                    "2026-06",
                    "--sem-cache",
                    "--saida",
                    str(saida),
                ],
                cwd=RAIZ,
                check=True,
            )
            conferir_resultado(saida)


if __name__ == "__main__":
    unittest.main()
