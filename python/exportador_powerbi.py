"""Exporta as linhas e todos os dias do intervalo solicitado, inclusive dias sem horas."""

import os


def exportar(saida, rows, dmin, dmax):
    # Exportacao para Power BI
    try:
        pasta_pb = os.path.splitext(saida)[0] + "_PowerBI"
        os.makedirs(pasta_pb, exist_ok=True)
        # fato_lancamentos.csv
        fato_path = os.path.join(pasta_pb, "fato_lancamentos.csv")
        with open(fato_path, "w", encoding="utf-8-sig", newline="") as fh:
            fh.write(
                "Cliente;Data;Arquivo;Funcionario;Matricula;OT;CDO;Descricao;HH Normal;HH Extras;Total HH;Status\n"
            )
            for r in rows:
                fh.write(
                    ";".join(
                        [
                            r["setor"],
                            r["data"].strftime("%d/%m/%Y"),
                            r["arquivo"],
                            r["nome"],
                            r["matr"],
                            r["ot"],
                            r["cdo"],
                            r["desc"].replace(";", " "),
                            f"{r['hhn']:.2f}".replace(".", ","),
                            f"{r['hhe']:.2f}".replace(".", ","),
                            f"{r['hhn'] + r['hhe']:.2f}".replace(".", ","),
                            r["status"],
                        ]
                    )
                    + "\n"
                )
        # dim_calendario.csv
        cal_path = os.path.join(pasta_pb, "dim_calendario.csv")
        dias_pt = ["Segunda", "Terca", "Quarta", "Quinta", "Sexta", "Sabado", "Domingo"]
        meses_pt = [
            "Janeiro",
            "Fevereiro",
            "Marco",
            "Abril",
            "Maio",
            "Junho",
            "Julho",
            "Agosto",
            "Setembro",
            "Outubro",
            "Novembro",
            "Dezembro",
        ]
        cur = dmin
        from datetime import timedelta

        with open(cal_path, "w", encoding="utf-8-sig", newline="") as fh:
            fh.write("Data;Ano;Mes;MesNome;Trimestre;Semana;DiaSemana;DiaSemanaNome\n")
            while cur <= dmax:
                fh.write(
                    ";".join(
                        [
                            cur.strftime("%d/%m/%Y"),
                            str(cur.year),
                            f"{cur.month:02d}",
                            meses_pt[cur.month - 1],
                            f"T{(cur.month - 1) // 3 + 1}",
                            f"{cur.isocalendar()[1]:02d}",
                            str(cur.weekday() + 1),
                            dias_pt[cur.weekday()],
                        ]
                    )
                    + "\n"
                )
                cur += timedelta(days=1)
        # medidas.dax
        dax_path = os.path.join(pasta_pb, "medidas.dax")
        with open(dax_path, "w", encoding="utf-8") as fh:
            fh.write("""Total Horas = SUM(fato_lancamentos[Total HH])
Horas Apropriadas = CALCULATE(SUM(fato_lancamentos[Total HH]), fato_lancamentos[Status] = "Apropriada")
Horas Nao Apropriadas = CALCULATE(SUM(fato_lancamentos[Total HH]), fato_lancamentos[Status] = "Não apropriada")
Horas Ausencia = CALCULATE(SUM(fato_lancamentos[Total HH]), fato_lancamentos[Status] = "Ausência")
Horas Extras = SUM(fato_lancamentos[HH Extras])
Lancamentos = COUNTROWS(fato_lancamentos)
Clientes Distintos = DISTINCTCOUNT(fato_lancamentos[Cliente])
OTs Distintas = DISTINCTCOUNT(fato_lancamentos[OT])
% Apropriado = DIVIDE([Horas Apropriadas], [Total Horas], 0)
""")
        # tema_powerbi.json
        import json

        tema = {
            "name": "Relatorio Apropriacoes",
            "dataColors": [
                "#1F3864",
                "#2E75B6",
                "#31859C",
                "#548235",
                "#C55A11",
                "#595959",
            ],
            "background": "#FFFFFF",
            "foreground": "#1F3864",
            "tableAccent": "#1F3864",
        }
        with open(
            os.path.join(pasta_pb, "tema_powerbi.json"), "w", encoding="utf-8"
        ) as fh:
            json.dump(tema, fh, ensure_ascii=False, indent=2)
        # LEIA-ME.txt
        with open(os.path.join(pasta_pb, "LEIA-ME.txt"), "w", encoding="utf-8") as fh:
            fh.write("""Exportacao para Power BI
=======================

Arquivos gerados:
  fato_lancamentos.csv   - tabela fato com todos os lancamentos
  dim_calendario.csv     - dimensao calendario (Data, Ano, Mes, ...)
  medidas.dax            - medidas DAX prontas para colar no Power BI
  tema_powerbi.json      - tema visual (cores navy/azul/verde)

Como usar no Power BI Desktop:
  1. Obter Dados -> Texto/CSV -> selecione fato_lancamentos.csv
     (codificacao UTF-8, delimitador ; , decimal ,)
  2. Repita para dim_calendario.csv
  3. Na visao Modelo, relacione dim_calendario[Data] (1) -> fato_lancamentos[Data] (*)
  4. Cole as medidas de medidas.dax na tabela fato_lancamentos
  5. (Opcional) Aplicar tema: Exibicao -> Temas -> Procurar temas -> tema_powerbi.json

Observacao: as datas estao no formato dd/mm/aaaa.
""")
        print("Power BI:", pasta_pb, flush=True)
    except Exception as e:
        print("aviso Power BI:", e, flush=True)
