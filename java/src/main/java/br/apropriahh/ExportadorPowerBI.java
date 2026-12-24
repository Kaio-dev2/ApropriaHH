package br.apropriahh;

import br.apropriahh.Relatorio.Linha;
import java.io.*;
import java.time.LocalDate;
import java.time.format.DateTimeFormatter;
import java.util.*;

/** Mantém os dados detalhados separados do calendário usado nos filtros. */
final class ExportadorPowerBI {
  static void exportarPowerBI(String saida, List<Linha> rows, LocalDate d0, LocalDate d1)
      throws Exception {
    File saidaFile = new File(saida);
    File parent = saidaFile.getAbsoluteFile().getParentFile();
    if (parent == null) parent = new File(".");
    String base = saidaFile.getName();
    int dot = base.lastIndexOf('.');
    String nameNoExt = (dot > 0) ? base.substring(0, dot) : base;
    File pasta = new File(parent, nameNoExt + "_PowerBI");
    pasta.mkdirs();
    DateTimeFormatter df = DateTimeFormatter.ofPattern("dd/MM/yyyy");
    try (PrintWriter pw =
        new PrintWriter(
            new OutputStreamWriter(
                new FileOutputStream(new File(pasta, "fato_lancamentos.csv")), "UTF-8"))) {
      pw.print('\uFEFF');
      pw.println(
          "Cliente;Data;Arquivo;Funcionario;Matricula;OT;CDO;Descricao;HH Normal;HH Extras;Total"
              + " HH;Status");
      for (Linha r : rows) {
        pw.println(
            String.join(
                ";",
                esc(r.setor),
                r.data.format(df),
                esc(r.arquivo),
                esc(r.nome),
                esc(r.matr),
                esc(r.ot),
                esc(r.cdo),
                esc(r.desc == null ? "" : r.desc.replace(";", " ")),
                String.format(Locale.US, "%.2f", r.hhn).replace(".", ","),
                String.format(Locale.US, "%.2f", r.hhe).replace(".", ","),
                String.format(Locale.US, "%.2f", r.hhn + r.hhe).replace(".", ","),
                esc(r.status)));
      }
    }
    String[] diasPt = {"Segunda", "Terca", "Quarta", "Quinta", "Sexta", "Sabado", "Domingo"};
    String[] mesesPt = {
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
      "Dezembro"
    };
    try (PrintWriter pw =
        new PrintWriter(
            new OutputStreamWriter(
                new FileOutputStream(new File(pasta, "dim_calendario.csv")), "UTF-8"))) {
      pw.print('\uFEFF');
      pw.println("Data;Ano;Mes;MesNome;Trimestre;Semana;DiaSemana;DiaSemanaNome");
      LocalDate cur = d0;
      while (!cur.isAfter(d1)) {
        int sem = cur.get(java.time.temporal.WeekFields.ISO.weekOfWeekBasedYear());
        pw.println(
            String.join(
                ";",
                cur.format(df),
                String.valueOf(cur.getYear()),
                String.format("%02d", cur.getMonthValue()),
                mesesPt[cur.getMonthValue() - 1],
                "T" + ((cur.getMonthValue() - 1) / 3 + 1),
                String.format("%02d", sem),
                String.valueOf(cur.getDayOfWeek().getValue()),
                diasPt[cur.getDayOfWeek().getValue() - 1]));
        cur = cur.plusDays(1);
      }
    }
    try (PrintWriter pw =
        new PrintWriter(
            new OutputStreamWriter(
                new FileOutputStream(new File(pasta, "medidas.dax")), "UTF-8"))) {
      pw.println("Total Horas = SUM(fato_lancamentos[Total HH])");
      pw.println(
          "Horas Apropriadas = CALCULATE(SUM(fato_lancamentos[Total HH]), fato_lancamentos[Status]"
              + " = \"Apropriada\")");
      pw.println(
          "Horas Nao Apropriadas = CALCULATE(SUM(fato_lancamentos[Total HH]),"
              + " fato_lancamentos[Status] = \"Não apropriada\")");
      pw.println(
          "Horas Ausencia = CALCULATE(SUM(fato_lancamentos[Total HH]), fato_lancamentos[Status] ="
              + " \"Ausência\")");
      pw.println("Horas Extras = SUM(fato_lancamentos[HH Extras])");
      pw.println("Lancamentos = COUNTROWS(fato_lancamentos)");
      pw.println("Clientes Distintos = DISTINCTCOUNT(fato_lancamentos[Cliente])");
      pw.println("OTs Distintas = DISTINCTCOUNT(fato_lancamentos[OT])");
      pw.println("% Apropriado = DIVIDE([Horas Apropriadas], [Total Horas], 0)");
    }
    try (PrintWriter pw =
        new PrintWriter(
            new OutputStreamWriter(
                new FileOutputStream(new File(pasta, "tema_powerbi.json")), "UTF-8"))) {
      pw.println("{");
      pw.println("  \"name\": \"Relatorio Apropriacoes\",");
      pw.println(
          "  \"dataColors\":"
              + " [\"#1F3864\",\"#2E75B6\",\"#31859C\",\"#548235\",\"#C55A11\",\"#595959\"],");
      pw.println("  \"background\": \"#FFFFFF\",");
      pw.println("  \"foreground\": \"#1F3864\",");
      pw.println("  \"tableAccent\": \"#1F3864\"");
      pw.println("}");
    }
    try (PrintWriter pw =
        new PrintWriter(
            new OutputStreamWriter(
                new FileOutputStream(new File(pasta, "LEIA-ME.txt")), "UTF-8"))) {
      pw.println("Exportacao para Power BI");
      pw.println("=======================");
      pw.println();
      pw.println("Arquivos gerados:");
      pw.println("  fato_lancamentos.csv   - tabela fato com todos os lancamentos");
      pw.println("  dim_calendario.csv     - dimensao calendario (Data, Ano, Mes, ...)");
      pw.println("  medidas.dax            - medidas DAX prontas para colar no Power BI");
      pw.println("  tema_powerbi.json      - tema visual (cores navy/azul/verde)");
      pw.println();
      pw.println("Como usar no Power BI Desktop:");
      pw.println("  1. Obter Dados -> Texto/CSV -> selecione fato_lancamentos.csv");
      pw.println("     (codificacao UTF-8, delimitador ; , decimal ,)");
      pw.println("  2. Repita para dim_calendario.csv");
      pw.println(
          "  3. Na visao Modelo, relacione dim_calendario[Data] (1) -> fato_lancamentos[Data] (*)");
      pw.println("  4. Cole as medidas de medidas.dax na tabela fato_lancamentos");
      pw.println(
          "  5. (Opcional) Aplicar tema: Exibicao -> Temas -> Procurar temas -> tema_powerbi.json");
      pw.println();
      pw.println("Observacao: as datas estao no formato dd/mm/aaaa.");
    }
  }

  static String esc(String s) {
    return s == null ? "" : s.replace(";", ",");
  }
}
