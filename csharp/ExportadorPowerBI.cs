using System.Globalization;
using System.IO.Compression;
using System.Text;
using System.Text.RegularExpressions;
using System.Xml;

partial class Program
{
    static void ExportarPowerBI(string saida, List<Linha> rows, DateTime d0, DateTime d1)
    {
        var saidaFile = new FileInfo(saida);
        var parent = saidaFile.Directory ?? new DirectoryInfo(".");
        var nameNoExt = Path.GetFileNameWithoutExtension(saida);
        var pasta = Path.Combine(parent.FullName, nameNoExt + "_PowerBI");
        Directory.CreateDirectory(pasta);
        // fato_lancamentos.csv
        using (var sw = new StreamWriter(Path.Combine(pasta, "fato_lancamentos.csv"), false, new System.Text.UTF8Encoding(true)))
        {
            sw.WriteLine("Cliente;Data;Arquivo;Funcionario;Matricula;OT;CDO;Descricao;HH Normal;HH Extras;Total HH;Status");
            foreach (var r in rows)
            {
                sw.WriteLine(string.Join(";",
                    Esc(r.Setor), r.Data.ToString("dd/MM/yyyy"), Esc(r.Arquivo), Esc(r.Nome), Esc(r.Matr), Esc(r.Ot), Esc(r.Cdo),
                    Esc((r.Desc ?? "").Replace(";", " ")),
                    r.Hhn.ToString("F2", System.Globalization.CultureInfo.InvariantCulture).Replace(".", ","),
                    r.Hhe.ToString("F2", System.Globalization.CultureInfo.InvariantCulture).Replace(".", ","),
                    (r.Hhn + r.Hhe).ToString("F2", System.Globalization.CultureInfo.InvariantCulture).Replace(".", ","),
                    Esc(r.Status)));
            }
        }
        // dim_calendario.csv
        var diasPt = new[] { "Segunda", "Terca", "Quarta", "Quinta", "Sexta", "Sabado", "Domingo" };
        var mesesPt = new[] { "Janeiro", "Fevereiro", "Marco", "Abril", "Maio", "Junho", "Julho", "Agosto", "Setembro", "Outubro", "Novembro", "Dezembro" };
        using (var sw = new StreamWriter(Path.Combine(pasta, "dim_calendario.csv"), false, new System.Text.UTF8Encoding(true)))
        {
            sw.WriteLine("Data;Ano;Mes;MesNome;Trimestre;Semana;DiaSemana;DiaSemanaNome");
            for (var cur = d0.Date; cur <= d1.Date; cur = cur.AddDays(1))
            {
                var sem = System.Globalization.CultureInfo.InvariantCulture.Calendar.GetWeekOfYear(cur, System.Globalization.CalendarWeekRule.FirstFourDayWeek, DayOfWeek.Monday);
                sw.WriteLine(string.Join(";",
                    cur.ToString("dd/MM/yyyy"), cur.Year.ToString(), cur.Month.ToString("00"),
                    mesesPt[cur.Month - 1], "T" + ((cur.Month - 1) / 3 + 1),
                    sem.ToString("00"), ((int)cur.DayOfWeek == 0 ? 7 : (int)cur.DayOfWeek).ToString(),
                    diasPt[((int)cur.DayOfWeek == 0 ? 6 : (int)cur.DayOfWeek - 1)]));
            }
        }
        // medidas.dax
        File.WriteAllText(Path.Combine(pasta, "medidas.dax"), @"Total Horas = SUM(fato_lancamentos[Total HH])
Horas Apropriadas = CALCULATE(SUM(fato_lancamentos[Total HH]), fato_lancamentos[Status] = ""Apropriada"")
Horas Nao Apropriadas = CALCULATE(SUM(fato_lancamentos[Total HH]), fato_lancamentos[Status] = ""Não apropriada"")
Horas Ausencia = CALCULATE(SUM(fato_lancamentos[Total HH]), fato_lancamentos[Status] = ""Ausência"")
Horas Extras = SUM(fato_lancamentos[HH Extras])
Lancamentos = COUNTROWS(fato_lancamentos)
Clientes Distintos = DISTINCTCOUNT(fato_lancamentos[Cliente])
OTs Distintas = DISTINCTCOUNT(fato_lancamentos[OT])
% Apropriado = DIVIDE([Horas Apropriadas], [Total Horas], 0)
", System.Text.Encoding.UTF8);
        // tema_powerbi.json
        File.WriteAllText(Path.Combine(pasta, "tema_powerbi.json"), @"{
  ""name"": ""Relatorio Apropriacoes"",
  ""dataColors"": [""#1F3864"",""#2E75B6"",""#31859C"",""#548235"",""#C55A11"",""#595959""],
  ""background"": ""#FFFFFF"",
  ""foreground"": ""#1F3864"",
  ""tableAccent"": ""#1F3864""
}", System.Text.Encoding.UTF8);
        // LEIA-ME.txt
        File.WriteAllText(Path.Combine(pasta, "LEIA-ME.txt"), @"Exportacao para Power BI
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
", System.Text.Encoding.UTF8);
    }
    static string Esc(string s) { return s == null ? "" : s.Replace(";", ","); }

    class OtComparer : IComparer<string>
    {
        public int Compare(string a, string b)
        {
            bool ad = a.All(char.IsDigit);
            bool bd = b.All(char.IsDigit);
            if (ad && bd) {
                int ordem = System.Numerics.BigInteger.Parse(a).CompareTo(System.Numerics.BigInteger.Parse(b));
                return ordem != 0 ? ordem : string.CompareOrdinal(a,b);
            }
            if (ad) return -1;
            if (bd) return 1;
            return string.Compare(a, b, StringComparison.Ordinal);
        }
    }
}
