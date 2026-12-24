using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.IO.Compression;
using System.Linq;
using System.Text;
using System.Text.RegularExpressions;
using System.Xml;
using System.Xml.Linq;
using ClosedXML.Excel;
using System.Runtime.InteropServices;
using System.Windows.Forms;

partial class Program
{
    static readonly Regex ReData = new Regex(@"(\d{2})[-.](\d{2})[-.](\d{2,4})", RegexOptions.Compiled);
    static readonly Regex ReSemana = new Regex(@"semana\s*0?(\d{1,2})\s*[-_ ]?\s*(\d{4})", RegexOptions.Compiled | RegexOptions.IgnoreCase);

    static DateTime? ExtrairData(string nome)
    {
        var m = ReData.Match(nome);
        if (!m.Success) return null;
        int d = int.Parse(m.Groups[1].Value);
        int mo = int.Parse(m.Groups[2].Value);
        int y = int.Parse(m.Groups[3].Value);
        if (y < 100) y += 2000;
        try { return new DateTime(y, mo, d); } catch { return null; }
    }

    static string RotuloArquivo(string nome)
    {
        var m = ReData.Match(nome);
        string base_ = m.Success ? nome.Substring(0, m.Index) : Path.GetFileNameWithoutExtension(nome);
        base_ = base_.Trim(' ', '.', '-', '_');
        if (string.IsNullOrEmpty(base_)) base_ = Path.GetFileNameWithoutExtension(nome);
        return base_;
    }

    internal static string SemAcento(string s)
    {
        if (string.IsNullOrEmpty(s)) return "";
        var n = s.Normalize(NormalizationForm.FormD);
        var sb = new StringBuilder();
        foreach (char c in n)
        {
            var uc = CharUnicodeInfo.GetUnicodeCategory(c);
            if (uc != UnicodeCategory.NonSpacingMark) sb.Append(c);
        }
        return sb.ToString().Normalize(NormalizationForm.FormC);
    }

    static string Texto(object v)
    {
        if (v == null) return "";
        if (v is bool b) return b ? "TRUE" : "FALSE";
        if (v is double d && d == Math.Floor(d)) return ((long)d).ToString();
        if (v is float f && f == Math.Floor(f)) return ((long)f).ToString();
        return v.ToString().Trim();
    }

    static double Numero(object v)
    {
        if (v == null) return 0;
        if (v is double d) return d;
        if (v is int i) return i;
        if (v is long l) return l;
        if (v is decimal dec) return (double)dec;
        string s = v.ToString().Trim().Replace(",", ".");
        if (double.TryParse(s, NumberStyles.Any, CultureInfo.InvariantCulture, out double r)) return r;
        return 0;
    }

    static string NormalizaOt(object v)
    {
        string s = Texto(v).Trim();
        while (s.EndsWith(".") || s.EndsWith(" ")) s = s.Substring(0, s.Length - 1).Trim();
        if (s.EndsWith(".0")) s = s.Substring(0, s.Length - 2);
        if (string.IsNullOrEmpty(s)) return "N/A";
        return s;
    }

    static string DataIso(DateTime d)
    {
        var iso = ISOWeek.GetWeekOfYear(d);
        return $"{iso:00}-{d.Year}";
    }

    static string SemanaDaPasta(string caminho)
    {
        var m = ReSemana.Match(caminho ?? "");
        if (!m.Success) return "";
        return $"{int.Parse(m.Groups[1].Value):00}-{m.Groups[2].Value}";
    }

    static string Br(double v) => v.ToString("#,##0.00", new CultureInfo("pt-BR"));

    // ---- estilo (paleta igual Python/Java) ----
    static readonly XLColor CNavy = XLColor.FromHtml("#1F3864");
    static readonly XLColor CBlue = XLColor.FromHtml("#2E75B6");
    static readonly XLColor CTeal = XLColor.FromHtml("#31859C");
    static readonly XLColor CGreen = XLColor.FromHtml("#548235");
    static readonly XLColor COrange = XLColor.FromHtml("#C55A11");
    static readonly XLColor CGray = XLColor.FromHtml("#595959");
    static readonly XLColor CLBlue = XLColor.FromHtml("#DDEBF7");
    static readonly XLColor CAlt = XLColor.FromHtml("#F2F7FC");
    static readonly XLColor CBorder = XLColor.FromHtml("#BFBFBF");
    static readonly string[] FmtNum = { null, null, "#,##0.00", "#,##0.00", "#,##0.00", "0.0%", "#,##0", "#,##0.00", "0.0%" };

    static void Titulo(IXLWorksheet ws, int c1, int c2, string texto)
    {
        var r = ws.Range(1, c1, 1, c2);
        r.Merge().Value = texto;
        r.Style.Font.Bold = true; r.Style.Font.FontSize = 18; r.Style.Font.FontColor = XLColor.White;
        r.Style.Fill.BackgroundColor = CNavy;
        r.Style.Alignment.Vertical = XLAlignmentVerticalValues.Center; r.Style.Alignment.Indent = 1;
        ws.Row(1).Height = 30;
    }

    static void Subtitulo(IXLWorksheet ws, int c1, int c2, string texto)
    {
        var r = ws.Range(2, c1, 2, c2);
        r.Merge().Value = texto;
        r.Style.Font.Italic = true; r.Style.Font.FontSize = 10; r.Style.Font.FontColor = CGray;
        r.Style.Fill.BackgroundColor = CLBlue;
        r.Style.Alignment.Vertical = XLAlignmentVerticalValues.Center; r.Style.Alignment.Indent = 1;
        ws.Row(2).Height = 20;
    }

    static void Cabecalho(IXLRange r)
    {
        r.Style.Font.Bold = true;
        r.Style.Font.FontColor = XLColor.White;
        r.Style.Fill.BackgroundColor = CNavy;
        r.Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;
        r.Style.Alignment.Vertical = XLAlignmentVerticalValues.Center;
        r.Style.Border.OutsideBorder = XLBorderStyleValues.Thin;
        r.Style.Border.InsideBorder = XLBorderStyleValues.Thin;
        r.Style.Border.OutsideBorderColor = XLColor.White;
        r.Style.Border.InsideBorderColor = XLColor.White;
    }

    static void CorpoTabela(IXLWorksheet ws, int r1, int r2, int c1, int c2, string[] fmt)
    {
        if (r2 < r1) return;
        var body = ws.Range(r1, c1, r2, c2);
        body.Style.Border.OutsideBorder = XLBorderStyleValues.Thin;
        body.Style.Border.InsideBorder = XLBorderStyleValues.Thin;
        body.Style.Border.OutsideBorderColor = CBorder;
        body.Style.Border.InsideBorderColor = CBorder;
        body.Style.Alignment.Vertical = XLAlignmentVerticalValues.Center;
        for (int i = 0; fmt != null && i < fmt.Length; i++)
            if (fmt[i] != null) ws.Range(r1, c1 + i, r2, c1 + i).Style.NumberFormat.Format = fmt[i];
        for (int rr = r1; rr <= r2; rr++)
        {
            if (((rr - r1) % 2) == 0) continue;
            ws.Range(rr, c1, rr, c2).Style.Fill.BackgroundColor = CAlt;
        }
    }

    static void TotalLinha(IXLWorksheet ws, int rw, int c1, int c2, string[] fmt)
    {
        var tr = ws.Range(rw, c1, rw, c2);
        tr.Style.Fill.BackgroundColor = CNavy;
        tr.Style.Font.Bold = true;
        tr.Style.Font.FontColor = XLColor.White;
        tr.Style.Border.OutsideBorder = XLBorderStyleValues.Thin;
        tr.Style.Border.InsideBorder = XLBorderStyleValues.Thin;
        tr.Style.Border.OutsideBorderColor = CBorder;
        tr.Style.Border.InsideBorderColor = CBorder;
        tr.Style.Alignment.Vertical = XLAlignmentVerticalValues.Center;
        for (int i = 0; fmt != null && i < fmt.Length; i++)
            if (fmt[i] != null) ws.Cell(rw, c1 + i).Style.NumberFormat.Format = fmt[i];
    }


    static DateTime ParseData(string s) => DateTime.ParseExact(s.Trim(), "dd-MM-yyyy", CultureInfo.InvariantCulture);

    static (DateTime de, DateTime ate, string rotulo) ParseMes(string s)
    {
        var p = s.Trim().Split(new[] { '-', '/' });
        int ano, mes;
        if (p[0].Length == 4) { ano = int.Parse(p[0]); mes = int.Parse(p[1]); }
        else { ano = int.Parse(p[1]); mes = int.Parse(p[0]); }
        var de = new DateTime(ano, mes, 1);
        var ate = de.AddMonths(1).AddDays(-1);
        return (de, ate, $"{ano:0000}-{mes:00}");
    }


    class Item
    {
        public string Caminho, Rel, Pasta, Arquivo, CliNome;
        public DateTime DataNome;
        public DateTime Mtime;
    }

    class Linha
    {
        public string Setor { get; set; }
        public string Arquivo { get; set; }
        public string Pasta { get; set; }
        public string Nome { get; set; }
        public string Matr { get; set; }
        public string Ot { get; set; }
        public string Cdo { get; set; }
        public string Desc { get; set; }
        public string Status { get; set; }
        public DateTime Data { get; set; }
        public double Hhn { get; set; }
        public double Hhe { get; set; }
    }

    class CachedArquivo
    {
        public DateTime Mtime { get; set; }
        public DateTime Data { get; set; }
        public string Setor { get; set; }
        public DateTime? G1Data { get; set; }
        public List<Linha> Linhas { get; set; } = new List<Linha>();
    }

    class Res
    {
        public DateTime Data;
        public string Setor;
        public DateTime? G1Data;
        public List<Linha> Linhas = new List<Linha>();
    }

    [DllImport("kernel32.dll")]
    static extern bool FreeConsole();

    [STAThread]
    static void Main(string[] args)
    {
        if (args.Length == 0)
        {
            FreeConsole();
            Application.EnableVisualStyles();
            Application.SetCompatibleTextRenderingDefault(false);
            Application.Run(new JanelaPrincipal());
            return;
        }
        RunConsole(args);
    }

    static bool Bloqueado(string caminho)
    {
        if (!File.Exists(caminho)) return false;
        try
        {
            using (var fs = new FileStream(caminho, FileMode.Open, FileAccess.ReadWrite, FileShare.None)) { }
            return false;
        }
        catch
        {
            return true;
        }
    }

    // A janela e o terminal compartilham o mesmo cache local por usuário.
    internal static string CaminhoCache => Path.Combine(
        Environment.GetFolderPath(Environment.SpecialFolder.UserProfile),
        ".apropriahh_cache_cs.json");

    public static void RunConsole(string[] args)
    {
        var sw = System.Diagnostics.Stopwatch.StartNew();
        string raiz = "exemplos";
        string de = null, ate = null, cliente = null, saida = null;
        bool usarCache = true;
        bool limparCache = false;
        for (int i = 0; i < args.Length; i++)
        {
            switch (args[i])
            {
                case "--raiz": raiz = args[++i]; break;
                case "--de": de = args[++i]; break;
                case "--ate": ate = args[++i]; break;
                case "--mes":
                    {
                        var p = args[++i].Split('-');
                        int y = int.Parse(p[0]); int m = int.Parse(p[1]);
                        de = new DateTime(y, m, 1).ToString("dd-MM-yyyy");
                        ate = new DateTime(y, m, DateTime.DaysInMonth(y, m)).ToString("dd-MM-yyyy");
                        break;
                    }
                case "--cliente": cliente = args[++i]; break;
                case "--saida": saida = args[++i]; break;
                case "--sem-cache": usarCache = false; break;
                case "--limpar-cache": limparCache = true; break;
            }
        }
        DateTime d0, d1;
        if (de != null && ate != null)
        {
            d0 = DateTime.ParseExact(de, "dd-MM-yyyy", CultureInfo.InvariantCulture);
            d1 = DateTime.ParseExact(ate, "dd-MM-yyyy", CultureInfo.InvariantCulture);
        }
        else
        {
            var hoje = DateTime.Today;
            d0 = new DateTime(hoje.Year, hoje.Month, 1);
            d1 = d0.AddMonths(1).AddDays(-1);
        }
        if (saida == null) saida = $"relatorio_{d0:dd-MM-yyyy} a {d1:dd-MM-yyyy}.xlsx";
        if (!saida.ToLowerInvariant().EndsWith(".xlsx")) saida += ".xlsx";

        string cachePath = CaminhoCache;
        if (limparCache)
        {
            try { if (File.Exists(cachePath)) File.Delete(cachePath); Console.WriteLine("cache removido: " + cachePath); }
            catch (Exception e) { Console.WriteLine("erro ao remover cache: " + e.Message); }
            return;
        }
        var cache = new Dictionary<string, CachedArquivo>(StringComparer.OrdinalIgnoreCase);
        bool cacheDirty = false;
        if (usarCache && File.Exists(cachePath))
        {
            try
            {
                var json = File.ReadAllText(cachePath);
                var doc = System.Text.Json.JsonSerializer.Deserialize<Dictionary<string, CachedArquivo>>(json);
                if (doc != null) cache = doc;
                Console.WriteLine($"cache: {cache.Count} arquivos em cache");
            }
            catch (Exception e) { Console.WriteLine("aviso: cache ilegivel, ignorando: " + e.Message); cache = new Dictionary<string, CachedArquivo>(StringComparer.OrdinalIgnoreCase); }
        }

        // pasta de saida: falha agora; arquivo aberto -> salva com outro nome
        string pastaSaida = Path.GetDirectoryName(Path.GetFullPath(saida));
        if (!string.IsNullOrEmpty(pastaSaida) && !Directory.Exists(pastaSaida))
        {
            Console.WriteLine("A pasta de saida nao existe: " + pastaSaida);
            return;
        }
        if (Bloqueado(saida))
        {
            string saidaOrig = saida;
            string dir = string.IsNullOrEmpty(pastaSaida) ? "." : pastaSaida;
            string name = Path.GetFileNameWithoutExtension(saida);
            string ext = Path.GetExtension(saida);
            int kk = 2;
            string novo = saida;
            while (true)
            {
                novo = Path.Combine(dir, name + " (" + kk + ")" + ext);
                if (!File.Exists(novo) && !Bloqueado(novo)) break;
                kk++;
            }
            Console.WriteLine("aviso: " + saidaOrig + " esta aberto/bloqueado; salvando em " + novo);
            saida = novo;
        }

        // varredura
        var achados = new List<Item>();
        foreach (var f in Directory.EnumerateFiles(raiz, "*.xlsx", SearchOption.AllDirectories))
        {
            var nome = Path.GetFileName(f);
            if (nome.StartsWith("~$")) continue;
            var dn = ExtrairData(nome);
            if (dn == null) continue;
            if (dn.Value.Date < d0.Date || dn.Value.Date > d1.Date) continue;
            var fi = new FileInfo(f);
            achados.Add(new Item
            {
                Caminho = f,
                Rel = Path.GetRelativePath(raiz, f),
                Pasta = Path.GetDirectoryName(Path.GetRelativePath(raiz, f)),
                Arquivo = nome,
                CliNome = RotuloArquivo(nome),
                DataNome = dn.Value.Date,
                Mtime = fi.LastWriteTime
            });
        }
        achados.Sort((a, b) => { int c = a.DataNome.CompareTo(b.DataNome); if (c != 0) return c; c = string.Compare(a.CliNome, b.CliNome, StringComparison.OrdinalIgnoreCase); if (c != 0) return c; return b.Mtime.CompareTo(a.Mtime); });

        // leitura em paralelo + dedup
        var resultados = new (Item it, Res res, Exception err)[achados.Count];
        int cacheHits = 0;
        var toRead = new List<int>();
        for (int i = 0; i < achados.Count; i++)
        {
            var it = achados[i];
            if (usarCache && cache.TryGetValue(it.Caminho, out var c) && c.Mtime == it.Mtime)
            {
                var res = new Res { Data = c.Data, Setor = c.Setor, G1Data = c.G1Data, Linhas = new List<Linha>(c.Linhas ?? new List<Linha>()) };
                resultados[i] = (it, res, null);
                cacheHits++;
                Console.WriteLine($"  [{i + 1}/{achados.Count}] {it.Rel} (cache)");
            }
            else toRead.Add(i);
        }
        foreach (var i in toRead)
        {
            var it = achados[i];
            Console.WriteLine($"  [{i + 1}/{achados.Count}] {it.Rel}");
        }
        System.Threading.Tasks.Parallel.ForEach(toRead, new System.Threading.Tasks.ParallelOptions { MaxDegreeOfParallelism = 8 }, i =>
        {
            var it = achados[i];
            try
            {
                var r = LerXml(it);
                if (usarCache)
                {
                    cache[it.Caminho] = new CachedArquivo { Mtime = it.Mtime, Data = r.Data, Setor = r.Setor, G1Data = r.G1Data, Linhas = new List<Linha>(r.Linhas) };
                    cacheDirty = true;
                }
                resultados[i] = (it, r, null);
            }
            catch (Exception e) { resultados[i] = (it, null, e); }
        });
        Console.WriteLine($"cache: {cacheHits} reutilizados, {toRead.Count} lidos");

        var vistos = new Dictionary<string, (Item it, Res res)>();
        var ignorados = new List<(Item it, Item fica)>();
        var info = new List<(Item it, int linhas, double hhn, double hhe, string setor, DateTime data, string obs, bool erro)>();
        var rows = new List<Linha>();

        foreach (var (it, res, err) in resultados)
        {
            if (err != null)
            {
                info.Add((it, 0, 0, 0, "", it.DataNome, $"ERRO: {err.Message}", true));
                continue;
            }
            string setor = (res.Setor ?? it.CliNome).Trim();
            if (!string.IsNullOrEmpty(cliente))
            {
                string up = SemAcento(setor + " " + it.CliNome).ToUpperInvariant();
                if (!up.Contains(SemAcento(cliente).ToUpperInvariant()))
                {
                    info.Add((it, res.Linhas.Count, res.Linhas.Sum(l => l.Hhn), res.Linhas.Sum(l => l.Hhe), setor, res.Data, "Ignorado: cliente fora do filtro", true));
                    continue;
                }
            }
            // Escolha uma revisão por dia e setor. Uma matrícula pode ter várias OTs.
            string chave = SemAcento(setor).ToUpperInvariant() + "|" + it.DataNome.ToString("yyyy-MM-dd");
            if (vistos.TryGetValue(chave, out var prev))
            {
                if (it.Mtime > prev.it.Mtime || (it.Mtime == prev.it.Mtime && string.Compare(it.Rel, prev.it.Rel, StringComparison.Ordinal) < 0))
                {
                    vistos[chave] = (it, res);
                    ignorados.Add((prev.it, it));
                }
                else ignorados.Add((it, prev.it));
            }
            else vistos[chave] = (it, res);
        }

        foreach (var kv in vistos)
        {
            var (it, res) = kv.Value;
            rows.AddRange(res.Linhas);
            string setor = (res.Setor ?? it.CliNome).Trim();
            var obs = new List<string>();
            if (res.G1Data.HasValue && res.G1Data.Value != it.DataNome)
                obs.Add($"data no arquivo (G1={res.G1Data.Value:dd-MM-yyyy}) != nome; vale o nome");
            info.Add((it, res.Linhas.Count, res.Linhas.Sum(l => l.Hhn), res.Linhas.Sum(l => l.Hhe), setor, res.Data, obs.Count == 0 ? "OK" : string.Join("; ", obs), false));
        }
        info.Sort((a, b) => { int c = a.data.CompareTo(b.data); if (c != 0) return c; return string.Compare(a.setor, b.setor, StringComparison.Ordinal); });
        foreach (var (it, fica) in ignorados)
            info.Add((it, 0, 0, 0, "", it.DataNome, $"Duplicado ignorado (ficou {fica.Rel})", true));

        if (rows.Count == 0)
        {
            if (!string.IsNullOrEmpty(cliente))
            {
                var disp = resultados.Where(x => x.err == null && x.res.Linhas.Count > 0)
                    .Select(x => (x.res.Setor ?? x.it.CliNome).Trim()).Distinct().OrderBy(x => x).ToList();
                Console.WriteLine($"Nenhuma linha para o cliente '{cliente}'. Clientes com dados: {string.Join(", ", disp)}");
            }
            else Console.WriteLine("Nenhuma linha lida.");
            return;
        }

        double totHhn = rows.Sum(l => l.Hhn);
        double totHhe = rows.Sum(l => l.Hhe);
        double totGeral = totHhn + totHhe;
        double totAprop = rows.Where(l => l.Status == "Apropriada").Sum(l => l.Hhn + l.Hhe);
        double totNao = totGeral - totAprop;
        int nAus = rows.Count(l => l.Status == "Ausência");
        int nArquivos = info.Count(x => !x.erro);
        var setoresSet = new HashSet<string>(rows.Select(l => l.Setor));
        int nClientes = setoresSet.Count;
        var dmin = rows.Min(l => l.Data);
        var dmax = rows.Max(l => l.Data);

        var byOt = new SortedDictionary<string, double[]>(new OtComparer());
        foreach (var l in rows)
        {
            if (!byOt.ContainsKey(l.Ot)) byOt[l.Ot] = new double[] { 0, 0, 0 };
            byOt[l.Ot][0] += l.Hhn; byOt[l.Ot][1] += l.Hhe; byOt[l.Ot][2] += 1;
        }
        var ots = byOt.Keys.ToList();
        var otsDesc = ots.OrderByDescending(o => byOt[o][0] + byOt[o][1]).ToList();

        var byDia = new SortedDictionary<DateTime, double[]>();
        foreach (var l in rows)
        {
            if (!byDia.ContainsKey(l.Data)) byDia[l.Data] = new double[] { 0, 0, 0 };
            byDia[l.Data][0] += l.Hhn; byDia[l.Data][1] += l.Hhe; byDia[l.Data][2] += 1;
        }
        var dias = byDia.Keys.ToList();

        var byCdo = new SortedDictionary<string, object[]>();
        foreach (var l in rows)
        {
            if (!byCdo.ContainsKey(l.Cdo)) byCdo[l.Cdo] = new object[] { 0.0, 0.0, l.Desc, new SortedSet<string>(), new SortedSet<string>() };
            var b = byCdo[l.Cdo];
            b[0] = (double)b[0] + l.Hhn;
            b[1] = (double)b[1] + l.Hhe;
            b[2] = l.Desc;
            ((SortedSet<string>)b[3]).Add(l.Ot);
            ((SortedSet<string>)b[4]).Add(l.Setor);
        }
        var cdos = byCdo.Keys.OrderByDescending(c => (double)byCdo[c][0] + (double)byCdo[c][1]).ToList();

        var byCli = new SortedDictionary<string, double[]>();
        foreach (var l in rows)
        {
            if (!byCli.ContainsKey(l.Setor)) byCli[l.Setor] = new double[] { 0, 0, 0, 0 };
            var b = byCli[l.Setor];
            double hh = l.Hhn + l.Hhe;
            b[0] += l.Hhn; b[1] += l.Hhe; b[2] += 1;
            if (l.Status == "Apropriada") b[3] += hh;
        }
        var clis = byCli.Keys.OrderByDescending(c => byCli[c][0] + byCli[c][1]).ToList();

        // ---- workbook ----
        using var wb = new XLWorkbook();
        wb.FullCalculationOnLoad = true;
        // 1) DADOS BRUTOS
        var wsDb = wb.Worksheets.Add("Dados Brutos");
        wsDb.TabColor = XLColor.FromHtml("#595959");
        wsDb.ShowGridLines = false;
        string[] colBr = { "Cliente", "Data", "Arquivo", "Funcionário", "Matrícula", "OT", "CDO", "Descrição", "HH Normal", "HH Extras", "Total HH", "Status" };
        int[] largBr = { 16, 11, 40, 30, 11, 8, 13, 60, 11, 11, 11, 16 };
        for (int i = 0; i < largBr.Length; i++) wsDb.Column(i + 1).Width = largBr[i];
        for (int c = 0; c < colBr.Length; c++) wsDb.Cell(1, c + 1).Value = colBr[c];
        Cabecalho(wsDb.Range(1, 1, 1, 12));
        wsDb.Row(1).Height = 24;
        int r = 2;
        foreach (var l in rows)
        {
            wsDb.Cell(r, 1).Value = l.Setor;
            wsDb.Cell(r, 2).Value = l.Data;
            wsDb.Cell(r, 3).Value = l.Arquivo;
            wsDb.Cell(r, 4).Value = l.Nome;
            wsDb.Cell(r, 5).Value = l.Matr;
            wsDb.Cell(r, 6).Value = l.Ot;
            wsDb.Cell(r, 7).Value = l.Cdo;
            wsDb.Cell(r, 8).Value = l.Desc;
            wsDb.Cell(r, 9).Value = l.Hhn;
            wsDb.Cell(r, 10).Value = l.Hhe;
            wsDb.Cell(r, 11).FormulaA1 = $"I{r}+J{r}";
            wsDb.Cell(r, 12).Value = l.Status;
            r++;
        }
        int lastDb = rows.Count;
        wsDb.Range(2, 2, lastDb + 1, 2).Style.NumberFormat.Format = "dd/MM/yyyy";
        wsDb.Range(2, 9, lastDb + 1, 11).Style.NumberFormat.Format = "#,##0.00";
        // Tabela Excel (tblDados) como no Python (banded rows + autofilter)
        var tbl = wsDb.Range(1, 1, lastDb + 1, 12).CreateTable("tblDados");
        tbl.Theme = XLTableTheme.TableStyleMedium2;
        tbl.ShowAutoFilter = true;
        wsDb.SheetView.FreezeRows(1);
        // Destaque o status na coluna L.
        var rngSt = wsDb.Range(2, 12, lastDb + 1, 12);
        var cf1 = rngSt.AddConditionalFormat();
        cf1.WhenEquals("Apropriada").Fill.SetBackgroundColor(XLColor.FromHtml("#C6EFCE"));
        cf1.WhenEquals("Apropriada").Font.FontColor = XLColor.FromHtml("#006100");
        var cf2 = rngSt.AddConditionalFormat();
        cf2.WhenEquals("Ausência").Fill.SetBackgroundColor(XLColor.FromHtml("#FFEB9C"));
        cf2.WhenEquals("Ausência").Font.FontColor = XLColor.FromHtml("#7F6000");
        var cf3 = rngSt.AddConditionalFormat();
        cf3.WhenEquals("Não apropriada").Fill.SetBackgroundColor(XLColor.FromHtml("#FFC7CE"));
        cf3.WhenEquals("Não apropriada").Font.FontColor = XLColor.FromHtml("#9C0006");
        // 2) RESUMO POR OT
        var wsOt = wb.Worksheets.Add("Resumo por OT");
        wsOt.TabColor = XLColor.FromHtml("#2E75B6");
        wsOt.Column(1).Width = 18; wsOt.Column(2).Width = 13; wsOt.Column(3).Width = 13;
        wsOt.Column(4).Width = 13; wsOt.Column(5).Width = 11; wsOt.Column(6).Width = 15; wsOt.Column(7).Width = 17;
        wsOt.Column(9).Width = 20; wsOt.Column(10).Width = 14;
        wsOt.ShowGridLines = false;
        Titulo(wsOt, 1, 7, "RESUMO POR OT");
        Subtitulo(wsOt, 1, 7, "Clique em uma OT para abrir o detalhamento por serviço.");
        string[] hdrOt = { "OT", "HH Normal", "HH Extras", "Total HH", "% do Total", "Lançamentos", "Média h/Lanç." };
        for (int c = 0; c < hdrOt.Length; c++) wsOt.Cell(4, c + 1).Value = hdrOt[c];
        Cabecalho(wsOt.Range(4, 1, 4, 7));
        wsOt.Row(4).Height = 24;
        // No ClosedXML a linha 5 já é a primeira de dados. O total fica logo após a última OT.
        int r0Ot = 5;
        for (int i = 0; i < otsDesc.Count; i++)
        {
            string ot = otsDesc[i];
            int rw = r0Ot + i;
            wsOt.Cell(rw, 1).Value = ot;
            wsOt.Cell(rw, 2).FormulaA1 = $"SUMIFS('Dados Brutos'!$I$2:$I${lastDb + 1},'Dados Brutos'!$F$2:$F${lastDb + 1},$A{rw})";
            wsOt.Cell(rw, 3).FormulaA1 = $"SUMIFS('Dados Brutos'!$J$2:$J${lastDb + 1},'Dados Brutos'!$F$2:$F${lastDb + 1},$A{rw})";
            wsOt.Cell(rw, 4).FormulaA1 = $"B{rw}+C{rw}";
            wsOt.Cell(rw, 5).FormulaA1 = $"IFERROR(D{rw}/$D${r0Ot + otsDesc.Count},0)";
            wsOt.Cell(rw, 6).FormulaA1 = $"COUNTIFS('Dados Brutos'!$F$2:$F${lastDb + 1},$A{rw})";
            wsOt.Cell(rw, 7).FormulaA1 = $"IFERROR(D{rw}/F{rw},0)";

        }
        int rlastOt = r0Ot + otsDesc.Count - 1;
        int rtOt = rlastOt + 1;
        wsOt.Cell(rtOt, 1).Value = "TOTAL";
        wsOt.Cell(rtOt, 2).FormulaA1 = $"SUM(B{r0Ot}:B{rlastOt})";
        wsOt.Cell(rtOt, 3).FormulaA1 = $"SUM(C{r0Ot}:C{rlastOt})";
        wsOt.Cell(rtOt, 4).FormulaA1 = $"SUM(D{r0Ot}:D{rlastOt})";
        wsOt.Cell(rtOt, 5).FormulaA1 = $"SUM(E{r0Ot}:E{rlastOt})";
        wsOt.Cell(rtOt, 6).FormulaA1 = $"SUM(F{r0Ot}:F{rlastOt})";
        wsOt.Cell(rtOt, 7).FormulaA1 = $"IFERROR(D{rtOt}/F{rtOt},0)";
        CorpoTabela(wsOt, r0Ot, rlastOt, 1, 7, FmtNum);
        TotalLinha(wsOt, rtOt, 1, 7, FmtNum);
        wsOt.SheetView.FreezeRows(4); wsOt.SheetView.FreezeColumns(1);
        // A distribuição por situação usa três categorias sem sobreposição.
        wsOt.Cell(4, 9).Value = "Situação"; wsOt.Cell(4, 10).Value = "Horas";
        Cabecalho(wsOt.Range(4, 9, 4, 10));
        wsOt.Cell(5, 9).Value = "Apropriadas"; wsOt.Cell(5, 10).FormulaA1 = $"SUMIFS('Dados Brutos'!$K$2:$K${lastDb + 1},'Dados Brutos'!$L$2:$L${lastDb + 1},\"Apropriada\")";
        double ausentes = rows.Where(l => l.Status == "Ausência").Sum(l=>l.Hhn+l.Hhe);
        double pendentes = totNao - ausentes;
        wsOt.Cell(6, 9).Value = "Pendentes";
        wsOt.Cell(6, 10).FormulaA1 = $"SUM('Dados Brutos'!$K$2:$K${lastDb + 1})-J5-J7";
        wsOt.Cell(7, 9).Value = "Ausências";
        wsOt.Cell(7, 10).FormulaA1 = $"SUMIFS('Dados Brutos'!$K$2:$K${lastDb + 1},'Dados Brutos'!$L$2:$L${lastDb + 1},\"Ausência\")";
        wsOt.Range("J5:J7").Style.NumberFormat.Format = "#,##0.00";
        wsOt.Range(rtOt + 2, 1, rtOt + 3, 7).Merge().Value = "Esta tabela recalcula sozinha quando os dados da aba Dados Brutos mudam.";
        wsOt.Range(rtOt + 2, 1, rtOt + 3, 7).Style.Font.Italic = true;
        wsOt.Range(rtOt + 2, 1, rtOt + 3, 7).Style.Font.FontSize = 9;
        wsOt.Range(rtOt + 2, 1, rtOt + 3, 7).Style.Font.FontColor = CGray;

        // 3) RESUMO DIARIO
        var wsDia = wb.Worksheets.Add("Resumo Diário");
        wsDia.TabColor = XLColor.FromHtml("#2E75B6");
        wsDia.ShowGridLines = false;
        wsDia.Column(1).Width = 12; wsDia.Column(2).Width = 10; wsDia.Column(3).Width = 13;
        wsDia.Column(4).Width = 13; wsDia.Column(5).Width = 13; wsDia.Column(6).Width = 11; wsDia.Column(7).Width = 15;
        Titulo(wsDia, 1, 7, "RESUMO DIÁRIO");
        Subtitulo(wsDia, 1, 7, "Horas por dia (soma de todos os arquivos e clientes)");
        string[] hdrD = { "Data", "Dia", "HH Normal", "HH Extras", "Total HH", "% do Total", "Lançamentos" };
        for (int c = 0; c < hdrD.Length; c++) wsDia.Cell(4, c + 1).Value = hdrD[c];
        Cabecalho(wsDia.Range(4, 1, 4, 7));
        wsDia.Row(4).Height = 24;
        int r0D = 5;
        for (int i = 0; i < dias.Count; i++)
        {
            var d = dias[i];
            int rw = r0D + i;
            wsDia.Cell(rw, 1).Value = d;
            wsDia.Cell(rw, 2).Value = d.ToString("dd/MM");
            wsDia.Cell(rw, 3).FormulaA1 = $"SUMIFS('Dados Brutos'!$I$2:$I${lastDb + 1},'Dados Brutos'!$B$2:$B${lastDb + 1},$A{rw})";
            wsDia.Cell(rw, 4).FormulaA1 = $"SUMIFS('Dados Brutos'!$J$2:$J${lastDb + 1},'Dados Brutos'!$B$2:$B${lastDb + 1},$A{rw})";
            wsDia.Cell(rw, 5).FormulaA1 = $"C{rw}+D{rw}";
            wsDia.Cell(rw, 6).FormulaA1 = $"IFERROR(E{rw}/$E${r0D + dias.Count},0)";
            wsDia.Cell(rw, 7).FormulaA1 = $"COUNTIFS('Dados Brutos'!$B$2:$B${lastDb + 1},$A{rw})";
            // cached
        }
        int rlastD = r0D + dias.Count - 1;
        int rtD = rlastD + 1;
        wsDia.Cell(rtD, 1).Value = "TOTAL";
        wsDia.Cell(rtD, 3).FormulaA1 = $"SUM(C{r0D}:C{rlastD})";
        wsDia.Cell(rtD, 4).FormulaA1 = $"SUM(D{r0D}:D{rlastD})";
        wsDia.Cell(rtD, 5).FormulaA1 = $"SUM(E{r0D}:E{rlastD})";
        wsDia.Cell(rtD, 6).FormulaA1 = $"SUM(F{r0D}:F{rlastD})";
        wsDia.Cell(rtD, 7).FormulaA1 = $"SUM(G{r0D}:G{rlastD})";
        wsDia.Cell(rtD, 3).Value = totHhn; wsDia.Cell(rtD, 3).FormulaA1 = $"SUM(C{r0D}:C{rlastD})";
        wsDia.Cell(rtD, 4).Value = totHhe; wsDia.Cell(rtD, 4).FormulaA1 = $"SUM(D{r0D}:D{rlastD})";
        wsDia.Cell(rtD, 5).Value = totGeral; wsDia.Cell(rtD, 5).FormulaA1 = $"SUM(E{r0D}:E{rlastD})";
        wsDia.Range(r0D, 1, rlastD, 1).Style.NumberFormat.Format = "dd/MM/yyyy";
        CorpoTabela(wsDia, r0D, rlastD, 1, 7, FmtNum);
        TotalLinha(wsDia, rtD, 1, 7, FmtNum);
        wsDia.SheetView.FreezeRows(4); wsDia.SheetView.FreezeColumns(1);

        // 4) RESUMO POR CDO
        var wsCdo = wb.Worksheets.Add("Resumo por CDO");
        wsCdo.TabColor = XLColor.FromHtml("#2E75B6");
        wsCdo.ShowGridLines = false;
        wsCdo.Column(1).Width = 20; wsCdo.Column(2).Width = 72;
        wsCdo.Column(3).Width = 12; wsCdo.Column(4).Width = 12; wsCdo.Column(5).Width = 12;
        wsCdo.Column(6).Width = 11; wsCdo.Column(7).Width = 18;
        Titulo(wsCdo, 1, 7, "RESUMO POR CDO / SERVIÇO");
        Subtitulo(wsCdo, 1, 7, "Soma de todas as OTs e clientes por código de serviço (CDO)");
        string[] hdrC = { "CDO", "Descrição", "HH Normal", "HH Extras", "Total HH", "% do Total", "OTs" };
        for (int c = 0; c < hdrC.Length; c++) wsCdo.Cell(4, c + 1).Value = hdrC[c];
        Cabecalho(wsCdo.Range(4, 1, 4, 7));
        wsCdo.Row(4).Height = 24;
        int r0C = 5;
        for (int i = 0; i < cdos.Count; i++)
        {
            string cdo = cdos[i];
            var b = byCdo[cdo];
            int rw = r0C + i;
            wsCdo.Cell(rw, 1).Value = cdo;
            wsCdo.Cell(rw, 2).Value = (string)b[2];
            wsCdo.Cell(rw, 3).FormulaA1 = $"SUMIFS('Dados Brutos'!$I$2:$I${lastDb + 1},'Dados Brutos'!$G$2:$G${lastDb + 1},$A{rw})";
            wsCdo.Cell(rw, 4).FormulaA1 = $"SUMIFS('Dados Brutos'!$J$2:$J${lastDb + 1},'Dados Brutos'!$G$2:$G${lastDb + 1},$A{rw})";
            wsCdo.Cell(rw, 5).FormulaA1 = $"C{rw}+D{rw}";
            wsCdo.Cell(rw, 6).FormulaA1 = $"IFERROR(E{rw}/$E${r0C + cdos.Count},0)";
            wsCdo.Cell(rw, 7).Value = string.Join(", ", (SortedSet<string>)b[3]);
        }
        int rlastC = r0C + cdos.Count - 1;
        int rtC = rlastC + 1;
        wsCdo.Cell(rtC, 1).Value = "TOTAL";
        wsCdo.Cell(rtC, 3).FormulaA1 = $"SUM(C{r0C}:C{rlastC})";
        wsCdo.Cell(rtC, 4).FormulaA1 = $"SUM(D{r0C}:D{rlastC})";
        wsCdo.Cell(rtC, 5).FormulaA1 = $"SUM(E{r0C}:E{rlastC})";
        wsCdo.Cell(rtC, 6).FormulaA1 = $"SUM(F{r0C}:F{rlastC})";
        CorpoTabela(wsCdo, r0C, rlastC, 1, 7, FmtNum);
        TotalLinha(wsCdo, rtC, 1, 7, FmtNum);
        wsCdo.Range(4, 1, rlastC, 7).SetAutoFilter();
        wsCdo.SheetView.FreezeRows(4); wsCdo.SheetView.FreezeColumns(2);

        // 5) RESUMO POR CLIENTE
        var wsCli = wb.Worksheets.Add("Resumo por Cliente");
        wsCli.TabColor = XLColor.FromHtml("#2E75B6");
        wsCli.ShowGridLines = false;
        wsCli.Column(1).Width = 22;
        for (int i = 2; i <= 8; i++) wsCli.Column(i).Width = 13;
        Titulo(wsCli, 1, 8, "RESUMO POR CLIENTE / SETOR");
        Subtitulo(wsCli, 1, 8, "Horas por cliente");
        string[] hdrL = { "Cliente", "HH Normal", "HH Extras", "Total HH", "% do Total", "Lançamentos", "Média h/Lanç.", "% Apropriado" };
        for (int c = 0; c < hdrL.Length; c++) wsCli.Cell(4, c + 1).Value = hdrL[c];
        Cabecalho(wsCli.Range(4, 1, 4, 8));
        wsCli.Row(4).Height = 24;
        int r0L = 5;
        for (int i = 0; i < clis.Count; i++)
        {
            string cli = clis[i];
            var b = byCli[cli];
            int rw = r0L + i;
            wsCli.Cell(rw, 1).Value = cli;
            wsCli.Cell(rw, 2).FormulaA1 = $"SUMIFS('Dados Brutos'!$I$2:$I${lastDb + 1},'Dados Brutos'!$A$2:$A${lastDb + 1},$A{rw})";
            wsCli.Cell(rw, 3).FormulaA1 = $"SUMIFS('Dados Brutos'!$J$2:$J${lastDb + 1},'Dados Brutos'!$A$2:$A${lastDb + 1},$A{rw})";
            wsCli.Cell(rw, 4).FormulaA1 = $"B{rw}+C{rw}";
            wsCli.Cell(rw, 5).FormulaA1 = $"IFERROR(D{rw}/$D${r0L + clis.Count},0)";
            wsCli.Cell(rw, 6).FormulaA1 = $"COUNTIFS('Dados Brutos'!$A$2:$A${lastDb + 1},$A{rw})";
            wsCli.Cell(rw, 7).FormulaA1 = $"IFERROR(D{rw}/F{rw},0)";
            wsCli.Cell(rw, 8).FormulaA1 = $"IFERROR(SUMIFS('Dados Brutos'!$K$2:$K${lastDb + 1},'Dados Brutos'!$A$2:$A${lastDb + 1},$A{rw},'Dados Brutos'!$L$2:$L${lastDb + 1},\"Apropriada\")/D{rw},0)";
        }
        int rlastL = r0L + clis.Count - 1;
        int rtL = rlastL + 1;
        wsCli.Cell(rtL, 1).Value = "TOTAL";
        wsCli.Cell(rtL, 2).FormulaA1 = $"SUM(B{r0L}:B{rlastL})";
        wsCli.Cell(rtL, 3).FormulaA1 = $"SUM(C{r0L}:C{rlastL})";
        wsCli.Cell(rtL, 4).FormulaA1 = $"SUM(D{r0L}:D{rlastL})";
        wsCli.Cell(rtL, 5).FormulaA1 = $"SUM(E{r0L}:E{rlastL})";
        wsCli.Cell(rtL, 6).FormulaA1 = $"SUM(F{r0L}:F{rlastL})";
        wsCli.Cell(rtL, 7).FormulaA1 = $"IFERROR(D{rtL}/F{rtL},0)";
        wsCli.Cell(rtL, 8).FormulaA1 = $"IFERROR(SUMIFS('Dados Brutos'!$K$2:$K${lastDb + 1},'Dados Brutos'!$L$2:$L${lastDb + 1},\"Apropriada\")/D{rtL},0)";
        CorpoTabela(wsCli, r0L, rlastL, 1, 8, FmtNum);
        TotalLinha(wsCli, rtL, 1, 8, FmtNum);
        wsCli.SheetView.FreezeRows(4); wsCli.SheetView.FreezeColumns(1);

        // 6) ABAS POR OT
        var otSheets = new Dictionary<string, string>();
        var otItens = new Dictionary<string, int>();
        var usados = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        foreach (var ot in ots)
        {
            string nome = "OT " + ot.Replace("/", "-");
            foreach (char ch in "\\[]:*?") nome = nome.Replace(ch.ToString(), "-");
            nome = nome.Length > 31 ? nome.Substring(0, 31) : nome;
            nome = nome.Trim().TrimEnd((char)39);
            string baseNome = string.IsNullOrEmpty(nome) ? "OT" : nome;
            int kk = 2;
            while (usados.Contains(nome))
            {
                string suf = $" ({kk})";
                nome = baseNome.Substring(0, Math.Min(baseNome.Length, 31 - suf.Length)) + suf;
                kk++;
            }
            usados.Add(nome);
            var w = wb.Worksheets.Add(nome);
            w.TabColor = XLColor.FromHtml("#31859C");
            w.ShowGridLines = false;
            w.Column(1).Width = 20; w.Column(2).Width = 64;
            w.Column(3).Width = 12; w.Column(4).Width = 12; w.Column(5).Width = 12;
            w.Column(6).Width = 11; w.Column(7).Width = 22;
            double[] bo = byOt[ot];
            double totOt = bo[0] + bo[1];
            int nOt = (int)bo[2];
            double apropriadasOt = 0, pendentesOt = 0, ausenciasOt = 0;
            var ag = new Dictionary<string, (double hhn, double hhe, int n, string desc, SortedSet<string> clis)>();
            foreach (var l in rows)
            {
                if (l.Ot != ot) continue;
                if (l.Status == "Apropriada") apropriadasOt += l.Hhn + l.Hhe;
                else if (l.Status == "Ausência") ausenciasOt += l.Hhn + l.Hhe;
                else pendentesOt += l.Hhn + l.Hhe;
                if (!ag.ContainsKey(l.Cdo)) ag[l.Cdo] = (0, 0, 0, l.Desc, new SortedSet<string>());
                var a = ag[l.Cdo];
                ag[l.Cdo] = (a.hhn + l.Hhn, a.hhe + l.Hhe, a.n + 1, l.Desc, a.clis);
                ag[l.Cdo].clis.Add(l.Setor);
            }
            var itens = ag.Keys.OrderByDescending(c => ag[c].hhn + ag[c].hhe).ToList();
            Titulo(w, 1, 7, $"OT {ot} — DETALHAMENTO POR CDO");
            Subtitulo(w, 1, 7, $"{Br(totOt)} h no total  ·  {nOt} lançamentos  ·  Apropriadas {Br(apropriadasOt)} h  ·  Pendentes {Br(pendentesOt)} h  ·  Ausências {Br(ausenciasOt)} h");
            string[] hdrO = { "CDO", "Descrição", "HH Normal", "HH Extras", "Total HH", "% da OT", "Clientes" };
            for (int c = 0; c < hdrO.Length; c++) w.Cell(4, c + 1).Value = hdrO[c];
            Cabecalho(w.Range(4, 1, 4, 7));
            w.Row(4).Height = 24;
            int r0O = 5;
            string otEsc = ot.Replace("\"", "\"\"");
            for (int i = 0; i < itens.Count; i++)
            {
                string cdo = itens[i];
                var a = ag[cdo];
                int rw = r0O + i;
                w.Cell(rw, 1).Value = cdo;
                w.Cell(rw, 2).Value = a.desc;
                w.Cell(rw, 3).FormulaA1 = $"SUMIFS('Dados Brutos'!$I$2:$I${lastDb + 1},'Dados Brutos'!$F$2:$F${lastDb + 1},\"{otEsc}\",'Dados Brutos'!$G$2:$G${lastDb + 1},$A{rw})";
                w.Cell(rw, 4).FormulaA1 = $"SUMIFS('Dados Brutos'!$J$2:$J${lastDb + 1},'Dados Brutos'!$F$2:$F${lastDb + 1},\"{otEsc}\",'Dados Brutos'!$G$2:$G${lastDb + 1},$A{rw})";
                w.Cell(rw, 5).FormulaA1 = $"C{rw}+D{rw}";
                w.Cell(rw, 6).FormulaA1 = $"IFERROR(E{rw}/$E${r0O + itens.Count},0)";
                w.Cell(rw, 7).Value = string.Join(", ", a.clis);
            }
            int rlo = r0O + itens.Count - 1;
            int rto = rlo + 1;
            w.Cell(rto, 1).Value = "TOTAL";
            w.Cell(rto, 3).FormulaA1 = $"SUM(C{r0O}:C{rlo})";
            w.Cell(rto, 4).FormulaA1 = $"SUM(D{r0O}:D{rlo})";
            w.Cell(rto, 5).FormulaA1 = $"SUM(E{r0O}:E{rlo})";
            w.Cell(rto, 6).FormulaA1 = $"SUM(F{r0O}:F{rlo})";
            CorpoTabela(w, r0O, rlo, 1, 7, FmtNum);
            TotalLinha(w, rto, 1, 7, FmtNum);
            w.SheetView.FreezeRows(4); w.SheetView.FreezeColumns(2);
            otSheets[ot] = nome;
            otItens[ot] = itens.Count;
        }

        // As abas podem ter sido abreviadas para respeitar o limite de 31 caracteres.
        for (int i=0; i<otsDesc.Count; i++)
            wsOt.Cell(r0Ot+i,1).SetHyperlink(new XLHyperlink(wb.Worksheet(otSheets[otsDesc[i]]).Cell("A1")));

        // 7) ARQUIVOS
        var wsQ = wb.Worksheets.Add("Arquivos");
        wsQ.TabColor = XLColor.FromHtml("#595959");
        wsQ.ShowGridLines = false;
        wsQ.Column(1).Width = 40; wsQ.Column(2).Width = 48; wsQ.Column(3).Width = 11;
        wsQ.Column(4).Width = 16; wsQ.Column(5).Width = 8; wsQ.Column(6).Width = 11;
        wsQ.Column(7).Width = 11; wsQ.Column(8).Width = 12; wsQ.Column(9).Width = 12; wsQ.Column(10).Width = 46;
        Titulo(wsQ, 1, 10, "ARQUIVOS LIDOS — CONFERÊNCIA");
        Subtitulo(wsQ, 1, 10, $"{vistos.Count} arquivos lidos de {achados.Count} encontrados no período  ·  a semana da pasta é ignorada: vale a data do arquivo  ·  duplicados: fica o mais recente");
        string[] hdrQ = { "Pasta", "Arquivo", "Data", "Cliente", "Linhas", "HH Normal", "HH Extras", "Semana da pasta", "Semana da data", "Situação" };
        for (int c = 0; c < hdrQ.Length; c++) wsQ.Cell(4, c + 1).Value = hdrQ[c];
        Cabecalho(wsQ.Range(4, 1, 4, 10));
        wsQ.Row(4).Height = 24;
        int r0Q = 5;
        for (int i = 0; i < info.Count; i++)
        {
            var x = info[i];
            int rw = r0Q + i;
            wsQ.Cell(rw, 1).Value = string.IsNullOrEmpty(x.it.Pasta) ? "(raiz)" : x.it.Pasta;
            wsQ.Cell(rw, 2).Value = x.it.Arquivo;
            wsQ.Cell(rw, 3).Value = x.data;
            wsQ.Cell(rw, 4).Value = x.setor;
            wsQ.Cell(rw, 5).Value = x.linhas;
            wsQ.Cell(rw, 6).Value = Math.Round(x.hhn, 2);
            wsQ.Cell(rw, 7).Value = Math.Round(x.hhe, 2);
            wsQ.Cell(rw, 8).Value = SemanaDaPasta(x.it.Pasta);
            wsQ.Cell(rw, 9).Value = DataIso(x.data);
            wsQ.Cell(rw, 10).Value = x.obs;
        }
        int rlastQ = r0Q + info.Count - 1;
        wsQ.Range(4, 1, rlastQ, 10).SetAutoFilter();
        if (info.Count > 0)
        {
            wsQ.Range(r0Q, 3, rlastQ, 3).Style.NumberFormat.Format = "dd/MM/yyyy";
            wsQ.Range(r0Q, 5, rlastQ, 5).Style.NumberFormat.Format = "#,##0";
            wsQ.Range(r0Q, 6, rlastQ, 7).Style.NumberFormat.Format = "#,##0.00";
            CorpoTabela(wsQ, r0Q, rlastQ, 1, 10, null);
            var rngQ = wsQ.Range(r0Q, 10, rlastQ, 10);
            var cfq = rngQ.AddConditionalFormat(); cfq.WhenContains("ERRO").Fill.SetBackgroundColor(XLColor.FromHtml("#FFC7CE")); cfq.WhenContains("ERRO").Font.FontColor = XLColor.FromHtml("#9C0006");
            cfq = rngQ.AddConditionalFormat(); cfq.WhenContains("Duplicado").Fill.SetBackgroundColor(XLColor.FromHtml("#FFC7CE")); cfq.WhenContains("Duplicado").Font.FontColor = XLColor.FromHtml("#9C0006");
            cfq = rngQ.AddConditionalFormat(); cfq.WhenContains("OK").Fill.SetBackgroundColor(XLColor.FromHtml("#C6EFCE")); cfq.WhenContains("OK").Font.FontColor = XLColor.FromHtml("#006100");
            cfq = rngQ.AddConditionalFormat(); cfq.WhenNotContains("OK").Fill.SetBackgroundColor(XLColor.FromHtml("#FFEB9C")); cfq.WhenNotContains("OK").Font.FontColor = XLColor.FromHtml("#7F6000");
        }
        wsQ.SheetView.FreezeRows(4); wsQ.SheetView.FreezeColumns(2);

        // 8) DASHBOARD
        var wsDash = wb.Worksheets.Add("Dashboard");
        wsDash.TabColor = XLColor.FromHtml("#1F3864");
        wsDash.ShowGridLines = false;
        wsDash.PageSetup.Scale = 90;
        for (int col = 1; col <= 16; col++) wsDash.Column(col).Width = 10.6;
        wsDash.Column(1).Width = 2.5;
        var rTit = wsDash.Range("B2:O2"); rTit.Merge().Value = "ApropriaHH   |   Horas lançadas no período";
        rTit.Style.Font.Bold = true; rTit.Style.Font.FontSize = 18; rTit.Style.Font.FontColor = XLColor.White; rTit.Style.Fill.BackgroundColor = CNavy;
        rTit.Style.Alignment.Vertical = XLAlignmentVerticalValues.Center; rTit.Style.Alignment.Indent = 1;
        wsDash.Row(2).Height = 34;
        string corte = $"{dmin:dd/MM/yyyy} a {dmax:dd/MM/yyyy}  ·  {nArquivos} arquivos  ·  {nClientes} clientes  ·  {rows.Count} lançamentos";
        var rSub = wsDash.Range("B3:O3"); rSub.Merge().Value = corte;
        rSub.Style.Font.Italic = true; rSub.Style.Font.FontSize = 10; rSub.Style.Font.FontColor = CGray; rSub.Style.Fill.BackgroundColor = CLBlue;
        rSub.Style.Alignment.Vertical = XLAlignmentVerticalValues.Center; rSub.Style.Alignment.Indent = 1;
        wsDash.Row(3).Height = 22;
        string[] kpiLbl = { "TOTAL DE HORAS", "APROPRIADAS", "PENDENTES", "% APROPRIADO", "LANÇAMENTOS", "HORAS EXTRAS", "AUSÊNCIAS" };
        string[] kpiForm = {
            "SUM('Dados Brutos'!$I$2:$I$" + (lastDb+1) + ")+SUM('Dados Brutos'!$J$2:$J$" + (lastDb+1) + ")",
            "SUMIFS('Dados Brutos'!$K$2:$K$" + (lastDb+1) + ",'Dados Brutos'!$L$2:$L$" + (lastDb+1) + ",\"Apropriada\")",
            "SUM('Dados Brutos'!$K$2:$K$" + (lastDb+1) + ")-D6-N6",
            "IFERROR(D6/B6,0)",
            "COUNTA('Dados Brutos'!$F$2:$F$" + (lastDb+1) + ")",
            "SUM('Dados Brutos'!$J$2:$J$" + (lastDb+1) + ")", "'Resumo por OT'!J7"
        };
        double[] kpiVal = { totGeral, totAprop, pendentes, totGeral > 0 ? totAprop / totGeral : 0, rows.Count, totHhe, ausentes };
        string[] kpiFmt = { "#,##0.00", "#,##0.00", "#,##0.00", "0.0%", "#,##0", "#,##0.00", "#,##0.00" };
        string[] kpiSub = { nArquivos + " arquivos", "CDO com hífen", "Sem apropriação", "Do total lançado", "em " + ots.Count + " OTs", "Incluídas no total", "Horas registradas" };
        string[] kpiColor = { "#1F3864", "#2E75B6", "#C55A11", "#548235", "#595959", "#31859C", "#755493" };
        wsDash.Row(5).Height = 18; wsDash.Row(6).Height = 34; wsDash.Row(7).Height = 18;
        wsDash.Range("B5:O7").Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;
        wsDash.Range("B5:O7").Style.Alignment.Vertical = XLAlignmentVerticalValues.Center;
        for (int i = 0; i < kpiLbl.Length; i++)
        {
            int c1 = 2 + i * 2;
            string col1 = ((char)('A' + c1 - 1)).ToString();
            string col2 = ((char)('A' + c1)).ToString();
            wsDash.Range($"{col1}5:{col2}5").Merge().Value = kpiLbl[i];
            wsDash.Range($"{col1}5:{col2}5").Style.Font.Bold = true; wsDash.Range($"{col1}5:{col2}5").Style.Font.FontSize = 9;
            wsDash.Range($"{col1}5:{col2}5").Style.Font.FontColor = XLColor.White;
            wsDash.Range($"{col1}5:{col2}5").Style.Fill.BackgroundColor = XLColor.FromHtml(kpiColor[i]);
            wsDash.Range($"{col1}6:{col2}6").Merge();
            var vcell = wsDash.Cell($" {col1}6".Trim());
            vcell.FormulaA1 = kpiForm[i];
            vcell.Style.NumberFormat.Format = kpiFmt[i];
            vcell.Style.Font.Bold = true; vcell.Style.Font.FontSize = 20; vcell.Style.Font.FontColor = XLColor.White;
            vcell.Style.Fill.BackgroundColor = XLColor.FromHtml(kpiColor[i]);
            wsDash.Range($"{col1}7:{col2}7").Merge().Value = kpiSub[i];
            wsDash.Range($"{col1}7:{col2}7").Style.Font.FontSize = 9; wsDash.Range($"{col1}7:{col2}7").Style.Font.FontColor = XLColor.White;
            wsDash.Range($"{col1}7:{col2}7").Style.Font.Italic = true;
            wsDash.Range($"{col1}7:{col2}7").Style.Fill.BackgroundColor = XLColor.FromHtml(kpiColor[i]);
        }
        wsDash.Row(8).Height = 10;
        wsDash.Range("B58:O58").Merge().Value = "Em Resumo por OT, clique no código para abrir o detalhe. Pendências e ausências são separadas. O percentual usa todas as horas lançadas.";
        wsDash.Range("B58:O58").Style.Font.Italic = true; wsDash.Range("B58:O58").Style.Font.FontSize = 9; wsDash.Range("B58:O58").Style.Font.FontColor = XLColor.FromHtml("#595959");
        wsDash.Range("B58:O58").Style.Alignment.WrapText = true; wsDash.Range("B58:O58").Style.Alignment.Vertical = XLAlignmentVerticalValues.Top;
        wsDash.Row(58).Height = 30;

        // ordem final
        var ordem = new List<string> { "Dashboard", "Resumo por OT", "Resumo Diário", "Resumo por CDO", "Resumo por Cliente", "Dados Brutos", "Arquivos" };
        foreach (var ot in ots) ordem.Add(otSheets[ot]);
        // Abra o painel primeiro e deixe o detalhe de cada OT após os resumos.
        for (int i = 0; i < ordem.Count; i++)
        {
            var sh = wb.Worksheet(ordem[i]);
            sh.Position = i + 1;
        }
        wb.Worksheet("Dashboard").SetTabActive();

        // O Excel recalcula as fórmulas ao abrir o arquivo.
        wb.SaveAs(saida);
        try
        {
            var graficos = new List<GraficoSpec>();
            var vOt = otsDesc.Select(o => byOt[o][0] + byOt[o][1]).ToArray();
            graficos.Add(new GraficoSpec { TargetSheet = "Dashboard", SourceSheet = "Resumo por OT", CatRange = "$A$5:$A$" + (4 + otsDesc.Count), ValRange = "$D$5:$D$" + (4 + otsDesc.Count), Title = "Horas por OT", Categories = otsDesc.ToArray(), Values = vOt, Tipo = "column", Cor = "2E75B6", FromCol = 1, FromRow = 8, ToCol = 8, ToRow = 23 });
            var vDia = dias.Select(d => byDia[d][0] + byDia[d][1]).ToArray();
            var catDia = dias.Select(d => d.ToString("dd/MM")).ToArray();
            graficos.Add(new GraficoSpec { TargetSheet = "Dashboard", SourceSheet = "Resumo Diário", CatRange = "$B$5:$B$" + (4 + dias.Count), ValRange = "$E$5:$E$" + (4 + dias.Count), Title = "Horas por dia", Categories = catDia, Values = vDia, Tipo = "line", Cor = "31859C", FromCol = 8, FromRow = 8, ToCol = 15, ToRow = 23 });
            var topCdos = cdos.Take(10).ToList();
            var vCdo = topCdos.Select(c => (double)byCdo[c][0] + (double)byCdo[c][1]).ToArray();
            var catCdo = topCdos.ToArray();
            graficos.Add(new GraficoSpec { TargetSheet = "Dashboard", SourceSheet = "Resumo por CDO", CatRange = "$A$5:$A$" + (4 + topCdos.Count), ValRange = "$E$5:$E$" + (4 + topCdos.Count), Title = "Serviços com mais horas (até 10 CDOs)", Categories = catCdo, Values = vCdo, Tipo = "bar", Cor = "1F3864", ReverterCategorias = true, FromCol = 1, FromRow = 24, ToCol = 8, ToRow = 42 });
            graficos.Add(new GraficoSpec { TargetSheet = "Dashboard", SourceSheet = "Resumo por OT", CatRange = "$I$5:$I$7", ValRange = "$J$5:$J$7", Title = "Distribuição das horas por situação", Categories = new[] { "Apropriadas", "Pendentes", "Ausências" }, Values = new[] { totAprop, pendentes, ausentes }, Tipo = "doughnut", FromCol = 8, FromRow = 24, ToCol = 15, ToRow = 42 });
            var vCli = clis.Select(c => byCli[c][0] + byCli[c][1]).ToArray();
            graficos.Add(new GraficoSpec { TargetSheet = "Dashboard", SourceSheet = "Resumo por Cliente", CatRange = "$A$5:$A$" + (4 + clis.Count), ValRange = "$D$5:$D$" + (4 + clis.Count), Title = "Horas por setor ou cliente", Categories = clis.ToArray(), Values = vCli, Tipo = "bar", Cor = "548235", ReverterCategorias = true, FromCol = 1, FromRow = 43, ToCol = 15, ToRow = 56 });
            var dataBars = new Dictionary<string, List<(string range, string cor)>>();
            dataBars["Resumo por OT"] = new List<(string, string)> { ("D5:D" + (4 + otsDesc.Count), "2E75B6") };
            dataBars["Resumo Diário"] = new List<(string, string)> { ("E5:E" + (4 + dias.Count), "31859C") };
            dataBars["Resumo por CDO"] = new List<(string, string)> { ("E5:E" + (4 + cdos.Count), "2E75B6") };
            dataBars["Resumo por Cliente"] = new List<(string, string)> { ("D5:D" + (4 + clis.Count), "2E75B6") };
            foreach (var ot in ots) dataBars[otSheets[ot]] = new List<(string, string)> { ("E5:E" + (4 + otItens[ot]), "31859C") };
            Charts.Inserir(saida, graficos, dataBars);
        }
        catch { }
        try { ExportarPowerBI(saida, rows, d0, d1); Console.WriteLine($"Power BI: {Path.ChangeExtension(saida, null)}_PowerBI"); } catch (Exception e) { Console.WriteLine($"aviso Power BI: {e.Message}"); }
        if (usarCache && cacheDirty)
        {
            try
            {
                var json = System.Text.Json.JsonSerializer.Serialize(cache, new System.Text.Json.JsonSerializerOptions { WriteIndented = false });
                File.WriteAllText(cachePath, json);
                Console.WriteLine($"cache salvo: {cache.Count} arquivos");
            }
            catch (Exception e) { Console.WriteLine($"aviso: nao foi possivel salvar cache: {e.Message}"); }
        }
        sw.Stop();
        Console.WriteLine($"linhas={rows.Count} total={totGeral:F2} aprop={totAprop:F2} nao={totNao:F2} ausencias={nAus} arquivos={vistos.Count} clientes={nClientes} OTs={ots.Count} dias={dias.Count} CDOs={cdos.Count}");
        Console.WriteLine($"gerado: {saida}");
        Console.WriteLine($"tempo: {sw.Elapsed.TotalSeconds:F1}s");
    }
}
