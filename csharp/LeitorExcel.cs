using System.Globalization;
using System.IO.Compression;
using System.Text;
using System.Text.RegularExpressions;
using System.Xml;

partial class Program
{
    static Res LerXml(Item it)
    {
        // leitura direta do zip/XML em streaming (sem copiar o arquivo inteiro nem montar DOM)
        FileStream fs = null;
        for (int attempt = 0; attempt < 10; attempt++)
        {
            try { fs = new FileStream(it.Caminho, FileMode.Open, FileAccess.Read, FileShare.ReadWrite | FileShare.Delete); break; }
            catch (IOException) { System.Threading.Thread.Sleep(300); }
        }
        if (fs == null) fs = new FileStream(it.Caminho, FileMode.Open, FileAccess.Read, FileShare.ReadWrite | FileShare.Delete);
        using var _fs = fs;
        using var z = new ZipArchive(fs, ZipArchiveMode.Read);
        var nomes = new HashSet<string>(z.Entries.Select(e => e.FullName));
        string wbx;
        using (var s = z.GetEntry("xl/workbook.xml").Open()) using (var r = new StreamReader(s)) wbx = r.ReadToEnd();
        string rels;
        using (var s = z.GetEntry("xl/_rels/workbook.xml.rels").Open()) using (var r = new StreamReader(s)) rels = r.ReadToEnd();

        string rid = null;
        foreach (Match m in Regex.Matches(wbx, @"<(?:[a-zA-Z0-9_]+:)?sheet\b[^>]*>"))
        {
            var nm = Regex.Match(m.Value, @"\bname=""([^""]*)""");
            if (nm.Success && nm.Groups[1].Value == "Dados")
            {
                var rr = Regex.Match(m.Value, @"\br:id=""([^""]*)""");
                if (rr.Success) rid = rr.Groups[1].Value;
                break;
            }
        }
        if (rid == null) throw new Exception("aba Dados nao encontrada");
        string tgt = null;
        foreach (Match m in Regex.Matches(rels, @"<Relationship\b[^>]*>"))
        {
            if (m.Value.Contains($"Id=\"{rid}\""))
            {
                var tt = Regex.Match(m.Value, @"\bTarget=""([^""]*)""");
                if (tt.Success) tgt = tt.Groups[1].Value;
                break;
            }
        }
        if (tgt == null) throw new Exception("aba Dados nao encontrada");
        tgt = tgt.TrimStart('/');
        if (!tgt.StartsWith("xl/")) tgt = "xl/" + tgt;

        var shared = new List<string>();
        if (nomes.Contains("xl/sharedStrings.xml"))
        {
            using var s = z.GetEntry("xl/sharedStrings.xml").Open();
            using var xr = XmlReader.Create(s, new XmlReaderSettings { IgnoreComments = true, IgnoreProcessingInstructions = true });
            var sb = new StringBuilder();
            bool inSi = false, inT = false;
            while (xr.Read())
            {
                var nt = xr.NodeType;
                if (nt == XmlNodeType.Element)
                {
                    if (xr.LocalName == "si") { inSi = true; sb.Clear(); }
                    else if (inSi && xr.LocalName == "t") inT = !xr.IsEmptyElement;
                }
                else if (nt == XmlNodeType.Text || nt == XmlNodeType.CDATA || nt == XmlNodeType.Whitespace || nt == XmlNodeType.SignificantWhitespace)
                {
                    if (inSi && inT) sb.Append(xr.Value);
                }
                else if (nt == XmlNodeType.EndElement)
                {
                    if (xr.LocalName == "t") inT = false;
                    else if (xr.LocalName == "si") { shared.Add(sb.ToString()); inSi = false; }
                }
            }
        }

        var rows = new Dictionary<int, Dictionary<int, object>>();
        int maxr = 0;
        using (var ss = z.GetEntry(tgt).Open())
        using (var sr = XmlReader.Create(ss, new XmlReaderSettings { IgnoreComments = true, IgnoreProcessingInstructions = true }))
        {
            Dictionary<int, object> curDic = null;
            int curCol = -1;
            string curT = null;
            bool inCell = false, inV = false, inT = false, inIs = false;
            var vb = new StringBuilder();
            while (sr.Read())
            {
                var nt = sr.NodeType;
                if (nt == XmlNodeType.Element)
                {
                    string ln = sr.LocalName;
                    if (ln == "row")
                    {
                        int rn = int.Parse(sr.GetAttribute("r"));
                        if (rn > maxr) maxr = rn;
                        curDic = new Dictionary<int, object>();
                        rows[rn] = curDic;
                        if (sr.IsEmptyElement) curDic = null;
                    }
                    else if (curDic != null && ln == "c")
                    {
                        string ref_ = sr.GetAttribute("r");
                        curT = sr.GetAttribute("t");
                        int col = 0;
                        if (ref_ != null)
                        {
                            foreach (char ch in ref_)
                            {
                                if (ch >= 'A' && ch <= 'Z') col = col * 26 + (ch - 64);
                                else if (ch >= 'a' && ch <= 'z') col = col * 26 + (ch - 96);
                                else break;
                            }
                        }
                        curCol = col;
                        inCell = !sr.IsEmptyElement && col >= 1 && col <= 7;
                        vb.Clear();
                    }
                    else if (inCell)
                    {
                        if (ln == "v") { inV = !sr.IsEmptyElement; }
                        else if (ln == "t") { inT = !sr.IsEmptyElement; }
                        else if (ln == "is") { inIs = !sr.IsEmptyElement; }
                    }
                }
                else if (nt == XmlNodeType.Text || nt == XmlNodeType.CDATA || nt == XmlNodeType.Whitespace || nt == XmlNodeType.SignificantWhitespace)
                {
                    if (inCell && (inV || (inIs && inT))) vb.Append(sr.Value);
                }
                else if (nt == XmlNodeType.EndElement)
                {
                    string ln = sr.LocalName;
                    if (ln == "v") inV = false;
                    else if (ln == "t") inT = false;
                    else if (ln == "is") inIs = false;
                    else if (ln == "c" && inCell && curDic != null)
                    {
                        inCell = false; inV = false; inT = false; inIs = false;
                        string rawv = vb.ToString();
                        string t = curT ?? "";
                        object val = null;
                        if (t == "s")
                        {
                            if (int.TryParse(rawv.Trim(), out int idx) && idx >= 0 && idx < shared.Count) val = shared[idx];
                        }
                        else if (t == "inlineStr" || t == "str") val = rawv;
                        else if (t == "b") val = rawv.Trim() == "1";
                        else if (t == "e") val = rawv;
                        else
                        {
                            string tv = rawv.Trim();
                            if (tv.Length > 0)
                            {
                                if (double.TryParse(tv.Replace(",", "."), NumberStyles.Any, CultureInfo.InvariantCulture, out double dd)) val = dd;
                                else val = rawv;
                            }
                        }
                        curDic[curCol - 1] = val;
                    }
                    else if (ln == "row") curDic = null;
                }
            }
        }

        Func<int, int, object> cel = (r, i) => rows.ContainsKey(r) && rows[r].ContainsKey(i) ? rows[r][i] : null;

        object g1 = cel(1, 6);
        object g2 = cel(2, 6);
        string setor = Texto(g2).ToUpperInvariant();
        if (string.IsNullOrEmpty(setor))
            setor = it.CliNome.ToUpperInvariant();

        DateTime? g1Data = null;
        if (g1 is double gd && gd >= 20000 && gd <= 80000)
        {
            DateTime base_ = wbx.Contains("date1904=\"1\"") ? new DateTime(1904, 1, 1) : new DateTime(1899, 12, 30);
            try { g1Data = base_.AddDays(gd).Date; } catch { }
        }

        var linhas = new List<Linha>();
        for (int rn = 4; rn <= maxr; rn++)
        {
            if (!rows.ContainsKey(rn)) continue;
            var r = rows[rn];
            string nome = Texto(r.ContainsKey(0) ? r[0] : null);
            if (string.IsNullOrEmpty(nome) || nome == "0") continue;
            string cdo = Texto(r.ContainsKey(3) ? r[3] : null);
            string ot = NormalizaOt(r.ContainsKey(2) ? r[2] : null);
            string desc = Texto(r.ContainsKey(4) ? r[4] : null);
            if (desc == "0") desc = "";
            double hhn = Numero(r.ContainsKey(5) ? r[5] : null);
            double hhe = Numero(r.ContainsKey(6) ? r[6] : null);
            string status = Classificador.Classificar(cdo, desc);
            linhas.Add(new Linha
            {
                Setor = setor,
                Data = it.DataNome,
                Arquivo = it.Arquivo,
                Pasta = it.Pasta,
                Nome = nome,
                Matr = Texto(r.ContainsKey(1) ? r[1] : null),
                Ot = ot,
                Cdo = string.IsNullOrEmpty(cdo) ? "(sem CDO)" : cdo,
                Desc = desc,
                Hhn = hhn,
                Hhe = hhe,
                Status = status
            });
        }

        return new Res { Data = it.DataNome, Setor = setor, G1Data = g1Data, Linhas = linhas };
    }
}
