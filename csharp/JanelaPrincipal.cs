using System;
using System.Collections.Concurrent;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.IO;
using System.Text;
using System.Threading.Tasks;
using System.Windows.Forms;

public class JanelaPrincipal : Form
{
    internal static readonly Color Navy = Color.FromArgb(0x1F, 0x38, 0x64), Blue = Color.FromArgb(0x2E, 0x75, 0xB6),
        Bg = Color.FromArgb(0xF4, 0xF7, 0xFB), Muted = Color.FromArgb(0x6B, 0x72, 0x80),
        Border = Color.FromArgb(0xD5, 0xDE, 0xEA), Green = Color.FromArgb(0x54, 0x82, 0x35);

    TextBox raiz, mes, de, ate, cliente, saida, log;
    Button btnGerar, btnEscolherPasta, btnEscolherArquivo;
    RadioButton rbMes, rbPeriodo;
    ProgressBar prog;
    CheckBox abrirAuto, usarCache;
    Label status;
    readonly ConcurrentQueue<string> filaLog = new ConcurrentQueue<string>();
    string resumo = "";
    volatile bool rodando = false;

    public JanelaPrincipal()
    {
        Text = "ApropriaHH | Apropriação de horas";
        ClientSize = new Size(880, 640);
        MinimumSize = new Size(820, 620);
        StartPosition = FormStartPosition.CenterScreen;
        BackColor = Bg;
        Font = new Font("Segoe UI", 9.5f);
        Icon = CriarIcone();

        var header = new PainelGradiente { Dock = DockStyle.Top, Height = 86 };
        var titulo = new Label
        {
            Text = "ApropriaHH | Apropriação de horas",
            Font = new Font("Segoe UI", 20f, FontStyle.Bold),
            ForeColor = Color.White,
            BackColor = Color.Transparent,
            AutoSize = true,
            Location = new Point(22, 14)
        };
        var subtitulo = new Label
        {
            Text = "Consolida os arquivos da pasta e subpastas  ·  Dashboard, resumos, abas por OT e gráficos",
            Font = new Font("Segoe UI", 10f),
            ForeColor = Color.FromArgb(0xD6, 0xE4, 0xF7),
            BackColor = Color.Transparent,
            AutoSize = true,
            Location = new Point(24, 52)
        };
        header.Controls.Add(titulo);
        header.Controls.Add(subtitulo);
        Controls.Add(header);

        var footer = new Panel { Dock = DockStyle.Bottom, Height = 96, BackColor = Bg };
        abrirAuto = new CheckBox { Text = "Abrir o relatório quando terminar", Checked = true, AutoSize = true, ForeColor = Muted, Location = new Point(22, 18) };
        usarCache = new CheckBox { Text = "Usar cache", Checked = true, AutoSize = true, ForeColor = Muted, Location = new Point(22, 40) };
        var btnLimparCache = new Button { Text = "Limpar cache", FlatStyle = FlatStyle.Flat, BackColor = Color.White, ForeColor = Blue, Size = new Size(110, 26), Location = new Point(140, 38), Cursor = Cursors.Hand };
        btnLimparCache.Click += (s, e) => LimparCache();
        btnGerar = new Button
        {
            Text = "Gerar relatório",
            FlatStyle = FlatStyle.Flat,
            BackColor = Blue,
            ForeColor = Color.White,
            Font = new Font("Segoe UI", 10.5f, FontStyle.Bold),
            Size = new Size(190, 40),
            Anchor = AnchorStyles.Top | AnchorStyles.Right,
            Cursor = Cursors.Hand
        };
        btnGerar.FlatAppearance.BorderSize = 0;
        btnGerar.FlatAppearance.MouseOverBackColor = Color.FromArgb(0x3A, 0x82, 0xC4);
        btnGerar.Location = new Point(ClientSize.Width - 22 - 190, 10);
        btnGerar.Click += (s, e) => Gerar();

        prog = new ProgressBar { Style = ProgressBarStyle.Continuous, Size = new Size(120, 6), Location = new Point(22, 66), Anchor = AnchorStyles.Left | AnchorStyles.Bottom };
        status = new Label { Text = "Pronto.", AutoSize = true, ForeColor = Muted, Location = new Point(154, 60), Anchor = AnchorStyles.Left | AnchorStyles.Bottom };
        footer.Controls.Add(abrirAuto);
        footer.Controls.Add(usarCache);
        footer.Controls.Add(btnLimparCache);
        footer.Controls.Add(btnGerar);
        footer.Controls.Add(prog);
        footer.Controls.Add(status);
        footer.Resize += (s, e) => { btnGerar.Location = new Point(footer.Width - 22 - btnGerar.Width, 10); };
        Controls.Add(footer);

        var corpo = new Panel { Dock = DockStyle.Fill, BackColor = Bg, Padding = new Padding(18, 14, 18, 6) };
        var form = new Panel { Dock = DockStyle.Top, Height = 236, BackColor = Color.White, Padding = new Padding(16, 12, 16, 10) };
        form.Paint += (s, e) => ControlPaint.DrawBorder(e.Graphics, form.ClientRectangle, Border, ButtonBorderStyle.Solid);
        corpo.Controls.Add(form);

        int y = 14;
        raiz = AddRow(form, "Pasta dos arquivos", "exemplos", y, 420);
        btnEscolherPasta = AddButton(form, "Escolher pasta…", raiz.Right + 10, y - 1, (s, e) => EscolherPasta());
        y += 42;

        var lblPeriodo = new Label { Text = "Período", ForeColor = Muted, AutoSize = true, Location = new Point(16, y + 4) };
        form.Controls.Add(lblPeriodo);
        rbMes = new RadioButton { Text = "Mês", Checked = true, AutoSize = true, Location = new Point(164, y), ForeColor = Navy };
        rbPeriodo = new RadioButton { Text = "Período (De/Até)", AutoSize = true, Location = new Point(236, y), ForeColor = Navy };
        form.Controls.Add(rbMes);
        form.Controls.Add(rbPeriodo);
        y += 34;
        var periodoInicial = File.Exists("exemplos/Aurora/Aurora 08-06-2026.xlsx") ? new DateTime(2026, 6, 1) : DateTime.Today;
        mes = AddRow(form, "Mês (AAAA-MM)", periodoInicial.ToString("yyyy-MM"), y, 130);
        y += 38;
        de = AddRow(form, "De (DD-MM-AAAA)", "", y, 130);
        ate = AddField(form, "Até (DD-MM-AAAA)", "", 380, y, 130);
        y += 38;
        cliente = AddRow(form, "Cliente (opcional)", "", y, 220);
        y += 38;
        saida = AddRow(form, "Relatório de saída", $"relatorio_{periodoInicial:yyyy_MM}.xlsx", y, 420);
        btnEscolherArquivo = AddButton(form, "Salvar como…", saida.Right + 10, y - 1, (s, e) => EscolherArquivo());

        rbMes.CheckedChanged += (s, e) => AplicarPeriodo();
        rbPeriodo.CheckedChanged += (s, e) => AplicarPeriodo();
        AplicarPeriodo();

        var logWrap = new Panel { Dock = DockStyle.Fill, BackColor = Color.White, Padding = new Padding(6, 4, 6, 6) };
        logWrap.Paint += (s, e) => ControlPaint.DrawBorder(e.Graphics, logWrap.ClientRectangle, Border, ButtonBorderStyle.Solid);
        var lblLog = new Label { Text = "Andamento", Dock = DockStyle.Top, Height = 22, ForeColor = Muted, Font = new Font("Segoe UI", 8.5f, FontStyle.Bold), TextAlign = ContentAlignment.BottomLeft };
        log = new TextBox
        {
            Multiline = true,
            ReadOnly = true,
            ScrollBars = ScrollBars.Vertical,
            Dock = DockStyle.Fill,
            BorderStyle = BorderStyle.None,
            BackColor = Color.FromArgb(0x0F, 0x17, 0x2A),
            ForeColor = Color.FromArgb(0xE2, 0xE8, 0xF0),
            Font = new Font("Consolas", 9.5f),
            Text = "Escolha a pasta e o período. O relatório lê os arquivos .xlsx pela data do nome, sem fechar nenhuma planilha."
        };
        logWrap.Controls.Add(log);
        logWrap.Controls.Add(lblLog);
        corpo.Controls.Add(logWrap);
        Controls.Add(corpo);
        corpo.BringToFront();

        // drena o log em lotes na thread da interface (não trava durante a geração)
        var timer = new System.Windows.Forms.Timer { Interval = 80 };
        timer.Tick += (s, e) => DrenarLog();
        timer.Start();
    }

    static Icon CriarIcone()
    {
        using var bmp = new Bitmap(64, 64);
        using (var g = Graphics.FromImage(bmp))
        {
            g.SmoothingMode = SmoothingMode.AntiAlias;
            g.Clear(Color.Transparent);
            using var path = new GraphicsPath();
            int r = 16;
            path.AddArc(0, 0, r, r, 180, 90);
            path.AddArc(64 - r, 0, r, r, 270, 90);
            path.AddArc(64 - r, 64 - r, r, r, 0, 90);
            path.AddArc(0, 64 - r, r, r, 90, 90);
            path.CloseFigure();
            using var grad = new LinearGradientBrush(new Rectangle(0, 0, 64, 64), Navy, Blue, 45f);
            g.FillPath(grad, path);
            int[] hs = { 12, 22, 17, 28 };
            Color[] cs = { Color.FromArgb(0x7F, 0xB3, 0xE3), Color.White, Color.FromArgb(0x7F, 0xB3, 0xE3), Color.FromArgb(0xF4, 0xB1, 0x83) };
            for (int i = 0; i < 4; i++)
                using (var b = new SolidBrush(cs[i])) g.FillRectangle(b, 11 + i * 11, 50 - hs[i], 7, hs[i]);
        }
        return Icon.FromHandle(bmp.GetHicon());
    }

    TextBox AddField(Panel parent, string label, string val, int x, int y, int width)
    {
        parent.Controls.Add(new Label { Text = label, ForeColor = Muted, AutoSize = true, Location = new Point(x, y + 7) });
        var tb = new TextBox { Text = val, Location = new Point(x + 148, y), Width = width, BorderStyle = BorderStyle.FixedSingle, BackColor = Color.White };
        parent.Controls.Add(tb);
        return tb;
    }

    TextBox AddRow(Panel parent, string label, string val, int y, int width) => AddField(parent, label, val, 16, y, width);

    Button AddButton(Panel parent, string texto, int x, int y, EventHandler click)
    {
        var b = new Button
        {
            Text = texto,
            Location = new Point(x, y),
            Size = new Size(128, 30),
            FlatStyle = FlatStyle.Flat,
            BackColor = Color.FromArgb(0xED, 0xF2, 0xF9),
            ForeColor = Navy,
            Cursor = Cursors.Hand
        };
        b.FlatAppearance.BorderColor = Border;
        b.FlatAppearance.MouseOverBackColor = Color.FromArgb(0xE2, 0xEA, 0xF4);
        b.Click += click;
        parent.Controls.Add(b);
        return b;
    }

    void AplicarPeriodo()
    {
        bool m = rbMes.Checked;
        mes.Enabled = m;
        de.Enabled = !m;
        ate.Enabled = !m;
        mes.BackColor = m ? Color.White : Color.FromArgb(0xF1, 0xF5, 0xFA);
        de.BackColor = m ? Color.FromArgb(0xF1, 0xF5, 0xFA) : Color.White;
        ate.BackColor = m ? Color.FromArgb(0xF1, 0xF5, 0xFA) : Color.White;
    }

    // ---------- diálogos sem travar em rede lenta ----------
    static bool PastaResponde(string caminho)
    {
        if (string.IsNullOrWhiteSpace(caminho)) return false;
        string p = caminho.Trim();
        try
        {
            var t = Task.Run(() => { try { return Directory.Exists(p) && Directory.GetFileSystemEntries(p) != null; } catch { return false; } });
            return t.Wait(600) && t.Result;
        }
        catch { return false; }
    }

    static string PastaSegura(string caminho)
    {
        if (PastaResponde(caminho)) return caminho.Trim();
        string docs = Environment.GetFolderPath(Environment.SpecialFolder.MyDocuments);
        return Directory.Exists(docs) ? docs : Environment.GetFolderPath(Environment.SpecialFolder.UserProfile);
    }

    void LimparCache()
    {
        string pasta = raiz.Text.Trim();
        if (pasta.Length == 0 || !Directory.Exists(pasta)) { MostrarInfo("Pasta inválida", "Escolha uma pasta existente.", false); return; }
        Task.Run(() =>
        {
            try
            {
                var p = new System.Diagnostics.Process();
                p.StartInfo.FileName = "dotnet";
                p.StartInfo.Arguments = $"\"{AppDomain.CurrentDomain.BaseDirectory}relatorio_cs.dll\" --raiz \"{pasta}\" --limpar-cache";
                p.StartInfo.UseShellExecute = false;
                p.StartInfo.CreateNoWindow = true;
                p.Start(); p.WaitForExit();
                Invoke(new Action(() => MostrarInfo("Cache", "Cache removido.", true)));
            }
            catch (Exception ex) { Invoke(new Action(() => MostrarInfo("Erro", ex.Message, false))); }
        });
    }

    void EscolherPasta()
    {
        try
        {
            using var dlg = new FolderBrowserDialog
            {
                Description = "Selecione a pasta das apropriações",
                UseDescriptionForTitle = true,
                InitialDirectory = PastaSegura(raiz.Text)
            };
            if (dlg.ShowDialog(this) == DialogResult.OK) raiz.Text = dlg.SelectedPath;
        }
        catch (Exception ex) { MostrarInfo("Não foi possível abrir o seletor", ex.Message, false); }
    }

    void EscolherArquivo()
    {
        try
        {
            string txt = saida.Text.Trim();
            string nome = "relatorio.xlsx";
            string inicial = PastaSegura(Environment.CurrentDirectory);
            if (!string.IsNullOrEmpty(txt))
            {
                try
                {
                    if (Path.IsPathRooted(txt))
                    {
                        nome = Path.GetFileName(txt);
                        inicial = PastaSegura(Path.GetDirectoryName(txt));
                    }
                    else nome = Path.GetFileName(txt);
                }
                catch { }
            }
            using var dlg = new SaveFileDialog
            {
                Title = "Salvar relatório como",
                FileName = nome,
                InitialDirectory = inicial,
                Filter = "Excel (*.xlsx)|*.xlsx",
                DefaultExt = "xlsx",
                OverwritePrompt = true
            };
            if (dlg.ShowDialog(this) == DialogResult.OK)
            {
                string path = dlg.FileName;
                if (!path.ToLowerInvariant().EndsWith(".xlsx")) path += ".xlsx";
                saida.Text = path;
            }
        }
        catch (Exception ex) { MostrarInfo("Não foi possível abrir o seletor", ex.Message, false); }
    }

    // ---------- geração ----------
    class GuiWriter : TextWriter
    {
        readonly ConcurrentQueue<string> fila;
        readonly StringBuilder buf = new StringBuilder();
        readonly Action<string> linha;
        public GuiWriter(ConcurrentQueue<string> fila, Action<string> linha) { this.fila = fila; this.linha = linha; }
        public override Encoding Encoding => Encoding.UTF8;
        public override void Write(char value)
        {
            if (value == '\n') { string s = buf.ToString(); buf.Clear(); linha(s); }
            else if (value != '\r') buf.Append(value);
        }
        public override void Write(string value)
        {
            if (value == null) return;
            foreach (char c in value) Write(c);
        }
        public override void WriteLine(string value) => Write((value ?? "") + "\n");
    }

    void TratarLinha(string line)
    {
        string t = line.Trim();
        if (t.Contains("Log4j2 could not find")) return;
        if (t.StartsWith("linhas=")) resumo = t;
        if (t.Length > 0) filaLog.Enqueue(line);
    }

    void DrenarLog()
    {
        if (filaLog.IsEmpty) return;
        var sb = new StringBuilder();
        int n = 0;
        while (n++ < 60 && filaLog.TryDequeue(out var s)) sb.Append(s).Append(Environment.NewLine);
        if (sb.Length == 0) return;
        if (log.TextLength > 400000) log.Text = "";
        log.AppendText(sb.ToString());
        if (rodando)
        {
            int idx = sb.ToString().LastIndexOf('[');
            if (idx >= 0)
            {
                string trecho = sb.ToString().Substring(idx);
                int sp = trecho.IndexOf(' ');
                if (sp > 0) status.Text = "Lendo " + trecho.Substring(1, Math.Max(0, Math.Min(sp - 1, trecho.Length - 1))) + "...";
            }
        }
    }

    void Gerar()
    {
        if (rodando) return;
        string pasta = raiz.Text.Trim();
        if (pasta.Length == 0 || !Directory.Exists(pasta))
        {
            MostrarInfo("Pasta inválida", "Escolha uma pasta existente com os arquivos de apropriação.", false);
            return;
        }
        var args = new System.Collections.Generic.List<string> { "--raiz", pasta };
        if (rbMes.Checked)
        {
            if (!string.IsNullOrWhiteSpace(mes.Text)) { args.Add("--mes"); args.Add(mes.Text.Trim()); }
        }
        else
        {
            if (string.IsNullOrWhiteSpace(de.Text) || string.IsNullOrWhiteSpace(ate.Text))
            {
                MostrarInfo("Período incompleto", "Preencha as duas datas (De e Até) no formato DD-MM-AAAA.", false);
                return;
            }
            args.Add("--de"); args.Add(de.Text.Trim());
            args.Add("--ate"); args.Add(ate.Text.Trim());
        }
        if (!string.IsNullOrWhiteSpace(cliente.Text)) { args.Add("--cliente"); args.Add(cliente.Text.Trim()); }
        if (!string.IsNullOrWhiteSpace(saida.Text)) { args.Add("--saida"); args.Add(saida.Text.Trim()); }
        if (!usarCache.Checked) args.Add("--sem-cache");

        rodando = true;
        resumo = "";
        btnGerar.Enabled = false;
        while (filaLog.TryDequeue(out _)) { }
        log.Text = "";
        prog.Style = ProgressBarStyle.Marquee;
        status.Text = "Lendo os arquivos...";
        status.ForeColor = Blue;
        string[] argsF = args.ToArray();

        Task.Run(() =>
        {
            var oldOut = Console.Out;
            var oldErr = Console.Error;
            var w = new GuiWriter(filaLog, TratarLinha);
            string erro = null;
            try
            {
                Console.SetOut(w);
                Console.SetError(w);
                Program.RunConsole(argsF);
                w.Flush();
            }
            catch (Exception ex) { erro = ex.ToString(); }
            finally
            {
                Console.SetOut(oldOut);
                Console.SetError(oldErr);
            }
            BeginInvoke(new Action(() => Finalizar(erro)));
        });
    }

    void Finalizar(string erro)
    {
        rodando = false;
        btnGerar.Enabled = true;
        prog.Style = ProgressBarStyle.Continuous;
        DrenarLog();
        string gerado = null;
        foreach (var ln in log.Text.Split(new[] { "\r\n", "\n" }, StringSplitOptions.RemoveEmptyEntries))
        {
            var t = ln.Trim();
            if (t.StartsWith("gerado:")) gerado = t.Substring(t.IndexOf(':') + 1).Trim();
        }
        if (erro != null || gerado == null)
        {
            status.Text = "Falha ao gerar o relatório.";
            status.ForeColor = Color.FromArgb(0xB9, 0x1C, 0x1C);
            string det = erro ?? UltimaLinhaUtil();
            MostrarInfo("Não foi possível gerar", det ?? "Veja o andamento acima.", false);
            return;
        }
        string caminho = Path.IsPathRooted(gerado) ? gerado : Path.Combine(Directory.GetCurrentDirectory(), gerado);
        status.Text = "Pronto: " + caminho;
        status.ForeColor = Green;
        log.AppendText(Environment.NewLine + "Relatório gerado: " + caminho + Environment.NewLine);
        bool comAbrir = !abrirAuto.Checked;
        if (abrirAuto.Checked) AbrirArquivo(caminho);
        MostrarInfo("Relatório gerado", caminho, comAbrir);
    }

    string UltimaLinhaUtil()
    {
        var ls = log.Text.Split(new[] { "\r\n", "\n" }, StringSplitOptions.RemoveEmptyEntries);
        for (int i = ls.Length - 1; i >= 0; i--)
        {
            var t = ls[i].Trim();
            if (t.Length == 0 || t.StartsWith("[") || t.StartsWith("pasta:") || t.StartsWith("periodo:")) continue;
            return t;
        }
        return null;
    }

    static void AbrirArquivo(string caminho)
    {
        try { System.Diagnostics.Process.Start(new System.Diagnostics.ProcessStartInfo(caminho) { UseShellExecute = true }); }
        catch { }
    }

    void MostrarInfo(string titulo, string texto, bool comAbrir)
    {
        using var dlg = new Form
        {
            Text = titulo,
            FormBorderStyle = FormBorderStyle.FixedDialog,
            StartPosition = FormStartPosition.CenterParent,
            MinimizeBox = false,
            MaximizeBox = false,
            ShowInTaskbar = false,
            BackColor = Color.White,
            ClientSize = new Size(500, comAbrir ? 190 : 150),
            Font = new Font("Segoe UI", 9.5f)
        };
        var lblT = new Label { Text = titulo, Font = new Font("Segoe UI", 13f, FontStyle.Bold), ForeColor = Navy, AutoSize = true, Location = new Point(20, 16) };
        var lblMsg = new Label { Text = texto, Location = new Point(20, 52), Size = new Size(460, 60), ForeColor = Color.FromArgb(0x1F, 0x29, 0x37) };
        dlg.Controls.Add(lblT);
        dlg.Controls.Add(lblMsg);
        var fechar = new Button { Text = "Fechar", DialogResult = DialogResult.Cancel, FlatStyle = FlatStyle.Flat, Size = new Size(100, 32), Location = new Point(500 - 20 - 100, dlg.ClientSize.Height - 48), BackColor = Color.FromArgb(0xED, 0xF2, 0xF9), ForeColor = Navy };
        fechar.FlatAppearance.BorderColor = Border;
        dlg.Controls.Add(fechar);
        dlg.CancelButton = fechar;
        if (comAbrir)
        {
            var abrir = new Button { Text = "Abrir agora", FlatStyle = FlatStyle.Flat, Size = new Size(120, 32), Location = new Point(500 - 20 - 100 - 10 - 120, dlg.ClientSize.Height - 48), BackColor = Blue, ForeColor = Color.White, Font = new Font("Segoe UI", 9.5f, FontStyle.Bold) };
            abrir.FlatAppearance.BorderSize = 0;
            abrir.Click += (s, e) => { dlg.Close(); AbrirArquivo(texto); };
            dlg.Controls.Add(abrir);
            dlg.AcceptButton = abrir;
        }
        dlg.ShowDialog(this);
    }
}

class PainelGradiente : Panel
{
    protected override void OnPaintBackground(PaintEventArgs e)
    {
        using var br = new LinearGradientBrush(ClientRectangle, JanelaPrincipal.Navy, JanelaPrincipal.Blue, 0f);
        e.Graphics.FillRectangle(br, ClientRectangle);
    }
}
