package br.apropriahh;

import java.awt.*;
import java.awt.event.*;
import java.io.*;
import java.nio.charset.StandardCharsets;
import java.time.LocalDate;
import java.util.ArrayList;
import java.util.List;
import java.util.concurrent.ConcurrentLinkedQueue;
import java.util.concurrent.TimeUnit;
import javax.swing.*;
import javax.swing.border.*;

/**
 * Janela Swing moderna: Nimbus L&F + cards arredondados + paleta navy/verde. Mesmo gerador e
 * cuidados de performance (log em lotes, teste rápido da pasta).
 */
public class GuiSwingModerno {
  static final String RAIZ_PADRAO = Gui.RAIZ_PADRAO;

  private JFrame f;
  private JTextField raiz, mes, de, ate, cliente, saida;
  private JTextArea log;
  private JLabel status;
  private JButton btnGerar;
  private JProgressBar prog;
  private JCheckBox abrirAuto, usarCache;
  private final ConcurrentLinkedQueue<String> filaLog = new ConcurrentLinkedQueue<>();
  private volatile boolean rodando = false;

  public static void abrir() {
    try {
      UIManager.setLookAndFeel("javax.swing.plaf.nimbus.NimbusLookAndFeel");
    } catch (Exception ignored) {
    }
    aplicarNimbus();
    SwingUtilities.invokeLater(() -> new GuiSwingModerno().build());
  }

  static void aplicarNimbus() {
    try {
      UIManager.put("control", new Color(0xF4F7FB));
      UIManager.put("info", Color.WHITE);
      UIManager.put("nimbusBase", Gui.TEAL);
      UIManager.put("nimbusBlueGrey", new Color(0xD5DEEA));
      UIManager.put("nimbusFocus", Gui.GREEN);
      UIManager.put("nimbusLightBackground", Color.WHITE);
      UIManager.put("nimbusSelectedText", Color.WHITE);
      UIManager.put("text", Gui.DARK);
    } catch (Exception ignored) {
    }
  }

  void build() {
    f = new JFrame("ApropriaHH | Apropriação de horas - Java (Swing moderno)");
    f.setDefaultCloseOperation(JFrame.EXIT_ON_CLOSE);
    f.setIconImage(Gui.icone(64));
    f.setMinimumSize(new Dimension(700, 560));
    f.setSize(780, 660);
    f.setLocationRelativeTo(null);

    JPanel root = new JPanel(new BorderLayout(10, 10));
    root.setBackground(new Color(0x1A1A1A));
    root.setBorder(new EmptyBorder(12, 12, 12, 12));

    root.add(header(), BorderLayout.NORTH);

    JPanel centro = new JPanel(new BorderLayout(0, 10));
    centro.setOpaque(false);
    centro.add(card(formulario()), BorderLayout.NORTH);
    centro.add(card(andamento()), BorderLayout.CENTER);
    root.add(centro, BorderLayout.CENTER);

    JPanel sul = new JPanel(new BorderLayout(8, 6));
    sul.setOpaque(false);
    JPanel acao = new JPanel(new BorderLayout(8, 0));
    acao.setOpaque(false);
    abrirAuto = new JCheckBox("Abrir o relatório quando terminar", true);
    abrirAuto.setForeground(Color.WHITE);
    abrirAuto.setOpaque(false);
    abrirAuto.setFont(new Font("Segoe UI", Font.PLAIN, 12));
    acao.add(abrirAuto, BorderLayout.WEST);
    btnGerar = new JButton("Gerar relatório");
    btnGerar.setFont(new Font("Segoe UI", Font.BOLD, 13));
    btnGerar.setBackground(new Color(0xC0C0C0));
    btnGerar.setForeground(new Color(0x111111));
    btnGerar.setFocusPainted(false);
    btnGerar.addActionListener(e -> gerar());
    acao.add(btnGerar, BorderLayout.EAST);
    sul.add(acao, BorderLayout.NORTH);

    JPanel linhaStatus = new JPanel(new BorderLayout(8, 0));
    linhaStatus.setOpaque(false);
    prog = new JProgressBar();
    prog.setPreferredSize(new Dimension(140, 16));
    prog.setStringPainted(false);
    status = new JLabel("Pronto.");
    status.setFont(new Font("Segoe UI", Font.PLAIN, 12));
    status.setForeground(new Color(0x9A9A9A));
    linhaStatus.add(prog, BorderLayout.WEST);
    linhaStatus.add(status, BorderLayout.CENTER);
    sul.add(linhaStatus, BorderLayout.SOUTH);
    root.add(sul, BorderLayout.SOUTH);

    f.setContentPane(root);
    f.getRootPane().setDefaultButton(btnGerar);

    Timer timer = new Timer(60, e -> drenarLog());
    timer.start();

    f.setVisible(true);
    raiz.requestFocusInWindow();
  }

  private JComponent header() {
    JPanel h = new JPanel(new BorderLayout());
    h.setOpaque(false);
    JLabel titulo = new JLabel("ApropriaHH | Apropriação de horas");
    titulo.setFont(new Font("Segoe UI", Font.BOLD, 20));
    titulo.setForeground(new Color(0xE8E8E8));
    JLabel sub = new JLabel("Consolida os arquivos da pasta e subpastas em um único Excel");
    sub.setFont(new Font("Segoe UI", Font.PLAIN, 11));
    sub.setForeground(new Color(0x9A9A9A));
    JPanel tit = new JPanel(new GridLayout(2, 1));
    tit.setOpaque(false);
    tit.add(titulo);
    tit.add(sub);
    h.add(tit, BorderLayout.WEST);

    return h;
  }

  private static JPanel card(JComponent c) {
    JPanel p = new JPanel(new BorderLayout());
    p.setBackground(new Color(0x262626));
    p.setBorder(
        new CompoundBorder(
            new LineBorder(new Color(0x3A3A3A), 1, true), new EmptyBorder(10, 10, 10, 10)));
    p.add(c, BorderLayout.CENTER);
    return p;
  }

  private JComponent formulario() {
    JPanel p = new JPanel(new GridBagLayout());
    p.setOpaque(false);
    GridBagConstraints g = new GridBagConstraints();
    g.insets = new Insets(4, 5, 4, 5);
    g.fill = GridBagConstraints.HORIZONTAL;
    g.anchor = GridBagConstraints.WEST;
    LocalDate hoje = Gui.periodoInicial();

    raiz = campo(RAIZ_PADRAO, 300);
    addLinha(p, g, 0, "Pasta dos arquivos", raiz, 1.0);
    g.gridx = 3;
    g.weightx = 0;
    JButton pPasta = botao("Escolher pasta…");
    pPasta.addActionListener(e -> escolherPasta());
    p.add(pPasta, g);

    mes = campo(String.format("%04d-%02d", hoje.getYear(), hoje.getMonthValue()), 100);
    de = campo("", 100);
    ate = campo("", 100);
    addLinha(p, g, 1, "Mês (AAAA-MM)", mes, 0.4);
    addLinha(p, g, 2, "De (DD-MM-AAAA)", de, 0.4);
    addLinha(p, g, 3, "Até (DD-MM-AAAA)", ate, 0.4);

    cliente = campo("", 200);
    addLinha(p, g, 4, "Cliente (opcional)", cliente, 1.0);

    saida =
        campo(
            "relatorio_"
                + hoje.getYear()
                + "_"
                + String.format("%02d", hoje.getMonthValue())
                + ".xlsx",
            300);
    addLinha(p, g, 5, "Relatório de saída", saida, 1.0);
    g.gridx = 3;
    g.weightx = 0;
    JButton pArq = botao("Salvar como…");
    pArq.addActionListener(e -> escolherArquivo());
    p.add(pArq, g);
    usarCache = new JCheckBox("Usar cache para arquivos sem alterações", true);
    usarCache.setOpaque(false);
    usarCache.setForeground(Color.WHITE);
    usarCache.setFont(new Font("Segoe UI", Font.PLAIN, 12));
    g.gridx = 0;
    g.gridy = 6;
    g.gridwidth = 3;
    g.weightx = 1;
    p.add(usarCache, g);
    g.gridwidth = 1;
    g.gridx = 3;
    g.weightx = 0;
    JButton pLimpar = botao("Limpar cache");
    pLimpar.addActionListener(e -> limparCache());
    p.add(pLimpar, g);

    return p;
  }

  private JComponent andamento() {
    JPanel p = new JPanel(new BorderLayout());
    p.setOpaque(false);
    JLabel t = new JLabel("Andamento");
    t.setFont(new Font("Segoe UI", Font.BOLD, 12));
    t.setForeground(Color.WHITE);
    p.add(t, BorderLayout.NORTH);
    log = new JTextArea();
    log.setEditable(false);
    log.setFont(new Font("Consolas", Font.PLAIN, 12));
    log.setForeground(new Color(0xC0C0C0));
    log.setBackground(new Color(0x2F2F2F));
    log.setText(
        "Escolha a pasta e o período. O relatório lê os arquivos .xlsx pela data do nome, sem"
            + " fechar nenhuma planilha.\n");
    JScrollPane sp = new JScrollPane(log);
    sp.setVerticalScrollBarPolicy(ScrollPaneConstants.VERTICAL_SCROLLBAR_ALWAYS);
    p.add(sp, BorderLayout.CENTER);
    return p;
  }

  private JTextField campo(String val, int w) {
    JTextField t = new JTextField(val, Math.max(9, w / 10));
    t.setFont(new Font("Segoe UI", Font.PLAIN, 12));
    return t;
  }

  private static JButton botao(String texto) {
    JButton b = new JButton(texto);
    b.setFocusPainted(false);
    b.setFont(new Font("Segoe UI", Font.PLAIN, 12));
    return b;
  }

  private static void addLinha(
      JPanel p, GridBagConstraints g, int r, String label, JComponent comp, double weight) {
    g.gridx = 0;
    g.gridy = r;
    g.gridwidth = 1;
    g.weightx = 0;
    JLabel l = new JLabel(label);
    l.setFont(new Font("Segoe UI", Font.PLAIN, 12));
    l.setForeground(new Color(0xECEFF1));
    p.add(l, g);
    g.gridx = 1;
    g.gridwidth = 2;
    g.weightx = weight;
    p.add(comp, g);
    g.gridwidth = 1;
  }

  private void gerar() {
    if (rodando) return;
    String pasta = raiz.getText().trim();
    if (pasta.isEmpty() || !new File(pasta).isDirectory()) {
      JOptionPane.showMessageDialog(
          f,
          "Escolha uma pasta existente com os arquivos de apropriação.",
          "Pasta inválida",
          JOptionPane.WARNING_MESSAGE);
      return;
    }
    List<String> args = new ArrayList<>();
    args.add("--raiz");
    args.add(pasta);
    boolean temMes = !mes.getText().trim().isEmpty(),
        temDe = !de.getText().trim().isEmpty(),
        temAte = !ate.getText().trim().isEmpty();
    if (temDe || temAte) {
      if (!temDe || !temAte) {
        JOptionPane.showMessageDialog(
            f,
            "Preencha as duas datas (De e Até) no formato DD-MM-AAAA.",
            "Período incompleto",
            JOptionPane.WARNING_MESSAGE);
        return;
      }
      args.add("--de");
      args.add(de.getText().trim());
      args.add("--ate");
      args.add(ate.getText().trim());
    } else if (temMes) {
      args.add("--mes");
      args.add(mes.getText().trim());
    }
    if (!cliente.getText().trim().isEmpty()) {
      args.add("--cliente");
      args.add(cliente.getText().trim());
    }
    if (!saida.getText().trim().isEmpty()) {
      args.add("--saida");
      args.add(saida.getText().trim());
    }
    if (!usarCache.isSelected()) {
      args.add("--sem-cache");
    }

    rodando = true;
    btnGerar.setEnabled(false);
    filaLog.clear();
    log.setText("");
    prog.setIndeterminate(true);
    status.setText("Lendo os arquivos...");
    status.setForeground(new Color(0xC0C0C0));

    final String[] argsF = args.toArray(new String[0]);
    Thread t =
        new Thread(
            () -> {
              PrintStream oldOut = System.out, oldErr = System.err;
              ByteArrayOutputStream buf = new ByteArrayOutputStream();
              PrintStream cap = new PrintStream(new LineStream(buf), true, StandardCharsets.UTF_8);
              String erro = null;
              try {
                System.setOut(cap);
                System.setErr(cap);
                Relatorio.main(argsF);
                cap.flush();
              } catch (Throwable ex) {
                erro = String.valueOf(ex);
              } finally {
                System.setOut(oldOut);
                System.setErr(oldErr);
              }
              final String erroF = erro;
              SwingUtilities.invokeLater(() -> finalizar(erroF));
            },
            "gerador-swing-moderno");
    t.setDaemon(true);
    t.start();
  }

  private class LineStream extends OutputStream {
    private final ByteArrayOutputStream buf;

    LineStream(ByteArrayOutputStream buf) {
      this.buf = buf;
    }

    @Override
    public void write(int b) {
      if (b == '\n') {
        String s = new String(buf.toByteArray(), StandardCharsets.UTF_8);
        buf.reset();
        String t = s.trim();
        if (t.contains("Log4j2 could not find")) return;
        if (!t.isEmpty()) filaLog.add(s);
      } else if (b != '\r') {
        buf.write(b);
      }
    }

    @Override
    public void write(byte[] b, int off, int len) {
      for (int i = 0; i < len; i++) write(b[off + i]);
    }
  }

  private void drenarLog() {
    if (filaLog.isEmpty()) return;
    StringBuilder sb = new StringBuilder();
    String s;
    int n = 0;
    while ((s = filaLog.poll()) != null && n++ < 60) sb.append(s).append('\n');
    if (sb.length() > 0) {
      log.append(sb.toString());
      log.setCaretPosition(log.getDocument().getLength());
    }
  }

  private void finalizar(String erro) {
    rodando = false;
    btnGerar.setEnabled(true);
    prog.setIndeterminate(false);
    drenarLog();
    String logTxt = log.getText();
    String gerado = null;
    for (String ln : logTxt.split("\\R")) {
      String t = ln.trim();
      if (t.startsWith("gerado:")) gerado = t.substring(t.indexOf(':') + 1).trim();
    }
    if (erro != null || gerado == null) {
      status.setText("Falha ao gerar o relatório.");
      status.setForeground(new Color(0xDC2626));
      String det = erro != null ? erro : "Veja o andamento acima.";
      JOptionPane.showMessageDialog(f, det, "Não foi possível gerar", JOptionPane.ERROR_MESSAGE);
      return;
    }
    File arq = new File(gerado);
    if (!arq.isAbsolute()) arq = new File(System.getProperty("user.dir"), gerado);
    status.setText("Pronto: " + arq.getAbsolutePath());
    status.setForeground(new Color(0xC0C0C0));
    log.append("\nRelatório gerado: " + arq.getAbsolutePath() + "\n");
    if (abrirAuto.isSelected()) abrir(arq);
    JOptionPane.showMessageDialog(
        f,
        "Relatório gerado:\n" + arq.getAbsolutePath(),
        "Relatório gerado",
        JOptionPane.INFORMATION_MESSAGE);
  }

  private void abrir(File arq) {
    try {
      if (Desktop.isDesktopSupported() && Desktop.getDesktop().isSupported(Desktop.Action.OPEN))
        Desktop.getDesktop().open(arq);
      else new ProcessBuilder("cmd", "/c", "start", "", arq.getAbsolutePath()).start();
    } catch (Exception ex) {
      status.setText("Abra manualmente: " + arq.getAbsolutePath());
    }
  }

  private static boolean pastaResponde(String caminho) {
    if (caminho == null || caminho.trim().isEmpty()) return false;
    final File dir = new File(caminho.trim());
    if (!dir.isDirectory()) return false;
    java.util.concurrent.Future<Boolean> fut =
        java.util.concurrent.Executors.newSingleThreadExecutor(
                r -> {
                  Thread t = new Thread(r);
                  t.setDaemon(true);
                  return t;
                })
            .submit(() -> dir.listFiles() != null);
    try {
      return fut.get(600, TimeUnit.MILLISECONDS);
    } catch (Exception e) {
      fut.cancel(true);
      return false;
    }
  }

  private static File pastaSegura(String caminho) {
    if (pastaResponde(caminho)) return new File(caminho.trim());
    File docs = new File(System.getProperty("user.home"), "Documents");
    return docs.isDirectory() ? docs : new File(System.getProperty("user.home"));
  }

  private void limparCache() {
    String pasta = raiz.getText().trim();
    if (pasta.isEmpty() || !new File(pasta).isDirectory()) {
      JOptionPane.showMessageDialog(
          f, "Escolha uma pasta existente.", "Pasta inválida", JOptionPane.WARNING_MESSAGE);
      return;
    }
    Thread t =
        new Thread(
            () -> {
              try {
                Relatorio.main(new String[] {"--raiz", pasta, "--limpar-cache"});
              } catch (Throwable ex) {
                SwingUtilities.invokeLater(
                    () ->
                        JOptionPane.showMessageDialog(
                            f, String.valueOf(ex), "Erro", JOptionPane.ERROR_MESSAGE));
              }
            });
    t.setDaemon(true);
    t.start();
  }

  private void escolherPasta() {
    JFileChooser fc = new JFileChooser();
    fc.setFileSelectionMode(JFileChooser.DIRECTORIES_ONLY);
    fc.setDialogTitle("Selecione a pasta das apropriações");
    fc.setCurrentDirectory(pastaSegura(raiz.getText()));
    if (fc.showOpenDialog(f) == JFileChooser.APPROVE_OPTION && fc.getSelectedFile() != null)
      raiz.setText(fc.getSelectedFile().getAbsolutePath());
  }

  private void escolherArquivo() {
    String txt = saida.getText().trim();
    String nome = "relatorio.xlsx";
    File inicial;
    if (!txt.isEmpty()) {
      File cur = new File(txt);
      nome = cur.getName();
      inicial =
          cur.isAbsolute() && cur.getParentFile() != null
              ? pastaSegura(cur.getParent())
              : pastaSegura(System.getProperty("user.dir"));
    } else {
      inicial = pastaSegura(System.getProperty("user.dir"));
    }
    JFileChooser fc = new JFileChooser();
    fc.setDialogTitle("Salvar relatório como");
    fc.setFileFilter(
        new javax.swing.filechooser.FileNameExtensionFilter(
            "Pasta de trabalho Excel (*.xlsx)", "xlsx"));
    fc.setCurrentDirectory(inicial);
    fc.setSelectedFile(new File(inicial, nome));
    if (fc.showSaveDialog(f) == JFileChooser.APPROVE_OPTION && fc.getSelectedFile() != null) {
      String path = fc.getSelectedFile().getAbsolutePath();
      if (!path.toLowerCase().endsWith(".xlsx")) path += ".xlsx";
      saida.setText(path);
    }
  }
}
