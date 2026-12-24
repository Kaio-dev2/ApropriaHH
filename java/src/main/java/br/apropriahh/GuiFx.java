package br.apropriahh;

import java.io.*;
import java.nio.charset.StandardCharsets;
import java.nio.file.Files;
import java.time.LocalDate;
import java.util.ArrayList;
import java.util.List;
import java.util.concurrent.ConcurrentLinkedQueue;
import java.util.concurrent.TimeUnit;
import java.util.concurrent.atomic.AtomicReference;
import java.util.regex.Matcher;
import java.util.regex.Pattern;
import javafx.animation.KeyFrame;
import javafx.animation.Timeline;
import javafx.application.Application;
import javafx.application.Platform;
import javafx.geometry.Insets;
import javafx.geometry.Pos;
import javafx.scene.Scene;
import javafx.scene.control.*;
import javafx.scene.image.Image;
import javafx.scene.layout.*;
import javafx.scene.paint.Color;
import javafx.scene.paint.CycleMethod;
import javafx.scene.paint.LinearGradient;
import javafx.scene.paint.Stop;
import javafx.stage.DirectoryChooser;
import javafx.stage.FileChooser;
import javafx.stage.Stage;
import javafx.util.Duration;
import javax.imageio.ImageIO;

public class GuiFx {
  static final String RAIZ_PADRAO = Gui.RAIZ_PADRAO;

  static final String C_BG = "#1A1A1A",
      C_CARD = "#262626",
      C_FIELD = "#2F2F2F",
      C_LINE = "#3A3A3A",
      C_ACCENT = "#C0C0C0",
      C_ACCENT_HOVER = "#D9D9D9",
      C_ACCENT_DARK = "#8A8A8A",
      C_TXT = "#E8E8E8",
      C_MUTED = "#9A9A9A",
      C_RED = "#DC2626";

  static final String CSS =
      ".root { -fx-font-family: 'Segoe UI'; -fx-background-color: "
          + C_BG
          + "; }"
          + ".titulo { -fx-text-fill: "
          + C_TXT
          + "; -fx-font-size: 20px; -fx-font-weight: bold; }"
          + ".subtitulo { -fx-text-fill: "
          + C_MUTED
          + "; -fx-font-size: 12px; }"
          + ".rotulo { -fx-text-fill: "
          + C_MUTED
          + "; -fx-font-size: 12px; }"
          + ".card { -fx-background-color: "
          + C_CARD
          + "; -fx-background-radius: 10; -fx-border-color: "
          + C_LINE
          + "; -fx-border-radius: 10; -fx-padding: 14; }"
          + ".campo { -fx-background-color: "
          + C_FIELD
          + "; -fx-text-fill: "
          + C_TXT
          + "; -fx-prompt-text-fill: "
          + C_MUTED
          + ";"
          + " -fx-background-radius: 6; -fx-border-color: "
          + C_LINE
          + "; -fx-border-radius: 6; -fx-padding: 7 10 7 10; -fx-font-size: 13px;"
          + " -fx-highlight-fill: "
          + C_ACCENT_DARK
          + "; -fx-highlight-text-fill: "
          + C_TXT
          + "; }"
          + ".campo:focused { -fx-border-color: "
          + C_ACCENT
          + "; }"
          + ".btn-sec { -fx-background-color: "
          + C_FIELD
          + "; -fx-text-fill: "
          + C_TXT
          + "; -fx-background-radius: 6; -fx-border-color: "
          + C_LINE
          + "; -fx-border-radius: 6; -fx-padding: 6 12 6 12; -fx-cursor: hand; -fx-font-size: 12px;"
          + " }.btn-sec:hover { -fx-background-color: "
          + C_LINE
          + "; -fx-border-color: "
          + C_ACCENT
          + "; }"
          + ".btn-prim { -fx-background-color: "
          + C_ACCENT
          + "; -fx-text-fill: #111111; -fx-font-weight: bold; -fx-font-size: 13px;"
          + " -fx-background-radius: 8; -fx-padding: 9 24 9 24; -fx-cursor: hand; }"
          + ".btn-prim:hover { -fx-background-color: "
          + C_ACCENT_HOVER
          + "; }"
          + ".btn-prim:disabled { -fx-background-color: "
          + C_LINE
          + "; -fx-text-fill: "
          + C_MUTED
          + "; }"
          + ".chip { -fx-background-color: "
          + C_FIELD
          + "; -fx-text-fill: "
          + C_TXT
          + "; -fx-background-radius: 16; -fx-border-color: "
          + C_LINE
          + "; -fx-border-radius: 16; -fx-padding: 5 14 5 14; -fx-cursor: hand; -fx-font-size:"
          + " 12px; }.chip-sel { -fx-background-color: "
          + C_ACCENT
          + "; -fx-text-fill: #111111; -fx-font-weight: bold; -fx-background-radius: 16;"
          + " -fx-border-color: "
          + C_ACCENT
          + "; -fx-border-radius: 16; -fx-padding: 5 14 5 14; -fx-cursor: hand; -fx-font-size:"
          + " 12px; }.log { -fx-control-inner-background: "
          + C_FIELD
          + "; -fx-background-color: "
          + C_FIELD
          + "; -fx-text-fill: "
          + C_ACCENT
          + ";"
          + " -fx-font-family: 'Consolas'; -fx-font-size: 12px; -fx-border-color: "
          + C_LINE
          + "; -fx-border-radius: 6; -fx-background-radius: 6; }"
          + ".log .content { -fx-background-color: "
          + C_FIELD
          + "; }"
          + ".check { -fx-text-fill: "
          + C_MUTED
          + "; -fx-font-size: 12px; }"
          + ".check .box { -fx-background-color: "
          + C_FIELD
          + "; -fx-border-color: "
          + C_LINE
          + "; -fx-border-radius: 4; -fx-background-radius: 4; }"
          + ".check:selected .box { -fx-background-color: "
          + C_ACCENT
          + "; -fx-border-color: "
          + C_ACCENT
          + "; }"
          + ".check:selected .mark { -fx-background-color: #111111; }"
          + ".status { -fx-text-fill: "
          + C_MUTED
          + "; -fx-font-size: 12px; }"
          + ".progress-bar { -fx-accent: "
          + C_ACCENT
          + "; -fx-background-color: "
          + C_LINE
          + "; -fx-background-radius: 4; -fx-pref-height: 6; }"
          + ".progress-bar .track { -fx-background-color: "
          + C_LINE
          + "; -fx-background-radius: 4; }"
          + ".progress-bar .bar { -fx-background-color: "
          + C_ACCENT
          + "; -fx-background-radius: 4; -fx-background-insets: 0; }"
          + ".dialog-pane { -fx-background-color: "
          + C_CARD
          + "; -fx-border-color: "
          + C_LINE
          + "; -fx-border-radius: 8; -fx-background-radius: 8; }"
          + ".dialog-pane .header-panel { -fx-background-color: "
          + C_CARD
          + "; }"
          + ".dialog-pane .header-panel .label { -fx-text-fill: "
          + C_TXT
          + "; -fx-font-weight: bold; -fx-font-size: 13px; }"
          + ".dialog-pane .content.label { -fx-text-fill: "
          + C_TXT
          + "; -fx-font-size: 12px; }"
          + ".dialog-pane .button { -fx-background-color: "
          + C_ACCENT
          + "; -fx-text-fill: #111111; -fx-background-radius: 6; -fx-font-weight: bold; -fx-cursor:"
          + " hand; }";

  public static void abrir() {
    try {
      Application.launch(App.class);
    } catch (Throwable t) {
      System.err.println("ERRO JavaFX: " + t);
    }
  }

  public static class App extends Application {
    @Override
    public void start(Stage stage) {
      new Tela(stage).montar();
    }
  }

  static class Tela {
    final Stage stage;
    TextField raiz, mes, de, ate, cliente, saida;
    TextArea log;
    Label status;
    Button btnGerar, btnCancel;
    ToggleButton btnMes, btnPeriodo;
    ProgressBar prog;
    CheckBox abrirAuto, usarCache;
    VBox cardMes, cardPeriodo;
    final ConcurrentLinkedQueue<String> filaLog = new ConcurrentLinkedQueue<>();
    volatile boolean rodando = false;
    final AtomicReference<Thread> threadGerador = new AtomicReference<>();
    int totalArquivos = 0;

    Tela(Stage stage) {
      this.stage = stage;
    }

    void montar() {
      stage.setTitle("ApropriaHH | Apropriação de horas - JavaFX");
      try {
        File ico = iconePng();
        stage.getIcons().add(new Image(ico.toURI().toString()));
      } catch (Exception ignored) {
      }

      VBox root = new VBox();
      root.getChildren().add(header());

      VBox corpo = new VBox(10);
      corpo.setPadding(new Insets(14, 18, 8, 18));
      VBox.setVgrow(corpo, Priority.ALWAYS);
      corpo.getChildren().add(formulario());

      VBox logWrap = new VBox(4);
      VBox.setVgrow(logWrap, Priority.ALWAYS);
      Label lt = new Label("Andamento");
      lt.getStyleClass().add("rotulo");
      log = new TextArea();
      log.setEditable(false);
      log.getStyleClass().add("log");
      log.setWrapText(false);
      log.setText(
          "Escolha a pasta e o período. O relatório lê os arquivos .xlsx pela data do nome, sem"
              + " fechar nenhuma planilha.\n");
      VBox.setVgrow(log, Priority.ALWAYS);
      logWrap.getChildren().addAll(lt, log);
      corpo.getChildren().add(logWrap);
      root.getChildren().add(corpo);

      VBox sul = new VBox(8);
      sul.setPadding(new Insets(0, 18, 12, 18));
      HBox acao = new HBox(10);
      acao.setAlignment(Pos.CENTER_LEFT);
      abrirAuto = new CheckBox("Abrir o relatório quando terminar");
      abrirAuto.setSelected(true);
      abrirAuto.getStyleClass().add("check");
      Region esp = new Region();
      HBox.setHgrow(esp, Priority.ALWAYS);
      btnGerar = new Button("Gerar relatório");
      btnGerar.getStyleClass().add("btn-prim");
      btnGerar.setOnAction(e -> gerar());
      btnCancel = new Button("Cancelar");
      btnCancel.getStyleClass().add("btn-sec");
      btnCancel.setDisable(true);
      btnCancel.setOnAction(e -> cancelar());
      acao.getChildren().addAll(abrirAuto, esp, btnCancel, btnGerar);

      HBox linhaStatus = new HBox(10);
      linhaStatus.setAlignment(Pos.CENTER_LEFT);
      prog = new ProgressBar();
      prog.setPrefWidth(180);
      prog.setVisible(false);
      status = new Label("Pronto.");
      status.getStyleClass().add("status");
      linhaStatus.getChildren().addAll(prog, status);
      sul.getChildren().addAll(acao, linhaStatus);
      root.getChildren().add(sul);

      Scene scene = new Scene(root, 960, 700);
      scene
          .getStylesheets()
          .add(
              "data:text/css;base64,"
                  + java.util.Base64.getEncoder()
                      .encodeToString(CSS.getBytes(StandardCharsets.UTF_8)));
      stage.setScene(scene);
      stage.setMinWidth(860);
      stage.setMinHeight(620);
      stage.show();
      raiz.requestFocus();

      Timeline timer = new Timeline(new KeyFrame(Duration.millis(60), e -> drenarLog()));
      timer.setCycleCount(Timeline.INDEFINITE);
      timer.play();
    }

    Region header() {
      HBox h = new HBox();
      h.setPadding(new Insets(16, 20, 16, 20));
      h.setAlignment(Pos.CENTER_LEFT);
      h.setBackground(
          new Background(
              new BackgroundFill(
                  new LinearGradient(
                      0,
                      0,
                      1,
                      1,
                      true,
                      CycleMethod.NO_CYCLE,
                      new Stop(0, Color.web(C_CARD)),
                      new Stop(1, Color.web(C_BG))),
                  CornerRadii.EMPTY,
                  Insets.EMPTY)));
      BorderPane wrap = new BorderPane(h);
      wrap.setStyle(
          "-fx-border-color: transparent transparent "
              + C_ACCENT
              + " transparent; -fx-border-width: 0 0 2 0;");

      VBox texto = new VBox(3);
      Label t = new Label("ApropriaHH | Apropriação de horas");
      t.getStyleClass().add("titulo");
      Label s =
          new Label(
              "Consolida os arquivos da pasta e subpastas  ·  Dashboard, resumos, abas por OT,"
                  + " gráficos e Power BI");
      s.getStyleClass().add("subtitulo");
      texto.getChildren().addAll(t, s);

      h.getChildren().add(texto);
      return wrap;
    }

    Region formulario() {
      GridPane g = new GridPane();
      g.getStyleClass().add("card");
      g.setHgap(10);
      g.setVgap(10);
      ColumnConstraints c0 = new ColumnConstraints();
      c0.setMinWidth(150);
      c0.setPrefWidth(160);
      ColumnConstraints c1 = new ColumnConstraints();
      c1.setHgrow(Priority.ALWAYS);
      ColumnConstraints c2 = new ColumnConstraints();
      c2.setMinWidth(110);
      g.getColumnConstraints().addAll(c0, c1, c2);

      int r = 0;
      raiz = campo(RAIZ_PADRAO);
      Button bPasta = new Button("Escolher pasta…");
      bPasta.setMaxWidth(Double.MAX_VALUE);
      bPasta.getStyleClass().add("btn-sec");
      bPasta.setOnAction(e -> escolherPasta());
      linha(g, r++, "Pasta dos arquivos", raiz, bPasta);

      ToggleGroup tg = new ToggleGroup();
      btnMes = new ToggleButton("Mês");
      btnPeriodo = new ToggleButton("Período (De/Até)");
      btnMes.setToggleGroup(tg);
      btnPeriodo.setToggleGroup(tg);
      btnMes.setSelected(true);
      HBox chips = new HBox(8);
      chips.setAlignment(Pos.CENTER_LEFT);
      chips.getChildren().addAll(btnMes, btnPeriodo);
      pintarChips();
      tg.selectedToggleProperty()
          .addListener(
              (o, a, b) -> {
                if (b == null) {
                  tg.selectToggle(a);
                  return;
                }
                boolean m = b == btnMes;
                cardMes.setVisible(m);
                cardMes.setManaged(m);
                cardPeriodo.setVisible(!m);
                cardPeriodo.setManaged(!m);
                pintarChips();
              });
      g.add(chips, 1, r++, 2, 1);

      LocalDate hoje = Gui.periodoInicial();
      mes = campo(String.format("%04d-%02d", hoje.getYear(), hoje.getMonthValue()));
      mes.setPrefWidth(120);
      mes.setMaxWidth(120);
      Label dicaMes = new Label("formato AAAA-MM");
      dicaMes.getStyleClass().add("rotulo");
      cardMes = new VBox();
      HBox hm = new HBox(8, mes, dicaMes);
      hm.setAlignment(Pos.CENTER_LEFT);
      cardMes.getChildren().add(hm);

      de = campo("");
      de.setPrefWidth(110);
      de.setMaxWidth(110);
      ate = campo("");
      ate.setPrefWidth(110);
      ate.setMaxWidth(110);
      Label dicaPer = new Label("DD-MM-AAAA");
      dicaPer.getStyleClass().add("rotulo");
      cardPeriodo = new VBox();
      HBox hp = new HBox(8, rotulo("De"), de, rotulo("Até"), ate, dicaPer);
      hp.setAlignment(Pos.CENTER_LEFT);
      cardPeriodo.getChildren().addAll(hp);
      cardPeriodo.setVisible(false);
      cardPeriodo.setManaged(false);

      StackPane stackPeriodo = new StackPane(cardMes, cardPeriodo);
      stackPeriodo.setAlignment(Pos.CENTER_LEFT);
      linha(g, r++, "Período", stackPeriodo, null);

      cliente = campo("");
      linha(g, r++, "Cliente (opcional)", cliente, null);

      saida =
          campo(
              "relatorio_"
                  + hoje.getYear()
                  + "_"
                  + String.format("%02d", hoje.getMonthValue())
                  + ".xlsx");
      Button bArq = new Button("Salvar como…");
      bArq.setMaxWidth(Double.MAX_VALUE);
      bArq.getStyleClass().add("btn-sec");
      bArq.setOnAction(e -> escolherArquivo());
      linha(g, r++, "Relatório de saída", saida, bArq);

      usarCache = new CheckBox("Usar cache para arquivos sem alterações");
      usarCache.setSelected(true);
      usarCache.getStyleClass().add("check");
      Button bLimpar = new Button("Limpar cache");
      bLimpar.getStyleClass().add("btn-sec");
      bLimpar.setOnAction(e -> limparCache());
      HBox cacheBox = new HBox(10, usarCache, bLimpar);
      cacheBox.setAlignment(Pos.CENTER_LEFT);
      g.add(cacheBox, 1, r++, 2, 1);
      return g;
    }

    static Label rotulo(String s) {
      Label l = new Label(s);
      l.getStyleClass().add("rotulo");
      return l;
    }

    static TextField campo(String val) {
      TextField t = new TextField(val);
      t.getStyleClass().add("campo");
      t.setPrefWidth(320);
      return t;
    }

    static void linha(GridPane g, int r, String label, Region comp, Region extra) {
      Label l = new Label(label);
      l.getStyleClass().add("rotulo");
      g.add(l, 0, r);
      g.add(comp, 1, r);
      if (extra != null) g.add(extra, 2, r);
    }

    void pintarChips() {
      btnMes.getStyleClass().removeAll("chip", "chip-sel");
      btnPeriodo.getStyleClass().removeAll("chip", "chip-sel");
      btnMes.getStyleClass().add(btnMes.isSelected() ? "chip-sel" : "chip");
      btnPeriodo.getStyleClass().add(btnPeriodo.isSelected() ? "chip-sel" : "chip");
    }

    void cancelar() {
      Thread t = threadGerador.get();
      if (t != null) t.interrupt();
      status.setText("Cancelando...");
      status.setTextFill(Color.web(C_RED));
    }

    void setCamposDesabilitados(boolean v) {
      raiz.setDisable(v);
      mes.setDisable(v);
      de.setDisable(v);
      ate.setDisable(v);
      cliente.setDisable(v);
      saida.setDisable(v);
      btnMes.setDisable(v);
      btnPeriodo.setDisable(v);
    }

    void gerar() {
      if (rodando) return;
      String pasta = raiz.getText().trim();
      if (pasta.isEmpty() || !new File(pasta).isDirectory()) {
        alerta("Pasta inválida", "Escolha uma pasta existente com os arquivos de apropriação.");
        return;
      }
      List<String> args = new ArrayList<>();
      args.add("--raiz");
      args.add(pasta);
      if (btnMes.isSelected()) {
        if (!mes.getText().trim().isEmpty()) {
          args.add("--mes");
          args.add(mes.getText().trim());
        }
      } else {
        if (de.getText().trim().isEmpty() || ate.getText().trim().isEmpty()) {
          alerta("Período incompleto", "Preencha as duas datas (De e Até) no formato DD-MM-AAAA.");
          return;
        }
        args.add("--de");
        args.add(de.getText().trim());
        args.add("--ate");
        args.add(ate.getText().trim());
      }
      if (!cliente.getText().trim().isEmpty()) {
        args.add("--cliente");
        args.add(cliente.getText().trim());
      }
      if (!saida.getText().trim().isEmpty()) {
        args.add("--saida");
        args.add(saida.getText().trim());
      }
      if (!usarCache.isSelected()) args.add("--sem-cache");

      rodando = true;
      btnGerar.setDisable(true);
      btnCancel.setDisable(false);
      setCamposDesabilitados(true);
      filaLog.clear();
      log.clear();
      totalArquivos = 0;
      prog.setVisible(true);
      prog.setProgress(0);
      status.setText("Lendo os arquivos...");
      status.setTextFill(Color.web(C_ACCENT));

      final String[] argsF = args.toArray(new String[0]);
      Thread t =
          new Thread(
              () -> {
                PrintStream oldOut = System.out, oldErr = System.err;
                ByteArrayOutputStream buf = new ByteArrayOutputStream();
                PrintStream cap =
                    new PrintStream(new LineStream(buf), true, StandardCharsets.UTF_8);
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
                Platform.runLater(() -> finalizar(erroF));
              },
              "gerador-javafx");
      t.setDaemon(true);
      threadGerador.set(t);
      t.start();
    }

    class LineStream extends OutputStream {
      final ByteArrayOutputStream buf;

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

    static final Pattern RE_PROG = Pattern.compile("\\[\\d+/\\d+\\]");

    void drenarLog() {
      if (filaLog.isEmpty()) return;
      StringBuilder sb = new StringBuilder();
      String s;
      int n = 0;
      while ((s = filaLog.poll()) != null && n++ < 60) {
        sb.append(s).append('\n');
        Matcher m = RE_PROG.matcher(s);
        if (m.find()) {
          try {
            int i = Integer.parseInt(m.group(1));
            int tot = Integer.parseInt(m.group(2));
            totalArquivos = tot;
            double p = tot > 0 ? (double) i / (double) tot : 0;
            prog.setProgress(p);
            status.setText("Lendo " + i + "/" + tot + "...");
            status.setTextFill(Color.web(C_ACCENT));
          } catch (Exception ignored) {
          }
        }
      }
      if (sb.length() > 0) {
        if (log.getLength() > 400_000) log.clear();
        log.appendText(sb.toString());
        log.positionCaret(log.getLength());
      }
    }

    void finalizar(String erro) {
      rodando = false;
      btnGerar.setDisable(false);
      btnCancel.setDisable(true);
      setCamposDesabilitados(false);
      threadGerador.set(null);
      prog.setVisible(false);
      drenarLog();
      String logTxt = log.getText();
      String gerado = null;
      for (String ln : logTxt.split("\\R")) {
        String t = ln.trim();
        if (t.startsWith("gerado:")) gerado = t.substring(t.indexOf(':') + 1).trim();
      }
      if (erro != null || gerado == null) {
        status.setText("Falha ao gerar o relatório.");
        status.setTextFill(Color.web(C_RED));
        String det = erro != null ? erro : "Veja o andamento acima.";
        alerta("Não foi possível gerar", det);
        return;
      }
      File arq = new File(gerado);
      if (!arq.isAbsolute()) arq = new File(System.getProperty("user.dir"), gerado);
      status.setText("Pronto: " + arq.getAbsolutePath());
      status.setTextFill(Color.web(C_ACCENT));
      log.appendText("\nRelatório gerado: " + arq.getAbsolutePath() + "\n");
      if (abrirAuto.isSelected()) abrir(arq);
    }

    void alerta(String titulo, String msg) {
      Alert a = new Alert(Alert.AlertType.INFORMATION);
      a.initOwner(stage);
      a.setTitle(titulo);
      a.setHeaderText(titulo);
      a.setContentText(msg);
      a.showAndWait();
    }

    void abrir(File arq) {
      try {
        if (java.awt.Desktop.isDesktopSupported()
            && java.awt.Desktop.getDesktop().isSupported(java.awt.Desktop.Action.OPEN))
          java.awt.Desktop.getDesktop().open(arq);
        else new ProcessBuilder("cmd", "/c", "start", "", arq.getAbsolutePath()).start();
      } catch (Exception ex) {
        status.setText("Abra manualmente: " + arq.getAbsolutePath());
      }
    }

    static boolean pastaResponde(String caminho) {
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

    static File pastaSegura(String caminho) {
      if (pastaResponde(caminho)) return new File(caminho.trim());
      File docs = new File(System.getProperty("user.home"), "Documents");
      return docs.isDirectory() ? docs : new File(System.getProperty("user.home"));
    }

    void limparCache() {
      String pasta = raiz.getText().trim();
      if (pasta.isEmpty() || !new File(pasta).isDirectory()) {
        alerta("Pasta inválida", "Escolha uma pasta existente.");
        return;
      }
      Thread t =
          new Thread(
              () -> {
                try {
                  Relatorio.main(new String[] {"--raiz", pasta, "--limpar-cache"});
                } catch (Throwable ex) {
                  Platform.runLater(() -> alerta("Erro", String.valueOf(ex)));
                }
              });
      t.setDaemon(true);
      t.start();
    }

    void escolherPasta() {
      try {
        DirectoryChooser dc = new DirectoryChooser();
        dc.setTitle("Selecione a pasta das apropriações");
        dc.setInitialDirectory(pastaSegura(raiz.getText()));
        File f = dc.showDialog(stage);
        if (f != null) raiz.setText(f.getAbsolutePath());
      } catch (Exception ex) {
        alerta("Não foi possível abrir o seletor", String.valueOf(ex));
      }
    }

    void escolherArquivo() {
      try {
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
        FileChooser fc = new FileChooser();
        fc.setTitle("Salvar relatório como");
        fc.setInitialDirectory(inicial);
        fc.setInitialFileName(nome);
        fc.getExtensionFilters().add(new FileChooser.ExtensionFilter("Excel (*.xlsx)", "*.xlsx"));
        File f = fc.showSaveDialog(stage);
        if (f != null) {
          String path = f.getAbsolutePath();
          if (!path.toLowerCase().endsWith(".xlsx")) path += ".xlsx";
          saida.setText(path);
        }
      } catch (Exception ex) {
        alerta("Não foi possível abrir o seletor", String.valueOf(ex));
      }
    }

    static File iconePng() throws IOException {
      File tmp = Files.createTempFile("relatorio_java_", ".png").toFile();
      tmp.deleteOnExit();
      ImageIO.write((java.awt.image.BufferedImage) Gui.icone(64), "png", tmp);
      return tmp;
    }
  }
}
