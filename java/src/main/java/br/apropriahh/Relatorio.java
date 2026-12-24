package br.apropriahh;

import static br.apropriahh.LeitorExcel.*;

import java.io.*;
import java.nio.file.*;
import java.text.NumberFormat;
import java.time.LocalDate;
import java.time.format.DateTimeFormatter;
import java.util.*;
import java.util.concurrent.*;
import java.util.regex.*;
import java.util.zip.*;
import javax.xml.stream.*;
import org.apache.poi.ss.usermodel.*;
import org.apache.poi.ss.util.AreaReference;
import org.apache.poi.ss.util.CellRangeAddress;
import org.apache.poi.xddf.usermodel.*;
import org.apache.poi.xddf.usermodel.chart.*;
import org.apache.poi.xssf.usermodel.*;

public class Relatorio {
  // Cores compartilhadas pelo painel e pelas tabelas.
  static final String ALT = "F2F7FC";
  static final String NAVY = "1F3864",
      BLUE = "2E75B6",
      LBLUE = "DDEBF7",
      TEAL = "31859C",
      GREEN = "548235",
      ORANGE = "C55A11",
      GRAY = "595959",
      LGRAY = "F2F2F2",
      BORDER = "BFBFBF",
      WHITE = "FFFFFF";

  static class Item {
    String caminho, rel, pasta, arquivo, cliNome;
    LocalDate dataNome;
    long mtime;
  }

  static class Linha implements Serializable {
    private static final long serialVersionUID = 1L;
    String setor, arquivo, pasta, nome, matr, ot, cdo, desc, status;
    LocalDate data;
    double hhn, hhe;
  }

  static class CachedArquivo implements Serializable {
    private static final long serialVersionUID = 1L;
    long mtime;
    LocalDate data;
    String setor;
    LocalDate g1Data;
    List<Linha> linhas;
  }

  static class Res {
    LocalDate data;
    String setor;
    LocalDate g1Data;
    List<Linha> linhas = new ArrayList<>();
  }

  // ---- main ----
  public static void main(String[] args) throws Exception {
    long t0 = System.currentTimeMillis();
    String raiz = Gui.RAIZ_PADRAO;
    String de = null, ate = null, cliente = null, saida = null;
    boolean usarCache = true;
    boolean limparCache = false;
    for (int i = 0; i < args.length; i++) {
      switch (args[i]) {
        case "--raiz":
          raiz = args[++i];
          break;
        case "--de":
          de = args[++i];
          break;
        case "--ate":
          ate = args[++i];
          break;
        case "--mes":
          {
            String[] p = args[++i].split("-");
            int y = Integer.parseInt(p[0]);
            int m = Integer.parseInt(p[1]);
            LocalDate first = LocalDate.of(y, m, 1);
            LocalDate last = first.plusMonths(1).minusDays(1);
            de = first.format(DateTimeFormatter.ofPattern("dd-MM-yyyy"));
            ate = last.format(DateTimeFormatter.ofPattern("dd-MM-yyyy"));
            break;
          }
        case "--cliente":
          cliente = args[++i];
          break;
        case "--saida":
          saida = args[++i];
          break;
        case "--sem-cache":
          usarCache = false;
          break;
        case "--limpar-cache":
          limparCache = true;
          break;
      }
    }
    DateTimeFormatter df = DateTimeFormatter.ofPattern("dd-MM-yyyy");
    LocalDate d0, d1;
    if (de != null && ate != null) {
      d0 = LocalDate.parse(de, df);
      d1 = LocalDate.parse(ate, df);
    } else {
      LocalDate hoje = Gui.periodoInicial();
      d0 = hoje.withDayOfMonth(1);
      d1 = d0.plusMonths(1).minusDays(1);
    }
    if (saida == null)
      saida =
          "relatorio_"
              + d0.format(DateTimeFormatter.ofPattern("dd-MM-yyyy"))
              + " a "
              + d1.format(DateTimeFormatter.ofPattern("dd-MM-yyyy"))
              + ".xlsx";
    if (!saida.toLowerCase(Locale.ROOT).endsWith(".xlsx")) saida += ".xlsx";

    // pasta de saida: falha agora (e nao depois de ler tudo); arquivo aberto -> salva com outro
    // nome
    File saidaFile = new File(saida);
    File pastaSaida = saidaFile.getAbsoluteFile().getParentFile();
    if (pastaSaida != null && !pastaSaida.isDirectory()) {
      System.out.println("A pasta de saida nao existe: " + pastaSaida);
      return;
    }
    if (bloqueado(saida)) {
      String saidaOrig = saida;
      String baseNome = saidaFile.getName();
      int dot = baseNome.lastIndexOf('.');
      String nameNoExt = (dot > 0) ? baseNome.substring(0, dot) : baseNome;
      String ext = (dot > 0) ? baseNome.substring(dot) : "";
      File parent = (pastaSaida != null) ? pastaSaida : new File(".");
      int k = 2;
      while (true) {
        File cand = new File(parent, nameNoExt + " (" + k + ")" + ext);
        if (!cand.exists() && !bloqueado(cand.getAbsolutePath())) break;
        k++;
      }
      saida = new File(parent, nameNoExt + " (" + k + ")" + ext).getAbsolutePath();
      System.out.println("aviso: " + saidaOrig + " esta aberto/bloqueado; salvando em " + saida);
    }

    String cacheName = ".apropriahh_cache_" + Integer.toHexString(raiz.hashCode()) + ".ser";
    File cacheFile = new File(System.getProperty("user.home"), cacheName);
    if (limparCache) {
      if (cacheFile.exists()) {
        cacheFile.delete();
        System.out.println("cache removido: " + cacheFile);
      } else System.out.println("sem cache para remover");
      return;
    }
    // carregar cache
    Map<String, CachedArquivo> cache = new HashMap<>();
    if (usarCache && cacheFile.exists()) {
      try (ObjectInputStream ois = new ObjectInputStream(new FileInputStream(cacheFile))) {
        Object o = ois.readObject();
        if (o instanceof Map) cache = (Map<String, CachedArquivo>) o;
        System.out.println("cache: " + cache.size() + " arquivos em cache");
      } catch (Exception e) {
        System.out.println("aviso: cache ilegivel, ignorando: " + e);
        cache = new HashMap<>();
      }
    }
    final boolean[] cacheDirty = {false};

    final String raizF = raiz;
    final LocalDate d0F = d0;
    final LocalDate d1F = d1;
    final Path raizPath = Paths.get(raizF);
    final List<Item> achados = Collections.synchronizedList(new ArrayList<>());
    final int NTHREADS = Math.max(4, Math.min(12, Runtime.getRuntime().availableProcessors() * 2));
    ExecutorService pool = Executors.newFixedThreadPool(NTHREADS);
    try {
      // varredura em paralelo pelas pastas de primeiro nivel (rede responde melhor assim)
      List<Callable<Void>> tarefas = new ArrayList<>();
      tarefas.add(
          () -> {
            varrerPasta(raizPath, raizPath, d0F, d1F, achados);
            return null;
          });
      try (DirectoryStream<Path> ds = Files.newDirectoryStream(raizPath)) {
        for (Path p : ds) {
          String nm = p.getFileName().toString();
          if (nm.startsWith(".") || nm.startsWith("~$")) continue;
          boolean dir = false;
          try {
            dir = Files.isDirectory(p);
          } catch (Exception e) {
            dir = false;
          }
          if (!dir) continue;
          tarefas.add(
              () -> {
                varrerPasta(p, raizPath, d0F, d1F, achados);
                return null;
              });
        }
      } catch (Exception e) {
        System.err.println("varredura: " + e.getMessage());
      }
      for (Future<Void> f : pool.invokeAll(tarefas)) {
        try {
          f.get();
        } catch (Exception e) {
        }
      }
    } finally {
      // pool reutilizado na leitura
    }
    List<Item> ordenados = new ArrayList<>(achados);
    ordenados.sort(
        (a, b) -> {
          int c = a.dataNome.compareTo(b.dataNome);
          if (c != 0) return c;
          c = a.cliNome.compareToIgnoreCase(b.cliNome);
          if (c != 0) return c;
          return Long.compare(b.mtime, a.mtime);
        });
    achados.clear();
    achados.addAll(ordenados);
    long tLeitura0 = System.currentTimeMillis();

    // leitura em paralelo (I/O de rede domina); resultados mantem a ordem da lista
    List<Object[]> resultados = new ArrayList<>(Collections.nCopies(achados.size(), null));
    int cacheHits = 0;
    List<Integer> toRead = new ArrayList<>();
    for (int i = 0; i < achados.size(); i++) {
      Item it = achados.get(i);
      CachedArquivo c = (usarCache) ? cache.get(it.caminho) : null;
      if (c != null && c.mtime == it.mtime) {
        Res res = new Res();
        res.data = c.data;
        res.setor = c.setor;
        res.g1Data = c.g1Data;
        res.linhas = (c.linhas == null) ? new ArrayList<>() : new ArrayList<>(c.linhas);
        System.out.println("  [" + (i + 1) + "/" + achados.size() + "] " + it.rel + " (cache)");
        resultados.set(i, new Object[] {it, res, null});
        cacheHits++;
      } else {
        toRead.add(i);
      }
    }
    for (int i : toRead) {
      Item it = achados.get(i);
      System.out.println("  [" + (i + 1) + "/" + achados.size() + "] " + it.rel);
    }
    List<Future<Object[]>> futs = new ArrayList<>();
    final boolean usarCacheF = usarCache;
    final Map<String, CachedArquivo> cacheF = cache;
    for (int i : toRead) {
      final int ii = i;
      final Item itf = achados.get(i);
      futs.add(
          pool.submit(
              () -> {
                try {
                  Res r = lerXml(itf);
                  if (usarCacheF) {
                    CachedArquivo ca = new CachedArquivo();
                    ca.mtime = itf.mtime;
                    ca.data = r.data;
                    ca.setor = r.setor;
                    ca.g1Data = r.g1Data;
                    ca.linhas = new ArrayList<>(r.linhas);
                    cacheF.put(itf.caminho, ca);
                    cacheDirty[0] = true;
                  }
                  return new Object[] {ii, itf, r, null};
                } catch (Exception e) {
                  return new Object[] {ii, itf, null, e};
                }
              }));
    }
    for (Future<Object[]> f : futs) {
      try {
        Object[] o = f.get();
        int ii = (Integer) o[0];
        resultados.set(ii, new Object[] {o[1], o[2], o[3]});
      } catch (Exception e) {
        resultados.add(new Object[] {null, null, e});
      }
    }
    System.out.println("cache: " + cacheHits + " reutilizados, " + toRead.size() + " lidos");
    pool.shutdown();
    long tLeitura1 = System.currentTimeMillis();

    Map<String, Object[]> vistos = new LinkedHashMap<>();
    List<Object[]> ignorados = new ArrayList<>();
    List<Map<String, Object>> info = new ArrayList<>();
    List<Linha> rows = new ArrayList<>();

    for (Object[] tup : resultados) {
      Item it = (Item) tup[0];
      Exception err = (Exception) tup[2];
      if (err != null) {
        Map<String, Object> m = new HashMap<>();
        m.put("it", it);
        m.put("linhas", 0);
        m.put("hhn", 0.0);
        m.put("hhe", 0.0);
        m.put("setor", "");
        m.put("data", it.dataNome);
        m.put("obs", "ERRO: " + err.getMessage());
        m.put("erro", true);
        info.add(m);
        continue;
      }
      Res res = (Res) tup[1];
      String setor = (res.setor == null ? "" : res.setor).trim();
      if (setor.isEmpty()) setor = (it.cliNome == null ? "" : it.cliNome).trim();
      if (cliente != null && !cliente.isEmpty()) {
        String up = semAcento(setor + " " + it.cliNome).toUpperCase(Locale.ROOT);
        if (!up.contains(semAcento(cliente).toUpperCase(Locale.ROOT))) {
          Map<String, Object> m = new HashMap<>();
          m.put("it", it);
          m.put("linhas", res.linhas.size());
          m.put("hhn", res.linhas.stream().mapToDouble(l -> l.hhn).sum());
          m.put("hhe", res.linhas.stream().mapToDouble(l -> l.hhe).sum());
          m.put("setor", setor);
          m.put("data", res.data);
          m.put("obs", "Ignorado: cliente fora do filtro");
          m.put("erro", true);
          info.add(m);
          continue;
        }
      }
      // Duas revisões do mesmo setor e dia competem entre si. As linhas da mesma pessoa são
      // preservadas.
      String chave = semAcento(setor).toUpperCase(Locale.ROOT) + "|" + it.dataNome;
      if (vistos.containsKey(chave)) {
        Object[] prev = vistos.get(chave);
        Item prevIt = (Item) prev[0];
        if (it.mtime > prevIt.mtime
            || (it.mtime == prevIt.mtime && it.rel.compareTo(prevIt.rel) < 0)) {
          vistos.put(chave, new Object[] {it, res});
          ignorados.add(new Object[] {prevIt, it});
        } else {
          ignorados.add(new Object[] {it, prevIt});
        }
      } else {
        vistos.put(chave, new Object[] {it, res});
      }
    }

    for (Map.Entry<String, Object[]> kv : vistos.entrySet()) {
      Item it = (Item) kv.getValue()[0];
      Res res = (Res) kv.getValue()[1];
      rows.addAll(res.linhas);
      String setor = (res.setor == null ? "" : res.setor).trim();
      if (setor.isEmpty()) setor = (it.cliNome == null ? "" : it.cliNome).trim();
      List<String> obs = new ArrayList<>();
      if (res.g1Data != null && !res.g1Data.equals(it.dataNome))
        obs.add(
            "data no arquivo (G1="
                + res.g1Data.format(DateTimeFormatter.ofPattern("dd-MM-yyyy"))
                + ") != nome; vale o nome");
      Map<String, Object> m = new HashMap<>();
      m.put("it", it);
      m.put("linhas", res.linhas.size());
      m.put("hhn", res.linhas.stream().mapToDouble(l -> l.hhn).sum());
      m.put("hhe", res.linhas.stream().mapToDouble(l -> l.hhe).sum());
      m.put("setor", setor);
      m.put("data", res.data);
      m.put("obs", obs.isEmpty() ? "OK" : String.join("; ", obs));
      m.put("erro", false);
      info.add(m);
    }
    info.sort(
        (a, b) -> {
          int c = ((LocalDate) a.get("data")).compareTo((LocalDate) b.get("data"));
          if (c != 0) return c;
          return String.valueOf(a.get("setor")).compareTo(String.valueOf(b.get("setor")));
        });
    for (Object[] ig : ignorados) {
      Item it = (Item) ig[0];
      Item fica = (Item) ig[1];
      Map<String, Object> m = new HashMap<>();
      m.put("it", it);
      m.put("linhas", 0);
      m.put("hhn", 0.0);
      m.put("hhe", 0.0);
      m.put("setor", "");
      m.put("data", it.dataNome);
      m.put("obs", "Duplicado ignorado (ficou " + fica.rel + ")");
      m.put("erro", true);
      info.add(m);
    }

    if (rows.isEmpty()) {
      if (cliente != null && !cliente.isEmpty()) {
        Set<String> disp = new TreeSet<>();
        for (Object[] tup : resultados) {
          if (tup[2] != null) continue;
          Res res = (Res) tup[1];
          Item it = (Item) tup[0];
          if (res.linhas.size() > 0) disp.add((res.setor == null ? it.cliNome : res.setor).trim());
        }
        System.out.println(
            "Nenhuma linha para o cliente '"
                + cliente
                + "'. Clientes com dados: "
                + String.join(", ", disp));
      } else {
        System.out.println("Nenhuma linha lida.");
      }
      return;
    }

    // agregados
    double totHhn = rows.stream().mapToDouble(l -> l.hhn).sum();
    double totHhe = rows.stream().mapToDouble(l -> l.hhe).sum();
    double totGeral = totHhn + totHhe;
    double totAprop =
        rows.stream()
            .filter(l -> l.status.equals("Apropriada"))
            .mapToDouble(l -> l.hhn + l.hhe)
            .sum();
    double totNao = totGeral - totAprop;
    int nAus = (int) rows.stream().filter(l -> l.status.equals("Ausência")).count();
    int nArquivos = (int) info.stream().filter(m -> !(Boolean) m.get("erro")).count();
    Set<String> setoresSet = new TreeSet<>();
    for (Linha l : rows) setoresSet.add(l.setor);
    int nClientes = setoresSet.size();
    LocalDate dmin = rows.stream().map(l -> l.data).min(LocalDate::compareTo).get();
    LocalDate dmax = rows.stream().map(l -> l.data).max(LocalDate::compareTo).get();

    // Por OT, acumule horas normais, extras e número de lançamentos.
    Map<String, double[]> byOt = new TreeMap<>();
    for (Linha l : rows) {
      double[] b = byOt.computeIfAbsent(l.ot, k -> new double[] {0, 0, 0});
      b[0] += l.hhn;
      b[1] += l.hhe;
      b[2] += 1;
    }
    List<String> ots = new ArrayList<>(byOt.keySet());
    ots.sort(
        (a, b) -> {
          boolean ad = a.chars().allMatch(Character::isDigit);
          boolean bd = b.chars().allMatch(Character::isDigit);
          if (ad && bd) return new java.math.BigInteger(a).compareTo(new java.math.BigInteger(b));
          if (ad) return -1;
          if (bd) return 1;
          return a.compareTo(b);
        });
    List<String> otsDesc = new ArrayList<>(ots);
    otsDesc.sort(
        (a, b) -> Double.compare(byOt.get(b)[0] + byOt.get(b)[1], byOt.get(a)[0] + byOt.get(a)[1]));

    // A data do nome define o dia, mesmo se G1 divergir.
    Map<LocalDate, double[]> byDia = new TreeMap<>();
    for (Linha l : rows) {
      double[] b = byDia.computeIfAbsent(l.data, k -> new double[] {0, 0, 0});
      b[0] += l.hhn;
      b[1] += l.hhe;
      b[2] += 1;
    }
    List<LocalDate> dias = new ArrayList<>(byDia.keySet());

    // O mesmo serviço pode aparecer em várias OTs.
    Map<String, Object[]> byCdo = new LinkedHashMap<>();
    for (Linha l : rows) {
      Object[] b =
          byCdo.computeIfAbsent(
              l.cdo,
              k -> new Object[] {0.0, 0.0, "", new TreeSet<String>(), new TreeSet<String>()});
      double[] bb = new double[] {(Double) b[0] + l.hhn, (Double) b[1] + l.hhe};
      b[0] = bb[0];
      b[1] = bb[1];
      b[2] = l.desc;
      ((Set<String>) b[3]).add(l.ot);
      ((Set<String>) b[4]).add(l.setor);
    }
    List<String> cdos = new ArrayList<>(byCdo.keySet());
    cdos.sort(
        (a, b) ->
            Double.compare(
                (Double) byCdo.get(b)[0] + (Double) byCdo.get(b)[1],
                (Double) byCdo.get(a)[0] + (Double) byCdo.get(a)[1]));

    // O resumo por cliente também guarda as horas apropriadas.
    Map<String, double[]> byCli = new TreeMap<>();
    for (Linha l : rows) {
      double[] b = byCli.computeIfAbsent(l.setor, k -> new double[] {0, 0, 0, 0});
      double hh = l.hhn + l.hhe;
      b[0] += l.hhn;
      b[1] += l.hhe;
      b[2] += 1;
      if (l.status.equals("Apropriada")) b[3] += hh;
    }
    List<String> clis = new ArrayList<>(byCli.keySet());
    clis.sort(
        (a, b) ->
            Double.compare(byCli.get(b)[0] + byCli.get(b)[1], byCli.get(a)[0] + byCli.get(a)[1]));

    // ---- workbook ----
    XSSFWorkbook wb = new XSSFWorkbook();
    wb.setForceFormulaRecalculation(true);

    // styles
    Font baseFont = wb.createFont();
    baseFont.setFontName("Calibri");
    baseFont.setFontHeightInPoints((short) 10);
    CellStyle fTitle = style(wb, true, 18, WHITE, NAVY, "left", null, true);
    CellStyle fSub = style(wb, false, 10, GRAY, LBLUE, "left", null, true);
    CellStyle fHdr = style(wb, true, 10, WHITE, NAVY, "center", BORDER, true);
    CellStyle fHdrLeft = style(wb, true, 10, WHITE, NAVY, "left", BORDER, true);
    try {
      for (CellStyle hs : new CellStyle[] {fHdr, fHdrLeft}) {
        XSSFCellStyle x = (XSSFCellStyle) hs;
        x.setTopBorderColor(color("FFFFFF"));
        x.setBottomBorderColor(color("FFFFFF"));
        x.setLeftBorderColor(color("FFFFFF"));
        x.setRightBorderColor(color("FFFFFF"));
      }
    } catch (Exception e) {
    }
    CellStyle fTxt = style(wb, false, 10, null, null, "left", BORDER, false);
    CellStyle fCtr = style(wb, false, 10, null, null, "center", BORDER, false);
    CellStyle fNum = numStyle(wb, false, null, BORDER);
    CellStyle fNumB = numStyle(wb, true, LBLUE, BORDER);
    CellStyle fPct = pctStyle(wb, false, null, BORDER);
    CellStyle fInt = intStyle(wb, false, null, BORDER);
    CellStyle fDate = dateStyle(wb, null, BORDER);
    CellStyle fTotLbl = style(wb, true, 10, WHITE, NAVY, "left", BORDER, false);
    CellStyle fTotNum = numStyleFg(wb, true, WHITE, NAVY, BORDER);
    CellStyle fTotPct = pctStyleFg(wb, true, WHITE, NAVY, BORDER);
    CellStyle fTotInt = intStyleFg(wb, true, WHITE, NAVY, BORDER);
    CellStyle fNote = style(wb, false, 9, GRAY, null, "left", null, true);
    CellStyle fOk = style(wb, false, 10, "006100", "C6EFCE", "center", BORDER, false);
    CellStyle fBad = style(wb, false, 10, "9C0006", "FFC7CE", "center", BORDER, false);
    CellStyle fWait = style(wb, false, 10, "7F6000", "FFEB9C", "center", BORDER, false);
    CellStyle fTxtA = style(wb, false, 10, null, ALT, "left", BORDER, false);
    CellStyle fCtrA = style(wb, false, 10, null, ALT, "center", BORDER, false);
    CellStyle fNumA = numStyle(wb, false, ALT, BORDER);
    CellStyle fPctA = pctStyle(wb, false, ALT, BORDER);
    CellStyle fIntA = intStyle(wb, false, ALT, BORDER);
    CellStyle fDateA = dateStyle(wb, ALT, BORDER);

    // =========================================================
    // 1) DADOS BRUTOS
    // =========================================================
    XSSFSheet wsDb = wb.createSheet("Dados Brutos");
    wsDb.setTabColor(color(GRAY));
    wsDb.setDisplayGridlines(false);
    wsDb.setZoom(90);
    String[] colBr = {
      "Cliente",
      "Data",
      "Arquivo",
      "Funcionário",
      "Matrícula",
      "OT",
      "CDO",
      "Descrição",
      "HH Normal",
      "HH Extras",
      "Total HH",
      "Status"
    };
    int[] largBr = {16, 11, 40, 30, 11, 8, 13, 60, 11, 11, 11, 16};
    for (int i = 0; i < largBr.length; i++) wsDb.setColumnWidth(i, largBr[i] * 256);
    Row hrow = ensureRow(wsDb, 0);
    for (int c = 0; c < colBr.length; c++) {
      Cell cell = hrow.createCell(c);
      cell.setCellValue(colBr[c]);
      cell.setCellStyle(fHdr);
    }
    int r = 1;
    for (Linha l : rows) {
      Row row = wsDb.createRow(r++);
      setStr(row, 0, l.setor, fTxt);
      setDate(row, 1, l.data, fDate);
      setStr(row, 2, l.arquivo, fTxt);
      setStr(row, 3, l.nome, fTxt);
      setStr(row, 4, l.matr, fCtr);
      setStr(row, 5, l.ot, fCtr);
      setStr(row, 6, l.cdo, fCtr);
      setStr(row, 7, l.desc, fTxt);
      setNum(row, 8, l.hhn, fNum);
      setNum(row, 9, l.hhe, fNum);
      // Mantenha a soma editável no Excel.
      Cell tcell = row.createCell(10);
      tcell.setCellFormula("I" + (row.getRowNum() + 1) + "+J" + (row.getRowNum() + 1));
      tcell.setCellStyle(fNum);
      setCached(tcell, l.hhn + l.hhe);
      setStr(row, 11, l.status, fCtr);
    }
    int lastDb = rows.size();
    String rngHHN = "'Dados Brutos'!$I$2:$I$" + (lastDb + 1);
    String rngHHE = "'Dados Brutos'!$J$2:$J$" + (lastDb + 1);
    String rngTot = "'Dados Brutos'!$K$2:$K$" + (lastDb + 1);
    String rngOT = "'Dados Brutos'!$F$2:$F$" + (lastDb + 1);
    String rngData = "'Dados Brutos'!$B$2:$B$" + (lastDb + 1);
    String rngCDO = "'Dados Brutos'!$G$2:$G$" + (lastDb + 1);
    String rngCli = "'Dados Brutos'!$A$2:$A$" + (lastDb + 1);
    String rngStatus = "'Dados Brutos'!$L$2:$L$" + (lastDb + 1);
    // autofilter
    // Tabela Excel (tblDados) como no Python (banded rows + autofilter)
    try {
      AreaReference ar =
          new AreaReference(
              new org.apache.poi.ss.util.CellReference(0, 0),
              new org.apache.poi.ss.util.CellReference(lastDb, 11),
              org.apache.poi.ss.SpreadsheetVersion.EXCEL2007);
      XSSFTable tbl = wsDb.createTable(ar);
      tbl.setName("tblDados");
      tbl.setDisplayName("tblDados");
      tbl.setStyleName("TableStyleMedium2");
      // calculated column formula (Total HH) como no Python
      try {
        org.openxmlformats.schemas.spreadsheetml.x2006.main.CTTableColumn ctCol =
            tbl.getCTTable().getTableColumns().getTableColumnArray(10);
        org.openxmlformats.schemas.spreadsheetml.x2006.main.CTTableFormula ctf =
            ctCol.addNewCalculatedColumnFormula();
        ctf.setStringValue("[[#This Row],[HH Normal]]+[[#This Row],[HH Extras]]");
      } catch (Exception e) {
        System.err.println("calcColFormula: " + e);
      }
    } catch (Exception e) {
      System.err.println("tblDados: " + e);
    }
    wsDb.createFreezePane(0, 1);
    // Destaque o status na coluna L.
    try {
      org.apache.poi.ss.usermodel.SheetConditionalFormatting scf =
          wsDb.getSheetConditionalFormatting();
      org.apache.poi.ss.util.CellRangeAddress[] rng =
          new org.apache.poi.ss.util.CellRangeAddress[] {
            new org.apache.poi.ss.util.CellRangeAddress(1, lastDb, 11, 11)
          };
      // Apropriada -> verde
      org.apache.poi.ss.usermodel.ConditionalFormattingRule rOk =
          scf.createConditionalFormattingRule(
              org.apache.poi.ss.usermodel.ComparisonOperator.EQUAL, "\"Apropriada\"");
      org.apache.poi.xssf.usermodel.XSSFPatternFormatting pfOk =
          (org.apache.poi.xssf.usermodel.XSSFPatternFormatting) rOk.createPatternFormatting();
      pfOk.setFillForegroundColor(new XSSFColor(java.awt.Color.decode("#C6EFCE"), null));
      pfOk.setFillPattern(FillPatternType.SOLID_FOREGROUND.getCode());
      org.apache.poi.xssf.usermodel.XSSFFontFormatting ffOk =
          (org.apache.poi.xssf.usermodel.XSSFFontFormatting) rOk.createFontFormatting();
      ffOk.setFontColor(new XSSFColor(java.awt.Color.decode("#006100"), null));
      scf.addConditionalFormatting(rng, rOk);
      // Ausência -> amarelo
      org.apache.poi.ss.usermodel.ConditionalFormattingRule rWait =
          scf.createConditionalFormattingRule(
              org.apache.poi.ss.usermodel.ComparisonOperator.EQUAL, "\"Ausência\"");
      org.apache.poi.xssf.usermodel.XSSFPatternFormatting pfWait =
          (org.apache.poi.xssf.usermodel.XSSFPatternFormatting) rWait.createPatternFormatting();
      pfWait.setFillForegroundColor(new XSSFColor(java.awt.Color.decode("#FFEB9C"), null));
      pfWait.setFillPattern(FillPatternType.SOLID_FOREGROUND.getCode());
      org.apache.poi.xssf.usermodel.XSSFFontFormatting ffWait =
          (org.apache.poi.xssf.usermodel.XSSFFontFormatting) rWait.createFontFormatting();
      ffWait.setFontColor(new XSSFColor(java.awt.Color.decode("#7F6000"), null));
      scf.addConditionalFormatting(rng, rWait);
      // Não apropriada -> vermelho
      org.apache.poi.ss.usermodel.ConditionalFormattingRule rBad =
          scf.createConditionalFormattingRule(
              org.apache.poi.ss.usermodel.ComparisonOperator.EQUAL, "\"Não apropriada\"");
      org.apache.poi.xssf.usermodel.XSSFPatternFormatting pfBad =
          (org.apache.poi.xssf.usermodel.XSSFPatternFormatting) rBad.createPatternFormatting();
      pfBad.setFillForegroundColor(new XSSFColor(java.awt.Color.decode("#FFC7CE"), null));
      pfBad.setFillPattern(FillPatternType.SOLID_FOREGROUND.getCode());
      org.apache.poi.xssf.usermodel.XSSFFontFormatting ffBad =
          (org.apache.poi.xssf.usermodel.XSSFFontFormatting) rBad.createFontFormatting();
      ffBad.setFontColor(new XSSFColor(java.awt.Color.decode("#9C0006"), null));
      scf.addConditionalFormatting(rng, rBad);
    } catch (Exception e) {
      System.err.println("cf status: " + e);
    }
    // conditional format status
    // (skip complex for now)

    // (tabela Excel removida: causava falha de abertura no Excel; autofilter mantido na planilha)
    // columns
    // POI table columns auto; set header row already

    // =========================================================
    // helper for summary sheets
    // =========================================================

    // 2) RESUMO POR OT
    XSSFSheet wsOt = wb.createSheet("Resumo por OT");
    wsOt.setTabColor(color(BLUE));
    wsOt.setDisplayGridlines(false);
    wsOt.setColumnWidth(0, 18 * 256);
    wsOt.setColumnWidth(1, 13 * 256);
    wsOt.setColumnWidth(2, 13 * 256);
    wsOt.setColumnWidth(3, 13 * 256);
    wsOt.setColumnWidth(4, 11 * 256);
    wsOt.setColumnWidth(5, 15 * 256);
    wsOt.setColumnWidth(6, 17 * 256);
    merge(wsOt, 0, 0, 0, 6, "RESUMO POR OT", fTitle);
    ensureRow(wsOt, 0).setHeightInPoints(30);
    merge(wsOt, 1, 0, 1, 6, "Clique em uma OT para abrir o detalhamento por serviço.", fSub);
    ensureRow(wsOt, 1).setHeightInPoints(20);
    String[] hdrOt = {
      "OT", "HH Normal", "HH Extras", "Total HH", "% do Total", "Lançamentos", "Média h/Lanç."
    };
    Row hOt = ensureRow(wsOt, 3);
    for (int c = 0; c < hdrOt.length; c++) {
      Cell cell = hOt.createCell(c);
      cell.setCellValue(hdrOt[c]);
      cell.setCellStyle(c == 0 ? fHdrLeft : fHdr);
    }
    ensureRow(wsOt, 3).setHeightInPoints(24);
    int r0Ot = 4;
    for (int i = 0; i < otsDesc.size(); i++) {
      String ot = otsDesc.get(i);
      int rw = r0Ot + i;
      Row row = wsOt.createRow(rw);
      setStr(row, 0, ot, fCtr);
      setFormula(
          row,
          1,
          "SUMIFS(" + rngHHN + "," + rngOT + ",$A" + (rw + 1) + ")",
          fNum,
          round(byOt.get(ot)[0], 2));
      setFormula(
          row,
          2,
          "SUMIFS(" + rngHHE + "," + rngOT + ",$A" + (rw + 1) + ")",
          fNum,
          round(byOt.get(ot)[1], 2));
      setFormula(
          row,
          3,
          "SUM(B" + (rw + 1) + ":C" + (rw + 1) + ")",
          fNum,
          round(byOt.get(ot)[0] + byOt.get(ot)[1], 2));
      setFormula(
          row,
          4,
          "IFERROR(D" + (rw + 1) + "/$D$" + (r0Ot + otsDesc.size() + 1) + ",0)",
          fPct,
          (byOt.get(ot)[0] + byOt.get(ot)[1]) / totGeral);
      setFormula(row, 5, "COUNTIFS(" + rngOT + ",$A" + (rw + 1) + ")", fInt, (int) byOt.get(ot)[2]);
      setFormula(
          row,
          6,
          "IFERROR(D" + (rw + 1) + "/F" + (rw + 1) + ",0)",
          fNum,
          (byOt.get(ot)[0] + byOt.get(ot)[1]) / byOt.get(ot)[2]);
    }
    int rlastOt = r0Ot + otsDesc.size() - 1;
    int rtOt = rlastOt + 1;
    Row trow = wsOt.createRow(rtOt);
    setStr(trow, 0, "TOTAL", fTotLbl);
    setFormula(
        trow, 1, "SUM(B" + (r0Ot + 1) + ":B" + (rlastOt + 1) + ")", fTotNum, round(totHhn, 2));
    setFormula(
        trow, 2, "SUM(C" + (r0Ot + 1) + ":C" + (rlastOt + 1) + ")", fTotNum, round(totHhe, 2));
    setFormula(
        trow, 3, "SUM(D" + (r0Ot + 1) + ":D" + (rlastOt + 1) + ")", fTotNum, round(totGeral, 2));
    setFormula(trow, 4, "SUM(E" + (r0Ot + 1) + ":E" + (rlastOt + 1) + ")", fTotPct, 1.0);
    setFormula(trow, 5, "SUM(F" + (r0Ot + 1) + ":F" + (rlastOt + 1) + ")", fTotInt, rows.size());
    setFormula(
        trow,
        6,
        "IFERROR(D" + (rtOt + 1) + "/F" + (rtOt + 1) + ",0)",
        fTotNum,
        totGeral / rows.size());
    bandRows(wsOt, r0Ot, rlastOt);
    dataBar(wsOt, r0Ot, rlastOt, 3, BLUE);
    wsOt.createFreezePane(1, 4);
    // aux block for donut
    wsOt.setColumnWidth(8, 20 * 256);
    wsOt.setColumnWidth(9, 14 * 256);
    Row hAux = ensureRow(wsOt, 3);
    setStr(hAux, 8, "Situação", fHdr);
    setStr(hAux, 9, "Horas", fHdr);
    Row r4 = ensureRow(wsOt, 4);
    setStr(r4, 8, "Apropriadas", fTxt);
    setFormula(
        r4, 9, "SUMIFS(" + rngTot + "," + rngStatus + ",\"Apropriada\")", fNum, round(totAprop, 2));
    double ausentes =
        rows.stream()
            .filter(l -> "Ausência".equals(l.status))
            .mapToDouble(l -> l.hhn + l.hhe)
            .sum();
    double pendentes = totNao - ausentes;
    Row r5 = ensureRow(wsOt, 5);
    setStr(r5, 8, "Pendentes", fTxt);
    setFormula(r5, 9, "SUM(" + rngTot + ")-J5-J7", fNum, round(pendentes, 2));
    Row r6 = ensureRow(wsOt, 6);
    setStr(r6, 8, "Ausências", fTxt);
    setFormula(
        r6, 9, "SUMIFS(" + rngTot + "," + rngStatus + ",\"Ausência\")", fNum, round(ausentes, 2));
    merge(
        wsOt,
        rtOt + 2,
        0,
        rtOt + 3,
        6,
        "Esta tabela recalcula sozinha quando os dados da aba Dados Brutos mudam.",
        fNote);

    // 3) RESUMO DIARIO
    XSSFSheet wsDia = wb.createSheet("Resumo Diário");
    wsDia.setTabColor(color(BLUE));
    wsDia.setDisplayGridlines(false);
    wsDia.setColumnWidth(0, 12 * 256);
    wsDia.setColumnWidth(1, 10 * 256);
    wsDia.setColumnWidth(2, 13 * 256);
    wsDia.setColumnWidth(3, 13 * 256);
    wsDia.setColumnWidth(4, 13 * 256);
    wsDia.setColumnWidth(5, 11 * 256);
    wsDia.setColumnWidth(6, 15 * 256);
    merge(wsDia, 0, 0, 0, 6, "RESUMO DIÁRIO", fTitle);
    ensureRow(wsDia, 0).setHeightInPoints(30);
    merge(wsDia, 1, 0, 1, 6, "Horas por dia (soma de todos os arquivos e clientes)", fSub);
    ensureRow(wsDia, 1).setHeightInPoints(20);
    String[] hdrD = {
      "Data", "Dia", "HH Normal", "HH Extras", "Total HH", "% do Total", "Lançamentos"
    };
    Row hD = ensureRow(wsDia, 3);
    for (int c = 0; c < hdrD.length; c++) {
      Cell cell = hD.createCell(c);
      cell.setCellValue(hdrD[c]);
      cell.setCellStyle(c == 0 ? fHdrLeft : fHdr);
    }
    ensureRow(wsDia, 3).setHeightInPoints(24);
    int r0D = 4;
    for (int i = 0; i < dias.size(); i++) {
      LocalDate d = dias.get(i);
      int rw = r0D + i;
      Row row = wsDia.createRow(rw);
      setDate(row, 0, d, fDate);
      setStr(row, 1, d.format(DateTimeFormatter.ofPattern("dd/MM")), fCtr);
      setFormula(
          row,
          2,
          "SUMIFS(" + rngHHN + "," + rngData + ",$A" + (rw + 1) + ")",
          fNum,
          round(byDia.get(d)[0], 2));
      setFormula(
          row,
          3,
          "SUMIFS(" + rngHHE + "," + rngData + ",$A" + (rw + 1) + ")",
          fNum,
          round(byDia.get(d)[1], 2));
      setFormula(
          row,
          4,
          "SUM(C" + (rw + 1) + ":D" + (rw + 1) + ")",
          fNum,
          round(byDia.get(d)[0] + byDia.get(d)[1], 2));
      setFormula(
          row,
          5,
          "IFERROR(E" + (rw + 1) + "/$E$" + (r0D + dias.size() + 1) + ",0)",
          fPct,
          (byDia.get(d)[0] + byDia.get(d)[1]) / totGeral);
      setFormula(
          row, 6, "COUNTIFS(" + rngData + ",$A" + (rw + 1) + ")", fInt, (int) byDia.get(d)[2]);
    }
    int rlastD = r0D + dias.size() - 1;
    int rtD = rlastD + 1;
    Row tD = wsDia.createRow(rtD);
    setStr(tD, 0, "TOTAL", fTotLbl);
    setStr(tD, 1, "", fTotLbl);
    setFormula(tD, 2, "SUM(C" + (r0D + 1) + ":C" + (rlastD + 1) + ")", fTotNum, round(totHhn, 2));
    setFormula(tD, 3, "SUM(D" + (r0D + 1) + ":D" + (rlastD + 1) + ")", fTotNum, round(totHhe, 2));
    setFormula(tD, 4, "SUM(E" + (r0D + 1) + ":E" + (rlastD + 1) + ")", fTotNum, round(totGeral, 2));
    setFormula(tD, 5, "SUM(F" + (r0D + 1) + ":F" + (rlastD + 1) + ")", fTotPct, 1.0);
    setFormula(tD, 6, "SUM(G" + (r0D + 1) + ":G" + (rlastD + 1) + ")", fTotInt, rows.size());
    bandRows(wsDia, r0D, rlastD);
    dataBar(wsDia, r0D, rlastD, 4, TEAL);
    wsDia.createFreezePane(1, 4);

    // 4) RESUMO POR CDO
    XSSFSheet wsCdo = wb.createSheet("Resumo por CDO");
    wsCdo.setTabColor(color(BLUE));
    wsCdo.setDisplayGridlines(false);
    wsCdo.setColumnWidth(0, 20 * 256);
    wsCdo.setColumnWidth(1, 72 * 256);
    wsCdo.setColumnWidth(2, 12 * 256);
    wsCdo.setColumnWidth(3, 12 * 256);
    wsCdo.setColumnWidth(4, 12 * 256);
    wsCdo.setColumnWidth(5, 11 * 256);
    wsCdo.setColumnWidth(6, 18 * 256);
    merge(wsCdo, 0, 0, 0, 6, "RESUMO POR CDO / SERVIÇO", fTitle);
    ensureRow(wsCdo, 0).setHeightInPoints(30);
    merge(wsCdo, 1, 0, 1, 6, "Soma de todas as OTs e clientes por código de serviço (CDO)", fSub);
    ensureRow(wsCdo, 1).setHeightInPoints(20);
    String[] hdrC = {"CDO", "Descrição", "HH Normal", "HH Extras", "Total HH", "% do Total", "OTs"};
    Row hC = ensureRow(wsCdo, 3);
    for (int c = 0; c < hdrC.length; c++) {
      Cell cell = hC.createCell(c);
      cell.setCellValue(hdrC[c]);
      cell.setCellStyle(c <= 1 ? fHdrLeft : fHdr);
    }
    ensureRow(wsCdo, 3).setHeightInPoints(24);
    int r0C = 4;
    for (int i = 0; i < cdos.size(); i++) {
      String cdo = cdos.get(i);
      Object[] b = byCdo.get(cdo);
      int rw = r0C + i;
      Row row = wsCdo.createRow(rw);
      setStr(row, 0, cdo, fCtr);
      setStr(row, 1, (String) b[2], fTxt);
      setFormula(
          row,
          2,
          "SUMIFS(" + rngHHN + "," + rngCDO + ",$A" + (rw + 1) + ")",
          fNum,
          round((Double) b[0], 2));
      setFormula(
          row,
          3,
          "SUMIFS(" + rngHHE + "," + rngCDO + ",$A" + (rw + 1) + ")",
          fNum,
          round((Double) b[1], 2));
      setFormula(
          row,
          4,
          "SUM(C" + (rw + 1) + ":D" + (rw + 1) + ")",
          fNum,
          round((Double) b[0] + (Double) b[1], 2));
      setFormula(
          row,
          5,
          "IFERROR(E" + (rw + 1) + "/$E$" + (r0C + cdos.size() + 1) + ",0)",
          fPct,
          ((Double) b[0] + (Double) b[1]) / totGeral);
      Set<String> otset = (Set<String>) b[3];
      setStr(row, 6, String.join(", ", new TreeSet<>(otset)), fCtr);
    }
    int rlastC = r0C + cdos.size() - 1;
    int rtC = rlastC + 1;
    Row tC = wsCdo.createRow(rtC);
    setStr(tC, 0, "TOTAL", fTotLbl);
    setStr(tC, 1, "", fTotLbl);
    setFormula(tC, 2, "SUM(C" + (r0C + 1) + ":C" + (rlastC + 1) + ")", fTotNum, round(totHhn, 2));
    setFormula(tC, 3, "SUM(D" + (r0C + 1) + ":D" + (rlastC + 1) + ")", fTotNum, round(totHhe, 2));
    setFormula(tC, 4, "SUM(E" + (r0C + 1) + ":E" + (rlastC + 1) + ")", fTotNum, round(totGeral, 2));
    setFormula(tC, 5, "SUM(F" + (r0C + 1) + ":F" + (rlastC + 1) + ")", fTotPct, 1.0);
    setStr(tC, 6, "", fTotLbl);
    bandRows(wsCdo, r0C, rlastC);
    dataBar(wsCdo, r0C, rlastC, 4, BLUE);
    wsCdo.setAutoFilter(new CellRangeAddress(3, rlastC, 0, 6));
    wsCdo.createFreezePane(2, 4);

    // 5) RESUMO POR CLIENTE
    XSSFSheet wsCli = wb.createSheet("Resumo por Cliente");
    wsCli.setTabColor(color(BLUE));
    wsCli.setDisplayGridlines(false);
    wsCli.setColumnWidth(0, 22 * 256);
    for (int i = 1; i <= 7; i++) wsCli.setColumnWidth(i, 13 * 256);
    merge(wsCli, 0, 0, 0, 7, "RESUMO POR CLIENTE / SETOR", fTitle);
    ensureRow(wsCli, 0).setHeightInPoints(30);
    merge(wsCli, 1, 0, 1, 7, "Horas por cliente", fSub);
    ensureRow(wsCli, 1).setHeightInPoints(20);
    String[] hdrL = {
      "Cliente",
      "HH Normal",
      "HH Extras",
      "Total HH",
      "% do Total",
      "Lançamentos",
      "Média h/Lanç.",
      "% Apropriado"
    };
    Row hL = ensureRow(wsCli, 3);
    for (int c = 0; c < hdrL.length; c++) {
      Cell cell = hL.createCell(c);
      cell.setCellValue(hdrL[c]);
      cell.setCellStyle(c == 0 ? fHdrLeft : fHdr);
    }
    ensureRow(wsCli, 3).setHeightInPoints(24);
    int r0L = 4;
    for (int i = 0; i < clis.size(); i++) {
      String cli = clis.get(i);
      double[] b = byCli.get(cli);
      int rw = r0L + i;
      Row row = wsCli.createRow(rw);
      setStr(row, 0, cli, fTxt); // bold not needed
      setFormula(
          row, 1, "SUMIFS(" + rngHHN + "," + rngCli + ",$A" + (rw + 1) + ")", fNum, round(b[0], 2));
      setFormula(
          row, 2, "SUMIFS(" + rngHHE + "," + rngCli + ",$A" + (rw + 1) + ")", fNum, round(b[1], 2));
      setFormula(row, 3, "SUM(B" + (rw + 1) + ":C" + (rw + 1) + ")", fNum, round(b[0] + b[1], 2));
      setFormula(
          row,
          4,
          "IFERROR(D" + (rw + 1) + "/$D$" + (r0L + clis.size() + 1) + ",0)",
          fPct,
          (b[0] + b[1]) / totGeral);
      setFormula(row, 5, "COUNTIFS(" + rngCli + ",$A" + (rw + 1) + ")", fInt, (int) b[2]);
      setFormula(
          row, 6, "IFERROR(D" + (rw + 1) + "/F" + (rw + 1) + ",0)", fNum, (b[0] + b[1]) / b[2]);
      setFormula(
          row,
          7,
          "IFERROR(SUMIFS("
              + rngTot
              + ","
              + rngCli
              + ",$A"
              + (rw + 1)
              + ","
              + rngStatus
              + ",\"Apropriada\")/D"
              + (rw + 1)
              + ",0)",
          fPct,
          b[3] / (b[0] + b[1]));
    }
    int rlastL = r0L + clis.size() - 1;
    int rtL = rlastL + 1;
    Row tL = wsCli.createRow(rtL);
    setStr(tL, 0, "TOTAL", fTotLbl);
    setFormula(tL, 1, "SUM(B" + (r0L + 1) + ":B" + (rlastL + 1) + ")", fTotNum, round(totHhn, 2));
    setFormula(tL, 2, "SUM(C" + (r0L + 1) + ":C" + (rlastL + 1) + ")", fTotNum, round(totHhe, 2));
    setFormula(tL, 3, "SUM(D" + (r0L + 1) + ":D" + (rlastL + 1) + ")", fTotNum, round(totGeral, 2));
    setFormula(tL, 4, "SUM(E" + (r0L + 1) + ":E" + (rlastL + 1) + ")", fTotPct, 1.0);
    setFormula(tL, 5, "SUM(F" + (r0L + 1) + ":F" + (rlastL + 1) + ")", fTotInt, rows.size());
    setFormula(
        tL, 6, "IFERROR(D" + (rtL + 1) + "/F" + (rtL + 1) + ",0)", fTotNum, totGeral / rows.size());
    setFormula(
        tL,
        7,
        "IFERROR(SUMIFS(" + rngTot + "," + rngStatus + ",\"Apropriada\")/D" + (rtL + 1) + ",0)",
        fTotPct,
        totAprop / totGeral);
    bandRows(wsCli, r0L, rlastL);
    dataBar(wsCli, r0L, rlastL, 3, BLUE);
    wsCli.createFreezePane(1, 4);

    // 6) ABAS POR OT
    Map<String, String> otSheets = new LinkedHashMap<>();
    Set<String> usados = new HashSet<>();
    for (String ot : ots) {
      String nome = "OT " + ot.replace("/", "-");
      for (char ch : "\\[]:*?".toCharArray()) nome = nome.replace(String.valueOf(ch), "-");
      nome = nome.substring(0, Math.min(nome.length(), 31)).trim().replaceFirst("'+$", "");
      String baseNome = nome.isEmpty() ? "OT" : nome;
      int k = 2;
      while (usados.contains(nome.toLowerCase())) {
        String suf = " (" + k + ")";
        nome = baseNome.substring(0, Math.min(baseNome.length(), 31 - suf.length())) + suf;
        k++;
      }
      usados.add(nome.toLowerCase());
      XSSFSheet w = wb.createSheet(nome);
      w.setTabColor(color(TEAL));
      w.setDisplayGridlines(false);
      w.setColumnWidth(0, 20 * 256);
      w.setColumnWidth(1, 64 * 256);
      w.setColumnWidth(2, 12 * 256);
      w.setColumnWidth(3, 12 * 256);
      w.setColumnWidth(4, 12 * 256);
      w.setColumnWidth(5, 11 * 256);
      w.setColumnWidth(6, 22 * 256);
      double[] bo = byOt.get(ot);
      double totOt = bo[0] + bo[1];
      int nOt = (int) bo[2];
      double apropriadasOt = 0, pendentesOt = 0, ausenciasOt = 0;
      // Detalhe os serviços da OT atual.
      Map<String, Object[]> ag = new LinkedHashMap<>();
      for (Linha l : rows) {
        if (!l.ot.equals(ot)) continue;
        switch (l.status) {
          case "Apropriada" -> apropriadasOt += l.hhn + l.hhe;
          case "Ausência" -> ausenciasOt += l.hhn + l.hhe;
          default -> pendentesOt += l.hhn + l.hhe;
        }
        Object[] a =
            ag.computeIfAbsent(
                l.cdo, key -> new Object[] {0.0, 0.0, 0, l.desc, new TreeSet<String>()});
        double[] aa = new double[] {(Double) a[0] + l.hhn, (Double) a[1] + l.hhe};
        a[0] = aa[0];
        a[1] = aa[1];
        a[2] = (Integer) a[2] + 1;
        a[3] = l.desc;
        ((Set<String>) a[4]).add(l.setor);
      }
      List<String> itens = new ArrayList<>(ag.keySet());
      itens.sort(
          (a, b) ->
              Double.compare(
                  (Double) ag.get(b)[0] + (Double) ag.get(b)[1],
                  (Double) ag.get(a)[0] + (Double) ag.get(a)[1]));
      merge(w, 0, 0, 0, 6, "OT " + ot + " — DETALHAMENTO POR CDO", fTitle);
      ensureRow(w, 0).setHeightInPoints(30);
      merge(
          w,
          1,
          0,
          1,
          6,
          br(totOt)
              + " h no total  ·  "
              + nOt
              + " lançamentos  ·  Apropriadas "
              + br(apropriadasOt)
              + " h  ·  Pendentes "
              + br(pendentesOt)
              + " h  ·  Ausências "
              + br(ausenciasOt)
              + " h",
          fSub);
      ensureRow(w, 1).setHeightInPoints(20);
      String[] hdrO = {
        "CDO", "Descrição", "HH Normal", "HH Extras", "Total HH", "% da OT", "Clientes"
      };
      Row hO = ensureRow(w, 3);
      for (int c = 0; c < hdrO.length; c++) {
        Cell cell = hO.createCell(c);
        cell.setCellValue(hdrO[c]);
        cell.setCellStyle(c <= 1 ? fHdrLeft : fHdr);
      }
      ensureRow(w, 3).setHeightInPoints(24);
      int r0O = 4;
      String otEsc = ot.replace("\"", "\"\"");
      for (int i = 0; i < itens.size(); i++) {
        String cdo = itens.get(i);
        Object[] a = ag.get(cdo);
        int rw = r0O + i;
        Row row = w.createRow(rw);
        setStr(row, 0, cdo, fCtr);
        setStr(row, 1, (String) a[3], fTxt);
        setFormula(
            row,
            2,
            "SUMIFS(" + rngHHN + "," + rngOT + ",\"" + otEsc + "\"," + rngCDO + ",$A" + (rw + 1)
                + ")",
            fNum,
            round((Double) a[0], 2));
        setFormula(
            row,
            3,
            "SUMIFS(" + rngHHE + "," + rngOT + ",\"" + otEsc + "\"," + rngCDO + ",$A" + (rw + 1)
                + ")",
            fNum,
            round((Double) a[1], 2));
        setFormula(
            row,
            4,
            "SUM(C" + (rw + 1) + ":D" + (rw + 1) + ")",
            fNum,
            round((Double) a[0] + (Double) a[1], 2));
        setFormula(
            row,
            5,
            "IFERROR(E" + (rw + 1) + "/$E$" + (r0O + itens.size() + 1) + ",0)",
            fPct,
            ((Double) a[0] + (Double) a[1]) / totOt);
        setStr(row, 6, String.join(", ", new TreeSet<>(((Set<String>) a[4]))), fTxt);
      }
      int rlo = r0O + itens.size() - 1;
      int rto = rlo + 1;
      Row to = w.createRow(rto);
      setStr(to, 0, "TOTAL", fTotLbl);
      setStr(to, 1, "", fTotLbl);
      setFormula(to, 2, "SUM(C" + (r0O + 1) + ":C" + (rlo + 1) + ")", fTotNum, round(bo[0], 2));
      setFormula(to, 3, "SUM(D" + (r0O + 1) + ":D" + (rlo + 1) + ")", fTotNum, round(bo[1], 2));
      setFormula(to, 4, "SUM(E" + (r0O + 1) + ":E" + (rlo + 1) + ")", fTotNum, round(totOt, 2));
      setFormula(to, 5, "SUM(F" + (r0O + 1) + ":F" + (rlo + 1) + ")", fTotPct, 1.0);
      setStr(to, 6, "", fTotLbl);
      bandRows(w, r0O, rlo);
      dataBar(w, r0O, rlo, 4, TEAL);
      w.createFreezePane(2, 4);
      otSheets.put(ot, nome);
    }

    // Gere o link só depois de conhecer o nome definitivo de cada guia.
    for (int i = 0; i < otsDesc.size(); i++) {
      var link =
          wb.getCreationHelper()
              .createHyperlink(org.apache.poi.common.usermodel.HyperlinkType.DOCUMENT);
      link.setAddress("'" + otSheets.get(otsDesc.get(i)).replace("'", "''") + "'!A1");
      wsOt.getRow(r0Ot + i).getCell(0).setHyperlink(link);
    }

    // 7) ARQUIVOS
    XSSFSheet wsQ = wb.createSheet("Arquivos");
    wsQ.setTabColor(color(GRAY));
    wsQ.setDisplayGridlines(false);
    wsQ.setColumnWidth(0, 40 * 256);
    wsQ.setColumnWidth(1, 48 * 256);
    wsQ.setColumnWidth(2, 11 * 256);
    wsQ.setColumnWidth(3, 16 * 256);
    wsQ.setColumnWidth(4, 8 * 256);
    wsQ.setColumnWidth(5, 11 * 256);
    wsQ.setColumnWidth(6, 11 * 256);
    wsQ.setColumnWidth(7, 12 * 256);
    wsQ.setColumnWidth(8, 12 * 256);
    wsQ.setColumnWidth(9, 46 * 256);
    merge(wsQ, 0, 0, 0, 9, "ARQUIVOS LIDOS — CONFERÊNCIA", fTitle);
    ensureRow(wsQ, 0).setHeightInPoints(30);
    merge(
        wsQ,
        1,
        0,
        1,
        9,
        vistos.size()
            + " arquivos lidos de "
            + achados.size()
            + " encontrados no período  ·  a semana da pasta é ignorada: vale a data do arquivo  · "
            + " duplicados: fica o mais recente",
        fSub);
    ensureRow(wsQ, 1).setHeightInPoints(20);
    String[] hdrQ = {
      "Pasta",
      "Arquivo",
      "Data",
      "Cliente",
      "Linhas",
      "HH Normal",
      "HH Extras",
      "Semana da pasta",
      "Semana da data",
      "Situação"
    };
    Row hQ = ensureRow(wsQ, 3);
    for (int c = 0; c < hdrQ.length; c++) {
      Cell cell = hQ.createCell(c);
      cell.setCellValue(hdrQ[c]);
      cell.setCellStyle(c <= 1 || c == 9 ? fHdrLeft : fHdr);
    }
    ensureRow(wsQ, 3).setHeightInPoints(24);
    int r0Q = 4;
    for (int i = 0; i < info.size(); i++) {
      Map<String, Object> m = info.get(i);
      Item it = (Item) m.get("it");
      Row row = wsQ.createRow(r0Q + i);
      setStr(row, 0, it.pasta.isEmpty() ? "(raiz)" : it.pasta, fTxt);
      setStr(row, 1, it.arquivo, fTxt);
      setDate(row, 2, (LocalDate) m.get("data"), fDate);
      setStr(row, 3, (String) m.get("setor"), fTxt);
      setInt(row, 4, (Integer) m.get("linhas"), fInt);
      setNum(row, 5, (Double) m.get("hhn"), fNum);
      setNum(row, 6, (Double) m.get("hhe"), fNum);
      setStr(row, 7, semanaDaPasta(it.pasta), fCtr);
      setStr(row, 8, dataIso((LocalDate) m.get("data")), fCtr);
      setStr(row, 9, (String) m.get("obs"), fTxt);
    }
    wsQ.setAutoFilter(new CellRangeAddress(3, r0Q + info.size() - 1, 0, 9));
    if (!info.isEmpty()) {
      CellRangeAddress rngQ = new CellRangeAddress(r0Q, r0Q + info.size() - 1, 9, 9);
      String jr = "$J" + (r0Q + 1);
      cfFormula(wsQ, rngQ, "ISNUMBER(SEARCH(\"ERRO\"," + jr + "))", "FFC7CE", "9C0006");
      cfFormula(wsQ, rngQ, "ISNUMBER(SEARCH(\"Duplicado\"," + jr + "))", "FFC7CE", "9C0006");
      cfFormula(wsQ, rngQ, "ISNUMBER(SEARCH(\"OK\"," + jr + "))", "C6EFCE", "006100");
      cfFormula(wsQ, rngQ, "LEFT(" + jr + ",5)<>\"OK\"", "FFEB9C", "7F6000");
    }
    wsQ.createFreezePane(2, 4);

    // 8) DASHBOARD
    XSSFSheet wsDash = wb.createSheet("Dashboard");
    wsDash.setTabColor(color(NAVY));
    wsDash.setDisplayGridlines(false);
    wsDash.setZoom(90);
    for (int col = 0; col < 16; col++) wsDash.setColumnWidth(col, (int) (10.6 * 256));
    wsDash.setColumnWidth(0, 640);
    if (wsDash.getRow(0) == null) wsDash.createRow(0);
    wsDash.getRow(0).setHeightInPoints(8);
    merge(wsDash, 1, 1, 1, 14, "ApropriaHH   |   Horas lançadas no período", fTitle);
    ensureRow(wsDash, 1).setHeightInPoints(34);
    String corte =
        dmin.format(DateTimeFormatter.ofPattern("dd/MM/yyyy"))
            + " a "
            + dmax.format(DateTimeFormatter.ofPattern("dd/MM/yyyy"))
            + "  ·  "
            + nArquivos
            + " arquivos  ·  "
            + nClientes
            + " clientes  ·  "
            + rows.size()
            + " lançamentos";
    merge(wsDash, 2, 1, 2, 14, corte, fSub);
    ensureRow(wsDash, 2).setHeightInPoints(22);
    // KPIs
    String[] kpiLbl = {
      "TOTAL DE HORAS",
      "APROPRIADAS",
      "PENDENTES",
      "% APROPRIADO",
      "LANÇAMENTOS",
      "HORAS EXTRAS",
      "AUSÊNCIAS"
    };
    String[] kpiForm = {
      "SUM(" + rngHHN + ")+SUM(" + rngHHE + ")",
      "SUMIFS(" + rngTot + "," + rngStatus + ",\"Apropriada\")",
      "'Resumo por OT'!J6",
      "IFERROR(D6/B6,0)",
      "COUNTA(" + rngOT + ")",
      "SUM(" + rngHHE + ")",
      "'Resumo por OT'!J7"
    };
    double[] kpiVal = {
      totGeral,
      totAprop,
      pendentes,
      totGeral == 0 ? 0 : totAprop / totGeral,
      rows.size(),
      totHhe,
      ausentes
    };
    String[] kpiFmt = {"#,##0.00", "#,##0.00", "#,##0.00", "0.0%", "#,##0", "#,##0.00", "#,##0.00"};
    String[] kpiSub = {
      nArquivos + " arquivos",
      "CDO com hífen",
      "Sem apropriação",
      "Do total lançado",
      "em " + ots.size() + " OTs",
      "Incluídas no total",
      "Horas registradas"
    };
    String[] kpiColor = {NAVY, BLUE, ORANGE, GREEN, GRAY, TEAL, "755493"};
    ensureRow(wsDash, 4).setHeightInPoints(18);
    ensureRow(wsDash, 5).setHeightInPoints(34);
    ensureRow(wsDash, 6).setHeightInPoints(18);
    for (int i = 0; i < kpiLbl.length; i++) {
      int c1 = 1 + i * 2;
      String ca = colName(c1);
      String cb = colName(c1 + 1);
      merge(
          wsDash,
          4,
          c1,
          4,
          c1 + 1,
          kpiLbl[i],
          style(wb, true, 9, WHITE, kpiColor[i], "center", null, false));
      CellStyle fk = style(wb, true, 20, WHITE, kpiColor[i], "center", null, false);
      fk.setDataFormat(wb.createDataFormat().getFormat(kpiFmt[i]));
      // A fórmula pertence à primeira célula do intervalo mesclado.
      merge(wsDash, 5, c1, 5, c1 + 1, "", fk);
      Cell vcell = wsDash.getRow(5).getCell(c1);
      vcell.setCellFormula(kpiForm[i]);
      vcell.setCellStyle(fk);
      setCached(vcell, kpiVal[i]);
      CellStyle fsubK = style(wb, false, 9, WHITE, kpiColor[i], "center", null, true);
      XSSFFont fIt = (XSSFFont) wb.createFont();
      fIt.setFontName("Calibri");
      fIt.setFontHeightInPoints((short) 9);
      fIt.setItalic(true);
      fIt.setColor(color(WHITE));
      fsubK.setFont(fIt);
      merge(wsDash, 6, c1, 6, c1 + 1, kpiSub[i], fsubK);
    }
    ensureRow(wsDash, 7).setHeightInPoints(10);

    // ---- charts (5) no Dashboard ----
    try {
      XSSFDrawing drawing = wsDash.createDrawingPatriarch();
      // 1) Horas por OT (colunas)
      {
        XSSFClientAnchor an = drawing.createAnchor(0, 0, 0, 0, 1, 8, 8, 23);
        XSSFChart ch = drawing.createChart(an);
        ch.setTitleText("Horas por OT");
        XDDFCategoryAxis bottom = ch.createCategoryAxis(AxisPosition.BOTTOM);
        XDDFValueAxis left = ch.createValueAxis(AxisPosition.LEFT);
        left.setCrosses(AxisCrosses.AUTO_ZERO);
        left.setNumberFormat("#,##0");
        left.setMinimum(0);
        XDDFDataSource<String> cats =
            XDDFDataSourcesFactory.fromStringCellRange(
                wsOt, new CellRangeAddress(r0Ot, r0Ot + otsDesc.size() - 1, 0, 0));
        XDDFNumericalDataSource<Double> vals =
            XDDFDataSourcesFactory.fromNumericCellRange(
                wsOt, new CellRangeAddress(r0Ot, r0Ot + otsDesc.size() - 1, 3, 3));
        XDDFBarChartData data = (XDDFBarChartData) ch.createData(ChartTypes.BAR, bottom, left);
        data.setBarDirection(BarDirection.COL);
        data.setGapWidth(60);
        XDDFBarChartData.Series ser = (XDDFBarChartData.Series) data.addSeries(cats, vals);
        ser.setTitle("Total HH", null);
        ch.plot(data);
        barColor(ch, BLUE);
        chartTitle(ch, NAVY);
        chartLabels(ch, "bar", true, false, "#,##0.00", "outEnd", GRAY, 8, false);
        cleanChart(ch);
        styleAxes(ch, false);
      }
      // 2) Horas por dia (linha com marcadores)
      {
        XSSFClientAnchor an = drawing.createAnchor(0, 0, 0, 0, 8, 8, 15, 23);
        XSSFChart ch = drawing.createChart(an);
        ch.setTitleText("Horas por dia");
        XDDFCategoryAxis bottom = ch.createCategoryAxis(AxisPosition.BOTTOM);
        XDDFValueAxis left = ch.createValueAxis(AxisPosition.LEFT);
        left.setCrosses(AxisCrosses.AUTO_ZERO);
        left.setNumberFormat("#,##0");
        left.setMinimum(0);
        XDDFDataSource<String> cats =
            XDDFDataSourcesFactory.fromStringCellRange(
                wsDia, new CellRangeAddress(r0D, r0D + dias.size() - 1, 1, 1));
        XDDFNumericalDataSource<Double> vals =
            XDDFDataSourcesFactory.fromNumericCellRange(
                wsDia, new CellRangeAddress(r0D, r0D + dias.size() - 1, 4, 4));
        XDDFLineChartData data = (XDDFLineChartData) ch.createData(ChartTypes.LINE, bottom, left);
        XDDFLineChartData.Series ser = (XDDFLineChartData.Series) data.addSeries(cats, vals);
        ser.setTitle("Total HH", null);
        ser.setMarkerStyle(MarkerStyle.CIRCLE);
        ser.setSmooth(false);
        ch.plot(data);
        lineColor(ch, TEAL, 2.5);
        lineMarker(ch, TEAL);
        chartTitle(ch, NAVY);
        chartLabels(ch, "line", true, false, "#,##0.00", "t", GRAY, 8, false);
        cleanChart(ch);
        styleAxes(ch, false);
      }
      // 3) Top 10 CDOs (barras horizontais, maior no topo)
      {
        int topN = Math.min(10, cdos.size());
        XSSFClientAnchor an = drawing.createAnchor(0, 0, 0, 0, 1, 24, 8, 42);
        XSSFChart ch = drawing.createChart(an);
        ch.setTitleText("Serviços com mais horas (até 10 CDOs)");
        XDDFCategoryAxis bottom = ch.createCategoryAxis(AxisPosition.BOTTOM);
        XDDFValueAxis left = ch.createValueAxis(AxisPosition.LEFT);
        left.setCrosses(AxisCrosses.AUTO_ZERO);
        left.setNumberFormat("#,##0");
        left.setMinimum(0);
        XDDFDataSource<String> cats =
            XDDFDataSourcesFactory.fromStringCellRange(
                wsCdo, new CellRangeAddress(r0C, r0C + topN - 1, 0, 0));
        XDDFNumericalDataSource<Double> vals =
            XDDFDataSourcesFactory.fromNumericCellRange(
                wsCdo, new CellRangeAddress(r0C, r0C + topN - 1, 4, 4));
        XDDFBarChartData data = (XDDFBarChartData) ch.createData(ChartTypes.BAR, bottom, left);
        data.setBarDirection(BarDirection.BAR);
        data.setGapWidth(40);
        XDDFBarChartData.Series ser = (XDDFBarChartData.Series) data.addSeries(cats, vals);
        ser.setTitle("Total HH", null);
        ch.plot(data);
        barColor(ch, NAVY);
        chartTitle(ch, NAVY);
        chartLabels(ch, "bar", true, false, "#,##0.00", "outEnd", GRAY, 8, false);
        cleanChart(ch);
        styleAxes(ch, true);
        hbarAxes(ch, true);
      }
      // 4) As três situações somam todas as horas do período.
      {
        XSSFClientAnchor an = drawing.createAnchor(0, 0, 0, 0, 8, 24, 15, 42);
        XSSFChart ch = drawing.createChart(an);
        ch.setTitleText("Distribuição das horas por situação");
        XDDFChartLegend lg = ch.getOrAddLegend();
        lg.setPosition(LegendPosition.BOTTOM);
        XDDFDataSource<String> cats =
            XDDFDataSourcesFactory.fromStringCellRange(wsOt, new CellRangeAddress(4, 6, 8, 8));
        XDDFNumericalDataSource<Double> vals =
            XDDFDataSourcesFactory.fromNumericCellRange(wsOt, new CellRangeAddress(4, 6, 9, 9));
        XDDFDoughnutChartData data =
            (XDDFDoughnutChartData) ch.createData(ChartTypes.DOUGHNUT, null, null);
        data.setVaryColors(true);
        XDDFDoughnutChartData.Series ser =
            (XDDFDoughnutChartData.Series) data.addSeries(cats, vals);
        ser.setTitle("Situação", null);
        ch.plot(data);
        chartTitle(ch, NAVY);
        doughnutColors(ch, new String[] {BLUE, ORANGE, "755493"});
        chartLabels(ch, "doughnut", false, true, "0.0%", null, WHITE, 9, true);
        cleanChart(ch);
      }
      // 5) Horas por setor ou cliente (barras horizontais, maior no topo)
      {
        XSSFClientAnchor an = drawing.createAnchor(0, 0, 0, 0, 1, 43, 15, 56);
        XSSFChart ch = drawing.createChart(an);
        ch.setTitleText("Horas por setor ou cliente");
        XDDFCategoryAxis bottom = ch.createCategoryAxis(AxisPosition.BOTTOM);
        XDDFValueAxis left = ch.createValueAxis(AxisPosition.LEFT);
        left.setCrosses(AxisCrosses.AUTO_ZERO);
        left.setNumberFormat("#,##0");
        left.setMinimum(0);
        XDDFDataSource<String> cats =
            XDDFDataSourcesFactory.fromStringCellRange(
                wsCli, new CellRangeAddress(r0L, r0L + clis.size() - 1, 0, 0));
        XDDFNumericalDataSource<Double> vals =
            XDDFDataSourcesFactory.fromNumericCellRange(
                wsCli, new CellRangeAddress(r0L, r0L + clis.size() - 1, 3, 3));
        XDDFBarChartData data = (XDDFBarChartData) ch.createData(ChartTypes.BAR, bottom, left);
        data.setBarDirection(BarDirection.BAR);
        data.setGapWidth(50);
        XDDFBarChartData.Series ser = (XDDFBarChartData.Series) data.addSeries(cats, vals);
        ser.setTitle("Total HH", null);
        ch.plot(data);
        barColor(ch, GREEN);
        chartTitle(ch, NAVY);
        chartLabels(ch, "bar", true, false, "#,##0.00", "outEnd", GRAY, 8, false);
        cleanChart(ch);
        styleAxes(ch, true);
        hbarAxes(ch, true);
      }
    } catch (Exception e) {
      System.err.println("charts: " + e);
    }

    merge(
        wsDash,
        57,
        1,
        57,
        14,
        "Em Resumo por OT, clique no código para abrir o detalhe. Pendências e ausências são"
            + " separadas. O percentual usa todas as horas lançadas.",
        fNote);
    ensureRow(wsDash, 57).setHeightInPoints(30);

    // ordem final das abas
    List<String> ordem = new ArrayList<>();
    ordem.add("Dashboard");
    ordem.add("Resumo por OT");
    ordem.add("Resumo Diário");
    ordem.add("Resumo por CDO");
    ordem.add("Resumo por Cliente");
    ordem.add("Dados Brutos");
    ordem.add("Arquivos");
    for (String ot : ots) ordem.add(otSheets.get(ot));
    for (int i = 0; i < ordem.size(); i++) {
      try {
        wb.setSheetOrder(ordem.get(i), i);
      } catch (Exception e) {
      }
    }
    // Abra o relatório no painel.
    wb.setActiveSheet(0);

    // As fórmulas já têm valores para a prévia do arquivo.
    FileOutputStream fos = new FileOutputStream(saida);
    wb.write(fos);
    fos.close();
    wb.close();

    // exportacao para Power BI
    try {
      ExportadorPowerBI.exportarPowerBI(saida, rows, d0, d1);
      System.out.println(
          "Power BI: "
              + new File(saida).getAbsoluteFile().getParent()
              + File.separator
              + new File(saida).getName().replaceFirst("\\.xlsx$", "")
              + "_PowerBI");
    } catch (Exception e) {
      System.err.println("aviso Power BI: " + e);
    }

    if (usarCache && cacheDirty[0]) {
      try (ObjectOutputStream oos = new ObjectOutputStream(new FileOutputStream(cacheFile))) {
        oos.writeObject(cache);
        System.out.println("cache salvo: " + cache.size() + " arquivos");
      } catch (Exception e) {
        System.err.println("aviso: nao foi possivel salvar cache: " + e);
      }
    }
    long t1 = System.currentTimeMillis();
    Set<String> setores = new TreeSet<>();
    Set<String> otsSet = new TreeSet<>();
    Set<LocalDate> diasSet = new TreeSet<>();
    Set<String> cdosSet = new TreeSet<>();
    for (Linha l : rows) {
      setores.add(l.setor);
      otsSet.add(l.ot);
      diasSet.add(l.data);
      cdosSet.add(l.cdo);
    }
    System.out.println(
        "linhas="
            + rows.size()
            + " total="
            + String.format(Locale.US, "%.2f", totGeral)
            + " aprop="
            + String.format(Locale.US, "%.2f", totAprop)
            + " nao="
            + String.format(Locale.US, "%.2f", totNao)
            + " ausencias="
            + nAus
            + " arquivos="
            + vistos.size()
            + " clientes="
            + setores.size()
            + " OTs="
            + otsSet.size()
            + " dias="
            + diasSet.size()
            + " CDOs="
            + cdosSet.size());
    System.out.println("gerado: " + saida);
    System.out.println("tempo: " + ((t1 - t0) / 1000.0) + "s");
    System.out.println(
        "tempo leitura: "
            + ((tLeitura1 - tLeitura0) / 1000.0)
            + "s | gravacao: "
            + ((t1 - tLeitura1) / 1000.0)
            + "s");
  }

  // ---- helpers ----
  static void setStr(Row row, int c, String v, CellStyle st) {
    Cell cell = row.createCell(c);
    cell.setCellValue(v == null ? "" : v);
    cell.setCellStyle(st);
  }

  static void setNum(Row row, int c, double v, CellStyle st) {
    Cell cell = row.createCell(c);
    cell.setCellValue(v);
    cell.setCellStyle(st);
  }

  static void setCached(Cell cell, double value) {
    try {
      if (cell instanceof org.apache.poi.xssf.usermodel.XSSFCell) {
        org.apache.poi.xssf.usermodel.XSSFCell xc = (org.apache.poi.xssf.usermodel.XSSFCell) cell;
        org.openxmlformats.schemas.spreadsheetml.x2006.main.CTCell ct = xc.getCTCell();
        ct.setT(org.openxmlformats.schemas.spreadsheetml.x2006.main.STCellType.N);
        ct.setV(Double.toString(value));
      }
    } catch (Exception e) {
    }
  }

  static void setInt(Row row, int c, int v, CellStyle st) {
    Cell cell = row.createCell(c);
    cell.setCellValue(v);
    cell.setCellStyle(st);
  }

  static void setDate(Row row, int c, LocalDate v, CellStyle st) {
    Cell cell = row.createCell(c);
    // Preserve o tipo de data para que o Excel possa filtrar por mês e ano.
    cell.setCellValue(v);
    cell.setCellStyle(st);
  }

  static void setFormula(Row row, int c, String f, CellStyle st, double cached) {
    Cell cell = row.createCell(c);
    cell.setCellFormula(f);
    cell.setCellStyle(st);
    setCached(cell, cached);
  }

  static String br(double v) {
    NumberFormat nf = NumberFormat.getInstance(new Locale("pt", "BR"));
    nf.setMinimumFractionDigits(2);
    nf.setMaximumFractionDigits(2);
    nf.setGroupingUsed(true);
    return nf.format(v);
  }

  static boolean bloqueado(String caminho) {
    File f = new File(caminho);
    if (!f.exists()) return false;
    try (RandomAccessFile raf = new RandomAccessFile(f, "rw")) {
      return false;
    } catch (Exception e) {
      return true;
    }
  }

  static Row ensureRow(Sheet s, int i) {
    Row r = s.getRow(i);
    if (r == null) r = s.createRow(i);
    return r;
  }

  static void merge(Sheet s, int r1, int c1, int r2, int c2, String v, CellStyle st) {
    if (r1 != r2 || c1 != c2) s.addMergedRegion(new CellRangeAddress(r1, r2, c1, c2));
    Row row = s.getRow(r1);
    if (row == null) row = s.createRow(r1);
    Cell cell = row.createCell(c1);
    cell.setCellValue(v == null ? "" : v);
    cell.setCellStyle(st);
  }

  static String colName(int c) {
    StringBuilder sb = new StringBuilder();
    while (c > 0) {
      int r = (c - 1) % 26;
      sb.insert(0, (char) ('A' + r));
      c = (c - 1) / 26;
    }
    return sb.toString();
  }

  static String semanaDaPasta(String pasta) {
    if (pasta == null) return "-";
    Matcher m =
        Pattern.compile("semana\\s*0?(\\d{1,2})\\s*[-_ ]?\\s*(\\d{4})", Pattern.CASE_INSENSITIVE)
            .matcher(pasta);
    if (m.find()) return String.format("%02d-%s", Integer.parseInt(m.group(1)), m.group(2));
    return "-";
  }

  static String dataIso(LocalDate d) {
    return String.format(
        "%02d-%d", d.get(java.time.temporal.IsoFields.WEEK_OF_WEEK_BASED_YEAR), d.getYear());
  }

  static double round(double v, int p) {
    double f = Math.pow(10, p);
    return Math.round(v * f) / f;
  }

  static final java.util.IdentityHashMap<CellStyle, CellStyle> ALT_STYLES =
      new java.util.IdentityHashMap<>();

  static void bandRows(XSSFSheet ws, int r1, int r2) {
    try {
      for (int r = r1; r <= r2; r++) {
        if (((r - r1) % 2) == 0) continue;
        Row row = ws.getRow(r);
        if (row == null) continue;
        for (Cell cell : row) {
          CellStyle old = cell.getCellStyle();
          CellStyle ns = ALT_STYLES.get(old);
          if (ns == null) {
            ns = ws.getWorkbook().createCellStyle();
            ns.cloneStyleFrom(old);
            ns.setFillForegroundColor(color(ALT));
            ns.setFillPattern(FillPatternType.SOLID_FOREGROUND);
            ALT_STYLES.put(old, ns);
          }
          cell.setCellStyle(ns);
        }
      }
    } catch (Exception e) {
      System.err.println("bandRows: " + e);
    }
  }

  static void dataBar(XSSFSheet ws, int r1, int r2, int col, String hex) {
    try {
      if (r2 < r1) return;
      SheetConditionalFormatting scf = ws.getSheetConditionalFormatting();
      XSSFConditionalFormattingRule rule =
          ((XSSFSheetConditionalFormatting) scf).createConditionalFormattingRule(color(hex));
      scf.addConditionalFormatting(
          new CellRangeAddress[] {new CellRangeAddress(r1, r2, col, col)}, rule);
    } catch (Exception e) {
      System.err.println("dataBar: " + e);
    }
  }

  static void barColor(XSSFChart ch, String hex) {
    try {
      org.openxmlformats.schemas.drawingml.x2006.chart.CTBarSer cs =
          ch.getCTChart().getPlotArea().getBarChartArray(0).getSerArray(0);
      org.openxmlformats.schemas.drawingml.x2006.main.CTShapeProperties sp =
          cs.isSetSpPr() ? cs.getSpPr() : cs.addNewSpPr();
      java.awt.Color c = java.awt.Color.decode("#" + hex);
      sp.addNewSolidFill()
          .addNewSrgbClr()
          .setVal(new byte[] {(byte) c.getRed(), (byte) c.getGreen(), (byte) c.getBlue()});
      byte[] white = new byte[] {(byte) 0xFF, (byte) 0xFF, (byte) 0xFF};
      org.openxmlformats.schemas.drawingml.x2006.main.CTLineProperties ln =
          sp.isSetLn() ? sp.getLn() : sp.addNewLn();
      ln.addNewSolidFill().addNewSrgbClr().setVal(white);
    } catch (Exception e) {
      System.err.println("barColor: " + e);
    }
  }

  static void lineColor(XSSFChart ch, String hex, double widthPt) {
    try {
      org.openxmlformats.schemas.drawingml.x2006.chart.CTLineSer ls =
          ch.getCTChart().getPlotArea().getLineChartArray(0).getSerArray(0);
      org.openxmlformats.schemas.drawingml.x2006.main.CTShapeProperties sp =
          ls.isSetSpPr() ? ls.getSpPr() : ls.addNewSpPr();
      java.awt.Color c = java.awt.Color.decode("#" + hex);
      org.openxmlformats.schemas.drawingml.x2006.main.CTLineProperties ln =
          sp.isSetLn() ? sp.getLn() : sp.addNewLn();
      ln.setW((int) Math.round(widthPt * 12700));
      ln.addNewSolidFill()
          .addNewSrgbClr()
          .setVal(new byte[] {(byte) c.getRed(), (byte) c.getGreen(), (byte) c.getBlue()});
    } catch (Exception e) {
      System.err.println("lineColor: " + e);
    }
  }

  static void cfFormula(
      XSSFSheet ws, CellRangeAddress rng, String formula, String bgHex, String fgHex) {
    try {
      SheetConditionalFormatting scf = ws.getSheetConditionalFormatting();
      ConditionalFormattingRule r = scf.createConditionalFormattingRule(formula);
      XSSFPatternFormatting pf = (XSSFPatternFormatting) r.createPatternFormatting();
      pf.setFillForegroundColor(color(bgHex));
      pf.setFillPattern(FillPatternType.SOLID_FOREGROUND.getCode());
      XSSFFontFormatting ff = (XSSFFontFormatting) r.createFontFormatting();
      ff.setFontColor(color(fgHex));
      scf.addConditionalFormatting(new CellRangeAddress[] {rng}, r);
    } catch (Exception e) {
      System.err.println("cfFormula: " + e);
    }
  }

  static void chartTitle(XSSFChart ch, String hex) {
    try {
      org.openxmlformats.schemas.drawingml.x2006.chart.CTTitle t = ch.getCTChart().getTitle();
      if (t == null || !t.isSetTx() || !t.getTx().isSetRich()) return;
      java.awt.Color c = java.awt.Color.decode("#" + hex);
      for (org.openxmlformats.schemas.drawingml.x2006.main.CTTextParagraph p :
          t.getTx().getRich().getPList()) {
        for (org.openxmlformats.schemas.drawingml.x2006.main.CTRegularTextRun r : p.getRList()) {
          org.openxmlformats.schemas.drawingml.x2006.main.CTTextCharacterProperties rPr =
              r.isSetRPr() ? r.getRPr() : r.addNewRPr();
          rPr.setSz(1200);
          rPr.setB(true);
          if (!rPr.isSetSolidFill()) {
            org.openxmlformats.schemas.drawingml.x2006.main.CTSolidColorFillProperties f =
                rPr.addNewSolidFill();
            f.addNewSrgbClr()
                .setVal(new byte[] {(byte) c.getRed(), (byte) c.getGreen(), (byte) c.getBlue()});
          }
        }
      }
    } catch (Exception e) {
      System.err.println("chartTitle: " + e);
    }
  }

  static byte[] rgb(String hex) {
    java.awt.Color c = java.awt.Color.decode("#" + hex);
    return new byte[] {(byte) c.getRed(), (byte) c.getGreen(), (byte) c.getBlue()};
  }

  static void cleanChart(XSSFChart ch) {
    try {
      org.openxmlformats.schemas.drawingml.x2006.chart.CTChartSpace cs = ch.getCTChartSpace();
      if (!cs.isSetSpPr()) cs.addNewSpPr();
      org.openxmlformats.schemas.drawingml.x2006.main.CTShapeProperties sp = cs.getSpPr();
      if (!sp.isSetNoFill() && !sp.isSetSolidFill()) sp.addNewNoFill();
      org.openxmlformats.schemas.drawingml.x2006.main.CTLineProperties ln =
          sp.isSetLn() ? sp.getLn() : sp.addNewLn();
      if (!ln.isSetNoFill()) ln.addNewNoFill();
      if (!cs.isSetRoundedCorners()) cs.addNewRoundedCorners().setVal(false);
      org.openxmlformats.schemas.drawingml.x2006.chart.CTPlotArea pa =
          ch.getCTChart().getPlotArea();
      if (!pa.isSetSpPr()) pa.addNewSpPr();
      org.openxmlformats.schemas.drawingml.x2006.main.CTShapeProperties psp = pa.getSpPr();
      if (!psp.isSetNoFill() && !psp.isSetSolidFill()) psp.addNewNoFill();
      org.openxmlformats.schemas.drawingml.x2006.main.CTLineProperties pln =
          psp.isSetLn() ? psp.getLn() : psp.addNewLn();
      if (!pln.isSetNoFill()) pln.addNewNoFill();
      // plotar tambem os dados em colunas ocultas (necessario para a rosca)
      org.openxmlformats.schemas.drawingml.x2006.chart.CTChart ct = ch.getCTChart();
      if (ct.isSetPlotVisOnly()) ct.getPlotVisOnly().setVal(false);
      else ct.addNewPlotVisOnly().setVal(false);
    } catch (Exception e) {
      System.err.println("cleanChart: " + e);
    }
  }

  static void noLine(org.openxmlformats.schemas.drawingml.x2006.main.CTShapeProperties sp) {
    org.openxmlformats.schemas.drawingml.x2006.main.CTLineProperties ln =
        sp.isSetLn() ? sp.getLn() : sp.addNewLn();
    if (!ln.isSetNoFill()) ln.addNewNoFill();
  }

  static void styleAxes(XSSFChart ch, boolean bar) {
    try {
      org.openxmlformats.schemas.drawingml.x2006.chart.CTPlotArea pa =
          ch.getCTChart().getPlotArea();
      for (org.openxmlformats.schemas.drawingml.x2006.chart.CTCatAx ax : pa.getCatAxArray()) {
        org.openxmlformats.schemas.drawingml.x2006.main.CTShapeProperties sp =
            ax.isSetSpPr() ? ax.getSpPr() : ax.addNewSpPr();
        noLine(sp);
      }
      for (org.openxmlformats.schemas.drawingml.x2006.chart.CTValAx ax : pa.getValAxArray()) {
        org.openxmlformats.schemas.drawingml.x2006.main.CTShapeProperties sp =
            ax.isSetSpPr() ? ax.getSpPr() : ax.addNewSpPr();
        noLine(sp);
        if (!ax.isSetMajorGridlines()) ax.addNewMajorGridlines();
        org.openxmlformats.schemas.drawingml.x2006.chart.CTChartLines mg = ax.getMajorGridlines();
        org.openxmlformats.schemas.drawingml.x2006.main.CTShapeProperties msp =
            mg.isSetSpPr() ? mg.getSpPr() : mg.addNewSpPr();
        org.openxmlformats.schemas.drawingml.x2006.main.CTLineProperties ln =
            msp.isSetLn() ? msp.getLn() : msp.addNewLn();
        if (!ln.isSetSolidFill()) ln.addNewSolidFill().addNewSrgbClr().setVal(rgb("E7E6E6"));
        if (!ln.isSetW()) ln.setW(9525);
      }
    } catch (Exception e) {
      System.err.println("styleAxes: " + e);
    }
  }

  // barras horizontais: categorias a esquerda (maior no topo) e eixo de valores no topo, igual ao
  // Python
  static void hbarAxes(XSSFChart ch, boolean reverse) {
    try {
      org.openxmlformats.schemas.drawingml.x2006.chart.CTPlotArea pa =
          ch.getCTChart().getPlotArea();
      if (pa.sizeOfCatAxArray() > 0) {
        org.openxmlformats.schemas.drawingml.x2006.chart.CTCatAx ca = pa.getCatAxArray(0);
        if (ca.getAxPos() == null)
          ca.addNewAxPos().setVal(org.openxmlformats.schemas.drawingml.x2006.chart.STAxPos.L);
        else ca.getAxPos().setVal(org.openxmlformats.schemas.drawingml.x2006.chart.STAxPos.L);
        if (reverse) {
          org.openxmlformats.schemas.drawingml.x2006.chart.CTScaling sc = ca.getScaling();
          if (sc == null) sc = ca.addNewScaling();
          if (!sc.isSetOrientation()) sc.addNewOrientation();
          sc.getOrientation()
              .setVal(org.openxmlformats.schemas.drawingml.x2006.chart.STOrientation.MAX_MIN);
        }
      }
      if (pa.sizeOfValAxArray() > 0) {
        org.openxmlformats.schemas.drawingml.x2006.chart.CTValAx va = pa.getValAxArray(0);
        org.openxmlformats.schemas.drawingml.x2006.chart.STAxPos.Enum vp =
            reverse
                ? org.openxmlformats.schemas.drawingml.x2006.chart.STAxPos.T
                : org.openxmlformats.schemas.drawingml.x2006.chart.STAxPos.B;
        if (va.getAxPos() == null) va.addNewAxPos().setVal(vp);
        else va.getAxPos().setVal(vp);
      }
    } catch (Exception e) {
      System.err.println("hbarAxes: " + e);
    }
  }

  static void lineMarker(XSSFChart ch, String hex) {
    try {
      org.openxmlformats.schemas.drawingml.x2006.chart.CTLineSer ls =
          ch.getCTChart().getPlotArea().getLineChartArray(0).getSerArray(0);
      if (!ls.isSetMarker()) return;
      org.openxmlformats.schemas.drawingml.x2006.chart.CTMarker mk = ls.getMarker();
      org.openxmlformats.schemas.drawingml.x2006.main.CTShapeProperties sp =
          mk.isSetSpPr() ? mk.getSpPr() : mk.addNewSpPr();
      if (!sp.isSetSolidFill()) sp.addNewSolidFill().addNewSrgbClr().setVal(rgb(hex));
      org.openxmlformats.schemas.drawingml.x2006.main.CTLineProperties ln =
          sp.isSetLn() ? sp.getLn() : sp.addNewLn();
      if (!ln.isSetSolidFill()) ln.addNewSolidFill().addNewSrgbClr().setVal(rgb(WHITE));
    } catch (Exception e) {
      System.err.println("lineMarker: " + e);
    }
  }

  static void chartLabels(
      XSSFChart ch,
      String kind,
      boolean showVal,
      boolean showPct,
      String numFmt,
      String pos,
      String colorHex,
      int size,
      boolean bold) {
    try {
      org.openxmlformats.schemas.drawingml.x2006.chart.CTDLbls dl = null;
      if ("bar".equals(kind))
        dl = ch.getCTChart().getPlotArea().getBarChartArray(0).getSerArray(0).addNewDLbls();
      else if ("line".equals(kind))
        dl = ch.getCTChart().getPlotArea().getLineChartArray(0).getSerArray(0).addNewDLbls();
      else if ("doughnut".equals(kind))
        dl = ch.getCTChart().getPlotArea().getDoughnutChartArray(0).getSerArray(0).addNewDLbls();
      if (dl == null) return;
      if (numFmt != null) {
        org.openxmlformats.schemas.drawingml.x2006.chart.CTNumFmt nf = dl.addNewNumFmt();
        nf.setFormatCode(numFmt);
        nf.setSourceLinked(false);
      }
      if (colorHex != null) {
        org.openxmlformats.schemas.drawingml.x2006.main.CTTextBody tb = dl.addNewTxPr();
        tb.addNewBodyPr();
        tb.addNewLstStyle();
        org.openxmlformats.schemas.drawingml.x2006.main.CTTextParagraph p = tb.addNewP();
        org.openxmlformats.schemas.drawingml.x2006.main.CTTextParagraphProperties ppr =
            p.addNewPPr();
        org.openxmlformats.schemas.drawingml.x2006.main.CTTextCharacterProperties rpr =
            ppr.addNewDefRPr();
        rpr.setSz(size * 100);
        rpr.setB(bold);
        rpr.addNewSolidFill().addNewSrgbClr().setVal(rgb(colorHex));
        p.addNewEndParaRPr().setLang("pt-BR");
      }
      if (pos != null)
        dl.addNewDLblPos()
            .setVal(org.openxmlformats.schemas.drawingml.x2006.chart.STDLblPos.Enum.forString(pos));
      dl.addNewShowLegendKey().setVal(false);
      dl.addNewShowVal().setVal(showVal);
      dl.addNewShowCatName().setVal(false);
      dl.addNewShowSerName().setVal(false);
      dl.addNewShowPercent().setVal(showPct);
      dl.addNewShowBubbleSize().setVal(false);
    } catch (Exception e) {
      System.err.println("chartLabels: " + e);
    }
  }

  static void chartLabels(XSSFChart ch, String kind, boolean showVal, boolean showPct) {
    chartLabels(ch, kind, showVal, showPct, null, null, null, 9, false);
  }

  static void doughnutColors(XSSFChart ch, String[] hexes) {
    try {
      org.openxmlformats.schemas.drawingml.x2006.chart.CTPieSer ps =
          ch.getCTChart().getPlotArea().getDoughnutChartArray(0).getSerArray(0);
      for (int i = 0; i < hexes.length; i++) {
        org.openxmlformats.schemas.drawingml.x2006.chart.CTDPt pt = ps.addNewDPt();
        pt.addNewIdx().setVal(i);
        org.openxmlformats.schemas.drawingml.x2006.main.CTShapeProperties sp = pt.addNewSpPr();
        java.awt.Color c = java.awt.Color.decode("#" + hexes[i]);
        sp.addNewSolidFill()
            .addNewSrgbClr()
            .setVal(new byte[] {(byte) c.getRed(), (byte) c.getGreen(), (byte) c.getBlue()});
        sp.addNewLn()
            .addNewSolidFill()
            .addNewSrgbClr()
            .setVal(new byte[] {(byte) 0xFF, (byte) 0xFF, (byte) 0xFF});
      }
    } catch (Exception e) {
      System.err.println("doughnutColors: " + e);
    }
  }

  static CellStyle style(
      Workbook wb,
      boolean bold,
      int size,
      String fg,
      String bg,
      String align,
      String border,
      boolean wrap) {
    CellStyle st = wb.createCellStyle();
    XSSFFont f = (XSSFFont) wb.createFont();
    f.setFontName("Calibri");
    f.setFontHeightInPoints((short) size);
    f.setBold(bold);
    if (fg != null) f.setColor(color(fg));
    st.setFont(f);
    if (bg != null) {
      st.setFillForegroundColor(color(bg));
      st.setFillPattern(FillPatternType.SOLID_FOREGROUND);
    }
    if ("left".equals(align)) st.setAlignment(HorizontalAlignment.LEFT);
    else if ("center".equals(align)) st.setAlignment(HorizontalAlignment.CENTER);
    else if ("right".equals(align)) st.setAlignment(HorizontalAlignment.RIGHT);
    if (border != null) {
      BorderStyle bs = BorderStyle.THIN;
      st.setBorderTop(bs);
      st.setBorderBottom(bs);
      st.setBorderLeft(bs);
      st.setBorderRight(bs);
    }
    st.setWrapText(wrap);
    st.setVerticalAlignment(VerticalAlignment.CENTER);
    return st;
  }

  static CellStyle numStyle(Workbook wb, boolean bold, String bg, String border) {
    return numStyleFg(wb, bold, null, bg, border);
  }

  static CellStyle pctStyle(Workbook wb, boolean bold, String bg, String border) {
    return pctStyleFg(wb, bold, null, bg, border);
  }

  static CellStyle intStyle(Workbook wb, boolean bold, String bg, String border) {
    return intStyleFg(wb, bold, null, bg, border);
  }

  static CellStyle numStyleFg(Workbook wb, boolean bold, String fg, String bg, String border) {
    CellStyle st = style(wb, bold, 10, fg, bg, "right", border, false);
    st.setDataFormat(wb.createDataFormat().getFormat("#,##0.00"));
    return st;
  }

  static CellStyle pctStyleFg(Workbook wb, boolean bold, String fg, String bg, String border) {
    CellStyle st = style(wb, bold, 10, fg, bg, "center", border, false);
    st.setDataFormat(wb.createDataFormat().getFormat("0.0%"));
    return st;
  }

  static CellStyle intStyleFg(Workbook wb, boolean bold, String fg, String bg, String border) {
    CellStyle st = style(wb, bold, 10, fg, bg, "center", border, false);
    st.setDataFormat(wb.createDataFormat().getFormat("#,##0"));
    return st;
  }

  static CellStyle dateStyle(Workbook wb, String bg, String border) {
    CellStyle st = style(wb, false, 10, null, bg, "center", border, false);
    st.setDataFormat(wb.createDataFormat().getFormat("dd/mm/yyyy"));
    return st;
  }

  static XSSFColor color(String hex) {
    return new XSSFColor(java.awt.Color.decode("#" + hex), null);
  }
}
