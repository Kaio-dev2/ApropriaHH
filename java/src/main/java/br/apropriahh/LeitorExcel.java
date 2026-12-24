package br.apropriahh;

import br.apropriahh.Relatorio.*;
import java.io.*;
import java.nio.file.*;
import java.nio.file.attribute.BasicFileAttributes;
import java.text.Normalizer;
import java.time.LocalDate;
import java.util.*;
import java.util.regex.*;
import java.util.zip.*;
import javax.xml.stream.*;

/** Lê os valores salvos no XLSX, sem precisar iniciar o Excel. */
final class LeitorExcel {
  static final Pattern RE_DATA = Pattern.compile("(\\d{2})[-.](\\d{2})[-.](\\d{2,4})");

  // ---- helpers leitura ----
  static void varrerPasta(Path base, Path raiz, LocalDate d0, LocalDate d1, List<Item> achados) {
    try {
      Files.walkFileTree(
          base,
          new SimpleFileVisitor<Path>() {
            @Override
            public FileVisitResult preVisitDirectory(Path dir, BasicFileAttributes attrs) {
              // Cada subpasta imediata já tem sua própria tarefa de leitura.
              if (base.equals(raiz) && !dir.equals(base)) return FileVisitResult.SKIP_SUBTREE;
              Path nomeDir = dir.getFileName();
              if (!dir.equals(base) && nomeDir != null && nomeDir.toString().startsWith("."))
                return FileVisitResult.SKIP_SUBTREE;
              return FileVisitResult.CONTINUE;
            }

            @Override
            public FileVisitResult visitFile(Path p, BasicFileAttributes attrs) {
              try {
                String nome = p.getFileName().toString();
                if (!nome.toLowerCase(Locale.ROOT).endsWith(".xlsx"))
                  return FileVisitResult.CONTINUE;
                if (nome.startsWith("~$")) return FileVisitResult.CONTINUE;
                LocalDate dn = extrairData(nome);
                if (dn == null || dn.isBefore(d0) || dn.isAfter(d1))
                  return FileVisitResult.CONTINUE;
                Item it = new Item();
                it.caminho = p.toString();
                Path rel = raiz.relativize(p);
                it.rel = rel.toString();
                Path pai = rel.getParent();
                it.pasta = pai == null ? "" : pai.toString();
                it.arquivo = nome;
                it.cliNome = rotuloArquivo(nome);
                it.dataNome = dn;
                try {
                  it.mtime = attrs.lastModifiedTime().toMillis();
                } catch (Exception e) {
                  it.mtime = 0;
                }
                achados.add(it);
              } catch (Exception e) {
              }
              return FileVisitResult.CONTINUE;
            }

            @Override
            public FileVisitResult visitFileFailed(Path file, IOException exc) {
              return FileVisitResult.CONTINUE;
            }
          });
    } catch (Exception e) {
      System.err.println("varredura " + base + ": " + e.getMessage());
    }
  }

  static LocalDate extrairData(String nome) {
    Matcher m = RE_DATA.matcher(nome);
    if (!m.find()) return null;
    int d = Integer.parseInt(m.group(1));
    int mo = Integer.parseInt(m.group(2));
    int y = Integer.parseInt(m.group(3));
    if (y < 100) y += 2000;
    try {
      return LocalDate.of(y, mo, d);
    } catch (Exception e) {
      return null;
    }
  }

  static String rotuloArquivo(String nome) {
    Matcher m = RE_DATA.matcher(nome);
    String base = m.find() ? nome.substring(0, m.start()) : nome.replaceFirst("\\.[^.]+$", "");
    base = base.trim().replaceAll("[ .\\-_]+$", "").replaceAll("^[ .\\-_]+", "");
    if (base.isEmpty()) base = nome.replaceFirst("\\.[^.]+$", "");
    return base;
  }

  static String semAcento(String s) {
    if (s == null) return "";
    String n = Normalizer.normalize(s, Normalizer.Form.NFD);
    return Normalizer.normalize(n.replaceAll("\\p{M}", ""), Normalizer.Form.NFC);
  }

  static String texto(Object v) {
    if (v == null) return "";
    if (v instanceof Boolean) return ((Boolean) v) ? "TRUE" : "FALSE";
    if (v instanceof Number) {
      double d = ((Number) v).doubleValue();
      if (d == Math.floor(d) && !Double.isInfinite(d)) return String.valueOf((long) d);
    }
    return String.valueOf(v).trim();
  }

  static double numero(Object v) {
    if (v == null) return 0;
    if (v instanceof Number) return ((Number) v).doubleValue();
    String s = String.valueOf(v).trim().replace(",", ".");
    try {
      return Double.parseDouble(s);
    } catch (Exception e) {
      return 0;
    }
  }

  static String normalizaOt(Object v) {
    String s = texto(v).trim();
    while (s.endsWith(".") || s.endsWith(" ")) s = s.substring(0, s.length() - 1).trim();
    if (s.endsWith(".0")) s = s.substring(0, s.length() - 2);
    if (s.isEmpty()) return "N/A";
    return s;
  }

  // Localize a aba pelo relacionamento. A posição dela pode variar em cada arquivo.
  static Res lerXml(Item it) throws Exception {
    try (ZipFile z = new ZipFile(it.caminho)) {
      String wbx = readEntry(z, "xl/workbook.xml");
      String rels = readEntry(z, "xl/_rels/workbook.xml.rels");
      Matcher mRid = Pattern.compile("<(?:[a-zA-Z0-9_]+:)?sheet\\b[^>]*>").matcher(wbx);
      String rid = null;
      while (mRid.find()) {
        String tag = mRid.group();
        Matcher nm = Pattern.compile("\\bname=\"([^\"]*)\"").matcher(tag);
        if (nm.find() && nm.group(1).equals("Dados")) {
          Matcher rr = Pattern.compile("\\br:id=\"([^\"]*)\"").matcher(tag);
          if (rr.find()) rid = rr.group(1);
          break;
        }
      }
      if (rid == null) throw new Exception("aba Dados nao encontrada");
      Matcher mRel = Pattern.compile("<Relationship\\b[^>]*>").matcher(rels);
      String tgt = null;
      while (mRel.find()) {
        String tag = mRel.group();
        if (tag.contains("Id=\"" + rid + "\"")) {
          Matcher tt = Pattern.compile("\\bTarget=\"([^\"]*)\"").matcher(tag);
          if (tt.find()) tgt = tt.group(1);
          break;
        }
      }
      if (tgt == null) throw new Exception("aba Dados nao encontrada");
      tgt = tgt.replaceFirst("^/", "");
      if (!tgt.startsWith("xl/")) tgt = "xl/" + tgt;

      List<String> shared = new ArrayList<>();
      ZipEntry ssEntry = z.getEntry("xl/sharedStrings.xml");
      if (ssEntry != null) {
        XMLInputFactory f = fabricaXml();
        XMLStreamReader r = f.createXMLStreamReader(z.getInputStream(ssEntry));
        StringBuilder cur = new StringBuilder();
        boolean inSi = false, inT = false;
        while (r.hasNext()) {
          int ev = r.next();
          if (ev == XMLStreamConstants.START_ELEMENT) {
            if (r.getLocalName().equals("si")) {
              inSi = true;
              cur = new StringBuilder();
            } else if (inSi && r.getLocalName().equals("t")) {
              inT = true;
            }
          } else if (ev == XMLStreamConstants.CHARACTERS || ev == XMLStreamConstants.CDATA) {
            if (inSi && inT) cur.append(r.getText());
          } else if (ev == XMLStreamConstants.END_ELEMENT) {
            if (r.getLocalName().equals("t")) inT = false;
            else if (r.getLocalName().equals("si")) {
              shared.add(cur.toString());
              inSi = false;
            }
          }
        }
        r.close();
      }

      ZipEntry sheetEntry = z.getEntry(tgt);
      Map<Integer, Map<Integer, Object>> rows = lerAbaRapida(z.getInputStream(sheetEntry), shared);

      int maxr = 0;
      for (int k : rows.keySet()) if (k > maxr) maxr = k;

      java.util.function.BiFunction<Integer, Integer, Object> cel =
          (rr, i) -> {
            Map<Integer, Object> d = rows.get(rr);
            if (d == null) return null;
            return d.get(i);
          };

      Object g1 = cel.apply(1, 6);
      Object g2 = cel.apply(2, 6);
      String setor = texto(g2).toUpperCase(Locale.ROOT);
      if (setor.isEmpty()) setor = it.cliNome.toUpperCase(Locale.ROOT);

      LocalDate g1Data = null;
      if (g1 instanceof Number) {
        double gd = ((Number) g1).doubleValue();
        if (gd >= 20000 && gd <= 80000) {
          LocalDate base =
              wbx.contains("date1904=\"1\"")
                  ? LocalDate.of(1904, 1, 1)
                  : LocalDate.of(1899, 12, 30);
          try {
            g1Data = base.plusDays((long) gd);
          } catch (Exception e) {
          }
        }
      }

      List<Linha> linhas = new ArrayList<>();
      for (int rn = 4; rn <= maxr; rn++) {
        Map<Integer, Object> rr = rows.get(rn);
        if (rr == null) continue;
        String nome = texto(rr.get(0));
        if (nome.isEmpty() || nome.equals("0")) continue;
        String cdo = texto(rr.get(3));
        String ot = normalizaOt(rr.get(2));
        String desc = texto(rr.get(4));
        if (desc.equals("0")) desc = "";
        double hhn = numero(rr.get(5));
        double hhe = numero(rr.get(6));
        String status = Classificador.classificar(cdo, desc);
        Linha l = new Linha();
        l.setor = setor;
        l.data = it.dataNome;
        l.arquivo = it.arquivo;
        l.pasta = it.pasta;
        l.nome = nome;
        l.matr = texto(rr.get(1));
        l.ot = ot;
        l.cdo = cdo.isEmpty() ? "(sem CDO)" : cdo;
        l.desc = desc;
        l.hhn = hhn;
        l.hhe = hhe;
        l.status = status;
        linhas.add(l);
      }

      Res res = new Res();
      res.data = it.dataNome;
      res.setor = setor;
      res.g1Data = g1Data;
      res.linhas = linhas;
      return res;
    }
  }

  // O prefixo XML varia entre geradores de XLSX. getLocalName aceita tanto c como x:c.
  // A referência da célula preserva a posição quando o Excel omite colunas vazias.
  static Map<Integer, Map<Integer, Object>> lerAbaRapida(InputStream in, List<String> shared)
      throws Exception {
    Map<Integer, Map<Integer, Object>> linhas = new HashMap<>();
    try (in) {
      XMLStreamReader xml = fabricaXml().createXMLStreamReader(in);
      try {
        while (xml.hasNext()) {
          if (xml.next() != XMLStreamConstants.START_ELEMENT || !xml.getLocalName().equals("c"))
            continue;
          String ref = xml.getAttributeValue(null, "r");
          if (ref == null
              || ref.length() < 2
              || ref.charAt(0) < 'A'
              || ref.charAt(0) > 'G'
              || !Character.isDigit(ref.charAt(1))) {
            skipElement(xml);
            continue;
          }
          int linha = Integer.parseInt(ref.substring(1));
          Object valor = readCell(xml, xml.getAttributeValue(null, "t"), shared);
          linhas.computeIfAbsent(linha, k -> new HashMap<>()).put(ref.charAt(0) - 'A', valor);
        }
      } finally {
        xml.close();
      }
    }
    return linhas;
  }

  static XMLInputFactory fabricaXml() {
    XMLInputFactory parser = XMLInputFactory.newFactory();
    parser.setProperty(XMLInputFactory.SUPPORT_DTD, false);
    parser.setProperty(XMLInputFactory.IS_SUPPORTING_EXTERNAL_ENTITIES, false);
    return parser;
  }

  static Object readCell(XMLStreamReader r, String t, List<String> shared) throws Exception {
    StringBuilder text = new StringBuilder();
    boolean inV = false, inT = false;
    int depth = 1;
    while (r.hasNext() && depth > 0) {
      int ev = r.next();
      if (ev == XMLStreamConstants.START_ELEMENT) {
        depth++;
        if (r.getLocalName().equals("v")) inV = true;
        else if (r.getLocalName().equals("t")) inT = true;
      } else if (ev == XMLStreamConstants.CHARACTERS || ev == XMLStreamConstants.CDATA) {
        if (inV || inT) text.append(r.getText());
      } else if (ev == XMLStreamConstants.END_ELEMENT) {
        if (r.getLocalName().equals("v")) inV = false;
        else if (r.getLocalName().equals("t")) inT = false;
        depth--;
        if (depth == 0) break;
      }
    }
    String raw = text.toString();
    if (t == null) t = "";
    if (t.equals("s")) {
      try {
        int idx = Integer.parseInt(raw.trim());
        return (idx >= 0 && idx < shared.size()) ? shared.get(idx) : null;
      } catch (Exception e) {
        return null;
      }
    } else if (t.equals("inlineStr") || t.equals("str")) {
      return raw;
    } else if (t.equals("b")) {
      return raw.trim().equals("1");
    } else if (t.equals("e")) {
      return raw;
    } else {
      if (raw.trim().isEmpty()) return null;
      try {
        return Double.parseDouble(raw.trim().replace(",", "."));
      } catch (Exception e) {
        return raw;
      }
    }
  }

  static void skipElement(XMLStreamReader r) throws Exception {
    int depth = 1;
    while (r.hasNext() && depth > 0) {
      int ev = r.next();
      if (ev == XMLStreamConstants.START_ELEMENT) depth++;
      else if (ev == XMLStreamConstants.END_ELEMENT) depth--;
    }
  }

  static String readEntry(ZipFile z, String name) throws Exception {
    ZipEntry e = z.getEntry(name);
    if (e == null) throw new Exception("entry not found: " + name);
    InputStream is = z.getInputStream(e);
    ByteArrayOutputStream baos = new ByteArrayOutputStream();
    byte[] buf = new byte[8192];
    int n;
    while ((n = is.read(buf)) != -1) baos.write(buf, 0, n);
    is.close();
    return baos.toString("UTF-8");
  }
}
