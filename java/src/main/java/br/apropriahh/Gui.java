package br.apropriahh;

import java.awt.Color;
import java.awt.GradientPaint;
import java.awt.Graphics2D;
import java.awt.Image;
import java.awt.RenderingHints;
import java.awt.image.BufferedImage;

/**
 * Ponto de entrada do app Java. - sem argumentos: janela moderna em JavaFX (preto e verde) -
 * --classico: janela classica em Swing (Metal) - --swing: janela Swing moderna (Nimbus) -
 * --fx-classico: janela JavaFX classica - outros argumentos: gerador por linha de comando
 * (Relatorio)
 */
public class Gui {
  // paleta compartilhada com a janela classica (Swing)
  static final Color NAVY = new Color(0x1F3864),
      BLUE = new Color(0x2E75B6),
      LBLUE = new Color(0xDDEBF7),
      TEAL = new Color(0x31859C),
      GREEN = new Color(0x548235),
      ORANGE = new Color(0xC55A11),
      GRAY = new Color(0x595959),
      BG = new Color(0xF4F7FB),
      CARD = Color.WHITE,
      BORDER = new Color(0xD5DEEA),
      DARK = new Color(0x1F2937),
      MUTED = new Color(0x6B7280);

  static final String RAIZ_PADRAO = "exemplos";

  // O pacote de demonstração abre no mês das planilhas que o acompanham.
  static java.time.LocalDate periodoInicial() {
    return new java.io.File(RAIZ_PADRAO, "Aurora/Aurora 08-06-2026.xlsx").isFile()
        ? java.time.LocalDate.of(2026, 6, 1)
        : java.time.LocalDate.now();
  }

  public static void main(String[] args) {
    if (args.length > 0 && "--classico".equals(args[0])) {
      GuiClassico.abrir();
      return;
    }
    if (args.length > 0 && ("--swing".equals(args[0]) || "--swing-moderno".equals(args[0]))) {
      GuiSwingModerno.abrir();
      return;
    }
    if (args.length > 0 && "--fx-classico".equals(args[0])) {
      GuiFxClassico.abrir();
      return;
    }
    if (args.length > 0) {
      try {
        Relatorio.main(args);
      } catch (Exception e) {
        System.err.println("ERRO: " + e);
      }
      return;
    }
    GuiFx.abrir();
  }

  static Image icone(int size) {
    BufferedImage img = new BufferedImage(size, size, BufferedImage.TYPE_INT_ARGB);
    Graphics2D g = img.createGraphics();
    g.setRenderingHint(RenderingHints.KEY_ANTIALIASING, RenderingHints.VALUE_ANTIALIAS_ON);
    GradientPaint gp = new GradientPaint(0, 0, NAVY, size, size, BLUE);
    g.setPaint(gp);
    g.fillRoundRect(0, 0, size, size, (int) (size * 0.28), (int) (size * 0.28));
    int pad = (int) (size * 0.2);
    int baseY = (int) (size * 0.76);
    int[] hs = {(int) (size * 0.20), (int) (size * 0.36), (int) (size * 0.28), (int) (size * 0.46)};
    Color[] cs = {new Color(0x7FB3E3), Color.WHITE, new Color(0x7FB3E3), new Color(0xF4B183)};
    int bw = Math.max(2, (int) (size * 0.11));
    int gap = Math.max(2, (int) (size * 0.06));
    for (int i = 0; i < hs.length; i++) {
      g.setColor(cs[i]);
      int x = pad + i * (bw + gap);
      g.fillRoundRect(x, baseY - hs[i], bw, hs[i], Math.max(2, bw / 2), Math.max(2, bw / 2));
    }
    g.dispose();
    return img;
  }
}
