package br.apropriahh;

import java.util.Locale;

/** A ordem das verificações faz parte da regra de negócio usada nas três versões. */
final class Classificador {
  private Classificador() {}

  static String classificar(String cdo, String descricao) {
    if (cdo.contains("-")) return "Apropriada";
    String texto = LeitorExcel.semAcento(cdo + " " + descricao).toUpperCase(Locale.ROOT);
    if (texto.contains("INSS") || texto.contains("FERIA") || texto.contains("FALTA"))
      return "Ausência";
    return "Não apropriada";
  }
}
