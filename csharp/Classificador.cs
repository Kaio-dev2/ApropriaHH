internal static class Classificador
{
    // A descrição só decide a ausência quando o CDO não tem hífen.
    internal static string Classificar(string cdo, string descricao)
    {
        if (cdo.Contains("-")) return "Apropriada";
        string texto = Program.SemAcento(cdo + " " + descricao).ToUpperInvariant();
        if (texto.Contains("INSS") || texto.Contains("FERIA") || texto.Contains("FALTA"))
            return "Ausência";
        return "Não apropriada";
    }
}
