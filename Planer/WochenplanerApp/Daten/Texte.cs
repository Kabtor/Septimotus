// =====================================================================
//  Texte.cs – kleine Text-Helfer an einer Stelle
// =====================================================================
//  1.427 (Aufräumen C5): ErsteZeile stand vorher fünfmal fast gleich in
//  verschiedenen Dateien. VBA-Vergleich: eine Public Function in einem
//  Modul statt derselben Private Function in jedem Formular.
// =====================================================================

namespace Wochenplaner.Daten;

public static class Texte
{
    /// <summary>Nur die erste Zeile eines mehrzeiligen Texts, ohne Leerzeichen am Rand (null bleibt null).</summary>
    public static string? ErsteZeile(string? text) => text?.Split('\n')[0].Trim();
}
