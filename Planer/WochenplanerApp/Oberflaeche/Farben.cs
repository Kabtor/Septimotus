// =====================================================================
//  Farben.cs – kleine Farb-Rechnungen an einer Stelle
// =====================================================================
//  Vorher stand jede dieser Rechnungen als eigene kleine Funktion in
//  mehreren Dateien (Rahmenfarben, KomplettDesigns, Farbschemata,
//  eigenes Design, My-Planer, Auftragspool). Hier einmal, für alle.
//  VBA-Vergleich: ein Modul "modFarben" mit öffentlichen Funktionen
//  statt derselben Private Function in jedem Formular.
// =====================================================================

using System.Windows.Media;

namespace Wochenplaner.Oberflaeche;

public static class Farben
{
    /// <summary>Farbe aus "#RRGGBB" (oder einem Farbnamen); geht es nicht, die Ersatzfarbe.</summary>
    public static Color Aus(string? text, Color sonst) =>
        (Farbumwandler.Pinsel(text) as SolidColorBrush)?.Color ?? sonst;

    /// <summary>Farbe als "#RRGGBB".</summary>
    public static string Hex(Color c) => $"#{c.R:X2}{c.G:X2}{c.B:X2}";

    /// <summary>
    /// Zwei Farben mischen: anteil 0 = nur a, 1 = nur b. runden = true rundet jeden Kanal,
    /// sonst wird abgeschnitten (so rechneten die meisten Stellen bisher).
    /// </summary>
    public static Color Mischen(Color a, Color b, double anteil, bool runden = false)
    {
        byte M(byte p, byte q) => runden ? (byte)Math.Round(p + (q - p) * anteil) : (byte)(p + (q - p) * anteil);
        return Color.FromRgb(M(a.R, b.R), M(a.G, b.G), M(a.B, b.B));
    }

    /// <summary>Gefühlte Helligkeit 0 (schwarz) bis 255 (weiß), wie das Auge Rot/Grün/Blau gewichtet.</summary>
    public static double Helligkeit(Color c) => Helligkeit((c.R, c.G, c.B));
    public static double Helligkeit((int R, int G, int B) c) => 0.299 * c.R + 0.587 * c.G + 0.114 * c.B;

    /// <summary>Relative Leuchtdichte nach WCAG (0 = schwarz, 1 = weiß).</summary>
    public static double Leuchtdichte(Color c) => Leuchtdichte((c.R, c.G, c.B));
    public static double Leuchtdichte((int R, int G, int B) c)
    {
        static double K(int v) { double x = v / 255.0; return x <= 0.03928 ? x / 12.92 : Math.Pow((x + 0.055) / 1.055, 2.4); }
        return 0.2126 * K(c.R) + 0.7152 * K(c.G) + 0.0722 * K(c.B);
    }

    /// <summary>Kontrastverhältnis zweier Leuchtdichten nach WCAG (1 = gleich, 21 = Schwarz auf Weiß).</summary>
    public static double Kontrast(double leuchtdichteA, double leuchtdichteB) =>
        (Math.Max(leuchtdichteA, leuchtdichteB) + 0.05) / (Math.Min(leuchtdichteA, leuchtdichteB) + 0.05);
}
