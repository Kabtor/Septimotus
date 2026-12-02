// =====================================================================
//  TonRegel.cs – wie ein Komplett-Design Zeilen- und Org-Farben umfärbt
// =====================================================================
//  Früher stand die Regel als Programmcode (eine Formel je Design) in
//  KomplettDesigns.cs. Damit Designs als Datei verschickt werden können,
//  ist sie jetzt eine Liste einfacher Werte, die sich als JSON speichern
//  lässt. Gerechnet wird mit Farbton (0-360 Grad) und Sättigung (0-1);
//  die Helligkeit bleibt immer wie im Original (KomplettDesigns.Umfaerben).
//
//  Reihenfolge der Prüfung:
//    1. Fast graue Farbe (Sättigung unter 0,08): GrauH/GrauS, sonst unverändert.
//    2. Liegt der Farbton in einem der Bereiche: Ton des Bereichs.
//    3. FesterTon: alles bekommt diesen einen Farbton.
//    4. Toene: der nächste Ton aus der Liste.
//    5. Raster: auf ein Vielfaches runden (60 = nur 6 reine Farben).
//    6. Sonst bleibt der Farbton.
//  Die Sättigung wird mit Faktor malgenommen (höchstens 1).
//  VBA-Vergleich: wie eine Select-Case-Tabelle, die in einer Zelle steht
//  statt im Makro.
// =====================================================================

namespace Wochenplaner.Oberflaeche;

/// <summary>Bereich von Farbtönen (Grad). Von &gt; Bis = über Rot hinweg (z. B. 340 bis 20).</summary>
public sealed record TonBereich(double Von, double Bis, double Ton, double? Faktor = null)
{
    public bool Enthaelt(double h) => Von <= Bis ? h >= Von && h <= Bis : h >= Von || h <= Bis;
}

/// <summary>Regel zum Umfärben, als reine Daten (JSON-fähig).</summary>
public sealed class TonRegel
{
    public double? GrauH { get; set; }
    public double? GrauS { get; set; }
    public List<TonBereich>? Bereiche { get; set; }
    public double? FesterTon { get; set; }
    public double[]? Toene { get; set; }
    public double Raster { get; set; }
    public double Faktor { get; set; } = 1;

    public (double H, double S) Anwenden(double h, double s)
    {
        if (s < 0.08) return GrauH is double gh ? (gh, GrauS ?? 0) : (h, s);
        if (Bereiche != null)
            foreach (var b in Bereiche)
                if (b.Enthaelt(h)) return (b.Ton, Math.Min(1, s * (b.Faktor ?? Faktor)));
        double ton = FesterTon
                     ?? (Toene is { Length: > 0 } t ? Naechster(h, t)
                     : Raster > 0 ? Math.Round(h / Raster) * Raster % 360
                     : h);
        return (ton, Math.Min(1, s * Faktor));
    }

    /// <summary>Nächster Farbton aus der Liste (über 0/360 hinweg gerechnet).</summary>
    public static double Naechster(double h, double[] toene) =>
        toene.OrderBy(t => Math.Min(Math.Abs(t - h), 360 - Math.Abs(t - h))).First();
}
