// =====================================================================
//  Koordinaten.cs – aus Koordinaten einen Google-Maps-Link machen
// =====================================================================
//  Im Fenster "Link bearbeiten" (Spalte Ort) kann man Koordinaten
//  einfügen, z. B. aus einem anderen Programm:
//      47.72614, 10.31412        (Punkt als Komma, Komma zwischen den Zahlen)
//      47,72614 10,31412         (deutsches Komma, Leerzeichen dazwischen)
//      47,72614; 10,31412        (deutsches Komma, Strichpunkt dazwischen)
//      47°43'34.1"N 10°18'50.8"E (Grad, Minuten, Sekunden)
//  Daraus wird https://www.google.com/maps/search/?api=1&query=47.72614,10.31412
//
//  Manche Programme geben die Zahlen falsch herum aus (erst Länge, dann
//  Breite). Bei uns liegt die Breite (Nord) immer um die 47/48, die Länge
//  (Ost) um 10. Steht also die kleine Zahl vorne und eine 40er-Zahl hinten,
//  dreht das Programm die beiden um.
//
//  Außerdem XY-Werte (Rechtswert, Hochwert) aus Geoass, z. B.
//      631558,69000 5318261,80000
//  Das sind UTM-Koordinaten (ETRS89, Zone 32, gilt für ganz Bayern-West
//  und Baden-Württemberg). Sie werden in Grad (WGS84) umgerechnet; der
//  Unterschied ETRS89/WGS84 ist hier unter einem Meter.
//
//  Diese Datei kennt kein WPF. VBA-Vergleich: eine Function mit Split und Val.
// =====================================================================

using System.Globalization;
using System.Text.RegularExpressions;

namespace Wochenplaner.Daten;

/// <summary>Ergebnis: Breite (Nord), Länge (Ost) und ob umgedreht wurde.</summary>
public record Koordinate(double Breite, double Laenge, bool Getauscht)
{
    /// <summary>So wie man sie liest: "47.72614, 10.31412".</summary>
    public string Text => $"{Zahl(Breite)}, {Zahl(Laenge)}";

    /// <summary>Google-Maps-Link, der genau diesen Punkt zeigt (mit Stecknadel).</summary>
    public string GoogleLink => $"https://www.google.com/maps/search/?api=1&query={Zahl(Breite)},{Zahl(Laenge)}";

    private static string Zahl(double d) => Math.Round(d, 6).ToString("0.######", CultureInfo.InvariantCulture);
}

public static class Koordinaten
{
    private static readonly Regex Grad = new(
        @"(\d{1,3})\s*°\s*(?:(\d{1,2}(?:[.,]\d+)?)\s*['′]\s*)?(?:(\d{1,2}(?:[.,]\d+)?)\s*(?:""|″|''))?\s*([NSEOW])?",
        RegexOptions.Compiled | RegexOptions.IgnoreCase);

    /// <summary>
    /// Versucht, zwei Koordinaten-Zahlen aus dem Text zu lesen. null = keine Koordinaten.
    /// Die Breite muss -90..90 sein, die Länge -180..180.
    /// </summary>
    public static Koordinate? Lesen(string? eingabe)
    {
        if (string.IsNullOrWhiteSpace(eingabe)) return null;
        string t = eingabe.Trim();
        if (t.StartsWith("http", StringComparison.OrdinalIgnoreCase)) return null;   // schon ein Link

        var zahlen = GradUndMinuten(t) ?? Dezimal(t);
        if (zahlen is not { } z) return null;
        var (a, b) = z;

        // Große Zahlen = Rechts- und Hochwert (UTM Zone 32, z. B. aus Geoass) -> umrechnen
        if (Math.Abs(a) > 1000 && Math.Abs(b) > 1000) return AusUtm(a, b);

        // Falsch herum? Bei uns ist die Breite um die 47/48 (40er), die Länge um 10.
        bool getauscht = false;
        if (Math.Abs(a) < 40 && Math.Abs(b) >= 40)
        {
            (a, b) = (b, a);
            getauscht = true;
        }
        if (Math.Abs(a) > 90 || Math.Abs(b) > 180) return null;
        return new Koordinate(a, b, getauscht);
    }

    /// <summary>
    /// Rechtswert/Hochwert (UTM Zone 32 Nord) in Breite/Länge umrechnen.
    /// Reihenfolge egal; ein Rechtswert mit "32" davor (32631558) geht auch.
    /// Formel: Umkehrung der Transversalen Mercator-Projektion (nach Snyder,
    /// "Map Projections – A Working Manual"), Ellipsoid GRS80. Genau auf Zentimeter.
    /// </summary>
    private static Koordinate? AusUtm(double a, double b)
    {
        static double OhneZone(double r) => r is >= 32_000_000 and < 33_000_000 ? r - 32_000_000 : r;
        a = OhneZone(a); b = OhneZone(b);
        bool istRechts(double r) => r is > 100_000 and < 1_000_000;
        bool istHoch(double h) => h is > 4_000_000 and < 7_000_000;

        double rechts, hoch;
        if (istRechts(a) && istHoch(b)) (rechts, hoch) = (a, b);
        else if (istRechts(b) && istHoch(a)) (rechts, hoch) = (b, a);   // falsch herum
        else return null;

        const double k0 = 0.9996, aEll = 6378137.0, f = 1 / 298.257222101;
        double e2 = f * (2 - f), ep2 = e2 / (1 - e2);
        double x = rechts - 500_000, y = hoch;
        double laenge0 = 9.0 * Math.PI / 180;   // Mittelmeridian Zone 32 = 9° Ost

        double m = y / k0;
        double mu = m / (aEll * (1 - e2 / 4 - 3 * e2 * e2 / 64 - 5 * e2 * e2 * e2 / 256));
        double e1 = (1 - Math.Sqrt(1 - e2)) / (1 + Math.Sqrt(1 - e2));
        double phi1 = mu + (3 * e1 / 2 - 27 * Math.Pow(e1, 3) / 32) * Math.Sin(2 * mu)
                         + (21 * e1 * e1 / 16 - 55 * Math.Pow(e1, 4) / 32) * Math.Sin(4 * mu)
                         + (151 * Math.Pow(e1, 3) / 96) * Math.Sin(6 * mu)
                         + (1097 * Math.Pow(e1, 4) / 512) * Math.Sin(8 * mu);

        double sin = Math.Sin(phi1), cos = Math.Cos(phi1), tan = Math.Tan(phi1);
        double c1 = ep2 * cos * cos, t1 = tan * tan;
        double n1 = aEll / Math.Sqrt(1 - e2 * sin * sin);
        double r1 = aEll * (1 - e2) / Math.Pow(1 - e2 * sin * sin, 1.5);
        double d = x / (n1 * k0);

        double breite = phi1 - (n1 * tan / r1) * (d * d / 2
                        - (5 + 3 * t1 + 10 * c1 - 4 * c1 * c1 - 9 * ep2) * Math.Pow(d, 4) / 24
                        + (61 + 90 * t1 + 298 * c1 + 45 * t1 * t1 - 252 * ep2 - 3 * c1 * c1) * Math.Pow(d, 6) / 720);
        double laenge = laenge0 + (d - (1 + 2 * t1 + c1) * Math.Pow(d, 3) / 6
                        + (5 - 2 * c1 + 28 * t1 - 3 * c1 * c1 + 8 * ep2 + 24 * t1 * t1) * Math.Pow(d, 5) / 120) / cos;

        return new Koordinate(breite * 180 / Math.PI, laenge * 180 / Math.PI, false);
    }

    /// <summary>Dezimalzahlen: "47.7, 10.3", "47,7 10,3", "47,7; 10,3", "47,7/10,3" ...</summary>
    private static (double, double)? Dezimal(string t)
    {
        // Nur Ziffern, Vorzeichen, Punkt, Komma, Strichpunkt, Schrägstrich, Leerzeichen erlaubt
        if (!Regex.IsMatch(t, @"^[\d\s.,;/+\-]+$")) return null;

        string[] teile;
        if (t.Contains(';') || t.Contains('/'))
            teile = t.Split(new[] { ';', '/' }, StringSplitOptions.RemoveEmptyEntries);
        else if (t.Contains('.'))
            teile = t.Split(new[] { ',', ' ' }, StringSplitOptions.RemoveEmptyEntries);   // Punkt = Dezimalzeichen
        else if (Regex.IsMatch(t, @"\s"))
            teile = Regex.Split(t.Replace(", ", " "), @"\s+").Where(x => x.Length > 0).ToArray();
        else
        {
            // Nur Kommas: "47,72614,10,31412" -> bei der Mitte teilen (2. Komma)
            var k = t.Split(',');
            teile = k.Length == 4 ? new[] { k[0] + "." + k[1], k[2] + "." + k[3] }
                  : k.Length == 2 ? k : Array.Empty<string>();
        }
        if (teile.Length != 2) return null;
        return Zahl(teile[0]) is double a && Zahl(teile[1]) is double b ? (a, b) : null;
    }

    private static double? Zahl(string s) =>
        double.TryParse(s.Trim().Replace(',', '.'), NumberStyles.Float, CultureInfo.InvariantCulture, out double d)
            ? d : null;

    /// <summary>Grad/Minuten/Sekunden: 47°43'34.1"N 10°18'50.8"E (auch ohne Sekunden).</summary>
    private static (double, double)? GradUndMinuten(string t)
    {
        if (!t.Contains('°')) return null;
        var treffer = Grad.Matches(t).Where(m => m.Success && m.Length > 1).ToList();
        if (treffer.Count != 2) return null;

        double? breite = null, laenge = null;
        var ohneRichtung = new List<double>();
        foreach (Match m in treffer)
        {
            double wert = int.Parse(m.Groups[1].Value)
                          + (Zahl(m.Groups[2].Value) ?? 0) / 60
                          + (Zahl(m.Groups[3].Value) ?? 0) / 3600;
            string richtung = m.Groups[4].Value.ToUpperInvariant();
            if (richtung is "S" or "W") wert = -wert;
            if (richtung is "N" or "S") breite = wert;
            else if (richtung is "E" or "O" or "W") laenge = wert;
            else ohneRichtung.Add(wert);
        }
        if (breite != null && laenge != null) return (breite.Value, laenge.Value);
        if (ohneRichtung.Count == 2) return (ohneRichtung[0], ohneRichtung[1]);
        if (ohneRichtung.Count == 1) return breite != null ? (breite.Value, ohneRichtung[0]) : (ohneRichtung[0], laenge ?? 0);
        return null;
    }
}
