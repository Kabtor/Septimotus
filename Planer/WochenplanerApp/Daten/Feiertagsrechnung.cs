// =====================================================================
//  Feiertagsrechnung.cs – Feiertage und besondere Tage für jedes Jahr
// =====================================================================
//  1.186 (Prüfbericht M2): Früher kamen die Feiertage nur aus der Tabelle
//  feiertag, und die war von 2026 bis 2028 gefüllt. Ab 2029 (und im
//  Archiv vor 2026) gab es keine Feiertage. Jetzt rechnet das Programm sie
//  für jedes Jahr selbst aus (Bayern, Raum Augsburg, wie in der Tabelle).
//  Die Tabelle feiertag bleibt für Ausnahmen: Was dort steht, gilt statt
//  der Rechnung (z. B. ein einmaliger zusätzlicher freier Tag).
//
//  Ostern nach der Gaußschen Osterformel (Version von Lichtenberg); fast
//  alle beweglichen Tage hängen am Ostersonntag.
//  VBA-Vergleich: wie die bekannte Funktion "Ostersonntag(Jahr)" plus
//  DateAdd("d", 39, Ostern) für Christi Himmelfahrt.
// =====================================================================

namespace Wochenplaner.Daten;

public static class Feiertagsrechnung
{
    /// <summary>Ostersonntag eines Jahres (gilt für den gregorianischen Kalender, also ab 1583).</summary>
    public static DateOnly Ostersonntag(int jahr)
    {
        int k = jahr / 100;
        int m = 15 + (3 * k + 3) / 4 - (8 * k + 13) / 25;
        int s = 2 - (3 * k + 3) / 4;
        int a = jahr % 19;
        int d = (19 * a + m) % 30;
        int r = (d + a / 11) / 29;
        int og = 21 + d - r;
        int sz = 7 - (jahr + jahr / 4 + s) % 7;
        int oe = 7 - (og - sz) % 7;
        return new DateOnly(jahr, 3, 1).AddDays(og + oe - 1);   // Tag im März, darf über den 31. hinausgehen
    }

    /// <summary>Buß- und Bettag: der Mittwoch vor dem 23. November.</summary>
    public static DateOnly BussUndBettag(int jahr)
    {
        var tag = new DateOnly(jahr, 11, 22);
        while (tag.DayOfWeek != DayOfWeek.Wednesday) tag = tag.AddDays(-1);
        return tag;
    }

    /// <summary>Alle Feiertage und besonderen Tage eines Jahres (ist_frei = gesetzlich frei).</summary>
    public static List<Feiertag> FuerJahr(int jahr)
    {
        var ostern = Ostersonntag(jahr);
        Feiertag F(DateOnly tag, string name, bool frei = true) => new(tag, name, frei);
        Feiertag Fest(int monat, int tag, string name, bool frei = true) => new(new DateOnly(jahr, monat, tag), name, frei);
        return new List<Feiertag>
        {
            Fest(1, 1, "Neujahr"),
            Fest(1, 6, "Heilige Drei Könige"),
            F(ostern.AddDays(-52), "Lumpiger Donnerstag", false),
            F(ostern.AddDays(-48), "Faschingsmontag", false),
            F(ostern.AddDays(-47), "Faschingsdienstag", false),
            F(ostern.AddDays(-46), "Aschermittwoch", false),
            F(ostern.AddDays(-2), "Karfreitag"),
            F(ostern, "Ostersonntag"),
            F(ostern.AddDays(1), "Ostermontag"),
            Fest(5, 1, "Tag der Arbeit"),
            F(ostern.AddDays(39), "Christi Himmelfahrt"),
            F(ostern.AddDays(49), "Pfingstsonntag"),
            F(ostern.AddDays(50), "Pfingstmontag"),
            F(ostern.AddDays(60), "Fronleichnam"),
            Fest(8, 8, "Friedensfest Augsburg", false),
            Fest(8, 15, "Mariä Himmelfahrt"),
            Fest(10, 3, "Tag der Deutschen Einheit"),
            Fest(11, 1, "Allerheiligen"),
            F(BussUndBettag(jahr), "Buß- und Bettag", false),
            Fest(12, 24, "Heiligabend", false),
            Fest(12, 25, "1. Weihnachtsfeiertag"),
            Fest(12, 26, "2. Weihnachtsfeiertag"),
            Fest(12, 31, "Silvester", false),
        };
    }

    /// <summary>Alle gerechneten Tage von bis (beide eingeschlossen).</summary>
    public static Dictionary<DateOnly, Feiertag> Zeitraum(DateOnly von, DateOnly bis)
    {
        var ergebnis = new Dictionary<DateOnly, Feiertag>();
        for (int jahr = von.Year; jahr <= bis.Year; jahr++)
            foreach (var f in FuerJahr(jahr))
                if (f.Datum >= von && f.Datum <= bis) ergebnis[f.Datum] = f;
        return ergebnis;
    }
}
