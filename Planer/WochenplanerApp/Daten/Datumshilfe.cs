// =====================================================================
//  Datumshilfe.cs – alles rund ums Datum an einer Stelle
// =====================================================================
//  Regel im Projekt:
//    * Angezeigt und eingegeben wird immer TT.MM.JJJJ (05.10.2026).
//    * Die Datenbank speichert JJJJ-MM-TT (2026-10-05).
//  Diese Klasse wandelt zwischen beidem um und versteht Kurzeingaben.
//
//  DateOnly ist ein reines Datum ohne Uhrzeit (VBA kennt nur Date, das
//  immer auch eine Uhrzeit hat). Für den Wochenplan genau richtig.
//
//  "static class" heißt: Man braucht kein Objekt anzulegen, man ruft die
//  Funktionen direkt auf, z. B. Datumshilfe.Anzeige(datum).
//  VBA-Vergleich: wie ein normales Modul mit Public Functions.
// =====================================================================

using System.Globalization;

namespace Wochenplaner.Daten;

public static class Datumshilfe
{
    // Deutsche Kultur: Wochentage und Monatsnamen auf Deutsch
    private static readonly CultureInfo Deutsch = new("de-DE");

    /// <summary>Datum für die Anzeige: 05.10.2026</summary>
    /// <summary>
    /// 1.671: „heute“ für alles, was vom Tag abhängt (Rückmeldung fehlt, Blinken). Im Testmodus das
    /// gespielte Datum (Strg + X), sonst das echte. VBA-Vergleich: HEUTE(), aber umstellbar.
    /// </summary>
    public static DateOnly Heute => Testmodus.Heute ?? DateOnly.FromDateTime(DateTime.Today);

    public static string Anzeige(DateOnly datum) => datum.ToString("dd.MM.yyyy", Deutsch);

    /// <summary>Datum mit Wochentag: Montag, 05.10.2026</summary>
    public static string AnzeigeMitWochentag(DateOnly datum) =>
        datum.ToString("dddd, dd.MM.yyyy", Deutsch);

    /// <summary>Nur der Wochentag: Montag</summary>
    public static string Wochentag(DateOnly datum) => datum.ToString("dddd", Deutsch);

    /// <summary>Datum für die Datenbank: 2026-10-05</summary>
    public static string FuerDatenbank(DateOnly datum) =>
        datum.ToString("yyyy-MM-dd", CultureInfo.InvariantCulture);

    /// <summary>
    /// Liest ein Datum aus der Datenbank.
    /// SQLite liefert Text ("2026-10-05"), SQL Server ein echtes Datum
    /// (DateTime). Diese Funktion versteht beides, damit der übrige Code
    /// sich darum nicht kümmern muss.
    /// </summary>
    public static DateOnly AusDatenbank(object wert)
    {
        // "switch" prüft, welchen Typ der Wert hat (wie TypeName() in VBA)
        return wert switch
        {
            DateTime dt => DateOnly.FromDateTime(dt),
            DateOnly d  => d,
            string s    => DateOnly.ParseExact(s.Length > 10 ? s[..10] : s, "yyyy-MM-dd",
                                               CultureInfo.InvariantCulture),
            _ => throw new FormatException($"Unbekanntes Datumsformat aus der Datenbank: {wert}")
        };
    }

    /// <summary>
    /// Liest einen Zeitpunkt (Datum mit Uhrzeit) aus der Datenbank, z. B.
    /// "eingetragen am". SQLite: Text "2026-11-18 12:40:00", SQL Server:
    /// DateTime. Leer oder unlesbar = null.
    /// </summary>
    public static DateTime? ZeitpunktAusDatenbank(object? wert)
    {
        return wert switch
        {
            DateTime dt => dt,
            string s when DateTime.TryParse(s, CultureInfo.InvariantCulture, DateTimeStyles.None, out var dt) => dt,
            _ => null
        };
    }

    /// <summary>
    /// Kurzform wie im alten Planer: "18.11.26 - 12:40".
    /// Ohne Uhrzeit (00:00) nur "18.11.26".
    /// </summary>
    public static string KurzMitZeit(DateTime zeitpunkt) =>
        zeitpunkt.TimeOfDay == TimeSpan.Zero
            ? zeitpunkt.ToString("dd.MM.yy", Deutsch)
            : zeitpunkt.ToString("dd.MM.yy - HH:mm", Deutsch);

    /// <summary>Der Montag der Woche, in der das Datum liegt.</summary>
    public static DateOnly Montag(DateOnly datum)
    {
        // DayOfWeek: Sonntag = 0, Montag = 1 ... Samstag = 6.
        // Wir wollen Montag = 0 ... Sonntag = 6, darum dieser kleine Trick.
        int tageSeitMontag = ((int)datum.DayOfWeek + 6) % 7;
        return datum.AddDays(-tageSeitMontag);
    }

    /// <summary>
    /// Kalenderwoche nach ISO 8601 (wie in Deutschland üblich).
    /// VBA-Vergleich: DatePart("ww", d, vbMonday, vbFirstFourDays),
    /// nur ohne den bekannten Fehler von VBA bei manchen Jahreswechseln.
    /// </summary>
    public static (int Woche, int Jahr) Kalenderwoche(DateOnly datum)
    {
        var dt = datum.ToDateTime(TimeOnly.MinValue);
        // Das Jahr der KW kann vom Kalenderjahr abweichen (29.12.2025 = KW 1/2026)
        return (ISOWeek.GetWeekOfYear(dt), ISOWeek.GetYear(dt));
    }

    /// <summary>
    /// Versteht Eingaben wie im alten Planer und mehr:
    ///   05.10.2026   5.10.26   5.10.   5.10
    ///   0510 (TTMM, aktuelles Jahr)   051026 (TTMMJJ)   05102026 (TTMMJJJJ)
    /// Gibt true zurück, wenn es geklappt hat; das Datum steht dann in "datum".
    /// VBA-Vergleich: wie eine Function mit ByRef-Parameter für das Ergebnis.
    /// </summary>
    public static bool VersucheEingabe(string? eingabe, DateOnly heute, out DateOnly datum)
    {
        datum = default;
        if (string.IsNullOrWhiteSpace(eingabe)) return false;
        string text = eingabe.Trim();

        int tag, monat, jahr;

        if (text.Contains('.'))
        {
            // Mit Punkten: Teile zerlegen (wie Split() in VBA)
            string[] teile = text.Split('.', StringSplitOptions.RemoveEmptyEntries);
            if (teile.Length < 2 || teile.Length > 3) return false;
            if (!int.TryParse(teile[0], out tag) || !int.TryParse(teile[1], out monat)) return false;
            if (teile.Length == 3)
            {
                if (!int.TryParse(teile[2], out jahr)) return false;
            }
            else
            {
                jahr = heute.Year;   // "5.10." = dieses Jahr
            }
        }
        else
        {
            // Nur Ziffern: nach Länge unterscheiden
            if (!text.All(char.IsDigit)) return false;
            switch (text.Length)
            {
                case 4:  // TTMM
                    tag = int.Parse(text[..2]); monat = int.Parse(text[2..4]); jahr = heute.Year; break;
                case 6:  // TTMMJJ
                    tag = int.Parse(text[..2]); monat = int.Parse(text[2..4]); jahr = int.Parse(text[4..6]); break;
                case 8:  // TTMMJJJJ
                    tag = int.Parse(text[..2]); monat = int.Parse(text[2..4]); jahr = int.Parse(text[4..8]); break;
                default:
                    return false;
            }
        }

        // Zweistellige Jahre: 26 -> 2026
        if (jahr < 100) jahr += 2000;
        // 1.186 (Prüfbericht N2): nur sinnvolle Jahre ("1.1.12345" gab sonst einen Absturz)
        if (jahr < 2000 || jahr > 2100) return false;

        // Gibt es das Datum überhaupt? (z. B. kein 31.02.)
        if (monat < 1 || monat > 12) return false;
        if (tag < 1 || tag > DateTime.DaysInMonth(jahr, monat)) return false;

        datum = new DateOnly(jahr, monat, tag);
        return true;
    }
}
