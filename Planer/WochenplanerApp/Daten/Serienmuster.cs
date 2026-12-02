// =====================================================================
//  Serienmuster.cs – an welchen Tagen findet eine Serie statt?
// =====================================================================
//  Entspricht SerienTerminErstellen in eintragen_Serientermine.bas.
//  Hier wird nur GERECHNET (welche Tage?), nichts gespeichert. So kann
//  das Fenster schon beim Ausfüllen anzeigen "ergibt 23 Termine", und
//  das Prüfprogramm kann die Regeln ohne Fenster testen.
//
//  Die Arten heißen wie in der Tabelle serientermin (Spalte art):
//    jeden_tag            jeden Tag
//    arbeitstag           Montag bis Freitag
//    alle_x_tage          alle X Tage (X = Intervall)
//    woechentlich         alle X Wochen an den angehakten Wochentagen
//    monat_tag_x          am Tag N jedes X. Monats (z. B. am 15.)
//    monat_nter_wochentag am ersten/zweiten/.../letzten Wochentag jedes X. Monats
//
//  Unterschiede zum alten Planer (dort waren das Fehler):
//    * "alle X Tage" blieb hängen, weil das Intervall 0 war. Hier ist es mindestens 1.
//    * "alle X Monate" zählte nur Monat - Monat, über den Jahreswechsel
//      stimmte das nicht. Hier wird mit Jahr*12 + Monat gerechnet.
//    * Feiertage wurden nur bei "jeden Arbeitstag" ausgelassen. Hier
//      entscheidet das Häkchen "Feiertage auslassen" bei jeder Art.
// =====================================================================

namespace Wochenplaner.Daten;

/// <summary>
/// Die Regel einer Serie (ohne den Inhalt, der eingetragen wird).
/// VBA-Vergleich: das, was im Formular SerienTermin angehakt war.
/// </summary>
public record SerienRegel(
    string Art,                 // siehe oben
    DateOnly Von,
    DateOnly Bis,
    int Intervall = 1,          // alle X Tage / Wochen / Monate
    bool[]? Wochentage = null,  // nur woechentlich: [0] = Montag ... [6] = Sonntag
    int? Monatstag = null,      // nur monat_tag_x: 1..31
    int? Nter = null,           // nur monat_nter_wochentag: 1..4, 5 = letzter
    int? Wochentag = null,      // nur monat_nter_wochentag: 1 = Montag ... 7 = Sonntag
    bool FeiertageAuslassen = true);

public static class Serienmuster
{
    /// <summary>Länger als das darf eine Serie nicht sein (Schutz vor Tippfehlern wie 2062 statt 2026).</summary>
    public const int HoechstensTage = 2 * 366;

    /// <summary>Die Arten mit ihrem Text für die Auswahl im Fenster.</summary>
    public static readonly (string Art, string Text)[] Arten =
    {
        ("arbeitstag",           "Jeden Arbeitstag (Mo bis Fr)"),
        ("jeden_tag",            "Jeden Tag (auch Sa und So)"),
        ("alle_x_tage",          "Alle X Tage"),
        ("woechentlich",         "Wöchentlich an bestimmten Tagen"),
        ("monat_tag_x",          "Monatlich an einem festen Tag"),
        ("monat_nter_wochentag", "Monatlich am ersten/zweiten/... Wochentag"),
    };

    /// <summary>
    /// Alle Tage der Serie, aufsteigend.
    /// feiertage: freie Feiertage (nur Datum genügt); null = keine bekannt.
    /// Ist die Regel unvollständig (z. B. kein Wochentag angehakt), ist die Liste leer
    /// und "fehler" sagt warum.
    /// </summary>
    public static List<DateOnly> Tage(SerienRegel regel, ISet<DateOnly>? feiertage, out string? fehler)
    {
        var tage = new List<DateOnly>();
        fehler = Pruefen(regel);
        if (fehler != null) return tage;

        int intervall = Math.Max(1, regel.Intervall);
        DateOnly startMontag = Datumshilfe.Montag(regel.Von);
        int startMonat = regel.Von.Year * 12 + regel.Von.Month;

        // Einfach jeden Tag von "Von" bis "Bis" ansehen und fragen: gehört er dazu?
        // (Höchstens gut 700 Tage, das geht sehr schnell. VBA: For DatumAdd = Start To Ende)
        for (var tag = regel.Von; tag <= regel.Bis; tag = tag.AddDays(1))
        {
            int wochentag = WochentagNr(tag);               // 1 = Montag ... 7 = Sonntag
            int monateSeitStart = tag.Year * 12 + tag.Month - startMonat;

            bool passt = regel.Art switch
            {
                "jeden_tag"   => true,
                "arbeitstag"  => wochentag <= 5,
                "alle_x_tage" => (tag.DayNumber - regel.Von.DayNumber) % intervall == 0,
                "woechentlich" =>
                    (Datumshilfe.Montag(tag).DayNumber - startMontag.DayNumber) / 7 % intervall == 0
                    && regel.Wochentage![wochentag - 1],
                "monat_tag_x" =>
                    monateSeitStart % intervall == 0
                    // Gibt es den Tag im Monat nicht (31. im April), dann der letzte des Monats
                    && tag.Day == Math.Min(regel.Monatstag!.Value, DateTime.DaysInMonth(tag.Year, tag.Month)),
                "monat_nter_wochentag" =>
                    monateSeitStart % intervall == 0
                    && wochentag == regel.Wochentag
                    && IstNter(tag, regel.Nter!.Value),
                _ => false
            };

            if (!passt) continue;
            if (regel.FeiertageAuslassen && feiertage != null && feiertage.Contains(tag)) continue;
            tage.Add(tag);
        }

        if (tage.Count == 0) fehler = "Im gewählten Zeitraum gibt es keinen passenden Tag.";
        return tage;
    }

    /// <summary>Ist die Regel vollständig? null = ja, sonst ein Satz, was fehlt.</summary>
    public static string? Pruefen(SerienRegel regel)
    {
        if (regel.Bis < regel.Von) return "Das Ende liegt vor dem Beginn.";
        if (regel.Bis.DayNumber - regel.Von.DayNumber > HoechstensTage)
            return "Eine Serie darf höchstens zwei Jahre lang sein.";
        if (regel.Intervall < 1) return "Das Intervall muss mindestens 1 sein.";
        return regel.Art switch
        {
            "woechentlich" when regel.Wochentage is not { Length: 7 } || !regel.Wochentage.Any(x => x)
                => "Bitte mindestens einen Wochentag anhaken.",
            "monat_tag_x" when regel.Monatstag is not (>= 1 and <= 31)
                => "Bitte einen Tag zwischen 1 und 31 eintragen.",
            "monat_nter_wochentag" when regel.Nter is not (>= 1 and <= 5) || regel.Wochentag is not (>= 1 and <= 7)
                => "Bitte „der wievielte“ und den Wochentag auswählen.",
            _ when !Arten.Any(a => a.Art == regel.Art) => "Unbekanntes Serienmuster.",
            _ => null
        };
    }

    /// <summary>Wochentag als Zahl wie VBA Weekday(datum, vbMonday): 1 = Montag ... 7 = Sonntag.</summary>
    public static int WochentagNr(DateOnly tag) => tag.DayOfWeek == DayOfWeek.Sunday ? 7 : (int)tag.DayOfWeek;

    /// <summary>
    /// Ist der Tag der n-te seines Wochentags im Monat? n = 5 heißt "der letzte".
    /// Beispiel: 15.10.2026 ist der dritte Donnerstag (1., 8., 15.).
    /// </summary>
    private static bool IstNter(DateOnly tag, int n)
    {
        if (n == 5) return tag.AddDays(7).Month != tag.Month;   // eine Woche später schon nächster Monat = letzter
        return (tag.Day - 1) / 7 + 1 == n;
    }

    /// <summary>Kurze Beschreibung für Meldungen, z. B. "jeden Dienstag und Donnerstag".</summary>
    public static string Beschreibung(SerienRegel r)
    {
        string[] namen = { "Montag", "Dienstag", "Mittwoch", "Donnerstag", "Freitag", "Samstag", "Sonntag" };
        string[] nte = { "", "ersten", "zweiten", "dritten", "vierten", "letzten" };
        string alle(string einheit, string mehrzahl) => r.Intervall <= 1 ? $"jeden {einheit}" : $"alle {r.Intervall} {mehrzahl}";
        return r.Art switch
        {
            "jeden_tag"   => "jeden Tag",
            "arbeitstag"  => "jeden Arbeitstag",
            "alle_x_tage" => r.Intervall <= 1 ? "jeden Tag" : $"alle {r.Intervall} Tage",
            "woechentlich" => (r.Intervall <= 1 ? "jeden " : $"alle {r.Intervall} Wochen am ")
                              + Aufzaehlen(namen.Where((_, i) => r.Wochentage?[i] == true)),
            "monat_tag_x" => $"am {r.Monatstag}. " + (r.Intervall <= 1 ? "jedes Monats" : $"alle {r.Intervall} Monate"),
            "monat_nter_wochentag" => $"am {nte[r.Nter ?? 1]} {namen[(r.Wochentag ?? 1) - 1]} "
                              + (r.Intervall <= 1 ? "jedes Monats" : $"alle {r.Intervall} Monate"),
            _ => alle("Tag", "Tage")
        };
    }

    private static string Aufzaehlen(IEnumerable<string> teile)
    {
        var liste = teile.ToList();
        return liste.Count <= 1 ? string.Concat(liste)
             : string.Join(", ", liste.Take(liste.Count - 1)) + " und " + liste[^1];
    }
}
