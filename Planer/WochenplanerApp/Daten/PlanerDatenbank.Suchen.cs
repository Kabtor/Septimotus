// =====================================================================
//  PlanerDatenbank.Suchen.cs – Suchen und Ersetzen (wie Strg + F in Excel)
// =====================================================================
//  Gesucht wird direkt in der Datenbank, nicht nur in der angezeigten
//  Woche. So findet man auch Einträge in anderen Wochen (wie "Suchen in:
//  Arbeitsmappe" in Excel).
//
//  Durchsucht werden die Spalten, die man im Plan sieht:
//    Name (Person bzw. eigener Name der Infozeile), Org, Fahrzeug,
//    Tätigkeit, Ort, Hinweis, Zeit, Auftrag, Produkt, Gründe.
//  Ersetzen geht nur in den Textspalten (Tätigkeit bis Gründe). Namen,
//  Org und Fahrzeuge kommen aus Listen und werden dort gepflegt.
//
//  Groß/klein vergleicht C# (nicht SQL), weil SQLite bei LIKE Umlaute
//  nicht richtig vergleicht ("Ä" wäre nicht gleich "ä").
//
//  Urlaubseinträge werden nie gefunden (Datenschutz: man soll nicht
//  über die Suche sehen, wer Urlaub beantragt hat).
// =====================================================================
using System.Globalization;

namespace Wochenplaner.Daten;

/// <summary>Was gesucht wird. Von/Bis null = ohne Grenze.</summary>
public record SuchAnfrage(string Text, DateOnly? Von, DateOnly? Bis, bool GrossKlein, bool GanzeZelle);

/// <summary>Ein Fund: ein Feld (Spalte) eines Eintrags.</summary>
/// <param name="Feld">Name der Spalte im Planer, z. B. "Taetigkeit" (wie PlanSpalte.Feld).</param>
/// <param name="Wer">Person, oder "Info Nordhafen" bei Infozeilen.</param>
public record SuchTreffer(int EinsatzId, DateOnly Datum, int? MitarbeiterId, int? StandortId,
                          string Wer, string Feld, string Text);

/// <summary>Eine Ersetzung, mit altem und neuem Stand (für Strg + Z und Strg + Y).</summary>
public record ErsetzAenderung(int EinsatzId, string Spalte, string FormatFeld,
                              string? Alt, string? Neu, string? AltHtml, string? NeuHtml);

/// <summary>Ergebnis von "Ersetzen": wie viele Zellen, und bei wie vielen die Teil-Formatierung wegfiel.</summary>
public record ErsetzErgebnis(List<ErsetzAenderung> Aenderungen, int FormatWeg);

public partial class PlanerDatenbank
{
    /// <summary>Feld im Planer -> Spalte in einsatz, in der man ersetzen darf.</summary>
    public static readonly IReadOnlyDictionary<string, string> ErsetzbareFelder = new Dictionary<string, string>
    {
        ["Taetigkeit"] = "taetigkeit", ["Ort"] = "ort", ["Hinweis"] = "hinweis", ["Zeit"] = "zeit",
        ["Auftrag"] = "auftrag_nr", ["Produkt"] = "produkt", ["Gruende"] = "gruende",
    };

    /// <summary>Reihenfolge der Spalten wie im Plan (für "Weitersuchen" innerhalb einer Zeile).</summary>
    public static readonly string[] SuchFelder =
        { "Name", "Org", "Fahrzeug", "Taetigkeit", "Ort", "Hinweis", "Zeit", "Auftrag", "Produkt", "Gruende" };

    private static readonly CompareInfo Vergleich = CultureInfo.GetCultureInfo("de-DE").CompareInfo;

    /// <summary>Passt der Zellinhalt zur Suche?</summary>
    public static bool Passt(string? wert, SuchAnfrage a)
    {
        if (string.IsNullOrEmpty(wert) || string.IsNullOrEmpty(a.Text)) return false;
        var optionen = a.GrossKlein ? CompareOptions.None : CompareOptions.IgnoreCase;
        return a.GanzeZelle
            ? Vergleich.Compare(wert.Trim(), a.Text.Trim(), optionen) == 0
            : Vergleich.IndexOf(wert, a.Text, optionen) >= 0;
    }

    /// <summary>Ersetzt im Text alle Vorkommen (bzw. bei "ganzer Zellinhalt" die ganze Zelle).</summary>
    public static string ErsetzeText(string wert, SuchAnfrage a, string ersatz)
    {
        if (a.GanzeZelle) return Passt(wert, a) ? ersatz : wert;
        var vergleich = a.GrossKlein ? StringComparison.Ordinal : StringComparison.CurrentCultureIgnoreCase;
        return wert.Replace(a.Text, ersatz, vergleich);
    }

    /// <summary>
    /// Sucht in allen Einträgen im Zeitraum. Ergebnis nach Datum und Reihenfolge im Tag;
    /// innerhalb eines Eintrags in der Spaltenreihenfolge des Plans.
    /// </summary>
    /// <param name="vertraulicheZeigen">true = Steuerer (Recht 'urlaub'): Org "Urlaub"/"Krank" echt.
    /// Sonst steht dort wie im Plan "Abwesend", damit die Suche nach "Krank" nichts verrät.</param>
    public List<SuchTreffer> Suchen(SuchAnfrage a, bool vertraulicheZeigen = false)
    {
        var treffer = new List<SuchTreffer>();
        if (string.IsNullOrWhiteSpace(a.Text)) return treffer;

        var spalten = SpaltenVon("einsatz");
        string infoTitel = spalten.Contains("info_titel") ? "e.info_titel" : "NULL";
        string ohneUrlaub = spalten.Contains("urlaubsantrag_id") ? "AND e.urlaubsantrag_id IS NULL" : "";
        // Urlaub/Krank: wer es nicht sehen darf, findet dort nur "Abwesend"
        string org = vertraulicheZeigen || !SpaltenVon("org").Contains("nur_steuerer") ? "o.kuerzel"
            : "CASE WHEN o.nur_steuerer = 1 THEN (SELECT MIN(x.kuerzel) FROM org x WHERE x.ist_abwesend = 1 AND x.nur_steuerer = 0 " +
              "AND x.id = (SELECT MIN(y.id) FROM org y WHERE y.ist_abwesend = 1 AND y.nur_steuerer = 0)) ELSE o.kuerzel END";
        string sql = $"""
            SELECT e.id, e.datum, e.mitarbeiter_id, e.standort_id,
                   m.anzeigename AS person, st.name AS standort, {infoTitel} AS info_titel,
                   {org} AS org, f.bezeichnung AS fahrzeug,
                   e.taetigkeit, e.ort, e.hinweis, e.zeit, e.auftrag_nr, e.produkt, e.gruende
            FROM einsatz e
            LEFT JOIN mitarbeiter m  ON m.id  = e.mitarbeiter_id
            LEFT JOIN standort    st ON st.id = e.standort_id
            LEFT JOIN org         o  ON o.id  = e.org_id
            LEFT JOIN fahrzeug    f  ON f.id  = e.fahrzeug_id
            WHERE e.abteilung_id = @abteilung
              AND (@von IS NULL OR e.datum >= @von)
              AND (@bis IS NULL OR e.datum <= @bis)
              {ohneUrlaub}
            ORDER BY e.datum, e.reihenfolge, e.id
            """;
        Abfrage(sql, r =>
        {
            int? person = Zahl(r, "mitarbeiter_id");
            string wer = person != null ? Text(r, "person") ?? "?" : "Info " + (Text(r, "standort") ?? "");
            // Wert je Feld, wie er im Plan steht
            var werte = new (string Feld, string? Wert)[]
            {
                ("Name", person != null ? Text(r, "person") : Text(r, "info_titel")),
                ("Org", Text(r, "org")), ("Fahrzeug", Text(r, "fahrzeug")),
                ("Taetigkeit", Text(r, "taetigkeit")), ("Ort", Text(r, "ort")), ("Hinweis", Text(r, "hinweis")),
                ("Zeit", Text(r, "zeit")), ("Auftrag", Text(r, "auftrag_nr")), ("Produkt", Text(r, "produkt")),
                ("Gruende", Text(r, "gruende")),
            };
            foreach (var (feld, wert) in werte)
                if (Passt(wert, a))
                    treffer.Add(new SuchTreffer(Zahl(r, "id")!.Value, Datum(r, "datum"), person, Zahl(r, "standort_id"),
                                                wer, feld, wert!));
        },
        ("@abteilung", _einstellungen.AbteilungId),
        ("@von", a.Von is DateOnly v ? Datumshilfe.FuerDatenbank(v) : null),
        ("@bis", a.Bis is DateOnly b ? Datumshilfe.FuerDatenbank(b) : null));
        return treffer;
    }

    /// <summary>
    /// Ersetzt in den angegebenen Funden (nur ersetzbare Felder). Alles in einer Transaktion.
    /// Hat eine Zelle Teil-Formatierung (z. B. ein Wort rot), wird sie mit ersetzt, solange der
    /// Suchtext nicht über eine Formatgrenze geht. Sonst fällt nur die Teil-Formatierung weg,
    /// der Text stimmt trotzdem (FormatWeg zählt diese Fälle).
    /// </summary>
    public ErsetzErgebnis Ersetzen(IEnumerable<SuchTreffer> treffer, SuchAnfrage a, string ersatz, int? benutzerId)
    {
        bool mitHtml = SpaltenVon("einsatz_format").Contains("text_html");
        var liste = treffer.Where(t => ErsetzbareFelder.ContainsKey(t.Feld))
                           .DistinctBy(t => (t.EinsatzId, t.Feld)).ToList();
        int formatWeg = 0;
        var aenderungen = Schreiben(s =>
        {
            var erledigt = new List<ErsetzAenderung>();
            foreach (var t in liste)
            {
                string spalte = ErsetzbareFelder[t.Feld];
                string formatFeld = FormatFelder[t.Feld];
                // Frisch lesen: seit dem Suchen kann sich etwas geändert haben
                string? alt = s.Wert($"SELECT {spalte} FROM einsatz WHERE id = @id", ("@id", t.EinsatzId)) as string;
                if (!Passt(alt, a)) continue;
                string neu = ErsetzeText(alt!, a, ersatz);
                if (neu == alt) continue;

                string? altHtml = mitHtml
                    ? s.Wert("SELECT text_html FROM einsatz_format WHERE einsatz_id = @id AND feld = @f",
                             ("@id", t.EinsatzId), ("@f", formatFeld)) as string
                    : null;
                string? neuHtml = null;
                if (altHtml != null && !a.GanzeZelle)
                {
                    // Stück für Stück ersetzen (fett, rot ... bleiben erhalten)
                    neuHtml = Textformat.Schreiben(Textformat.Lesen(altHtml)
                                  .Select(x => x.Text == "\n" ? x : x with { Text = ErsetzeText(x.Text, a, ersatz) }));
                    if (neuHtml != null && Textformat.ZuText(neuHtml) != neu.Replace("\r", "")) neuHtml = null;
                }
                if (altHtml != null && neuHtml == null) formatWeg++;

                var aenderung = new ErsetzAenderung(t.EinsatzId, spalte, formatFeld, alt, Leer(neu) as string, altHtml, neuHtml);
                ErsetzungSchreiben(s, aenderung, rueckwaerts: false, benutzerId);
                erledigt.Add(aenderung);
            }
            return erledigt;
        });
        return new ErsetzErgebnis(aenderungen, formatWeg);
    }

    /// <summary>Strg + Z (rueckwaerts = true) bzw. Strg + Y für ein "Ersetzen".</summary>
    public void ErsetzungAnwenden(IReadOnlyList<ErsetzAenderung> aenderungen, bool rueckwaerts, int? benutzerId)
    {
        Schreiben(s =>
        {
            foreach (var x in rueckwaerts ? aenderungen.Reverse() : aenderungen)
                ErsetzungSchreiben(s, x, rueckwaerts, benutzerId);
            return 0;
        });
    }

    private void ErsetzungSchreiben(Schreiber s, ErsetzAenderung x, bool rueckwaerts, int? benutzerId)
    {
        string? wert = rueckwaerts ? x.Alt : x.Neu;
        string? html = rueckwaerts ? x.AltHtml : x.NeuHtml;
        s.Ausfuehren($"""
            UPDATE einsatz
            SET {PruefeSpalte(x.Spalte)} = @w, geaendert_am = @jetzt, geaendert_von_id = @ich,
                serie_geaendert = CASE WHEN serientermin_id IS NULL THEN 0 ELSE 1 END
            WHERE id = @id
            """, ("@w", wert), ("@jetzt", Jetzt()), ("@ich", benutzerId), ("@id", x.EinsatzId));
        // Teil-Formatierung nur anfassen, wenn es vorher welche gab
        if (x.AltHtml != null)
            s.Ausfuehren("UPDATE einsatz_format SET text_html = @h WHERE einsatz_id = @id AND feld = @f",
                         ("@h", html), ("@id", x.EinsatzId), ("@f", x.FormatFeld));
    }
}
