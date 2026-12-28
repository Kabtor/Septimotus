// =====================================================================
//  PlanerDatenbank.Rueckmeldung.cs – Rückmeldung in der Spalte Erledigt (1.671)
// =====================================================================
//  * Neue Stufen in erledigt_status (nur wenn das Zeichen noch fehlt):
//      ✔  Tag erledigt              blau
//      ✕  nicht möglich             rot
//      fertig                       dunkelgrün (ganzer Auftrag fertig)
//      abgerechnet                  hellgrün
//    Vorhandene Zeilen (✓, o, x, neu planen, Termin✓ …) bleiben unverändert.
//  * 1.672: „neu eingeplant“ (1.671) entfällt, dafür bleibt Termin✓
//    (Anwender). Wurde die Zeile schon eingetragen und nie benutzt, wird
//    sie abgeschaltet (aktiv = 0), sonst bleibt sie für alte Einträge.
//  * 1.680 (Anwender 24.12.2026, neue Auswahl ab Stichtag):
//      ✔  Tag erledigt                  grün, weißer Haken
//      ✔! Tag erledigt mit Problemen    gelb, schwarzer Haken
//      ✕  nicht möglich                 knallrot
//      neu planen (2 Gründe)            dunkelrot (vorhandene Zeile)
//      Termin✓ wurde neu eingeplant     (vorhandene Zeile)
//      ➽ Fertige                        jetzt dunkelgrün (statt hellblau)
//      abgerechnet                      hellgrün
//    „fertig“ (1.671) entfällt, ➽ Fertige übernimmt; unbenutzt = abgeschaltet.
//    Stichtag rueckmeldung_ab: leer -> 11.01.2027 (Anwender).
//  * Recht „eigenen_status“ für alle Rollen: Status und Grund in der
//    EIGENEN Zeile setzen, auch wer sonst nicht planen darf.
//  * Einstellung rueckmeldung_ab (Stichtag, leer = aus) steht in NeueEinstellungen.
//  * Offene Rückmeldungen eines Verantwortlichen zählen (Knopf „Offene Aufträge“).
//  VBA-Vergleich: If Not Existiert(...) Then Zeile anhängen.
// =====================================================================

namespace Wochenplaner.Daten;

public partial class PlanerDatenbank
{
    /// <summary>Die neuen Stufen: Zeichen, Beschreibung, Hintergrund, Schrift, fett, Sortierung.</summary>
    public static readonly (string Symbol, string Beschreibung, string Farbe, string Schrift, bool Fett, int Sortierung)[] RueckmeldeStufen =
    {
        ("✔", "Tag erledigt", Rueckmeldung.Gruen, "#FFFFFF", true, 1),
        ("✔!", "Tag erledigt mit Problemen", "#FFFF00", "#000000", true, 2),
        ("✕", "nicht möglich", "#FF0000", "#FFFFFF", true, 3),
        ("abgerechnet", "Auftrag abgerechnet", "#A9D08E", "#000000", false, 4),
    };

    /// <summary>Für SchemaErgaenzenAlles: fehlende Stufen und das Recht nachtragen.</summary>
    private List<string> RueckmeldungSchemaBefehle()
    {
        var neu = new List<string>();
        // Text als SQL-Literal: SQL Server braucht N'…' für ✔ und ✕, SQLite kennt das N nicht
        string T(string s) => (IstSqlite ? "'" : "N'") + s.Replace("'", "''") + "'";
        var da = new HashSet<string>(StringComparer.Ordinal);
        Abfrage("SELECT symbol FROM erledigt_status", r => da.Add(Text(r, "symbol") ?? ""));
        foreach (var s in RueckmeldeStufen)
            if (!da.Contains(s.Symbol))
                neu.Add("INSERT INTO erledigt_status (symbol, beschreibung, farbe_hintergrund, farbe_schrift, fett, ist_neu_planen, sortierung, aktiv) " +
                        $"VALUES ({T(s.Symbol)}, {T(s.Beschreibung)}, '{s.Farbe}', '{s.Schrift}', {(s.Fett ? 1 : 0)}, 0, {s.Sortierung}, 1)");
        // 1.672: „neu eingeplant“ aus 1.671 abschalten, solange kein Eintrag es benutzt
        // 1.680: Farben der neuen Auswahl (nur wenn noch die Farbe von vorher drinsteht – von Hand Geändertes bleibt)
        if (da.Contains("✔"))
            neu.Add($"UPDATE erledigt_status SET farbe_hintergrund = '{Rueckmeldung.Gruen}' WHERE symbol = {T("✔")} AND farbe_hintergrund = '#0070C0'");
        bool fertigeAlt = false;
        Abfrage("SELECT COUNT(*) FROM erledigt_status WHERE symbol = " + T("➽ Fertige") + " AND farbe_hintergrund = '#CEF2EF'",
                r => fertigeAlt = Convert.ToInt32(r.GetValue(0)) > 0);
        if (fertigeAlt)
            neu.Add($"UPDATE erledigt_status SET farbe_hintergrund = '{Rueckmeldung.Dunkelgruen}', farbe_schrift = '#FFFFFF', fett = 1 WHERE symbol = {T("➽ Fertige")}");
        bool fertigAktiv = false;
        Abfrage("SELECT COUNT(*) FROM erledigt_status WHERE symbol = 'fertig' AND aktiv = 1 " +
                "AND NOT EXISTS (SELECT 1 FROM einsatz WHERE einsatz.status_id = erledigt_status.id)", r => fertigAktiv = Convert.ToInt32(r.GetValue(0)) > 0);
        if (fertigAktiv) neu.Add("UPDATE erledigt_status SET aktiv = 0 WHERE symbol = 'fertig'");
        bool altAktiv = false;
        if (da.Contains("neu eingeplant"))
            Abfrage("SELECT COUNT(*) FROM erledigt_status WHERE symbol = " + T("neu eingeplant") + " AND aktiv = 1 " +
                    "AND NOT EXISTS (SELECT 1 FROM einsatz WHERE einsatz.status_id = erledigt_status.id)",
                    r => altAktiv = Convert.ToInt32(r.GetValue(0)) > 0);
        if (altAktiv)
            neu.Add($"UPDATE erledigt_status SET aktiv = 0 WHERE symbol = {T("neu eingeplant")} AND aktiv = 1 " +
                    "AND NOT EXISTS (SELECT 1 FROM einsatz WHERE einsatz.status_id = erledigt_status.id)");
        bool rechtDa = false;
        Abfrage($"SELECT COUNT(*) FROM recht WHERE code = '{Rueckmeldung.RechtEigenerStatus}'", r => rechtDa = Convert.ToInt32(r.GetValue(0)) > 0);
        if (!rechtDa)
        {
            neu.Add($"INSERT INTO recht (code, beschreibung) VALUES ('{Rueckmeldung.RechtEigenerStatus}', " +
                    T("Eigenen Status (Spalte Erledigt) und Grund in der eigenen Zeile setzen") + ")");
            neu.Add($"INSERT INTO rolle_recht (rolle_id, recht_code) SELECT id, '{Rueckmeldung.RechtEigenerStatus}' FROM rolle");
        }
        return neu;
    }

    /// <summary>1.680: Farben je Zeichen (für das Menü: Kästchen wie in der Spalte). Auch abgeschaltete Zeilen.</summary>
    public Dictionary<string, (string? Farbe, string? Schrift, bool Fett)> LadeErledigtFarben()
    {
        var d = new Dictionary<string, (string?, string?, bool)>(StringComparer.Ordinal);
        try
        {
            Abfrage("SELECT symbol, farbe_hintergrund, farbe_schrift, fett FROM erledigt_status",
                    r => d[Text(r, "symbol") ?? ""] = (Text(r, "farbe_hintergrund"), Text(r, "farbe_schrift"), JaNein(r, "fett")));
        }
        catch (Exception stillerFehler) { Fehlerprotokoll.Schreiben(stillerFehler); }
        return d;
    }

    /// <summary>
    /// 1.681: Wo steht dieselbe Auftragsnummer als Nächstes im Plan (erster Tag nach <paramref name="nach"/>)?
    /// Für „Termin✓ – neu eingeplant am …“ mit Sprung dorthin. null = nirgends.
    /// </summary>
    public (int EinsatzId, DateOnly Datum)? NeuEingeplantAm(string? auftragNr, DateOnly nach)
    {
        if (string.IsNullOrWhiteSpace(auftragNr)) return null;
        (int, DateOnly)? treffer = null;
        try
        {
            Abfrage("SELECT id, datum FROM einsatz WHERE auftrag_nr = @n AND datum = " +
                    "(SELECT MIN(datum) FROM einsatz WHERE auftrag_nr = @n AND datum > @d) ORDER BY id",
                    r => treffer ??= (Zahl(r, "id")!.Value, Datumshilfe.AusDatenbank(r.GetValue(r.GetOrdinal("datum")))),
                    ("@n", auftragNr.Trim()), ("@d", Datumshilfe.FuerDatenbank(nach)));
        }
        catch (Exception stillerFehler) { Fehlerprotokoll.Schreiben(stillerFehler); }
        return treffer;
    }

    /// <summary>1.681: Wer hat den Status (Spalte Erledigt) zuletzt gesetzt, und wann? Aus dem Änderungsverlauf.</summary>
    public (string Wer, DateTime Wann)? StatusGesetztVon(int einsatzId)
    {
        try
        {
            var v = LadeVerlauf(einsatzId, vertraulicheZeigen: false).LastOrDefault(x => x.Feld == "Erledigt");
            return v == null ? null : (v.Wer, v.Zeitpunkt);
        }
        catch (Exception stillerFehler) { Fehlerprotokoll.Schreiben(stillerFehler); return null; }
    }

    /// <summary>Stichtag der Rückmeldung aus den Einstellungen (null = aus).</summary>
    public DateOnly? RueckmeldungAb()
    {
        try { return Rueckmeldung.Ab(LadeEinstellungswerte().GetValueOrDefault(Rueckmeldung.StichtagSchluessel)); }
        catch (Exception stillerFehler) { Fehlerprotokoll.Schreiben(stillerFehler); return null; }
    }

    /// <summary>Eine offene Rückmeldung (für die Liste „Offene Aufträge“).</summary>
    public record OffeneRueckmeldung(int EinsatzId, DateOnly Datum, int MitarbeiterId, string Name, string? Auftrag,
                                     string? Taetigkeit, string? Ort, string? Hinweis, string? Org);

    /// <summary>
    /// Einträge von „ab“ bis gestern, bei denen <paramref name="verantwortlich"/> zurückmelden muss und die
    /// Spalte Erledigt noch leer ist. Abwesend-Orgs zählen nicht. Die Feinprüfung (Plugin-Regeln) macht
    /// <see cref="Rueckmeldung.Pflicht"/> danach im Programm.
    /// </summary>
    public List<OffeneRueckmeldung> OffeneRueckmeldungen(int verantwortlich, DateOnly ab, DateOnly heute)
    {
        var liste = new List<OffeneRueckmeldung>();
        if (heute <= ab) return liste;
        string sql = """
            SELECT e.id, e.datum, e.mitarbeiter_id, m.anzeigename AS name, e.auftrag_nr, e.taetigkeit, e.ort, e.hinweis, o.kuerzel AS org
            FROM einsatz e
            JOIN mitarbeiter m ON m.id = e.mitarbeiter_id
            LEFT JOIN org o ON o.id = e.org_id
            WHERE e.datum >= @ab AND e.datum < @heute AND e.status_id IS NULL
              AND e.mitarbeiter_id = @wer AND (e.av_mitarbeiter_id IS NULL OR e.av_mitarbeiter_id = @wer)
              AND (o.id IS NULL OR o.ist_abwesend = 0)
            ORDER BY e.datum, e.id
            """;
        Abfrage(sql, r => liste.Add(new OffeneRueckmeldung(
                    Zahl(r, "id")!.Value, Datumshilfe.AusDatenbank(r["datum"]), Zahl(r, "mitarbeiter_id")!.Value,
                    Text(r, "name") ?? "", Text(r, "auftrag_nr"), Text(r, "taetigkeit"), Text(r, "ort"), Text(r, "hinweis"), Text(r, "org"))),
                ("@ab", Datumshilfe.FuerDatenbank(ab)), ("@heute", Datumshilfe.FuerDatenbank(heute)), ("@wer", verantwortlich));
        return liste;
    }

    /// <summary>Ein Eintrag für die Liste hinter dem Knopf „Fehlende Rückmeldung“ (1.712). Symbol = erstes Zeichen in Erledigt (leer = keine Rückmeldung).</summary>
    public record FehlenderEintrag(int EinsatzId, DateOnly Datum, int MitarbeiterId, int? AvMitarbeiterId, string Name, string? Auftrag,
                                   string? Taetigkeit, string? Ort, string? Hinweis, string? Org, string? Symbol);

    /// <summary>
    /// 1.712 (Anwender 26.12.2026: „beim Knopf alle fehlenden Rückmeldungen und fehlenden Aufmaße sehen“): Einträge vor heute
    /// ohne Status ODER mit „Tag erledigt“ (✔/✔!, dort fehlt evtl. das Aufmaß). verantwortlich = null: alle (Steuerer),
    /// sonst nur, wo diese Person dran ist (AV, sonst die Person selbst). Die Feinprüfung macht der Aufrufer.
    /// 1.757 (E8): „alle“ heißt alle der gezeigten Abteilung, wie im Plan. Wer nur seine eigenen sieht, sieht sie
    /// weiter aus jeder Abteilung (z. B. wenn man in eine andere ausgeliehen war).
    /// VBA-Vergleich: ein Recordset mit WHERE Erledigt = "" OR Erledigt IN ("✔","✔!").
    /// </summary>
    public List<FehlenderEintrag> FehlendeEintraege(int? verantwortlich, DateOnly ab, DateOnly heute)
    {
        var liste = new List<FehlenderEintrag>();
        if (heute <= ab) return liste;
        string sql = $"""
            SELECT e.id, e.datum, e.mitarbeiter_id, e.av_mitarbeiter_id, m.anzeigename AS name, e.auftrag_nr, e.taetigkeit,
                   e.ort, e.hinweis, o.kuerzel AS org, s.symbol
            FROM einsatz e
            JOIN mitarbeiter m ON m.id = e.mitarbeiter_id
            LEFT JOIN org o ON o.id = e.org_id
            LEFT JOIN erledigt_status s ON s.id = e.status_id
            WHERE e.datum >= @ab AND e.datum < @heute
              AND (e.status_id IS NULL OR s.symbol IN (@s1, @s2))
              AND (o.id IS NULL OR o.ist_abwesend = 0)
              {(verantwortlich == null ? "AND e.abteilung_id = @abteilung" : "AND COALESCE(e.av_mitarbeiter_id, e.mitarbeiter_id) = @wer")}
            ORDER BY e.datum, m.anzeigename, e.id
            """;
        Abfrage(sql, r => liste.Add(new FehlenderEintrag(
                    Zahl(r, "id")!.Value, Datumshilfe.AusDatenbank(r["datum"]), Zahl(r, "mitarbeiter_id")!.Value, Zahl(r, "av_mitarbeiter_id"),
                    Text(r, "name") ?? "", Text(r, "auftrag_nr"), Text(r, "taetigkeit"), Text(r, "ort"), Text(r, "hinweis"), Text(r, "org"),
                    Text(r, "symbol"))),
                ("@ab", Datumshilfe.FuerDatenbank(ab)), ("@heute", Datumshilfe.FuerDatenbank(heute)), ("@wer", verantwortlich ?? 0), ("@s1", "✔"), ("@s2", "✔!"),
                ("@abteilung", _einstellungen.AbteilungId));
        return liste;
    }

    /// <summary>
    /// 1.767 (Anwender 28.12.2026: „grüner Punkt mit der Zahl der Aufmaße, die in Fertig sind“): Aufträge, die seit „ab“
    /// auf „fertig“ oder „➽ Fertige“ stehen und noch keinen Eintrag „abgerechnet“ haben, also beim Steuerer zum Abschließen
    /// liegen. Je Auftrag eine Zeile (der letzte fertige Eintrag), nur die gezeigte Abteilung.
    /// VBA-Vergleich: ein Dictionary je Auftragsnummer, in das der jeweils neueste fertige Eintrag geschrieben wird;
    /// am Ende alle Schlüssel wieder entfernen, zu denen ein „abgerechnet“ gefunden wurde.
    /// </summary>
    public List<FehlenderEintrag> FertigeOhneAbschluss(DateOnly ab)
    {
        var fertig = new Dictionary<string, FehlenderEintrag>(StringComparer.OrdinalIgnoreCase);
        var abgerechnet = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        string sql = """
            SELECT e.id, e.datum, e.mitarbeiter_id, e.av_mitarbeiter_id, m.anzeigename AS name, e.auftrag_nr, e.taetigkeit,
                   e.ort, e.hinweis, o.kuerzel AS org, s.symbol
            FROM einsatz e
            JOIN mitarbeiter m ON m.id = e.mitarbeiter_id
            JOIN erledigt_status s ON s.id = e.status_id
            LEFT JOIN org o ON o.id = e.org_id
            WHERE e.datum >= @ab AND e.abteilung_id = @abteilung
              AND e.auftrag_nr IS NOT NULL AND e.auftrag_nr <> ''
              AND s.symbol IN (@f1, @f2, @f3)
            ORDER BY e.datum, e.id
            """;
        Abfrage(sql, r =>
        {
            string nr = (Text(r, "auftrag_nr") ?? "").Trim();
            string symbol = Text(r, "symbol") ?? "";
            if (symbol == "abgerechnet") { abgerechnet.Add(nr); return; }
            fertig[nr] = new FehlenderEintrag(Zahl(r, "id")!.Value, Datumshilfe.AusDatenbank(r["datum"]), Zahl(r, "mitarbeiter_id")!.Value, Zahl(r, "av_mitarbeiter_id"),
                                              Text(r, "name") ?? "", nr, Text(r, "taetigkeit"), Text(r, "ort"), Text(r, "hinweis"), Text(r, "org"), symbol);
        }, ("@ab", Datumshilfe.FuerDatenbank(ab)), ("@abteilung", _einstellungen.AbteilungId), ("@f1", "fertig"), ("@f2", "➽ Fertige"), ("@f3", "abgerechnet"));
        return fertig.Where(p => !abgerechnet.Contains(p.Key)).Select(p => p.Value).OrderBy(e => e.Datum).ToList();
    }

    /// <summary>
    /// 1.710 (Anwender 26.12.2026): alle Einträge von „ab“ bis „bis“ mit leerer Spalte Erledigt (ohne Abwesend),
    /// für das rote Ausrufezeichen hinter dem Namen. Die Feinprüfung macht <see cref="Rueckmeldung.Pflicht"/>.
    /// 1.757 (E8): nur die gezeigte Abteilung, damit die Zahl zu den hellroten Feldern im Plan passt.
    /// </summary>
    public List<Rueckmeldung.PlanZeileDaten> OffeneRueckmeldungenAlle(DateOnly ab, DateOnly bis)
    {
        var liste = new List<Rueckmeldung.PlanZeileDaten>();
        if (bis < ab) return liste;
        string sql = """
            SELECT e.datum, e.mitarbeiter_id, e.av_mitarbeiter_id, e.auftrag_nr, e.taetigkeit, e.hinweis, o.kuerzel AS org
            FROM einsatz e
            LEFT JOIN org o ON o.id = e.org_id
            WHERE e.abteilung_id = @abteilung
              AND e.datum >= @ab AND e.datum <= @bis AND e.status_id IS NULL AND e.mitarbeiter_id IS NOT NULL
              AND (o.id IS NULL OR o.ist_abwesend = 0)
            """;
        Abfrage(sql, r => liste.Add(new Rueckmeldung.PlanZeileDaten(Datumshilfe.AusDatenbank(r["datum"]), Zahl(r, "mitarbeiter_id"),
                    Zahl(r, "av_mitarbeiter_id"), Text(r, "auftrag_nr"), Text(r, "taetigkeit"), Text(r, "hinweis"), Text(r, "org"))),
                ("@ab", Datumshilfe.FuerDatenbank(ab)), ("@bis", Datumshilfe.FuerDatenbank(bis)), ("@abteilung", _einstellungen.AbteilungId));
        return liste;
    }
}
