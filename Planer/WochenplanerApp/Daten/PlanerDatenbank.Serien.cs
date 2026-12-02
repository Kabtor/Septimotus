// =====================================================================
//  PlanerDatenbank.Serien.cs – Serientermine anlegen und entfernen
// =====================================================================
//  Noch ein Teil der Klasse PlanerDatenbank (partial, siehe Schreiben.cs).
//
//  So funktioniert eine Serie:
//    1. Die Regel und der Inhalt kommen als EINE Zeile in die Tabelle
//       serientermin (die "Vorlage").
//    2. Für jeden Tag der Serie entsteht ein ganz normaler Eintrag in
//       einsatz, der auf die Vorlage zeigt (einsatz.serientermin_id).
//       Im Plan sind das Zeilen wie alle anderen; man kann sie einzeln
//       ändern oder löschen.
//    3. Ändert man einen Termin von Hand, merkt sich die Datenbank das
//       (einsatz.serie_geaendert = 1). Entfernt man später die Serie,
//       bleiben solche Termine auf Wunsch stehen.
//
//  Steht an einem Tag schon etwas, kommt wie im alten Planer eine
//  weitere Zeile dazu, und am Ende gibt es eine Liste dieser Tage.
//  Alles geschieht in EINER Transaktion: entweder die ganze Serie
//  oder gar nichts.
// =====================================================================

namespace Wochenplaner.Daten;

/// <summary>Was beim Anlegen einer Serie herauskam.</summary>
public record SerienErgebnis(int SerienId, List<int> EinsatzIds, List<DateOnly> SchonBelegt);

/// <summary>Überblick über eine Serie (für die Frage "was soll entfernt werden?").</summary>
public record SerienUeberblick(int SerienId, DateOnly Von, DateOnly Bis, string Beschreibung,
                               int Gesamt, int AbTag, int AbTagGeaendert);

/// <summary>Eine gespeicherte Serie: Regel, für wen, und der Inhalt (zum Wieder-Öffnen im Serienfenster).</summary>
public record SerienVorlage(int Id, SerienRegel Regel, int? MitarbeiterId, int? StandortId,
                            Dictionary<string, object?> Inhalt);

/// <summary>
/// Alles, was "Serie ändern" getan hat, damit Strg + Z / Strg + Y es zurück- und
/// wieder vornehmen können. Entfernt = alte Termine, Neu = neue Termine (beide komplett gesichert),
/// Umgehaengt = von Hand geänderte Termine, die stehen blieben und jetzt zur neuen Serie gehören.
/// </summary>
public record SerienAenderung(int AltId, int NeuId, string AltEnde, string NeuEnde,
                              List<EinsatzSicherung> Entfernt, List<EinsatzSicherung> Neu,
                              List<int> Umgehaengt, List<DateOnly> Behalten, List<DateOnly> SchonBelegt);

public partial class PlanerDatenbank
{
    /// <summary>Diese Spalten kann eine Serie füllen (stehen in serientermin UND einsatz).</summary>
    public static readonly string[] SerienSpalten =
    {
        "org_id", "av_mitarbeiter_id", "fahrzeug_id", "taetigkeit", "ort", "ort_link",
        "hinweis", "zeit", "auftrag_nr", "produkt"
    };

    /// <summary>
    /// Formatierung von Tätigkeit und Hinweis (einzelne Wörter fett, Farbe ..., als HTML wie
    /// einsatz_format.text_html). Im Inhalt als "taetigkeit_html"/"hinweis_html" -> Feld in einsatz_format.
    /// In serientermin stehen sie in eigenen Spalten (Version 9), damit "Serie ändern" sie wieder zeigt.
    /// </summary>
    public static readonly IReadOnlyDictionary<string, string> SerienHtml = new Dictionary<string, string>
    {
        ["taetigkeit_html"] = "taetigkeit", ["hinweis_html"] = "hinweis",
    };

    /// <summary>Hat serientermin schon die Spalten für die Formatierung (Version 9)?</summary>
    private bool HatSerienHtml => SpaltenVon("serientermin").Contains("taetigkeit_html");

    /// <summary>
    /// Legt eine Serie an: die Vorlage in serientermin und je Tag einen Eintrag.
    /// inhalt: (Spalte, Wert), Spalten aus SerienSpalten.
    /// </summary>
    public SerienErgebnis SerieAnlegen(SerienRegel regel, IReadOnlyList<DateOnly> tage,
                                       int? mitarbeiterId, int? standortId, int? benutzerId,
                                       params (string Spalte, object? Wert)[] inhalt) =>
        Schreiben(s => SerieAnlegenIn(s, regel, tage, mitarbeiterId, standortId, benutzerId, inhalt));

    /// <summary>Wie SerieAnlegen, aber in einer schon laufenden Transaktion (auch für "Serie ändern").</summary>
    private SerienErgebnis SerieAnlegenIn(Schreiber s, SerienRegel regel, IReadOnlyList<DateOnly> tage,
                                          int? mitarbeiterId, int? standortId, int? benutzerId,
                                          (string Spalte, object? Wert)[] inhalt)
    {
        if ((mitarbeiterId == null) == (standortId == null))
            throw new ArgumentException("Eine Serie gehört entweder zu einer Person oder zu einem Standort.");
        if (tage.Count == 0)
            throw new ArgumentException("Die Serie hat keinen Tag.");
        foreach (var (spalte, _) in inhalt)
            if (!SerienSpalten.Contains(spalte) && !SerienHtml.ContainsKey(spalte))
                throw new ArgumentException($"Spalte '{spalte}' gibt es in einer Serie nicht.");

        // Formatierung (HTML) getrennt: sie gehört nicht in einsatz, sondern in einsatz_format
        var formate = inhalt.Where(w => SerienHtml.ContainsKey(w.Spalte) && Leer(w.Wert) != null)
                            .Select(w => (Feld: SerienHtml[w.Spalte], Html: (string)w.Wert!)).ToList();
        // Nur Spalten mit Inhalt übernehmen (leere Felder bleiben NULL)
        var gefuellt = inhalt.Where(w => !SerienHtml.ContainsKey(w.Spalte) && Leer(w.Wert) != null).ToArray();
        // In die Vorlage kommt die Formatierung nur, wenn es die Spalten schon gibt
        var vorlageWerte = HatSerienHtml
            ? gefuellt.Concat(inhalt.Where(w => SerienHtml.ContainsKey(w.Spalte) && Leer(w.Wert) != null)).ToArray()
            : gefuellt;
        string neueId = IstSqlite ? "SELECT last_insert_rowid();" : "SELECT CAST(SCOPE_IDENTITY() AS INT);";
        bool[] wt = regel.Wochentage ?? new bool[7];

        string vorlageSql = $"""
            INSERT INTO serientermin (mitarbeiter_id, standort_id, art, start_datum, end_datum, intervall,
                                      montag, dienstag, mittwoch, donnerstag, freitag, samstag, sonntag,
                                      monatstag, nter, wochentag, feiertage_auslassen,
                                      erstellt_von_id, erstellt_am
                                      {string.Concat(vorlageWerte.Select(w => ", " + w.Spalte))})
            VALUES (@ma, @st, @art, @von, @bis, @intervall,
                    @mo, @di, @mi, @do, @fr, @sa, @so,
                    @monatstag, @nter, @wochentag, @feiertage,
                    @ich, @jetzt
                    {string.Concat(vorlageWerte.Select((_, i) => $", @w{i}"))});
            {neueId}
            """;
        var vorlageParameter = new List<(string, object?)>
        {
            ("@ma", mitarbeiterId), ("@st", standortId), ("@art", regel.Art),
            ("@von", Datumshilfe.FuerDatenbank(regel.Von)), ("@bis", Datumshilfe.FuerDatenbank(regel.Bis)),
            ("@intervall", Math.Max(1, regel.Intervall)),
            ("@mo", wt[0] ? 1 : 0), ("@di", wt[1] ? 1 : 0), ("@mi", wt[2] ? 1 : 0), ("@do", wt[3] ? 1 : 0),
            ("@fr", wt[4] ? 1 : 0), ("@sa", wt[5] ? 1 : 0), ("@so", wt[6] ? 1 : 0),
            ("@monatstag", regel.Art == "monat_tag_x" ? regel.Monatstag : null),
            ("@nter", regel.Art == "monat_nter_wochentag" ? regel.Nter : null),
            ("@wochentag", regel.Art == "monat_nter_wochentag" ? regel.Wochentag : null),
            ("@feiertage", regel.FeiertageAuslassen ? 1 : 0),
            ("@ich", benutzerId), ("@jetzt", Jetzt()),
        };
        vorlageParameter.AddRange(vorlageWerte.Select((w, i) => ($"@w{i}", Leer(w.Wert))));

        // Jeder Eintrag bekommt den Inhalt und (wie im alten Planer) "Eingetragen von"
        var eintragWerte = gefuellt.ToList();
        if (benutzerId != null)
        {
            eintragWerte.Add(("eingetragen_von_id", benutzerId));
            eintragWerte.Add(("eingetragen_am", Jetzt()));
        }

        {
            int serienId = Convert.ToInt32(s.Wert(vorlageSql, vorlageParameter.ToArray()));
            var ids = new List<int>();
            var belegt = new List<DateOnly>();
            foreach (var tag in tage)
            {
                // Steht an dem Tag schon etwas? (wie "Kollision" im alten Planer)
                if (s.Wert("""
                           SELECT COUNT(*) FROM einsatz
                           WHERE datum = @datum
                             AND ((@ma IS NOT NULL AND mitarbeiter_id = @ma) OR (@st IS NOT NULL AND standort_id = @st))
                           """,
                           ("@datum", Datumshilfe.FuerDatenbank(tag)), ("@ma", mitarbeiterId), ("@st", standortId))
                    is { } n && Convert.ToInt32(n) > 0)
                    belegt.Add(tag);

                int id = EinsatzEinfuegen(s, tag, mitarbeiterId, standortId, benutzerId, serienId, eintragWerte.ToArray());
                // Formatierung wie bei einer Zelle im Planer (einsatz_format.text_html)
                foreach (var (feld, html) in formate)
                    s.Ausfuehren("INSERT INTO einsatz_format (einsatz_id, feld, text_html) VALUES (@id, @feld, @html)",
                                 ("@id", id), ("@feld", feld), ("@html", html));
                ids.Add(id);
            }
            return new SerienErgebnis(serienId, ids, belegt);
        }
    }

    /// <summary>
    /// Nimmt eine gerade angelegte Serie komplett zurück (für Strg + Z):
    /// alle ihre Einträge und die Vorlage.
    /// </summary>
    public void SerieZuruecknehmen(int serienId)
    {
        Schreiben(s =>
        {
            foreach (var z in s.Zeilen("SELECT id FROM einsatz WHERE serientermin_id = @s", ("@s", serienId)))
                LoeschenIn(s, Convert.ToInt32(z["id"]));
            return s.Ausfuehren("DELETE FROM serientermin WHERE id = @s", ("@s", serienId));
        });
    }

    /// <summary>Zahlen zu einer Serie: wie viele Termine gesamt, ab einem Tag, davon von Hand geändert.</summary>
    public SerienUeberblick? LadeSerie(int serienId, DateOnly abTag)
    {
        SerienUeberblick? ergebnis = null;
        Abfrage("""
                SELECT s.*,
                  (SELECT COUNT(*) FROM einsatz e WHERE e.serientermin_id = s.id) AS gesamt,
                  (SELECT COUNT(*) FROM einsatz e WHERE e.serientermin_id = s.id AND e.datum >= @ab) AS ab_tag,
                  (SELECT COUNT(*) FROM einsatz e WHERE e.serientermin_id = s.id AND e.datum >= @ab
                                                    AND e.serie_geaendert = 1) AS ab_tag_geaendert
                FROM serientermin s WHERE s.id = @s
                """,
                r =>
                {
                    var regel = new SerienRegel(
                        Art: Text(r, "art") ?? "",
                        Von: Datum(r, "start_datum"),
                        Bis: Datum(r, "end_datum"),
                        Intervall: Zahl(r, "intervall") ?? 1,
                        Wochentage: new[] { "montag", "dienstag", "mittwoch", "donnerstag", "freitag", "samstag", "sonntag" }
                                    .Select(t => JaNein(r, t)).ToArray(),
                        Monatstag: Zahl(r, "monatstag"),
                        Nter: Zahl(r, "nter"),
                        Wochentag: Zahl(r, "wochentag"));
                    ergebnis = new SerienUeberblick(serienId, regel.Von, regel.Bis, Serienmuster.Beschreibung(regel),
                                                    Zahl(r, "gesamt") ?? 0, Zahl(r, "ab_tag") ?? 0,
                                                    Zahl(r, "ab_tag_geaendert") ?? 0);
                },
                ("@s", serienId), ("@ab", Datumshilfe.FuerDatenbank(abTag)));
        return ergebnis;
    }

    /// <summary>
    /// Entfernt die Termine einer Serie ab einem Tag (abTag = null: alle).
    /// auchGeaenderte = false: von Hand geänderte Termine bleiben stehen.
    /// Ergebnis: Sicherungen der gelöschten Einträge (für Strg + Z).
    /// Die Vorlage selbst bleibt; sie wird mit der allgemeinen Löschfrist aufgeräumt.
    /// </summary>
    public List<EinsatzSicherung> SerieEntfernen(int serienId, DateOnly? abTag, bool auchGeaenderte)
    {
        return Schreiben(s =>
        {
            var zeilen = s.Zeilen("""
                                  SELECT id FROM einsatz
                                  WHERE serientermin_id = @s
                                    AND (@ab IS NULL OR datum >= @ab)
                                    AND (@alle = 1 OR serie_geaendert = 0)
                                  """,
                                  ("@s", serienId),
                                  ("@ab", abTag is { } t ? Datumshilfe.FuerDatenbank(t) : null),
                                  ("@alle", auchGeaenderte ? 1 : 0));
            var sicherungen = new List<EinsatzSicherung>();
            foreach (var z in zeilen)
            {
                int id = Convert.ToInt32(z["id"]);
                if (SichernIn(s, id) is { } sicherung) sicherungen.Add(sicherung);
                LoeschenIn(s, id);
            }
            return sicherungen;
        });
    }

    // =================================================================
    //  Serie ändern
    // =================================================================

    /// <summary>Liest eine Serie mit Regel und Inhalt (zum Öffnen im Serienfenster). null = gibt es nicht.</summary>
    public SerienVorlage? LadeSerienVorlage(int serienId)
    {
        SerienVorlage? vorlage = null;
        Abfrage("SELECT * FROM serientermin WHERE id = @s", r =>
        {
            var regel = new SerienRegel(
                Art: Text(r, "art") ?? "arbeitstag",
                Von: Datum(r, "start_datum"),
                Bis: Datum(r, "end_datum"),
                Intervall: Zahl(r, "intervall") ?? 1,
                Wochentage: new[] { "montag", "dienstag", "mittwoch", "donnerstag", "freitag", "samstag", "sonntag" }
                            .Select(t => JaNein(r, t)).ToArray(),
                Monatstag: Zahl(r, "monatstag"),
                Nter: Zahl(r, "nter"),
                Wochentag: Zahl(r, "wochentag"),
                FeiertageAuslassen: JaNein(r, "feiertage_auslassen"));
            var inhalt = new Dictionary<string, object?>();
            foreach (var spalte in SerienSpalten)
                inhalt[spalte] = r.IsDBNull(r.GetOrdinal(spalte)) ? null : r.GetValue(r.GetOrdinal(spalte));
            // Formatierung (Version 9; ältere Datenbank: keine)
            foreach (var spalte in SerienHtml.Keys)
                if (Enumerable.Range(0, r.FieldCount).Any(i => r.GetName(i) == spalte))
                    inhalt[spalte] = Text(r, spalte);
            vorlage = new SerienVorlage(serienId, regel, Zahl(r, "mitarbeiter_id"), Zahl(r, "standort_id"), inhalt);
        }, ("@s", serienId));
        return vorlage;
    }

    /// <summary>
    /// Ändert eine Serie ab einem Tag: dem angeklickten Termin (abTag) oder dem neuen
    /// Datum Start, je nachdem, was früher liegt. So verschwindet beim Verschieben nach
    /// hinten auch der alte Termin (vorher blieb er stehen, weil nur ab Datum Start entfernt wurde).
    ///   1. Die alten, nicht von Hand geänderten Termine ab diesem Tag werden entfernt.
    ///   2. Von Hand geänderte Termine bleiben stehen und gehören ab jetzt zur neuen Serie;
    ///      an ihren Tagen wird kein zusätzlicher Termin angelegt.
    ///   3. Die alte Serie endet am Tag davor, die neue beginnt mit regel.Von.
    ///   4. Die neuen Termine werden angelegt.
    /// Alles in einer Transaktion. Ergebnis: alles, was Strg + Z / Strg + Y brauchen.
    /// </summary>
    public SerienAenderung SerieAendern(int altId, DateOnly abTag, SerienRegel regel, IReadOnlyList<DateOnly> tage,
                                        int? mitarbeiterId, int? standortId, int? benutzerId,
                                        params (string Spalte, object? Wert)[] inhalt)
    {
        DateOnly abDatum = abTag < regel.Von ? abTag : regel.Von;
        string ab = Datumshilfe.FuerDatenbank(abDatum);
        return Schreiben(s =>
        {
            // Datum immer als Text 'JJJJ-MM-TT' (SQL Server liefert ein Datum, SQLite Text)
            string DatumText(string spalte) =>
                s.Wert($"SELECT {spalte} FROM serientermin WHERE id = @s", ("@s", altId)) is { } wert
                    ? Datumshilfe.FuerDatenbank(Datumshilfe.AusDatenbank(wert))
                    : throw new InvalidOperationException("Diese Serie gibt es nicht mehr.");
            string altEnde = DatumText("end_datum");
            string altStart = DatumText("start_datum");

            // 1. alte, unveränderte Termine ab dem Tag entfernen (vorher sichern)
            var entfernt = new List<EinsatzSicherung>();
            foreach (var z in s.Zeilen("SELECT id FROM einsatz WHERE serientermin_id = @s AND datum >= @ab AND serie_geaendert = 0",
                                       ("@s", altId), ("@ab", ab)))
            {
                int id = Convert.ToInt32(z["id"]);
                if (SichernIn(s, id) is { } sicherung) entfernt.Add(sicherung);
                LoeschenIn(s, id);
            }

            // 2. von Hand geänderte Termine ab dem Tag: bleiben, an diesen Tagen nichts Neues
            var behalten = s.Zeilen("SELECT id, datum FROM einsatz WHERE serientermin_id = @s AND datum >= @ab",
                                    ("@s", altId), ("@ab", ab));
            var behaltenTage = behalten.Select(z => Datumshilfe.AusDatenbank(z["datum"]!)).ToHashSet();
            var neueTage = tage.Where(t => !behaltenTage.Contains(t)).ToList();

            // 3. alte Serie endet am Tag davor (aber nie vor ihrem Beginn)
            var tagDavor = abDatum.AddDays(-1);
            string neuEnde = string.CompareOrdinal(Datumshilfe.FuerDatenbank(tagDavor), altStart) < 0
                ? altStart : Datumshilfe.FuerDatenbank(tagDavor);
            if (string.CompareOrdinal(neuEnde, altEnde) < 0)
                s.Ausfuehren("UPDATE serientermin SET end_datum = @e WHERE id = @s", ("@e", neuEnde), ("@s", altId));
            else
                neuEnde = altEnde;

            // 4. neue Serie (Vorlage + Termine)
            if (neueTage.Count == 0)
                throw new ArgumentException("An allen Tagen der Serie stehen schon von Hand geänderte Termine.");
            var ergebnis = SerieAnlegenIn(s, regel, neueTage, mitarbeiterId, standortId, benutzerId, inhalt);
            foreach (var z in behalten)
                s.Ausfuehren("UPDATE einsatz SET serientermin_id = @neu WHERE id = @id",
                             ("@neu", ergebnis.SerienId), ("@id", Convert.ToInt32(z["id"])));

            var neu = ergebnis.EinsatzIds.Select(id => SichernIn(s, id)!).ToList();
            return new SerienAenderung(altId, ergebnis.SerienId, altEnde, neuEnde, entfernt, neu,
                                       behalten.Select(z => Convert.ToInt32(z["id"])).ToList(),
                                       behaltenTage.OrderBy(t => t).ToList(), ergebnis.SchonBelegt);
        });
    }

    /// <summary>
    /// Nimmt "Serie ändern" zurück (rueckwaerts = true, Strg + Z) oder macht es wieder (Strg + Y).
    /// Die IDs bleiben dabei immer dieselben.
    /// </summary>
    public void SerieAenderungAnwenden(SerienAenderung a, bool rueckwaerts)
    {
        var weg = rueckwaerts ? a.Neu : a.Entfernt;
        var her = rueckwaerts ? a.Entfernt : a.Neu;
        Schreiben(s =>
        {
            foreach (var sicherung in weg) LoeschenIn(s, Convert.ToInt32(sicherung.Einsatz["id"]));
            foreach (var sicherung in her) WiederherstellenIn(s, sicherung);
            foreach (var id in a.Umgehaengt)
                s.Ausfuehren("UPDATE einsatz SET serientermin_id = @s WHERE id = @id",
                             ("@s", rueckwaerts ? a.AltId : a.NeuId), ("@id", id));
            s.Ausfuehren("UPDATE serientermin SET end_datum = @e WHERE id = @s",
                         ("@e", rueckwaerts ? a.AltEnde : a.NeuEnde), ("@s", a.AltId));
            return 0;
        });
    }
}

// =====================================================================
//  Serien, die zusammen angelegt wurden (Serie für mehrere Personen)
// =====================================================================
//  Legt man mit "＋" eine Serie für mehrere Personen an, bekommt jede ihre
//  eigene Serie. Damit man sie später gemeinsam ändern oder entfernen kann,
//  tragen alle dieselbe Nummer in serientermin.gruppe_id (= ID der ersten
//  Serie). Datenbankmodell Version 7.
//  VBA-Vergleich: eine gemeinsame "Vorgangsnummer" in einer Spalte.
// =====================================================================

/// <summary>Eine Serie aus derselben Gruppe: für wen.</summary>
public record SerienGeschwister(int SerienId, int? MitarbeiterId, int? StandortId, string Name);

public partial class PlanerDatenbank
{
    private bool HatSerienGruppe => SpaltenVon("serientermin").Contains("gruppe_id");

    /// <summary>Fasst Serien zu einer Gruppe zusammen (gruppe_id = kleinste ID).</summary>
    public void SerienGruppieren(IReadOnlyCollection<int> serienIds)
    {
        if (serienIds.Count < 2 || !HatSerienGruppe) return;
        int gruppe = serienIds.Min();
        Schreiben(s =>
        {
            foreach (int id in serienIds)
                s.Ausfuehren("UPDATE serientermin SET gruppe_id = @g WHERE id = @id", ("@g", gruppe), ("@id", id));
            return 0;
        });
    }

    /// <summary>
    /// Alle Serien derselben Gruppe (mit der Serie selbst), die noch Termine im Plan haben.
    /// Keine Gruppe: nur die Serie selbst.
    /// </summary>
    public List<SerienGeschwister> LadeSerienGeschwister(int serienId)
    {
        var liste = new List<SerienGeschwister>();
        if (!HatSerienGruppe) return liste;
        Abfrage("""
            SELECT s.id, s.mitarbeiter_id, s.standort_id, COALESCE(m.anzeigename, st.name) AS name
            FROM serientermin s
            JOIN serientermin ich ON ich.id = @s
            LEFT JOIN mitarbeiter m ON m.id = s.mitarbeiter_id
            LEFT JOIN standort st ON st.id = s.standort_id
            WHERE (s.id = ich.id OR (ich.gruppe_id IS NOT NULL AND s.gruppe_id = ich.gruppe_id))
              AND EXISTS (SELECT 1 FROM einsatz e WHERE e.serientermin_id = s.id)
            ORDER BY name
            """, r => liste.Add(new SerienGeschwister(Zahl(r, "id")!.Value, Zahl(r, "mitarbeiter_id"),
                                                      Zahl(r, "standort_id"), Text(r, "name") ?? "")),
            ("@s", serienId));
        return liste;
    }
}
