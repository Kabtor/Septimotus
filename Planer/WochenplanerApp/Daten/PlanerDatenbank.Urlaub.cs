// =====================================================================
//  PlanerDatenbank.Urlaub.cs – Urlaub beantragen, genehmigen, Sperren
// =====================================================================
//  Ablauf (Datenbankmodell Version 6):
//    1. Jemand beantragt Urlaub (Knopf "Urlaub"): Es entsteht eine Zeile
//       in urlaubsantrag (status 'beantragt') und für jeden Arbeitstag ein
//       einsatz mit Org "Abwesend", der auf den Antrag zeigt.
//       Aus Datenschutzgründen steht nirgends "Urlaub".
//    2. Solange beantragt, sehen nur Steuerer (Recht 'urlaub') und der
//       Antragsteller die Tage; in Org steht "beantragt" (hellblau).
//    3. Ein Steuerer genehmigt (dann ganz normal "Abwesend") oder lehnt ab
//       (dann werden die Tage gelöscht, der Antrag bleibt als Nachweis).
//  Urlaubssperren: an diesen Tagen kann man keinen Urlaub beantragen.
//
//  VBA-Vergleich: wie ein Blatt "Anträge" mit Status-Spalte, und jeder
//  Tag im Wochenblatt zeigt per SVERWEIS, ob er noch beantragt ist.
// =====================================================================

namespace Wochenplaner.Daten;

/// <summary>
/// Eine Urlaubssperre. Für wen sie gilt:
///   Personen gefüllt  = nur für diese Personen (Team oder die Person aus einem Hinweis),
///   sonst PlangruppeId = nur diese Plangruppe, leer = für alle.
/// Plangruppe ist der Text zum Anzeigen ("NOR", "Team", "Muster" ...).
/// </summary>
public record Urlaubssperre(int Id, DateOnly Von, DateOnly Bis, int? PlangruppeId, string? Plangruppe, string? Grund,
                            IReadOnlySet<int>? Personen = null)
{
    /// <summary>Gilt die Sperre für diese Person (in dieser Plangruppe)? mitarbeiterId leer = Gruppenzeile.</summary>
    public bool GiltFuer(int? plangruppeId, int? mitarbeiterId) =>
        Personen != null ? mitarbeiterId != null && Personen.Contains(mitarbeiterId.Value)
                         : PlangruppeId == null || PlangruppeId == plangruppeId;
}

/// <summary>Ein Urlaubsantrag mit seinen Tagen (Einsätzen).</summary>
public record Urlaubsantrag(int Id, int MitarbeiterId, string Name, DateOnly Von, DateOnly Bis,
                            string Status, List<int> EinsatzIds, List<DateOnly> Tage);

/// <summary>Ein entfernter Antrag (Zeile aus urlaubsantrag) mit seinen Tagen, für Strg + Y.</summary>
public record UrlaubsantragSicherung(Dictionary<string, object?> Antrag, List<EinsatzSicherung> Tage);

/// <summary>Was beim Genehmigen/Ablehnen passiert ist (für Strg + Z).</summary>
public record UrlaubEntscheidung(int AntragId, bool Genehmigt, List<EinsatzSicherung> Geloescht);

public partial class PlanerDatenbank
{
    public const string UrlaubBeantragt = "beantragt";
    public const string UrlaubGenehmigt = "genehmigt";
    public const string UrlaubAbgelehnt = "abgelehnt";

    /// <summary>Gibt es die Tabellen für den Urlaub schon? (ältere Datenbank, nur lesen: nein)</summary>
    public bool HatUrlaub
    {
        get
        {
            try { return SpaltenVon("einsatz").Contains("urlaubsantrag_id"); }
            catch (Exception stillerFehler) { Fehlerprotokoll.Schreiben(stillerFehler); return false; }
        }
    }

    // =================================================================
    //  Rechte
    // =================================================================

    /// <summary>
    /// Hat der Mitarbeiter heute eine Rolle mit diesem Recht (Tabelle rolle_recht)?
    /// Eine befristete Rolle (z. B. Vertretung als Steuerer) zählt nur in ihrem Zeitraum.
    /// </summary>
    /// <summary>
    /// 1.269: Hat heute irgendjemand eine Rolle mit dem Recht 'erweiterungen' (Administrator)? Solange niemand, darf ein Steuerer mit
    /// "Rollen vergeben" den ersten Administrator bestimmen (sonst käme nach dem Update keiner an die Rolle).
    /// </summary>
    public bool GibtEsAdministrator()
    {
        const string sql = """
            SELECT COUNT(*) FROM mitarbeiter_rolle mr
            JOIN rolle_recht rr ON rr.rolle_id = mr.rolle_id
            JOIN mitarbeiter m ON m.id = mr.mitarbeiter_id
            WHERE rr.recht_code = 'erweiterungen'
              AND (mr.gueltig_von IS NULL OR mr.gueltig_von <= @heute)
              AND (mr.gueltig_bis IS NULL OR mr.gueltig_bis >= @heute)
              AND (m.gueltig_bis IS NULL OR m.gueltig_bis >= @heute)
            """;
        bool ja = false;
        Abfrage(sql, r => ja = Convert.ToInt32(r.GetValue(0)) > 0,
                ("@heute", Datumshilfe.FuerDatenbank(DateOnly.FromDateTime(DateTime.Today))));
        return ja;
    }

    public bool HatRecht(int mitarbeiterId, string recht) =>
        GrunddatenWert($"recht|{mitarbeiterId}|{recht}|{HeuteText}", () => HatRechtLesen(mitarbeiterId, recht));   // 1.444

    private bool HatRechtLesen(int mitarbeiterId, string recht)
    {
        const string sql = """
            SELECT COUNT(*) FROM mitarbeiter_rolle mr
            JOIN rolle_recht rr ON rr.rolle_id = mr.rolle_id
            WHERE mr.mitarbeiter_id = @m AND rr.recht_code = @r
              AND (mr.gueltig_von IS NULL OR mr.gueltig_von <= @heute)
              AND (mr.gueltig_bis IS NULL OR mr.gueltig_bis >= @heute)
            """;
        bool ja = false;
        Abfrage(sql, r => ja = Convert.ToInt32(r.GetValue(0)) > 0,
                ("@m", mitarbeiterId), ("@r", recht),
                ("@heute", Datumshilfe.FuerDatenbank(DateOnly.FromDateTime(DateTime.Today))));
        return ja;
    }

    /// <summary>Alle Mitarbeiter, die heute diese Rolle haben (z. B. "Ausbilder").</summary>
    public HashSet<int> MitRolle(string rolle) =>
        GrunddatenGemerkt($"mitrolle|{rolle}|{HeuteText}", () => MitRolleLesen(rolle), s => new HashSet<int>(s));   // 1.444

    private HashSet<int> MitRolleLesen(string rolle)
    {
        var ids = new HashSet<int>();
        Abfrage("""
            SELECT mr.mitarbeiter_id FROM mitarbeiter_rolle mr JOIN rolle r ON r.id = mr.rolle_id
            WHERE r.name = @r
              AND (mr.gueltig_von IS NULL OR mr.gueltig_von <= @heute)
              AND (mr.gueltig_bis IS NULL OR mr.gueltig_bis >= @heute)
            """, r => ids.Add(Convert.ToInt32(r.GetValue(0))),
            ("@r", rolle), ("@heute", Datumshilfe.FuerDatenbank(DateOnly.FromDateTime(DateTime.Today))));
        return ids;
    }

    // =================================================================
    //  Urlaubssperren
    // =================================================================

    /// <summary>Alle Sperren, die den Zeitraum berühren.</summary>
    public List<Urlaubssperre> LadeUrlaubssperren(DateOnly von, DateOnly bis)
    {
        var liste = new List<Urlaubssperre>();
        if (!HatUrlaub) return liste;
        // Version 8: Sperre für eine Qualifikation (das Team, Einstellung team_qualifikation)
        bool mitQuali = HatSperreFuerTeam;
        string team = mitQuali ? TeamText : "";
        string quali = mitQuali ? "s.qualifikation_id" : "NULL";
        string sql = $"""
            SELECT s.id, s.von, s.bis, s.plangruppe_id, p.name AS plangruppe, s.grund, {quali} AS qualifikation_id
            FROM urlaubssperre s
            LEFT JOIN plangruppe p ON p.id = s.plangruppe_id
            WHERE s.abteilung_id = @abteilung AND s.bis >= @von AND s.von <= @bis
            ORDER BY s.von, s.bis
            """;
        Abfrage(sql, r =>
            {
                int? q = Zahl(r, "qualifikation_id");
                liste.Add(new Urlaubssperre(Zahl(r, "id")!.Value, Datum(r, "von"), Datum(r, "bis"),
                                            q == null ? Zahl(r, "plangruppe_id") : null,
                                            q == null ? Text(r, "plangruppe") : team, Text(r, "grund"),
                                            q == null ? null : MitQualifikation(q.Value)));
            },
                ("@abteilung", _einstellungen.AbteilungId),
                ("@von", Datumshilfe.FuerDatenbank(von)), ("@bis", Datumshilfe.FuerDatenbank(bis)));

        // Zweiter Weg (Wunsch, 26.11.2026): steht im Hinweis eines Eintrags das Wort
        // "Urlaubssperre", ist an diesem Tag auch Sperre. In einer Infozeile gilt sie für die
        // Gruppe dieses Standorts, in einer Personenzeile nur für diese Person (Wunsch, 26.11.2026:
        // "für alle" geht über die Urlaubssperren im Zahnrad).
        // Diese Sperren haben eine negative ID (= minus Einsatz-ID): löschen = den Hinweis ändern.
        const string ausHinweis = """
            SELECT e.id, e.datum, e.hinweis, e.mitarbeiter_id, m.anzeigename,
                   p.id AS plangruppe_id, p.name AS plangruppe
            FROM einsatz e
            LEFT JOIN mitarbeiter m ON m.id = e.mitarbeiter_id
            LEFT JOIN plangruppe p ON e.mitarbeiter_id IS NULL AND e.standort_id IS NOT NULL AND p.standort_id = e.standort_id
            WHERE e.abteilung_id = @abteilung AND e.datum BETWEEN @von AND @bis
              AND LOWER(e.hinweis) LIKE '%urlaubssperre%'
            ORDER BY e.datum
            """;
        Abfrage(ausHinweis, r =>
            {
                var tag = Datum(r, "datum");
                int? person = Zahl(r, "mitarbeiter_id");
                string? hinweis = Text(r, "hinweis")?.Replace("\r", "").Replace("\n", " ").Trim();
                liste.Add(person != null
                    ? new Urlaubssperre(-Zahl(r, "id")!.Value, tag, tag, null, Text(r, "anzeigename"), hinweis, new HashSet<int> { person.Value })
                    : new Urlaubssperre(-Zahl(r, "id")!.Value, tag, tag, Zahl(r, "plangruppe_id"), Text(r, "plangruppe"), hinweis));
            },
            ("@abteilung", _einstellungen.AbteilungId),
            ("@von", Datumshilfe.FuerDatenbank(von)), ("@bis", Datumshilfe.FuerDatenbank(bis)));
        return liste.OrderBy(x => x.Von).ToList();
    }

    /// <summary>
    /// 1.261: Qualifikation, die das Team ausmacht (Einstellung team_qualifikation, z. B. "Team-Quali").
    /// null = kein Team eingestellt.
    /// </summary>
    public string? TeamQualifikation =>
        LadeEinstellungswerte().GetValueOrDefault("team_qualifikation") is { } q && q.Trim() != "" ? q.Trim() : null;

    /// <summary>So steht das Team in Listen und Knöpfen (Einstellung team_name, sonst die Qualifikation), z. B. "Team".</summary>
    public string TeamName =>
        LadeEinstellungswerte().GetValueOrDefault("team_name") is { } n && n.Trim() != "" ? n.Trim() : TeamQualifikation ?? "Team";

    /// <summary>So steht eine Sperre für das Team in Listen, z. B. "Team".</summary>
    public string TeamText => TeamName + "-Team";

    /// <summary>Gibt es schon die Spalte urlaubssperre.qualifikation_id (Version 8)?</summary>
    public bool HatSperreFuerTeam
    {
        get
        {
            try { return HatUrlaub && SpaltenVon("urlaubssperre").Contains("qualifikation_id"); }
            catch (Exception stillerFehler) { Fehlerprotokoll.Schreiben(stillerFehler); return false; }
        }
    }

    /// <summary>ID einer Qualifikation über den Namen (z. B. "Team-Quali"), null = gibt es nicht.</summary>
    public int? QualifikationId(string name)
    {
        int? id = null;
        Abfrage("SELECT id FROM qualifikation WHERE name = @n", r => id = Convert.ToInt32(r.GetValue(0)), ("@n", name));
        return id;
    }

    /// <summary>Alle Mitarbeiter mit dieser Qualifikation (eine Zeile in mitarbeiter_qualifikation = "Ja").</summary>
    public HashSet<int> MitQualifikation(int qualifikationId)
    {
        var ids = new HashSet<int>();
        Abfrage("SELECT mitarbeiter_id FROM mitarbeiter_qualifikation WHERE qualifikation_id = @q",
                r => ids.Add(Convert.ToInt32(r.GetValue(0))), ("@q", qualifikationId));
        return ids;
    }

    /// <summary>Das Team: alle mit der Team-Qualifikation (leer, wenn keine eingestellt ist oder es sie nicht gibt).</summary>
    public HashSet<int> TeamMitglieder()
    {
        if (TeamQualifikation is not { } name) return new HashSet<int>();
        var q = QualifikationId(name);
        return q == null ? new HashSet<int>() : MitQualifikation(q.Value);
    }

    /// <summary>
    /// Neue Sperre. plangruppeId leer = alle; qualifikationId gefüllt = nur wer diese
    /// Qualifikation hat (das Team), dann bleibt plangruppeId leer.
    /// </summary>
    public int UrlaubssperreSpeichern(DateOnly von, DateOnly bis, int? plangruppeId, string? grund, int? benutzerId,
                                      int? qualifikationId = null)
    {
        if (bis < von) throw new ArgumentException("Das Ende liegt vor dem Anfang.");
        string neueId = IstSqlite ? "SELECT last_insert_rowid();" : "SELECT CAST(SCOPE_IDENTITY() AS INT);";
        string spalte = qualifikationId != null ? ", qualifikation_id" : "";
        string wert = qualifikationId != null ? ", @quali" : "";
        return Schreiben(s => Convert.ToInt32(s.Wert($"""
            INSERT INTO urlaubssperre (abteilung_id, von, bis, plangruppe_id, grund, eingetragen_von_id, eingetragen_am{spalte})
            VALUES (@abteilung, @von, @bis, @gruppe, @grund, @ich, @jetzt{wert});
            {neueId}
            """, ("@abteilung", _einstellungen.AbteilungId), ("@von", Datumshilfe.FuerDatenbank(von)),
                 ("@bis", Datumshilfe.FuerDatenbank(bis)), ("@gruppe", qualifikationId != null ? null : plangruppeId),
                 ("@grund", Leer(grund)), ("@ich", benutzerId), ("@jetzt", Jetzt()), ("@quali", qualifikationId))));
    }

    public void UrlaubssperreLoeschen(int id) =>
        Schreiben(s => s.Ausfuehren("DELETE FROM urlaubssperre WHERE id = @id", ("@id", id)));

    // =================================================================
    //  Beantragen
    // =================================================================

    /// <summary>Die Org "Abwesend" (erste aktive Org mit ist_abwesend = 1, nicht vertraulich).</summary>
    public int? AbwesendOrgId()
    {
        int? id = null;
        string ohne = SpaltenVon("org").Contains("nur_steuerer") ? "AND nur_steuerer = 0" : "";
        Abfrage($"SELECT MIN(id) FROM org WHERE ist_abwesend = 1 AND aktiv = 1 {ohne}",
                r => id = r.IsDBNull(0) ? null : Convert.ToInt32(r.GetValue(0)));
        return id;
    }

    /// <summary>
    /// Org für Urlaubstage: "Urlaub" (sehen nur Steuerer, alle anderen "Abwesend").
    /// Gibt es sie nicht (ältere Datenbank), "Abwesend".
    /// </summary>
    public int? UrlaubOrgId()
    {
        int? id = null;
        if (SpaltenVon("org").Contains("nur_steuerer"))
            Abfrage("SELECT MIN(id) FROM org WHERE kuerzel = 'Urlaub' AND aktiv = 1 AND ist_abwesend = 1",
                    r => id = r.IsDBNull(0) ? null : Convert.ToInt32(r.GetValue(0)));
        return id ?? AbwesendOrgId();
    }

    /// <summary>
    /// Legt den Antrag an und für jeden Tag einen Abwesend-Eintrag. Alles in einer
    /// Transaktion: entweder ganz oder gar nicht. Ergebnis: Antrag-ID.
    /// </summary>
    public int UrlaubBeantragen(int mitarbeiterId, int? plangruppeId, IReadOnlyList<DateOnly> tage, int? benutzerId)
    {
        if (tage.Count == 0) throw new ArgumentException("Keine Tage ausgewählt.");
        int org = UrlaubOrgId() ?? throw new InvalidOperationException("Es gibt keine Org „Abwesend“ (org.ist_abwesend = 1).");
        string neueId = IstSqlite ? "SELECT last_insert_rowid();" : "SELECT CAST(SCOPE_IDENTITY() AS INT);";
        var sortiert = tage.Distinct().OrderBy(t => t).ToList();
        // 1.66: Tage, an denen die Person schon abwesend ist (auch schon beantragt), nicht noch einmal beantragen.
        // Sonst stehen zwei Urlaubseinträge am selben Tag, und der beantragte ist im Abwesenheitsplaner
        // unter dem genehmigten versteckt (nicht mehr zu entscheiden).
        var schonDa = SchonAbwesend(mitarbeiterId, sortiert[0], sortiert[^1]);
        sortiert = sortiert.Where(t => !schonDa.Contains(t)).ToList();
        if (sortiert.Count == 0) throw new InvalidOperationException("An diesen Tagen bist du schon abwesend eingetragen oder hast schon Urlaub beantragt.");
        var sperren = LadeUrlaubssperren(sortiert[0], sortiert[^1]);

        return Schreiben(s =>
        {
            // Sicherheitsnetz: liegt ein Tag in einer Sperre (Tabelle oder Hinweis), gar nichts speichern
            foreach (var t in sortiert)
                if (sperren.Any(x => t >= x.Von && t <= x.Bis && x.GiltFuer(plangruppeId, mitarbeiterId)))
                    throw new InvalidOperationException($"Am {Datumshilfe.Anzeige(t)} ist Urlaubssperre.");

            int antrag = Convert.ToInt32(s.Wert($"""
                INSERT INTO urlaubsantrag (abteilung_id, mitarbeiter_id, von, bis, status, beantragt_am)
                VALUES (@abteilung, @m, @von, @bis, 'beantragt', @jetzt);
                {neueId}
                """, ("@abteilung", _einstellungen.AbteilungId), ("@m", mitarbeiterId),
                     ("@von", Datumshilfe.FuerDatenbank(sortiert[0])), ("@bis", Datumshilfe.FuerDatenbank(sortiert[^1])),
                     ("@jetzt", Jetzt())));

            UrlaubTageEinfuegenIn(s, antrag, mitarbeiterId, org, sortiert, benutzerId);
            return antrag;
        });
    }

    /// <summary>Je Tag einen Abwesend-Eintrag anlegen, der zum Antrag gehört (in einer laufenden Transaktion).</summary>
    private void UrlaubTageEinfuegenIn(Schreiber s, int antrag, int mitarbeiterId, int org, IEnumerable<DateOnly> tage, int? benutzerId)
    {
        foreach (var t in tage)
        {
            int id = EinsatzEinfuegen(s, t, mitarbeiterId, null, benutzerId, null, new (string, object?)[]
            {
                ("org_id", org),
                ("eingetragen_von_id", benutzerId),
                ("eingetragen_am", Jetzt()),
            });
            s.Ausfuehren("UPDATE einsatz SET urlaubsantrag_id = @a WHERE id = @id", ("@a", antrag), ("@id", id));
        }
    }

    /// <summary>Tage, an denen die Person schon einen Abwesenheits-/Urlaubseintrag hat (abgelehnte zählen nicht).</summary>
    /// <param name="ohneAntrag">Tage dieses Antrags nicht mitzählen (beim Ändern des eigenen Antrags)</param>
    private HashSet<DateOnly> SchonAbwesend(int mitarbeiterId, DateOnly von, DateOnly bis, int ohneAntrag = 0)
    {
        var tage = new HashSet<DateOnly>();
        Abfrage("""
            SELECT x.datum FROM einsatz x JOIN org o ON o.id = x.org_id
            WHERE x.mitarbeiter_id = @m AND x.datum >= @von AND x.datum <= @bis AND o.ist_abwesend = 1
              AND COALESCE(x.urlaubsantrag_id, 0) <> @ohne
              AND (x.urlaubsantrag_id IS NULL
                   OR EXISTS (SELECT 1 FROM urlaubsantrag b WHERE b.id = x.urlaubsantrag_id AND b.status <> 'abgelehnt'))
            """, r => tage.Add(Datum(r, "datum")),
            ("@m", mitarbeiterId), ("@von", Datumshilfe.FuerDatenbank(von)), ("@bis", Datumshilfe.FuerDatenbank(bis)), ("@ohne", ohneAntrag));
        return tage;
    }

    /// <summary>
    /// 1.66 – Aufräumen (beim Öffnen des Abwesenheitsplaners durch einen Steuerer):
    /// Ein beantragter Tag, an dem die Person schon anders abwesend ist (genehmigter Urlaub,
    /// Abwesend, Krank oder ein älterer Antrag für denselben Tag), ist doppelt und wird entfernt.
    /// Ein offener Antrag ohne Tage wird gelöscht. Ergebnis: Text je Fund für die Meldung.
    /// VBA-Vergleich: doppelte Zeilen suchen und die jüngere löschen.
    /// </summary>
    public List<string> DoppelteUrlaubstageAufraeumen()
    {
        var bericht = new List<string>();
        if (!HatUrlaub) return bericht;
        Schreiben(s =>
        {
            var doppelt = s.Zeilen("""
                SELECT e.id, e.datum, e.urlaubsantrag_id, m.anzeigename
                FROM einsatz e
                JOIN urlaubsantrag a ON a.id = e.urlaubsantrag_id AND a.status = 'beantragt'
                JOIN mitarbeiter m ON m.id = e.mitarbeiter_id
                WHERE EXISTS (
                    SELECT 1 FROM einsatz x JOIN org o ON o.id = x.org_id
                    WHERE x.mitarbeiter_id = e.mitarbeiter_id AND x.datum = e.datum AND x.id <> e.id
                      AND o.ist_abwesend = 1
                      AND (x.urlaubsantrag_id IS NULL
                           OR EXISTS (SELECT 1 FROM urlaubsantrag b WHERE b.id = x.urlaubsantrag_id
                                      AND b.id <> e.urlaubsantrag_id
                                      AND (b.status = 'genehmigt' OR (b.status = 'beantragt' AND b.id < e.urlaubsantrag_id)))))
                """);
            var antraege = new HashSet<int>();
            foreach (var z in doppelt)
            {
                LoeschenIn(s, Convert.ToInt32(z["id"]));
                antraege.Add(Convert.ToInt32(z["urlaubsantrag_id"]));
                bericht.Add($"{z["anzeigename"]}, {Datumshilfe.Anzeige(Datumshilfe.AusDatenbank(z["datum"]!))}: Tag war schon eingetragen");
            }
            // Von/Bis der betroffenen Anträge an die übrigen Tage anpassen
            foreach (int a in antraege)
                s.Ausfuehren("""
                    UPDATE urlaubsantrag
                    SET von = COALESCE((SELECT MIN(datum) FROM einsatz WHERE urlaubsantrag_id = @a), von),
                        bis = COALESCE((SELECT MAX(datum) FROM einsatz WHERE urlaubsantrag_id = @a), bis)
                    WHERE id = @a
                    """, ("@a", a));
            // Offene Anträge ganz ohne Tage löschen (nichts mehr zu entscheiden)
            foreach (var z in s.Zeilen("""
                SELECT a.id, m.anzeigename, a.von FROM urlaubsantrag a JOIN mitarbeiter m ON m.id = a.mitarbeiter_id
                WHERE a.status = 'beantragt' AND NOT EXISTS (SELECT 1 FROM einsatz e WHERE e.urlaubsantrag_id = a.id)
                """))
            {
                s.Ausfuehren("DELETE FROM urlaubsantrag WHERE id = @a", ("@a", z["id"]));
                if (!antraege.Contains(Convert.ToInt32(z["id"])))
                    bericht.Add($"{z["anzeigename"]}, Antrag ab {Datumshilfe.Anzeige(Datumshilfe.AusDatenbank(z["von"]!))}: hatte keine Tage mehr");
            }
            return 0;
        });
        return bericht;
    }

    /// <summary>Lädt einen Antrag samt seiner Tage. null = gibt es nicht.</summary>
    public Urlaubsantrag? LadeUrlaubsantrag(int id)
    {
        Urlaubsantrag? antrag = null;
        Abfrage("""
            SELECT a.id, a.mitarbeiter_id, m.anzeigename, a.von, a.bis, a.status
            FROM urlaubsantrag a JOIN mitarbeiter m ON m.id = a.mitarbeiter_id
            WHERE a.id = @id
            """, r => antrag = new Urlaubsantrag(Zahl(r, "id")!.Value, Zahl(r, "mitarbeiter_id")!.Value,
                                                 Text(r, "anzeigename") ?? "", Datum(r, "von"), Datum(r, "bis"),
                                                 Text(r, "status") ?? "", new(), new()),
            ("@id", id));
        if (antrag == null) return null;
        Abfrage("SELECT id, datum FROM einsatz WHERE urlaubsantrag_id = @id ORDER BY datum",
                r => { antrag.EinsatzIds.Add(Zahl(r, "id")!.Value); antrag.Tage.Add(Datum(r, "datum")); }, ("@id", id));
        return antrag;
    }

    // =================================================================
    //  Genehmigen / Ablehnen
    // =================================================================

    /// <summary>
    /// Genehmigen: Status 'genehmigt', die Tage bleiben (normal "Abwesend").
    /// Ablehnen: die Tage werden gelöscht (gesichert für Strg + Z), Status 'abgelehnt'.
    /// </summary>
    public UrlaubEntscheidung UrlaubEntscheiden(int antragId, bool genehmigt, int? benutzerId)
    {
        return Schreiben(s =>
        {
            // Zuerst den Status setzen, aber NUR wenn der Antrag noch "beantragt" ist.
            // Hat ein anderer Steuerer schon entschieden, ändert das UPDATE 0 Zeilen:
            // dann bricht alles ab (die Transaktion wird zurückgerollt), nichts wird gelöscht.
            int geaendert = s.Ausfuehren("""
                UPDATE urlaubsantrag SET status = @status, entschieden_von_id = @ich, entschieden_am = @jetzt
                WHERE id = @a AND status = @beantragt
                """, ("@status", genehmigt ? UrlaubGenehmigt : UrlaubAbgelehnt), ("@ich", benutzerId),
                     ("@jetzt", Jetzt()), ("@a", antragId), ("@beantragt", UrlaubBeantragt));
            if (geaendert == 0) throw new UrlaubSchonEntschiedenException();
            var geloescht = new List<EinsatzSicherung>();
            if (!genehmigt)
            {
                var ids = s.Zeilen("SELECT id FROM einsatz WHERE urlaubsantrag_id = @a", ("@a", antragId))
                           .Select(z => Convert.ToInt32(z["id"])).ToList();
                foreach (int id in ids)
                {
                    if (SichernIn(s, id) is { } sicherung) geloescht.Add(sicherung);
                    LoeschenIn(s, id);
                }
            }
            return new UrlaubEntscheidung(antragId, genehmigt, geloescht);
        });
    }

    // =================================================================
    //  Nur einzelne Tage eines Antrags entscheiden (Antrag teilen)
    // =================================================================
    //  Beispiel: 5 Tage beantragt, der Steuerer genehmigt nur den Mittwoch.
    //  Dann bekommt der Mittwoch einen eigenen Antrag (gleicher Antragsteller,
    //  gleiches "beantragt am"), über den entschieden wird. Die übrigen Tage
    //  bleiben im alten Antrag und bleiben beantragt.
    //  VBA-Vergleich: eine Zeile in zwei aufteilen, bevor man sie einfärbt.
    // =================================================================

    /// <summary>Über den Antrag hat inzwischen schon jemand anders entschieden.</summary>
    public class UrlaubSchonEntschiedenException()
        : Exception("Über diesen Antrag wurde inzwischen schon entschieden (vielleicht von einem anderen Steuerer). Der Plan wird neu geladen.");

    /// <summary>Was das Teilen getan hat (für Strg + Z).</summary>
    public record UrlaubTeilung(int AltId, int NeuId, DateOnly AltVon, DateOnly AltBis);

    /// <summary>
    /// Nimmt die angegebenen Tage aus dem Antrag heraus in einen neuen Antrag (Status beantragt).
    /// Ergebnis: neue Antrag-ID und die alten Grenzen (von/bis) zum Zurücknehmen.
    /// </summary>
    public UrlaubTeilung UrlaubsantragTeilen(int antragId, IReadOnlyCollection<DateOnly> tage)
    {
        if (tage.Count == 0) throw new ArgumentException("Keine Tage angegeben.");
        string neueId = IstSqlite ? "SELECT last_insert_rowid();" : "SELECT CAST(SCOPE_IDENTITY() AS INT);";
        var alt = LadeUrlaubsantrag(antragId) ?? throw new InvalidOperationException("Den Antrag gibt es nicht mehr.");
        var rest = alt.Tage.Where(t => !tage.Contains(t)).ToList();
        if (rest.Count == 0) throw new InvalidOperationException("Das wären alle Tage, dafür muss man nicht teilen.");
        var raus = alt.Tage.Where(tage.Contains).ToList();
        if (raus.Count == 0) throw new InvalidOperationException("Diese Tage gehören nicht zum Antrag.");

        return Schreiben(s =>
        {
            int neu = Convert.ToInt32(s.Wert($"""
                INSERT INTO urlaubsantrag (abteilung_id, mitarbeiter_id, von, bis, status, beantragt_am)
                SELECT abteilung_id, mitarbeiter_id, @von, @bis, 'beantragt', beantragt_am
                FROM urlaubsantrag WHERE id = @alt;
                {neueId}
                """, ("@von", Datumshilfe.FuerDatenbank(raus.Min())), ("@bis", Datumshilfe.FuerDatenbank(raus.Max())),
                     ("@alt", antragId)));
            foreach (var t in raus)
                s.Ausfuehren("UPDATE einsatz SET urlaubsantrag_id = @neu WHERE urlaubsantrag_id = @alt AND datum = @t",
                             ("@neu", neu), ("@alt", antragId), ("@t", Datumshilfe.FuerDatenbank(t)));
            s.Ausfuehren("UPDATE urlaubsantrag SET von = @von, bis = @bis WHERE id = @alt",
                         ("@von", Datumshilfe.FuerDatenbank(rest.Min())), ("@bis", Datumshilfe.FuerDatenbank(rest.Max())),
                         ("@alt", antragId));
            return new UrlaubTeilung(antragId, neu, alt.Von, alt.Bis);
        });
    }

    /// <summary>Strg + Z nach dem Teilen: Tage zurück in den alten Antrag, neuen Antrag löschen.</summary>
    public void UrlaubsantragZusammenfuehren(UrlaubTeilung t)
    {
        Schreiben(s =>
        {
            s.Ausfuehren("UPDATE einsatz SET urlaubsantrag_id = @alt WHERE urlaubsantrag_id = @neu",
                         ("@alt", t.AltId), ("@neu", t.NeuId));
            s.Ausfuehren("DELETE FROM urlaubsantrag WHERE id = @neu", ("@neu", t.NeuId));
            return s.Ausfuehren("UPDATE urlaubsantrag SET von = @von, bis = @bis WHERE id = @alt",
                                ("@von", Datumshilfe.FuerDatenbank(t.AltVon)), ("@bis", Datumshilfe.FuerDatenbank(t.AltBis)),
                                ("@alt", t.AltId));
        });
    }

    /// <summary>Strg + Z: Antrag wieder auf "beantragt", gelöschte Tage zurückholen.</summary>
    public void UrlaubEntscheidungZuruecknehmen(UrlaubEntscheidung e)
    {
        Schreiben(s =>
        {
            foreach (var sicherung in e.Geloescht) WiederherstellenIn(s, sicherung);
            return s.Ausfuehren("""
                UPDATE urlaubsantrag SET status = 'beantragt', entschieden_von_id = NULL, entschieden_am = NULL
                WHERE id = @a
                """, ("@a", e.AntragId));
        });
    }

    /// <summary>Strg + Y nach Strg + Z: dieselbe Entscheidung noch einmal.</summary>
    public UrlaubEntscheidung UrlaubEntscheidungWiederholen(UrlaubEntscheidung e, int? benutzerId) =>
        UrlaubEntscheiden(e.AntragId, e.Genehmigt, benutzerId);

    /// <summary>Strg + Z nach dem Beantragen: Antrag samt Tagen ganz entfernen (gesichert für Strg + Y).</summary>
    public UrlaubsantragSicherung UrlaubsantragEntfernen(int antragId)
    {
        return Schreiben(s =>
        {
            var sicherung = AntragTageLoeschenIn(s, antragId);
            s.Ausfuehren("DELETE FROM urlaubsantrag WHERE id = @a", ("@a", antragId));
            return sicherung;
        });
    }

    /// <summary>Sichert den Antrag (Zeile wie sie ist) und löscht seine Tage (gesichert). Die Antragszeile bleibt.</summary>
    private UrlaubsantragSicherung AntragTageLoeschenIn(Schreiber s, int antragId)
    {
        var antrag = s.Zeilen("SELECT * FROM urlaubsantrag WHERE id = @a", ("@a", antragId));
        var geloescht = new List<EinsatzSicherung>();
        foreach (var z in s.Zeilen("SELECT id FROM einsatz WHERE urlaubsantrag_id = @a", ("@a", antragId)))
        {
            int id = Convert.ToInt32(z["id"]);
            if (SichernIn(s, id) is { } sicherung) geloescht.Add(sicherung);
            LoeschenIn(s, id);
        }
        return new UrlaubsantragSicherung(antrag.Count > 0 ? antrag[0] : new(), geloescht);
    }

    /// <summary>Strg + Y: den entfernten Antrag mit derselben ID und seinen Tagen zurückholen.</summary>
    public void UrlaubsantragWiederherstellen(UrlaubsantragSicherung sicherung)
    {
        Schreiben(s =>
        {
            if (sicherung.Antrag.Count > 0)
            {
                var namen = sicherung.Antrag.Keys.ToList();
                if (!IstSqlite) s.Ausfuehren("SET IDENTITY_INSERT urlaubsantrag ON");
                s.Ausfuehren($"INSERT INTO urlaubsantrag ({string.Join(", ", namen)}) " +
                             $"VALUES ({string.Join(", ", namen.Select((_, i) => "@p" + i))})",
                             namen.Select((n, i) => ("@p" + i, sicherung.Antrag[n])).ToArray());
                if (!IstSqlite) s.Ausfuehren("SET IDENTITY_INSERT urlaubsantrag OFF");
            }
            foreach (var t in sicherung.Tage) WiederherstellenIn(s, t);
            return 0;
        });
    }

    // =================================================================
    //  Nachrüsten älterer Datenbanken (aus SchemaErgaenzen aufgerufen)
    // =================================================================

    /// <summary>SQL, um Version 6 (Urlaub) in einer älteren Datenbank nachzurüsten.</summary>
    private List<string> UrlaubSchemaErgaenzen()
    {
        var neu = new List<string>();
        if (SpaltenVon("einsatz").Contains("urlaubsantrag_id")) return neu;
        string id = IstSqlite ? "INTEGER PRIMARY KEY" : "INT IDENTITY(1,1) PRIMARY KEY";
        string jetzt = IstSqlite ? "CURRENT_TIMESTAMP" : "SYSDATETIME()";
        neu.Add($"""
            CREATE TABLE urlaubsantrag (
                id                 {id},
                abteilung_id       INT NOT NULL REFERENCES abteilung (id),
                mitarbeiter_id     INT NOT NULL REFERENCES mitarbeiter (id),
                von                DATE NOT NULL,
                bis                DATE NOT NULL,
                status             NVARCHAR(20) NOT NULL DEFAULT 'beantragt'
                                   CHECK (status IN ('beantragt', 'genehmigt', 'abgelehnt')),
                beantragt_am       DATETIME NOT NULL DEFAULT {jetzt},
                entschieden_von_id INT NULL REFERENCES mitarbeiter (id),
                entschieden_am     DATETIME NULL,
                CHECK (bis >= von))
            """);
        neu.Add("CREATE INDEX ix_urlaubsantrag_status ON urlaubsantrag (abteilung_id, status)");
        neu.Add($"""
            CREATE TABLE urlaubssperre (
                id                 {id},
                abteilung_id       INT NOT NULL REFERENCES abteilung (id),
                von                DATE NOT NULL,
                bis                DATE NOT NULL,
                plangruppe_id      INT NULL REFERENCES plangruppe (id),
                qualifikation_id   INT NULL REFERENCES qualifikation (id),
                grund              NVARCHAR(200) NULL,
                eingetragen_von_id INT NULL REFERENCES mitarbeiter (id),
                eingetragen_am     DATETIME NOT NULL DEFAULT {jetzt},
                CHECK (bis >= von))
            """);
        neu.Add("ALTER TABLE einsatz ADD urlaubsantrag_id INT NULL REFERENCES urlaubsantrag (id)");
        neu.Add("CREATE INDEX ix_einsatz_urlaub ON einsatz (urlaubsantrag_id)");
        // Recht 'urlaub' für Steuerer und Administrator
        neu.Add("""
            INSERT INTO recht (code, beschreibung)
            SELECT 'urlaub', 'Urlaubsanträge sehen, genehmigen und ablehnen, Urlaubssperren eintragen'
            WHERE NOT EXISTS (SELECT 1 FROM recht WHERE code = 'urlaub')
            """);
        neu.Add("""
            INSERT INTO rolle_recht (rolle_id, recht_code)
            SELECT r.id, 'urlaub' FROM rolle r
            WHERE r.name IN ('Steuerer', 'Administrator')
              AND NOT EXISTS (SELECT 1 FROM rolle_recht rr WHERE rr.rolle_id = r.id AND rr.recht_code = 'urlaub')
            """);
        return neu;
    }
}
