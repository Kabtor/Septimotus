// =====================================================================
//  PlanerDatenbank.Abteilungen.cs – mehrere Abteilungen in einer Datenbank (1.285)
// =====================================================================
//  Wunsch 04.12.2026: Eine zweite Abteilung arbeitet in derselben
//  Datenbank. Jede sieht nur ihre eigenen Daten; Steuerer und Admins
//  können oben am Abteilungsnamen in eine andere Abteilung umschalten.
//
//  Was gehört zu einer Abteilung?
//    * Einträge, Standorte, Plangruppen, Rollenzuordnung, Urlaub ... :
//      eigene Spalte abteilung_id (gab es schon)
//    * Mitarbeiter, Fahrzeuge, Geräte: über ihren Standort
//    * Einstellungen, Rollen, Qualifikationen, Fahrzeuggruppen, Orgs
//      ohne Abteilung: gemeinsam für alle (Entscheidung 04.12.2026,
//      "eine Firma")
//
//  Die aktuelle Abteilung steht in _einstellungen.AbteilungId. Beim
//  Umschalten ändert sich nur dieser Wert (im Speicher, nicht in der
//  json-Datei); alle Abfragen fragen ihn jedes Mal neu ab.
//  VBA-Vergleich: eine globale Variable AktAbteilung statt einer Konstante.
// =====================================================================

using Wochenplaner.Plan;

namespace Wochenplaner.Daten;

/// <summary>Eine Abteilung (Tabelle abteilung).</summary>
public record AbteilungInfo(int Id, string Name);

/// <summary>Person aus einer anderen Abteilung, die im Plan auftaucht (z. B. als AV zugeteilt).</summary>
public record FremdePerson(int Id, string Name, string? IdNummer, int? AbteilungId, string? Abteilung);

/// <summary>Feste Infozeile einer Plangruppe (Grunddaten › Standorte und Gruppen › Infozeilen).</summary>
public record Infozeile(int Id, int PlangruppeId, string Name, int Sortierung);

/// <summary>Daten eines Fahrzeugs für das Fenster "Fahrzeug einer anderen Abteilung".</summary>
public record FahrzeugBlatt(int Id, string Bezeichnung, string? Kennzeichen, string? Standort, string? Abteilung,
                            string? Gruppe, string? Fuehrerschein, string? Qualifikation, string? Fahrer,
                            int? Gewicht, bool? Allrad, decimal? Hoehe, decimal? Kran, string? Bemerkung,
                            string? Bild, List<string> Merkmale, List<(DateOnly Tag, string Wer, string Abteilung)> Belegung);

public partial class PlanerDatenbank
{
    // =================================================================
    //  Welche Abteilungen gibt es, welche ist gerade gewählt?
    // =================================================================

    /// <summary>Die gerade gezeigte Abteilung.</summary>
    public int AbteilungId => _einstellungen.AbteilungId;

    /// <summary>Alle aktiven Abteilungen, nach Name.</summary>
    public List<AbteilungInfo> LadeAbteilungen()
    {
        var liste = GrunddatenGemerkt("abteilungen", AbteilungenLesen, l => new List<AbteilungInfo>(l));   // 1.444
        _mehrere = liste.Count > 1;
        return liste;
    }

    private List<AbteilungInfo> AbteilungenLesen()
    {
        var liste = new List<AbteilungInfo>();
        Abfrage("SELECT id, name FROM abteilung WHERE aktiv = 1 ORDER BY name",
                r => liste.Add(new AbteilungInfo(Zahl(r, "id")!.Value, Text(r, "name") ?? "")));
        return liste;
    }

    /// <summary>
    /// Gibt es mehr als eine aktive Abteilung? Nur dann lädt der Plan fremde Einträge nach
    /// (bei einer Abteilung kostet das so keine einzige Abfrage mehr). Einmal fragen, dann merken.
    /// </summary>
    public bool MehrereAbteilungen
    {
        get
        {
            if (_mehrere is bool b) return b;
            try { LadeAbteilungen(); } catch (Exception stillerFehler) { Fehlerprotokoll.Schreiben(stillerFehler); _mehrere = false; }
            return _mehrere ?? false;
        }
    }
    private bool? _mehrere;

    /// <summary>Name der gerade gezeigten Abteilung (leer, wenn unbekannt).</summary>
    public string AbteilungName(int? id = null)
    {
        string name = "";
        Abfrage("SELECT name FROM abteilung WHERE id = @id", r => name = Text(r, "name") ?? "",
                ("@id", id ?? _einstellungen.AbteilungId));
        return name;
    }

    /// <summary>
    /// Heimatabteilung einer Person: die Abteilung ihres Standorts heute (Abordnung zählt nicht,
    /// deshalb die größte Priorität = Stammstandort zuletzt ... hier: der Stammstandort).
    /// null = kein Standort.
    /// </summary>
    public int? HeimAbteilung(int mitarbeiterId) =>
        GrunddatenWert($"heim|{mitarbeiterId}|{HeuteText}", () => HeimAbteilungLesen(mitarbeiterId));   // 1.444

    private int? HeimAbteilungLesen(int mitarbeiterId)
    {
        int? abteilung = null;
        Abfrage("""
            SELECT s.abteilung_id
            FROM mitarbeiter_standort ms JOIN standort s ON s.id = ms.standort_id
            WHERE ms.mitarbeiter_id = @m
              AND (ms.gueltig_von IS NULL OR ms.gueltig_von <= @heute)
              AND (ms.gueltig_bis IS NULL OR ms.gueltig_bis >= @heute)
            ORDER BY ms.prioritaet DESC
            """, r => abteilung ??= Zahl(r, "abteilung_id"),
            ("@m", mitarbeiterId), ("@heute", Datumshilfe.FuerDatenbank(DateOnly.FromDateTime(DateTime.Today))));
        return abteilung;
    }

    /// <summary>
    /// In eine andere Abteilung umschalten (nur im Speicher). Gemerkte Wochen gehören zur alten
    /// Abteilung, deshalb vergessen.
    /// </summary>
    public void AbteilungWechseln(int abteilungId)
    {
        if (_einstellungen.AbteilungId == abteilungId) return;
        _einstellungen.AbteilungId = abteilungId;
        SpeicherNeuWaehlen();   // 1.423: Gemerktes der neuen Abteilung (gemeinsam für alle Fenster)
        _lagerGemerkt = null;
    }

    /// <summary>
    /// Neue Abteilung anlegen (Grunddaten › Einstellungen, nur Administratoren). Optional mit einem
    /// ersten Standort samt Plangruppe, damit die neue Abteilung gleich eine Infozeile hat.
    /// Orgs, Rollen, Qualifikationen und Einstellungen sind gemeinsam und müssen nicht kopiert werden.
    /// Ergebnis: Id der neuen Abteilung.
    /// </summary>
    public int AbteilungAnlegen(string name, string? ersterStandort)
    {
        name = (name ?? "").Trim();
        if (name.Length == 0) throw new InvalidOperationException("Bitte einen Namen für die Abteilung eingeben.");
        int id = Schreiben(s =>
        {
            if (Convert.ToInt32(s.Wert("SELECT COUNT(*) FROM abteilung WHERE name = @n", ("@n", name))) > 0)
                throw new InvalidOperationException($"Die Abteilung „{name}“ gibt es schon.");
            int neu = Convert.ToInt32(s.Wert($"INSERT INTO abteilung (name, aktiv) VALUES (@n, 1); {NeueIdSql}", ("@n", name)));
            // Den Änderungszähler (Tabelle aenderung) legt der erste Schreibvorgang selbst an.
            if (!string.IsNullOrWhiteSpace(ersterStandort))
            {
                string st = ersterStandort.Trim();
                int standort = Convert.ToInt32(s.Wert($"INSERT INTO standort (abteilung_id, name, aktiv) VALUES (@a, @n, 1); {NeueIdSql}",
                                                      ("@a", neu), ("@n", st)));
                s.Ausfuehren("INSERT INTO plangruppe (abteilung_id, name, standort_id, sortierung, aktiv) VALUES (@a, @n, @s, 10, 1)",
                             ("@a", neu), ("@n", st), ("@s", standort));
            }
            return neu;
        });
        _mehrere = null;
        return id;
    }

    /// <summary>Abteilung umbenennen (Grunddaten › Einstellungen, nur Administratoren).</summary>
    public void AbteilungUmbenennen(int id, string name)
    {
        name = (name ?? "").Trim();
        if (name.Length == 0) throw new InvalidOperationException("Bitte einen Namen eingeben.");
        Schreiben(s =>
        {
            if (Convert.ToInt32(s.Wert("SELECT COUNT(*) FROM abteilung WHERE name = @n AND id <> @id", ("@n", name), ("@id", id))) > 0)
                throw new InvalidOperationException($"Die Abteilung „{name}“ gibt es schon.");
            return s.Ausfuehren("UPDATE abteilung SET name = @n WHERE id = @id", ("@n", name), ("@id", id));
        });
    }

    /// <summary>Verständliche Namen der Tabellen für die Meldung "wird noch benutzt".</summary>
    private static readonly Dictionary<string, string> TabellenNamen = new(StringComparer.OrdinalIgnoreCase)
    {
        ["einsatz"] = "Einträge im Plan", ["mitarbeiter_standort"] = "Mitarbeiter an Standorten", ["fahrzeug"] = "Fahrzeuge",
        ["ausruestung"] = "Anhänger und Geräte", ["mitarbeiter_rolle"] = "Rollen von Mitarbeitern", ["urlaubsantrag"] = "Urlaubsanträge",
        ["urlaubssperre"] = "Urlaubssperren", ["serientermin"] = "Serien", ["auftrag"] = "Aufträge", ["org"] = "Org-Werte",
        ["rolle"] = "Rollen (Plangruppe)", ["bereitschaft"] = "Bereitschaften",
    };

    /// <summary>
    /// 1.288 (Wunsch 04.12.2026): Abteilung löschen (nur Administratoren). Geht nur, wenn nichts mehr
    /// an ihr hängt: keine Einträge, Mitarbeiter, Fahrzeuge, Geräte, Rollen, Urlaub, Aufträge ...
    /// Ihre Standorte, Plangruppen und festen Infozeilen werden mit gelöscht (die legt "Neue Abteilung"
    /// selbst an). Die gerade gezeigte und die letzte Abteilung lassen sich nicht löschen.
    /// Geprüft wird jede Tabelle mit einer Spalte abteilung_id, standort_id oder plangruppe_id, so
    /// fällt auch eine später neu hinzugekommene Tabelle nicht durch.
    /// VBA-Vergleich: erst mit CountIf in allen Blättern nachsehen, ob die Abteilung noch vorkommt,
    /// und nur bei 0 überall die Zeile löschen.
    /// </summary>
    public void AbteilungLoeschen(int id)
    {
        if (id == _einstellungen.AbteilungId)
            throw new InvalidOperationException("Die gerade gezeigte Abteilung kann man nicht löschen. Erst oben am Namen in eine andere umschalten.");
        if (LadeAbteilungen().Count <= 1) throw new InvalidOperationException("Die letzte Abteilung kann man nicht löschen.");
        string name = AbteilungName(id);

        var benutzt = AbteilungBenutzt(TabellenMitSpalten(), sql => { int n = 0; Abfrage(sql, r => n = Convert.ToInt32(r.GetValue(0)), ("@a", id)); return n; });
        if (benutzt.Count > 0)
            throw new InvalidOperationException($"Die Abteilung „{name}“ wird noch benutzt und bleibt deshalb:\n\n" + string.Join("\n", benutzt) +
                                                "\n\nErst dort Mitarbeiter, Fahrzeuge, Geräte und Einträge entfernen oder in eine andere Abteilung verschieben.");
        // Vorher nachsehen, welche Tabellen es gibt (nicht mitten im Schreiben lesen)
        bool infoDa = TabelleDa("infozeile"), rpDa = TabelleDa("rolle_plangruppe"), aeDa = TabelleDa("aenderung");
        bool sitzungDa = TabelleDa("sitzung") && SpaltenVon("sitzung").Contains("zeile_standort_id");
        // 1.525: Merkliste der Automatik und die faire Verteilung dieser Abteilung gehen mit
        var verteilung = new[] { "wochen_automatik", "verteilung_mitglied", "verteilung_regel", "verteilung_konto" }.Where(TabelleDa).ToList();
        Schreiben(s =>
        {
            foreach (var t in verteilung) s.Ausfuehren($"DELETE FROM {t} WHERE abteilung_id = @a", ("@a", id));
            s.Ausfuehren($"DELETE FROM einstellung WHERE schluessel LIKE 'verteilung\\_{id}\\_%' ESCAPE '\\'", ("@a", id));
            if (infoDa)
                s.Ausfuehren("DELETE FROM infozeile WHERE plangruppe_id IN (SELECT id FROM plangruppe WHERE abteilung_id = @a)", ("@a", id));
            if (rpDa) s.Ausfuehren("DELETE FROM rolle_plangruppe WHERE abteilung_id = @a", ("@a", id));
            if (sitzungDa)
                s.Ausfuehren("UPDATE sitzung SET zeile_standort_id = NULL WHERE zeile_standort_id IN (SELECT id FROM standort WHERE abteilung_id = @a)", ("@a", id));
            s.Ausfuehren("DELETE FROM plangruppe WHERE abteilung_id = @a", ("@a", id));
            s.Ausfuehren("DELETE FROM standort WHERE abteilung_id = @a", ("@a", id));
            if (aeDa) s.Ausfuehren("DELETE FROM aenderung WHERE abteilung_id = @a", ("@a", id));
            return s.Ausfuehren("DELETE FROM abteilung WHERE id = @a", ("@a", id));
        });
        _mehrere = null;
    }

    /// <summary>
    /// Was hängt noch an der Abteilung? Jede Tabelle mit abteilung_id, standort_id oder plangruppe_id
    /// (außer denen, die beim Löschen mitgehen). zaehle bekommt ein "SELECT COUNT(*) …" mit Parameter @a.
    /// Ergebnis: lesbare Zeilen "Einträge im Plan: 12", leer = nichts mehr.
    /// </summary>
    private List<string> AbteilungBenutzt(List<(string Tabelle, HashSet<string> Spalten)> tabellen, Func<string, int> zaehle)
    {
        var mitLoeschen = new HashSet<string>(StringComparer.OrdinalIgnoreCase)
            { "abteilung", "standort", "plangruppe", "infozeile", "rolle_plangruppe", "aenderung", "sitzung",
              "wochen_automatik", "verteilung_mitglied", "verteilung_regel", "verteilung_konto" };   // 1.525: gehen beim Löschen mit
        var bedingungen = new (string Spalte, string Sql)[]
        {
            ("abteilung_id", "abteilung_id = @a"),
            ("standort_id", "standort_id IN (SELECT id FROM standort WHERE abteilung_id = @a)"),
            ("plangruppe_id", "plangruppe_id IN (SELECT id FROM plangruppe WHERE abteilung_id = @a)"),
        };
        var benutzt = new List<string>();
        foreach (var (t, spalten) in tabellen.Where(x => !mitLoeschen.Contains(x.Tabelle)))
        {
            var wo = bedingungen.Where(b => spalten.Contains(b.Spalte)).Select(b => b.Sql).ToList();
            if (wo.Count == 0) continue;
            int n = zaehle($"SELECT COUNT(*) FROM {t} WHERE {string.Join(" OR ", wo)}");
            if (n > 0) benutzt.Add($"{TabellenNamen.GetValueOrDefault(t, t)}: {n}");
        }
        return benutzt;
    }

    /// <summary>Alle Tabellen der Datenbank mit ihren Spalten (vor einer Transaktion lesen).</summary>
    private List<(string Tabelle, HashSet<string> Spalten)> TabellenMitSpalten()
    {
        var tabellen = new List<string>();
        Abfrage(IstSqlite ? "SELECT name FROM sqlite_master WHERE type = 'table' AND name NOT LIKE 'sqlite_%'"
                          : "SELECT name FROM sys.tables WHERE is_ms_shipped = 0",
                r => tabellen.Add(Text(r, "name") ?? ""));
        var liste = new List<(string, HashSet<string>)>();
        foreach (var t in tabellen.Where(t => t.Length > 0))
            try { liste.Add((t, SpaltenVon(t))); } catch { /* Tabelle nicht lesbar: auslassen */ }
        return liste;
    }

    /// <summary>
    /// Für die Grunddaten: Wer gehört zur gezeigten Abteilung? Stammstandort heute dort, oder eine Rolle
    /// in dieser Abteilung (z. B. Hilfssteuerer aus der anderen Abteilung), oder gar kein Standort
    /// (frisch angelegt). null = nur eine Abteilung, alle zeigen.
    /// </summary>
    public HashSet<int>? MitarbeiterDerAbteilung()
    {
        if (!MehrereAbteilungen) return null;
        var ids = new HashSet<int>();
        Abfrage("""
            SELECT m.id FROM mitarbeiter m
            WHERE NOT EXISTS (SELECT 1 FROM mitarbeiter_standort ms WHERE ms.mitarbeiter_id = m.id)
               OR EXISTS (SELECT 1 FROM mitarbeiter_standort ms JOIN standort s ON s.id = ms.standort_id
                          WHERE ms.mitarbeiter_id = m.id AND s.abteilung_id = @a
                            AND (ms.gueltig_von IS NULL OR ms.gueltig_von <= @heute)
                            AND (ms.gueltig_bis IS NULL OR ms.gueltig_bis >= @heute))
               OR EXISTS (SELECT 1 FROM mitarbeiter_rolle mr WHERE mr.mitarbeiter_id = m.id AND mr.abteilung_id = @a
                            AND (mr.gueltig_bis IS NULL OR mr.gueltig_bis >= @heute))
               OR (m.gueltig_bis IS NOT NULL AND m.gueltig_bis < @heute
                   AND EXISTS (SELECT 1 FROM mitarbeiter_standort ms JOIN standort s ON s.id = ms.standort_id
                               WHERE ms.mitarbeiter_id = m.id AND s.abteilung_id = @a))
            """, r => ids.Add(Zahl(r, "id")!.Value),
            ("@a", _einstellungen.AbteilungId), ("@heute", Datumshilfe.FuerDatenbank(DateOnly.FromDateTime(DateTime.Today))));
        return ids;
    }

    // =================================================================
    //  Rechte je Abteilung
    // =================================================================

    /// <summary>
    /// Hat die Person das Recht in der GERADE gezeigten Abteilung? Zählt nur Rollen dieser Abteilung
    /// (Entscheidung 04.12.2026: wer bei der anderen Abteilung mitplanen soll, bekommt dort z. B. die
    /// Rolle Hilfssteuerer). adminUeberall = true: ein Administrator (Recht 'benutzer_wechseln') hat
    /// seine Rechte in jeder Abteilung. Bei 'urlaub' gilt das nicht (Datenschutz: Urlaub/Krank der
    /// anderen Abteilung sieht nur, wer dort Steuerer ist).
    /// </summary>
    /// <param name="abteilungId">1.328: statt der gezeigten eine bestimmte Abteilung prüfen (z. B. ob man dort Rollen vergeben darf).</param>
    public bool HatRechtHier(int mitarbeiterId, string recht, bool adminUeberall = true, int? abteilungId = null) =>
        GrunddatenWert($"rechthier|{mitarbeiterId}|{recht}|{adminUeberall}|{abteilungId ?? _einstellungen.AbteilungId}|{HeuteText}",
                       () => HatRechtHierLesen(mitarbeiterId, recht, adminUeberall, abteilungId));   // 1.444

    private bool HatRechtHierLesen(int mitarbeiterId, string recht, bool adminUeberall, int? abteilungId)
    {
        string admin = adminUeberall
            ? " OR EXISTS (SELECT 1 FROM rolle_recht ad WHERE ad.rolle_id = mr.rolle_id AND ad.recht_code = 'benutzer_wechseln')"
            : "";
        string sql = $"""
            SELECT COUNT(*) FROM mitarbeiter_rolle mr
            JOIN rolle_recht rr ON rr.rolle_id = mr.rolle_id
            WHERE mr.mitarbeiter_id = @m AND rr.recht_code = @r
              AND (mr.abteilung_id = @a{admin})
              AND (mr.gueltig_von IS NULL OR mr.gueltig_von <= @heute)
              AND (mr.gueltig_bis IS NULL OR mr.gueltig_bis >= @heute)
            """;
        bool ja = false;
        Abfrage(sql, r => ja = Convert.ToInt32(r.GetValue(0)) > 0,
                ("@m", mitarbeiterId), ("@r", recht), ("@a", abteilungId ?? _einstellungen.AbteilungId),
                ("@heute", Datumshilfe.FuerDatenbank(DateOnly.FromDateTime(DateTime.Today))));
        return ja;
    }

    /// <summary>
    /// 1.328: In welchen Abteilungen darf diese Person das Recht ausüben (z. B. "rollen_vergeben")?
    /// Für die Grunddaten: Rolle in einer anderen Abteilung vergeben, in eine andere Abteilung versetzen.
    /// Die gezeigte Abteilung steht immer vorne.
    /// </summary>
    public List<AbteilungInfo> AbteilungenMitRecht(int mitarbeiterId, string recht)
    {
        var alle = LadeAbteilungen();
        return alle.Where(a => a.Id == _einstellungen.AbteilungId || HatRechtHier(mitarbeiterId, recht, true, a.Id))
                   .OrderBy(a => a.Id == _einstellungen.AbteilungId ? 0 : 1).ThenBy(a => a.Name).ToList();
    }

    /// <summary>1.328: Aktive Standorte dieser Abteilungen, mit dem Abteilungsnamen (für "Versetzen" über Abteilungen).</summary>
    public List<(int Id, string Name, int AbteilungId)> LadeStandorteDerAbteilungen(IEnumerable<int> abteilungen)
    {
        var liste = new List<(int, string, int)>();
        string ids = string.Join(",", abteilungen.Distinct());   // nur Zahlen: sicher im Text
        if (ids.Length == 0) return liste;
        Abfrage($"SELECT id, name, abteilung_id FROM standort WHERE aktiv = 1 AND abteilung_id IN ({ids}) ORDER BY name",
                r => liste.Add((Zahl(r, "id")!.Value, Text(r, "name") ?? "", Zahl(r, "abteilung_id")!.Value)));
        return liste;
    }

    /// <summary>Hat die Person das Recht in IRGENDEINER ihrer Rollen (z. B. alle_abteilungen in ihrer Heimat)?</summary>
    public bool HatRechtIrgendwo(int mitarbeiterId, string recht) => HatRecht(mitarbeiterId, recht);

    // =================================================================
    //  Fremde Einträge und Personen für den Plan
    // =================================================================

    /// <summary>
    /// Einträge ANDERER Abteilungen, die diese Personen betreffen: sie stehen dort selbst im Plan
    /// (eigener Monteur woanders eingeteilt) oder sind dort als AV eingetragen (fremder Mitarbeiter
    /// bei unserem AV). Ergebnis mit dem Namen der Abteilung (FremdeAbteilung) und wer eingetragen hat.
    /// </summary>
    public List<Einsatz> LadeFremdeEinsaetze(DateOnly von, DateOnly bis, IEnumerable<int> personen)
    {
        var ids = personen.Distinct().ToList();
        if (ids.Count == 0) return new List<Einsatz>();
        string liste = string.Join(",", ids);   // nur Zahlen, aus der Datenbank: sicher im Text
        string sql = EinsaetzeSql().Replace("WHERE e.abteilung_id = @abteilung",
            $"WHERE e.abteilung_id <> @abteilung AND (e.mitarbeiter_id IN ({liste}) OR e.av_mitarbeiter_id IN ({liste}))");
        var einsaetze = LadeEinsaetze(sql, von, bis);
        if (einsaetze.Count == 0) return einsaetze;

        // Abteilung und "eingetragen von" dazu (eine kleine zweite Abfrage)
        var info = new Dictionary<int, (string Abteilung, int? Von)>();
        Abfrage($"""
            SELECT e.id, a.name, e.eingetragen_von_id FROM einsatz e JOIN abteilung a ON a.id = e.abteilung_id
            WHERE e.id IN ({string.Join(",", einsaetze.Select(e => e.Id))})
            """, r => info[Zahl(r, "id")!.Value] = (Text(r, "name") ?? "?", Zahl(r, "eingetragen_von_id")));
        return einsaetze.Select(e => info.TryGetValue(e.Id, out var i) ? e with { FremdeAbteilung = i.Abteilung, FremdVonId = i.Von } : e)
                        .ToList();
    }

    /// <summary>Name, ID-Nummer und Heimatabteilung dieser Personen (für Zeilen fremder Leute im Plan).</summary>
    public Dictionary<int, FremdePerson> LadeFremdePersonen(IEnumerable<int> ids, DateOnly tag)
    {
        var d = new Dictionary<int, FremdePerson>();
        var liste = ids.Distinct().ToList();
        if (liste.Count == 0) return d;
        Abfrage($"""
            SELECT m.id, m.anzeigename, m.qs_nummer,
                   (SELECT s.abteilung_id FROM mitarbeiter_standort ms JOIN standort s ON s.id = ms.standort_id
                    WHERE ms.mitarbeiter_id = m.id
                      AND (ms.gueltig_von IS NULL OR ms.gueltig_von <= @tag)
                      AND (ms.gueltig_bis IS NULL OR ms.gueltig_bis >= @tag)
                    ORDER BY ms.prioritaet DESC {(IstSqlite ? "LIMIT 1" : "OFFSET 0 ROWS FETCH NEXT 1 ROWS ONLY")}) AS abteilung_id
            FROM mitarbeiter m WHERE m.id IN ({string.Join(",", liste)})
            """, r =>
            {
                int id = Zahl(r, "id")!.Value;
                d[id] = new FremdePerson(id, Text(r, "anzeigename") ?? "?", Text(r, "qs_nummer"), Zahl(r, "abteilung_id"), null);
            }, ("@tag", Datumshilfe.FuerDatenbank(tag)));
        if (d.Count == 0) return d;
        var namen = LadeAbteilungen().ToDictionary(a => a.Id, a => a.Name);
        foreach (var k in d.Keys.ToList())
            if (d[k].AbteilungId is int a && namen.TryGetValue(a, out var n)) d[k] = d[k] with { Abteilung = n };
        return d;
    }

    /// <summary>
    /// Für die Spalte Gruppe (AV wählen): die Leute der anderen Abteilungen, die heute dort stehen.
    /// Wer an dem Tag dort AV ist, steht vorne (Erklärung "AV").
    /// </summary>
    public List<Auswahlwert> LadeFremdeAvAuswahl(DateOnly tag)
    {
        var liste = new List<Auswahlwert>();
        Abfrage("""
            SELECT m.id, m.anzeigename, m.qs_nummer, s.abteilung_id, a.name AS abteilung,
                   (SELECT COUNT(*) FROM einsatz e JOIN org o ON o.id = e.org_id
                    WHERE e.mitarbeiter_id = m.id AND e.datum = @tag AND o.ist_av = 1) AS ist_av
            FROM mitarbeiter m
            JOIN mitarbeiter_standort ms ON ms.mitarbeiter_id = m.id
            JOIN standort s ON s.id = ms.standort_id
            JOIN abteilung a ON a.id = s.abteilung_id
            WHERE s.abteilung_id <> @a AND a.aktiv = 1
              AND (ms.gueltig_von IS NULL OR ms.gueltig_von <= @tag)
              AND (ms.gueltig_bis IS NULL OR ms.gueltig_bis >= @tag)
              AND (m.gueltig_von IS NULL OR m.gueltig_von <= @tag)
              AND (m.gueltig_bis IS NULL OR m.gueltig_bis >= @tag)
            ORDER BY a.name, m.anzeigename
            """, r =>
            {
                int id = Zahl(r, "id")!.Value;
                if (liste.Any(x => x.Id == id)) return;   // mehrere Standorte: nur einmal
                bool av = Convert.ToInt32(r.GetValue(r.GetOrdinal("ist_av"))) > 0;
                liste.Add(new Auswahlwert(id, Text(r, "qs_nummer") is { Length: > 0 } q ? q : Text(r, "anzeigename") ?? "?",
                                          (Text(r, "anzeigename") ?? "") + (av ? ", AV" : ""))
                {
                    AbteilungId = Zahl(r, "abteilung_id"), Fremd = true, Info = Text(r, "abteilung"), KeinAv = !av, Av = av
                });
            },
            ("@a", _einstellungen.AbteilungId), ("@tag", Datumshilfe.FuerDatenbank(tag)));
        // AVs des Tages zuerst, sonst nach Name (je Abteilung)
        return liste.OrderBy(x => x.Info).ThenBy(x => x.Erklaerung?.EndsWith(", AV") == true ? 0 : 1).ThenBy(x => x.Erklaerung).ToList();
    }

    /// <summary>
    /// Fahrzeuge, die in einer ANDEREN Abteilung verplant sind: (Tag, Fahrzeug) -> "Name (Abteilung)".
    /// Daraus wird in der Fahrzeugliste das dicke X.
    /// </summary>
    public Dictionary<(DateOnly, int), string> LadeFremdeFahrzeugBelegung(DateOnly von, DateOnly bis)
    {
        var d = new Dictionary<(DateOnly, int), string>();
        Abfrage("""
            SELECT e.datum, e.fahrzeug_id, COALESCE(m.anzeigename, 'Info') AS wer, a.name AS abteilung
            FROM einsatz e
            JOIN abteilung a ON a.id = e.abteilung_id
            LEFT JOIN mitarbeiter m ON m.id = e.mitarbeiter_id
            WHERE e.abteilung_id <> @a AND e.fahrzeug_id IS NOT NULL AND e.datum BETWEEN @von AND @bis
            """, r =>
            {
                var k = (Datum(r, "datum"), Zahl(r, "fahrzeug_id")!.Value);
                string text = $"{Text(r, "wer")} ({Text(r, "abteilung")})";
                d[k] = d.TryGetValue(k, out var alt) ? alt + ", " + text : text;
            },
            ("@a", _einstellungen.AbteilungId), ("@von", Datumshilfe.FuerDatenbank(von)), ("@bis", Datumshilfe.FuerDatenbank(bis)));
        return d;
    }

    /// <summary>Wie oben für Anhänger/Geräte: (Tag, Gerät) -> "Name (Abteilung)".</summary>
    public Dictionary<(DateOnly, int), string> LadeFremdeGeraeteBelegung(DateOnly von, DateOnly bis)
    {
        var d = new Dictionary<(DateOnly, int), string>();
        Abfrage("""
            SELECT e.datum, ea.ausruestung_id, COALESCE(m.anzeigename, 'Info') AS wer, a.name AS abteilung
            FROM einsatz_ausruestung ea
            JOIN einsatz e ON e.id = ea.einsatz_id
            JOIN abteilung a ON a.id = e.abteilung_id
            LEFT JOIN mitarbeiter m ON m.id = e.mitarbeiter_id
            WHERE e.abteilung_id <> @a AND e.datum BETWEEN @von AND @bis
            """, r =>
            {
                var k = (Datum(r, "datum"), Zahl(r, "ausruestung_id")!.Value);
                string text = $"{Text(r, "wer")} ({Text(r, "abteilung")})";
                d[k] = d.TryGetValue(k, out var alt) ? alt + ", " + text : text;
            },
            ("@a", _einstellungen.AbteilungId), ("@von", Datumshilfe.FuerDatenbank(von)), ("@bis", Datumshilfe.FuerDatenbank(bis)));
        return d;
    }

    /// <summary>Alles über ein Fahrzeug für das Fenster "Fahrzeug einer anderen Abteilung" (nur lesen).</summary>
    public FahrzeugBlatt? LadeFahrzeugBlatt(int id, DateOnly montag)
    {
        FahrzeugBlatt? blatt = null;
        Abfrage("""
            SELECT f.*, st.name AS standort, a.name AS abteilung, fg.name AS gruppe, q.name AS faehigkeit,
                   m.anzeigename AS fahrer
            FROM fahrzeug f
            LEFT JOIN standort st       ON st.id = f.standort_id
            LEFT JOIN abteilung a       ON a.id  = st.abteilung_id
            LEFT JOIN fahrzeuggruppe fg ON fg.id = f.fahrzeuggruppe_id
            LEFT JOIN qualifikation q   ON q.id  = f.benoetigte_qualifikation_id
            LEFT JOIN mitarbeiter m     ON m.id  = f.primaerer_fahrer_id
            WHERE f.id = @id
            """, r =>
            {
                var spalten = Enumerable.Range(0, r.FieldCount).Select(r.GetName).ToHashSet(StringComparer.OrdinalIgnoreCase);
                decimal? Dez(string n) => spalten.Contains(n) && !r.IsDBNull(r.GetOrdinal(n)) ? Convert.ToDecimal(r.GetValue(r.GetOrdinal(n))) : null;
                blatt = new FahrzeugBlatt(id, Text(r, "bezeichnung") ?? "", Text(r, "kennzeichen"), Text(r, "standort"),
                    Text(r, "abteilung"), Text(r, "gruppe"), Text(r, "fuehrerschein_erforderlich"), Text(r, "faehigkeit"),
                    Text(r, "fahrer"), Zahl(r, "zul_gesamtgewicht_kg"),
                    spalten.Contains("allrad") && !r.IsDBNull(r.GetOrdinal("allrad")) ? JaNein(r, "allrad") : null,
                    Dez("arbeitshoehe_m"), Dez("kran_reichweite_m"), spalten.Contains("bemerkung") ? Text(r, "bemerkung") : null,
                    spalten.Contains("bild") ? Text(r, "bild") : null, new List<string>(), new List<(DateOnly, string, string)>());
            }, ("@id", id));
        if (blatt == null) return null;
        try
        {
            Abfrage("SELECT name, wert FROM fahrzeug_merkmal WHERE fahrzeug_id = @f ORDER BY name",
                    r => blatt.Merkmale.Add($"{Text(r, "name")}: {Text(r, "wert")}"), ("@f", id));
        }
        catch (Exception stillerFehler) { Fehlerprotokoll.Schreiben(stillerFehler); /* ältere Datenbank ohne Merkmale */ }
        Abfrage("""
            SELECT e.datum, COALESCE(m.anzeigename, 'Info ' || COALESCE(st.name, '')) AS wer, a.name AS abteilung
            FROM einsatz e
            JOIN abteilung a ON a.id = e.abteilung_id
            LEFT JOIN mitarbeiter m ON m.id = e.mitarbeiter_id
            LEFT JOIN standort st ON st.id = e.standort_id
            WHERE e.fahrzeug_id = @f AND e.datum BETWEEN @von AND @bis
            ORDER BY e.datum, a.name
            """.Replace("||", IstSqlite ? "||" : "+"),
            r => blatt.Belegung.Add((Datum(r, "datum"), Text(r, "wer") ?? "?", Text(r, "abteilung") ?? "")),
            ("@f", id), ("@von", Datumshilfe.FuerDatenbank(montag)), ("@bis", Datumshilfe.FuerDatenbank(montag.AddDays(6))));
        return blatt;
    }

    // =================================================================
    //  Feste Infozeilen (Tabelle infozeile, je Plangruppe)
    // =================================================================

    /// <summary>Feste Infozeilen der Plangruppen der gezeigten Abteilung, nach Gruppe und Reihenfolge.</summary>
    public List<Infozeile> LadeInfozeilen() =>
        GrunddatenGemerkt("infozeilen", InfozeilenLesen, l => new List<Infozeile>(l));   // 1.423: gemerkt bis zur nächsten Grunddaten-Änderung (wie Plangruppen)

    private List<Infozeile> InfozeilenLesen()
    {
        var liste = new List<Infozeile>();
        if (!TabelleDa("infozeile")) return liste;
        Abfrage("""
            SELECT i.id, i.plangruppe_id, i.name, i.sortierung
            FROM infozeile i JOIN plangruppe p ON p.id = i.plangruppe_id
            WHERE p.abteilung_id = @a AND i.aktiv = 1
            ORDER BY i.plangruppe_id, i.sortierung, i.id
            """, r => liste.Add(new Infozeile(Zahl(r, "id")!.Value, Zahl(r, "plangruppe_id")!.Value, Text(r, "name") ?? "",
                                              Zahl(r, "sortierung") ?? 0)),
            ("@a", _einstellungen.AbteilungId));
        return liste;
    }

    /// <summary>Neue feste Infozeile ans Ende der Gruppe. Ergebnis: Id.</summary>
    public int InfozeileAnlegen(int plangruppeId, string name)
    {
        name = (name ?? "").Trim();
        if (name.Length == 0) throw new InvalidOperationException("Bitte einen Namen eingeben.");
        return Schreiben(s =>
        {
            if (Convert.ToInt32(s.Wert("SELECT COUNT(*) FROM infozeile WHERE plangruppe_id = @g AND aktiv = 1 AND name = @n",
                                       ("@g", plangruppeId), ("@n", name))) > 0)
                throw new InvalidOperationException($"Die Infozeile „{name}“ gibt es in dieser Gruppe schon.");
            int naechste = Convert.ToInt32(s.Wert("SELECT COALESCE(MAX(sortierung), 0) + 10 FROM infozeile WHERE plangruppe_id = @g",
                                                  ("@g", plangruppeId)));
            return Convert.ToInt32(s.Wert($"INSERT INTO infozeile (plangruppe_id, name, sortierung, aktiv) VALUES (@g, @n, @s, 1); {NeueIdSql}",
                                          ("@g", plangruppeId), ("@n", name), ("@s", naechste)));
        });
    }

    /// <summary>
    /// Umbenennen. Einträge, die schon unter dem alten Namen stehen, ziehen mit (info_titel), damit sie
    /// in ihrer Zeile bleiben.
    /// </summary>
    public void InfozeileUmbenennen(int id, string name)
    {
        name = (name ?? "").Trim();
        if (name.Length == 0) throw new InvalidOperationException("Bitte einen Namen eingeben.");
        Schreiben(s =>
        {
            var alt = s.Zeilen("SELECT i.plangruppe_id, i.name, p.standort_id FROM infozeile i JOIN plangruppe p ON p.id = i.plangruppe_id WHERE i.id = @id",
                               ("@id", id)).FirstOrDefault();
            if (alt == null) return 0;
            if (Convert.ToInt32(s.Wert("SELECT COUNT(*) FROM infozeile WHERE plangruppe_id = @g AND aktiv = 1 AND name = @n AND id <> @id",
                                       ("@g", alt["plangruppe_id"]), ("@n", name), ("@id", id))) > 0)
                throw new InvalidOperationException($"Die Infozeile „{name}“ gibt es in dieser Gruppe schon.");
            s.Ausfuehren("UPDATE infozeile SET name = @n WHERE id = @id", ("@n", name), ("@id", id));
            if (alt["standort_id"] != null)
                s.Ausfuehren("UPDATE einsatz SET info_titel = @neu WHERE standort_id = @s AND mitarbeiter_id IS NULL AND info_titel = @alt",
                             ("@neu", name), ("@s", alt["standort_id"]), ("@alt", alt["name"]));
            return 0;
        });
    }

    /// <summary>Entfernen (aktiv = 0). Einträge darin bleiben und stehen danach in der allgemeinen Infozeile.</summary>
    public void InfozeileEntfernen(int id) =>
        Schreiben(s => s.Ausfuehren("UPDATE infozeile SET aktiv = 0 WHERE id = @id", ("@id", id)));

    /// <summary>Eine Stelle nach oben (-1) oder unten (+1) schieben.</summary>
    public void InfozeileVerschieben(int id, int richtung) => Schreiben(s =>
    {
        var alle = s.Zeilen("""
            SELECT id FROM infozeile WHERE aktiv = 1
              AND plangruppe_id = (SELECT plangruppe_id FROM infozeile WHERE id = @id)
            ORDER BY sortierung, id
            """, ("@id", id)).Select(z => Convert.ToInt32(z["id"])).ToList();
        int i = alle.IndexOf(id), j = i + richtung;
        if (i < 0 || j < 0 || j >= alle.Count) return 0;
        (alle[i], alle[j]) = (alle[j], alle[i]);
        for (int k = 0; k < alle.Count; k++)
            s.Ausfuehren("UPDATE infozeile SET sortierung = @s WHERE id = @id", ("@s", (k + 1) * 10), ("@id", alle[k]));
        return 0;
    });

    // =================================================================
    //  Schema: neue Tabellen (aus SchemaErgaenzen)
    // =================================================================

    /// <summary>Befehle für die Tabellen von 1.285, nur was noch fehlt.</summary>
    private List<string> AbteilungsSchemaBefehle()
    {
        var neu = new List<string>();
        if (!TabelleDa("infozeile"))
            neu.Add(IstSqlite
                ? """
                  CREATE TABLE infozeile (
                      id            INTEGER PRIMARY KEY,
                      plangruppe_id INT NOT NULL REFERENCES plangruppe (id),
                      name          NVARCHAR(100) NOT NULL,
                      sortierung    INT NOT NULL DEFAULT 0,
                      aktiv         BIT NOT NULL DEFAULT 1 CHECK (aktiv IN (0, 1)))
                  """
                : """
                  CREATE TABLE infozeile (
                      id            INT IDENTITY(1,1) PRIMARY KEY,
                      plangruppe_id INT NOT NULL REFERENCES plangruppe (id),
                      name          NVARCHAR(100) NOT NULL,
                      sortierung    INT NOT NULL DEFAULT 0,
                      aktiv         BIT NOT NULL DEFAULT 1 CHECK (aktiv IN (0, 1)))
                  """);
        if (!TabelleDa("rolle_plangruppe"))
        {
            neu.Add("""
                CREATE TABLE rolle_plangruppe (
                    rolle_id      INT NOT NULL REFERENCES rolle (id),
                    abteilung_id  INT NOT NULL REFERENCES abteilung (id),
                    plangruppe_id INT NOT NULL REFERENCES plangruppe (id),
                    PRIMARY KEY (rolle_id, abteilung_id))
                """);
            // Erstes Mal mit 1.285 (Entscheidung 04.12.2026): auch Steuerer dürfen die Abteilung umschalten
            neu.Add("""
                INSERT INTO rolle_recht (rolle_id, recht_code)
                SELECT r.id, 'alle_abteilungen' FROM rolle r
                WHERE r.name IN ('Steuerer', 'Administrator')
                  AND EXISTS (SELECT 1 FROM recht WHERE code = 'alle_abteilungen')
                  AND NOT EXISTS (SELECT 1 FROM rolle_recht x WHERE x.rolle_id = r.id AND x.recht_code = 'alle_abteilungen')
                """);
        }
        return neu;
    }

    /// <summary>
    /// Eigene Plangruppe einer Rolle in der gezeigten Abteilung (Rollen sind gemeinsam, Plangruppen je
    /// Abteilung). Zeigt rolle.plangruppe_id auf eine Gruppe dieser Abteilung, gilt die; sonst steht der
    /// Wert in rolle_plangruppe.
    /// </summary>
    private int? RollenGruppeHier(int rolleId)
    {
        int? gruppe = null;
        Abfrage("""
            SELECT r.plangruppe_id FROM rolle r JOIN plangruppe p ON p.id = r.plangruppe_id
            WHERE r.id = @r AND p.abteilung_id = @a
            """, x => gruppe = Zahl(x, "plangruppe_id"), ("@r", rolleId), ("@a", _einstellungen.AbteilungId));
        if (gruppe != null || !TabelleDa("rolle_plangruppe")) return gruppe;
        Abfrage("SELECT plangruppe_id FROM rolle_plangruppe WHERE rolle_id = @r AND abteilung_id = @a",
                x => gruppe = Zahl(x, "plangruppe_id"), ("@r", rolleId), ("@a", _einstellungen.AbteilungId));
        return gruppe;
    }

    /// <summary>
    /// Plangruppe einer Rolle für die gezeigte Abteilung speichern (aus ListenZeileSpeichern).
    /// Ist rolle.plangruppe_id leer oder zeigt auf diese Abteilung, kommt der Wert dorthin, sonst in
    /// rolle_plangruppe (so bleibt die Einstellung der anderen Abteilung unberührt).
    /// true = erledigt (die Spalte nicht mehr selbst schreiben).
    /// </summary>
    private bool RollenGruppeSpeichern(Schreiber s, int rolleId, object? wert)
    {
        if (!TabelleDa("rolle_plangruppe") || rolleId <= 0) return false;
        var alt = s.Wert("SELECT p.abteilung_id FROM rolle r JOIN plangruppe p ON p.id = r.plangruppe_id WHERE r.id = @r", ("@r", rolleId));
        bool gehoertHierher = alt == null || alt is DBNull || Convert.ToInt32(alt) == _einstellungen.AbteilungId;
        if (gehoertHierher) return false;   // wie bisher in rolle.plangruppe_id
        s.Ausfuehren("DELETE FROM rolle_plangruppe WHERE rolle_id = @r AND abteilung_id = @a", ("@r", rolleId), ("@a", _einstellungen.AbteilungId));
        if (wert != null && wert is not DBNull)
            s.Ausfuehren("INSERT INTO rolle_plangruppe (rolle_id, abteilung_id, plangruppe_id) VALUES (@r, @a, @g)",
                         ("@r", rolleId), ("@a", _einstellungen.AbteilungId), ("@g", Convert.ToInt32(wert)));
        return true;
    }
}
