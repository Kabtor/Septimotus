// =====================================================================
//  PlanerDatenbank.Stammdaten.cs – Fahrzeuge, Anhänger/Geräte,
//  Mitarbeiter und Einstellungen pflegen
// =====================================================================
//  Das ist die Datenbank-Seite des Fensters "Stammdaten" (Zahnrad >
//  Stammdaten …). Hier steht nur SQL, das Fenster selbst steht in
//  Oberflaeche/StammdatenFenster*.cs.
//
//  Grundregeln (aus dem Datenbankmodell, bestätigt):
//    * Fahrzeuge und Anhänger/Geräte werden NIE gleich gelöscht.
//      "Entfernen" = aktiv auf 0. So behalten alte Einträge im Plan ihr
//      Fahrzeug. Endgültig löschen geht nur, wenn nichts darauf zeigt.
//    * "Ersetzen" = NEUE Zeile, die alte wird inaktiv. Das neue Fahrzeug
//      darf genauso heißen wie das alte.
//    * Mitarbeiter: Standort und Rolle haben einen Zeitraum
//      (gueltig_von/bis). "Versetzen ab 1.3." beendet den alten Standort
//      am 28.2. und legt den neuen ab 1.3. an. Alte Wochen bleiben so,
//      wie sie waren.
//    * Ausgeschieden = Austrittsdatum (gueltig_bis), kein Löschen.
//
//  VBA-Vergleich: wie die alten Makros, die im Blatt "Grunddaten" Zeilen
//  eingefügt oder ausgeblendet haben, nur dass hier nichts verrutscht.
// =====================================================================

namespace Wochenplaner.Daten;

/// <summary>Ein Eintrag für eine Auswahlliste im Stammdatenfenster (Standort, Gruppe, Fahrer ...).</summary>
public record Stammwahl(int Id, string Text)
{
    public override string ToString() => Text;
}

/// <summary>Ein Fahrzeug mit allen Feldern, die das Stammdatenfenster zeigt.</summary>
public record FahrzeugDaten(
    int Id, string Bezeichnung, string? Kennzeichen, int? StandortId, int? GruppeId, int? FahrerId,
    string? Fuehrerschein, int? QualifikationId, int? GewichtKg, bool Allrad, double? ArbeitshoeheM,
    double? KranM, string? Bemerkung, bool Verfuegbar, int Sortierung, bool Aktiv,
    int Einsaetze = 0, string? Standort = null,
    bool Anhaengerkupplung = false,   // seit 1.63: für den Knopf "nur mit Anhängerkupplung" bei Anhängern
    string? Bild = null);             // seit 1.63: Dateiname im Bilderordner (Einstellung bilder_ordner)

/// <summary>Ein Anhänger oder Gerät. PasstAn = Fahrzeuge, an die es passt (leer = an jedes).</summary>
public record AusruestungDaten(
    int Id, string Bezeichnung, string Art, string? Kennzeichen, int? StandortId, string? Fuehrerschein,
    int? QualifikationId, string? Bemerkung, bool Verfuegbar, int Sortierung, bool Aktiv,
    IReadOnlyList<int> PasstAn, int Einsaetze = 0, string? Standort = null,
    bool KleinOhneE = false,    // Anhänger bis 750 kg: am Fahrzeug braucht es keine E-Klasse
    string? Bild = null);       // seit 1.63: Dateiname im Bilderordner

/// <summary>Die Grunddaten einer Person (ohne Standort/Rolle, die haben Zeiträume).</summary>
public record MitarbeiterDaten(
    int Id, string Anzeigename, string? QsNummer, string? Vorname, string? Nachname, string? WindowsUser,
    string? Fuehrerschein, bool Temporaer, DateOnly? Eintritt, DateOnly? Austritt, int Sortierung,
    string? Bemerkung, string? Standort = null, string? Rollen = null,
    string? Email = null);   // seit 1.63: für die Mail nach dem Urlaubsantrag

/// <summary>Ein Zeitraum bei einer Person: Standort oder Rolle.</summary>
public record Zeitraum(int Id, int ZielId, string Name, DateOnly? Von, DateOnly? Bis, int Prioritaet, string? Bemerkung)
{
    /// <summary>"seit 01.03.2027", "01.03.2027 – 31.03.2027", "immer"</summary>
    public string ZeitText =>
        Von == null && Bis == null ? "unbefristet"
        : Von == null ? "bis " + Datumshilfe.Anzeige(Bis!.Value)
        : Bis == null ? "seit " + Datumshilfe.Anzeige(Von.Value)
        : $"{Datumshilfe.Anzeige(Von.Value)} – {Datumshilfe.Anzeige(Bis.Value)}";

    /// <summary>Gilt der Zeitraum an diesem Tag?</summary>
    public bool GiltAm(DateOnly tag) => (Von == null || Von <= tag) && (Bis == null || Bis >= tag);
}

/// <summary>Eine Zeile der Tabelle einstellung.</summary>
public record EinstellungZeile(string Schluessel, string? Wert, string? Beschreibung);

/// <summary>Ein Anhänger/Gerät in der Auswahl im Planer, mit dem Hinweis, wer es an dem Tag schon hat.</summary>
public record AusruestungWahl(int Id, string Bezeichnung, string Art, bool Verfuegbar, string? SchonBei, bool PasstNicht,
                             string? FremdBei = null, int? AbteilungId = null, bool Fremd = false);   // 1.285: andere Abteilungen

public partial class PlanerDatenbank
{
    private static object? Db(DateOnly? d) => d is { } t ? Datumshilfe.FuerDatenbank(t) : null;
    private static DateOnly? DatumOderNull(object? wert) => wert == null ? null : Datumshilfe.AusDatenbank(wert);
    private static double? Kommazahl(System.Data.Common.DbDataReader r, string spalte)
    {
        int i = r.GetOrdinal(spalte);
        return r.IsDBNull(i) ? null : Convert.ToDouble(r.GetValue(i));
    }
    private static object? Roh(System.Data.Common.DbDataReader r, string spalte)
    {
        int i = r.GetOrdinal(spalte);
        return r.IsDBNull(i) ? null : r.GetValue(i);
    }
    private string NeueIdSql => IstSqlite ? "SELECT last_insert_rowid();" : "SELECT CAST(SCOPE_IDENTITY() AS INT);";

    // =================================================================
    //  Auswahllisten für das Fenster
    // =================================================================

    /// <summary>1.117: Lagernummer je Standort (Id → "x45"), nur Standorte mit Nummer.</summary>
    public Dictionary<int, string> LadeLagernummern()
    {
        // 1.250: Lagernummern ändern sich nur mit den Grunddaten. Solange deren Stand gleich ist,
        // die gemerkten nehmen (wird bei jedem Neuladen im Fenster-Thread gefragt).
        long? stand = _grunddaten?.Stand;
        if (stand != null && _lagerGemerkt is { } g && g.Stand == stand) return new Dictionary<int, string>(g.Werte);
        var d = LagernummernLesen();
        if (stand != null) _lagerGemerkt = (stand.Value, new Dictionary<int, string>(d));
        return d;
    }
    private (long Stand, Dictionary<int, string> Werte)? _lagerGemerkt;

    private Dictionary<int, string> LagernummernLesen()
    {
        var d = new Dictionary<int, string>();
        try
        {
            Abfrage("SELECT id, lagernummer FROM standort WHERE lagernummer IS NOT NULL",
                    r => { if (Text(r, "lagernummer") is { Length: > 0 } n) d[Zahl(r, "id")!.Value] = n; });
        }
        catch (Exception stillerFehler) { Fehlerprotokoll.Schreiben(stillerFehler); /* ältere Datenbank ohne Spalte (nur lesen): dann ohne */ }
        return d;
    }

    /// <param name="auchNurInfo">1.534: auch die versteckten Info-Standorte der Rollen-Gruppen (nur für „Gruppen im Plan“)</param>
    public List<Stammwahl> LadeStandortWahl(bool auchNurInfo = false)
    {
        var liste = new List<Stammwahl>();
        string ohneInfo = !auchNurInfo && SpaltenVon("standort").Contains("nur_info") ? " AND nur_info = 0" : "";
        Abfrage($"SELECT id, name, kurzname FROM standort WHERE abteilung_id = @a AND aktiv = 1{ohneInfo} ORDER BY name",
                r => liste.Add(new Stammwahl(Zahl(r, "id")!.Value, Text(r, "name") ?? "")),
                ("@a", _einstellungen.AbteilungId));
        return liste;
    }

    /// <summary>1.269: Kurzname je Standort-ID (für die Haken unten rechts), leere Kurznamen fehlen.</summary>
    public Dictionary<int, string> LadeStandortKurznamen() =>
        GrunddatenGemerkt("standortkurz", StandortKurznamenLesen, d => new Dictionary<int, string>(d));   // 1.444

    private Dictionary<int, string> StandortKurznamenLesen()
    {
        var d = new Dictionary<int, string>();
        Abfrage("SELECT id, kurzname FROM standort WHERE abteilung_id = @a AND aktiv = 1",
                r => { if (Text(r, "kurzname") is { Length: > 0 } k) d[Zahl(r, "id")!.Value] = k; },
                ("@a", _einstellungen.AbteilungId));
        return d;
    }

    /// <summary>Kürzel des Standorts für die Bezeichnung (z. B. "NOR"): aus der Fahrzeuggruppe mit gleichem Namen.</summary>
    public List<(int Id, string Kuerzel, string? Name)> LadeFahrzeuggruppen()
    {
        var liste = new List<(int, string, string?)>();
        Abfrage("SELECT id, kuerzel, name FROM fahrzeuggruppe ORDER BY sortierung, kuerzel",
                r => liste.Add((Zahl(r, "id")!.Value, Text(r, "kuerzel") ?? "", Text(r, "name"))));
        return liste;
    }

    public List<Stammwahl> LadeQualifikationWahl(bool auchInaktive = false)
    {
        var liste = new List<Stammwahl>();
        Abfrage($"SELECT id, name FROM qualifikation {(auchInaktive ? "" : "WHERE aktiv = 1")} ORDER BY sortierung, name",
                r => liste.Add(new Stammwahl(Zahl(r, "id")!.Value, Text(r, "name") ?? "")));
        return liste;
    }

    public List<string> LadeFuehrerscheinklassen() =>
        GrunddatenGemerkt("fsklassen", FuehrerscheinklassenLesen, l => new List<string>(l));   // 1.423: gemerkt bis zur nächsten Grunddaten-Änderung (wie Plangruppen)

    private List<string> FuehrerscheinklassenLesen()
    {
        var liste = new List<string>();
        Abfrage("SELECT klasse FROM fuehrerscheinklasse ORDER BY sortierung, klasse", r => liste.Add(Text(r, "klasse") ?? ""));
        return liste;
    }

    public List<Stammwahl> LadeRollenWahl()
    {
        var liste = new List<Stammwahl>();
        Abfrage("SELECT id, name FROM rolle ORDER BY sortierung, name",
                r => liste.Add(new Stammwahl(Zahl(r, "id")!.Value, Text(r, "name") ?? "")));
        return liste;
    }

    /// <summary>Alle Personen, die heute beschäftigt sind (für "primärer Fahrer").</summary>
    public List<Stammwahl> LadeAktiveMitarbeiterWahl()
    {
        var liste = new List<Stammwahl>();
        Abfrage("""
                SELECT id, anzeigename FROM mitarbeiter
                WHERE gueltig_bis IS NULL OR gueltig_bis >= @heute
                ORDER BY anzeigename
                """,
                r => liste.Add(new Stammwahl(Zahl(r, "id")!.Value, Text(r, "anzeigename") ?? "")),
                ("@heute", Datumshilfe.FuerDatenbank(DateOnly.FromDateTime(DateTime.Today))));
        return liste;
    }

    // =================================================================
    //  Fahrzeuge
    // =================================================================

    public List<FahrzeugDaten> LadeFahrzeuge()
    {
        string sql = """
            SELECT f.*, s.name AS standort_name,
                   (SELECT COUNT(*) FROM einsatz e WHERE e.fahrzeug_id = f.id) AS anzahl
            FROM fahrzeug f
            LEFT JOIN standort s        ON s.id = f.standort_id
            LEFT JOIN fahrzeuggruppe fg ON fg.id = f.fahrzeuggruppe_id
            ORDER BY f.aktiv DESC, fg.sortierung, f.sortierung, f.bezeichnung
            """;
        // 1.285: Grunddaten zeigen nur die Fahrzeuge der gezeigten Abteilung (über den Standort)
        if (MehrereAbteilungen) sql = sql.Replace("ORDER BY", $"WHERE f.standort_id IS NULL OR s.abteilung_id = {_einstellungen.AbteilungId}\n            ORDER BY");
        var liste = new List<FahrzeugDaten>();
        bool neu163 = SpaltenVon("fahrzeug").Contains("bild");   // Anhängerkupplung und Bild erst seit 1.63
        Abfrage(sql, r => liste.Add(new FahrzeugDaten(
            Zahl(r, "id")!.Value, Text(r, "bezeichnung") ?? "", Text(r, "kennzeichen"), Zahl(r, "standort_id"),
            Zahl(r, "fahrzeuggruppe_id"), Zahl(r, "primaerer_fahrer_id"), Text(r, "fuehrerschein_erforderlich"),
            Zahl(r, "benoetigte_qualifikation_id"), Zahl(r, "zul_gesamtgewicht_kg"), JaNein(r, "allrad"),
            Kommazahl(r, "arbeitshoehe_m"), Kommazahl(r, "kran_reichweite_m"), Text(r, "bemerkung"),
            JaNein(r, "verfuegbar"), Zahl(r, "sortierung") ?? 0, JaNein(r, "aktiv"),
            Zahl(r, "anzahl") ?? 0, Text(r, "standort_name"),
            neu163 && JaNein(r, "anhaengerkupplung"), neu163 ? Text(r, "bild") : null)));
        return liste;
    }

    private static (string, object?)[] FahrzeugWerte(FahrzeugDaten f) => new (string, object?)[]
    {
        ("@bezeichnung", f.Bezeichnung.Trim()), ("@kennzeichen", Leer(f.Kennzeichen)), ("@standort", f.StandortId),
        ("@gruppe", f.GruppeId), ("@fahrer", f.FahrerId), ("@fs", Leer(f.Fuehrerschein)), ("@quali", f.QualifikationId),
        ("@gewicht", f.GewichtKg), ("@allrad", f.Allrad ? 1 : 0), ("@hoehe", f.ArbeitshoeheM), ("@kran", f.KranM),
        ("@bemerkung", Leer(f.Bemerkung)), ("@verfuegbar", f.Verfuegbar ? 1 : 0), ("@sortierung", f.Sortierung),
        ("@ahk", f.Anhaengerkupplung ? 1 : 0), ("@bild", Leer(f.Bild)),
    };

    /// <summary>Neues Fahrzeug anlegen (Id egal) oder vorhandenes ändern. Ergebnis: die Id.</summary>
    public int FahrzeugSpeichern(FahrzeugDaten f) => Schreiben(s => FahrzeugSpeichernIn(s, f));

    private int FahrzeugSpeichernIn(Schreiber s, FahrzeugDaten f)
    {
        PruefeBezeichnungFrei(s, "fahrzeug", f.Bezeichnung, f.Id);
        // Anhängerkupplung und Bild gibt es erst seit 1.63 (SchemaErgaenzen rüstet sie nach)
        bool neu163 = SpaltenVon("fahrzeug").Contains("bild");
        string setzen163 = neu163 ? ", anhaengerkupplung = @ahk, bild = @bild" : "";
        string spalten163 = neu163 ? ", anhaengerkupplung, bild" : "";
        string werte163 = neu163 ? ", @ahk, @bild" : "";
        if (f.Id > 0)
        {
            s.Ausfuehren($"""
                UPDATE fahrzeug SET bezeichnung = @bezeichnung, kennzeichen = @kennzeichen, standort_id = @standort,
                       fahrzeuggruppe_id = @gruppe, primaerer_fahrer_id = @fahrer, fuehrerschein_erforderlich = @fs,
                       benoetigte_qualifikation_id = @quali, zul_gesamtgewicht_kg = @gewicht, allrad = @allrad,
                       arbeitshoehe_m = @hoehe, kran_reichweite_m = @kran, bemerkung = @bemerkung,
                       verfuegbar = @verfuegbar, sortierung = @sortierung{setzen163}
                WHERE id = @id
                """, FahrzeugWerte(f).Append(("@id", f.Id)).ToArray());
            return f.Id;
        }
        return Convert.ToInt32(s.Wert($"""
            INSERT INTO fahrzeug (bezeichnung, kennzeichen, standort_id, fahrzeuggruppe_id, primaerer_fahrer_id,
                                  fuehrerschein_erforderlich, benoetigte_qualifikation_id, zul_gesamtgewicht_kg, allrad,
                                  arbeitshoehe_m, kran_reichweite_m, bemerkung, verfuegbar, sortierung, aktiv{spalten163})
            VALUES (@bezeichnung, @kennzeichen, @standort, @gruppe, @fahrer, @fs, @quali, @gewicht, @allrad,
                    @hoehe, @kran, @bemerkung, @verfuegbar, @sortierung, 1{werte163});
            {NeueIdSql}
            """, FahrzeugWerte(f)));
    }

    /// <summary>Gibt es unter den AKTIVEN schon eins mit diesem Namen? Dann verständliche Meldung statt Datenbankfehler.</summary>
    private static void PruefeBezeichnungFrei(Schreiber s, string tabelle, string bezeichnung, int eigeneId)
    {
        if (string.IsNullOrWhiteSpace(bezeichnung)) throw new InvalidOperationException("Bitte eine Bezeichnung eintragen.");
        var anzahl = Convert.ToInt32(s.Wert($"SELECT COUNT(*) FROM {tabelle} WHERE aktiv = 1 AND bezeichnung = @b AND id <> @id",
                                            ("@b", bezeichnung.Trim()), ("@id", eigeneId)));
        if (anzahl > 0) throw new InvalidOperationException($"„{bezeichnung.Trim()}“ gibt es schon. Bitte einen anderen Namen wählen.");
    }

    /// <summary>Entfernen (aktiv = 0) oder wieder aufnehmen (aktiv = 1).</summary>
    public void FahrzeugAktiv(int id, bool aktiv) => Schreiben(s =>
    {
        if (aktiv)
        {
            var name = Convert.ToString(s.Wert("SELECT bezeichnung FROM fahrzeug WHERE id = @id", ("@id", id))) ?? "";
            PruefeBezeichnungFrei(s, "fahrzeug", name, id);
        }
        return s.Ausfuehren("UPDATE fahrzeug SET aktiv = @a WHERE id = @id", ("@a", aktiv ? 1 : 0), ("@id", id));
    });

    /// <summary>
    /// Ersetzen: das alte Fahrzeug wird inaktiv, das neue ist eine neue Zeile (darf gleich heißen).
    /// zuordnungen = die "passt an"-Zuordnungen der Anhänger/Geräte vom alten übernehmen.
    /// </summary>
    public int FahrzeugErsetzen(int altId, FahrzeugDaten neu, bool zuordnungen) => Schreiben(s =>
    {
        s.Ausfuehren("UPDATE fahrzeug SET aktiv = 0 WHERE id = @id", ("@id", altId));
        int neueId = FahrzeugSpeichernIn(s, neu with { Id = 0 });
        if (zuordnungen)
            s.Ausfuehren("""
                INSERT INTO ausruestung_fahrzeug (ausruestung_id, fahrzeug_id)
                SELECT ausruestung_id, @neu FROM ausruestung_fahrzeug WHERE fahrzeug_id = @alt
                """, ("@neu", neueId), ("@alt", altId));
        s.Ausfuehren("""
            INSERT INTO fahrzeug_merkmal (fahrzeug_id, name, wert)
            SELECT @neu, name, wert FROM fahrzeug_merkmal WHERE fahrzeug_id = @alt
            """, ("@neu", neueId), ("@alt", altId));
        return neueId;
    });

    /// <summary>
    /// Nach dem Ersetzen: Einträge und Serien ab einem Tag vom alten auf das neue Fahrzeug
    /// umstellen (z. B. schon geplante Wochen). Ergebnis: wie viele Einträge umgestellt wurden.
    /// </summary>
    public int FahrzeugUmstellen(int altId, int neuId, DateOnly ab) => Schreiben(s =>
    {
        string abText = Datumshilfe.FuerDatenbank(ab);
        int n = s.Ausfuehren("UPDATE einsatz SET fahrzeug_id = @neu, geaendert_am = @jetzt WHERE fahrzeug_id = @alt AND datum >= @ab",
                             ("@neu", neuId), ("@alt", altId), ("@ab", abText), ("@jetzt", Jetzt()));
        s.Ausfuehren("UPDATE serientermin SET fahrzeug_id = @neu WHERE fahrzeug_id = @alt AND end_datum >= @ab",
                     ("@neu", neuId), ("@alt", altId), ("@ab", abText));
        return n;
    });

    /// <summary>Endgültig löschen: nur wenn inaktiv und kein Eintrag/keine Serie darauf zeigt.</summary>
    public bool FahrzeugLoeschen(int id) => Schreiben(s =>
    {
        bool frei = Convert.ToInt32(s.Wert("SELECT COUNT(*) FROM v_loeschbar_fahrzeug WHERE id = @id", ("@id", id))) > 0;
        if (!frei) return false;
        s.Ausfuehren("DELETE FROM ausruestung_fahrzeug WHERE fahrzeug_id = @id", ("@id", id));
        s.Ausfuehren("DELETE FROM fahrzeug_merkmal WHERE fahrzeug_id = @id", ("@id", id));
        s.Ausfuehren("DELETE FROM fahrzeug WHERE id = @id", ("@id", id));
        return true;
    });

    // =================================================================
    //  Anhänger und Geräte (Tabelle ausruestung)
    // =================================================================

    public List<AusruestungDaten> LadeAusruestungen()
    {
        var passt = new Dictionary<int, List<int>>();
        Abfrage("SELECT ausruestung_id, fahrzeug_id FROM ausruestung_fahrzeug", r =>
        {
            int a = Zahl(r, "ausruestung_id")!.Value;
            if (!passt.TryGetValue(a, out var l)) passt[a] = l = new List<int>();
            l.Add(Zahl(r, "fahrzeug_id")!.Value);
        });
        string sql = """
            SELECT a.*, s.name AS standort_name,
                   (SELECT COUNT(*) FROM einsatz_ausruestung ea WHERE ea.ausruestung_id = a.id) AS anzahl
            FROM ausruestung a
            LEFT JOIN standort s ON s.id = a.standort_id
            ORDER BY a.aktiv DESC, a.art, a.sortierung, a.bezeichnung
            """;
        // 1.285: nur die Anhänger/Geräte der gezeigten Abteilung (über den Standort)
        if (MehrereAbteilungen) sql = sql.Replace("ORDER BY", $"WHERE a.standort_id IS NULL OR s.abteilung_id = {_einstellungen.AbteilungId}\n            ORDER BY");
        var liste = new List<AusruestungDaten>();
        bool kleinDa = SpaltenVon("ausruestung").Contains("klein_ohne_e");   // erst seit Version 1.27
        bool bildDa = SpaltenVon("ausruestung").Contains("bild");            // erst seit Version 1.63
        Abfrage(sql, r =>
        {
            int id = Zahl(r, "id")!.Value;
            liste.Add(new AusruestungDaten(id, Text(r, "bezeichnung") ?? "", Text(r, "art") ?? "Gerät", Text(r, "kennzeichen"),
                Zahl(r, "standort_id"), Text(r, "fuehrerschein_erforderlich"), Zahl(r, "benoetigte_qualifikation_id"),
                Text(r, "bemerkung"), JaNein(r, "verfuegbar"), Zahl(r, "sortierung") ?? 0, JaNein(r, "aktiv"),
                passt.TryGetValue(id, out var l) ? l : new List<int>(), Zahl(r, "anzahl") ?? 0, Text(r, "standort_name"),
                kleinDa && JaNein(r, "klein_ohne_e"), bildDa ? Text(r, "bild") : null));
        });
        return liste;
    }

    /// <summary>Neu anlegen oder ändern, samt "passt an"-Fahrzeugen. Ergebnis: die Id.</summary>
    public int AusruestungSpeichern(AusruestungDaten a) => Schreiben(s =>
    {
        PruefeBezeichnungFrei(s, "ausruestung", a.Bezeichnung, a.Id);
        var werte = new (string, object?)[]
        {
            ("@bezeichnung", a.Bezeichnung.Trim()), ("@art", a.Art), ("@kennzeichen", Leer(a.Kennzeichen)),
            ("@standort", a.StandortId), ("@fs", Leer(a.Fuehrerschein)), ("@quali", a.QualifikationId),
            ("@bemerkung", Leer(a.Bemerkung)), ("@verfuegbar", a.Verfuegbar ? 1 : 0), ("@sortierung", a.Sortierung),
            ("@klein", a.KleinOhneE ? 1 : 0), ("@bild", Leer(a.Bild)),
        };
        bool bildDa = SpaltenVon("ausruestung").Contains("bild");   // seit 1.63
        int id = a.Id;
        if (id > 0)
            s.Ausfuehren($"""
                UPDATE ausruestung SET bezeichnung = @bezeichnung, art = @art, kennzeichen = @kennzeichen,
                       standort_id = @standort, fuehrerschein_erforderlich = @fs, benoetigte_qualifikation_id = @quali,
                       bemerkung = @bemerkung, verfuegbar = @verfuegbar, sortierung = @sortierung, klein_ohne_e = @klein
                       {(bildDa ? ", bild = @bild" : "")}
                WHERE id = @id
                """, werte.Append(("@id", id)).ToArray());
        else
            id = Convert.ToInt32(s.Wert($"""
                INSERT INTO ausruestung (bezeichnung, art, kennzeichen, standort_id, fuehrerschein_erforderlich,
                                         benoetigte_qualifikation_id, bemerkung, verfuegbar, sortierung, aktiv, klein_ohne_e{(bildDa ? ", bild" : "")})
                VALUES (@bezeichnung, @art, @kennzeichen, @standort, @fs, @quali, @bemerkung, @verfuegbar, @sortierung, 1, @klein{(bildDa ? ", @bild" : "")});
                {NeueIdSql}
                """, werte));
        s.Ausfuehren("DELETE FROM ausruestung_fahrzeug WHERE ausruestung_id = @id", ("@id", id));
        foreach (int f in a.PasstAn.Distinct())
            s.Ausfuehren("INSERT INTO ausruestung_fahrzeug (ausruestung_id, fahrzeug_id) VALUES (@a, @f)", ("@a", id), ("@f", f));
        return id;
    });

    public void AusruestungAktiv(int id, bool aktiv) => Schreiben(s =>
    {
        if (aktiv)
            PruefeBezeichnungFrei(s, "ausruestung",
                Convert.ToString(s.Wert("SELECT bezeichnung FROM ausruestung WHERE id = @id", ("@id", id))) ?? "", id);
        return s.Ausfuehren("UPDATE ausruestung SET aktiv = @a WHERE id = @id", ("@a", aktiv ? 1 : 0), ("@id", id));
    });

    public bool AusruestungLoeschen(int id) => Schreiben(s =>
    {
        bool frei = Convert.ToInt32(s.Wert("SELECT COUNT(*) FROM v_loeschbar_ausruestung WHERE id = @id", ("@id", id))) > 0;
        if (!frei) return false;
        s.Ausfuehren("DELETE FROM ausruestung_fahrzeug WHERE ausruestung_id = @id", ("@id", id));
        s.Ausfuehren("DELETE FROM ausruestung WHERE id = @id", ("@id", id));
        return true;
    });

    /// <summary>Für ein neues Fahrzeug: einem Anhänger/Gerät ein weiteres passendes Fahrzeug hinzufügen.</summary>
    public void PasstAnHinzufuegen(int ausruestungId, int fahrzeugId) => Schreiben(s =>
        Convert.ToInt32(s.Wert("SELECT COUNT(*) FROM ausruestung_fahrzeug WHERE ausruestung_id = @a AND fahrzeug_id = @f",
                               ("@a", ausruestungId), ("@f", fahrzeugId))) > 0
            ? 0
            : s.Ausfuehren("INSERT INTO ausruestung_fahrzeug (ausruestung_id, fahrzeug_id) VALUES (@a, @f)",
                           ("@a", ausruestungId), ("@f", fahrzeugId)));

    // =================================================================
    //  Anhänger/Geräte im Plan: an einen Eintrag hängen
    // =================================================================

    /// <summary>
    /// Alle aktiven Anhänger/Geräte für die Auswahl im Planer. SchonBei = wer es an dem Tag
    /// schon hat (außer diesem Eintrag). PasstNicht = ist auf andere Fahrzeuge eingeschränkt.
    /// </summary>
    public List<AusruestungWahl> LadeAusruestungWahl(DateOnly tag, int einsatzId)
    {
        var belegt = new Dictionary<int, List<string>>();
        Abfrage("""
                SELECT ea.ausruestung_id, COALESCE(m.anzeigename, s.name) AS name
                FROM einsatz_ausruestung ea
                JOIN einsatz e ON e.id = ea.einsatz_id
                LEFT JOIN mitarbeiter m ON m.id = e.mitarbeiter_id
                LEFT JOIN standort s    ON s.id = e.standort_id
                WHERE e.datum = @tag AND e.id <> @id AND e.abteilung_id = @a
                """,
                r =>
                {
                    int a = Zahl(r, "ausruestung_id")!.Value;
                    if (!belegt.TryGetValue(a, out var l)) belegt[a] = l = new List<string>();
                    l.Add(Text(r, "name") ?? "?");
                },
                ("@tag", Datumshilfe.FuerDatenbank(tag)), ("@id", einsatzId), ("@a", _einstellungen.AbteilungId));
        // 1.285: in einer ANDEREN Abteilung verplant (dickes X im Menü)
        var fremdBelegt = new Dictionary<(DateOnly, int), string>();
        if (MehrereAbteilungen)
            try { fremdBelegt = LadeFremdeGeraeteBelegung(tag, tag); } catch (Exception stillerFehler) { Fehlerprotokoll.Schreiben(stillerFehler); }

        // Nicht verfügbar nur an Tagen im Zeitraum "ab/bis" (1.76)
        var ausfall = new Dictionary<int, Ausfall>();
        try { foreach (var a in LadeAusfaelle("ausruestung")) ausfall[a.Id] = a; } catch (Exception stillerFehler) { Fehlerprotokoll.Schreiben(stillerFehler); }

        var liste = new List<AusruestungWahl>();
        Abfrage("""
                SELECT a.id, a.bezeichnung, a.art, a.verfuegbar, st.abteilung_id,
                       CASE WHEN EXISTS (SELECT 1 FROM ausruestung_fahrzeug af WHERE af.ausruestung_id = a.id)
                             AND NOT EXISTS (SELECT 1 FROM ausruestung_fahrzeug af
                                             JOIN einsatz e ON e.fahrzeug_id = af.fahrzeug_id
                                             WHERE af.ausruestung_id = a.id AND e.id = @id)
                            THEN 1 ELSE 0 END AS passt_nicht
                FROM ausruestung a
                LEFT JOIN standort st ON st.id = a.standort_id
                WHERE a.aktiv = 1
                ORDER BY a.art, a.sortierung, a.bezeichnung
                """,
                r =>
                {
                    int id = Zahl(r, "id")!.Value;
                    bool verfuegbar = JaNein(r, "verfuegbar")
                                      || (ausfall.TryGetValue(id, out var af) && !af.Am(tag));
                    int? abteilung = Zahl(r, "abteilung_id");
                    liste.Add(new AusruestungWahl(id, Text(r, "bezeichnung") ?? "", Text(r, "art") ?? "", verfuegbar,
                        belegt.TryGetValue(id, out var l) ? string.Join(", ", l) : null, JaNein(r, "passt_nicht"),
                        fremdBelegt.TryGetValue((tag, id), out var fb) ? fb : null, abteilung,
                        abteilung is int ab && ab != _einstellungen.AbteilungId));
                },
                ("@id", einsatzId));
        return liste;
    }

    /// <summary>Welche Anhänger/Geräte hängen an diesem Eintrag (in ihrer Reihenfolge)?</summary>
    public List<int> LadeEinsatzAusruestung(int einsatzId)
    {
        var liste = new List<int>();
        Abfrage("SELECT ausruestung_id FROM einsatz_ausruestung WHERE einsatz_id = @id ORDER BY reihenfolge",
                r => liste.Add(Zahl(r, "ausruestung_id")!.Value), ("@id", einsatzId));
        return liste;
    }

    /// <summary>Anhänger/Gerät an einen Eintrag hängen oder abnehmen, in einer laufenden Transaktion (Handlung.Ausruestung).</summary>
    private static int EinsatzAusruestungIn(Schreiber s, int einsatzId, int ausruestungId, bool dran, int? benutzerId)
    {
        if (dran)
            s.Ausfuehren("""
                INSERT INTO einsatz_ausruestung (einsatz_id, ausruestung_id, reihenfolge)
                SELECT @e, @a, COALESCE(MAX(reihenfolge), 0) + 1 FROM einsatz_ausruestung WHERE einsatz_id = @e
                """, ("@e", einsatzId), ("@a", ausruestungId));
        else
            s.Ausfuehren("DELETE FROM einsatz_ausruestung WHERE einsatz_id = @e AND ausruestung_id = @a",
                         ("@e", einsatzId), ("@a", ausruestungId));
        // Eintrag gilt als geändert (für die Versionsprüfung und "geändert von")
        return s.Ausfuehren("UPDATE einsatz SET geaendert_am = @jetzt, geaendert_von_id = @ich WHERE id = @e",
                            ("@jetzt", Jetzt()), ("@ich", benutzerId), ("@e", einsatzId));
    }

    // =================================================================
    //  Mitarbeiter
    // =================================================================

    public List<MitarbeiterDaten> LadeMitarbeiterStamm()
    {
        var heute = DateOnly.FromDateTime(DateTime.Today);
        var standorte = LadeAlleZeitraeume("standort").Where(z => z.GiltAm(heute))
                            .GroupBy(z => z.ZielId).ToDictionary(g => g.Key, g => g.OrderBy(z => z.Prioritaet).First().Name);
        var rollen = LadeAlleZeitraeume("rolle").Where(z => z.GiltAm(heute))
                            .GroupBy(z => z.ZielId).ToDictionary(g => g.Key, g => string.Join(", ", g.Select(z => z.Name).Distinct()));
        var liste = new List<MitarbeiterDaten>();
        bool mailDa = SpaltenVon("mitarbeiter").Contains("email");   // seit 1.63
        Abfrage("SELECT * FROM mitarbeiter ORDER BY anzeigename", r =>
        {
            int id = Zahl(r, "id")!.Value;
            liste.Add(new MitarbeiterDaten(id, Text(r, "anzeigename") ?? "", Text(r, "qs_nummer"), Text(r, "vorname"),
                Text(r, "nachname"), Text(r, "windows_user"), Text(r, "fuehrerscheinklasse"), JaNein(r, "ist_temporaer"),
                DatumOderNull(Roh(r, "gueltig_von")), DatumOderNull(Roh(r, "gueltig_bis")),
                Zahl(r, "sortierung") ?? 0, Text(r, "bemerkung"),
                standorte.GetValueOrDefault(id), rollen.GetValueOrDefault(id), mailDa ? Text(r, "email") : null));
        });
        return liste;
    }

    /// <summary>Alle Standort- oder Rollen-Zeiträume (art = "standort" oder "rolle"), ZielId = Mitarbeiter.</summary>
    private List<Zeitraum> LadeAlleZeitraeume(string art)
    {
        string sql = art == "standort"
            ? "SELECT x.id, x.mitarbeiter_id, s.name, x.gueltig_von, x.gueltig_bis, x.prioritaet, NULL AS bemerkung FROM mitarbeiter_standort x JOIN standort s ON s.id = x.standort_id"
            : "SELECT x.id, x.mitarbeiter_id, r.name, x.gueltig_von, x.gueltig_bis, 0 AS prioritaet, x.bemerkung FROM mitarbeiter_rolle x JOIN rolle r ON r.id = x.rolle_id";
        var liste = new List<Zeitraum>();
        Abfrage(sql, r => liste.Add(ZeitraumLesen(r, "mitarbeiter_id")));
        return liste;
    }

    private static Zeitraum ZeitraumLesen(System.Data.Common.DbDataReader r, string zielSpalte)
    {
        return new Zeitraum(Zahl(r, "id")!.Value, Zahl(r, zielSpalte)!.Value, Text(r, "name") ?? "",
                            DatumOderNull(Roh(r, "gueltig_von")), DatumOderNull(Roh(r, "gueltig_bis")),
                            Zahl(r, "prioritaet") ?? 0, Text(r, "bemerkung"));
    }

    /// <summary>Standorte einer Person (ZielId = Standort-Id), neueste zuerst.</summary>
    public List<Zeitraum> LadeStandortZeitraeume(int mitarbeiterId)
    {
        var liste = new List<Zeitraum>();
        Abfrage("""
                SELECT x.id, x.standort_id, s.name, x.gueltig_von, x.gueltig_bis, x.prioritaet, NULL AS bemerkung
                FROM mitarbeiter_standort x JOIN standort s ON s.id = x.standort_id
                WHERE x.mitarbeiter_id = @m
                ORDER BY COALESCE(x.gueltig_von, '1900-01-01') DESC, x.prioritaet
                """, r => liste.Add(ZeitraumLesen(r, "standort_id")), ("@m", mitarbeiterId));
        return liste;
    }

    /// <summary>Rollen einer Person (ZielId = Rollen-Id), neueste zuerst.</summary>
    public List<Zeitraum> LadeRollenZeitraeume(int mitarbeiterId)
    {
        var liste = new List<Zeitraum>();
        Abfrage("""
                SELECT x.id, x.rolle_id, r.name, x.gueltig_von, x.gueltig_bis, 0 AS prioritaet, x.bemerkung
                FROM mitarbeiter_rolle x JOIN rolle r ON r.id = x.rolle_id
                WHERE x.mitarbeiter_id = @m
                ORDER BY COALESCE(x.gueltig_von, '1900-01-01') DESC
                """, r => liste.Add(ZeitraumLesen(r, "rolle_id")), ("@m", mitarbeiterId));
        return liste;
    }

    /// <summary>Qualifikationen einer Person: Id -> Stufe (leer = einfach "Ja").</summary>
    public Dictionary<int, string?> LadeMitarbeiterQualifikationen(int mitarbeiterId)
    {
        var d = new Dictionary<int, string?>();
        Abfrage("SELECT qualifikation_id, stufe FROM mitarbeiter_qualifikation WHERE mitarbeiter_id = @m",
                r => d[Zahl(r, "qualifikation_id")!.Value] = Text(r, "stufe"), ("@m", mitarbeiterId));
        return d;
    }

    private static (string, object?)[] MitarbeiterWerte(MitarbeiterDaten m) => new (string, object?)[]
    {
        ("@name", m.Anzeigename.Trim()), ("@qs", Leer(m.QsNummer)), ("@vor", Leer(m.Vorname)), ("@nach", Leer(m.Nachname)),
        ("@win", Leer(m.WindowsUser?.Trim())), ("@fs", Leer(m.Fuehrerschein)), ("@temp", m.Temporaer ? 1 : 0),
        ("@von", Db(m.Eintritt)), ("@bis", Db(m.Austritt)), ("@sort", m.Sortierung), ("@bem", Leer(m.Bemerkung)),
        ("@mail", Leer(m.Email?.Trim())),
    };

    private static void PruefeMitarbeiter(Schreiber s, MitarbeiterDaten m)
    {
        if (string.IsNullOrWhiteSpace(m.Anzeigename)) throw new InvalidOperationException("Bitte einen Anzeigenamen eintragen (so steht die Person im Plan).");
        if (Convert.ToInt32(s.Wert("SELECT COUNT(*) FROM mitarbeiter WHERE anzeigename = @n AND id <> @id",
                                   ("@n", m.Anzeigename.Trim()), ("@id", m.Id))) > 0)
            throw new InvalidOperationException($"Den Anzeigenamen „{m.Anzeigename.Trim()}“ gibt es schon. Bitte z. B. den Anfangsbuchstaben des Vornamens dazunehmen.");
        if (!string.IsNullOrWhiteSpace(m.WindowsUser)
            && Convert.ToInt32(s.Wert("SELECT COUNT(*) FROM mitarbeiter WHERE windows_user = @w AND id <> @id",
                                      ("@w", m.WindowsUser.Trim()), ("@id", m.Id))) > 0)
            throw new InvalidOperationException($"Die Windows-Kennung „{m.WindowsUser.Trim()}“ hat schon eine andere Person.");
        if (!string.IsNullOrWhiteSpace(m.Email) && !m.Email.Contains('@'))
            throw new InvalidOperationException($"„{m.Email.Trim()}“ ist keine E-Mail-Adresse (das @ fehlt).");
        if (m.Eintritt is { } v && m.Austritt is { } b && b < v)
            throw new InvalidOperationException("Der Austritt liegt vor dem Eintritt.");
    }

    /// <summary>Grunddaten einer vorhandenen Person ändern.</summary>
    public void MitarbeiterAendern(MitarbeiterDaten m) => Schreiben(s =>
    {
        PruefeMitarbeiter(s, m);
        string mail = SpaltenVon("mitarbeiter").Contains("email") ? ", email = @mail" : "";
        return s.Ausfuehren($"""
            UPDATE mitarbeiter SET anzeigename = @name, qs_nummer = @qs, vorname = @vor, nachname = @nach,
                   windows_user = @win, fuehrerscheinklasse = @fs, ist_temporaer = @temp, gueltig_von = @von,
                   gueltig_bis = @bis, sortierung = @sort, bemerkung = @bem{mail}
            WHERE id = @id
            """, MitarbeiterWerte(m).Append(("@id", m.Id)).ToArray());
    });

    /// <summary>Neue Person mit Standort und Rolle ab dem Eintritt (beides braucht sie, sonst steht sie nirgends im Plan).</summary>
    public int MitarbeiterAnlegen(MitarbeiterDaten m, int standortId, int rolleId) => Schreiben(s =>
    {
        PruefeMitarbeiter(s, m with { Id = 0 });
        bool mailDa = SpaltenVon("mitarbeiter").Contains("email");
        int id = Convert.ToInt32(s.Wert($"""
            INSERT INTO mitarbeiter (anzeigename, qs_nummer, vorname, nachname, windows_user, fuehrerscheinklasse,
                                     ist_temporaer, gueltig_von, gueltig_bis, sortierung, bemerkung{(mailDa ? ", email" : "")})
            VALUES (@name, @qs, @vor, @nach, @win, @fs, @temp, @von, @bis, @sort, @bem{(mailDa ? ", @mail" : "")});
            {NeueIdSql}
            """, MitarbeiterWerte(m)));
        s.Ausfuehren("INSERT INTO mitarbeiter_standort (mitarbeiter_id, standort_id, gueltig_von, gueltig_bis, prioritaet) VALUES (@m, @s, @von, NULL, 9)",
                     ("@m", id), ("@s", standortId), ("@von", Db(m.Eintritt)));
        s.Ausfuehren("INSERT INTO mitarbeiter_rolle (mitarbeiter_id, rolle_id, abteilung_id, gueltig_von, gueltig_bis) VALUES (@m, @r, @a, @von, NULL)",
                     ("@m", id), ("@r", rolleId), ("@a", _einstellungen.AbteilungId), ("@von", Db(m.Eintritt)));
        return id;
    });

    /// <summary>
    /// Dauerhaft versetzen ab einem Tag: der bisherige Stammstandort endet am Vortag,
    /// der neue gilt ab dem Tag. Vorübergehende Abordnungen (Priorität 1) bleiben.
    /// </summary>
    /// <param name="rollenMitnehmen">1.328: Versetzen in eine ANDERE Abteilung: die Rollen der alten Abteilung
    /// enden am Vortag und gelten ab dem Tag in der neuen (sonst hätte die Person drüben keine Rechte und
    /// hier weiter welche). Alles in derselben Transaktion. VBA-Vergleich: BeginTrans ... CommitTrans um beide Schritte.</param>
    public void Versetzen(int mitarbeiterId, int standortId, DateOnly ab, bool rollenMitnehmen = false) => Schreiben(s =>
    {
        string abText = Datumshilfe.FuerDatenbank(ab), vortag = Datumshilfe.FuerDatenbank(ab.AddDays(-1));
        if (rollenMitnehmen)
        {
            int neu = Convert.ToInt32(s.Wert("SELECT abteilung_id FROM standort WHERE id = @s", ("@s", standortId)));
            int? alt = s.Wert("""
                SELECT st.abteilung_id FROM mitarbeiter_standort ms JOIN standort st ON st.id = ms.standort_id
                WHERE ms.mitarbeiter_id = @m AND ms.prioritaet = 9 AND (ms.gueltig_von IS NULL OR ms.gueltig_von < @ab)
                ORDER BY ms.gueltig_von DESC
                """, ("@m", mitarbeiterId), ("@ab", abText)) is { } w and not DBNull ? Convert.ToInt32(w) : null;
            if (alt is int a && a != neu)
            {
                // Rollen, die erst ab dem Tag beginnen würden, einfach umhängen
                s.Ausfuehren("UPDATE mitarbeiter_rolle SET abteilung_id = @neu WHERE mitarbeiter_id = @m AND abteilung_id = @alt AND gueltig_von >= @ab",
                             ("@neu", neu), ("@m", mitarbeiterId), ("@alt", a), ("@ab", abText));
                // Laufende: drüben neu ab dem Tag (gleiches Ende), hier am Vortag beenden
                s.Ausfuehren("""
                    INSERT INTO mitarbeiter_rolle (mitarbeiter_id, rolle_id, abteilung_id, gueltig_von, gueltig_bis, bemerkung)
                    SELECT mitarbeiter_id, rolle_id, @neu, @ab, gueltig_bis, bemerkung FROM mitarbeiter_rolle
                    WHERE mitarbeiter_id = @m AND abteilung_id = @alt
                      AND (gueltig_von IS NULL OR gueltig_von < @ab) AND (gueltig_bis IS NULL OR gueltig_bis >= @ab)
                    """, ("@neu", neu), ("@ab", abText), ("@m", mitarbeiterId), ("@alt", a));
                s.Ausfuehren("""
                    UPDATE mitarbeiter_rolle SET gueltig_bis = @vortag
                    WHERE mitarbeiter_id = @m AND abteilung_id = @alt
                      AND (gueltig_von IS NULL OR gueltig_von < @ab) AND (gueltig_bis IS NULL OR gueltig_bis >= @ab)
                    """, ("@vortag", vortag), ("@m", mitarbeiterId), ("@alt", a), ("@ab", abText));
            }
        }
        // Stammstandorte, die erst ab dem Tag beginnen würden, sind damit hinfällig
        s.Ausfuehren("DELETE FROM mitarbeiter_standort WHERE mitarbeiter_id = @m AND prioritaet = 9 AND gueltig_von >= @ab",
                     ("@m", mitarbeiterId), ("@ab", abText));
        // Die übrigen laufen am Vortag aus
        s.Ausfuehren("""
            UPDATE mitarbeiter_standort SET gueltig_bis = @vortag
            WHERE mitarbeiter_id = @m AND prioritaet = 9 AND (gueltig_bis IS NULL OR gueltig_bis >= @ab)
            """, ("@m", mitarbeiterId), ("@ab", abText), ("@vortag", vortag));
        return s.Ausfuehren("INSERT INTO mitarbeiter_standort (mitarbeiter_id, standort_id, gueltig_von, gueltig_bis, prioritaet) VALUES (@m, @s, @ab, NULL, 9)",
                            ("@m", mitarbeiterId), ("@s", standortId), ("@ab", abText));
    });

    /// <summary>1.281: Stammstandort für eine Person ohne jeden Standort (von = null: schon immer).</summary>
    public void StandortGeben(int mitarbeiterId, int standortId, DateOnly? von) => Schreiben(s =>
        s.Ausfuehren("INSERT INTO mitarbeiter_standort (mitarbeiter_id, standort_id, gueltig_von, gueltig_bis, prioritaet) VALUES (@m, @s, @von, NULL, 9)",
                     ("@m", mitarbeiterId), ("@s", standortId), ("@von", Db(von))));

    /// <summary>Vorübergehend an einem anderen Standort (z. B. Aushilfe): gilt in diesem Zeitraum vor dem Stammstandort.</summary>
    public void Abordnen(int mitarbeiterId, int standortId, DateOnly von, DateOnly bis) => Schreiben(s =>
        s.Ausfuehren("INSERT INTO mitarbeiter_standort (mitarbeiter_id, standort_id, gueltig_von, gueltig_bis, prioritaet) VALUES (@m, @s, @von, @bis, 1)",
                     ("@m", mitarbeiterId), ("@s", standortId), ("@von", Datumshilfe.FuerDatenbank(von)), ("@bis", Datumshilfe.FuerDatenbank(bis))));

    /// <summary>Rolle dazu (auch befristet, z. B. eine Woche Steuerer als Vertretung).</summary>
    /// <param name="abteilungId">1.328: Rolle für eine andere Abteilung (z. B. Hilfssteuerer drüben); null = gezeigte Abteilung.</param>
    public void RolleHinzufuegen(int mitarbeiterId, int rolleId, DateOnly? von, DateOnly? bis, string? bemerkung, int? abteilungId = null) => Schreiben(s =>
        s.Ausfuehren("INSERT INTO mitarbeiter_rolle (mitarbeiter_id, rolle_id, abteilung_id, gueltig_von, gueltig_bis, bemerkung) VALUES (@m, @r, @a, @von, @bis, @bem)",
                     ("@m", mitarbeiterId), ("@r", rolleId), ("@a", abteilungId ?? _einstellungen.AbteilungId),
                     ("@von", Db(von)), ("@bis", Db(bis)), ("@bem", Leer(bemerkung))));

    /// <summary>Einen Standort- oder Rollen-Zeitraum am Tag "bis" enden lassen (null = wieder unbefristet).</summary>
    public void ZeitraumBeenden(bool standort, int zeitraumId, DateOnly? bis) => Schreiben(s =>
        s.Ausfuehren($"UPDATE {(standort ? "mitarbeiter_standort" : "mitarbeiter_rolle")} SET gueltig_bis = @bis WHERE id = @id",
                     ("@bis", Db(bis)), ("@id", zeitraumId)));

    /// <summary>Einen Standort- oder Rollen-Zeitraum ganz löschen (z. B. falsch angelegt).</summary>
    public void ZeitraumLoeschen(bool standort, int zeitraumId) => Schreiben(s =>
        s.Ausfuehren($"DELETE FROM {(standort ? "mitarbeiter_standort" : "mitarbeiter_rolle")} WHERE id = @id", ("@id", zeitraumId)));

    /// <summary>Qualifikationen setzen: genau diese Ids (mit Stufe), alle anderen weg.</summary>
    public void QualifikationenSetzen(int mitarbeiterId, IReadOnlyDictionary<int, string?> qualifikationen) => Schreiben(s =>
    {
        s.Ausfuehren("DELETE FROM mitarbeiter_qualifikation WHERE mitarbeiter_id = @m", ("@m", mitarbeiterId));
        foreach (var (id, stufe) in qualifikationen)
            s.Ausfuehren("INSERT INTO mitarbeiter_qualifikation (mitarbeiter_id, qualifikation_id, stufe) VALUES (@m, @q, @s)",
                         ("@m", mitarbeiterId), ("@q", id), ("@s", Leer(stufe)));
        return 0;
    });

    /// <summary>
    /// Endgültig löschen: nur wenn die Person nirgends vorkommt (kein Eintrag, keine Serie,
    /// keine Bereitschaft, kein Urlaubsantrag, kein Fahrzeug). Sonst Austritt eintragen.
    /// </summary>
    public bool MitarbeiterLoeschen(int id)
    {
        string urlaub = SpaltenVon("urlaubsantrag").Count > 0
            ? "OR EXISTS (SELECT 1 FROM urlaubsantrag u WHERE u.mitarbeiter_id = @id)" : "";
        return Schreiben(s => MitarbeiterLoeschenIn(s, id, urlaub));
    }

    private static bool MitarbeiterLoeschenIn(Schreiber s, int id, string urlaub)
    {
        bool benutzt = Convert.ToInt32(s.Wert($"""
            SELECT CASE WHEN
                   EXISTS (SELECT 1 FROM einsatz e WHERE @id IN (e.mitarbeiter_id, e.av_mitarbeiter_id, e.eingetragen_von_id, e.geaendert_von_id))
                OR EXISTS (SELECT 1 FROM serientermin x WHERE @id IN (x.mitarbeiter_id, x.av_mitarbeiter_id, x.erstellt_von_id))
                OR EXISTS (SELECT 1 FROM bereitschaft b WHERE @id IN (b.mitarbeiter_id, b.eingetragen_von_id))
                OR EXISTS (SELECT 1 FROM aus_team_mitglied t WHERE t.mitarbeiter_id = @id)
                OR EXISTS (SELECT 1 FROM fahrzeug f WHERE f.primaerer_fahrer_id = @id)
                OR EXISTS (SELECT 1 FROM zaehler_korrektur z WHERE z.eingetragen_von_id = @id)
                {urlaub}
            THEN 1 ELSE 0 END
            """, ("@id", id))) == 1;
        if (benutzt) return false;
        s.Ausfuehren("DELETE FROM mitarbeiter_qualifikation WHERE mitarbeiter_id = @id", ("@id", id));
        s.Ausfuehren("DELETE FROM mitarbeiter_rolle WHERE mitarbeiter_id = @id", ("@id", id));
        s.Ausfuehren("DELETE FROM mitarbeiter_standort WHERE mitarbeiter_id = @id", ("@id", id));
        s.Ausfuehren("DELETE FROM mitarbeiter WHERE id = @id", ("@id", id));
        return true;
    }

    // =================================================================
    //  Einstellungen (Tabelle einstellung)
    // =================================================================

    public List<EinstellungZeile> LadeEinstellungen()
    {
        var liste = new List<EinstellungZeile>();
        Abfrage("SELECT schluessel, wert, beschreibung FROM einstellung ORDER BY schluessel",
                r => liste.Add(new EinstellungZeile(Text(r, "schluessel") ?? "", BenutzerPfad.FremdeAnpassen(Text(r, "wert")), Text(r, "beschreibung"))));   // 1.777
        return liste;
    }

    /// <summary>Mehrere Einstellungen auf einmal speichern (eine Transaktion).</summary>
    public void EinstellungenSpeichern(IEnumerable<(string Schluessel, string? Wert)> werte)
    {
        Schreiben(s =>
        {
            foreach (var (schluessel, wert) in werte)
            {
                // 1.777 (Anwender 29.12.2026): eigener Benutzerordner als {USERPROFILE}, damit der Pfad bei allen passt
                string? w = BenutzerPfad.FuerDatenbank(wert);
                int n = s.Ausfuehren("UPDATE einstellung SET wert = @w WHERE schluessel = @s", ("@w", Leer(w)), ("@s", schluessel));
                if (n == 0) s.Ausfuehren("INSERT INTO einstellung (schluessel, wert) VALUES (@s, @w)", ("@s", schluessel), ("@w", Leer(w)));
            }
            return 0;
        });
        EinstellungswerteVergessen();   // 1.757: das eigene Programm sieht den neuen Wert sofort
    }

    // =================================================================
    //  Qualifikationen (Liste der Fähigkeiten)
    // =================================================================

    public int QualifikationAnlegen(string name) => Schreiben(s =>
    {
        if (string.IsNullOrWhiteSpace(name)) throw new InvalidOperationException("Bitte einen Namen eintragen.");
        if (Convert.ToInt32(s.Wert("SELECT COUNT(*) FROM qualifikation WHERE name = @n", ("@n", name.Trim()))) > 0)
            throw new InvalidOperationException($"„{name.Trim()}“ gibt es schon.");
        return Convert.ToInt32(s.Wert($"""
            INSERT INTO qualifikation (name, sortierung, aktiv)
            VALUES (@n, (SELECT COALESCE(MAX(sortierung), 0) + 10 FROM qualifikation), 1);
            {NeueIdSql}
            """, ("@n", name.Trim())));
    });

    public void QualifikationAktiv(int id, bool aktiv) => Schreiben(s =>
        s.Ausfuehren("UPDATE qualifikation SET aktiv = @a WHERE id = @id", ("@a", aktiv ? 1 : 0), ("@id", id)));

    /// <summary>
    /// 1.282: Qualifikation umbenennen. Wer sie hat, behält sie (verknüpft ist über die Id, nicht den Namen).
    /// Ist sie die Team-Qualifikation (Einstellung team_qualifikation, dort steht der Name), zieht die Einstellung mit.
    /// </summary>
    public void QualifikationUmbenennen(int id, string neuerName) => Schreiben(s =>
    {
        string neu = (neuerName ?? "").Trim();
        if (neu.Length == 0) throw new InvalidOperationException("Bitte einen Namen eintragen.");
        if (neu.Length > 100) throw new InvalidOperationException("Der Name ist zu lang (höchstens 100 Zeichen).");
        if (Convert.ToInt32(s.Wert("SELECT COUNT(*) FROM qualifikation WHERE LOWER(name) = LOWER(@n) AND id <> @id", ("@n", neu), ("@id", id))) > 0)
            throw new InvalidOperationException($"„{neu}“ gibt es schon.");
        string alt = Convert.ToString(s.Wert("SELECT name FROM qualifikation WHERE id = @id", ("@id", id))) ?? "";
        s.Ausfuehren("UPDATE qualifikation SET name = @n WHERE id = @id", ("@n", neu), ("@id", id));
        s.Ausfuehren("UPDATE einstellung SET wert = @n WHERE schluessel = 'team_qualifikation' AND LOWER(LTRIM(RTRIM(wert))) = LOWER(@alt)",
                     ("@n", neu), ("@alt", alt));
        return 0;
    });

    /// <summary>
    /// 1.282: Wo wird die Qualifikation benutzt? Leer = kann gelöscht werden.
    /// VBA-Vergleich: vor dem Löschen einer Zeile mit ZÄHLENWENN in allen Blättern nachsehen.
    /// </summary>
    public List<string> QualifikationBenutzt(int id)
    {
        var wo = new List<string>();
        void Zaehle(string tabelle, string spalte, string text)
        {
            if (!SpaltenVon(tabelle).Contains(spalte)) return;   // ältere Datenbank ohne diese Spalte
            int n = 0;
            Abfrage($"SELECT COUNT(*) FROM {tabelle} WHERE {spalte} = @id", r => n = Convert.ToInt32(r.GetValue(0)), ("@id", id));
            if (n > 0) wo.Add($"{n} {text}");
        }
        Zaehle("mitarbeiter_qualifikation", "qualifikation_id", "Mitarbeiter haben sie");
        Zaehle("fahrzeug", "benoetigte_qualifikation_id", "Fahrzeug(e) verlangen sie");
        Zaehle("ausruestung", "benoetigte_qualifikation_id", "Anhänger/Gerät(e) verlangen sie");
        if (HatUrlaub) Zaehle("urlaubssperre", "qualifikation_id", "Urlaubssperre(n) gelten für sie");
        string name = "";
        Abfrage("SELECT name FROM qualifikation WHERE id = @id", r => name = Convert.ToString(r.GetValue(0)) ?? "", ("@id", id));
        if (TeamQualifikation is { } team && string.Equals(team, name.Trim(), StringComparison.OrdinalIgnoreCase))
            wo.Add("sie ist die Team-Qualifikation (Einstellung „team_qualifikation“)");
        return wo;
    }

    /// <summary>1.282: Qualifikation endgültig löschen, nur wenn sie nirgends benutzt wird (sonst Haken weg = ausblenden).</summary>
    public void QualifikationLoeschen(int id)
    {
        var wo = QualifikationBenutzt(id);
        if (wo.Count > 0)
            throw new InvalidOperationException("Löschen geht nicht, sie wird noch benutzt:\n\n• " + string.Join("\n• ", wo) +
                                                "\n\nStattdessen den Haken wegnehmen: dann steht sie nicht mehr zur Auswahl.");
        Schreiben(s => s.Ausfuehren("DELETE FROM qualifikation WHERE id = @id", ("@id", id)));
    }
}
