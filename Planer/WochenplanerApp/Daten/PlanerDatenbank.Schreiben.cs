// =====================================================================
//  PlanerDatenbank.Schreiben.cs – Einträge ändern, anlegen, löschen
// =====================================================================
//  "partial class" heißt: Die Klasse PlanerDatenbank ist auf zwei Dateien
//  verteilt. PlanerDatenbank.cs LIEST, diese Datei SCHREIBT. Für C# ist
//  es trotzdem eine einzige Klasse. VBA-Vergleich: ein Modul, das man der
//  Übersicht halber in zwei Teile geschnitten hat.
//
//  Regeln, die hier gelten:
//    * Leere Zeilen werden nicht gespeichert. Wird ein Eintrag ganz
//      geleert, löscht ihn das Fenster (siehe IstInhaltLeerIn).
//    * Jede Änderung setzt geaendert_am und geaendert_von_id.
//    * Gleichzeitige Änderungen: Beim Speichern wird geprüft, ob
//      geaendert_am noch so ist wie beim Laden. Hat inzwischen jemand
//      anderes gespeichert, wird NICHT überschrieben (Ergebnis "Veraltet").
//      Mit der SQLite-Arbeitskopie arbeitet nur einer; wichtig wird das,
//      wenn später alle auf denselben SQL Server schreiben.
//    * Mehrere Schritte, die zusammengehören (z. B. Eintrag und seine
//      Hervorhebungen löschen), laufen in einer Transaktion: entweder
//      alles oder nichts. VBA-Vergleich: cn.BeginTrans / cn.CommitTrans.
// =====================================================================

using System.Data.Common;
using System.Text.RegularExpressions;

namespace Wochenplaner.Daten;

/// <summary>Was beim Speichern herauskam.</summary>
public enum Speicherergebnis
{
    Gespeichert,   // alles gut
    Veraltet,      // jemand anderes hat den Eintrag inzwischen geändert: nichts überschrieben
    Fehlt          // den Eintrag gibt es nicht mehr (z. B. gelöscht)
}

/// <summary>
/// Kompletter Inhalt eines Eintrags vor dem Löschen, damit "Rückgängig"
/// ihn genau so wieder anlegen kann (mit derselben ID, Hervorhebungen und Geräten).
/// </summary>
public record EinsatzSicherung(
    Dictionary<string, object?> Einsatz,
    List<Dictionary<string, object?>> Formate,
    List<Dictionary<string, object?>> Ausruestung);

public partial class PlanerDatenbank
{
    /// <summary>
    /// Welche Spalte im Planer (Name in PlanZeile) welche Spalte in der Tabelle einsatz ist.
    /// Nur diese Spalten darf das Fenster ändern; alles andere wird abgelehnt.
    /// </summary>
    public static readonly IReadOnlyDictionary<string, string> Spalten = new Dictionary<string, string>
    {
        ["Org"]            = "org_id",
        ["Gruppe"]         = "av_mitarbeiter_id",
        ["Fahrzeug"]       = "fahrzeug_id",
        ["Taetigkeit"]     = "taetigkeit",
        ["Ort"]            = "ort",
        ["Hinweis"]        = "hinweis",
        ["Zeit"]           = "zeit",
        ["Auftrag"]        = "auftrag_nr",
        ["Produkt"]        = "produkt",
        ["EingetragenVon"] = "eingetragen_von_id",
        ["Erledigt"]       = "status_id",
        ["Gruende"]        = "gruende",
        ["Name"]           = "info_titel",   // nur bei Infozeilen (eigener Titel), siehe HauptFenster.Aenderbar
    };

    /// <summary>Diese Spalten zählen als "Inhalt". Sind alle leer, ist der Eintrag leer.</summary>
    private static readonly string[] InhaltSpalten =
    {
        "org_id", "av_mitarbeiter_id", "fahrzeug_id", "taetigkeit", "ort", "ort_link", "hinweis",
        "zeit", "auftrag_nr", "auftrag_link", "produkt", "eingetragen_von_id", "status_id", "gruende", "info_titel"
    };

    /// <summary>
    /// 1.186 (Prüfbericht N5): Höchstlängen der Textspalten (wie in 01_schema.sql). SQLite prüft sie
    /// nicht, SQL Server lehnt längere Texte ab. Darum prüft das Programm selbst und sagt, was zu lang ist.
    /// </summary>
    public static readonly IReadOnlyDictionary<string, int> Hoechstlaengen = new Dictionary<string, int>
    {
        ["info_titel"] = 100, ["taetigkeit"] = 1000, ["ort"] = 200, ["ort_link"] = 1000, ["hinweis"] = 1000,
        ["zeit"] = 50, ["auftrag_nr"] = 50, ["auftrag_link"] = 1000, ["produkt"] = 50, ["gruende"] = 1000,
        ["neu_planen_grund"] = 20, ["outlook_id"] = 400,
    };

    /// <summary>Ist ein Text zu lang für seine Spalte? Dann Ausnahme mit verständlichem Text.</summary>
    private static void LaengenPruefen((string Spalte, object? Wert)[] werte)
    {
        // 1.281: Auftragsnummer ohne Leerzeichen am Rand speichern (der Auftragspool sucht genau danach)
        for (int i = 0; i < werte.Length; i++)
            if (werte[i].Spalte == "auftrag_nr" && werte[i].Wert is string nr && nr != nr.Trim())
                werte[i] = (werte[i].Spalte, nr.Trim());
        foreach (var (spalte, wert) in werte)
            if (wert is string text && Hoechstlaengen.TryGetValue(spalte, out int hoechstens) && text.Length > hoechstens)
            {
                string name = Spalten.FirstOrDefault(s => s.Value == spalte).Key ?? spalte;
                throw new InvalidOperationException(
                    $"Der Text in „{name}“ ist zu lang: {text.Length} Zeichen, erlaubt sind höchstens {hoechstens}.");
            }
    }

    private bool IstSqlite => _einstellungen.Datenbanktyp.Equals("SQLite", StringComparison.OrdinalIgnoreCase);

    /// <summary>Jetzt als Text, so wie geaendert_am gespeichert wird.</summary>
    // 1.705 (Anwender 26.12.2026): im Testmodus das gespielte Datum mit der echten Uhrzeit (wie bei „Eingetragen von“ erwartet)
    private static string Jetzt() =>
        (Testmodus.Heute is DateOnly gespielt ? gespielt.ToDateTime(TimeOnly.FromDateTime(DateTime.Now)) : DateTime.Now).ToString("yyyy-MM-dd HH:mm:ss.fff");

    // =================================================================
    //  Werkzeug: mehrere Befehle in EINER Transaktion
    // =================================================================

    /// <summary>
    /// Öffnet die Verbindung, startet eine Transaktion, lässt "arbeit" die
    /// Befehle ausführen und bestätigt am Ende. Geht etwas schief, wird
    /// alles zurückgenommen (Rollback), die Datenbank bleibt wie vorher.
    /// </summary>
    /// <param name="ohneVersion">1.286: Für Umbauten beim Start (SchemaErgaenzen). Die zählen nicht als Änderung
    /// eines Eintrags. Wichtig beim Umzug in eine leere SQL-Server-Datenbank: Dort gibt es noch keine
    /// Abteilung, der Änderungszähler (Tabelle aenderung) könnte also noch gar nicht angelegt werden.</param>
    /// <param name="abteilungId">1.475: Änderungszähler dieser Abteilung statt der gezeigten (Übernahme in eine andere Abteilung).</param>
    private T Schreiben<T>(Func<Schreiber, T> arbeit, bool ohneVersion = false, int? abteilungId = null)
    {
        if (_einstellungen.NurLesen)
            throw new InvalidOperationException(
                $"Das Programm ist auf \"nur lesen\" gestellt ({Einstellungen.Dateiname}: \"NurLesen\": true).");

        if (_geteilt.Value != null && !_inSitzungsdatei.Value)   // 1.246: siehe Lesevorgang (würde sich selbst aussperren); 1.251: Sitzungsdatei ist eine andere Datei
            throw new InvalidOperationException("Schreiben während eines Lesevorgangs ist nicht erlaubt.");
        using var fensterMessung = FensterDbMessen();   // 1.250: im Fenster-Thread? (Messprotokoll)
        using var verbindung = VerbindungOeffnen();
        using var transaktion = verbindung.BeginTransaction();
        var schreiber = new Schreiber(verbindung, transaktion, !ohneVersion && HatVersion, abteilungId ?? _einstellungen.AbteilungId);
        T ergebnis = arbeit(schreiber);
        // 1.476: Handeln hat den Grunddaten-Zähler schon mit dem Verlauf zusammen gelesen (ein Weg weniger)
        long? gdNachher = schreiber.GrunddatenGelesen ? schreiber.Grunddaten : GrunddatenStandIn(schreiber);   // 1.251: hat diese Änderung Grunddaten berührt?
        transaktion.Commit();   // erst jetzt ist alles wirklich gespeichert
        GrunddatenGeschrieben(gdNachher);
        return ergebnis;
    }

    /// <summary>
    /// 1.469 (Stresstest 07.12.2026, 18 Deadlocks auf Azure): Schreibsperre (Änderungszähler der Abteilung)
    /// ZUERST holen, dann arbeiten. Handeln macht das schon immer; Serien holten sie erst nach der
    /// Serien-Vorlage. Deren Grunddaten-Trigger sperrt aber vorher den Grunddaten-Zähler, den jede
    /// Handlung am Ende liest -> zwei warten aufeinander, SQL Server bricht eine ab (Fehler 1205).
    /// Mit fester Reihenfolge (erst Zähler, dann alles andere) kann das nicht mehr passieren.
    /// VBA-Vergleich: zwei Makros, die zwei Dateien öffnen, immer in derselben Reihenfolge öffnen lassen.
    /// </summary>
    private T SchreibenSperreZuerst<T>(Func<Schreiber, T> arbeit) =>
        MitDeadlockWiederholung(() => Schreiben(s => { _ = s.Stand; return arbeit(s); }));

    /// <summary>
    /// 1.469: Wurde die Transaktion als Deadlock-Opfer abgebrochen (SQL Server 1205), hat der Server
    /// schon alles zurückgenommen. Dann einmal kurz warten und noch einmal versuchen. Nur für Arbeit,
    /// die außerhalb der Datenbank nichts verändert (sonst passierte das doppelt).
    /// </summary>
    internal static T MitDeadlockWiederholung<T>(Func<T> aktion)
    {
        for (int versuch = 1; ; versuch++)
        {
            try { return aktion(); }
            catch (Exception fehler) when (versuch < 3 && IstDeadlock(fehler))
            {
                Interlocked.Increment(ref _deadlockWiederholt);
                Thread.Sleep(50 + Random.Shared.Next(200 * versuch));   // zufällig, damit nicht beide gleichzeitig wieder anfangen
            }
        }
    }

    private static int _deadlockWiederholt;
    /// <summary>1.469: wie oft seit Programmstart nach einem Deadlock neu versucht wurde (Stresstest-Bericht).</summary>
    public static int DeadlockWiederholt => Volatile.Read(ref _deadlockWiederholt);

    internal static bool IstDeadlock(Exception? fehler)
    {
        for (var f = fehler; f != null; f = f.InnerException)
            if (f is Microsoft.Data.SqlClient.SqlException { Number: 1205 }) return true;
        return false;
    }

    // =================================================================
    //  1.185: Versionsnummer je Eintrag (Prüfbericht K1, H4, H6)
    // =================================================================
    //  Jeder Eintrag (Tabelle einsatz) hat eine ganze Zahl "version". Sie wird
    //  bei JEDER Änderung neu gesetzt, und zwar auf den Änderungszähler der
    //  Abteilung (Tabelle aenderung). Der Zähler wird in jeder Transaktion, die
    //  Einträge ändert, um 1 erhöht. So ist jede neue Version größer als alle
    //  früheren, auf jedem Rechner gleich, ohne Uhrzeit (früher: geaendert_am).
    //
    //  Wer speichert, gibt die Version mit, die er geladen hat. Ist sie in der
    //  Datenbank inzwischen eine andere, hat jemand anderes geändert: dann wird
    //  nichts überschrieben ("Veraltet").
    //  VBA-Vergleich: wie eine laufende Nummer in einer Spalte, die jedes
    //  Speichern hochzählt; stimmt sie nicht mehr, hat jemand dazwischen gespeichert.
    // =================================================================

    /// <summary>Hat die Datenbank schon Versionsnummern? (ältere Datenbank nur lesen: nein)</summary>
    internal bool HatVersion
    {
        get
        {
            // 1.279: In der Sitzungsdatei (<db>_anwesend.db) gibt es keine Einsätze; vorher stand bei
            // jedem Start "no such table: einsatz" im Fehlerprotokoll (harmlos).
            if (_inSitzungsdatei.Value) return false;
            try { return SpaltenVon("einsatz").Contains("version") && SpaltenVon("aenderung").Count > 0; }
            catch (Exception fehler) { Fehlerprotokoll.Schreiben(fehler); return false; }
        }
    }

    /// <summary>Findet "UPDATE einsatz SET " (nicht einsatz_format usw.), siehe Schreiber.Befehl.</summary>
    private static readonly Regex UpdateEinsatz = new(@"UPDATE\s+einsatz\s+SET\s+", RegexOptions.Compiled);

    /// <summary>Führt Befehle innerhalb einer Transaktion aus (siehe Schreiben).</summary>
    /// <summary>1.470: Befehle in Schreib-Transaktionen seit Programmstart (jeder = ein Weg zum Server; Messung/Tests).</summary>
    public static long SchreibBefehle => Interlocked.Read(ref _schreibBefehle);
    private static long _schreibBefehle;

    internal sealed class Schreiber(DbConnection verbindung, DbTransaction transaktion, bool mitVersion, int abteilungId)
    {
        private long? _stand;

        /// <summary>1.476: Zeitpunkt (Stopwatch.GetTimestamp), zu dem die Schreibsperre (Zähler) geholt wurde; 0 = noch nicht.</summary>
        public long StandZeitpunkt { get; private set; }

        /// <summary>1.476: Grunddaten-Zähler wurde in dieser Transaktion schon gelesen (siehe Schreiben).</summary>
        public bool GrunddatenGelesen { get; set; }
        public long? Grunddaten { get; set; }

        /// <summary>1.476: Hat diese Transaktion die Schreibsperre (den Zähler) schon? (ohne Versionen gibt es keine)</summary>
        public bool HatStand => _stand != null || !mitVersion;

        /// <summary>
        /// 1.478: Zeitlimit je Befehl in Sekunden (null = Vorgabe 30 s). Für große Aufräumarbeiten (Abteilung leeren,
        /// Excel-Sync), bei denen ein einziger DELETE auf Azure Basic deutlich länger braucht.
        /// </summary>
        public int? Zeitlimit { get; set; }

        /// <summary>1.476: in dieser Transaktion schon nachgeschlagene Namen (Verlauf), Schlüssel = Spalte|Nummer.</summary>
        public Dictionary<string, string?> Namen { get; } = new();

        /// <summary>
        /// Neue Versionsnummer dieser Transaktion: beim ersten Abruf wird der Änderungszähler
        /// der Abteilung um 1 erhöht. Ab da wartet jeder andere, der Einträge ändern will,
        /// bis diese Transaktion fertig ist (so kann niemand zwischen Prüfen und Speichern schreiben).
        /// </summary>
        public long Stand
        {
            get
            {
                if (_stand is long s) return s;
                if (!mitVersion) return 0;
                _stand = 0;   // schon gesetzt, damit die Befehle hier drin nicht noch einmal fragen
                // 1.476: Erhöhen und Lesen in EINEM Befehl (ein Weg zum Server statt zwei)
                if (SpeichernGebuendelt
                    && Wert("UPDATE aenderung SET zaehler = zaehler + 1 WHERE abteilung_id = @a;\n" +
                            "SELECT zaehler FROM aenderung WHERE abteilung_id = @a", ("@a", abteilungId)) is { } gelesen)
                {
                    _stand = Convert.ToInt64(gelesen);
                    StandZeitpunkt = System.Diagnostics.Stopwatch.GetTimestamp();
                    return _stand.Value;
                }
                if (Ausfuehren("UPDATE aenderung SET zaehler = zaehler + 1 WHERE abteilung_id = @a", ("@a", abteilungId)) == 0)
                    Ausfuehren("""
                        INSERT INTO aenderung (abteilung_id, zaehler)
                        SELECT @a, COALESCE(MAX(version), 0) + 1 FROM einsatz
                        """, ("@a", abteilungId));
                _stand = Convert.ToInt64(Wert("SELECT zaehler FROM aenderung WHERE abteilung_id = @a", ("@a", abteilungId)));
                StandZeitpunkt = System.Diagnostics.Stopwatch.GetTimestamp();
                return _stand.Value;
            }
        }

        /// <summary>
        /// 1.476 (Stresstest 07.12.2026: "Sperre warten" bis 29 s, weil jede Speicherung die Sperre ~0,3 s hält):
        /// Wie ZeilenMehrfach, aber hat die Transaktion die Schreibsperre noch nicht, wird der Zähler im
        /// SELBEN Befehl davor erhöht und gelesen. Reihenfolge bleibt: erst Sperre, dann lesen. Spart zwei Wege
        /// zum Server. VBA-Vergleich: zwei cn.Execute-Zeilen zu einer zusammengefasst, mit ";" getrennt.
        /// </summary>
        public List<List<Dictionary<string, object?>>> ZeilenMehrfachMitStand(string sql, params (string, object?)[] parameter)
        {
            if (HatStand) return ZeilenMehrfach(sql, parameter);
            var teile = ZeilenMehrfach(
                "UPDATE aenderung SET zaehler = zaehler + 1 WHERE abteilung_id = @stand_abteilung;\n" +
                "SELECT zaehler FROM aenderung WHERE abteilung_id = @stand_abteilung;\n" + sql,
                parameter.Append(("@stand_abteilung", (object?)abteilungId)).ToArray());
            if (teile.Count > 0 && teile[0].Count == 1)
            {
                _stand = Convert.ToInt64(teile[0][0].Values.First());
                StandZeitpunkt = System.Diagnostics.Stopwatch.GetTimestamp();
                return teile.Skip(1).ToList();
            }
            // Noch keine Zählerzeile (neue Abteilung): der gewohnte Weg legt sie an, dann noch einmal lesen
            _ = Stand;
            return ZeilenMehrfach(sql, parameter);
        }

        private DbCommand Befehl(string sql, (string Name, object? Wert)[] parameter)
        {
            // Jede Änderung an einem Eintrag bekommt automatisch die neue Versionsnummer.
            // So kann keine Stelle im Programm das vergessen (auch Hervorhebungen, Geräte, Verschieben ...).
            if (mitVersion && UpdateEinsatz.IsMatch(sql))
            {
                sql = UpdateEinsatz.Replace(sql, m => m.Value + "version = @neueversion, ");
                parameter = parameter.Append(("@neueversion", (object?)Stand)).ToArray();
            }
            Interlocked.Increment(ref _schreibBefehle);
            var befehl = verbindung.CreateCommand();
            befehl.Transaction = transaktion;
            befehl.CommandText = sql;
            if (Zeitlimit is int sekunden) befehl.CommandTimeout = sekunden;
            foreach (var (name, wert) in parameter)
            {
                var p = befehl.CreateParameter();
                p.ParameterName = name;
                p.Value = wert ?? DBNull.Value;
                befehl.Parameters.Add(p);
            }
            return befehl;
        }

        /// <summary>INSERT/UPDATE/DELETE. Ergebnis: wie viele Zeilen betroffen waren.</summary>
        public int Ausfuehren(string sql, params (string, object?)[] parameter)
        {
            using var befehl = Befehl(sql, parameter);
            return befehl.ExecuteNonQuery();
        }

        /// <summary>Ein einzelner Wert (erste Spalte der ersten Zeile), NULL wird null.</summary>
        public object? Wert(string sql, params (string, object?)[] parameter)
        {
            using var befehl = Befehl(sql, parameter);
            var wert = befehl.ExecuteScalar();
            return wert is DBNull ? null : wert;
        }

        /// <summary>Erste Zeile mit einer eigenen Lese-Funktion (null = keine Zeile).</summary>
        public T? Einzeln<T>(string sql, Func<DbDataReader, T> lesen, params (string, object?)[] parameter) where T : class
        {
            using var befehl = Befehl(sql, parameter);
            using var leser = befehl.ExecuteReader();
            return leser.Read() ? lesen(leser) : null;
        }

        /// <summary>Alle Zeilen als Liste von "Spaltenname -> Wert".</summary>
        public List<Dictionary<string, object?>> Zeilen(string sql, params (string, object?)[] parameter)
        {
            using var befehl = Befehl(sql, parameter);
            using var leser = befehl.ExecuteReader();
            return AlleZeilen(leser);
        }

        /// <summary>
        /// 1.423 (Tempo-Prüfung T3d): mehrere SELECTs (mit ; getrennt) in EINEM Befehl, ein Ergebnis je SELECT.
        /// Spart auf Azure je Abfrage einen Weg zum Server (~35 ms).
        /// VBA-Vergleich: ADO-Recordset mit rs.NextRecordset statt drei einzelner Recordsets.
        /// </summary>
        public List<List<Dictionary<string, object?>>> ZeilenMehrfach(string sql, params (string, object?)[] parameter)
        {
            using var befehl = Befehl(sql, parameter);
            using var leser = befehl.ExecuteReader();
            var ergebnisse = new List<List<Dictionary<string, object?>>>();
            do ergebnisse.Add(AlleZeilen(leser));
            while (leser.NextResult());
            return ergebnisse;
        }

        private static List<Dictionary<string, object?>> AlleZeilen(DbDataReader leser)
        {
            var liste = new List<Dictionary<string, object?>>();
            while (leser.Read())
            {
                var zeile = new Dictionary<string, object?>();
                for (int i = 0; i < leser.FieldCount; i++)
                    zeile[leser.GetName(i)] = leser.IsDBNull(i) ? null : leser.GetValue(i);
                liste.Add(zeile);
            }
            return liste;
        }
    }

    // =================================================================
    //  Benutzer: Wer sitzt am Rechner?
    // =================================================================

    /// <summary>
    /// Sucht den Mitarbeiter zum Windows-Benutzer (Spalte windows_user, z. B. "MUSTERE").
    /// Steht in vorgabe etwas, gilt dieser (Anzeigename oder Windows-Kennung). null = nicht gefunden.
    /// Für den Start immer SucheAngemeldeten nehmen (prüft, ob die Vorgabe erlaubt ist).
    /// </summary>
    /// <summary>
    /// Sicherheitsprüfung P1 (06.12.2026): Wer sitzt am Rechner? Wie SucheBenutzer, aber der Eintrag
    /// "Benutzer" aus planer.einstellungen.json gilt nur noch, wenn die ECHTE Windows-Kennung das Recht
    /// 'benutzer_wechseln' hat (Rolle Administrator). Vorher konnte jeder mit einer Zeile in seiner
    /// eigenen json-Datei als beliebige Person arbeiten, auch als Administrator.
    /// Sonst wird der Eintrag ignoriert und ein Hinweis kommt ins Fehlerprotokoll.
    /// VBA-Vergleich: If IstAdmin(Environ("USERNAME")) Then wer = Zelle Else wer = Environ("USERNAME").
    /// </summary>
    public (int Id, string Name)? SucheAngemeldeten(string windowsBenutzer, string? vorgabe)
    {
        var echt = SucheBenutzer(windowsBenutzer, null);
        if (string.IsNullOrWhiteSpace(vorgabe)) return echt;
        if (echt is { } e && HatRecht(e.Id, "benutzer_wechseln")) return SucheBenutzer(windowsBenutzer, vorgabe);
        Fehlerprotokoll.Schreiben(new UnauthorizedAccessException(
            $"Der Eintrag \"Benutzer\" in planer.einstellungen.json wird ignoriert: Nur Administratoren dürfen als andere Person arbeiten."));
        return echt;
    }

    public (int Id, string Name)? SucheBenutzer(string windowsBenutzer, string? vorgabe) =>
        GrunddatenWert($"benutzer|{windowsBenutzer.ToLowerInvariant()}|{vorgabe?.Trim().ToLowerInvariant()}",
                       () => SucheBenutzerLesen(windowsBenutzer, vorgabe));   // 1.444

    private (int Id, string Name)? SucheBenutzerLesen(string windowsBenutzer, string? vorgabe)
    {
        string gesucht = string.IsNullOrWhiteSpace(vorgabe) ? windowsBenutzer : vorgabe.Trim();
        const string sql = """
            SELECT id, anzeigename FROM mitarbeiter
            WHERE LOWER(windows_user) = LOWER(@wer) OR LOWER(anzeigename) = LOWER(@wer)
            ORDER BY CASE WHEN LOWER(windows_user) = LOWER(@wer) THEN 0 ELSE 1 END
            """;
        (int, string)? ergebnis = null;
        Abfrage(sql, r => ergebnis ??= (Zahl(r, "id")!.Value, Text(r, "anzeigename") ?? ""), ("@wer", gesucht));
        return ergebnis;
    }

    // =================================================================
    //  Auswahllisten für die Spalten Org, Fahrzeug, Erledigt
    // =================================================================

    /// <summary>
    /// Org-Liste zum Auswählen. mitVertraulichen = false: ohne Urlaub/Krank (org.nur_steuerer),
    /// die wählen und sehen nur Steuerer (Recht 'urlaub').
    /// </summary>
    public List<Auswahlwert> LadeOrgAuswahl(bool mitVertraulichen = false) =>
        GrunddatenGemerkt($"orgauswahl|{mitVertraulichen}", () => OrgAuswahlLesen(mitVertraulichen), l => new List<Auswahlwert>(l));   // 1.423: gemerkt bis zur nächsten Grunddaten-Änderung (wie Plangruppen)

    private List<Auswahlwert> OrgAuswahlLesen(bool mitVertraulichen)
    {
        string ohne = mitVertraulichen || !SpaltenVon("org").Contains("nur_steuerer") ? "" : "AND nur_steuerer = 0";
        string sql = $"""
            SELECT id, kuerzel, beschreibung FROM org
            WHERE aktiv = 1 AND (abteilung_id IS NULL OR abteilung_id = @abteilung) {ohne}
            ORDER BY sortierung, kuerzel
            """;
        var liste = new List<Auswahlwert>();
        // Nur das Kürzel, ohne Beschreibung: so bleibt die Liste schmal (Wunsch Wunsch)
        Abfrage(sql, r => liste.Add(new Auswahlwert(Zahl(r, "id")!.Value, Text(r, "kuerzel") ?? "")),
                ("@abteilung", _einstellungen.AbteilungId));
        return liste;
    }

    /// <summary>
    /// 1.290: Id der Org mit Haken "AV" (für diese Abteilung oder für alle), sonst null.
    /// VBA-Vergleich: wie ein DLookup("id", "org", "ist_av = 1").
    /// </summary>
    public int? AvOrgId() => GrunddatenWert("avorg", AvOrgIdLesen);   // 1.444

    private int? AvOrgIdLesen()
    {
        int? id = null;
        Abfrage("""
            SELECT id FROM org
            WHERE aktiv = 1 AND ist_av = 1 AND (abteilung_id IS NULL OR abteilung_id = @abteilung)
            ORDER BY sortierung, id
            """, r => id ??= Zahl(r, "id"), ("@abteilung", _einstellungen.AbteilungId));
        return id;
    }

    /// <summary>
    /// 1.261: Kürzel aller aktiven Orgs mit Haken "Team" (z. B. "Team"). Wer am Tag so eine Org hat,
    /// gehört zu ihrem Team (Gruppenmodus, Me-Modus, Horizontal, Tooltip über Org).
    /// </summary>
    public List<string> LadeTeamOrgs() =>
        GrunddatenGemerkt("teamorgs", TeamOrgsLesen, l => new List<string>(l));   // 1.423: gemerkt bis zur nächsten Grunddaten-Änderung (wie Plangruppen)

    private List<string> TeamOrgsLesen()
    {
        var liste = new List<string>();
        if (!SpaltenVon("org").Contains("ist_team")) return liste;
        Abfrage("""
            SELECT kuerzel FROM org
            WHERE aktiv = 1 AND ist_team = 1 AND (abteilung_id IS NULL OR abteilung_id = @abteilung)
            ORDER BY sortierung, kuerzel
            """, r => { if (Text(r, "kuerzel") is { Length: > 0 } k) liste.Add(k.Trim()); },
            ("@abteilung", _einstellungen.AbteilungId));
        return liste;
    }

    /// <summary>
    /// Org-Kürzel mit Hintergrundfarbe (für „Eigene Einstellungen“, 1.83). Ohne vertrauliche
    /// (Urlaub/Krank), wenn mitVertraulichen = false.
    /// </summary>
    public List<(string Kuerzel, string? Farbe)> LadeOrgFarben(bool mitVertraulichen) =>
        GrunddatenGemerkt($"orgfarben|{mitVertraulichen}", () => OrgFarbenLesen(mitVertraulichen), l => new List<(string, string?)>(l));   // 1.251

    private List<(string Kuerzel, string? Farbe)> OrgFarbenLesen(bool mitVertraulichen)
    {
        string ohne = mitVertraulichen || !SpaltenVon("org").Contains("nur_steuerer") ? "" : "AND nur_steuerer = 0";
        var liste = new List<(string, string?)>();
        Abfrage($"""
            SELECT kuerzel, farbe_hintergrund FROM org
            WHERE aktiv = 1 AND (abteilung_id IS NULL OR abteilung_id = @abteilung) {ohne}
            ORDER BY sortierung, kuerzel
            """, r => liste.Add((Text(r, "kuerzel") ?? "", Text(r, "farbe_hintergrund"))),
            ("@abteilung", _einstellungen.AbteilungId));
        return liste;
    }

    public List<Auswahlwert> LadeFahrzeugAuswahl() =>
        // "heute" im Schlüssel: ein Ausfall ohne Datum gilt ab heute (siehe LadeAusfaelle)
        GrunddatenGemerkt($"fahrzeugauswahl|{DateTime.Today:yyyy-MM-dd}", FahrzeugAuswahlLesen, l => new List<Auswahlwert>(l));   // 1.423: gemerkt bis zur nächsten Grunddaten-Änderung (wie Plangruppen)

    private List<Auswahlwert> FahrzeugAuswahlLesen()
    {
        const string sql = """
            SELECT f.id, f.bezeichnung, f.standort_id, fg.farbe_hintergrund,
                   f.kennzeichen, st.name AS standort, fg.name AS gruppe, fg.kuerzel AS gruppe_kurz,
                   f.fuehrerschein_erforderlich AS fs, q.name AS faehigkeit, m.anzeigename AS fahrer,
                   f.zul_gesamtgewicht_kg AS gewicht, f.allrad, f.arbeitshoehe_m AS hoehe,
                   f.kran_reichweite_m AS kran, f.verfuegbar, f.bemerkung, st.abteilung_id
            FROM fahrzeug f
            LEFT JOIN fahrzeuggruppe fg ON fg.id = f.fahrzeuggruppe_id
            LEFT JOIN standort st       ON st.id = f.standort_id
            LEFT JOIN qualifikation q   ON q.id  = f.benoetigte_qualifikation_id
            LEFT JOIN mitarbeiter m     ON m.id  = f.primaerer_fahrer_id
            WHERE f.aktiv = 1
            ORDER BY fg.sortierung, f.sortierung, f.bezeichnung
            """;
        // Merkmale (z. B. "Seilwinde: 5 t") je Fahrzeug, für den Hinweis in der Liste
        var merkmale = new Dictionary<int, List<string>>();
        try
        {
            Abfrage("SELECT fahrzeug_id, name, wert FROM fahrzeug_merkmal ORDER BY name", r =>
            {
                int id = Zahl(r, "fahrzeug_id")!.Value;
                string wert = Text(r, "wert") ?? "";
                if (!merkmale.TryGetValue(id, out var l)) merkmale[id] = l = new List<string>();
                l.Add(string.IsNullOrWhiteSpace(wert) ? Text(r, "name") ?? "" : $"{Text(r, "name")}: {wert}");
            });
        }
        catch (Exception stillerFehler) { Fehlerprotokoll.Schreiben(stillerFehler); /* ältere Datenbank ohne Merkmale */ }

        // Zeitraum "nicht verfügbar" je Fahrzeug (1.76): der Planer färbt es an diesen Tagen dunkelrot
        var ausfaelle = new Dictionary<int, Ausfall>();
        try { foreach (var a in LadeAusfaelle("fahrzeug")) ausfaelle[a.Id] = a; }
        catch (Exception stillerFehler) { Fehlerprotokoll.Schreiben(stillerFehler); /* ältere Datenbank */ }

        var liste = new List<Auswahlwert>();
        // Nur die Bezeichnung wie in Excel. Den Standort braucht das Fenster zum Sortieren:
        // Fahrzeuge vom Standort der Person kommen zuerst.
        Abfrage(sql, r =>
        {
            int id = Zahl(r, "id")!.Value;
            // Daten für den Hinweis (Maus länger über dem Fahrzeug in der Liste). Leere Felder fehlen.
            // VBA-Vergleich: wie ein Kommentar an der Zelle, aus mehreren Spalten zusammengesetzt.
            var zeilen = new List<string>();
            void Dazu(string titel, string? wert) { if (!string.IsNullOrWhiteSpace(wert)) zeilen.Add($"{titel}: {wert}"); }
            Dazu("Kennzeichen", Text(r, "kennzeichen"));
            Dazu("Standort", Text(r, "standort"));
            Dazu("Gruppe", Text(r, "gruppe") ?? Text(r, "gruppe_kurz"));
            Dazu("Führerschein", Text(r, "fs"));
            Dazu("Fähigkeit nötig", Text(r, "faehigkeit"));
            Dazu("Primärer Fahrer", Text(r, "fahrer"));
            if (Zahl(r, "gewicht") is int kg) Dazu("Zul. Gesamtgewicht", $"{kg:N0} kg");
            if (Zahl(r, "allrad") == 1) zeilen.Add("Allrad");
            Dazu("Arbeitshöhe", Text(r, "hoehe") is string h ? h + " m" : null);
            Dazu("Kran-Reichweite", Text(r, "kran") is string k ? k + " m" : null);
            if (merkmale.TryGetValue(id, out var ml)) zeilen.AddRange(ml);
            Dazu("Bemerkung", Text(r, "bemerkung"));
            ausfaelle.TryGetValue(id, out var ausfall);
            if (Zahl(r, "verfuegbar") == 0)
                zeilen.Add("Nicht verfügbar: " + (ausfall?.Text ?? "z. B. Werkstatt"));

            liste.Add(new Auswahlwert(id, Text(r, "bezeichnung") ?? "",
                                      StandortId: Zahl(r, "standort_id"),
                                      Farbe: Text(r, "farbe_hintergrund"))
                      {
                          Info = zeilen.Count > 0 ? string.Join("\n", zeilen) : null, Ausfall = ausfall,
                          // 1.285: Fahrzeug einer anderen Abteilung (über seinen Standort; ohne Standort = gemeinsam)
                          AbteilungId = Zahl(r, "abteilung_id"),
                          Fremd = Zahl(r, "abteilung_id") is int ab && ab != _einstellungen.AbteilungId,
                      });
        });
        // Eigene Fahrzeuge zuerst (gleiche Bezeichnung in zwei Abteilungen: die eigene gewinnt beim Eintippen)
        return liste.OrderBy(f => f.Fremd).ToList();
    }

    public List<Auswahlwert> LadeErledigtAuswahl() =>
        GrunddatenGemerkt("erledigtauswahl", ErledigtAuswahlLesen, l => new List<Auswahlwert>(l));   // 1.423: gemerkt bis zur nächsten Grunddaten-Änderung (wie Plangruppen)

    private List<Auswahlwert> ErledigtAuswahlLesen()
    {
        const string sql = "SELECT id, symbol, beschreibung, ist_neu_planen FROM erledigt_status WHERE aktiv = 1 ORDER BY sortierung";
        var liste = new List<Auswahlwert>();
        bool mitGrund = HatNeuPlanenGrund;
        Abfrage(sql, r =>
            {
                string symbol = Text(r, "symbol") ?? "";
                string? text = Text(r, "beschreibung");
                // 1.128 (Wunsch): "neu planen" zweimal zur Wahl, mit Grund. Im Plan steht danach nur "neu planen",
                // der Grund steht in einsatz.neu_planen_grund und bleibt, auch wenn später "Termin✓" gewählt wird.
                if (mitGrund && JaNein(r, "ist_neu_planen"))
                {
                    foreach (var g in NeuPlanenGruende)
                        liste.Add(new Auswahlwert(Zahl(r, "id")!.Value, $"{symbol} ({g})"));
                    return;
                }
                // Beschreibung nur, wenn sie etwas erklärt ("✓" -> "erledigt"), nicht doppelt ("neu planen")
                liste.Add(new Auswahlwert(Zahl(r, "id")!.Value, symbol,
                                          string.Equals(text, symbol, StringComparison.OrdinalIgnoreCase) ? null : text));
            });
        return liste;
    }

    // =================================================================
    //  Ändern, Anlegen, Löschen
    // =================================================================

    /// <summary>Prüft den Spaltennamen gegen die erlaubte Liste (schützt vor Tippfehlern im Code).</summary>
    private static string PruefeSpalte(string spalte) =>
        Spalten.Values.Contains(spalte) || spalte is "eingetragen_am" or "ort_link" or "auftrag_link" or "neu_planen_grund" or "outlook_id" or "automatisch"
            ? spalte
            : throw new ArgumentException($"Spalte '{spalte}' darf nicht geändert werden.");

    /// <summary>Liest den aktuellen Wert einer Spalte (für "Rückgängig").</summary>
    public object? LeseFeld(int einsatzId, string spalte)
    {
        object? wert = null;
        Abfrage($"SELECT {PruefeSpalte(spalte)} AS wert FROM einsatz WHERE id = @id",
                r => wert = r.IsDBNull(0) ? null : r.GetValue(0), ("@id", einsatzId));
        return wert;
    }

    /// <summary>
    /// Das eigentliche INSERT, innerhalb einer schon laufenden Transaktion.
    /// Handlung.Neu benutzt es für einen Eintrag, SerieAnlegen für viele auf einmal.
    /// serienId: gefüllt = der Eintrag gehört zu dieser Serie.
    /// </summary>
    private int EinsatzEinfuegen(Schreiber s, DateOnly datum, int? mitarbeiterId, int? standortId, int? benutzerId,
                                 int? serienId, (string Spalte, object? Wert)[] werte)
    {
        var spalten = werte.Select(w => PruefeSpalte(w.Spalte)).ToList();
        LaengenPruefen(werte);
        string zusatzSpalten = string.Concat(spalten.Select(s => ", " + s));
        string zusatzWerte = string.Concat(werte.Select((_, i) => $", @w{i}"));
        // Neue ID abfragen: SQLite und SQL Server sagen es verschieden
        string neueId = IstSqlite ? "SELECT last_insert_rowid();" : "SELECT CAST(SCOPE_IDENTITY() AS INT);";
        // 1.185: neuer Eintrag bekommt gleich die neue Versionsnummer
        // 1.427 (Aufräumen C3): ohne Weiche, beim Schreiben gibt es die Spalte immer (Schema-Prüfung beim Start)
        const bool mitVersion = true;
        const string versionSpalte = ", version", versionWert = ", @neueversion_i";

        string sql = $"""
            INSERT INTO einsatz (abteilung_id, datum, mitarbeiter_id, standort_id, reihenfolge,
                                 erstellt_am, geaendert_am, geaendert_von_id, serientermin_id{versionSpalte}{zusatzSpalten})
            VALUES (@abteilung, @datum, @mitarbeiter, @standort,
                    (SELECT COALESCE(MAX(reihenfolge), 0) + 1 FROM einsatz
                     WHERE datum = @datum
                       AND ((@mitarbeiter IS NOT NULL AND mitarbeiter_id = @mitarbeiter)
                         OR (@standort IS NOT NULL AND standort_id = @standort))),
                    @jetzt, @jetzt, @ich, @serie{versionWert}{zusatzWerte});
            {neueId}
            """;
        var parameter = werte.Select((w, i) => ($"@w{i}", Leer(w.Wert)))
                             .Append(("@abteilung", (object?)_einstellungen.AbteilungId))
                             .Append(("@datum", Datumshilfe.FuerDatenbank(datum)))
                             .Append(("@mitarbeiter", mitarbeiterId))
                             .Append(("@standort", standortId))
                             .Append(("@jetzt", Jetzt()))
                             .Append(("@ich", benutzerId))
                             .Append(("@serie", serienId))
                             .Append(("@neueversion_i", mitVersion ? s.Stand : 0L))
                             .ToArray();

        return Convert.ToInt32(s.Wert(sql, parameter));
    }

    /// <summary>Holt den kompletten Eintrag mit Hervorhebungen und Geräten (vor dem Löschen).</summary>
    public EinsatzSicherung? Sichern(int einsatzId)
    {
        if (_einstellungen.NurLesen) return null;
        return Schreiben(s => SichernIn(s, einsatzId));
    }

    /// <summary>Wie Sichern, aber innerhalb einer schon laufenden Transaktion.</summary>
    private static EinsatzSicherung? SichernIn(Schreiber s, int einsatzId)
    {
        // 1.423 (T3d): die drei Abfragen in einem Befehl (vorher drei Wege zur Datenbank)
        var teile = s.ZeilenMehrfach(SichernSql, ("@id", einsatzId));
        if (teile.Count < 3 || teile[0].Count == 0) return null;
        return new EinsatzSicherung(teile[0][0], teile[1], teile[2]);
    }

    /// <summary>Die drei Abfragen für eine Sicherung (Eintrag, Hervorhebungen, Geräte) zu @id.</summary>
    private const string SichernSql = """
        SELECT * FROM einsatz WHERE id = @id;
        SELECT * FROM einsatz_format WHERE einsatz_id = @id;
        SELECT * FROM einsatz_ausruestung WHERE einsatz_id = @id
        """;

    /// <summary>1.476: wie SichernIn, holt aber vorher im selben Befehl die Schreibsperre, falls noch nicht da.</summary>
    private static EinsatzSicherung? SichernMitStandIn(Schreiber s, int einsatzId)
    {
        var teile = s.ZeilenMehrfachMitStand(SichernSql, ("@id", einsatzId));
        if (teile.Count < 3 || teile[0].Count == 0) return null;
        return new EinsatzSicherung(teile[0][0], teile[1], teile[2]);
    }

    /// <summary>Löscht einen Eintrag samt Hervorhebungen und Geräten.</summary>
    public void Loeschen(int einsatzId)
    {
        Schreiben(s => LoeschenIn(s, einsatzId));
    }

    /// <summary>Wie Loeschen, aber innerhalb einer schon laufenden Transaktion.</summary>
    private static int LoeschenIn(Schreiber s, int einsatzId)
    {
        s.Ausfuehren("DELETE FROM einsatz_format WHERE einsatz_id = @id", ("@id", einsatzId));
        s.Ausfuehren("DELETE FROM einsatz_ausruestung WHERE einsatz_id = @id", ("@id", einsatzId));
        // Wer auf diesen Eintrag als "Vorgänger" zeigt, verliert nur den Verweis
        s.Ausfuehren("UPDATE einsatz SET vorgaenger_id = NULL WHERE vorgaenger_id = @id", ("@id", einsatzId));
        return s.Ausfuehren("DELETE FROM einsatz WHERE id = @id", ("@id", einsatzId));
    }

    /// <summary>Legt einen gelöschten Eintrag genau so wieder an (für "Rückgängig").</summary>
    public void Wiederherstellen(EinsatzSicherung sicherung) => Wiederherstellen(new[] { sicherung });

    /// <summary>Mehrere gelöschte Einträge auf einmal zurückholen (z. B. eine entfernte Serie).</summary>
    public void Wiederherstellen(IEnumerable<EinsatzSicherung> sicherungen)
    {
        Schreiben(s =>
        {
            WiederherstellenViele(s, sicherungen.ToList());   // 1.470: alle zusammen (z. B. eine entfernte Serie)
            return 0;
        });
    }

    /// <summary>Einen gesicherten Eintrag wieder anlegen, in einer schon laufenden Transaktion.</summary>
    private void WiederherstellenIn(Schreiber s, EinsatzSicherung sicherung)
    {
        // SQL Server vergibt IDs selbst; mit IDENTITY_INSERT darf man die alte ID wieder setzen
        if (!IstSqlite) s.Ausfuehren("SET IDENTITY_INSERT einsatz ON");
        var zeile = new Dictionary<string, object?>(sicherung.Einsatz);
        // 1.185: zurückgeholt = geändert, also neue Versionsnummer (nie wieder die alte)
        zeile["version"] = s.Stand;
        Einfuegen(s, "einsatz", zeile);
        if (!IstSqlite) s.Ausfuehren("SET IDENTITY_INSERT einsatz OFF");
        foreach (var f in sicherung.Formate) Einfuegen(s, "einsatz_format", f);
        foreach (var a in sicherung.Ausruestung) Einfuegen(s, "einsatz_ausruestung", a);

        static void Einfuegen(Schreiber s, string tabelle, Dictionary<string, object?> zeile)
        {
            var namen = zeile.Keys.ToList();
            string sql = $"INSERT INTO {tabelle} ({string.Join(", ", namen)}) " +
                         $"VALUES ({string.Join(", ", namen.Select((_, i) => "@p" + i))})";
            s.Ausfuehren(sql, namen.Select((n, i) => ("@p" + i, zeile[n])).ToArray());
        }
    }

    /// <summary>
    /// Bereitschaft an einem Tag gezielt setzen oder entfernen (für die Automatik
    /// Wochenende/Feiertag). Ergebnis: true = es hat sich etwas geändert.
    /// </summary>
    public bool SetzeBereitschaft(DateOnly datum, int mitarbeiterId, bool an, int? benutzerId)
    {
        var tag = Datumshilfe.FuerDatenbank(datum);
        return Schreiben(s =>
        {
            bool hat = Convert.ToInt32(s.Wert("SELECT COUNT(*) FROM bereitschaft WHERE datum = @d AND mitarbeiter_id = @m",
                                              ("@d", tag), ("@m", mitarbeiterId))) > 0;
            if (hat == an) return false;
            if (an)
                s.Ausfuehren("""
                    INSERT INTO bereitschaft (datum, mitarbeiter_id, automatisch, eingetragen_von_id, eingetragen_am)
                    VALUES (@d, @m, 0, @ich, @jetzt)
                    """, ("@d", tag), ("@m", mitarbeiterId), ("@ich", benutzerId), ("@jetzt", Jetzt()));
            else
                s.Ausfuehren("DELETE FROM bereitschaft WHERE datum = @d AND mitarbeiter_id = @m", ("@d", tag), ("@m", mitarbeiterId));
            return true;
        });
    }

    /// <summary>Hat die Person an diesem Tag Bereitschaft?</summary>
    /// <summary>
    /// Hat der Mitarbeiter die Fähigkeit (Qualifikation) mit diesem Namen?
    /// null = diese Fähigkeit gibt es in den Grunddaten gar nicht (dann wird nicht gewarnt).
    /// VBA-Vergleich: wie ein WorksheetFunction.CountIfs über die Fähigkeiten-Tabelle.
    /// </summary>
    public bool? HatFaehigkeit(int mitarbeiterId, string faehigkeit)
    {
        int? gibtEs = null, hat = null;
        Abfrage("""
            SELECT (SELECT COUNT(*) FROM qualifikation WHERE LOWER(name) = LOWER(@q)) AS gibt_es,
                   (SELECT COUNT(*) FROM mitarbeiter_qualifikation mq
                      JOIN qualifikation q ON q.id = mq.qualifikation_id
                     WHERE mq.mitarbeiter_id = @m AND LOWER(q.name) = LOWER(@q)) AS hat
            """, r => { gibtEs = Convert.ToInt32(r.GetValue(0)); hat = Convert.ToInt32(r.GetValue(1)); },
            ("@q", faehigkeit), ("@m", mitarbeiterId));
        if (gibtEs is not > 0) return null;
        return hat > 0;
    }

    public bool HatBereitschaft(DateOnly datum, int mitarbeiterId)
    {
        bool hat = false;
        Abfrage("SELECT COUNT(*) AS n FROM bereitschaft WHERE datum = @d AND mitarbeiter_id = @m",
                r => hat = Convert.ToInt32(r.GetValue(0)) > 0,
                ("@d", Datumshilfe.FuerDatenbank(datum)), ("@m", mitarbeiterId));
        return hat;
    }

    // =================================================================
    //  Hervorhebungen von Hand (Tabelle einsatz_format): fett, kursiv, Farbe
    // =================================================================

    /// <summary>
    /// Name der Spalte im Planer -> Wert in einsatz_format.feld.
    /// (So stehen die Hervorhebungen schon aus dem Excel-Import in der Datenbank.)
    /// </summary>
    public static readonly IReadOnlyDictionary<string, string> FormatFelder = new Dictionary<string, string>
    {
        ["Org"] = "org", ["Gruppe"] = "gruppe", ["Fahrzeug"] = "fahrzeug", ["Taetigkeit"] = "taetigkeit",
        ["Ort"] = "ort", ["Hinweis"] = "hinweis", ["Zeit"] = "zeit", ["Auftrag"] = "auftrag",
        ["Produkt"] = "produkt", ["EingetragenVon"] = "eingetragen", ["Gruende"] = "gruende",
    };

    /// <summary>Die Hervorhebung eines Felds, oder null, wenn es keine hat.</summary>
    public Hervorhebung? LeseFormat(int einsatzId, string feld)
    {
        Hervorhebung? h = null;
        Abfrage("SELECT * FROM einsatz_format WHERE einsatz_id = @id AND feld = @feld",
                r => h = HervorhebungLesen(r), ("@id", einsatzId), ("@feld", feld));
        return h;
    }

    /// <summary>Wie LeseFormat, in einer schon laufenden Transaktion.</summary>
    private Hervorhebung? LeseFormatIn(Schreiber s, int einsatzId, string feld) =>
        s.Einzeln("SELECT * FROM einsatz_format WHERE einsatz_id = @id AND feld = @feld", HervorhebungLesen,
                  ("@id", einsatzId), ("@feld", feld));

    /// <summary>
    /// Eine Zeile aus einsatz_format als Hervorhebung. Die Spalten von Version 5
    /// (unterstrichen, schriftgroesse, text_html) dürfen fehlen (ältere Datenbank, nur lesen).
    /// </summary>
    private static Hervorhebung HervorhebungLesen(System.Data.Common.DbDataReader r)
    {
        bool Hat(string spalte) => Enumerable.Range(0, r.FieldCount).Any(i => r.GetName(i) == spalte);
        return new Hervorhebung(
            JaNein(r, "fett"), JaNein(r, "kursiv"), Text(r, "farbe_schrift"), Text(r, "farbe_hintergrund"),
            Unterstrichen: Hat("unterstrichen") && JaNein(r, "unterstrichen"),
            Groesse: Hat("schriftgroesse") ? Zahl(r, "schriftgroesse") : null,
            Html: Hat("text_html") ? Text(r, "text_html") : null);
    }

    /// <summary>
    /// Einstellungen, die nach der ersten Lieferung dazugekommen sind. Dieselben Zeilen
    /// stehen in 02_grunddaten.sql; hier werden sie in ältere Datenbanken nachgetragen.
    /// </summary>
    public static readonly (string Schluessel, string Wert, string Beschreibung)[] NeueEinstellungen =
    {
        // 1.267 (Etappe 7): nur noch neutrale Vorgaben. Firmenbezogene Werte (Pfade, Abteilung,
        // Gerätekalender ...) stehen in den vorhandenen Datenbanken schon drin und bleiben dort.
        // Was ein Plugin braucht, trägt das Plugin selbst ein (EinstellungenVorgeben).
        ("farbe_fremdes_fahrzeug", "#D9D2E9",
         "Hintergrund von Fahrzeugen und Geräten einer anderen Abteilung in den Auswahllisten (nur bei mehreren Abteilungen)."),
        ("abteilung_bezeichnung", "",
         "Abteilung oben in der Leiste. Wird das Fenster schmal, steht nur der letzte Teil nach dem letzten - da. Leer = nichts."),
        ("logo_datei", "logo.png",
         "Eigenes Logo oben in der Leiste (PNG, wird etwa 24 Pixel hoch gezeigt). Ohne Laufwerk = im Ordner für Bilder. Fehlt die Datei: das eingebaute Logo. Leer = gar kein Logo."),
        ("bilder_ordner", "Bilder",
         "Ordner für Bilder von Fahrzeugen, Anhängern und Geräten (Grunddaten). Ohne Laufwerk = neben der Datenbank."),
        ("auftragsordner_bereiche", "",
         "Ordner, in denen nach einer Auftragsnummer (ab 5 Ziffern) gesucht wird, mit ; getrennt. {USERPROFILE} = eigener Benutzerordner."),
        ("auftragsordner_tiefe", "2", "Wie viele Ordnerebenen unter den Bereichen durchsucht werden."),
        ("rueckmeldung_ab", "",
         "Ab diesem Tag (TT.MM.JJJJ) ist bei Einträgen mit Auftragsnummer eine Rückmeldung in der Spalte Erledigt Pflicht. Fehlt sie ab dem nächsten Arbeitstag, wird die Zelle hellrot, beim Verantwortlichen blinkt sie. Leer = aus."),
        ("auftragsordner_min_ziffern", "5", "Ab so vielen Ziffern wird eine Nummer als Auftragsnummer gesucht."),
        ("auftragspool_bereiche", "",
         "Auftragspool: Ordner mit den Auftragsordnern, mit ; getrennt. {USERPROFILE} = eigener Benutzerordner."),
        ("auftragspool_download", @"{USERPROFILE}\Downloads",
         "Auftragspool: Download-Ordner (dort suchen Plugins z. B. nach neuen Aufträgen)."),
        ("urlaub_stufen", "20;30;45;70",
         "Urlaub: bis 20 % grün, bis 30 % hellgrün, bis 45 % gelb, bis 70 % orange, darüber dunkelrot."),
        ("urlaub_mindestens_da", "2",
         "Urlaub: bleiben weniger Leute am Standort da, wird der Tag dunkelrot (Steuerer: mindestens 1)."),
        ("rollen_wie_steuerer", "",
         "Diese Rollen bekommen beim Programmstart alle Rechte der Rolle Steuerer (mit ; getrennt, leer = keine)."),
        ("live_mitlesen", "ja",
         "Mehrnutzer: Text, den andere gerade tippen, live grau in ihrer Zelle zeigen (ja/nein). Bei Leistungsproblemen auf nein stellen."),
        ("gleichzeitig_fragen", "ja",
         "Mehrnutzer: Hat ein Kollege gleichzeitig in dieselbe leere Zeile eingetragen, vor dem Anlegen eines zweiten Eintrags fragen (ja/nein)."),
        ("outlook_kalender_tage", "21",
         "Outlook-Kalender der Mitarbeiter (jeder schaltet es selbst ein: Rechtsklick › Meine Termine in meinen Outlook-Kalender): so viele Tage ab heute werden eingetragen."),
        ("geraetekalender_tage_zurueck", "14",
         "Gerätekalender: so viele Tage vor heute werden noch abgeglichen (ältere bleiben, wie sie sind)."),
        ("geraetekalender", "",
         "Freigegebene Outlook-Kalender von Geräten: Kalender=Fahrzeug, mehrere mit ; getrennt. Kalender = Name links in Outlook und/oder Adresse des Postfachs, mit | getrennt. Termine kommen (ab heute minus geraetekalender_tage_zurueck) in die Infozeile des Standorts des Fahrzeugs (mit Fahrzeug), wenn das Gerät an dem Tag bei niemandem eingeplant ist. Leer = aus."),
        // team_qualifikation / team_name / haken_mitnehmen: neue Datenbanken bekommen sie aus
        // sqlite_leer.sql; ältere ohne die Schlüssel haben kein Team und keinen mitgenommenen
        // Haken (ein Plugin kann sie vorbelegen, deshalb hier NICHT leer eintragen).
    };

    /// <summary>1.267: Eine Org zum Team machen (Haken "Team"), z. B. für ein Plugin, das eine alte Datenbank nachrüstet.</summary>
    public void OrgAlsTeam(string kuerzel)
    {
        if (_einstellungen.NurLesen || !SpaltenVon("org").Contains("ist_team")) return;
        Schreiben(s => s.Ausfuehren("UPDATE org SET ist_team = 1 WHERE kuerzel = @k", ("@k", kuerzel)));
    }

    /// <summary>
    /// 1.720: Eine Org als Kopie einer anderen anlegen (alle Haken und Farben gleich, nur anderes Kürzel),
    /// z. B. „Team2“ für einen zweiten Trupp. Gibt es das Kürzel schon oder fehlt die Vorlage: nichts.
    /// Rückgabe: true = neu angelegt. VBA-Vergleich: eine Zeile kopieren und nur die erste Zelle ändern.
    /// </summary>
    public bool OrgVarianteAnlegen(string vorlage, string neu)
    {
        if (_einstellungen.NurLesen) return false;
        var spalten = SpaltenVon("org").Where(s => !s.Equals("id", StringComparison.OrdinalIgnoreCase)
                                                && !s.Equals("kuerzel", StringComparison.OrdinalIgnoreCase)).ToList();
        string liste = string.Join(", ", spalten);
        int n = 0;
        Schreiben(s => n = s.Ausfuehren($"""
            INSERT INTO org (kuerzel, {liste})
            SELECT @neu, {liste} FROM org
            WHERE id = (SELECT MIN(id) FROM org WHERE kuerzel = @vorlage)
              AND NOT EXISTS (SELECT 1 FROM org WHERE kuerzel = @neu)
            """, ("@neu", neu), ("@vorlage", vorlage)));
        return n > 0;
    }

    /// <summary>
    /// 1.267: Einstellungen eintragen, die es noch nicht gibt (für Plugins: ein Plugin bringt
    /// seine Einstellungen mit). Vorhandene Werte bleiben, wie sie sind.
    /// VBA-Vergleich: If Not Existiert(schluessel) Then Zeile anhängen
    /// </summary>
    public int EinstellungenVorgeben(IEnumerable<(string Schluessel, string Wert, string Beschreibung)> werte)
    {
        if (_einstellungen.NurLesen) return 0;
        var liste = werte.ToList();
        var da = LadeEinstellungswerte();
        var fehlen = liste.Where(w => !da.ContainsKey(w.Schluessel)).ToList();
        if (fehlen.Count == 0) return 0;
        Schreiben(s =>
        {
            foreach (var (schluessel, wert, beschreibung) in fehlen)
                s.Ausfuehren("""
                    INSERT INTO einstellung (schluessel, wert, beschreibung)
                    SELECT @schluessel, @wert, @beschreibung
                    WHERE NOT EXISTS (SELECT 1 FROM einstellung WHERE schluessel = @schluessel)
                    """, ("@schluessel", schluessel), ("@wert", wert), ("@beschreibung", beschreibung));
            return 0;
        });
        EinstellungswerteVergessen();   // 1.757
        return fehlen.Count;
    }

    /// <summary>
    /// Ältere Datenbank (z. B. deine Arbeitskopie von vorher)? Dann die neuen Spalten
    /// von Version 5 nachrüsten. Daten gehen dabei nicht verloren.
    /// VBA-Vergleich: beim Öffnen prüfen, ob es eine Spalte schon gibt, sonst einfügen.
    /// </summary>
    // ---- 1.128: Grund bei "neu planen" ----------------------------------------
    /// <summary>Die beiden Gründe für "neu planen" (Text in einsatz.neu_planen_grund).</summary>
    public static readonly string[] NeuPlanenGruende = { NeuPlanenAusgefallen, NeuPlanenNichtFertig };
    public const string NeuPlanenAusgefallen = "ausgefallen";
    public const string NeuPlanenNichtFertig = "nicht fertig";

    /// <summary>Gibt es einsatz.neu_planen_grund schon? (ältere Datenbank nur lesen: nein)</summary>
    public bool HatNeuPlanenGrund
    {
        get
        {
            try { return SpaltenVon("einsatz").Contains("neu_planen_grund"); }
            catch (Exception stillerFehler) { Fehlerprotokoll.Schreiben(stillerFehler); return false; }
        }
    }

    /// <summary>Grund aus dem gewählten Listentext ("neu planen (ausgefallen)" → "ausgefallen"), sonst null.</summary>
    public static string? NeuPlanenGrundAus(string? listentext)
    {
        if (listentext == null) return null;
        foreach (var g in NeuPlanenGruende)
            if (listentext.EndsWith($"({g})", StringComparison.OrdinalIgnoreCase)) return g;
        return null;
    }

    /// <summary>
    /// 1.291: Datenbanken, die in diesem Programmlauf schon geprüft sind. Jedes weitere Planer-Fenster
    /// hat sonst alles noch einmal geprüft (viele kleine Abfragen und ein Schreibvorgang), auf dem
    /// Netzlaufwerk mehrere Sekunden. VBA-Vergleich: eine Static-Variable "schonGeprueft".
    /// </summary>
    private static readonly HashSet<string> SchemaGeprueft = new(StringComparer.OrdinalIgnoreCase);

    /// <param name="nurEinmal">true = nur, wenn diese Datenbank in diesem Programmlauf noch nicht geprüft wurde
    /// (Planer-Fenster); false = immer (Umzug auf SQL Server, Startfenster, Tests).</param>
    public void SchemaErgaenzen(bool nurEinmal = false)
    {
        if (_einstellungen.NurLesen) return;
        string schluessel = Beschreibung;   // Datei bzw. Server und Datenbank, nie ein Kennwort
        lock (SchemaGeprueft)
            if (nurEinmal && SchemaGeprueft.Contains(schluessel)) return;
        // 04.12.2026 (Start dauerte ~9 s, davon ~2 s diese Prüfung: viele kleine Abfragen, bei Azure
        // je ~35 ms): Hat schon ein Planer GENAU dieses Programms (gleicher Bau) die Datenbank geprüft,
        // steht sein Stempel in einstellung 'schema_geprueft' und die Prüfung entfällt beim Start.
        // Nach jedem Update prüft der erste Start einmal alles und setzt den neuen Stempel.
        // VBA-Vergleich: If Range("GeprueftMitVersion") = AktuelleVersion Then Exit Sub
        string stempel = Programmversion.Nummer + " " + typeof(PlanerDatenbank).Assembly.ManifestModule.ModuleVersionId.ToString("N");
        // 1.757: In derselben Abfrage lesen, was Plugins angemeldet haben (plugin_tabellen usw.). Ist etwas Neues dabei,
        // ändert sich der Stempel, und dieser Start prüft einmal alles.
        var werte = new Dictionary<string, string?>(StringComparer.OrdinalIgnoreCase);
        try
        {
            Abfrage("SELECT schluessel, wert FROM einstellung WHERE schluessel IN " +
                    $"('schema_geprueft', '{PluginTabellenSchluessel}', '{MerkwerteSchluessel}', '{MerkwerteStillSchluessel}')",
                    r => werte[r.GetString(0)] = r.IsDBNull(1) ? null : r.GetString(1));
            stempel += AusnahmenKennung(PluginZaehlerAusnahmen(werte));
        }
        catch (Exception stillerFehler) { Fehlerprotokoll.Schreiben(stillerFehler); }
        string? da = werte.GetValueOrDefault("schema_geprueft");
        if (nurEinmal && da == stempel)
        {
            lock (SchemaGeprueft) SchemaGeprueft.Add(schluessel);
            return;
        }
        // Sicherheit P4: Mit einem eingeschränkten SQL-Benutzer (Skript SQL\planer_benutzer.sql)
        // darf dieser Planer keine Tabellen ändern. Dann nicht versuchen (es gäbe nur Fehler), sondern
        // weiterarbeiten; den Aufbau ergänzt der nächste Start mit dem Administrator-Zugang.
        if (!DarfAufbauAendern())
        {
            Fehlerprotokoll.Hinweis("Tabellen prüfen",   // 1.607: hinweise.log statt fehler.log
                "Dieser SQL-Benutzer darf den Tabellenaufbau nicht ändern. " +
                "Nach einem Update bitte zuerst einmal mit dem Administrator-Zugang starten.");
            lock (SchemaGeprueft) SchemaGeprueft.Add(schluessel);
            return;
        }
        SchemaErgaenzenAlles();
        // Stempel nur schreiben, wenn er sich ändert (eine Änderung in "einstellung" lässt alle Planer neu laden)
        if (da != stempel) try
        {
            Schreiben(s =>
            {
                if (s.Ausfuehren("UPDATE einstellung SET wert = @w WHERE schluessel = 'schema_geprueft'", ("@w", stempel)) == 0)
                    s.Ausfuehren("INSERT INTO einstellung (schluessel, wert, beschreibung) VALUES ('schema_geprueft', @w, " +
                                 "'Welcher Planer-Bau die Tabellen zuletzt geprüft hat (Start überspringt die Prüfung dann)')", ("@w", stempel));
                return true;
            }, ohneVersion: true);
        }
        catch (Exception stillerFehler) { Fehlerprotokoll.Schreiben(stillerFehler); }
        lock (SchemaGeprueft) SchemaGeprueft.Add(schluessel);
    }

    /// <summary>
    /// Sicherheit P4: Darf die Anmeldung den Tabellenaufbau ändern (neue Spalten, neue Tabellen)?
    /// SQLite: immer ja (eine Datei hat keine Benutzerrechte). SQL Server: fragt den Server selbst
    /// (HAS_PERMS_BY_NAME). Kann der Server die Frage nicht beantworten, gilt "ja" wie bisher.
    /// VBA-Vergleich: vor dem Ändern nachsehen, ob das Blatt geschützt ist (ActiveSheet.ProtectContents).
    /// </summary>
    public bool DarfAufbauAendern()
    {
        if (IstSqlite) return true;
        try
        {
            object? wert = null;
            Abfrage("SELECT HAS_PERMS_BY_NAME(DB_NAME(), 'DATABASE', 'ALTER')", r => wert = r.IsDBNull(0) ? null : r.GetValue(0));
            return wert == null || Convert.ToInt32(wert) == 1;
        }
        catch (Exception stillerFehler) { Fehlerprotokoll.Schreiben(stillerFehler); return true; }
    }

    /// <summary>Sicherheit P4: Text des Skripts SQL\planer_benutzer.sql (steckt im Programm).</summary>
    public static string KollegenZugangSkript()
    {
        using var strom = typeof(PlanerDatenbank).Assembly.GetManifestResourceStream("planer_benutzer.sql")
                          ?? throw new System.IO.FileNotFoundException("planer_benutzer.sql fehlt im Programm.");
        using var leser = new System.IO.StreamReader(strom);
        return leser.ReadToEnd();
    }

    /// <summary>
    /// Sicherheit P4: Kollegen-Zugang wp_kollegen mit diesem Kennwort anlegen (oder Kennwort ändern),
    /// über die eigene Anmeldung (muss db_owner sein). Führt SQL\planer_benutzer.sql Block für Block aus
    /// (Blöcke sind durch GO getrennt, wie in SSMS) und prüft dann, was wp_kollegen darf.
    /// Das Kennwort steht nur im Befehl an den Server, nie in einer Datei.
    /// Rückgabe: (Tabellen ändern, Plugins einspielen, Einträge ändern) – richtig ist (false, false, true).
    /// VBA-Vergleich: ein Makro, das eine SQL-Datei Abschnitt für Abschnitt an den Server schickt.
    /// </summary>
    public (bool Aufbau, bool Plugins, bool Eintraege) KollegenZugangEinrichten(string kennwort)
    {
        if (IstSqlite) throw new InvalidOperationException("Den Kollegen-Zugang gibt es nur beim SQL Server.");
        if (string.IsNullOrEmpty(kennwort)) throw new ArgumentException("Kennwort fehlt.");
        // In einem SQL-Text stehen Kennwörter zwischen ' ... '; ein ' im Kennwort wird darum verdoppelt.
        string skript = KollegenZugangSkript().Replace("HIER_KENNWORT", kennwort.Replace("'", "''"));
        using var v = new Microsoft.Data.SqlClient.SqlConnection(SqlServerText());
        v.Open();
        foreach (var block in System.Text.RegularExpressions.Regex.Split(skript, @"^\s*GO\s*$", System.Text.RegularExpressions.RegexOptions.Multiline))
        {
            if (block.Trim().Length == 0 || block.Contains("EXECUTE AS", StringComparison.OrdinalIgnoreCase)) continue;   // Kontrolle macht unten der Planer
            using var c = v.CreateCommand();
            c.CommandText = block;
            c.ExecuteNonQuery();
        }
        using var pruefen = v.CreateCommand();
        pruefen.CommandText = """
            EXECUTE AS USER = 'wp_kollegen';
            SELECT HAS_PERMS_BY_NAME(DB_NAME(), 'DATABASE', 'ALTER'),
                   HAS_PERMS_BY_NAME('dbo.erweiterung', 'OBJECT', 'INSERT'),
                   HAS_PERMS_BY_NAME('dbo.einsatz', 'OBJECT', 'UPDATE');
            REVERT;
            """;
        bool a = true, p = true, e = false;
        using (var r = pruefen.ExecuteReader())
            if (r.Read())
            {
                a = !r.IsDBNull(0) && Convert.ToInt32(r.GetValue(0)) == 1;
                p = !r.IsDBNull(1) && Convert.ToInt32(r.GetValue(1)) == 1;
                e = !r.IsDBNull(2) && Convert.ToInt32(r.GetValue(2)) == 1;
            }
        // Sicherheitshalber diese Verbindung nicht wiederverwenden (falls REVERT nicht gelaufen wäre)
        Microsoft.Data.SqlClient.SqlConnection.ClearPool(v);
        return (a, p, e);
    }

    /// <summary>
    /// Sicherheit P4: Darf die Anmeldung Plugins und Designs für alle einspielen (Tabelle erweiterung schreiben)?
    /// Mit dem eingeschränkten SQL-Benutzer nicht, auch wenn die Rolle im Planer das Recht hätte.
    /// </summary>
    public bool DarfErweiterungenSchreiben()
    {
        if (IstSqlite) return true;
        try
        {
            object? wert = null;
            Abfrage("SELECT HAS_PERMS_BY_NAME('dbo.erweiterung', 'OBJECT', 'INSERT')", r => wert = r.IsDBNull(0) ? null : r.GetValue(0));
            return wert == null || Convert.ToInt32(wert) == 1;
        }
        catch (Exception stillerFehler) { Fehlerprotokoll.Schreiben(stillerFehler); return true; }
    }

    private void SchemaErgaenzenAlles()
    {
        var vorhanden = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        // Abfrage ohne Ergebnis-Zeilen: nur um die Spaltennamen zu erfahren
        vorhanden.UnionWith(SpaltenVon("einsatz_format"));
        var neu = new List<string>();
        if (!vorhanden.Contains("unterstrichen"))
            neu.Add("ALTER TABLE einsatz_format ADD unterstrichen BIT NOT NULL DEFAULT 0");
        if (!vorhanden.Contains("schriftgroesse"))
            neu.Add("ALTER TABLE einsatz_format ADD schriftgroesse INT NULL");
        if (!vorhanden.Contains("text_html"))
            neu.Add("ALTER TABLE einsatz_format ADD text_html NVARCHAR(4000) NULL");
        // 1.533: plangruppe.infozeile (Haken „Infozeile“ je Gruppe im Plan, ab Werk ja)
        if (TabelleDa("plangruppe") && !SpaltenVon("plangruppe").Contains("infozeile"))
            neu.Add("ALTER TABLE plangruppe ADD infozeile BIT NOT NULL DEFAULT 1");
        neu.AddRange(InfoGruppenSchemaBefehle());     // 1.534: Info-Standorte für Gruppen ohne Standort (PlanerDatenbank.InfoGruppen.cs)
        // einsatz.info_titel (eigener Name einer Infozeile)
        if (!SpaltenVon("einsatz").Contains("info_titel"))
            neu.Add("ALTER TABLE einsatz ADD info_titel NVARCHAR(100) NULL");
        // Version 6: Urlaub (Tabellen urlaubsantrag, urlaubssperre, Recht 'urlaub')
        neu.AddRange(UrlaubSchemaErgaenzen());
        // 1.671: Rückmeldung in der Spalte Erledigt (neue Stufen, Recht eigenen_status), PlanerDatenbank.Rueckmeldung.cs
        neu.AddRange(RueckmeldungSchemaBefehle());
        // 1.174: Mehrnutzer (wer steht wo), PlanerDatenbank.Sitzung.cs
        neu.AddRange(SitzungSchemaErgaenzen());
        neu.AddRange(AuftragspoolSchemaErgaenzen());   // 1.199
        neu.AddRange(ErweiterungenSchemaErgaenzen());  // 1.257: Plugins in der Datenbank (PlanerDatenbank.Erweiterungen.cs)
        neu.AddRange(AbteilungsSchemaBefehle());
        neu.AddRange(ZuordnungSchemaBefehle());        // 1.478: Gedächtnis für den laufenden Abgleich (PlanerDatenbank.UebernahmeAbgleich.cs)
        neu.AddRange(VerteilungSchemaBefehle());      // 1.525: faire Verteilung (PlanerDatenbank.Verteilung.cs)
        neu.AddRange(VerlaufSchemaBefehle());          // 1.289: Änderungsverlauf je Eintrag (PlanerDatenbank.Verlauf.cs)       // 1.285: Mehrere Abteilungen (PlanerDatenbank.Abteilungen.cs)
        // Version 7: Serien, die zusammen angelegt wurden (Serie für mehrere Personen)
        if (!SpaltenVon("serientermin").Contains("gruppe_id"))
            neu.Add("ALTER TABLE serientermin ADD gruppe_id INT NULL");
        // Version 9: Formatierung von Tätigkeit und Hinweis in der Serien-Vorlage
        if (!SpaltenVon("serientermin").Contains("taetigkeit_html"))
        {
            neu.Add("ALTER TABLE serientermin ADD taetigkeit_html NVARCHAR(4000) NULL");
            neu.Add("ALTER TABLE serientermin ADD hinweis_html NVARCHAR(4000) NULL");
        }
        // Version 8: Urlaubssperre für das Team (Qualifikation). Neue Tabelle hat die Spalte schon.
        if (HatUrlaub && !SpaltenVon("urlaubssperre").Contains("qualifikation_id"))
            neu.Add("ALTER TABLE urlaubssperre ADD qualifikation_id INT NULL REFERENCES qualifikation (id)");
        // Version 1.27: kleiner Anhänger (bis 750 kg) braucht am Fahrzeug keine E-Klasse
        if (!SpaltenVon("ausruestung").Contains("klein_ohne_e"))
            neu.Add("ALTER TABLE ausruestung ADD klein_ohne_e BIT NOT NULL DEFAULT 0");
        // Version 1.49: vertrauliche Org (Urlaub, Krank) sehen nur Steuerer
        // Version 1.117: Lagernummer des Standorts (im alten Excel neben dem Standort, z. B. "x45")
        // Version 1.128: Grund bei "neu planen" (ausgefallen / nicht fertig), bleibt bei späterem "Termin✓"
        if (!SpaltenVon("einsatz").Contains("neu_planen_grund"))
            neu.Add("ALTER TABLE einsatz ADD neu_planen_grund NVARCHAR(20) NULL");
        // Version 1.165: Termin aus einem Gerätekalender in Outlook (z. B. Hebebühne), siehe PlanerDatenbank.Geraetekalender.cs
        if (!SpaltenVon("einsatz").Contains("outlook_id"))
            neu.Add("ALTER TABLE einsatz ADD outlook_id NVARCHAR(400) NULL");
        if (!SpaltenVon("standort").Contains("lagernummer"))
            neu.Add("ALTER TABLE standort ADD lagernummer NVARCHAR(20) NULL");
        if (!SpaltenVon("org").Contains("nur_steuerer"))
            neu.Add("ALTER TABLE org ADD nur_steuerer BIT NOT NULL DEFAULT 0");
        // 1.261: Org bildet ein Team (alle mit dieser Org am Tag gehören zusammen)
        if (!SpaltenVon("org").Contains("ist_team"))
            neu.Add("ALTER TABLE org ADD ist_team BIT NOT NULL DEFAULT 0");
        // Version 1.63: E-Mail-Adresse (Mail nach Urlaubsentscheidung), Bilder bei Fahrzeugen und
        // Anhängern/Geräten, Anhängerkupplung (Knopf "nur mit Anhängerkupplung")
        if (!SpaltenVon("mitarbeiter").Contains("email"))
            neu.Add("ALTER TABLE mitarbeiter ADD email NVARCHAR(200) NULL");
        if (!SpaltenVon("ausruestung").Contains("bild"))
            neu.Add("ALTER TABLE ausruestung ADD bild NVARCHAR(260) NULL");
        if (!SpaltenVon("fahrzeug").Contains("bild"))
        {
            neu.Add("ALTER TABLE fahrzeug ADD bild NVARCHAR(260) NULL");
            neu.Add("ALTER TABLE fahrzeug ADD anhaengerkupplung BIT NOT NULL DEFAULT 0");
            // Wer die Kupplung bisher als Merkmal eingetragen hat ("Anhängerkupplung: ja"), bekommt den Haken gleich
            neu.Add("""
                UPDATE fahrzeug SET anhaengerkupplung = 1
                WHERE id IN (SELECT fahrzeug_id FROM fahrzeug_merkmal
                             WHERE name LIKE 'Anh%ngerkupplung%'
                               AND (wert IS NULL OR LOWER(wert) NOT IN ('nein', 'n', '0', '-', 'keine')))
                """);
        }
        // Version 1.76: "nicht verfügbar" von–bis
        foreach (var tabelle in new[] { "fahrzeug", "ausruestung" })
            if (!SpaltenVon(tabelle).Contains("nicht_verfuegbar_bis"))
            {
                neu.Add($"ALTER TABLE {tabelle} ADD nicht_verfuegbar_von DATE NULL");
                neu.Add($"ALTER TABLE {tabelle} ADD nicht_verfuegbar_bis DATE NULL");
            }
        // Version 1.75: gespeicherter Bildausschnitt (Zoom + Verschiebung)
        foreach (var tabelle in new[] { "fahrzeug", "ausruestung" })
            if (!SpaltenVon(tabelle).Contains("bild_ausschnitt"))
                neu.Add($"ALTER TABLE {tabelle} ADD bild_ausschnitt NVARCHAR(60) NULL");
        // Version 1.74: Grund, wer und seit wann "nicht verfügbar" (Fahrzeuge, Anhänger/Geräte)
        foreach (var tabelle in new[] { "fahrzeug", "ausruestung" })
            if (!SpaltenVon(tabelle).Contains("nicht_verfuegbar_grund"))
            {
                neu.Add($"ALTER TABLE {tabelle} ADD nicht_verfuegbar_grund NVARCHAR(200) NULL");
                neu.Add($"ALTER TABLE {tabelle} ADD nicht_verfuegbar_von_id INT NULL REFERENCES mitarbeiter (id)");
                neu.Add($"ALTER TABLE {tabelle} ADD nicht_verfuegbar_seit {(IstSqlite ? "DATETIME" : "DATETIME2(0)")} NULL");
            }
        // Version 1.185 (Prüfbericht K1, H4, H6): Versionsnummer je Eintrag und Änderungszähler je Abteilung
        // (siehe oben bei HatVersion). Vorhandene Einträge starten mit 0.
        if (!SpaltenVon("einsatz").Contains("version"))
            neu.Add("ALTER TABLE einsatz ADD version BIGINT NOT NULL DEFAULT 0");
        bool zaehlerDa;
        try { zaehlerDa = SpaltenVon("aenderung").Count > 0; } catch { zaehlerDa = false; /* Tabelle fehlt: wird angelegt */ }
        if (!zaehlerDa)
            neu.Add("""
                CREATE TABLE aenderung (
                    abteilung_id INT NOT NULL PRIMARY KEY REFERENCES abteilung (id),
                    zaehler      BIGINT NOT NULL DEFAULT 0)   -- steigt bei jeder Änderung an Einträgen um 1
                """);
        // Version 1.183 (Prüfbericht N4): Index nur über das Datum. Die Abfrage "hat sich in der Woche
        // etwas geändert?" (alle paar Sekunden, PlanerDatenbank.Sitzung.cs) filtert nur nach datum;
        // der vorhandene Index (abteilung_id, datum) hilft ihr nicht.
        neu.Add(IstSqlite
            ? "CREATE INDEX IF NOT EXISTS ix_einsatz_nur_datum ON einsatz (datum)"
            : "IF NOT EXISTS (SELECT 1 FROM sys.indexes WHERE name = 'ix_einsatz_nur_datum') CREATE INDEX ix_einsatz_nur_datum ON einsatz (datum)");
        // 1.186 (N4): Gerätekalender sucht Einträge nach outlook_id; nur die wenigen mit Wert kommen in den Index
        neu.Add(IstSqlite
            ? "CREATE INDEX IF NOT EXISTS ix_einsatz_outlook ON einsatz (outlook_id) WHERE outlook_id IS NOT NULL"
            : "IF NOT EXISTS (SELECT 1 FROM sys.indexes WHERE name = 'ix_einsatz_outlook') CREATE INDEX ix_einsatz_outlook ON einsatz (outlook_id) WHERE outlook_id IS NOT NULL");
        // 1.281: Auftragspool zählt und sucht Einträge nach Auftragsnummer. Ohne Index liest die Datenbank dafür
        // jedes Mal alle Einträge (übers Netzlaufwerk langsam). Beim ersten Mal Leerzeichen am Rand entfernen,
        // damit die Suche ohne TRIM auskommt (TRIM würde den Index wieder ausschalten).
        bool auftragIndexDa = false;
        Abfrage(IstSqlite ? "SELECT COUNT(*) FROM sqlite_master WHERE type = 'index' AND name = 'ix_einsatz_auftrag'"
                          : "SELECT COUNT(*) FROM sys.indexes WHERE name = 'ix_einsatz_auftrag'",
                r => auftragIndexDa = Convert.ToInt32(r.GetValue(0)) > 0);
        if (!auftragIndexDa)
        {
            neu.Add("UPDATE einsatz SET auftrag_nr = LTRIM(RTRIM(auftrag_nr)) WHERE auftrag_nr <> LTRIM(RTRIM(auftrag_nr))");
            neu.Add("CREATE INDEX ix_einsatz_auftrag ON einsatz (auftrag_nr, datum)");
        }
        // 1.268: Recht 'benutzer_wechseln' (Strg + X), nur für die Rolle Administrator.
        // Gleichzeitig (einmal, Wunsch 02.12.2026): Plugins und Designs für alle nur noch Administratoren,
        // die Steuerer verlieren das Recht 'erweiterungen'.
        bool wechselDa = false;
        Abfrage("SELECT COUNT(*) FROM recht WHERE code = 'benutzer_wechseln'", r => wechselDa = Convert.ToInt32(r.GetValue(0)) > 0);
        if (!wechselDa)
        {
            neu.Add("INSERT INTO recht (code, beschreibung) VALUES ('benutzer_wechseln', 'Zum Testen als andere Person angemeldet sein (Strg + X)')");
            neu.Add("INSERT INTO rolle_recht (rolle_id, recht_code) SELECT id, 'benutzer_wechseln' FROM rolle WHERE name = 'Administrator'");
            neu.Add("DELETE FROM rolle_recht WHERE recht_code = 'erweiterungen' AND rolle_id IN (SELECT id FROM rolle WHERE name <> 'Administrator')");
        }
        // 1.274: Recht 'stresstest' (Strg + X nur mit Stresstest und Messprotokoll), ab Werk für
        // Steuerer, Hilfssteuerer und Administrator (Wunsch 03.12.2026). Weitere Rollen in den Grunddaten.
        bool stressDa = false;
        Abfrage("SELECT COUNT(*) FROM recht WHERE code = 'stresstest'", r => stressDa = Convert.ToInt32(r.GetValue(0)) > 0);
        if (!stressDa)
        {
            neu.Add("INSERT INTO recht (code, beschreibung) VALUES ('stresstest', 'Stresstest und Messprotokoll (Strg + X)')");
            neu.Add("INSERT INTO rolle_recht (rolle_id, recht_code) SELECT id, 'stresstest' FROM rolle WHERE name IN ('Steuerer', 'Hilfssteuerer', 'Administrator')");
        }
        // 1.608: Recht 'outlook_eintragen' (Wunsch 18.12.2026): auch wer nicht planen darf, kann eigene
        // Outlook-Termine in die EIGENE Zeile übernehmen. Ab Werk für alle Rollen; abwählen in den Grunddaten.
        bool outlookRechtDa = false;
        Abfrage("SELECT COUNT(*) FROM recht WHERE code = 'outlook_eintragen'", r => outlookRechtDa = Convert.ToInt32(r.GetValue(0)) > 0);
        if (!outlookRechtDa)
        {
            neu.Add("INSERT INTO recht (code, beschreibung) VALUES ('outlook_eintragen', 'Eigene Outlook-Termine in die eigene Zeile eintragen')");
            neu.Add("INSERT INTO rolle_recht (rolle_id, recht_code) SELECT id, 'outlook_eintragen' FROM rolle");
        }
        // 04.12.2026: Administrator-Rechte bei JEDEM Start sicherstellen (wenige kurze Befehle).
        // Grund: Beim Übertragen einer älteren .db-Datei auf den SQL Server kamen die Tabellen "recht" und
        // "rolle_recht" aus der Datei, in der 'erweiterungen' noch fehlte. Die Tabelle erweiterung gab es
        // auf dem Server aber schon, also wurde das Recht nie nachgetragen: Administrator ohne
        // "Plugins und Designs einspielen". Jetzt: fehlt das Recht oder fehlt es der Rolle Administrator,
        // kommt es dazu. Was schon da ist, bleibt unverändert.
        // VBA-Vergleich: If Not Existiert(...) Then Zeile anhängen, bei jedem Workbook_Open.
        foreach (var (code, text) in new[]
                 {
                     ("erweiterungen", "Plugins und Designs für alle einspielen, freigeben und entfernen"),
                     ("benutzer_wechseln", "Zum Testen als andere Person angemeldet sein (Strg + X)"),
                     ("stresstest", "Stresstest und Messprotokoll (Strg + X)"),
                 })
        {
            neu.Add($"INSERT INTO recht (code, beschreibung) SELECT '{code}', '{text}' WHERE NOT EXISTS (SELECT 1 FROM recht WHERE code = '{code}')");
            neu.Add($"INSERT INTO rolle_recht (rolle_id, recht_code) SELECT r.id, '{code}' FROM rolle r WHERE r.name = 'Administrator' " +
                    $"AND NOT EXISTS (SELECT 1 FROM rolle_recht rr WHERE rr.rolle_id = r.id AND rr.recht_code = '{code}')");
        }
        // Neue Einstellungen (Tabelle einstellung) nachtragen, wenn der Schlüssel noch fehlt.
        // Ein Wert, den jemand schon geändert hat, bleibt so, wie er ist.
        // VBA-Vergleich: If Not Existiert(schluessel) Then ... Zeile anhängen
        Schreiben(s =>
        {
            foreach (var sql in neu) s.Ausfuehren(sql);
            // 1.423 (T7): erst EINMAL alle vorhandenen Schlüssel lesen, dann nur die fehlenden eintragen
            // (vorher je Einstellung ein Befehl, auch wenn alle schon da waren)
            var schonDa = new HashSet<string>(s.Zeilen("SELECT schluessel FROM einstellung")
                                               .Select(z => Convert.ToString(z["schluessel"]) ?? ""), StringComparer.OrdinalIgnoreCase);
            foreach (var (schluessel, wert, beschreibung) in NeueEinstellungen.Where(e => !schonDa.Contains(e.Item1)))
                s.Ausfuehren("""
                    INSERT INTO einstellung (schluessel, wert, beschreibung)
                    SELECT @schluessel, @wert, @beschreibung
                    WHERE NOT EXISTS (SELECT 1 FROM einstellung WHERE schluessel = @schluessel)
                    """, ("@schluessel", schluessel), ("@wert", wert), ("@beschreibung", beschreibung));

            // Rollen mit denselben Rechten wie die Steuerer (Wunsch 27.11.2026: Ausbilder planen bei
            // uns wie Steuerer, auch künftig). Fehlende Rechte werden bei jedem Start ergänzt, so bekommen
            // die Ausbilder auch jedes Recht, das die Steuerer später dazubekommen.
            // VBA-Vergleich: For Each Recht In Steuerer.Rechte: If Not Ausbilder.Hat(Recht) Then hinzufügen
            var wieSteuerer = Convert.ToString(s.Wert("SELECT wert FROM einstellung WHERE schluessel = 'rollen_wie_steuerer'")) ?? "";
            foreach (var rolle in wieSteuerer.Split(';', StringSplitOptions.RemoveEmptyEntries | StringSplitOptions.TrimEntries))
                s.Ausfuehren("""
                    INSERT INTO rolle_recht (rolle_id, recht_code)
                    SELECT a.id, rr.recht_code
                    FROM rolle a
                    CROSS JOIN rolle_recht rr
                    JOIN rolle st ON st.id = rr.rolle_id
                    WHERE a.name = @rolle AND st.name = 'Steuerer'
                      AND NOT EXISTS (SELECT 1 FROM rolle_recht x WHERE x.rolle_id = a.id AND x.recht_code = rr.recht_code)
                    """, ("@rolle", rolle));

            // Feste Grunddaten (Anhänger/Geräte) einmalig eintragen
            GrunddatenNachtragen(s);
            return 0;
        }, ohneVersion: true);   // 1.286: Umbau, keine Änderung an Einträgen
        SpaltenVergessen();
        // 1.245: Zähler für "Woche schneller laden" (PlanerDatenbank.Zwischenspeicher.cs). Erst NACH dem
        // Anlegen oben, damit auch Tabellen, die gerade neu dazugekommen sind, ihren Trigger bekommen.
        ZwischenspeicherSchemaErgaenzen();
        // Sicherheit P4: auch diese Tabelle schon beim Start mit Administrator-Zugang anlegen, sonst scheitert
        // der erste Kollege mit dem eingeschränkten SQL-Benutzer beim Einschalten des Outlook-Kalenders.
        try { OutlookKalenderTabelleSicherstellen(); }
        catch (Exception stillerFehler) { Fehlerprotokoll.Schreiben(stillerFehler); }
    }

    /// <summary>Hervorhebung eines Feldes schreiben, in einer schon laufenden Transaktion (Handlung.Format).</summary>
    private static int SchreibeFormatIn(Schreiber s, int einsatzId, string feld, Hervorhebung? h)
    {
        {
            s.Ausfuehren("DELETE FROM einsatz_format WHERE einsatz_id = @id AND feld = @feld", ("@id", einsatzId), ("@feld", feld));
            if (h != null && !h.IstLeer)
                s.Ausfuehren("""
                    INSERT INTO einsatz_format (einsatz_id, feld, fett, kursiv, farbe_schrift, farbe_hintergrund,
                                                unterstrichen, schriftgroesse, text_html)
                    VALUES (@id, @feld, @fett, @kursiv, @schrift, @hintergrund, @unter, @groesse, @html)
                    """, ("@id", einsatzId), ("@feld", feld), ("@fett", h.Fett ? 1 : 0), ("@kursiv", h.Kursiv ? 1 : 0),
                         ("@schrift", h.Schrift), ("@hintergrund", h.Hintergrund),
                         ("@unter", h.Unterstrichen ? 1 : 0), ("@groesse", h.Groesse), ("@html", h.Html));
            // Damit andere sehen, dass sich der Eintrag geändert hat
            s.Ausfuehren("UPDATE einsatz SET geaendert_am = @jetzt WHERE id = @id", ("@jetzt", Jetzt()), ("@id", einsatzId));
            return 0;
        }
    }

    /// <summary>Welche Spalten hat eine Tabelle? (einmal gefragt, dann gemerkt)</summary>
    private readonly Dictionary<string, HashSet<string>> _spaltenCache = new();
    private HashSet<string> SpaltenVon(string tabelle)
    {
        // Lock, weil Hintergrund-Arbeit (Mehrnutzer, Vorladen) gleichzeitig nachfragen kann
        string merkName = _inSitzungsdatei.Value ? "sitzungsdatei:" + tabelle : tabelle;   // 1.251
        lock (_spaltenCache)
            if (_spaltenCache.TryGetValue(merkName, out var bekannt)) return bekannt;
        // 1.423 (Tempo-Prüfung T7): statt je Tabelle eine Abfrage EINMAL alle Tabellen mit ihren
        // Spalten holen ("Katalog"). Fehlt die Tabelle darin, gibt es sie nicht: Fehler wie früher,
        // aber ohne Weg zur Datenbank. Nach 5 Minuten wird wieder richtig nachgesehen, falls ein
        // Kollege mit neuerer Version die Tabelle inzwischen angelegt hat.
        if (!_inSitzungsdatei.Value && KatalogLaden())
            lock (_spaltenCache)
            {
                if (_spaltenCache.TryGetValue(merkName, out var ausKatalog)) return ausKatalog;
                if (DateTime.Now - _katalogUm < TimeSpan.FromMinutes(5))
                    throw new InvalidOperationException($"Die Tabelle „{tabelle}“ gibt es in dieser Datenbank (noch) nicht.");
            }
        var spalten = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        var geteilt = _inSitzungsdatei.Value ? null : _geteilt.Value;   // 1.246: im Lesevorgang dessen Verbindung
        using (var eigene = geteilt == null ? VerbindungOeffnen() : null)
        using (var befehl = (geteilt ?? eigene!).CreateCommand())
        {
            // Abfrage ohne Ergebnis-Zeilen: nur um die Spaltennamen zu erfahren
            befehl.CommandText = $"SELECT * FROM {tabelle} WHERE 1 = 0";
            using var leser = befehl.ExecuteReader();
            for (int i = 0; i < leser.FieldCount; i++) spalten.Add(leser.GetName(i));
        }
        lock (_spaltenCache) return _spaltenCache[merkName] = spalten;
    }

    /// <summary>1.423: Zeitpunkt, zu dem der Katalog aller Tabellen und Spalten gelesen wurde (null = nicht gelesen).</summary>
    private DateTime? _katalogUm;
    private bool _katalogGehtNicht;

    /// <summary>
    /// 1.423: Alle Tabellen und Spalten in EINER Abfrage holen und in _spaltenCache merken.
    /// Ergebnis false = ging nicht (dann fragt SpaltenVon wie früher je Tabelle).
    /// VBA-Vergleich: einmal durch CurrentDb.TableDefs laufen statt für jede Tabelle einzeln nachzusehen.
    /// </summary>
    private bool KatalogLaden()
    {
        if (_katalogGehtNicht) return false;
        lock (_spaltenCache) if (_katalogUm is { } um && DateTime.Now - um < TimeSpan.FromMinutes(5)) return true;
        // 1.464 (leistung.log 06.12.2026): Hat ein anderes Fenster dieselbe Datenbank in den letzten 5 Minuten
        // schon nachgesehen, dessen Ergebnis nehmen (Azure braucht für die Abfrage bis zu 1 s je Fenster).
        // VBA-Vergleich: öffentliche Variable im Modul statt Static-Variable je Formular.
        string ziel = DatenbankZiel;
        lock (KatalogeGeteilt)
            if (KatalogeGeteilt.TryGetValue(ziel, out var geteilt) && DateTime.Now - geteilt.Um < TimeSpan.FromMinutes(5))
                lock (_spaltenCache)
                {
                    foreach (var (t, spalten) in geteilt.Tabellen) _spaltenCache[t] = spalten;
                    _katalogUm = geteilt.Um;
                    return true;
                }
        var katalog = new Dictionary<string, HashSet<string>>(StringComparer.OrdinalIgnoreCase);
        string sql = IstSqlite
            ? "SELECT m.name AS tabelle, p.name AS spalte FROM sqlite_master m JOIN pragma_table_info(m.name) p WHERE m.type IN ('table', 'view')"
            : "SELECT TABLE_NAME AS tabelle, COLUMN_NAME AS spalte FROM INFORMATION_SCHEMA.COLUMNS WHERE TABLE_SCHEMA IN (SCHEMA_NAME(), 'dbo')";
        try
        {
            Abfrage(sql, r =>
            {
                string t = r.GetString(0);
                if (!katalog.TryGetValue(t, out var spalten)) katalog[t] = spalten = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
                spalten.Add(r.GetString(1));
            });
        }
        catch (Exception stillerFehler)
        {
            Fehlerprotokoll.Schreiben(stillerFehler);
            _katalogGehtNicht = true;   // z. B. sehr alte SQLite-Fassung: wie früher je Tabelle fragen
            return false;
        }
        if (katalog.Count == 0) { _katalogGehtNicht = true; return false; }
        lock (_spaltenCache)
        {
            foreach (var (t, spalten) in katalog) _spaltenCache[t] = spalten;
            _katalogUm = DateTime.Now;
        }
        lock (KatalogeGeteilt) KatalogeGeteilt[ziel] = (_katalogUm.Value, katalog);
        return true;
    }

    /// <summary>1.423: Gemerkte Spalten und Katalog vergessen (nach dem Anlegen neuer Tabellen oder Spalten).</summary>
    private void SpaltenVergessen()
    {
        lock (_spaltenCache) { _spaltenCache.Clear(); _katalogUm = null; }
        lock (KatalogeGeteilt) KatalogeGeteilt.Remove(DatenbankZiel);
    }

    /// <summary>1.482: Für Tests/Werkzeuge, die die Tabellen an der Planer-Klasse vorbei ändern: Spalten neu lesen.</summary>
    public void SpaltenNeuLesen() => SpaltenVergessen();

    /// <summary>1.464: Katalog je Datenbank (Typ und Ort), für alle Fenster des Programms gemeinsam.</summary>
    private static readonly Dictionary<string, (DateTime Um, Dictionary<string, HashSet<string>> Tabellen)> KatalogeGeteilt = new();

    /// <summary>Leerer Text wird NULL (in der Datenbank gibt es dann kein "" neben NULL).</summary>
    private static object? Leer(object? wert) => wert is string t && string.IsNullOrWhiteSpace(t) ? null : wert;
}
