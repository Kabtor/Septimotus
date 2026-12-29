// =====================================================================
//  PlanerDatenbank.cs – der EINZIGE Ort, an dem SQL steht
// =====================================================================
//  Alle anderen Teile des Programms fragen nur diese Klasse, z. B.
//  "gib mir die Einsätze dieser Woche". Wie die Daten geholt werden,
//  wissen sie nicht. Das hat zwei Vorteile:
//    1. Später auf SQL Server umschalten = nur hier etwas ergänzen.
//    2. Ein Kollege findet jede Abfrage an einer Stelle.
//
//  VBA-Vergleich: Du kennst ADODB:
//      Set cn = New ADODB.Connection : cn.Open "..."
//      Set rs = cn.Execute("SELECT ...")
//      Do Until rs.EOF : x = rs!Spalte : rs.MoveNext : Loop
//  In C# heißt das fast genauso:
//      DbConnection  = ADODB.Connection
//      DbCommand     = ADODB.Command
//      DbDataReader  = ADODB.Recordset (nur vorwärts lesen)
//      reader.Read() = rs.MoveNext + "noch nicht EOF?"
//
//  Wir benutzen die allgemeinen Klassen DbConnection/DbCommand. SQLite
//  und SQL Server liefern jeweils ihre eigene Fassung davon; der Code
//  darunter bleibt gleich.
//
//  Die Abfragen sind so geschrieben, dass sie in SQLite UND SQL Server
//  laufen (kein GROUP_CONCAT/STRING_AGG, Datum als Parameter 'JJJJ-MM-TT').
// =====================================================================

using System.Data.Common;
using System.IO;
using Microsoft.Data.Sqlite;

namespace Wochenplaner.Daten;

public partial class PlanerDatenbank
{
    private readonly Einstellungen _einstellungen;

    /// <summary>1.240: Die Einstellungen dieser Verbindung (der Stresstest öffnet damit eine eigene).</summary>
    public Einstellungen Einstellungen => _einstellungen;

    public PlanerDatenbank(Einstellungen einstellungen)
    {
        _einstellungen = einstellungen;

        // Arbeitskopie beim ersten Start anlegen (wie "Speichern unter" einer Vorlage)
        if (einstellungen.MitArbeitskopie)
        {
            string original = einstellungen.SqliteDateiVollstaendig();
            string kopie = einstellungen.SqliteDateiImBetrieb();
            if (!File.Exists(kopie) && File.Exists(original))
            {
                File.Copy(original, kopie);
                ArbeitskopieNeu = true;
            }
        }
    }

    /// <summary>true = die Arbeitskopie wurde gerade erst angelegt (für eine Meldung beim Start).</summary>
    public bool ArbeitskopieNeu { get; }

    /// <summary>Darf das Programm speichern?</summary>
    public bool NurLesen => _einstellungen.NurLesen;

    /// <summary>Kurzer Text für die Statusleiste: welche Datenbank ist verbunden?</summary>
    public string Beschreibung =>
        _einstellungen.Datenbanktyp.Equals("SQLite", StringComparison.OrdinalIgnoreCase)
            ? (_einstellungen.MitTestdatenbank ? "TESTDATENBANK " : "") + $"SQLite: {_einstellungen.SqliteDateiImBetrieb()}" + (_einstellungen.NurLesen ? " (nur lesen)" : "")
            : $"SQL Server: {SqlServerAnzeige()}" + (_einstellungen.NurLesen ? " (nur lesen)" : "");

    /// <summary>Nur Server und Datenbank zeigen, nie ein Kennwort aus dem Verbindungstext.</summary>
    private string SqlServerAnzeige()
    {
        try { var (server, db) = SqlServer.ServerUndDatenbank(_einstellungen.SqlServerVerbindung); return $"{db} auf {server}"; }
        catch { return "(Verbindungstext ungültig)"; }
    }

    // -----------------------------------------------------------------
    //  Verbindung öffnen – hier wird zwischen SQLite und SQL Server
    //  unterschieden. Alles andere in dieser Datei ist für beide gleich.
    // -----------------------------------------------------------------
    // Zähler für das Messprotokoll (1.210): jede geöffnete Verbindung = eine Abfrage/Schreibaktion.
    private static long _abfragen;

    /// <summary>Wie viele Datenbank-Zugriffe seit dem letzten Aufruf? Setzt den Zähler auf 0.</summary>
    public static long AbfragenSeitLetztem() => Interlocked.Exchange(ref _abfragen, 0);

    /// <summary>
    /// 1.286: Verbindungstext für SQL Server, immer mit Sprache us_english. Hintergrund (Hinweis
    /// eines Kollegen, Azure SQL): Ist für die Anmeldung Deutsch eingestellt, liest SQL Server Text wie
    /// "2026-12-04 10:00" in alten DATETIME-Spalten als Jahr-TAG-Monat. Mit us_english ist das
    /// Datumsformat immer eindeutig. Einmal gebaut, dann gemerkt (keine zusätzliche Abfrage).
    /// VBA-Vergleich: wie "SET DATEFORMAT ymd" einmal beim Verbinden.
    /// </summary>
    private string SqlServerText()
    {
        if (_sqlText is { } t && _sqlTextQuelle == _einstellungen.SqlServerVerbindung && ReferenceEquals(_sqlTextKennwort, SqlServer.Kennwort)) return t;
        // 1.287: Kennwort der SQL-Anmeldung kommt aus dem Speicher dazu (steht nie in der json)
        var b = new Microsoft.Data.SqlClient.SqlConnectionStringBuilder(SqlServer.MitKennwort(_einstellungen.SqlServerVerbindung));
        if (string.IsNullOrWhiteSpace(b.CurrentLanguage)) b.CurrentLanguage = "us_english";
        _sqlTextQuelle = _einstellungen.SqlServerVerbindung;
        _sqlTextKennwort = SqlServer.Kennwort;
        return _sqlText = b.ConnectionString;
    }
    private string? _sqlText, _sqlTextQuelle, _sqlTextKennwort;

    private DbConnection VerbindungOeffnen()
    {
        Interlocked.Increment(ref _abfragen);
        DbConnection verbindung;

        switch (_einstellungen.Datenbanktyp.ToLowerInvariant())
        {
            case "sqlite" when _inSitzungsdatei.Value:
                // 1.251: "wer ist wo" in eigener Datei neben der Datenbank (PlanerDatenbank.Sitzung.cs)
                verbindung = new SqliteConnection(new SqliteConnectionStringBuilder
                {
                    DataSource = SitzungsdateiPfad,
                    Mode = _einstellungen.NurLesen ? SqliteOpenMode.ReadOnly : SqliteOpenMode.ReadWriteCreate
                }.ToString());
                break;

            case "sqlite":
                string datei = _einstellungen.SqliteDateiImBetrieb();
                // 1.250: nur beim ersten Mal nachsehen, ob die Datei da ist. Auf dem Netzlaufwerk
                // kostet jedes Nachsehen einen Weg übers Netz, und das bei jeder Abfrage.
                if (!_dateiGefunden && !File.Exists(datei))
                    throw new FileNotFoundException(
                        $"Die Datenbankdatei wurde nicht gefunden:\n{datei}\n\n" +
                        $"Bitte in {Einstellungen.Dateiname} bei \"SqliteDatei\" den richtigen Pfad eintragen.");

                // SqliteConnectionStringBuilder baut den Verbindungstext sicher zusammen
                var sb = new SqliteConnectionStringBuilder
                {
                    DataSource = datei,
                    // ReadOnly: Das Programm kann die Datei garantiert nicht verändern
                    Mode = _einstellungen.NurLesen ? SqliteOpenMode.ReadOnly : SqliteOpenMode.ReadWrite
                };
                verbindung = new SqliteConnection(sb.ToString());
                break;

            case "sqlserver":
                // 1.266: SQL Server (Paket Microsoft.Data.SqlClient). Der Verbindungstext steht in
                // planer.einstellungen.json, z. B. "Server=SERVER\\SQLEXPRESS;Database=Wochenplaner;
                // Trusted_Connection=True;TrustServerCertificate=True" (Anmeldung mit dem Windows-Konto).
                // Der Rest der Datei bleibt gleich: die Abfragen sind für beide geschrieben.
                // VBA-Vergleich: cn.Open "Provider=MSOLEDBSQL;Server=...;Integrated Security=SSPI"
                verbindung = new Microsoft.Data.SqlClient.SqlConnection(SqlServerText());
                break;

            default:
                throw new NotSupportedException($"Unbekannter Datenbanktyp: {_einstellungen.Datenbanktyp}");
        }

        verbindung.Open();
        if (verbindung is SqliteConnection && !_inSitzungsdatei.Value) _dateiGefunden = true;
        // 1.252: Journal-Datei behalten statt bei jedem Speichern neu anlegen und löschen.
        // Auf dem Netzlaufwerk ist Datei anlegen/löschen teuer (Stresstest 02.12.: schreiben ~3,7 s).
        // Sicherheit wie vorher; es bleibt nur dauerhaft eine Datei "<name>.db-journal" daneben liegen.
        // VBA-Vergleich: wie eine Notiz-Datei, die man leert statt wegwirft und neu anlegt.
        // 1.423: Microsoft.Data.Sqlite hebt geschlossene Verbindungen auf und gibt sie beim nächsten
        // Öffnen wieder her ("Pool"). Die Einstellung bleibt an so einer Verbindung hängen, darum
        // nur einmal je echter Verbindung nachsehen statt bei jeder Abfrage (spart einen Befehl).
        // VBA-Vergleich: wie ein Merker "schon eingerichtet" an einer offenen ADODB.Connection.
        if (verbindung is SqliteConnection lite && !_einstellungen.NurLesen
            && lite.Handle is { } griff && !JournalEingestellt.TryGetValue(griff, out _))
        {
            JournalEingestellt.AddOrUpdate(griff, JournalMerker);
            try
            {
                using var befehl = verbindung.CreateCommand();
                befehl.CommandText = "PRAGMA journal_mode";
                string jetzt = Convert.ToString(befehl.ExecuteScalar())?.ToLowerInvariant() ?? "";
                if (jetzt is "delete" or "truncate")   // eine Datei im WAL-Modus nie umstellen
                {
                    befehl.CommandText = "PRAGMA journal_mode = PERSIST";
                    befehl.ExecuteNonQuery();
                }
            }
            catch (Exception stillerFehler) { Fehlerprotokoll.Schreiben(stillerFehler); }
        }
        return verbindung;
    }

    /// <summary>1.423: echte SQLite-Verbindungen, bei denen journal_mode schon geprüft ist.
    /// Schwache Tabelle: schließt der Pool eine Verbindung endgültig, fällt sie hier von selbst heraus.</summary>
    private static readonly System.Runtime.CompilerServices.ConditionalWeakTable<SQLitePCL.sqlite3, object> JournalEingestellt = new();
    private static readonly object JournalMerker = new();

    /// <summary>1.250: Die Datenbankdatei war schon einmal da (dann nicht bei jeder Abfrage neu nachsehen).</summary>
    private static bool _dateiGefunden;

    // -----------------------------------------------------------------
    //  1.250: Datenbank im Fenster-Thread messen (nur mit Messprotokoll)
    // -----------------------------------------------------------------
    //  Alles, was der Fenster-Thread selbst mit der Datenbank macht, hält
    //  die Oberfläche an. Lokal merkt man das kaum, auf dem Netzlaufwerk
    //  schon. Damit das Messprotokoll zeigen kann, WER das war, merkt sich
    //  jede Abfrage im Fenster-Thread ihren Aufrufer und ihre Zeit. Das
    //  Protokoll holt die Liste nach jeder langsamen Arbeit ab
    //  (FensterDbAbholen) und schreibt sie dazu.
    //  VBA-Vergleich: wie ein Debug.Print mit dem Namen des Makros, das
    //  gerade auf die Datenbank wartet.
    // -----------------------------------------------------------------
    /// <summary>Thread-Nummer des Fenster-Threads (setzt die Oberfläche beim Start).</summary>
    public static int FensterThreadId { get; set; } = -1;
    private static readonly Dictionary<string, (int Anzahl, double Ms)> _fensterDb = new();
    [ThreadStatic] private static int _fensterDbTiefe;

    /// <summary>Gesammelte Datenbank-Zeiten des Fenster-Threads seit dem letzten Abholen, z. B.
    /// "InfoZeilenWieExcel › LadeLagernummern 1× 180 ms". null = keine. Leert die Liste.</summary>
    public static string? FensterDbAbholen()
    {
        lock (_fensterDb)
        {
            if (_fensterDb.Count == 0) return null;
            string text = string.Join(", ", _fensterDb.OrderByDescending(x => x.Value.Ms)
                                                      .Select(x => $"{x.Key} {x.Value.Anzahl}× {x.Value.Ms:0} ms"));
            _fensterDb.Clear();
            return text;
        }
    }

    /// <summary>Misst eine Abfrage, wenn sie im Fenster-Thread läuft und das Messprotokoll an ist (sonst null).</summary>
    private static IDisposable? FensterDbMessen()
    {
        if (Messprotokoll == null || Environment.CurrentManagedThreadId != FensterThreadId) return null;
        if (_fensterDbTiefe++ > 0) return new Zuruecksetzen(() => _fensterDbTiefe--);   // innere Abfrage: zählt bei der äußeren mit
        var uhr = System.Diagnostics.Stopwatch.StartNew();
        string wer = Aufrufer();
        return new Zuruecksetzen(() =>
        {
            _fensterDbTiefe--;
            lock (_fensterDb)
            {
                _fensterDb.TryGetValue(wer, out var bisher);
                _fensterDb[wer] = (bisher.Anzahl + 1, bisher.Ms + uhr.Elapsed.TotalMilliseconds);
            }
        });
    }

    /// <summary>"Aufrufer › Datenbank-Methode" aus dem Aufrufstapel (nur fürs Messprotokoll).</summary>
    private static string Aufrufer()
    {
        try
        {
            var rahmen = new System.Diagnostics.StackTrace(2, false).GetFrames();
            string? db = null;
            foreach (var r in rahmen)
            {
                var m = r.GetMethod();
                if (m == null) continue;
                var typ = m.DeclaringType;
                while (typ?.DeclaringType != null) typ = typ.DeclaringType;   // Lambda-Hilfsklassen
                string name = Kurzname(m.Name);
                if (typ == typeof(PlanerDatenbank)) { if (name is not ("Abfrage" or "Schreiben" or "SpaltenVon" or "Lesevorgang")) db = name; continue; }
                if (typ?.Namespace?.StartsWith("System") == true || typ?.Namespace?.StartsWith("MS.") == true) continue;
                return $"{typ?.Name}.{name} › {db ?? "?"}";
            }
            return db ?? "?";
        }
        catch (Exception) { return "?"; }
    }

    /// <summary>"<NeuLaden>b__0" -> "NeuLaden".</summary>
    private static string Kurzname(string n)
    {
        int a = n.IndexOf('<'), b = n.IndexOf('>');
        return a >= 0 && b > a ? n.Substring(a + 1, b - a - 1) : n;
    }

    /// <summary>
    /// Führt eine Abfrage aus und ruft für jede Ergebniszeile "jeZeile" auf.
    /// "parameter" sind Name/Wert-Paare wie ("@datum", "2026-10-05").
    /// Parameter statt zusammengesetztem Text schützen vor Fehlern mit
    /// Anführungszeichen (und vor SQL-Injection).
    /// </summary>
    private void Abfrage(string sql, Action<DbDataReader> jeZeile, params (string Name, object? Wert)[] parameter)
    {
        // "using" schließt Verbindung und Befehl automatisch am Ende,
        // auch bei einem Fehler. VBA-Vergleich: cn.Close / Set cn = Nothing,
        // nur dass man es nicht vergessen kann.
        // 1.246: Läuft gerade ein gemeinsamer Lesevorgang (ganze Woche), dessen Verbindung nehmen
        using var fensterMessung = FensterDbMessen();   // 1.250
        var geteilt = _inSitzungsdatei.Value ? null : _geteilt.Value;   // 1.251: Sitzungsdatei hat ihre eigene Verbindung
        using var eigene = geteilt == null ? VerbindungOeffnen() : null;
        var verbindung = geteilt ?? eigene!;
        using var befehl = verbindung.CreateCommand();
        befehl.CommandText = sql;

        foreach (var (name, wert) in parameter)
        {
            var p = befehl.CreateParameter();
            p.ParameterName = name;
            p.Value = wert ?? DBNull.Value;   // C#-null wird zu Datenbank-NULL
            befehl.Parameters.Add(p);
        }

        using var leser = befehl.ExecuteReader();
        while (leser.Read())          // wie: Do Until rs.EOF ... rs.MoveNext
        {
            jeZeile(leser);
        }
    }

    // -----------------------------------------------------------------
    //  1.246: EIN Lesevorgang für viele Abfragen (Netzlaufwerk)
    // -----------------------------------------------------------------
    //  Normalerweise öffnet jede Abfrage ihre eigene Verbindung. Auf dem
    //  Netzlaufwerk kostet das jedes Mal: Datei öffnen, Lesesperre übers
    //  Netz holen, die nötigen Teile der Datei neu einlesen. Eine Woche hat
    //  rund 25 Abfragen. Im Lesevorgang laufen sie alle über EINE Verbindung
    //  in EINER Lese-Transaktion: einmal sperren, Gelesenes bleibt im Speicher,
    //  und alle Abfragen sehen denselben Stand.
    //  VBA-Vergleich: Workbooks.Open einmal, dann viele Range-Zugriffe,
    //  statt für jede Zelle die Datei neu zu öffnen.
    //  Achtung: Im Lesevorgang nicht schreiben (die eigene Lesesperre würde
    //  das eigene Schreiben blockieren). Wochenplan.Laden schreibt nie.
    // -----------------------------------------------------------------
    private readonly AsyncLocal<DbConnection?> _geteilt = new();

    /// <summary>
    /// Startet einen Lesevorgang: alle Abfragen dieses Ablaufs bis zum Dispose laufen über eine Verbindung.
    /// null, wenn schon einer läuft.
    /// </summary>
    public IDisposable? Lesevorgang()
    {
        if (_geteilt.Value != null || _ohneLesevorgang.Value) return null;
        using var fensterMessung = FensterDbMessen();   // 1.250
        var verbindung = VerbindungOeffnen();
        try
        {
            // 1.266: SQL Server sperrt nur Zeilen; dort reicht die gemeinsame Verbindung (kein BEGIN)
            if (IstSqlite)
            {
                using var befehl = verbindung.CreateCommand();
                befehl.CommandText = "BEGIN";   // Lesesperre kommt mit der ersten Abfrage und bleibt bis zum Ende
                befehl.ExecuteNonQuery();
            }
        }
        catch { verbindung.Dispose(); throw; }
        _geteilt.Value = verbindung;
        return new LesevorgangEnde(this, verbindung);
    }

    private readonly AsyncLocal<bool> _ohneLesevorgang = new();

    /// <summary>
    /// Für Laden im Hintergrund (Nachbarwochen): KEIN gemeinsamer Lesevorgang. Jede Abfrage sperrt
    /// nur kurz, so muss niemand, der gerade speichert, auf das Vorladen warten.
    /// </summary>
    public IDisposable OhneLesevorgang()
    {
        _ohneLesevorgang.Value = true;
        return new Zuruecksetzen(() => _ohneLesevorgang.Value = false);
    }

    private sealed class Zuruecksetzen(Action tun) : IDisposable
    {
        public void Dispose() => tun();
    }

    private sealed class LesevorgangEnde(PlanerDatenbank db, DbConnection verbindung) : IDisposable
    {
        public void Dispose()
        {
            db._geteilt.Value = null;
            if (verbindung is SqliteConnection) try
            {
                using var befehl = verbindung.CreateCommand();
                befehl.CommandText = "COMMIT";   // nur gelesen: gibt die Lesesperre frei
                befehl.ExecuteNonQuery();
            }
            catch (Exception stillerFehler)
            {
                // 1.281: Die Verbindung darf mit offener Lesesperre nicht im Vorrat (Pool) landen,
                // sonst hält sie die Sperre fest und niemand kann mehr speichern (SQLite Error 5).
                Fehlerprotokoll.Schreiben(stillerFehler);
                try { using var zurueck = verbindung.CreateCommand(); zurueck.CommandText = "ROLLBACK"; zurueck.ExecuteNonQuery(); } catch { }
                SqliteConnection.ClearPool((SqliteConnection)verbindung);
            }
            verbindung.Dispose();
        }
    }

    /// <summary>1.246: Messprotokoll (leistung.log), vom Strg+X-Fenster gesetzt. null = aus.</summary>
    public static Action<string>? Messprotokoll { get; set; }

    // -----------------------------------------------------------------
    //  Kleine Lesehilfen: holen einen Wert aus der aktuellen Zeile und
    //  machen aus NULL ein C#-null. VBA-Vergleich: Nz(rs!Spalte, "")
    // -----------------------------------------------------------------
    private static string? Text(DbDataReader r, string spalte)
    {
        int i = r.GetOrdinal(spalte);
        if (r.IsDBNull(i)) return null;
        // 1.286: SQL Server liefert Zeitpunkte als DateTime. Als Text immer wie bei SQLite
        // ("2026-12-04 10:00:00"), nie in der Schreibweise des Rechners ("04.12.2026 10:00:00"),
        // sonst liest ein späteres Parse mit InvariantCulture den Tag als Monat.
        var wert = r.GetValue(i);
        return wert is DateTime dt
            ? dt.ToString(dt.TimeOfDay == TimeSpan.Zero ? "yyyy-MM-dd" : "yyyy-MM-dd HH:mm:ss", System.Globalization.CultureInfo.InvariantCulture)
            : Convert.ToString(wert);
    }

    private static int? Zahl(DbDataReader r, string spalte)
    {
        int i = r.GetOrdinal(spalte);
        return r.IsDBNull(i) ? null : Convert.ToInt32(r.GetValue(i));
    }

    // SQLite liefert BIT als Zahl 0/1, SQL Server als true/false. Convert.ToBoolean kann beides.
    private static bool JaNein(DbDataReader r, string spalte)
    {
        int i = r.GetOrdinal(spalte);
        return !r.IsDBNull(i) && Convert.ToBoolean(r.GetValue(i));
    }

    private static DateOnly Datum(DbDataReader r, string spalte) =>
        Datumshilfe.AusDatenbank(r.GetValue(r.GetOrdinal(spalte)));


    // =================================================================
    //  1) Plangruppen (Abschnitte) in ihrer Reihenfolge
    // =================================================================
    public List<Plangruppe> LadePlangruppen() =>
        GrunddatenGemerkt("plangruppen", PlangruppenLesen, l => new List<Plangruppe>(l));   // 1.251

    private List<Plangruppe> PlangruppenLesen()
    {
        // 1.533: Spalte infozeile (Haken „Infozeile“ in Grunddaten › Standorte und Gruppen); ältere Datenbank: immer ja
        string info = SpaltenVon("plangruppe").Contains("infozeile") ? "infozeile" : "1 AS infozeile";
        string sql = $"""
            SELECT id, name, standort_id, farbe_hintergrund, sortierung, {info}
            FROM plangruppe
            WHERE abteilung_id = @abteilung AND aktiv = 1
            ORDER BY sortierung, name
            """;

        var liste = new List<Plangruppe>();
        Abfrage(sql, r => liste.Add(new Plangruppe(
                Id:         Zahl(r, "id")!.Value,
                Name:       Text(r, "name") ?? "",
                StandortId: Zahl(r, "standort_id"),
                Farbe:      Text(r, "farbe_hintergrund"),
                Sortierung: Zahl(r, "sortierung") ?? 0,
                Infozeile:  (Zahl(r, "infozeile") ?? 1) != 0)),
            ("@abteilung", _einstellungen.AbteilungId));
        return liste;
    }

    // =================================================================
    //  2) Wer steht an einem Tag im Plan? (= Beispielabfrage 1)
    //     Rolle und Standort mit Zeitraum entscheiden über Gruppe und
    //     Farbe. Ein Steuerer steht so automatisch unter "Steuerung".
    // =================================================================
    public List<PlanPerson> LadePersonen(DateOnly datum) => LadePersonenTage(new[] { datum })[0];

    /// <summary>
    /// 1.423: Wer steht an mehreren Tagen im Plan? EINE Abfrage für alle Tage (vorher eine je Tag,
    /// bei einer Woche also 7). Ergebnis [0] gehört zu tage[0] usw.
    /// VBA-Vergleich: statt 7× DoCmd.OpenQuery mit anderem Datum ein Recordset mit Spalte "Tag",
    /// das man danach auf die Tage verteilt.
    /// </summary>
    public List<PlanPerson>[] LadePersonenTage(IReadOnlyList<DateOnly> tage)
    {
        var ergebnis = new List<PlanPerson>[tage.Count];
        for (int i = 0; i < tage.Count; i++) ergebnis[i] = new List<PlanPerson>();
        if (tage.Count == 0) return ergebnis;

        // Die Tage als kleine Tabelle "tage" (nr, datum). UNION ALL läuft in SQLite und SQL Server gleich.
        var parameter = new List<(string Name, object? Wert)> { ("@abteilung", _einstellungen.AbteilungId) };
        var tageSql = new System.Text.StringBuilder();
        for (int i = 0; i < tage.Count; i++)
        {
            if (i > 0) tageSql.Append(" UNION ALL ");
            tageSql.Append($"SELECT {i} AS nr, @t{i} AS datum");
            parameter.Add(($"@t{i}", Datumshilfe.FuerDatenbank(tage[i])));
        }

        // Dieselbe Abfrage wie früher je Tag, nur hat jede Teilabfrage zusätzlich die Spalte "nr" (welcher Tag).
        string sql = """
            WITH
            tage AS ({TAGE}),
            aktiv AS (                               -- wer ist an dem Tag beschäftigt?
                SELECT t.nr, m.id, m.anzeigename, m.sortierung, m.ist_temporaer, m.qs_nummer
                FROM tage t
                JOIN mitarbeiter m
                  ON (m.gueltig_von IS NULL OR m.gueltig_von <= t.datum)
                 AND (m.gueltig_bis IS NULL OR m.gueltig_bis >= t.datum)
            ),
            rollen AS (                              -- gültige Rollen an dem Tag
                SELECT t.nr, mr.mitarbeiter_id, /*ROLLENGRUPPE*/r.plangruppe_id AS plangruppe_id, r.prioritaet, r.farbe_hintergrund, r.erscheint_im_plan
                FROM tage t
                JOIN mitarbeiter_rolle mr
                  ON (mr.gueltig_von IS NULL OR mr.gueltig_von <= t.datum)
                 AND (mr.gueltig_bis IS NULL OR mr.gueltig_bis >= t.datum)
                JOIN rolle r ON r.id = mr.rolle_id
                WHERE mr.abteilung_id = @abteilung
            ),
            rollen_gruppe AS (                       -- Rolle mit eigener Gruppe, kleinste Priorität gewinnt
                SELECT nr, mitarbeiter_id, plangruppe_id
                FROM (SELECT nr, mitarbeiter_id, plangruppe_id,
                             ROW_NUMBER() OVER (PARTITION BY nr, mitarbeiter_id ORDER BY prioritaet) AS rang
                      FROM rollen
                      WHERE plangruppe_id IN (SELECT id FROM plangruppe       -- 1.183: nur sichtbare Gruppen
                                              WHERE aktiv = 1 AND abteilung_id = @abteilung)) x
                WHERE rang = 1
            ),
            rollen_farbe AS (                        -- eigene Rollenfarbe (z. B. Ausbilder)
                SELECT nr, mitarbeiter_id, farbe_hintergrund
                FROM (SELECT nr, mitarbeiter_id, farbe_hintergrund,
                             ROW_NUMBER() OVER (PARTITION BY nr, mitarbeiter_id ORDER BY prioritaet) AS rang
                      FROM rollen WHERE farbe_hintergrund IS NOT NULL) x
                WHERE rang = 1
            ),
            standort_am_tag AS (                     -- Abordnung (Prio 1) schlägt Stammstandort (Prio 9)
                SELECT nr, mitarbeiter_id, standort_id
                FROM (SELECT t.nr, ms.mitarbeiter_id, ms.standort_id,
                             ROW_NUMBER() OVER (PARTITION BY t.nr, ms.mitarbeiter_id ORDER BY ms.prioritaet) AS rang
                      FROM tage t
                      JOIN mitarbeiter_standort ms
                        ON (ms.gueltig_von IS NULL OR ms.gueltig_von <= t.datum)
                       AND (ms.gueltig_bis IS NULL OR ms.gueltig_bis >= t.datum)) x
                WHERE rang = 1
            )
            SELECT
                a.nr                                             AS tag_nr,
                a.id                                             AS mitarbeiter_id,
                a.anzeigename                                    AS name,
                pg.id                                            AS plangruppe_id,
                pg.name                                          AS plangruppe,
                pg.sortierung                                    AS plangruppe_sortierung,
                st.name                                          AS standort,
                st.id                                            AS standort_id,
                COALESCE(rf.farbe_hintergrund, pg.farbe_hintergrund) AS farbe,
                a.ist_temporaer,
                a.qs_nummer
            FROM aktiv a
            JOIN standort_am_tag sat ON sat.nr = a.nr AND sat.mitarbeiter_id = a.id
            JOIN standort st         ON st.id = sat.standort_id
            LEFT JOIN rollen_gruppe rg ON rg.nr = a.nr AND rg.mitarbeiter_id = a.id
            LEFT JOIN rollen_farbe  rf ON rf.nr = a.nr AND rf.mitarbeiter_id = a.id
            JOIN plangruppe pg ON pg.id = COALESCE(rg.plangruppe_id,
                                     -- 1.183 (Prüfbericht M1): sonst die Gruppe des Standorts, aber nur eine
                                     -- sichtbare der eigenen Abteilung (MIN = bei mehreren immer dieselbe)
                                     (SELECT MIN(p.id) FROM plangruppe p
                                      WHERE p.standort_id = sat.standort_id AND p.aktiv = 1
                                        AND p.abteilung_id = @abteilung))
            WHERE EXISTS (SELECT 1 FROM rollen r WHERE r.nr = a.nr AND r.mitarbeiter_id = a.id AND r.erscheint_im_plan = 1)
            ORDER BY a.nr,
                     pg.sortierung,
                     CASE WHEN pg.nach_standort_unterteilen = 1 THEN st.name ELSE '' END,
                     a.sortierung, a.anzeigename
            """.Replace("{TAGE}", tageSql.ToString());
        // 1.285: Rollen sind für alle Abteilungen gemeinsam, die Plangruppe der Rolle gilt aber je Abteilung
        // (Tabelle rolle_plangruppe). Wie in VBA ein "Nz(DLookup(...), Standardwert)".
        if (TabelleDa("rolle_plangruppe"))
            sql = sql.Replace("/*ROLLENGRUPPE*/r.plangruppe_id",
                "COALESCE((SELECT rp.plangruppe_id FROM rolle_plangruppe rp WHERE rp.rolle_id = r.id AND rp.abteilung_id = @abteilung), r.plangruppe_id)");

        Abfrage(sql, r => ergebnis[Zahl(r, "tag_nr")!.Value].Add(new PlanPerson(
                MitarbeiterId:        Zahl(r, "mitarbeiter_id")!.Value,
                Name:                 Text(r, "name") ?? "",
                PlangruppeId:         Zahl(r, "plangruppe_id")!.Value,
                Plangruppe:           Text(r, "plangruppe") ?? "",
                PlangruppeSortierung: Zahl(r, "plangruppe_sortierung") ?? 0,
                Standort:             Text(r, "standort") ?? "",
                StandortId:           Zahl(r, "standort_id"),
                Farbe:                Text(r, "farbe"),
                IstTemporaer:         JaNein(r, "ist_temporaer"),
                IdNummer:             Text(r, "qs_nummer"))),
            parameter.ToArray());
        return ergebnis;
    }

    // =================================================================
    //  3) Alle Einträge eines Zeitraums (z. B. Montag bis Sonntag),
    //     mit Namen und Farben statt IDs
    // =================================================================
    public List<Einsatz> LadeEinsaetze(DateOnly von, DateOnly bis) => LadeEinsaetze(EinsaetzeSql(), von, bis);

    /// <summary>1.608: einsatz.outlook_id für Termine, die jemand aus seiner eigenen Outlook-Zeile übernommen hat.</summary>
    public const string EigenerOutlookSchluessel = "eigen";

    /// <summary>Die Abfrage aller Einträge, angepasst an die Spalten, die diese Datenbank schon hat.</summary>
    private string EinsaetzeSql()
    {
        // info_titel gibt es erst seit Version 5; ältere Datenbank (nur lesen): leer lassen
        var spalten = SpaltenVon("einsatz");
        string sql = SqlEinsaetze.Replace("{INFOTITEL}",
            spalten.Contains("info_titel") ? "e.info_titel" : "NULL AS info_titel");
        // 1.128: Grund bei "neu planen"
        sql = sql.Replace("{GRUND}", spalten.Contains("neu_planen_grund") ? "e.neu_planen_grund" : "NULL AS neu_planen_grund");
        // 1.170 (Wunsch): aus einem Gerätekalender übernommen -> "Eingetragen von" zeigt "Outlook"
        // 1.608 (Wunsch): aus der eigenen Outlook-Zeile übernommen (outlook_id = 'eigen') -> "Name (OUTL)"
        string mitOutl = IstSqlite ? "ev.anzeigename || ' (OUTL)'" : "ev.anzeigename + ' (OUTL)'";
        sql = sql.Replace("{EINGETRAGEN}", spalten.Contains("outlook_id")
            ? $"CASE WHEN e.outlook_id = '{EigenerOutlookSchluessel}' THEN {mitOutl} WHEN e.outlook_id IS NOT NULL THEN 'Outlook' ELSE ev.anzeigename END"
            : "ev.anzeigename");
        // Urlaubsantrag gibt es erst seit Version 6
        bool urlaub = spalten.Contains("urlaubsantrag_id");
        sql = sql.Replace("{URLAUB}", urlaub ? "e.urlaubsantrag_id, ua.status AS urlaub_status, ua.beantragt_am"
                                             : "NULL AS urlaubsantrag_id, NULL AS urlaub_status, NULL AS beantragt_am")
                 .Replace("{URLAUBJOIN}", urlaub ? "LEFT JOIN urlaubsantrag ua ON ua.id = e.urlaubsantrag_id" : "");
        // Vertrauliche Org (Urlaub, Krank): dazu, wie "Abwesend" aussieht (für alle ohne Recht 'urlaub')
        bool vertraulich = SpaltenVon("org").Contains("nur_steuerer");
        sql = sql.Replace("{VERTRAULICH}", vertraulich
                ? "o.nur_steuerer AS org_vertraulich, tarn.kuerzel AS tarn_org, tarn.farbe_hintergrund AS tarn_farbe, " +
                  "tarn.farbe_schrift AS tarn_schrift, tarn.fett AS tarn_fett, tarn.name_farbe_schrift AS tarn_name_schrift, " +
                  "tarn.name_farbe_hintergrund AS tarn_name_hg, tarn.name_fett AS tarn_name_fett"
                : "0 AS org_vertraulich, NULL AS tarn_org, NULL AS tarn_farbe, NULL AS tarn_schrift, 0 AS tarn_fett, " +
                  "NULL AS tarn_name_schrift, NULL AS tarn_name_hg, 0 AS tarn_name_fett")
                 .Replace("{TARNJOIN}", vertraulich
                ? "LEFT JOIN org tarn ON tarn.id = (SELECT MIN(x.id) FROM org x WHERE x.ist_abwesend = 1 AND x.nur_steuerer = 0 AND x.aktiv = 1)"
                : "");
        // 1.185: Versionsnummer (siehe PlanerDatenbank.Schreiben.cs, HatVersion)
        sql = sql.Replace("{VERSION}", spalten.Contains("version") ? "e.version" : "0 AS version");
        // 1.261: Org bildet ein Team (Haken in Grunddaten › Org)
        sql = sql.Replace("{TEAM}", SpaltenVon("org").Contains("ist_team") ? "o.ist_team" : "0 AS ist_team");
        return sql;
    }

    private const string SqlEinsaetze = """
            SELECT
                e.id, e.datum, e.mitarbeiter_id, e.standort_id, e.reihenfolge,
                m.anzeigename                AS name,
                o.kuerzel                    AS org,
                o.farbe_hintergrund          AS org_farbe,
                o.farbe_schrift              AS org_schrift,
                o.fett                       AS org_fett,
                o.name_farbe_schrift,
                o.name_farbe_hintergrund,
                o.name_fett,
                o.ist_abwesend,
                o.ist_av,
                {TEAM},
                av.anzeigename               AS gruppe_av,
                av.qs_nummer                 AS gruppe_av_id,
                e.av_mitarbeiter_id,
                e.fahrzeug_id,
                f.bezeichnung                AS fahrzeug,
                fg.farbe_hintergrund         AS fahrzeug_farbe,
                e.taetigkeit, e.ort, e.ort_link, e.hinweis, e.zeit,
                e.auftrag_nr, e.auftrag_link, e.produkt,
                {EINGETRAGEN}                AS eingetragen_von,
                e.eingetragen_am,
                e.geaendert_am,
                {VERSION},
                s.symbol                     AS erledigt,
                s.farbe_hintergrund          AS erledigt_farbe,
                s.farbe_schrift              AS erledigt_schrift,
                s.fett                       AS erledigt_fett,
                s.ist_neu_planen             AS erledigt_neu_planen,
                {GRUND},
                e.gruende,
                e.serientermin_id,
                {INFOTITEL},
                {URLAUB},
                {VERTRAULICH}
            FROM einsatz e
            LEFT JOIN mitarbeiter     m  ON m.id  = e.mitarbeiter_id
            LEFT JOIN org             o  ON o.id  = e.org_id
            LEFT JOIN mitarbeiter     av ON av.id = e.av_mitarbeiter_id
            LEFT JOIN fahrzeug        f  ON f.id  = e.fahrzeug_id
            LEFT JOIN fahrzeuggruppe  fg ON fg.id = f.fahrzeuggruppe_id
            LEFT JOIN mitarbeiter     ev ON ev.id = e.eingetragen_von_id
            LEFT JOIN erledigt_status s  ON s.id  = e.status_id
            {URLAUBJOIN}
            {TARNJOIN}
            WHERE e.abteilung_id = @abteilung
              AND e.datum BETWEEN @von AND @bis
            ORDER BY e.datum, e.reihenfolge, e.id
            """;

    private List<Einsatz> LadeEinsaetze(string sql, DateOnly von, DateOnly bis, params (string, object?)[] mehr)
    {
        var liste = new List<Einsatz>();
        Abfrage(sql, r => liste.Add(new Einsatz(
                Id:              Zahl(r, "id")!.Value,
                Datum:           Datum(r, "datum"),
                MitarbeiterId:   Zahl(r, "mitarbeiter_id"),
                StandortId:      Zahl(r, "standort_id"),
                Reihenfolge:     Zahl(r, "reihenfolge") ?? 0,
                Name:            Text(r, "name"),
                Org:             Text(r, "org"),
                OrgFarbe:        Text(r, "org_farbe"),
                OrgSchrift:      Text(r, "org_schrift"),
                OrgFett:         JaNein(r, "org_fett"),
                NameSchrift:     Text(r, "name_farbe_schrift"),
                NameHintergrund: Text(r, "name_farbe_hintergrund"),
                NameFett:        JaNein(r, "name_fett"),
                IstAbwesend:     JaNein(r, "ist_abwesend"),
                IstAv:           JaNein(r, "ist_av"),
                GruppeAv:        Text(r, "gruppe_av"),
                GruppeAvId:      Text(r, "gruppe_av_id"),
                FahrzeugId:      Zahl(r, "fahrzeug_id"),
                Fahrzeug:        Text(r, "fahrzeug"),
                FahrzeugFarbe:   Text(r, "fahrzeug_farbe"),
                Taetigkeit:      Text(r, "taetigkeit"),
                Ort:             Text(r, "ort"),
                OrtLink:         Text(r, "ort_link"),
                Hinweis:         Text(r, "hinweis"),
                Zeit:            Text(r, "zeit"),
                AuftragNr:       Text(r, "auftrag_nr"),
                AuftragLink:     Text(r, "auftrag_link"),
                Produkt:         Text(r, "produkt"),
                EingetragenVon:  Text(r, "eingetragen_von"),
                EingetragenAm:   Datumshilfe.ZeitpunktAusDatenbank(r.GetValue(r.GetOrdinal("eingetragen_am"))),
                Erledigt:        Text(r, "erledigt"),
                ErledigtFarbe:   Text(r, "erledigt_farbe"),
                ErledigtSchrift: Text(r, "erledigt_schrift"),
                ErledigtFett:    JaNein(r, "erledigt_fett"),
                Gruende:         Text(r, "gruende"),
                Version:         Convert.ToInt64(r.GetValue(r.GetOrdinal("version"))),
                SerienterminId:  Zahl(r, "serientermin_id"),
                InfoTitel:       Text(r, "info_titel"),
                AvMitarbeiterId: Zahl(r, "av_mitarbeiter_id"),
                UrlaubsantragId: Zahl(r, "urlaubsantrag_id"),
                UrlaubStatus:    Text(r, "urlaub_status"))
            {
                BeantragtAm = Datumshilfe.ZeitpunktAusDatenbank(r.GetValue(r.GetOrdinal("beantragt_am"))),
                NeuPlanenGrund = Text(r, "neu_planen_grund"),
                ErledigtNeuPlanen = JaNein(r, "erledigt_neu_planen"),
                IstTeam = JaNein(r, "ist_team"),
                // Urlaub/Krank: so sieht es für alle ohne Recht 'urlaub' aus ("Abwesend")
                Tarnung = JaNein(r, "org_vertraulich")
                    ? new OrgTarnung(Text(r, "tarn_org") ?? "Abwesend", Text(r, "tarn_farbe"), Text(r, "tarn_schrift"),
                                     JaNein(r, "tarn_fett"), Text(r, "tarn_name_schrift"), Text(r, "tarn_name_hg"),
                                     JaNein(r, "tarn_name_fett"))
                    : null
            }),
            new (string, object?)[] { ("@abteilung", _einstellungen.AbteilungId),
                                      ("@von", Datumshilfe.FuerDatenbank(von)),
                                      ("@bis", Datumshilfe.FuerDatenbank(bis)) }.Concat(mehr).ToArray());
        return liste;
    }

    // =================================================================
    //  4) Anhänger und Geräte je Einsatz (= Beispielabfrage 11).
    //     Ergebnis: zu jeder Einsatz-ID die Liste der Bezeichnungen.
    //     Dictionary = Scripting.Dictionary aus VBA.
    // =================================================================
    public Dictionary<int, List<string>> LadeAusruestung(DateOnly von, DateOnly bis)
    {
        const string sql = """
            SELECT ea.einsatz_id, a.bezeichnung
            FROM einsatz_ausruestung ea
            JOIN einsatz e     ON e.id = ea.einsatz_id
            JOIN ausruestung a ON a.id = ea.ausruestung_id
            WHERE e.abteilung_id = @abteilung
              AND e.datum BETWEEN @von AND @bis
            ORDER BY ea.einsatz_id, ea.reihenfolge, a.bezeichnung
            """;

        var ergebnis = new Dictionary<int, List<string>>();
        Abfrage(sql, r =>
            {
                int einsatzId = Zahl(r, "einsatz_id")!.Value;
                // Noch keine Liste für diesen Einsatz? Dann anlegen.
                if (!ergebnis.TryGetValue(einsatzId, out var liste))
                {
                    liste = new List<string>();
                    ergebnis[einsatzId] = liste;
                }
                liste.Add(Text(r, "bezeichnung") ?? "");
            },
            ("@abteilung", _einstellungen.AbteilungId),
            ("@von", Datumshilfe.FuerDatenbank(von)),
            ("@bis", Datumshilfe.FuerDatenbank(bis)));
        return ergebnis;
    }

    // =================================================================
    //  4b) Hervorhebungen von Hand (fett, kursiv, rot ...) je Einsatz und Feld.
    //      Ergebnis: Einsatz-ID -> (Feldname -> Hervorhebung).
    //      Die meisten Einsätze haben keine, die Liste ist also kurz.
    // =================================================================
    public Dictionary<int, Dictionary<string, Hervorhebung>> LadeHervorhebungen(DateOnly von, DateOnly bis)
    {
        const string sql = """
            SELECT ef.*
            FROM einsatz_format ef
            JOIN einsatz e ON e.id = ef.einsatz_id
            WHERE e.abteilung_id = @abteilung
              AND e.datum BETWEEN @von AND @bis
            """;

        var ergebnis = new Dictionary<int, Dictionary<string, Hervorhebung>>();
        Abfrage(sql, r =>
            {
                int einsatzId = Zahl(r, "einsatz_id")!.Value;
                if (!ergebnis.TryGetValue(einsatzId, out var felder))
                {
                    felder = new Dictionary<string, Hervorhebung>();
                    ergebnis[einsatzId] = felder;
                }
                felder[Text(r, "feld") ?? ""] = HervorhebungLesen(r);
            },
            ("@abteilung", _einstellungen.AbteilungId),
            ("@von", Datumshilfe.FuerDatenbank(von)),
            ("@bis", Datumshilfe.FuerDatenbank(bis)));
        return ergebnis;
    }

    // =================================================================
    //  4c) Werte aus der Tabelle einstellung (z. B. Farben der Wochentage).
    //      Ergebnis: Schlüssel -> Wert. VBA-Vergleich: benannte Zellen.
    // =================================================================
    public Dictionary<string, string?> LadeEinstellungswerte()
    {
        // 1.757 (E5): Stille Merkwerte eines Plugins ändern den Grunddaten-Zähler nicht. Damit sie trotzdem
        // ankommen, gilt das Gemerkte höchstens 5 Minuten (wie bei den Wochen), dann wird einmal frisch gelesen.
        var sp = Speicher;
        lock (sp.GdMerk)
            if (DateTime.Now - sp.EinstellungUm > VollLadenNach) sp.GdMerk.Remove(EinstellungMerk);
        return GrunddatenGemerkt(EinstellungMerk, () =>
        {
            sp.EinstellungUm = DateTime.Now;
            return EinstellungswerteLesen();
        }, d => new Dictionary<string, string?>(d, StringComparer.OrdinalIgnoreCase));   // 1.251
    }

    private Dictionary<string, string?> EinstellungswerteLesen()
    {
        const string sql = "SELECT schluessel, wert FROM einstellung";
        var ergebnis = new Dictionary<string, string?>(StringComparer.OrdinalIgnoreCase);
        // 1.777 (Anwender 29.12.2026): {USERPROFILE} und Benutzerordner anderer werden zum eigenen (Daten/BenutzerPfad.cs)
        Abfrage(sql, r => ergebnis[Text(r, "schluessel") ?? ""] = BenutzerPfad.AusDatenbank(Text(r, "wert")));
        return ergebnis;
    }

    // =================================================================
    //  4d) Erster und letzter Tag mit Einträgen (für die KW-Übersicht).
    //      null, wenn es noch gar keine Einträge gibt.
    // =================================================================
    public (DateOnly Von, DateOnly Bis)? LadeZeitraum()
    {
        const string sql = """
            SELECT MIN(datum) AS von, MAX(datum) AS bis
            FROM einsatz
            WHERE abteilung_id = @abteilung AND datum IS NOT NULL
            """;

        (DateOnly, DateOnly)? ergebnis = null;
        Abfrage(sql, r =>
            {
                if (!r.IsDBNull(r.GetOrdinal("von")))
                    ergebnis = (Datum(r, "von"), Datum(r, "bis"));
            },
            ("@abteilung", _einstellungen.AbteilungId));
        return ergebnis;
    }

    // =================================================================
    //  4e) Fehlende Berechtigungen (= Sicht v_fehlende_berechtigung):
    //      Führerschein passt nicht zum Fahrzeug, oder eine nötige
    //      Qualifikation (z. B. Kranschein) fehlt. Ergebnis: Einsatz-ID -> Warntexte.
    //      Nur Warnung, die Zuteilung bleibt erlaubt (wie im alten Planer).
    // =================================================================
    public Dictionary<int, List<string>> LadeBerechtigungswarnungen(DateOnly von, DateOnly bis)
    {
        const string sql = """
            SELECT einsatz_id, name, fahrzeug, vorhandene_klasse, erforderliche_klasse,
                   fehlt_fahrerlaubnis, fehlende_qualifikation
            FROM v_fehlende_berechtigung
            WHERE datum BETWEEN @von AND @bis
            """;
        // 1.179: Die Teile unten holen ihre Daten unabhängig voneinander, jeder sammelt in seine
        // eigene Liste; danach wird in der alten Reihenfolge zusammengeführt.
        var ergebnis = new Dictionary<int, List<string>>();
        var von_ = Datumshilfe.FuerDatenbank(von);
        var bis_ = Datumshilfe.FuerDatenbank(bis);

        List<(int Id, string Text, bool Einmal)> Teil1()
        {
        var t = new List<(int, string, bool)>();
        Abfrage(sql, r =>
            {
                int id = Zahl(r, "einsatz_id")!.Value;
                var liste = new ListeZu(t, id);
                string name = Text(r, "name") ?? "";
                // Kurze Sätze wie im alten Planer (Wunsch Wunsch)
                if (JaNein(r, "fehlt_fahrerlaubnis"))
                    liste.Add($"Mitarbeiter {name} verfügt nicht über die Fahrerlaubnis für das Fahrzeug.");
                if (Text(r, "fehlende_qualifikation") is { } schein)
                    liste.Add(schein.EndsWith("schein", StringComparison.OrdinalIgnoreCase)
                            ? $"Mitarbeiter {name} verfügt nicht über einen {schein}."
                            : $"Mitarbeiter {name} verfügt nicht über „{schein}“.");
                if (!t.Any(x => x.Item1 == id)) t.Add((id, "", false));   // Eintrag auch ohne Text (wie vorher)
            },
            ("@von", von_), ("@bis", bis_));
        return t;
        }

        // Anhänger und Geräte am Fahrzeug: passt nicht, Führerschein/Qualifikation fehlt,
        // in Reparatur oder am selben Tag doppelt vergeben (nur Warnung, wie beim Fahrzeug)
        List<(int Id, string Text, bool Einmal)> Teil2()
        {
        var t = new List<(int, string, bool)>();
        void Dazu(int id, string text) => t.Add((id, text, true));
        // Grund/wer/Zeitraum (1.74/1.76): gewarnt wird nur an Tagen im Zeitraum
        var ausruestungAusfall = LadeAusfaelle("ausruestung").GroupBy(a => a.Bezeichnung).ToDictionary(g => g.Key, g => g.First());
        Abfrage("""
                SELECT einsatz_id, name, ausruestung, art, falsches_fahrzeug, fehlt_fahrerlaubnis,
                       fehlende_qualifikation, nicht_verfuegbar, datum
                FROM v_ausruestung_warnung
                WHERE datum BETWEEN @von AND @bis
                """,
            r =>
            {
                int id = Zahl(r, "einsatz_id")!.Value;
                string was = $"{Text(r, "art")} „{Text(r, "ausruestung")}“";
                string name = Text(r, "name") ?? "";
                if (JaNein(r, "falsches_fahrzeug")) Dazu(id, $"{was} passt laut Grunddaten nicht an dieses Fahrzeug.");
                if (JaNein(r, "fehlt_fahrerlaubnis")) Dazu(id, $"Mitarbeiter {name} hat nicht die Fahrerlaubnis für {was}.");
                if (Text(r, "fehlende_qualifikation") is { } q) Dazu(id, $"Mitarbeiter {name} verfügt nicht über „{q}“ für {was}.");
                if (JaNein(r, "nicht_verfuegbar")
                    && ausruestungAusfall.TryGetValue(Text(r, "ausruestung") ?? "", out var ausfall) && ausfall.Am(Datum(r, "datum")))
                    Dazu(id, $"{was} ist nicht verfügbar: {ausfall.Text}.");
            },
            ("@von", von_), ("@bis", bis_));
        return t;
        }
        List<(int Id, string Text, bool Einmal)> Teil3()
        {
            var t = new List<(int, string, bool)>();
            AnhaengerKlassePruefen(von, bis, (id, text) => t.Add((id, text, true)));   // PlanerDatenbank.Anhaenger.cs: B + Anhänger = BE, C = CE ...
            return t;
        }
        List<(int Id, string Text, bool Einmal)> Teil4()
        {
            var t = new List<(int, string, bool)>();
            FahrzeugNichtVerfuegbarPruefen(von, bis, (id, text) => t.Add((id, text, true)));   // PlanerDatenbank.Verfuegbar.cs (seit 1.74)
            return t;
        }
        List<(int Id, string Text, bool Einmal)> Teil5()
        {
        var t = new List<(int, string, bool)>();
        void Dazu(int id, string text) => t.Add((id, text, true));
        Abfrage("""
                SELECT ausruestung, einsatz_id_1, name_1, einsatz_id_2, name_2
                FROM v_ausruestung_doppelbelegung
                WHERE datum BETWEEN @von AND @bis
                """,
            r =>
            {
                string a = Text(r, "ausruestung") ?? "";
                Dazu(Zahl(r, "einsatz_id_1")!.Value, $"„{a}“ ist doppelt vergeben, auch bei: {Text(r, "name_2")}");
                Dazu(Zahl(r, "einsatz_id_2")!.Value, $"„{a}“ ist doppelt vergeben, auch bei: {Text(r, "name_1")}");
            },
            ("@von", von_), ("@bis", bis_));
        return t;
        }

        var teile = new Func<List<(int Id, string Text, bool Einmal)>>[] { Teil1, Teil2, Teil3, Teil4, Teil5 };
        var listen = new List<(int Id, string Text, bool Einmal)>[teile.Length];
        // 1.444: Beim Speichern (Fenster-Thread) bei SQL Server die fünf Teile gleichzeitig holen
        // (5 × ~25 ms -> ~30 ms). Läuft das hier schon in einer gleichzeitigen Ladeaufgabe
        // (_ohneLesevorgang), bleibt es nacheinander, damit sich die Aufgaben nicht stapeln.
        if (_ohneLesevorgang.Value)
            for (int i = 0; i < teile.Length; i++) listen[i] = teile[i]();
        else
            AlleAusfuehren(teile.Select((f, i) => ("Berechtigungswarnungen", (Action)(() => listen[i] = f()))).ToList());
        foreach (var (id, text, einmal) in listen.SelectMany(l => l))
        {
            if (!ergebnis.TryGetValue(id, out var liste)) ergebnis[id] = liste = new List<string>();
            if (text == "" || (einmal && liste.Contains(text))) continue;
            liste.Add(text);
        }

        // Steht schon "braucht für Fahrzeug + Anhänger „X“ die Klasse CE" da, ist die allgemeinere
        // Meldung "hat nicht die Fahrerlaubnis für Anhänger „X“" doppelt: weglassen
        foreach (var liste in ergebnis.Values)
            liste.RemoveAll(t => t.Contains("hat nicht die Fahrerlaubnis für Anhänger „")
                                 && liste.Any(u => u.Contains("Fahrzeug + Anhänger „" + t[(t.IndexOf('„') + 1)..].TrimEnd('.').TrimEnd('“') + "“")));
        return ergebnis;
    }

    /// <summary>1.179: kleine Hilfe, damit Teil 1 oben wie bisher "liste.Add(text)" schreiben kann.</summary>
    private readonly struct ListeZu(List<(int, string, bool)> ziel, int id)
    {
        public void Add(string text) => ziel.Add((id, text, false));
    }

    // =================================================================
    //  5) Bereitschaft: wer hat an welchem Tag Bereitschaft?
    //     HashSet = eine Menge ohne Doppelte; "Contains" prüft blitzschnell.
    // =================================================================
    public HashSet<(DateOnly Datum, int MitarbeiterId)> LadeBereitschaft(DateOnly von, DateOnly bis)
    {
        const string sql = """
            SELECT datum, mitarbeiter_id
            FROM bereitschaft
            WHERE datum BETWEEN @von AND @bis
            """;

        var menge = new HashSet<(DateOnly, int)>();
        Abfrage(sql, r => menge.Add((Datum(r, "datum"), Zahl(r, "mitarbeiter_id")!.Value)),
            ("@von", Datumshilfe.FuerDatenbank(von)),
            ("@bis", Datumshilfe.FuerDatenbank(bis)));
        return menge;
    }

    // =================================================================
    //  6) Feiertage und besondere Tage eines Zeitraums
    // =================================================================
    public Dictionary<DateOnly, Feiertag> LadeFeiertage(DateOnly von, DateOnly bis) =>
        GrunddatenGemerkt($"feiertage|{von}|{bis}", () => FeiertageLesen(von, bis), d => new Dictionary<DateOnly, Feiertag>(d));   // 1.251

    private Dictionary<DateOnly, Feiertag> FeiertageLesen(DateOnly von, DateOnly bis)
    {
        const string sql = """
            SELECT datum, name, ist_frei
            FROM feiertag
            WHERE datum BETWEEN @von AND @bis
            """;

        // 1.186 (Prüfbericht M2): gerechnet für jedes Jahr (Daten/Feiertagsrechnung.cs);
        // was in der Tabelle feiertag steht, gilt statt der Rechnung (Ausnahmen, zusätzliche Tage)
        var ergebnis = Feiertagsrechnung.Zeitraum(von, bis);
        Abfrage(sql, r =>
            {
                var f = new Feiertag(Datum(r, "datum"), Text(r, "name") ?? "", JaNein(r, "ist_frei"));
                ergebnis[f.Datum] = f;
            },
            ("@von", Datumshilfe.FuerDatenbank(von)),
            ("@bis", Datumshilfe.FuerDatenbank(bis)));
        return ergebnis;
    }

    /// <summary>1.240 Stresstest: Ids der Personen-Einträge in einem Zeitraum (ohne Infozeilen).</summary>
    /// <remarks>1.244: ohne Einträge, die ein Stresstest angelegt hat (Tätigkeit "Stresstest …").</remarks>
    public List<int> EinsatzIdsImZeitraum(DateOnly von, DateOnly bis)
    {
        var liste = new List<int>();
        Abfrage("""
                SELECT id FROM einsatz WHERE datum >= @von AND datum <= @bis AND mitarbeiter_id IS NOT NULL
                  AND (taetigkeit IS NULL OR taetigkeit NOT LIKE 'Stresstest %')
                """,
                r => liste.Add(Convert.ToInt32(r.GetValue(0))),
                ("@von", Datumshilfe.FuerDatenbank(von)), ("@bis", Datumshilfe.FuerDatenbank(bis)));
        return liste;
    }

    /// <summary>1.243 Stresstest: kleinste mögliche Abfrage, misst Netz + Datei öffnen.</summary>
    public void Ping() => Abfrage("SELECT 1", _ => { });

    /// <summary>
    /// 1.243 Stresstest: Zeitpunkt der letzten Änderung eines ANDEREN in einem Zeitraum
    /// (geaendert_am, Uhr des schreibenden Rechners). null = keine.
    /// </summary>
    public DateTime? LetzteFremdeAenderung(DateOnly von, DateOnly bis, int? ich)
    {
        DateTime? zeit = null;
        Abfrage("""
                SELECT MAX(geaendert_am) FROM einsatz
                WHERE datum >= @von AND datum < @bis AND (geaendert_von_id IS NULL OR geaendert_von_id <> @ich)
                """,
                r => zeit = r.IsDBNull(0) ? null : Datumshilfe.ZeitpunktAusDatenbank(r.GetValue(0)),   // 1.286: auch SQL Server (DateTime)
                ("@von", Datumshilfe.FuerDatenbank(von)), ("@bis", Datumshilfe.FuerDatenbank(bis)), ("@ich", ich ?? -1));
        return zeit;
    }

    /// <summary>1.244: Reste vom Stresstest (Tätigkeit beginnt mit "Stresstest "), ab heute.</summary>
    public List<int> StresstestReste()
    {
        var liste = new List<int>();
        Abfrage("SELECT id FROM einsatz WHERE datum >= @heute AND taetigkeit LIKE 'Stresstest %'",
                r => liste.Add(Convert.ToInt32(r.GetValue(0))),
                ("@heute", Datumshilfe.FuerDatenbank(DateOnly.FromDateTime(DateTime.Today))));
        return liste;
    }
}
