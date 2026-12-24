// =====================================================================
//  OfflineKopie.cs – die Datenbank zusätzlich auf diesem Rechner (1.327)
// =====================================================================
//  Wunsch (Anwender 04.12.2026): "Es wäre gut, wenn die DB immer auch
//  lokal gesichert wird. Ist das Netz weg, kann ich immer noch alles
//  lesen. Unten sollte eine deutliche Warnung mit dem Stand stehen."
//
//  So geht's:
//   * Der Planer schreibt im Hintergrund regelmäßig eine Kopie der ganzen
//     Datenbank nach %LOCALAPPDATA%\Wochenplaner\Offline\wochenplaner_offline.db.
//     Daneben steht in "wochenplaner_offline.stand", wann und von wo.
//   * Quelle SQLite (lokal oder Netzlaufwerk): SQLite kopiert sich selbst
//     (Backup-Funktion, auch während andere darin arbeiten).
//   * Quelle SQL Server / Azure: eine leere SQLite-Datei mit dem Aufbau
//     des Planers anlegen und alle Tabellen Zeile für Zeile hineinkopieren
//     (das Gegenstück zu "SQLite -> SQL Server übertragen" in SqlServer.cs).
//   * Erst unter einem Zwischennamen bauen, dann austauschen: bricht etwas
//     ab (Netz weg mitten im Kopieren), bleibt die alte Kopie heil.
//   * Ist die Datenbank beim Start nicht erreichbar, öffnet der Planer die
//     Kopie NUR ZUM LESEN und zeigt unten eine rote Warnung mit dem Stand.
//
//  VBA-Vergleich: wie "Speichern unter" einer Sicherungskopie auf C:, die
//  man öffnet, wenn das Netzlaufwerk weg ist – schreibgeschützt.
// =====================================================================

using System.Data.Common;
using System.Globalization;
using System.IO;
using Microsoft.Data.Sqlite;

namespace Wochenplaner.Daten;

public static class OfflineKopie
{
    /// <summary>Ordner der Kopie (nur dieser Windows-Benutzer kann hinein).</summary>
    public static string Ordner { get; set; } =
        Path.Combine(Fehlerprotokoll.Ordner, "Offline");

    public static string Datei => Path.Combine(Ordner, "wochenplaner_offline.db");
    private static string StandDatei => Path.Combine(Ordner, "wochenplaner_offline.stand");
    /// <summary>1.465: Gibt es diese Datei, ist in der Kopie Urlaub/Krank schon zu "Abwesend" abgedeckt.</summary>
    private static string AbgedecktDatei => Path.Combine(Ordner, "wochenplaner_offline.abgedeckt");
    /// <summary>1.465: Ist die vorhandene Kopie abgedeckt (ohne Urlaub/Krank)?</summary>
    public static bool Abgedeckt => File.Exists(AbgedecktDatei);

    /// <summary>Gibt es eine Kopie?</summary>
    public static bool Vorhanden => File.Exists(Datei);

    /// <summary>Wann die Kopie gemacht wurde und von welcher Datenbank (null = keine Kopie).</summary>
    public static (DateTime Stand, string Quelle)? Stand()
    {
        try
        {
            if (!Vorhanden || !File.Exists(StandDatei)) return null;
            var teile = File.ReadAllText(StandDatei).Split('|', 2);
            if (!DateTime.TryParseExact(teile[0].Trim(), "yyyy-MM-dd HH:mm:ss", CultureInfo.InvariantCulture, DateTimeStyles.None, out var zeit))
                return null;
            return (zeit, teile.Length > 1 ? teile[1].Trim() : "");
        }
        catch (Exception) { return null; }
    }

    /// <summary>
    /// Einstellungen, mit denen der Planer die Kopie öffnet: SQLite, nur lesen, ohne Arbeitskopie.
    /// Die übrigen Werte (Benutzer, Abteilung, Bedienungshilfen ...) bleiben wie sie sind.
    /// Die json wird dabei NICHT geändert (gilt nur bis zum Schließen).
    /// </summary>
    public static void Umstellen(Einstellungen e)
    {
        e.Datenbanktyp = "SQLite";
        e.SqliteDatei = Datei;            // voller Pfad: Path.Combine(Ordner, voller Pfad) = voller Pfad
        e.Testdatenbank = false;
        e.TestdatenbankAusgesetzt = true;
        e.NurLesen = true;
        e.Arbeitskopie = false;
        e.OfflineGeoeffnet = true;
    }

    /// <summary>true = in diesem Programmlauf wird die Offline-Kopie benutzt (Entscheidung beim Start, gilt für alle Fenster).</summary>
    public static bool Modus { get; set; }

    /// <summary>
    /// Ist die eingestellte Datenbank von hier aus erreichbar? Schnelle Prüfung OHNE Anmeldung:
    ///  * SQL Server/Azure: kommt eine Verbindung zum Server-Anschluss (Port, meist 1433) zustande?
    ///  * SQLite: gibt es den Ordner der Datei (Netzlaufwerk da)?
    /// Höchstens etwa 8 Sekunden. null = kann man so nicht prüfen (z. B. benannte SQL-Instanz):
    /// dann normal starten wie bisher.
    /// VBA-Vergleich: wie Dir("S:\Ordner", vbDirectory) mit Zeitlimit, bevor man die Mappe öffnet.
    /// </summary>
    public static bool? Erreichbar(Einstellungen e)
    {
        try
        {
            if (e.Datenbanktyp.Equals("SqlServer", StringComparison.OrdinalIgnoreCase))
            {
                if (ServerUndAnschluss(e.SqlServerVerbindung) is not var (server, anschluss)) return null;
                using var tcp = new System.Net.Sockets.TcpClient();
                return tcp.ConnectAsync(server, anschluss).Wait(TimeSpan.FromSeconds(8)) && tcp.Connected;
            }
            string datei = e.SqliteDateiImBetrieb();
            string ordner = Path.GetDirectoryName(datei) ?? "";
            var probe = Task.Run(() => Directory.Exists(ordner));
            return probe.Wait(TimeSpan.FromSeconds(8)) && probe.Result;
        }
        catch (Exception) { return false; }
    }

    /// <summary>Server und Anschluss aus dem Verbindungstext ("tcp:x.database.windows.net,1433"). null bei benannter Instanz.</summary>
    public static (string Server, int Anschluss)? ServerUndAnschluss(string verbindungstext)
    {
        string quelle;
        try { quelle = new Microsoft.Data.SqlClient.SqlConnectionStringBuilder(verbindungstext).DataSource ?? ""; }
        catch (Exception) { return null; }
        quelle = quelle.Trim();
        if (quelle.StartsWith("tcp:", StringComparison.OrdinalIgnoreCase)) quelle = quelle[4..];
        if (quelle.Length == 0 || quelle.StartsWith("np:", StringComparison.OrdinalIgnoreCase)) return null;
        int anschluss = 1433;
        int komma = quelle.LastIndexOf(',');
        if (komma >= 0)
        {
            if (!int.TryParse(quelle[(komma + 1)..].Trim(), out anschluss)) return null;
            quelle = quelle[..komma].Trim();
        }
        else if (quelle.Contains('\\')) return null;   // benannte Instanz: Anschluss unbekannt
        if (quelle is "." or "(local)") quelle = "localhost";
        return (quelle, anschluss);
    }

    private static readonly object Sperre = new();

    /// <summary>
    /// Kopie neu schreiben (läuft im Hintergrund, nie im Fenster-Thread aufrufen).
    /// Rückgabe: Anzahl kopierter Zeilen (SQL Server) bzw. -1 (SQLite als Ganzes kopiert).
    /// </summary>
    /// <param name="mitUrlaub">1.465: false = Urlaub/Krank schon in der Datei zu "Abwesend" machen (wer kein Recht "urlaub" hat).</param>
    /// <param name="ich">Der angemeldete Mitarbeiter (seine eigenen Urlaubsanträge bleiben in der Kopie).</param>
    public static int Erstellen(PlanerDatenbank quelle, bool mitUrlaub = true, int? ich = null)
    {
        var e = quelle.Einstellungen;
        if (e.OfflineGeoeffnet) return 0;   // die Kopie nie aus sich selbst erneuern
        lock (Sperre)
        {
            Directory.CreateDirectory(Ordner);
            string zwischen = Datei + ".neu";
            if (File.Exists(zwischen)) File.Delete(zwischen);
            int zeilen;
            try
            {
                zeilen = e.Datenbanktyp.Equals("SqlServer", StringComparison.OrdinalIgnoreCase)
                    ? AusSqlServer(e, zwischen)
                    : AusSqlite(e.SqliteDateiImBetrieb(), zwischen);
                if (!mitUrlaub) UrlaubAbdecken(zwischen, ich);
                SqliteConnection.ClearAllPools();
                File.Move(zwischen, Datei, overwrite: true);
                if (mitUrlaub) File.Delete(AbgedecktDatei); else File.WriteAllText(AbgedecktDatei, "");
                File.WriteAllText(StandDatei, DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss", CultureInfo.InvariantCulture) + "|" + quelle.Beschreibung);
            }
            finally
            {
                try { if (File.Exists(zwischen)) File.Delete(zwischen); } catch (Exception f) { Fehlerprotokoll.Schreiben(f); }
            }
            return zeilen;
        }
    }

    /// <summary>
    /// 1.465 (Anwender 07.12.2026: die Offline-Kopie bekommt jeder, mit denselben Rechten wie online).
    /// Für alle ohne Recht "urlaub" wird die Kopie vorher abgedeckt, damit Urlaub/Krank auch mit einem
    /// SQLite-Werkzeug nicht in der Datei zu lesen sind:
    ///   * Einträge mit Urlaub/Krank (org.nur_steuerer = 1) bekommen die Org "Abwesend", ohne Formatierung,
    ///   * beantragter Urlaub anderer verschwindet, Urlaubsanträge anderer ebenso,
    ///   * der Änderungsverlauf fällt weg (dort stünde "Krank" als alter Wert),
    ///   * danach VACUUM, damit nichts davon in freien Seiten der Datei übrig bleibt.
    /// VBA-Vergleich: vor dem Verschicken einer Excel-Kopie die vertraulichen Spalten überschreiben und
    /// "Speichern unter" (statt nur ausblenden).
    /// </summary>
    internal static void UrlaubAbdecken(string datei, int? ich)
    {
        using var v = new SqliteConnection(new SqliteConnectionStringBuilder
            { DataSource = datei, Mode = SqliteOpenMode.ReadWrite, Pooling = false }.ToString());
        v.Open();
        void Befehl(string sql)
        {
            using var c = v.CreateCommand();
            c.CommandText = sql;
            c.Parameters.AddWithValue("@ich", (object?)ich ?? DBNull.Value);
            c.ExecuteNonQuery();
        }
        bool Gibt(string tabelle)
        {
            using var c = v.CreateCommand();
            c.CommandText = "SELECT COUNT(*) FROM sqlite_master WHERE type = 'table' AND name = @t";
            c.Parameters.AddWithValue("@t", tabelle);
            return Convert.ToInt64(c.ExecuteScalar()) > 0;
        }
        Befehl("PRAGMA secure_delete = ON");
        using (var t = v.BeginTransaction())
        {
            if (Gibt("urlaubsantrag"))
            {
                const string fremdBeantragt = "SELECT id FROM urlaubsantrag WHERE status = 'beantragt' AND mitarbeiter_id IS NOT @ich";
                Befehl($"DELETE FROM einsatz_format WHERE einsatz_id IN (SELECT id FROM einsatz WHERE urlaubsantrag_id IN ({fremdBeantragt}))");
                Befehl($"DELETE FROM einsatz_ausruestung WHERE einsatz_id IN (SELECT id FROM einsatz WHERE urlaubsantrag_id IN ({fremdBeantragt}))");
                Befehl($"DELETE FROM einsatz WHERE urlaubsantrag_id IN ({fremdBeantragt})");
                Befehl("UPDATE einsatz SET urlaubsantrag_id = NULL WHERE urlaubsantrag_id IN (SELECT id FROM urlaubsantrag WHERE mitarbeiter_id IS NOT @ich)");
                Befehl("DELETE FROM urlaubsantrag WHERE mitarbeiter_id IS NOT @ich");
            }
            const string geheim = "SELECT id FROM org WHERE nur_steuerer = 1";
            const string abwesend = "(SELECT MIN(id) FROM org WHERE ist_abwesend = 1 AND nur_steuerer = 0)";
            Befehl($"DELETE FROM einsatz_format WHERE einsatz_id IN (SELECT id FROM einsatz WHERE org_id IN ({geheim}))");
            Befehl($"UPDATE einsatz SET org_id = {abwesend} WHERE org_id IN ({geheim})");
            if (Gibt("serientermin")) Befehl($"UPDATE serientermin SET org_id = {abwesend} WHERE org_id IN ({geheim})");
            if (Gibt("einsatz_verlauf")) Befehl("DELETE FROM einsatz_verlauf");
            if (Gibt("uebernahme_zuordnung")) Befehl("DELETE FROM uebernahme_zuordnung");   // 1.478: unterwegs unnötig
            t.Commit();
        }
        Befehl("VACUUM");
    }

    /// <summary>SQLite: die Datei kopiert sich selbst (Backup-Funktion von SQLite, sicher auch während andere schreiben).</summary>
    private static int AusSqlite(string quellDatei, string ziel)
    {
        using var q = new SqliteConnection(new SqliteConnectionStringBuilder
            { DataSource = quellDatei, Mode = SqliteOpenMode.ReadOnly, Pooling = false }.ToString());
        using var z = new SqliteConnection(new SqliteConnectionStringBuilder
            { DataSource = ziel, Mode = SqliteOpenMode.ReadWriteCreate, Pooling = false }.ToString());
        q.Open();
        z.Open();
        q.BackupDatabase(z);
        return -1;
    }

    /// <summary>
    /// SQL Server / Azure: leere SQLite-Datei mit dem Aufbau dieser Planer-Version anlegen,
    /// dann jede Tabelle, die es auf beiden Seiten gibt, mit gleichen Ids hineinkopieren.
    /// Datum wird wie in SQLite üblich zu Text ('JJJJ-MM-TT' bzw. 'JJJJ-MM-TT hh:mm:ss'), Ja/Nein zu 1/0.
    /// </summary>
    private static int AusSqlServer(Einstellungen e, string ziel, bool triggerBehalten = false)
    {
        // 1) Aufbau: wie eine neue Datenbank, dann auf den Stand dieser Programmversion bringen
        using (var z = new SqliteConnection(new SqliteConnectionStringBuilder
                   { DataSource = ziel, Mode = SqliteOpenMode.ReadWriteCreate, Pooling = false }.ToString()))
        {
            z.Open();
            using var c = z.CreateCommand();
            c.CommandText = NeueDatenbank.Skript("sqlite_schema.sql");
            c.ExecuteNonQuery();
        }
        new PlanerDatenbank(new Einstellungen { Datenbanktyp = "SQLite", SqliteDatei = ziel, NurLesen = false, Arbeitskopie = false })
            .SchemaErgaenzen();
        SqliteConnection.ClearAllPools();

        // 2) Zeilen kopieren
        using var sq = new Microsoft.Data.SqlClient.SqlConnection(SqlServer.MitKennwort(e.SqlServerVerbindung));
        sq.Open();
        using var zv = new SqliteConnection(new SqliteConnectionStringBuilder
            { DataSource = ziel, Mode = SqliteOpenMode.ReadWrite, Pooling = false }.ToString());
        zv.Open();
        void Befehl(string sql) { using var c = zv.CreateCommand(); c.CommandText = sql; c.ExecuteNonQuery(); }

        // Die Kopie wird nur gelesen: Trigger (Zähler, Löschschutz) braucht sie nicht, sie würden
        // beim Hineinkopieren nur die Zähler verstellen. Verweise erst nach dem Kopieren gültig.
        var trigger = new List<string>();
        using (var c = zv.CreateCommand())
        {
            c.CommandText = "SELECT name FROM sqlite_master WHERE type = 'trigger'";
            using var r = c.ExecuteReader();
            while (r.Read()) trigger.Add(r.GetString(0));
        }
        // 1.671 (Testmodus): wer in der Kopie schreibt, braucht die Trigger danach wieder
        var triggerSql = new List<string>();
        if (triggerBehalten)
            using (var c = zv.CreateCommand())
            {
                c.CommandText = "SELECT sql FROM sqlite_master WHERE type = 'trigger' AND sql IS NOT NULL";
                using var r = c.ExecuteReader();
                while (r.Read()) triggerSql.Add(r.GetString(0));
            }
        foreach (var t in trigger) Befehl($"DROP TRIGGER IF EXISTS \"{t}\"");
        Befehl("PRAGMA foreign_keys = OFF");

        var zielTabellen = new List<string>();
        using (var c = zv.CreateCommand())
        {
            c.CommandText = "SELECT name FROM sqlite_master WHERE type = 'table' AND name NOT LIKE 'sqlite_%' ORDER BY name";
            using var r = c.ExecuteReader();
            while (r.Read()) zielTabellen.Add(r.GetString(0));
        }
        var quellTabellen = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        using (var c = sq.CreateCommand())
        {
            c.CommandText = "SELECT name FROM sys.tables WHERE is_ms_shipped = 0";
            using var r = c.ExecuteReader();
            while (r.Read()) quellTabellen.Add(r.GetString(0));
        }

        int summe = 0;
        using var t2 = zv.BeginTransaction();
        foreach (var tab in zielTabellen)
        {
            using (var d = zv.CreateCommand()) { d.Transaction = t2; d.CommandText = $"DELETE FROM \"{tab}\""; d.ExecuteNonQuery(); }
            if (quellTabellen.Contains(tab)) summe += TabelleKopieren(sq, zv, t2, tab);
        }
        t2.Commit();
        foreach (var sql in triggerSql) Befehl(sql);
        return summe;
    }

    /// <summary>
    /// 1.671 (Testmodus, Anwender 24.12.2026): eine beschreibbare Kopie der Datenbank in eine eigene Datei
    /// (z. B. zum Ausprobieren mit einem anderen Datum). Anders als die Offline-Kopie bleiben die Trigger
    /// erhalten, und Urlaub wird nicht abgedeckt (nur Administratoren kommen an den Testmodus).
    /// Läuft im Hintergrund. Rückgabe: Anzahl kopierter Zeilen (SQL Server) bzw. -1 (SQLite als Ganzes).
    /// VBA-Vergleich: ThisWorkbook.SaveCopyAs, dann die Kopie öffnen.
    /// </summary>
    public static int KopieNach(PlanerDatenbank quelle, string ziel)
    {
        var e = quelle.Einstellungen;
        Directory.CreateDirectory(Path.GetDirectoryName(ziel)!);
        SqliteConnection.ClearAllPools();
        foreach (var alt in new[] { ziel, ziel + "-wal", ziel + "-shm", ziel + "-journal" })
            if (File.Exists(alt)) File.Delete(alt);
        int zeilen = e.Datenbanktyp.Equals("SqlServer", StringComparison.OrdinalIgnoreCase)
            ? AusSqlServer(e, ziel, triggerBehalten: true)
            : AusSqlite(e.SqliteDateiImBetrieb(), ziel);
        SqliteConnection.ClearAllPools();
        return zeilen;
    }

    private static int TabelleKopieren(Microsoft.Data.SqlClient.SqlConnection quelle, SqliteConnection ziel, SqliteTransaction t, string tabelle)
    {
        // Spalten des Ziels
        var zielSpalten = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        using (var c = ziel.CreateCommand())
        {
            c.Transaction = t;
            c.CommandText = $"SELECT name FROM pragma_table_info('{tabelle.Replace("'", "''")}')";
            using var r = c.ExecuteReader();
            while (r.Read()) zielSpalten.Add(r.GetString(0));
        }

        using var lesen = quelle.CreateCommand();
        lesen.CommandText = $"SELECT * FROM [{tabelle}]";
        lesen.CommandTimeout = 300;
        using var leser = lesen.ExecuteReader();
        var paare = new List<(int Index, string Name, string Typ)>();
        for (int i = 0; i < leser.FieldCount; i++)
            if (zielSpalten.Contains(leser.GetName(i))) paare.Add((i, leser.GetName(i), leser.GetDataTypeName(i).ToLowerInvariant()));
        if (paare.Count == 0) return 0;

        using var schreiben = ziel.CreateCommand();
        schreiben.Transaction = t;
        schreiben.CommandText = $"INSERT INTO \"{tabelle}\" ({string.Join(", ", paare.Select(p => "\"" + p.Name + "\""))}) " +
                                $"VALUES ({string.Join(", ", paare.Select((_, i) => "@p" + i))})";
        var parameter = paare.Select((_, i) => schreiben.Parameters.Add(new SqliteParameter("@p" + i, null))).ToList();

        int anzahl = 0;
        while (leser.Read())
        {
            for (int i = 0; i < paare.Count; i++)
                parameter[i].Value = NachSqlite(leser.GetValue(paare[i].Index), paare[i].Typ);
            schreiben.ExecuteNonQuery();
            anzahl++;
        }
        return anzahl;
    }

    /// <summary>Wert aus SQL Server so umwandeln, wie der Planer ihn in SQLite speichert.</summary>
    public static object NachSqlite(object wert, string sqlTyp)
    {
        return wert switch
        {
            DBNull => DBNull.Value,
            DateTime d when sqlTyp == "date" => d.ToString("yyyy-MM-dd", CultureInfo.InvariantCulture),
            DateTime d => d.ToString("yyyy-MM-dd HH:mm:ss", CultureInfo.InvariantCulture),
            DateTimeOffset o => o.LocalDateTime.ToString("yyyy-MM-dd HH:mm:ss", CultureInfo.InvariantCulture),
            DateOnly d => d.ToString("yyyy-MM-dd", CultureInfo.InvariantCulture),
            TimeSpan z => z.ToString(@"hh\:mm\:ss", CultureInfo.InvariantCulture),
            TimeOnly z => z.ToString("HH:mm:ss", CultureInfo.InvariantCulture),
            bool b => b ? 1 : 0,
            decimal m => (double)m,
            Guid g => g.ToString(),
            _ => wert
        };
    }
}
