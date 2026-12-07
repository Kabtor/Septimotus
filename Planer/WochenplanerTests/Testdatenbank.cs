// =====================================================================
//  Testdatenbank.cs – jede Testklasse arbeitet auf einer frischen KOPIE
// =====================================================================
//  Gesucht wird Datenbankmodell\SQLite\wochenplaner_test.db, ausgehend
//  vom Testordner nach oben (wie in der Zip: Wochenplaner\Planer\WochenplanerTests
//  und Wochenplaner\Datenbankmodell\SQLite). Anderer Ort: Umgebungsvariable
//  WOCHENPLANER_TESTDB auf die Datei setzen.
//  Die Kopie liegt im Temp-Ordner und wird am Ende gelöscht.
//
//  VBA-Vergleich: wie vor jedem Test "Datei speichern unter Kopie.xlsb",
//  damit ein Test nie das Original verändert.
// =====================================================================

using Wochenplaner.Daten;

namespace Wochenplaner.Tests;

public sealed class Testdatenbank : IDisposable
{
    /// <summary>Pfad der Kopie.</summary>
    public string Datei { get; }

    /// <summary>Planer-Datenbank auf der Kopie (schreiben erlaubt, Schema ergänzt).</summary>
    public PlanerDatenbank Db { get; }

    // Bekannte Personen der Testdatenbank (bei der Beispieldatenbank: "Muster E." und "Berger A.")
    public static int Steuerer { get; private set; } = 22;   // hat alle Rechte (u. a. 'urlaub')
    public static int Monteur { get; private set; } = 1;     // keine Steuerer-Rechte

    /// <summary>
    /// 1.272: Ohne eigene Testdatenbank (oder mit WOCHENPLANER_TESTDB=beispiel) laufen die Tests auf
    /// der erfundenen Beispieldatenbank (Daten/Beispieldatenbank.cs). So gehen sie auch ohne
    /// unsere echten Daten, z. B. im öffentlichen Septimotus-Ordner.
    /// </summary>
    public static bool MitBeispiel =>
        string.Equals(Environment.GetEnvironmentVariable("WOCHENPLANER_TESTDB"), "beispiel", StringComparison.OrdinalIgnoreCase)
        || OriginalOderNull() == null;

    /// <summary>
    /// Test, der Daten unserer internen Testdatenbank braucht (Feiertagstabelle, Rechte wie im
    /// Betrieb): mit der Beispieldatenbank wird er übersprungen statt rot.
    /// VBA-Vergleich: If Not EchteDaten Then Exit Sub
    /// </summary>
    public static void NurMitEchtenDaten()
    {
        if (MitBeispiel) Assert.Inconclusive("braucht die interne Testdatenbank");
    }

    /// <summary>Fester Tag für die Beispieldaten (Mittwoch), damit jeder Lauf dieselben Einträge hat.</summary>
    public static readonly DateOnly BeispielHeute = new(2026, 12, 2);

    /// <summary>
    /// 1.266: Ist die Umgebungsvariable WOCHENPLANER_SQLSERVER gesetzt (Verbindungstext zu einem
    /// SQL Server, ohne Database=), laufen alle Tests gegen SQL Server: die Kopie wird in eine
    /// frische Datenbank umgezogen (Daten/SqlServer.cs) und am Ende wieder gelöscht.
    /// </summary>
    public static string? SqlServerVorgabe => Environment.GetEnvironmentVariable("WOCHENPLANER_SQLSERVER") is { Length: > 0 } v ? v : null;

    /// <summary>Verbindungstext der SQL-Server-Testdatenbank (null = SQLite).</summary>
    public string? SqlServerVerbindung { get; }

    public Testdatenbank()
    {
        Datei = Path.Combine(Path.GetTempPath(), $"wochenplaner_test_{Guid.NewGuid():N}.db");
        if (MitBeispiel)
        {
            Beispieldatenbank.Anlegen(Datei, "testsieger", BeispielHeute);
            using var v = new Microsoft.Data.Sqlite.SqliteConnection("Data Source=" + Datei + ";Pooling=False");
            v.Open();
            int Id(string nachname)
            {
                using var b = v.CreateCommand();
                b.CommandText = "SELECT id FROM mitarbeiter WHERE nachname = @n";
                b.Parameters.AddWithValue("@n", nachname);
                return Convert.ToInt32(b.ExecuteScalar());
            }
            Steuerer = Id("Muster");
            Monteur = Id("Berger");
        }
        else
        {
            File.Copy(Original(), Datei);
            Steuerer = 22;
            Monteur = 1;
        }
        if (SqlServerVorgabe is { } server)
        {
            // Erst die SQLite-Kopie auf den aktuellen Stand bringen, dann umziehen
            new PlanerDatenbank(new Einstellungen { SqliteDatei = Datei, Ordner = Path.GetTempPath(), NurLesen = false, Arbeitskopie = false })
                .SchemaErgaenzen();
            Microsoft.Data.Sqlite.SqliteConnection.ClearAllPools();
            SqlServerVerbindung = new Microsoft.Data.SqlClient.SqlConnectionStringBuilder(server)
                { InitialCatalog = $"wp_test_{Guid.NewGuid():N}" }.ConnectionString;
            SqlServer.Umziehen(Datei, SqlServerVerbindung);
        }
        Db = Oeffnen();
        Db.SchemaErgaenzen();
    }

    /// <summary>Zweite Verbindung auf dieselbe Kopie (wie ein zweiter Steuerer an einem anderen Rechner).</summary>
    public PlanerDatenbank Oeffnen() => SqlServerVerbindung is { } sql
        ? new(new Einstellungen { Datenbanktyp = "SqlServer", SqlServerVerbindung = sql, Ordner = Path.GetTempPath(), NurLesen = false, Arbeitskopie = false })
        : new(new Einstellungen { SqliteDatei = Datei, Ordner = Path.GetTempPath(), NurLesen = false, Arbeitskopie = false });

    /// <summary>Reines SQL an der Planer-Klasse vorbei (wie ein anderes Programm), auf SQLite oder SQL Server.</summary>
    public void Sql(string sql, params (string Name, object Wert)[] parameter) => Wert(sql, parameter, nurAusfuehren: true);

    /// <summary>Wie Sql, liefert aber den ersten Wert der ersten Zeile (z. B. für SELECT COUNT(*)).</summary>
    public object? Wert(string sql, params (string Name, object Wert)[] parameter) => Wert(sql, parameter, nurAusfuehren: false);

    private object? Wert(string sql, (string Name, object Wert)[] parameter, bool nurAusfuehren)
    {
        System.Data.Common.DbConnection v = SqlServerVerbindung is { } s
            ? new Microsoft.Data.SqlClient.SqlConnection(s)
            : new Microsoft.Data.Sqlite.SqliteConnection("Data Source=" + Datei + ";Pooling=False");
        using (v)
        {
            v.Open();
            if (v is Microsoft.Data.Sqlite.SqliteConnection)
            {
                // Wie der Planer selbst (PlanerDatenbank.VerbindungOeffnen): Journal-Datei behalten statt
                // löschen. Unter Windows scheitert das Löschen sonst mit "disk I/O error", solange der
                // Planer im selben Test die Datei noch offen hat (aufgefallen beim Testlauf auf GitHub).
                using var j = v.CreateCommand();
                j.CommandText = "PRAGMA journal_mode = PERSIST";
                j.ExecuteNonQuery();
            }
            using var b = v.CreateCommand();
            b.CommandText = sql;
            foreach (var (n, w) in parameter)
            {
                var p = b.CreateParameter();
                p.ParameterName = n;
                p.Value = w;
                b.Parameters.Add(p);
            }
            if (nurAusfuehren) { b.ExecuteNonQuery(); return null; }
            var ergebnis = b.ExecuteScalar();
            return ergebnis is DBNull ? null : ergebnis;
        }
    }

    /// <summary>1.470: alle Zeilen einer Abfrage als Text (Spalten mit | getrennt), z. B. um zwei Stände zu vergleichen.</summary>
    public List<string> Zeilen(string sql)
    {
        System.Data.Common.DbConnection v = SqlServerVerbindung is { } s
            ? new Microsoft.Data.SqlClient.SqlConnection(s)
            : new Microsoft.Data.Sqlite.SqliteConnection("Data Source=" + Datei + ";Pooling=False");
        using (v)
        {
            v.Open();
            using var b = v.CreateCommand();
            b.CommandText = sql;
            using var r = b.ExecuteReader();
            var liste = new List<string>();
            while (r.Read())
                liste.Add(string.Join("|", Enumerable.Range(0, r.FieldCount).Select(i =>
                    r.IsDBNull(i) ? "" : r.GetValue(i) is DateTime d ? d.ToString("yyyy-MM-dd") : Convert.ToString(r.GetValue(i), System.Globalization.CultureInfo.InvariantCulture))));
            return liste;
        }
    }

    /// <summary>SQL-Server-Testdatenbank löschen.</summary>
    public static void SqlServerLoeschen(string verbindung)
    {
        Microsoft.Data.SqlClient.SqlConnection.ClearAllPools();
        var b = new Microsoft.Data.SqlClient.SqlConnectionStringBuilder(verbindung);
        string name = b.InitialCatalog;
        b.InitialCatalog = "master";
        using var v = new Microsoft.Data.SqlClient.SqlConnection(b.ConnectionString);
        v.Open();
        using var c = v.CreateCommand();
        c.CommandText = $"IF DB_ID('{name}') IS NOT NULL BEGIN ALTER DATABASE [{name}] SET SINGLE_USER WITH ROLLBACK IMMEDIATE; DROP DATABASE [{name}]; END";
        c.ExecuteNonQuery();
    }

    public static string Original() => OriginalOderNull() ?? throw new FileNotFoundException("Testdatenbank nicht gefunden. Erwartet: Datenbankmodell\\SQLite\\wochenplaner_test.db " +
                                        "über dem Testordner, oder Umgebungsvariable WOCHENPLANER_TESTDB.");

    private static string? OriginalOderNull()
    {
        string? vorgabe = Environment.GetEnvironmentVariable("WOCHENPLANER_TESTDB");
        if (string.Equals(vorgabe, "beispiel", StringComparison.OrdinalIgnoreCase)) return null;
        if (!string.IsNullOrEmpty(vorgabe)) return vorgabe;
        for (var ordner = new DirectoryInfo(AppContext.BaseDirectory); ordner != null; ordner = ordner.Parent)
        {
            string pfad = Path.Combine(ordner.FullName, "Datenbankmodell", "SQLite", "wochenplaner_test.db");
            if (File.Exists(pfad)) return pfad;
        }
        return null;
    }

    public void Dispose()
    {
        Microsoft.Data.Sqlite.SqliteConnection.ClearAllPools();   // sonst ist die Datei unter Windows noch gesperrt
        if (SqlServerVerbindung != null) try { SqlServerLoeschen(SqlServerVerbindung); } catch { /* Testserver räumt man notfalls von Hand auf */ }
        try { File.Delete(Datei); File.Delete(Datei + "-wal"); File.Delete(Datei + "-shm"); File.Delete(Path.ChangeExtension(Datei, null) + "_anwesend.db"); } catch { /* Temp räumt Windows auf */ }
    }
}
