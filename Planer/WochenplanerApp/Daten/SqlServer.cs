// =====================================================================
//  SqlServer.cs – Helfer für SQL Server (1.266)
// =====================================================================
//  * Verbindungstext bauen (Server + Datenbank, Anmeldung mit Windows
//    oder seit 1.287 mit SQL-Benutzer, Kennwort nur im Speicher)
//  * Datenbank anlegen, falls es sie noch nicht gibt
//  * Skripte in Teile zerlegen ("GO"-Zeilen wie in SSMS)
//  * Umziehen: alle Daten aus einer SQLite-Datei in eine leere
//    SQL-Server-Datenbank kopieren (Ids bleiben gleich)
//
//  VBA-Vergleich: wie ein Makro, das alle Blätter einer Mappe Zeile für
//  Zeile in eine Access-Datenbank schreibt, nur viel schneller
//  (SqlBulkCopy schreibt ganze Pakete auf einmal).
// =====================================================================

using System.Data;
using System.Data.Common;
using System.Globalization;
using System.IO;
using System.Text.RegularExpressions;
using Microsoft.Data.SqlClient;
using Microsoft.Data.Sqlite;

namespace Wochenplaner.Daten;

public static class SqlServer
{
    /// <summary>
    /// Verbindungstext aus Server und Datenbank. Ohne Benutzer: Anmeldung mit dem Windows-Konto
    /// (kein Kennwort nötig). 1.287: Mit Benutzer: SQL-Server-Anmeldung (z. B. Azure SQL), das
    /// Kennwort steht NIE im Verbindungstext in der json, siehe <see cref="Kennwort"/>.
    /// TrustServerCertificate: Firmen-Server haben oft kein offizielles Zertifikat, die Verbindung
    /// ist trotzdem verschlüsselt. Azure hat ein echtes Zertifikat, dort wird es geprüft.
    /// </summary>
    public static string Verbindungstext(string server, string datenbank, string benutzer = "")
    {
        bool azure = IstAzure(server);
        var b = new SqlConnectionStringBuilder
        {
            DataSource = server.Trim(),
            InitialCatalog = datenbank.Trim(),
            TrustServerCertificate = !azure,
            ConnectTimeout = azure ? 30 : 15   // Azure-Datenbanken "schlafen" manchmal und brauchen zum Aufwachen etwas länger
        };
        if (string.IsNullOrWhiteSpace(benutzer)) b.IntegratedSecurity = true;
        else b.UserID = benutzer.Trim();
        return b.ConnectionString;
    }

    /// <summary>Server in Microsofts Cloud (Azure SQL Database)?</summary>
    public static bool IstAzure(string server) =>
        Regex.Replace(server.Trim(), "^tcp:", "", RegexOptions.IgnoreCase).Split(',')[0].EndsWith(".database.windows.net", StringComparison.OrdinalIgnoreCase);

    /// <summary>
    /// 1.287: Kennwort für die SQL-Server-Anmeldung. Steht nur im Arbeitsspeicher, solange der
    /// Planer läuft (beim Start abgefragt oder, wenn gewünscht, verschlüsselt gemerkt:
    /// <see cref="Einstellungen.SqlKennwortLaden"/>).
    /// VBA-Vergleich: eine Public-Variable im Modul, die nie in ein Blatt geschrieben wird.
    /// </summary>
    public static string? Kennwort { get; set; }

    /// <summary>Meldet sich der Verbindungstext mit Benutzer und Kennwort an (nicht mit Windows)?</summary>
    public static bool MitSqlBenutzer(string verbindungstext)
    {
        try
        {
            var b = new SqlConnectionStringBuilder(verbindungstext);
            return !b.IntegratedSecurity && b.UserID.Length > 0
                   && b.Authentication is SqlAuthenticationMethod.NotSpecified or SqlAuthenticationMethod.SqlPassword;
        }
        catch { return false; }
    }

    /// <summary>Fehlt zum Verbinden noch das Kennwort?</summary>
    public static bool BrauchtKennwort(string verbindungstext)
    {
        if (!MitSqlBenutzer(verbindungstext) || Kennwort is { Length: > 0 }) return false;
        try { return new SqlConnectionStringBuilder(verbindungstext).Password.Length == 0; }
        catch { return false; }
    }

    /// <summary>Verbindungstext zum Öffnen: mit dem Kennwort aus dem Speicher (die json bleibt ohne).</summary>
    public static string MitKennwort(string verbindungstext)
    {
        if (!MitSqlBenutzer(verbindungstext) || Kennwort is not { Length: > 0 } k) return verbindungstext;
        var b = new SqlConnectionStringBuilder(verbindungstext);
        if (b.Password.Length > 0) return verbindungstext;   // steht schon drin (z. B. Tests)
        b.Password = k;
        return b.ConnectionString;
    }

    /// <summary>Server und Datenbank aus einem Verbindungstext (für die Anzeige).</summary>
    public static (string Server, string Datenbank) ServerUndDatenbank(string verbindungstext)
    {
        var b = new SqlConnectionStringBuilder(verbindungstext);
        return (b.DataSource, b.InitialCatalog);
    }

    /// <summary>Verbindungstext ohne Kennwort (für Exportdateien: ein Kennwort gehört nie in eine weitergegebene Datei).</summary>
    public static string OhneKennwort(string verbindungstext)
    {
        try
        {
            var b = new SqlConnectionStringBuilder(verbindungstext);
            b.Remove("Password");
            return b.ConnectionString;
        }
        catch { return ""; }
    }

    /// <summary>Skript in Teile zwischen den "GO"-Zeilen zerlegen (SQL Server kennt "GO" selbst nicht, nur SSMS).</summary>
    public static IEnumerable<string> Teile(string skript) =>
        Regex.Split(skript, @"^\s*GO\s*;?\s*$", RegexOptions.Multiline | RegexOptions.IgnoreCase)
             .Where(t => Regex.IsMatch(t, @"^(?!\s*--)\s*\S", RegexOptions.Multiline));

    /// <summary>Gibt es die Datenbank aus dem Verbindungstext noch nicht, wird sie angelegt (braucht das Recht dazu).</summary>
    public static void DatenbankAnlegenFallsNoetig(string verbindungstext)
    {
        var b = new SqlConnectionStringBuilder(verbindungstext);
        string name = b.InitialCatalog;
        if (string.IsNullOrWhiteSpace(name)) throw new ArgumentException("Im Verbindungstext fehlt der Name der Datenbank (Database=...).");
        // 1.286: Azure SQL (einzelne Datenbank): Die Datenbank gibt es schon, und an "master" kommt man
        // meist gar nicht heran. Erst die Datenbank selbst versuchen; klappt das, ist nichts anzulegen.
        try { using var direkt = new SqlConnection(MitKennwort(verbindungstext)); direkt.Open(); return; }
        catch (SqlException) { /* gibt es (noch) nicht oder kein Zugriff: weiter wie bisher über master */ }
        if (!Regex.IsMatch(name, @"^[\p{L}\d_\- ]{1,100}$")) throw new ArgumentException("Ungültiger Datenbankname: " + name);
        b.InitialCatalog = "master";
        using var v = new SqlConnection(MitKennwort(b.ConnectionString));
        v.Open();
        using var c = v.CreateCommand();
        c.CommandText = "SELECT DB_ID(@n)";
        c.Parameters.AddWithValue("@n", name);
        if (c.ExecuteScalar() is not DBNull and not null) return;
        c.CommandText = $"CREATE DATABASE [{name.Replace("]", "]]")}]";
        c.CommandTimeout = 120;
        c.ExecuteNonQuery();
        SqlConnection.ClearAllPools();
    }

    /// <summary>Fehler, wenn in der Datenbank schon Tabellen stehen (wir überschreiben nie etwas).</summary>
    public static void MussLeerSein(SqlConnection v)
    {
        using var c = v.CreateCommand();
        c.CommandText = "SELECT COUNT(*) FROM sys.tables WHERE is_ms_shipped = 0";
        if (Convert.ToInt32(c.ExecuteScalar()) > 0)
            throw new InvalidOperationException($"In der Datenbank „{v.Database}“ stehen schon Tabellen. " +
                                                "Für eine neue Datenbank bitte einen neuen Namen wählen (überschrieben wird nie).");
    }

    /// <summary>
    /// 04.12.2026 (Wunsch): SQL-Server-Datenbank wieder ganz leer machen, z. B. um das Übertragen
    /// zu wiederholen. Löscht alle eigenen Tabellen, Sichten, Prozeduren und Funktionen der
    /// Datenbank, die Datenbank selbst bleibt (leer) stehen. Nicht rückgängig zu machen!
    /// Reihenfolge: erst die Verweise (Fremdschlüssel), dann Sichten, dann Tabellen.
    /// VBA-Vergleich: wie alle Blätter einer Mappe löschen, bis nur die leere Mappe übrig ist.
    /// </summary>
    public static int Leeren(string verbindungstext)
    {
        using var v = new SqlConnection(MitKennwort(verbindungstext));
        v.Open();
        int vorher;
        using (var z = v.CreateCommand())
        {
            z.CommandText = "SELECT COUNT(*) FROM sys.tables WHERE is_ms_shipped = 0";
            vorher = Convert.ToInt32(z.ExecuteScalar());
        }
        string[] schritte =
        {
            "SELECT N'ALTER TABLE ' + QUOTENAME(SCHEMA_NAME(t.schema_id)) + N'.' + QUOTENAME(t.name) + N' DROP CONSTRAINT ' + QUOTENAME(f.name) " +
            "FROM sys.foreign_keys f JOIN sys.tables t ON t.object_id = f.parent_object_id",
            "SELECT N'DROP VIEW ' + QUOTENAME(SCHEMA_NAME(schema_id)) + N'.' + QUOTENAME(name) FROM sys.views WHERE is_ms_shipped = 0",
            "SELECT N'DROP PROCEDURE ' + QUOTENAME(SCHEMA_NAME(schema_id)) + N'.' + QUOTENAME(name) FROM sys.procedures WHERE is_ms_shipped = 0",
            "SELECT N'DROP FUNCTION ' + QUOTENAME(SCHEMA_NAME(schema_id)) + N'.' + QUOTENAME(name) FROM sys.objects WHERE type IN ('FN','IF','TF') AND is_ms_shipped = 0",
            "SELECT N'DROP TABLE ' + QUOTENAME(SCHEMA_NAME(schema_id)) + N'.' + QUOTENAME(name) FROM sys.tables WHERE is_ms_shipped = 0",
        };
        using var t = v.BeginTransaction();
        foreach (var abfrage in schritte)
        {
            var befehle = new List<string>();
            using (var c = v.CreateCommand())
            {
                c.Transaction = t;
                c.CommandText = abfrage;
                using var r = c.ExecuteReader();
                while (r.Read()) befehle.Add(r.GetString(0));
            }
            foreach (var b in befehle)
            {
                using var c = v.CreateCommand();
                c.Transaction = t;
                c.CommandText = b;
                c.CommandTimeout = 120;
                c.ExecuteNonQuery();
            }
        }
        t.Commit();
        return vorher;
    }

    // =================================================================
    //  Umziehen: SQLite -> SQL Server
    // =================================================================

    /// <summary>
    /// Kopiert alle Tabellen der SQLite-Datei in eine neue, leere SQL-Server-Datenbank.
    /// Ablauf: Tabellen anlegen (wie bei einer neuen Datenbank, dann SchemaErgaenzen, damit
    /// alle Spalten der aktuellen Planer-Version da sind), alles darin wieder leeren und
    /// die Zeilen aus SQLite mit gleichen Ids hineinschreiben. Danach stimmt der SQL Server
    /// Zeile für Zeile mit der Datei überein. Die Datei selbst wird nur gelesen.
    /// Rückgabe: Zeilen je Tabelle (für die Meldung).
    /// </summary>
    public static List<(string Tabelle, int Zeilen)> Umziehen(string sqliteDatei, string verbindungstext, Action<string>? fortschritt = null)
    {
        DatenbankAnlegenFallsNoetig(verbindungstext);
        using (var leer = new SqlConnection(MitKennwort(verbindungstext)))
        {
            leer.Open();
            MussLeerSein(leer);
        }

        // 1) Tabellen anlegen und auf den Stand dieser Planer-Version bringen
        fortschritt?.Invoke("Tabellen anlegen …");
        using (var v = new SqlConnection(MitKennwort(verbindungstext)))
        {
            v.Open();
            using var t = v.BeginTransaction();
            foreach (var teil in Teile(NeueDatenbank.Skript("sqlserver_schema.sql")))
            {
                using var c = v.CreateCommand();
                c.Transaction = t;
                c.CommandText = teil;
                c.CommandTimeout = 120;
                c.ExecuteNonQuery();
            }
            t.Commit();
        }
        var ziel = new PlanerDatenbank(new Einstellungen { Datenbanktyp = "SqlServer", SqlServerVerbindung = verbindungstext, NurLesen = false, Arbeitskopie = false });
        ziel.SchemaErgaenzen();

        // 2) Zeilen kopieren
        var ergebnis = new List<(string, int)>();
        using var quelle = new SqliteConnection(new SqliteConnectionStringBuilder
        {
            DataSource = sqliteDatei, Mode = SqliteOpenMode.ReadOnly, Pooling = false
        }.ToString());
        quelle.Open();
        var quellTabellen = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        using (var c = quelle.CreateCommand())
        {
            c.CommandText = "SELECT name FROM sqlite_master WHERE type = 'table' AND name NOT LIKE 'sqlite_%'";
            using var r = c.ExecuteReader();
            while (r.Read()) quellTabellen.Add(r.GetString(0));
        }

        using var sv = new SqlConnection(MitKennwort(verbindungstext));
        sv.Open();
        using var st = sv.BeginTransaction();
        void Befehl(string sql)
        {
            using var c = sv.CreateCommand();
            c.Transaction = st;
            c.CommandText = sql;
            c.CommandTimeout = 300;
            c.ExecuteNonQuery();
        }
        var zielTabellen = new List<string>();
        using (var c = sv.CreateCommand())
        {
            c.Transaction = st;
            c.CommandText = "SELECT name FROM sys.tables WHERE is_ms_shipped = 0 ORDER BY name";
            using var r = c.ExecuteReader();
            while (r.Read()) zielTabellen.Add(r.GetString(0));
        }
        // Prüfungen und Trigger kurz aus: beim Leeren und Kopieren ist die Reihenfolge egal
        foreach (var tab in zielTabellen) { Befehl($"ALTER TABLE [{tab}] NOCHECK CONSTRAINT ALL"); Befehl($"DISABLE TRIGGER ALL ON [{tab}]"); }
        foreach (var tab in zielTabellen) Befehl($"DELETE FROM [{tab}]");   // was SchemaErgaenzen eingetragen hat

        var zuKopieren = zielTabellen.Where(quellTabellen.Contains).ToList();
        int nr = 0;
        foreach (var tab in zuKopieren)
        {
            fortschritt?.Invoke($"Tabelle {++nr} von {zuKopieren.Count}: {tab} …");
            foreach (var hinweis in TextspaltenAnpassen(quelle, sv, st, tab)) ergebnis.Add((hinweis, -1));
            ergebnis.Add((tab, TabelleKopieren(quelle, sv, st, tab)));
        }
        // Wieder einschalten (WITH NOCHECK: alte SQLite-Dateien prüften Verweise nicht immer streng)
        foreach (var tab in zielTabellen)
        {
            Befehl($"ALTER TABLE [{tab}] WITH NOCHECK CHECK CONSTRAINT ALL");
            Befehl($"ENABLE TRIGGER ALL ON [{tab}]");
            // Nächste neue Id hinter der größten kopierten (wie "Autowert" in Access weiterzählen)
            Befehl($"IF OBJECTPROPERTY(OBJECT_ID('[{tab}]'), 'TableHasIdentity') = 1 DBCC CHECKIDENT ('[{tab}]', RESEED) WITH NO_INFOMSGS");
        }
        st.Commit();
        SqlConnection.ClearAllPools();
        return ergebnis;
    }

    /// <summary>
    /// SQLite prüft die Länge von Texten nicht, SQL Server schon (NVARCHAR(50) = höchstens 50 Zeichen).
    /// Steht in der Datei ein längerer Text, wird die Spalte im SQL Server breiter gemacht,
    /// statt etwas abzuschneiden. Rückgabe: Hinweise wie "einsatz.auftrag_nr: 50 -> 300 Zeichen".
    /// </summary>
    private static List<string> TextspaltenAnpassen(SqliteConnection quelle, SqlConnection ziel, SqlTransaction t, string tabelle)
    {
        var spalten = new List<(string Name, int Laenge, bool Leer)>();
        using (var c = ziel.CreateCommand())
        {
            c.Transaction = t;
            c.CommandText = """
                SELECT c.name, c.max_length / 2, c.is_nullable FROM sys.columns c
                JOIN sys.types ty ON ty.user_type_id = c.user_type_id
                WHERE c.object_id = OBJECT_ID(@t) AND ty.name = 'nvarchar' AND c.max_length > 0
                """;
            c.Parameters.AddWithValue("@t", tabelle);
            using var r = c.ExecuteReader();
            while (r.Read()) spalten.Add((r.GetString(0), Convert.ToInt32(r.GetValue(1)), r.GetBoolean(2)));
        }
        var quellSpalten = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        using (var c = quelle.CreateCommand())
        {
            c.CommandText = $"SELECT name FROM pragma_table_info('{tabelle.Replace("'", "''")}')";
            using var r = c.ExecuteReader();
            while (r.Read()) quellSpalten.Add(r.GetString(0));
        }
        var hinweise = new List<string>();
        foreach (var (name, laenge, leer) in spalten.Where(s => quellSpalten.Contains(s.Name)))
        {
            using var c = quelle.CreateCommand();
            c.CommandText = $"SELECT MAX(LENGTH(\"{name}\")) FROM \"{tabelle}\"";
            int noetig = Convert.ToInt32(c.ExecuteScalar() is long l ? l : 0);
            if (noetig <= laenge) continue;
            int neu = Math.Min(4000, (noetig + 49) / 50 * 50 + 50);
            using var a = ziel.CreateCommand();
            a.Transaction = t;
            a.CommandText = $"ALTER TABLE [{tabelle}] ALTER COLUMN [{name}] NVARCHAR({(noetig > 4000 ? "MAX" : neu.ToString())}) {(leer ? "NULL" : "NOT NULL")}";
            a.ExecuteNonQuery();
            hinweise.Add($"{tabelle}.{name}: {laenge} -> {(noetig > 4000 ? "beliebig viele" : neu.ToString())} Zeichen (längster Text: {noetig})");
        }
        return hinweise;
    }

    /// <summary>Eine Tabelle kopieren: nur Spalten, die es auf beiden Seiten gibt; Werte in den Typ des Ziels umwandeln.</summary>
    private static int TabelleKopieren(SqliteConnection quelle, SqlConnection ziel, SqlTransaction t, string tabelle)
    {
        // Spalten und Typen des Ziels (leere Abfrage, nur der Aufbau)
        var muster = new DataTable();
        using (var c = ziel.CreateCommand())
        {
            c.Transaction = t;
            c.CommandText = $"SELECT * FROM [{tabelle}] WHERE 1 = 0";
            using var r = c.ExecuteReader();
            muster.Load(r);
        }
        var zielSpalten = muster.Columns.Cast<DataColumn>()
                                .Where(s => !s.ReadOnly || s.AutoIncrement)   // berechnete Spalten auslassen
                                .ToDictionary(s => s.ColumnName, StringComparer.OrdinalIgnoreCase);
        foreach (DataColumn s in muster.Columns) { s.ReadOnly = false; s.AllowDBNull = true; s.AutoIncrement = false; }

        using var lesen = quelle.CreateCommand();
        lesen.CommandText = $"SELECT * FROM \"{tabelle}\"";
        using var leser = lesen.ExecuteReader();
        var paare = new List<(int Quelle, DataColumn Ziel)>();
        for (int i = 0; i < leser.FieldCount; i++)
            if (zielSpalten.TryGetValue(leser.GetName(i), out var z)) paare.Add((i, z));
        if (paare.Count == 0) return 0;

        using var kopie = new SqlBulkCopy(ziel, SqlBulkCopyOptions.KeepIdentity | SqlBulkCopyOptions.KeepNulls, t)
        {
            DestinationTableName = $"[{tabelle}]", BulkCopyTimeout = 600, BatchSize = 5000
        };
        foreach (var (_, z) in paare) kopie.ColumnMappings.Add(z.ColumnName, z.ColumnName);

        int anzahl = 0;
        var paket = muster.Clone();
        while (leser.Read())
        {
            var zeile = paket.NewRow();
            foreach (var (q, z) in paare)
                zeile[z.ColumnName] = Umwandeln(leser.GetValue(q), z.DataType, tabelle, z.ColumnName);
            paket.Rows.Add(zeile);
            if (paket.Rows.Count >= 5000) { kopie.WriteToServer(paket); anzahl += paket.Rows.Count; paket.Clear(); }
        }
        if (paket.Rows.Count > 0) { kopie.WriteToServer(paket); anzahl += paket.Rows.Count; }
        return anzahl;
    }

    /// <summary>SQLite speichert Datum als Text und Ja/Nein als Zahl; SQL Server will echte Typen.</summary>
    private static object Umwandeln(object wert, Type ziel, string tabelle, string spalte)
    {
        if (wert is DBNull) return DBNull.Value;
        try
        {
            if (ziel == typeof(DateTime))
                return wert is string s
                    ? DateTime.Parse(s.Replace('T', ' '), CultureInfo.InvariantCulture, DateTimeStyles.AllowWhiteSpaces)
                    : Convert.ToDateTime(wert, CultureInfo.InvariantCulture);
            if (ziel == typeof(bool))
                return wert is string b ? b is "1" or "true" or "True" : Convert.ToInt64(wert) != 0;
            if (ziel == typeof(string)) return Convert.ToString(wert, CultureInfo.InvariantCulture) ?? "";
            if (ziel == typeof(byte[])) return wert is byte[] ? wert : System.Text.Encoding.UTF8.GetBytes(Convert.ToString(wert) ?? "");
            if (ziel == typeof(TimeSpan)) return wert is string z ? TimeSpan.Parse(z, CultureInfo.InvariantCulture) : wert;
            return Convert.ChangeType(wert, ziel, CultureInfo.InvariantCulture);
        }
        catch (Exception f)
        {
            throw new InvalidDataException($"Wert „{wert}“ in {tabelle}.{spalte} passt nicht zu SQL Server ({ziel.Name}): {f.Message}", f);
        }
    }
}
