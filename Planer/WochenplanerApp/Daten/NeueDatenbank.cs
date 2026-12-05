// =====================================================================
//  NeueDatenbank.cs – eine leere Datenbank anlegen (1.265)
// =====================================================================
//  Für das Startfenster: "Neue Datenbank" legt mit einem Klick eine
//  SQLite-Datei an, in der alle Tabellen stehen (Daten/Schema/
//  sqlite_schema.sql) und das Nötigste (sqlite_leer.sql: Rechte, Rollen,
//  ein paar Org-Werte). Dazu kommen aus dem Startfenster:
//    * die Abteilung und ein erster Standort (mit eigener Plangruppe)
//    * der erste Benutzer: wer die Datenbank anlegt, wird Steuerer
//      (angemeldet über die Windows-Kennung). Ohne ihn könnte niemand
//      Mitarbeiter eintragen.
//  Die beiden .sql-Dateien sind in das Programm eingebaut
//  (EmbeddedResource), liegen also nicht lose herum.
//
//  VBA-Vergleich: wie eine leere Vorlage (.xltx), aus der man eine neue
//  Arbeitsmappe macht und als Erstes seinen Namen einträgt.
// =====================================================================

using System.Data.Common;
using System.IO;
using System.Reflection;
using Microsoft.Data.Sqlite;

namespace Wochenplaner.Daten;

/// <summary>Was das Startfenster für eine neue Datenbank abfragt.</summary>
public sealed record NeueDatenbankAngaben(string Abteilung, string Standort, string Vorname, string Nachname, string WindowsBenutzer);

public static class NeueDatenbank
{
    /// <summary>Text einer eingebauten .sql-Datei (Daten/Schema/...).</summary>
    public static string Skript(string name)
    {
        var assembly = typeof(NeueDatenbank).Assembly;
        string? voll = assembly.GetManifestResourceNames().FirstOrDefault(n => n.EndsWith(name, StringComparison.OrdinalIgnoreCase))
                       ?? throw new FileNotFoundException("Im Programm fehlt die Datei " + name);
        using var strom = assembly.GetManifestResourceStream(voll)!;
        using var leser = new StreamReader(strom);
        return leser.ReadToEnd();
    }

    /// <summary>Anzeigename wie im Plan üblich: "Nachname V." (ohne Vorname nur der Nachname).</summary>
    public static string Anzeigename(string vorname, string nachname)
    {
        string v = vorname.Trim(), n = nachname.Trim();
        return v.Length == 0 ? n : $"{n} {char.ToUpper(v[0])}.";
    }

    /// <summary>
    /// Legt die Datei an. Gibt es sie schon, kommt ein Fehler (nie überschreiben).
    /// Erst unter einem Zwischennamen bauen, dann umbenennen: bricht etwas ab,
    /// bleibt keine halbe Datenbank liegen.
    /// </summary>
    public static void Anlegen(string datei, NeueDatenbankAngaben a)
    {
        if (File.Exists(datei)) throw new IOException("Diese Datei gibt es schon:\n" + datei);
        if (string.IsNullOrWhiteSpace(a.Nachname)) throw new ArgumentException("Bitte einen Nachnamen angeben.");
        string ordner = Path.GetDirectoryName(Path.GetFullPath(datei)) ?? throw new IOException("Ungültiger Pfad: " + datei);
        Directory.CreateDirectory(ordner);
        string zwischen = datei + ".neu";
        if (File.Exists(zwischen)) File.Delete(zwischen);

        try
        {
            // Pooling = false: Die Datei ist nach dem Using wirklich zu (sonst klappt das Umbenennen nicht)
            using (var v = new SqliteConnection(new SqliteConnectionStringBuilder
                   { DataSource = zwischen, Mode = SqliteOpenMode.ReadWriteCreate, Pooling = false }.ToString()))
            {
                v.Open();
                using var t = v.BeginTransaction();
                Befuellen(v, t, sqlServer: false, a);
                t.Commit();
            }
            File.Move(zwischen, datei);
        }
        finally
        {
            try { if (File.Exists(zwischen)) File.Delete(zwischen); } catch (Exception f) { Fehlerprotokoll.Schreiben(f); }
        }
    }

    /// <summary>
    /// 1.266: Dasselbe auf einem SQL Server. Gibt es die Datenbank noch nicht, wird sie angelegt
    /// (dafür braucht man auf dem Server das Recht dazu, sonst legt sie die IT an).
    /// Stehen schon Tabellen darin, kommt ein Fehler (nie etwas überschreiben).
    /// Alles in einer Transaktion: bricht etwas ab, bleibt die Datenbank leer.
    /// </summary>
    public static void AnlegenSqlServer(string verbindungstext, NeueDatenbankAngaben a)
    {
        if (string.IsNullOrWhiteSpace(a.Nachname)) throw new ArgumentException("Bitte einen Nachnamen angeben.");
        SqlServer.DatenbankAnlegenFallsNoetig(verbindungstext);
        using var v = new Microsoft.Data.SqlClient.SqlConnection(SqlServer.MitKennwort(verbindungstext));
        v.Open();
        SqlServer.MussLeerSein(v);
        using var t = v.BeginTransaction();
        Befuellen(v, t, sqlServer: true, a);
        t.Commit();
    }

    /// <summary>Tabellen, Grundwerte, Abteilung, Standort und ersten Benutzer eintragen (für beide Datenbankarten).</summary>
    private static void Befuellen(DbConnection v, DbTransaction t, bool sqlServer, NeueDatenbankAngaben a)
    {
        void Ausfuehren(string sql, params (string Name, object? Wert)[] parameter)
        {
            using var b = v.CreateCommand();
            b.Transaction = t;
            b.CommandText = sql;
            b.CommandTimeout = 120;
            foreach (var (name, wert) in parameter)
            {
                var p = b.CreateParameter();
                p.ParameterName = name;
                p.Value = wert ?? DBNull.Value;
                b.Parameters.Add(p);
            }
            b.ExecuteNonQuery();
        }
        // Neue Zeile eintragen und ihre Nummer (id) zurückgeben.
        // SQLite: last_insert_rowid(), SQL Server: SCOPE_IDENTITY() (muss im selben Befehl stehen)
        long Einfuegen(string sql, params (string Name, object? Wert)[] parameter)
        {
            using var b = v.CreateCommand();
            b.Transaction = t;
            b.CommandText = sql + (sqlServer ? "; SELECT CAST(SCOPE_IDENTITY() AS BIGINT)" : "; SELECT last_insert_rowid()");
            foreach (var (name, wert) in parameter)
            {
                var p = b.CreateParameter();
                p.ParameterName = name;
                p.Value = wert ?? DBNull.Value;
                b.Parameters.Add(p);
            }
            return Convert.ToInt64(b.ExecuteScalar());
        }
        // Ein Skript: SQLite in einem Stück, SQL Server in Teilen zwischen den "GO"-Zeilen
        void Skriptausfuehren(string name)
        {
            foreach (var teil in sqlServer ? SqlServer.Teile(Skript(name)) : new[] { Skript(name) })
                Ausfuehren(teil);
        }
        string art = sqlServer ? "sqlserver" : "sqlite";

        Skriptausfuehren(art + "_schema.sql");
        long abteilung = Einfuegen("INSERT INTO abteilung (name) VALUES (@n)", ("@n", Text(a.Abteilung, "Meine Abteilung")));
        Skriptausfuehren(art + "_leer.sql");

        // Erster Standort mit eigener Plangruppe (so erscheint er als Block im Plan)
        string standortName = Text(a.Standort, "Standort 1");
        long standort = Einfuegen("INSERT INTO standort (abteilung_id, name, kurzname) VALUES (@a, @n, @k)",
                                  ("@a", abteilung), ("@n", standortName), ("@k", Kurz(standortName)));
        Ausfuehren("""
            INSERT INTO plangruppe (abteilung_id, name, standort_id, farbe_hintergrund, nach_standort_unterteilen, sortierung)
            VALUES (@a, @n, @s, '#DDEBF7', 0, 10)
            """, ("@a", abteilung), ("@n", standortName), ("@s", standort));

        // Erster Benutzer = Steuerer
        long ich = Einfuegen("""
            INSERT INTO mitarbeiter (anzeigename, vorname, nachname, windows_user, sortierung)
            VALUES (@anz, @v, @n, @w, 10)
            """, ("@anz", Anzeigename(a.Vorname, a.Nachname)), ("@v", Leer(a.Vorname)), ("@n", a.Nachname.Trim()),
                 ("@w", Leer(a.WindowsBenutzer)));
        Ausfuehren("INSERT INTO mitarbeiter_standort (mitarbeiter_id, standort_id) VALUES (@m, @s)", ("@m", ich), ("@s", standort));
        Ausfuehren("""
            INSERT INTO mitarbeiter_rolle (mitarbeiter_id, rolle_id, abteilung_id, bemerkung)
            VALUES (@m, (SELECT id FROM rolle WHERE name = 'Steuerer'), @a, 'hat die Datenbank angelegt')
            """, ("@m", ich), ("@a", abteilung));
        // Wer die Datenbank anlegt, ist auch Administrator (darf z. B. mit Strg + X als jemand anderes testen)
        Ausfuehren("""
            INSERT INTO mitarbeiter_rolle (mitarbeiter_id, rolle_id, abteilung_id, bemerkung)
            SELECT @m, id, @a, 'hat die Datenbank angelegt' FROM rolle WHERE name = 'Administrator'
            """, ("@m", ich), ("@a", abteilung));

        static string Text(string? s, string sonst) => string.IsNullOrWhiteSpace(s) ? sonst : s.Trim();
        static object? Leer(string? s) => string.IsNullOrWhiteSpace(s) ? null : s.Trim();
        static string Kurz(string name) => new string(name.Where(char.IsLetterOrDigit).Take(3).ToArray()).ToUpperInvariant();
    }
}
