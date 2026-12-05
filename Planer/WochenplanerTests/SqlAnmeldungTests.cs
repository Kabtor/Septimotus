using Microsoft.Data.SqlClient;
using Wochenplaner.Daten;

namespace Wochenplaner.Tests;

/// <summary>
/// 1.287: Anmeldung am SQL Server mit Benutzer und Kennwort (wie bei Azure SQL).
/// Das Kennwort steht nur im Speicher (SqlServer.Kennwort), nie im Verbindungstext der json.
/// </summary>
[TestClass]
public class SqlAnmeldungTests
{
    [TestMethod]
    public void Verbindungstext_mit_Benutzer_hat_kein_Kennwort_und_prueft_bei_Azure_das_Zertifikat()
    {
        var azure = new SqlConnectionStringBuilder(SqlServer.Verbindungstext("tcp:beispiel.database.windows.net,1433", "Wochenplaner", "planer"));
        Assert.IsFalse(azure.IntegratedSecurity);
        Assert.AreEqual("planer", azure.UserID);
        Assert.AreEqual("", azure.Password);
        Assert.IsFalse(azure.TrustServerCertificate, "Azure hat ein echtes Zertifikat");
        var windows = new SqlConnectionStringBuilder(SqlServer.Verbindungstext(".\\SQLEXPRESS", "Wochenplaner"));
        Assert.IsTrue(windows.IntegratedSecurity);
        Assert.IsTrue(windows.TrustServerCertificate);
        Assert.IsFalse(SqlServer.MitSqlBenutzer(windows.ConnectionString));
    }

    [TestMethod]
    public void Mit_Sql_Benutzer_umziehen_und_arbeiten_ohne_Kennwort_in_der_Einstellung()
    {
        if (Testdatenbank.SqlServerVorgabe is not { } sa) { Assert.Inconclusive("nur mit WOCHENPLANER_SQLSERVER"); return; }
        string db = $"wp_anmeldung_{Guid.NewGuid():N}";
        string login = "planer_" + Guid.NewGuid().ToString("N")[..8];
        string kennwort = "Pw-" + Guid.NewGuid().ToString("N") + "!A1";
        var admin = new SqlConnectionStringBuilder(sa) { InitialCatalog = "master" }.ConnectionString;
        void Ausfuehren(string verbindung, string sql)
        {
            using var v = new SqlConnection(verbindung);
            v.Open();
            using var c = v.CreateCommand();
            c.CommandText = sql;
            c.ExecuteNonQuery();
        }
        string vorher = SqlServer.Kennwort ?? "";
        try
        {
            // Wie bei Azure: Die leere Datenbank gibt es schon, der Benutzer darf darin alles, aber nicht in master.
            Ausfuehren(admin, $"CREATE DATABASE [{db}]");
            Ausfuehren(admin, $"CREATE LOGIN [{login}] WITH PASSWORD = '{kennwort}', CHECK_POLICY = OFF");
            var inDb = new SqlConnectionStringBuilder(sa) { InitialCatalog = db }.ConnectionString;
            Ausfuehren(inDb, $"CREATE USER [{login}] FOR LOGIN [{login}]; ALTER ROLE db_owner ADD MEMBER [{login}]");
            SqlConnection.ClearAllPools();

            string server = new SqlConnectionStringBuilder(sa).DataSource;
            string text = SqlServer.Verbindungstext(server, db, login);
            Assert.IsTrue(SqlServer.BrauchtKennwort(text) || SqlServer.Kennwort is { Length: > 0 });
            SqlServer.Kennwort = kennwort;
            Assert.IsFalse(SqlServer.BrauchtKennwort(text));

            using var quelle = new Testdatenbank();   // SQLite-Kopie (bei SQL-Server-Lauf zusätzlich eigene DB)
            SqlServer.Umziehen(quelle.Datei, text);
            var planer = new PlanerDatenbank(new Einstellungen { Datenbanktyp = "SqlServer", SqlServerVerbindung = text, Ordner = Path.GetTempPath(), NurLesen = false, Arbeitskopie = false });
            planer.SchemaErgaenzen();
            Assert.IsTrue(planer.LadeEinstellungen().Count > 0);
            Assert.IsFalse(SqlServer.OhneKennwort(SqlServer.MitKennwort(text)).Contains(kennwort), "in die json kommt nie das Kennwort");
            Assert.IsTrue(SqlServer.MitKennwort(text).Contains(kennwort));
        }
        finally
        {
            SqlServer.Kennwort = vorher.Length > 0 ? vorher : null;
            SqlConnection.ClearAllPools();
            try { Ausfuehren(admin, $"ALTER DATABASE [{db}] SET SINGLE_USER WITH ROLLBACK IMMEDIATE; DROP DATABASE [{db}]"); } catch { }
            try { Ausfuehren(admin, $"DROP LOGIN [{login}]"); } catch { }
        }
    }
}
