// Offline-Kopie (1.327): Datenbank als SQLite-Datei auf dem Rechner, bei Netzausfall nur lesen
using Microsoft.Data.Sqlite;
using Wochenplaner.Daten;

namespace Wochenplaner.Tests;

[TestClass]
public class OfflineKopieTests
{
    private static long Zahl(string datei, string sql)
    {
        using var v = new SqliteConnection(new SqliteConnectionStringBuilder { DataSource = datei, Mode = SqliteOpenMode.ReadOnly, Pooling = false }.ToString());
        v.Open();
        using var c = v.CreateCommand();
        c.CommandText = sql;
        return Convert.ToInt64(c.ExecuteScalar());
    }

    [TestMethod]
    public void Kopie_hat_alle_Zeilen_und_oeffnet_nur_lesen()
    {
        string alt = OfflineKopie.Ordner;
        string ordner = Path.Combine(Path.GetTempPath(), "wp_offline_" + Guid.NewGuid().ToString("N"));
        OfflineKopie.Ordner = ordner;   // statt %LOCALAPPDATA%\Wochenplaner\Offline
        try
        {
            using var t = new Testdatenbank();
            int zeilen = OfflineKopie.Erstellen(t.Db);
            Assert.IsTrue(OfflineKopie.Vorhanden);
            Assert.IsNotNull(OfflineKopie.Stand());
            foreach (var tab in new[] { "einsatz", "mitarbeiter", "fahrzeug", "org" })
                Assert.AreEqual(Zahl(t.Datei, $"SELECT COUNT(*) FROM {tab}"), Zahl(OfflineKopie.Datei, $"SELECT COUNT(*) FROM {tab}"), tab);
            if (t.SqlServerVerbindung != null) Assert.IsTrue(zeilen > 1000, "Zeilen: " + zeilen);

            var e = new Einstellungen { Ordner = Path.GetTempPath() };
            OfflineKopie.Umstellen(e);
            var db = new PlanerDatenbank(e);
            Assert.IsTrue(db.NurLesen);
            Assert.IsTrue(db.LadeMitarbeiterStamm().Count > 0);
            var von = new DateOnly(2025, 3, 3); var bis = von.AddDays(6);
            Assert.AreEqual(t.Db.LadeEinsaetze(von, bis).Count, db.LadeEinsaetze(von, bis).Count, "Woche");
            Assert.AreEqual(t.Db.LadeMitarbeiterStamm().Count, db.LadeMitarbeiterStamm().Count);
            Assert.AreEqual(0, OfflineKopie.Erstellen(db), "nie aus sich selbst erneuern");
        }
        finally
        {
            SqliteConnection.ClearAllPools();
            OfflineKopie.Ordner = alt;
            try { Directory.Delete(ordner, true); } catch { }
        }
    }

    [TestMethod]
    public void Werte_wie_SQLite()
    {
        Assert.AreEqual("2026-12-05", OfflineKopie.NachSqlite(new DateTime(2026, 12, 5), "date"));
        Assert.AreEqual("2026-12-05 07:30:00", OfflineKopie.NachSqlite(new DateTime(2026, 12, 5, 7, 30, 0), "datetime2"));
        Assert.AreEqual(1, OfflineKopie.NachSqlite(true, "bit"));
        Assert.AreEqual(DBNull.Value, OfflineKopie.NachSqlite(DBNull.Value, "int"));
        Assert.AreEqual(("srv.database.windows.net", 1433), OfflineKopie.ServerUndAnschluss("Server=tcp:srv.database.windows.net,1433;Database=x"));
        Assert.AreEqual(("localhost", 1500), OfflineKopie.ServerUndAnschluss("Data Source=localhost,1500"));
    }
}
