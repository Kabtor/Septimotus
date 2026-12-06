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

    /// <summary>1.465: Kopie für Leser: Urlaub/Krank steht schon in der Datei als "Abwesend", Verlauf und fremde Anträge fehlen.</summary>
    [TestMethod]
    public void Kopie_fuer_Leser_ohne_Urlaub_und_Krank()
    {
        string alt = OfflineKopie.Ordner;
        string ordner = Path.Combine(Path.GetTempPath(), "wp_offline_" + Guid.NewGuid().ToString("N"));
        OfflineKopie.Ordner = ordner;
        try
        {
            using var t = new Testdatenbank();
            // sicher mindestens ein Krank-Eintrag (mit Hervorhebung) und ein Verlaufseintrag
            long krank = Zahl(t.Datei, "SELECT MIN(id) FROM org WHERE nur_steuerer = 1");
            var tag = new DateOnly(2031, 2, 3);
            var e = t.Db.Handeln(Testdatenbank.Steuerer, h => h.Neu(tag, Testdatenbank.Monteur, null, ("org_id", (int)krank), ("hinweis", "Arzt")));
            Assert.IsTrue(e.Gespeichert);
            long gesamt = Zahl(t.Datei, "SELECT COUNT(*) FROM einsatz");
            Assert.IsTrue(Zahl(t.Datei, "SELECT COUNT(*) FROM einsatz WHERE org_id IN (SELECT id FROM org WHERE nur_steuerer = 1)") > 0);

            OfflineKopie.Erstellen(t.Db, mitUrlaub: false, ich: Testdatenbank.Monteur);
            Assert.IsTrue(OfflineKopie.Abgedeckt);
            string k = OfflineKopie.Datei;
            Assert.AreEqual(0, Zahl(k, "SELECT COUNT(*) FROM einsatz WHERE org_id IN (SELECT id FROM org WHERE nur_steuerer = 1)"), "kein Urlaub/Krank");
            Assert.AreEqual(Zahl(k, "SELECT MIN(id) FROM org WHERE ist_abwesend = 1 AND nur_steuerer = 0"),
                            Zahl(k, $"SELECT org_id FROM einsatz WHERE id = {e.NeueId}"), "Krank -> Abwesend");
            Assert.AreEqual(0, Zahl(k, "SELECT COUNT(*) FROM urlaubsantrag WHERE mitarbeiter_id <> " + Testdatenbank.Monteur));
            Assert.AreEqual(0, Zahl(k, "SELECT COUNT(*) FROM einsatz_verlauf"));
            Assert.AreEqual(0, Zahl(k, "SELECT COUNT(*) FROM einsatz e JOIN urlaubsantrag a ON a.id = e.urlaubsantrag_id WHERE a.status = 'beantragt' AND a.mitarbeiter_id <> " + Testdatenbank.Monteur));
            Assert.IsTrue(Zahl(k, "SELECT COUNT(*) FROM einsatz") > gesamt / 2, "sonst alles da");

            // Steuerer-Kopie danach wieder vollständig
            OfflineKopie.Erstellen(t.Db);
            Assert.IsFalse(OfflineKopie.Abgedeckt);
            Assert.AreEqual(gesamt, Zahl(OfflineKopie.Datei, "SELECT COUNT(*) FROM einsatz"));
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
