// =====================================================================
//  PluginTabellenTests.cs – eigene Tabellen für Plugins (Kern 1.637)
// =====================================================================

using Microsoft.VisualStudio.TestTools.UnitTesting;
using Wochenplaner.Daten;

namespace Wochenplaner.Tests;

[TestClass]
public class PluginTabellenTests
{
    [TestMethod]
    public void Plugin_legt_Tabelle_an_schreibt_und_liest()
    {
        using var t = new Testdatenbank();
        var db = t.Db;
        Assert.IsFalse(db.PluginTabelleDa("plugin_test_liste"));
        string anlegen = db.IstSqlServer
            ? "IF OBJECT_ID('dbo.plugin_test_liste', 'U') IS NULL CREATE TABLE dbo.plugin_test_liste (name NVARCHAR(50) NOT NULL PRIMARY KEY, menge FLOAT NULL)"
            : "CREATE TABLE IF NOT EXISTS plugin_test_liste (name TEXT NOT NULL PRIMARY KEY, menge REAL NULL)";
        Assert.IsNull(db.PluginSchemaAnlegen(new[] { anlegen }));
        Assert.IsNull(db.PluginSchemaAnlegen(new[] { anlegen }), "zweimal schadet nicht");
        Assert.IsTrue(db.PluginTabelleDa("plugin_test_liste"));

        int n = db.PluginSchreiben(s =>
            s.Ausfuehren("INSERT INTO plugin_test_liste (name, menge) VALUES (@n, @m)", ("@n", "Schraube"), ("@m", 2.5))
            + s.Ausfuehren("INSERT INTO plugin_test_liste (name, menge) VALUES (@n, @m)", ("@n", "Mutter"), ("@m", null)));
        Assert.AreEqual(2, n);
        var zeilen = db.PluginLesen("SELECT name, menge FROM plugin_test_liste WHERE name = @n", ("@n", "Schraube"));
        Assert.AreEqual(2.5, Convert.ToDouble(zeilen.Single()["menge"]));
        Assert.IsNull(db.PluginLesen("SELECT menge FROM plugin_test_liste WHERE name = 'Mutter'").Single()["menge"]);

        Assert.IsNotNull(db.PluginSchemaAnlegen(new[] { "CREATE TABL kaputt" }), "Fehler als Text, kein Absturz");
    }
    
    // 1.757 (E7): Ein „ja“ wird gemerkt (keine Abfrage mehr), ein „nein“ nicht; nach einem Fehler wird neu gefragt
    [TestMethod]
    public void Tabelle_da_wird_gemerkt_und_nach_einem_Fehler_neu_gefragt()
    {
        using var t = new Testdatenbank();
        var db = t.Db;
        Assert.IsFalse(db.PluginTabelleDa("plugin_test_merk"));
        Assert.IsNull(t.Oeffnen().PluginSchemaAnlegen(new[] { "CREATE TABLE plugin_test_merk (a INT NULL)" }));
        Assert.IsTrue(db.PluginTabelleDa("plugin_test_merk"), "„nein“ war nicht gemerkt");
        PlanerDatenbank.AbfragenSeitLetztem();
        Assert.IsTrue(db.PluginTabelleDa("plugin_test_merk"));
        Assert.IsTrue(t.Oeffnen().PluginTabelleDa("PLUGIN_TEST_MERK"), "auch im zweiten Fenster");
        Assert.AreEqual(0L, PlanerDatenbank.AbfragenSeitLetztem(), "ohne Abfrage");

        t.Sql("DROP TABLE plugin_test_merk");
        bool geworfen = false;
        try { db.PluginLesen("SELECT a FROM plugin_test_merk"); } catch (Exception) { geworfen = true; }
        Assert.IsTrue(geworfen, "Fehler kommt beim Plugin an");
        Assert.IsFalse(db.PluginTabelleDa("plugin_test_merk"), "nach dem Fehler neu gefragt");
    }

    [TestMethod]
    public void Nach_Tabelle_anlegen_laedt_die_Woche_weiter()
    {
        // 1.639: Fehler aus 1.637/1.638 „Die Tabelle einsatz gibt es (noch) nicht“ beim KW-Wechsel
        using var t = new Testdatenbank();
        var db = t.Db;
        var montag = new DateOnly(2026, 12, 21);
        db.WochendatenLaden(montag);
        string anlegen = db.IstSqlServer
            ? "IF OBJECT_ID('dbo.plugin_test_kat', 'U') IS NULL CREATE TABLE dbo.plugin_test_kat (a INT NULL)"
            : "CREATE TABLE IF NOT EXISTS plugin_test_kat (a INTEGER NULL)";
        Assert.IsNull(db.PluginSchemaAnlegen(new[] { anlegen }));
        db.WochendatenLaden(montag.AddDays(7));
        db.WochendatenLaden(montag);
    }
}
