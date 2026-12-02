// 1.251: Sitzungsdatei neben der Datenbank, gemerkte Grunddaten, schneller Wochenstand.
using Microsoft.Data.Sqlite;
using Wochenplaner.Daten;

namespace Wochenplaner.Tests;

[TestClass]
public class Netzlaufwerk251Tests
{
    [TestMethod]
    public void Sitzung_steht_in_eigener_Datei_und_nicht_in_der_Datenbank()
    {
        if (Testdatenbank.SqlServerVorgabe != null) Assert.Inconclusive("Gilt nur für SQLite (SQL Server hat keine Sitzungsdatei).");
        using var t = new Testdatenbank();
        var db = t.Db;
        db.SitzungMelden("PC1|anna|1", Testdatenbank.Steuerer, "Anna", new DateOnly(2026, 12, 2), null, Testdatenbank.Monteur, null, "ort", false);
        Assert.IsTrue(File.Exists(db.SitzungsdateiPfad), "Sitzungsdatei angelegt");
        StringAssert.EndsWith(db.SitzungsdateiPfad, "_anwesend.db");
        // ein zweites Programm (andere PlanerDatenbank) sieht Anna
        Assert.AreEqual("Anna", t.Oeffnen().AnwesendeSitzungen().Single().Name);
        // in der eigentlichen Datenbank steht nichts davon
        using var v = new SqliteConnection($"Data Source={t.Datei}");
        v.Open();
        using var c = v.CreateCommand();
        c.CommandText = "SELECT COUNT(*) FROM sitzung WHERE name = 'Anna'";
        Assert.AreEqual(0L, Convert.ToInt64(c.ExecuteScalar()));
        db.SitzungAbmelden("PC1|anna|1");
        Assert.AreEqual(0, t.Oeffnen().AnwesendeSitzungen().Count);
    }

    [TestMethod]
    public void Eigene_Einstellung_ist_sofort_sichtbar_trotz_Merken()
    {
        using var t = new Testdatenbank();
        var db = t.Db;
        db.WochendatenLaden(new DateOnly(2026, 11, 30));   // Grunddaten-Stand bekannt -> ab jetzt wird gemerkt
        db.LadeEinstellungswerte();
        db.EinstellungenSpeichern(new[] { ("test_251", (string?)"eins") });
        Assert.AreEqual("eins", db.LadeEinstellungswerte()["test_251"]);
        db.EinstellungenSpeichern(new[] { ("test_251", (string?)"zwei") });
        Assert.AreEqual("zwei", db.LadeEinstellungswerte()["test_251"]);
        // gemerkte Liste lässt sich von außen nicht verändern
        db.LadeEinstellungswerte()["test_251"] = "kaputt";
        Assert.AreEqual("zwei", db.LadeEinstellungswerte()["test_251"]);
    }

    [TestMethod]
    public void Fremde_Grunddaten_Aenderung_kommt_mit_dem_naechsten_Wochenladen()
    {
        using var t = new Testdatenbank();
        var db = t.Db;
        var montag = new DateOnly(2026, 11, 30);
        db.WochendatenLaden(montag);
        db.LadeEinstellungswerte();
        string stand = db.WochenStand(montag, montag.AddDays(7));
        t.Oeffnen().EinstellungenSpeichern(new[] { ("test_251", (string?)"fremd") });   // anderer Rechner
        Assert.AreNotEqual(stand, db.WochenStand(montag, montag.AddDays(7)), "Stand zeigt die Änderung");
        db.WochendatenLaden(montag);   // das macht das Neuladen nach dem geänderten Stand
        Assert.AreEqual("fremd", db.LadeEinstellungswerte()["test_251"]);
    }
}
