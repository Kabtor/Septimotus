// Datenbank beim Start ergänzen und Fehlerprotokoll
using Microsoft.Data.Sqlite;
using Wochenplaner.Daten;

namespace Wochenplaner.Tests;

[TestClass]
public class SchemaTests
{
    [TestMethod]
    public void SchemaErgaenzen_zweimal_hintereinander_geht()
    {
        using var t = new Testdatenbank();   // ergänzt schon einmal
        t.Db.SchemaErgaenzen();
        t.Oeffnen().SchemaErgaenzen();
    }

    [TestMethod]
    public void Wochenpruefung_nutzt_den_Datumsindex_Pruefbericht_N4()
    {
        using var t = new Testdatenbank();
        using var verbindung = new SqliteConnection("Data Source=" + t.Datei);
        verbindung.Open();
        var befehl = verbindung.CreateCommand();
        befehl.CommandText = "EXPLAIN QUERY PLAN SELECT COUNT(*), MAX(geaendert_am) FROM einsatz WHERE datum >= '2026-11-23' AND datum < '2026-11-30'";
        using var leser = befehl.ExecuteReader();
        string plan = "";
        while (leser.Read()) plan += leser.GetString(3);
        StringAssert.Contains(plan, "ix_einsatz_nur_datum");
    }

    [TestMethod]
    public void Fehlerprotokoll_schreibt_denselben_Fehler_nur_einmal()
    {
        string merke = $"Test {Guid.NewGuid():N}";
        long Vorkommen() => File.Exists(Fehlerprotokoll.Datei) ? File.ReadAllText(Fehlerprotokoll.Datei).Split(merke).Length - 1 : 0;
        for (int i = 0; i < 3; i++) Fehlerprotokoll.Schreiben(merke, new InvalidOperationException("Testfehler"));
        Assert.AreEqual(1, Vorkommen());
    }
}
