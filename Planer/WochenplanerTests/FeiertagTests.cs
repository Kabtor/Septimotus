// Feiertage werden für jedes Jahr gerechnet (Daten/Feiertagsrechnung.cs, Prüfbericht M2)
using Wochenplaner.Daten;

namespace Wochenplaner.Tests;

[TestClass]
public class FeiertagTests
{
    [DataTestMethod]
    [DataRow(2024, 3, 31)]
    [DataRow(2025, 4, 20)]
    [DataRow(2026, 4, 5)]
    [DataRow(2027, 3, 28)]
    [DataRow(2028, 4, 16)]
    [DataRow(2029, 4, 1)]
    [DataRow(2035, 3, 25)]
    [DataRow(2038, 4, 25)]
    public void Ostersonntag(int jahr, int monat, int tag) =>
        Assert.AreEqual(new DateOnly(jahr, monat, tag), Feiertagsrechnung.Ostersonntag(jahr));

    [TestMethod]
    public void Rechnung_stimmt_mit_der_Tabelle_2026_bis_2028_ueberein()
    {
        Testdatenbank.NurMitEchtenDaten();
        using var t = new Testdatenbank();
        using var verbindung = new Microsoft.Data.Sqlite.SqliteConnection("Data Source=" + t.Datei);
        verbindung.Open();
        var befehl = verbindung.CreateCommand();
        befehl.CommandText = "SELECT datum, name, ist_frei FROM feiertag WHERE datum BETWEEN '2026-01-01' AND '2028-12-31'";
        using var leser = befehl.ExecuteReader();
        var gerechnet = Feiertagsrechnung.Zeitraum(new DateOnly(2026, 1, 1), new DateOnly(2028, 12, 31));
        int anzahl = 0;
        while (leser.Read())
        {
            var tag = DateOnly.Parse(leser.GetString(0));
            Assert.IsTrue(gerechnet.TryGetValue(tag, out var f), $"{tag} fehlt in der Rechnung");
            Assert.AreEqual(leser.GetString(1), f!.Name, tag.ToString());
            Assert.AreEqual(leser.GetInt32(2) == 1, f.IstFrei, tag.ToString());
            anzahl++;
        }
        Assert.AreEqual(anzahl, gerechnet.Count, "gleich viele Tage");
    }

    [TestMethod]
    public void Auch_nach_2028_gibt_es_Feiertage()
    {
        using var t = new Testdatenbank();
        var tage = t.Db.LadeFeiertage(new DateOnly(2031, 12, 22), new DateOnly(2031, 12, 28));
        Assert.IsTrue(tage[new DateOnly(2031, 12, 25)].IstFrei);
        Assert.AreEqual("Buß- und Bettag", t.Db.LadeFeiertage(new DateOnly(2031, 11, 19), new DateOnly(2031, 11, 19)).Single().Value.Name);
    }
}
