// Aufträge ohne und mit Plugin (Erweiterungen/Auftraege.cs, 1.263)
using Wochenplaner.Daten;
using Wochenplaner.Erweiterungen;

namespace Wochenplaner.Tests;

[TestClass]
[DoNotParallelize]
public class AuftraegeTests
{
    [TestCleanup] public void Aufraeumen() => Auftraege.Zuruecksetzen();

    [TestMethod]
    public void Ohne_Plugin_ist_jeder_Ordner_mit_Nummer_ein_Auftrag()
    {
        var a = Auftraege.OrdnerZerlegen("Kabel verlegen 4711000123 Hauptstraße");
        Assert.IsNotNull(a);
        Assert.AreEqual("4711000123", a.AuftragNr);
        Assert.AreEqual("Kabel verlegen 4711000123 Hauptstraße", a.Taetigkeit);
        Assert.IsNull(a.Ort);
        Assert.IsNull(Auftraege.OrdnerZerlegen("2 - Fertig"));
        Assert.AreEqual("Nord Test", Auftraege.BereichName("C:/Auftraege/Nord Test"));
        Assert.IsNull(Auftraege.PoolWerte(new PoolAuftrag()));
    }

    [TestMethod]
    public void PoolWerte_nur_erlaubte_Spalten_und_Org()
    {
        Auftraege.PoolWerteHinzufuegen(a => a.Quelle == "x" ? null
            : new EintragsWerte(new (string, string?)[] { ("produkt", " 2001 "), ("org_id", "5") }, "AV"));
        Assert.IsNull(Auftraege.PoolWerte(new PoolAuftrag { Quelle = "x" }));
        var w = Auftraege.PoolWerte(new PoolAuftrag { Quelle = "ordner" })!;
        CollectionAssert.AreEqual(new (string, string?)[] { ("produkt", "2001") }, w.Werte.ToArray());
        Assert.AreEqual("AV", w.Org);
    }

    [TestMethod]
    public void Quellenname_kommt_vom_Plugin()
    {
        Assert.AreEqual("Ordner", Auftraege.QuellenName("ordner"));
        Assert.AreEqual("liste", Auftraege.QuellenName("liste"));
        Auftraege.PoolQuelleHinzufuegen("liste", "Excel-Liste", () => null);
        Assert.AreEqual("Excel-Liste", Auftraege.QuellenName("liste"));
    }

    [TestMethod]
    public void Liste_abgleichen_neu_geaendert_weg()
    {
        using var t = new Testdatenbank();
        var db = t.Db;
        if (!db.HatAuftragspool) Assert.Inconclusive("Testdatenbank ohne Auftragspool");
        PoolAuftrag A(string nr, string taet) => new() { ListenNr = nr, Taetigkeit = taet, Bereich = "Liste" };
        var (n, g, w) = db.PoolListeAbgleichen("liste", new() { A("1-1", "eins"), A("2-2", "zwei") }, a => a.ListenNr);
        Assert.AreEqual((2, 0, 0), (n, g, w));
        (n, g, w) = db.PoolListeAbgleichen("liste", new() { A("1-1", "eins neu") }, a => a.ListenNr);
        Assert.AreEqual((0, 1, 1), (n, g, w));
        var pool = db.PoolLaden().Where(a => a.Quelle == "liste").ToList();
        Assert.AreEqual("eins neu", pool.Single(a => a.ListenNr == "1-1").Taetigkeit);
        Assert.AreEqual("weg", pool.Single(a => a.ListenNr == "2-2").Status);
    }

    [TestMethod]
    public void Ordner_abgleichen_zieht_Ablage_nach_und_setzt_Fremde_auf_weg()
    {
        using var t = new Testdatenbank();
        var db = t.Db;
        string w = "C:/Pool/Ablage Test";
        PoolAuftrag O(string name, string bereich) => new() { OrdnerName = name, OrdnerPfad = w + "/" + name, Bereich = bereich, AuftragNr = "123456" };
        db.PoolOrdnerAbgleichen(new() { O("Ort, Auftrag 123456", "Ablage Test"), O("Kein Auftrag 654321", "Ablage Test") }, new[] { w });
        var (n, g, weg) = db.PoolOrdnerAbgleichen(new() { O("Ort, Auftrag 123456", "Ablage") }, new[] { w });
        Assert.AreEqual((0, 1, 1), (n, g, weg));
        var pool = db.PoolLaden().Where(a => a.OrdnerPfad?.StartsWith(w) == true).ToList();
        Assert.AreEqual("Ablage", pool.Single(a => a.OrdnerName == "Ort, Auftrag 123456").Bereich);
        Assert.AreEqual("weg", pool.Single(a => a.OrdnerName == "Kein Auftrag 654321").Status);
    }

    [TestMethod]
    public void OneDrive_Link_wird_lokaler_Ordner()
    {
        var zuordnung = new List<(string, string)> { ("https://firma.sharepoint.com/sites/team/Shared Documents", @"C:\Users\x\Firma\Team - Dokumente") };
        var ordner = OneDrivePfad.MoeglicheOrdner("../../../sites/team/Shared%20Documents/Ablage/123?web=1", zuordnung);
        Assert.AreEqual(@"C:\Users\x\Firma\Team - Dokumente\Ablage\123", ordner[0]);
    }
}
