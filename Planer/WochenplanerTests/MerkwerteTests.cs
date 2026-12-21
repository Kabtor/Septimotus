// =====================================================================
//  MerkwerteTests.cs – Merkwerte von Plugins sind keine Einstellungen (1.617)
// =====================================================================
//  Ein Plugin merkt sich Werte in der Tabelle einstellung (z. B. einen je
//  Auftrag) und meldet den Anfang seiner Schlüssel in der Einstellung
//  plugin_merkwerte an (Daten/PlanerDatenbank.Merkwerte.cs). Geprüft wird:
//    * welche Anfänge gelten (mindestens 5 Zeichen, am Ende "_"),
//    * der Export nimmt Merkwerte nicht mit, echte Einstellungen schon,
//    * der Import nimmt Merkwerte nicht an (auch aus einer älteren Datei),
//    * ohne die Einstellung bleibt alles wie vorher.
// =====================================================================

using Wochenplaner.Daten;

namespace Wochenplaner.Tests;

[TestClass]
public class MerkwerteTests
{
    [TestMethod]
    public void Anfaenge_nur_mit_fuenf_Zeichen_und_Unterstrich_am_Ende()
    {
        var a = PlanerDatenbank.MerkwertAnfaenge(" beispiel_merk_ ; a ; kurz ; ab_ ; ohne_ende ;; BEISPIEL_MERK_ ; zwei_ ");
        CollectionAssert.AreEqual(new[] { "beispiel_merk_", "zwei_" }, a);
        Assert.AreEqual(0, PlanerDatenbank.MerkwertAnfaenge(null).Count);
        Assert.AreEqual(0, PlanerDatenbank.MerkwertAnfaenge("").Count);

        Assert.IsTrue(PlanerDatenbank.IstMerkwert("beispiel_merk_4711", a));
        Assert.IsTrue(PlanerDatenbank.IstMerkwert("Beispiel_Merk_4711", a), "Groß/klein egal, wie bei den Schlüsseln überall");
        Assert.IsFalse(PlanerDatenbank.IstMerkwert("beispiel_ordner", a), "nur der ganze Anfang zählt");
        Assert.IsFalse(PlanerDatenbank.IstMerkwert("aufbewahrung_jahre", a));
        Assert.IsFalse(PlanerDatenbank.IstMerkwert("beispiel_merk_1", new List<string>()), "ohne Anfänge ist nichts ein Merkwert");
    }

    [TestMethod]
    public void Datenbank_liest_die_Anfaenge_aus_der_Einstellung()
    {
        using var t = new Testdatenbank();
        var db = t.Db;
        Assert.IsFalse(db.MerkwertAnfaenge().Contains("beispiel_merk_"));
        db.EinstellungenSpeichern(new[] { (PlanerDatenbank.MerkwerteSchluessel, (string?)"beispiel_merk_;x") });
        var a = t.Oeffnen().MerkwertAnfaenge();
        CollectionAssert.AreEqual(new[] { "beispiel_merk_" }, a);
    }

    [TestMethod]
    public void Export_nimmt_Merkwerte_nicht_mit_und_Import_nimmt_sie_nicht_an()
    {
        using var quelle = new Testdatenbank();
        using var ziel = new Testdatenbank();
        var dbQ = quelle.Db;
        dbQ.EinstellungenSpeichern(new (string, string?)[]
        {
            ("beispiel_merk_4711", "A"), ("beispiel_merk_4712", "B"), ("beispiel_ordner", @"C:\Beispiel"),
        });

        // Ohne die Einstellung: alles wie vorher, die Werte gehen mit
        var ohne = EinstellungsPaket.Aus(quelle.Oeffnen(), null, false, true, false);
        Assert.IsTrue(ohne.Einstellungen.ContainsKey("beispiel_merk_4711"));

        // Mit der Einstellung: Merkwerte bleiben in der Datenbank, aber nicht im Export
        dbQ.EinstellungenSpeichern(new[] { (PlanerDatenbank.MerkwerteSchluessel, (string?)"beispiel_merk_") });
        var paket = EinstellungsPaket.Aus(quelle.Oeffnen(), null, false, true, false);
        Assert.IsFalse(paket.Einstellungen.Keys.Any(k => k.StartsWith("beispiel_merk_")), "Merkwerte nicht im Export");
        Assert.AreEqual(@"C:\Beispiel", paket.Einstellungen["beispiel_ordner"], "echte Einstellung geht mit");
        Assert.AreEqual("beispiel_merk_", paket.Einstellungen[PlanerDatenbank.MerkwerteSchluessel], "die Liste der Anfänge geht mit");
        Assert.AreEqual("A", quelle.Oeffnen().LadeEinstellungswerte()["beispiel_merk_4711"], "in der Datenbank bleibt der Wert");

        // Import einer älteren Datei, die noch Merkwerte enthält: Die Anfänge stehen in der Datei selbst
        paket.Einstellungen["beispiel_merk_4713"] = "aus alter Datei";
        paket.In(ziel.Db, null, false);
        var imZiel = ziel.Oeffnen().LadeEinstellungswerte();
        Assert.IsFalse(imZiel.ContainsKey("beispiel_merk_4713"), "Merkwert wird nicht angenommen");
        Assert.AreEqual(@"C:\Beispiel", imZiel["beispiel_ordner"]);
        Assert.AreEqual("beispiel_merk_", imZiel[PlanerDatenbank.MerkwerteSchluessel]);

        // Import einer Datei ganz ohne die Liste: Dann gelten die Anfänge der Ziel-Datenbank
        var alt = new EinstellungsPaket();
        alt.Einstellungen["beispiel_merk_4714"] = "X";
        alt.Einstellungen["beispiel_zweite"] = "Y";
        alt.In(ziel.Oeffnen(), null, false);
        imZiel = ziel.Oeffnen().LadeEinstellungswerte();
        Assert.IsFalse(imZiel.ContainsKey("beispiel_merk_4714"));
        Assert.AreEqual("Y", imZiel["beispiel_zweite"]);
    }
}
