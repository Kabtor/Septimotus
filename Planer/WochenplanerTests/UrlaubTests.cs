// Urlaub beantragen und entscheiden (Daten/PlanerDatenbank.Urlaub.cs)
using Wochenplaner.Daten;

namespace Wochenplaner.Tests;

[TestClass]
public class UrlaubTests
{
    // Tage im März 2028: dort hat die Testdatenbank noch keine Einträge (sonst wären Tage schon belegt)
    private static Testdatenbank _t = null!;
    [ClassInitialize] public static void Start(TestContext _) => _t = new Testdatenbank();
    [ClassCleanup] public static void Ende() => _t.Dispose();

    private static int TageDesAntrags(int antrag, DateOnly von, DateOnly bis) =>
        _t.Db.LadeEinsaetze(von, bis).Count(e => e.UrlaubsantragId == antrag);

    [TestMethod]
    public void Genehmigen_laesst_die_Tage_stehen()
    {
        var tage = new List<DateOnly> { new(2028, 3, 6), new(2028, 3, 7) };
        int antrag = _t.Db.UrlaubBeantragen(Testdatenbank.Monteur, null, tage, Testdatenbank.Monteur);
        Assert.AreEqual(2, TageDesAntrags(antrag, tage[0], tage[1]));
        _t.Db.UrlaubEntscheiden(antrag, true, Testdatenbank.Steuerer);
        Assert.AreEqual(2, TageDesAntrags(antrag, tage[0], tage[1]));
    }

    [TestMethod]
    public void Ablehnen_loescht_die_Tage_und_Rueckgaengig_holt_sie_zurueck()
    {
        var tage = new List<DateOnly> { new(2028, 3, 13), new(2028, 3, 14), new(2028, 3, 15) };
        int antrag = _t.Db.UrlaubBeantragen(Testdatenbank.Monteur, null, tage, Testdatenbank.Monteur);
        var entscheidung = _t.Db.UrlaubEntscheiden(antrag, false, Testdatenbank.Steuerer);
        Assert.AreEqual(0, TageDesAntrags(antrag, tage[0], tage[2]));
        _t.Db.UrlaubEntscheidungZuruecknehmen(entscheidung);
        Assert.AreEqual(3, TageDesAntrags(antrag, tage[0], tage[2]));
    }

    [TestMethod]
    public void Zweite_Entscheidung_wird_abgelehnt_Pruefbericht_M3()
    {
        // Zwei Steuerer öffnen denselben Antrag; A genehmigt, B lehnt kurz danach ab.
        var tage = new List<DateOnly> { new(2028, 3, 20), new(2028, 3, 21) };
        int antrag = _t.Db.UrlaubBeantragen(Testdatenbank.Monteur, null, tage, Testdatenbank.Monteur);
        _t.Db.UrlaubEntscheiden(antrag, true, Testdatenbank.Steuerer);
        var b = _t.Oeffnen();
        Assert.ThrowsException<PlanerDatenbank.UrlaubSchonEntschiedenException>(() => b.UrlaubEntscheiden(antrag, false, Testdatenbank.Steuerer));
        Assert.AreEqual(2, TageDesAntrags(antrag, tage[0], tage[1]), "die Ablehnung von B hat nichts gelöscht");
    }

    [TestMethod]
    public void Nur_Steuerer_haben_das_Recht_Urlaub()
    {
        Assert.IsTrue(_t.Db.HatRecht(Testdatenbank.Steuerer, "urlaub"));
        Assert.IsFalse(_t.Db.HatRecht(Testdatenbank.Monteur, "urlaub"));
    }
}
