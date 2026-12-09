// 1.499: offene Urlaubsanträge zählen, ändern und zurückziehen (Daten/PlanerDatenbank.UrlaubOffen.cs)
using Wochenplaner.Daten;

namespace Wochenplaner.Tests;

[TestClass]
public class UrlaubOffenTests
{
    // Tage im April 2028: dort hat die Testdatenbank noch keine Einträge
    private static Testdatenbank _t = null!;
    [ClassInitialize] public static void Start(TestContext _) => _t = new Testdatenbank();
    [ClassCleanup] public static void Ende() => _t.Dispose();

    private static List<DateOnly> TageDesAntrags(int antrag) =>
        _t.Db.LadeEinsaetze(new(2028, 4, 1), new(2028, 4, 30)).Where(e => e.UrlaubsantragId == antrag)
             .Select(e => e.Datum).OrderBy(d => d).ToList();

    [TestMethod]
    public void Offene_Antraege_werden_gezaehlt_entschiedene_nicht()
    {
        int vorher = _t.Db.OffeneUrlaubsantraege();
        int a = _t.Db.UrlaubBeantragen(Testdatenbank.Monteur, null, new List<DateOnly> { new(2028, 4, 3) }, Testdatenbank.Monteur);
        Assert.AreEqual(vorher + 1, _t.Db.OffeneUrlaubsantraege());
        Assert.IsTrue(_t.Db.MeineOffenenUrlaubsantraege(Testdatenbank.Monteur).Any(o => o.Id == a));
        _t.Db.UrlaubEntscheiden(a, true, Testdatenbank.Steuerer);
        Assert.AreEqual(vorher, _t.Db.OffeneUrlaubsantraege());
        Assert.IsFalse(_t.Db.MeineOffenenUrlaubsantraege(Testdatenbank.Monteur).Any(o => o.Id == a));
    }

    [TestMethod]
    public void Aendern_tauscht_die_Tage_und_Rueckgaengig_holt_die_alten()
    {
        int a = _t.Db.UrlaubBeantragen(Testdatenbank.Monteur, null,
                                       new List<DateOnly> { new(2028, 4, 10), new(2028, 4, 11) }, Testdatenbank.Monteur);
        // Überlappend ändern: 11. bleibt, 12. kommt dazu, 10. fällt weg
        var alt = _t.Db.UrlaubsantragAendern(a, Testdatenbank.Monteur, null,
                                              new List<DateOnly> { new(2028, 4, 11), new(2028, 4, 12) }, Testdatenbank.Monteur);
        CollectionAssert.AreEqual(new List<DateOnly> { new(2028, 4, 11), new(2028, 4, 12) }, TageDesAntrags(a));
        var offen = _t.Db.MeineOffenenUrlaubsantraege(Testdatenbank.Monteur).Single(o => o.Id == a);
        Assert.AreEqual(new DateOnly(2028, 4, 11), offen.Von);
        Assert.AreEqual(new DateOnly(2028, 4, 12), offen.Bis);
        // Strg + Z wie im Hauptfenster
        _t.Db.UrlaubsantragEntfernen(a);
        _t.Db.UrlaubsantragWiederherstellen(alt);
        CollectionAssert.AreEqual(new List<DateOnly> { new(2028, 4, 10), new(2028, 4, 11) }, TageDesAntrags(a));
    }

    [TestMethod]
    public void Entschiedener_Antrag_kann_nicht_mehr_geaendert_oder_zurueckgezogen_werden()
    {
        int a = _t.Db.UrlaubBeantragen(Testdatenbank.Monteur, null, new List<DateOnly> { new(2028, 4, 17) }, Testdatenbank.Monteur);
        _t.Db.UrlaubEntscheiden(a, true, Testdatenbank.Steuerer);
        Assert.ThrowsException<PlanerDatenbank.UrlaubSchonEntschiedenException>(() =>
            _t.Db.UrlaubsantragAendern(a, Testdatenbank.Monteur, null, new List<DateOnly> { new(2028, 4, 18) }, Testdatenbank.Monteur));
        Assert.ThrowsException<PlanerDatenbank.UrlaubSchonEntschiedenException>(() => _t.Db.UrlaubsantragZurueckziehen(a));
        CollectionAssert.AreEqual(new List<DateOnly> { new(2028, 4, 17) }, TageDesAntrags(a), "nichts verändert");
    }

    [TestMethod]
    public void Zurueckziehen_entfernt_Antrag_und_Tage()
    {
        int a = _t.Db.UrlaubBeantragen(Testdatenbank.Monteur, null, new List<DateOnly> { new(2028, 4, 24), new(2028, 4, 25) }, Testdatenbank.Monteur);
        var weg = _t.Db.UrlaubsantragZurueckziehen(a);
        Assert.AreEqual(0, TageDesAntrags(a).Count);
        Assert.IsNull(_t.Db.LadeUrlaubsantrag(a));
        _t.Db.UrlaubsantragWiederherstellen(weg);
        Assert.AreEqual(2, TageDesAntrags(a).Count);
    }
}
