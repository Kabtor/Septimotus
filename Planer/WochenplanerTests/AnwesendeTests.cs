// 1.247: Anwesende für die Statusleiste: alle Fenster der letzten 20 Sekunden, jede Woche, auch ohne Zelle.
using Wochenplaner.Daten;

namespace Wochenplaner.Tests;

[TestClass]
public class AnwesendeTests
{
    [TestMethod]
    public void Alle_Anwesenden_auch_andere_Wochen_und_ohne_Zelle()
    {
        using var t = new Testdatenbank();
        var db = t.Db;
        db.SitzungMelden("PC1|anna|1", Testdatenbank.Steuerer, "Anna", new DateOnly(2026, 12, 2), null, Testdatenbank.Monteur, null, "ort", false);
        db.SitzungMelden("PC2|bert|1", Testdatenbank.Monteur, "Bert", new DateOnly(2027, 6, 9), null, Testdatenbank.Monteur, null, "taetigkeit", true);
        db.SitzungMelden("PC3|carl|1", null, "Carl", null, null, null, null, null, false);
        var alle = t.Oeffnen().AnwesendeSitzungen();
        CollectionAssert.AreEquivalent(new[] { "Anna", "Bert", "Carl" }, alle.Select(a => a.Name).ToArray());
        Assert.IsTrue(alle.Single(a => a.Name == "Bert").Bearbeitet);
        Assert.IsNull(alle.Single(a => a.Name == "Carl").Datum);

        // Eigene Fenster: gleicher Rechner + Windows-Benutzer UND gleicher Planer-Benutzer
        var anna = alle.Single(a => a.Name == "Anna");
        Assert.IsTrue(PlanerDatenbank.IstEigeneSitzung(anna, "PC1|anna|", "Anna"));
        Assert.IsFalse(PlanerDatenbank.IstEigeneSitzung(anna, "PC1|anna|", "Bert"), "Strg+X-Fenster als Kollege");
        Assert.IsFalse(PlanerDatenbank.IstEigeneSitzung(anna, "PC2|bert|", "Anna"));
    }
}
