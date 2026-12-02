// =====================================================================
//  DienstTests.cs – neutrale Tagesmarkierung "Dienst" (Etappe 3)
// =====================================================================
//  Der Planer fragt beim Umschalten die Regeln der Plugins. Geprüft wird:
//  ohne Plugin nur der eine Tag, Abbrechen, weitere Tage, ein Plugin-Fehler
//  stört nicht, Umbenennen.
// =====================================================================

using Wochenplaner.Erweiterungen;

namespace Wochenplaner.Tests;

[TestClass]
[DoNotParallelize]
public class DienstTests
{
    private static readonly DateOnly Freitag = new(2026, 12, 4);

    [TestInitialize] public void Vorher() => Dienst.Zuruecksetzen();
    [TestCleanup] public void Nachher() => Dienst.Zuruecksetzen();

    [TestMethod]
    public void Ohne_Plugin_nur_der_eine_Tag_und_neutrale_Namen()
    {
        CollectionAssert.AreEqual(new[] { Freitag }, Dienst.Tage(new DienstAenderung(Freitag, 1, "Test", true)));
        Assert.AreEqual("Dienst", Dienst.Name);
        Assert.AreEqual("D", Dienst.Kurz);
    }

    [TestMethod]
    public void Regel_kann_abbrechen_und_Tage_dazunehmen()
    {
        Dienst.RegelHinzufuegen("A", a => new[] { a.Datum.AddDays(1), a.Datum.AddDays(2) });
        Dienst.RegelHinzufuegen("B", a => new[] { a.Datum.AddDays(2) });   // doppelt zählt einmal
        CollectionAssert.AreEqual(new[] { Freitag, Freitag.AddDays(1), Freitag.AddDays(2) },
                                  Dienst.Tage(new DienstAenderung(Freitag, 1, "Test", true)));

        Dienst.RegelHinzufuegen("C", a => a.An ? null : Array.Empty<DateOnly>());
        Assert.IsNull(Dienst.Tage(new DienstAenderung(Freitag, 1, "Test", true)), "eine Regel bricht ab");
        Assert.IsNotNull(Dienst.Tage(new DienstAenderung(Freitag, 1, "Test", false)));
    }

    [TestMethod]
    public void Fehler_in_einer_Regel_stoert_nicht()
    {
        Dienst.RegelHinzufuegen("kaputt", _ => throw new InvalidOperationException("Test"));
        CollectionAssert.AreEqual(new[] { Freitag }, Dienst.Tage(new DienstAenderung(Freitag, 1, "Test", true)));
    }

    [TestMethod]
    public void Plugin_kann_umbenennen()
    {
        Dienst.Benennen("Bereitschaft", "B", "Bereitschaften");
        Assert.AreEqual("Bereitschaft", Dienst.Name);
        Assert.AreEqual("B", Dienst.Kurz);
        Assert.AreEqual("Bereitschaften", Dienst.Mehrzahl);
        Dienst.Benennen("", "X");   // leer zählt nicht
        Assert.AreEqual("Bereitschaft", Dienst.Name);
    }
}
