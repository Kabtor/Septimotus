using Microsoft.VisualStudio.TestTools.UnitTesting;
using Wochenplaner.Daten;

namespace Wochenplaner.Tests;

[TestClass]
public class SpaltenReihenfolgeTests
{
    [TestMethod]
    public void OhneGemerkte_bleibtStandard() =>
        CollectionAssert.AreEqual(new[] { "A", "B", "C" }, SpaltenReihenfolge.Ordnen(new[] { "A", "B", "C" }, null));

    [TestMethod]
    public void Gemerkte_Reihenfolge_gilt_und_Veraltetes_faellt_weg() =>
        CollectionAssert.AreEqual(new[] { "C", "A", "B" }, SpaltenReihenfolge.Ordnen(new[] { "A", "B", "C" }, new[] { "C", "X", "A", "B" }));

    [TestMethod]
    public void NeueSpalte_kommt_hinter_ihren_Vorgaenger()
    {
        // BS ist neu und steht im Standard hinter "Status"; der Nutzer hatte Ort nach vorn gezogen
        var standard = new[] { "Ablage", "Status", "BS", "Ort", "Notiz" };
        var gemerkt = new[] { "Ort", "Ablage", "Status", "Notiz" };
        CollectionAssert.AreEqual(new[] { "Ort", "Ablage", "Status", "BS", "Notiz" }, SpaltenReihenfolge.Ordnen(standard, gemerkt));
    }

    [TestMethod]
    public void NeueSpalte_ganz_vorne_bleibt_vorne() =>
        CollectionAssert.AreEqual(new[] { "N", "B", "A" }, SpaltenReihenfolge.Ordnen(new[] { "N", "A", "B" }, new[] { "B", "A" }));
}
