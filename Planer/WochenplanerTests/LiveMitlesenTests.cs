// 1.241: Live mitlesen: der Entwurf (was gerade getippt wird) kommt beim anderen an.
using Microsoft.VisualStudio.TestTools.UnitTesting;
using Wochenplaner.Daten;

namespace Wochenplaner.Tests;

[TestClass]
public class LiveMitlesenTests
{
    [TestMethod]
    public void EntwurfKommtAn()
    {
        using var t = new Testdatenbank();
        var tag = new DateOnly(2026, 12, 2);
        Assert.IsTrue(t.Db.LiveMitlesen, "Standard: ja");
        t.Db.SitzungMelden("PC1|anna|1", Testdatenbank.Steuerer, "Anna", tag, null, Testdatenbank.Monteur, null, "Ort", true, "Memmin");
        var andere = t.Oeffnen().AndereSitzungen("PC2|bert|", tag, tag.AddDays(1), "Bert");
        Assert.AreEqual(1, andere.Count);
        Assert.AreEqual("Memmin", andere[0].Entwurf);

        // Nicht mehr am Tippen: Entwurf weg
        t.Db.SitzungMelden("PC1|anna|1", Testdatenbank.Steuerer, "Anna", tag, null, Testdatenbank.Monteur, null, "Ort", false, "Memmin");
        Assert.IsNull(t.Oeffnen().AndereSitzungen("PC2|bert|", tag, tag.AddDays(1), "Bert")[0].Entwurf);
    }
}
