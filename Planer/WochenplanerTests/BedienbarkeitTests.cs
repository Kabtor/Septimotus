// Tests zum Bericht Bedienbarkeit (1.723): Hilfe-Fenster (F1) und lesbare Erledigt-Zeichen.
using Wochenplaner.Erweiterungen;
using Wochenplaner.Plan;

namespace Wochenplaner.Tests;

[TestClass]
public class BedienbarkeitTests
{
    [TestCleanup]
    public void Aufraeumen() => Hilfe.Leeren();

    [TestMethod]
    public void Hilfe_zur_Spalte_zeigt_erst_die_Spalte_dann_Plugin_dann_alle()
    {
        Hilfe.ZeileHinzufuegen("Test", "Erledigt", "Doppelklick", "Aufmaß");
        var zeilen = Hilfe.ZurSpalte("Erledigt");
        Assert.AreEqual("Erledigt", zeilen[0].Wo);
        Assert.IsTrue(zeilen.Any(z => z.Plugin == "Test" && z.Wirkung == "Aufmaß"));
        Assert.AreEqual("*", zeilen[^1].Wo);
        Assert.IsFalse(Hilfe.ZurSpalte("Ort").Any(z => z.Plugin == "Test"));
    }

    [TestMethod]
    public void Hilfe_Suche_braucht_alle_Woerter_gross_klein_egal()
    {
        var z = new HilfeZeile("Plan", "Strg + H", "heute");
        Assert.IsTrue(Hilfe.Passt(z, "plan HEUTE"));
        Assert.IsFalse(Hilfe.Passt(z, "plan morgen"));
        Assert.IsTrue(Hilfe.Passt(z, "  "));
    }

    [TestMethod]
    public void Hilfe_alle_Tasten_enthaelt_F1_und_Plugin_Zeilen()
    {
        Hilfe.ZeileHinzufuegen("Test", "Auftragspool", "Rechtsklick", "Zuweisen");
        var alle = Hilfe.AlleTasten(f => f);
        Assert.IsTrue(alle.Any(z => z.Bedienung == "F1"));
        Assert.IsTrue(alle.Any(z => z.Wo == "Auftragspool" && z.Plugin == "Test"));
        Assert.IsTrue(alle.Any(z => z.Wo == "Spalte Zeit"));
    }

    [TestMethod]
    public void F1_gehoert_dem_Planer() =>
        Assert.IsTrue(Tastenkuerzel.IstEingebaut(Tastenkuerzel.Lesen("F1")!));

    [TestMethod]
    public void Erledigt_alte_Zeichen_werden_lesbar()
    {
        Assert.AreEqual("#FFFFFF", Wochenplan.ErledigtLesbar("x", "#FF0000", "#FF0000"));
        Assert.AreEqual("#000000", Wochenplan.ErledigtLesbar("o", "#FFFF00", "#FFFF00"));
        Assert.AreEqual("#000000", Wochenplan.ErledigtLesbar("i", "#FFFFFF", "#FFFFFF"));
        // Schrift gleich Hintergrund: schwarz auf hell, weiß auf dunkel
        Assert.AreEqual("#000000", Wochenplan.ErledigtLesbar("?", "#EEEEEE", "#EEEEEE"));
        Assert.AreEqual("#FFFFFF", Wochenplan.ErledigtLesbar("?", "#222222", "#222222"));
        // Gut lesbare Farbe bleibt
        Assert.AreEqual("#FFFFFF", Wochenplan.ErledigtLesbar("✓", "#00AB4E", "#FFFFFF"));
    }
}
