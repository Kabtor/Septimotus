// 1.475: Tastenkürzel von Plugins (Schnittstelle 6, Erweiterungen/Tastenkuerzel.cs)
using Wochenplaner.Erweiterungen;

namespace Wochenplaner.Tests;

[TestClass]
public class TastenkuerzelTests
{
    [TestInitialize]
    public void Vorher() => Tastenkuerzel.Leeren();

    [TestCleanup]
    public void Nachher() => Tastenkuerzel.Leeren();

    [TestMethod]
    public void Kuerzel_lesen_deutsch_und_englisch()
    {
        Assert.AreEqual(new TastenKuerzel(Umschalttasten.Strg, "Ü"), Tastenkuerzel.Lesen("Strg+Ü"));
        Assert.AreEqual(new TastenKuerzel(Umschalttasten.Strg, "Ü"), Tastenkuerzel.Lesen(" ctrl + ü "));
        Assert.AreEqual(new TastenKuerzel(Umschalttasten.Strg | Umschalttasten.Umschalt, "F7"), Tastenkuerzel.Lesen("Shift+Strg+F7"));
        Assert.AreEqual(new TastenKuerzel(Umschalttasten.Alt, "BILD AUF"), Tastenkuerzel.Lesen("Alt+PageUp"));
        Assert.AreEqual("Strg+Umschalt+F7", Tastenkuerzel.Lesen("Umschalt+Strg+F7")!.ToString());
        Assert.IsNull(Tastenkuerzel.Lesen("Strg+"));
        Assert.IsNull(Tastenkuerzel.Lesen("Strg+A+B"));
        Assert.IsNull(Tastenkuerzel.Lesen("Strg+F25"));
        Assert.IsNull(Tastenkuerzel.Lesen("Strg+Hupe"));
        Assert.IsNull(Tastenkuerzel.Lesen(null));
    }

    [TestMethod]
    public void Eingebautes_Kuerzel_gewinnt_und_doppelte_werden_abgelehnt()
    {
        int aufrufe = 0;
        Assert.IsNull(Tastenkuerzel.Hinzufuegen("Plugin A", "Strg+Ü", "Fenster", () => aufrufe++, "erweiterungen"));
        Assert.IsNotNull(Tastenkuerzel.Hinzufuegen("Plugin B", "ctrl+ü", "auch", () => { }, null), "schon vergeben");
        Assert.IsNotNull(Tastenkuerzel.Hinzufuegen("Plugin B", "Strg+Z", "Rückgängig", () => { }, null), "gehört dem Planer");
        Assert.IsNotNull(Tastenkuerzel.Hinzufuegen("Plugin B", "Strg+Bild auf", "Woche", () => { }, null), "gehört dem Planer");
        Assert.IsNotNull(Tastenkuerzel.Hinzufuegen("Plugin B", "Q", "allein", () => { }, null), "Buchstabe allein: fehlt beim Tippen");
        Assert.IsNotNull(Tastenkuerzel.Hinzufuegen("Plugin B", "Strg+Hupe", "?", () => { }, null), "nicht lesbar");
        Assert.IsNull(Tastenkuerzel.Hinzufuegen("Plugin B", "F9", "F-Taste allein geht", () => { }, null));

        Assert.AreEqual(2, Tastenkuerzel.Alle.Count);
        var k = Tastenkuerzel.Suchen(Umschalttasten.Strg, "ü");
        Assert.IsNotNull(k);
        Assert.AreEqual("Plugin A", k.Plugin);
        Assert.AreEqual("erweiterungen", k.Recht);
        k.Aktion();
        Assert.AreEqual(1, aufrufe);
        Assert.IsNull(Tastenkuerzel.Suchen(Umschalttasten.Strg | Umschalttasten.Umschalt, "Ü"), "andere Umschalttasten = anderes Kürzel");

        Tastenkuerzel.Leeren();
        Assert.IsNull(Tastenkuerzel.Suchen(Umschalttasten.Strg, "Ü"));
    }

    [TestMethod]
    public void Alle_eingebauten_Kuerzel_sind_lesbar() =>
        Assert.AreEqual(Tastenkuerzel.Eingebaut.Count, Tastenkuerzel.Eingebaut.Select(Tastenkuerzel.Lesen).OfType<TastenKuerzel>().Distinct().Count());

    [TestMethod]
    public void Schnittstelle_ist_Version_6() => Assert.AreEqual(6, PlanerSchnittstelle.Version);
}
