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
    public void Einstellung_Knopf_gleicher_Text_ersetzt_den_alten()
    {
        int a = 0;
        Wochenplaner.Erweiterungen.EinstellungKnoepfe.Hinzufuegen("Testgruppe", "Test-Knopf …", null, () => a = 1);
        Wochenplaner.Erweiterungen.EinstellungKnoepfe.Hinzufuegen("Testgruppe", "Test-Knopf …", "Tipp", () => a = 2);
        var k = Wochenplaner.Erweiterungen.EinstellungKnoepfe.Alle.Single(x => x.Text == "Test-Knopf …");
        k.Aktion();
        Assert.AreEqual(2, a);
        Assert.AreEqual("Testgruppe", k.Gruppe);
    }

    [TestMethod]
    public void Schnittstelle_ist_Version_36() => Assert.AreEqual(36, PlanerSchnittstelle.Version);   // 36 (1.808): Rollen-Hinweis; 35 (1.807): Ort ergänzen; 34 (1.804): Knopf in Grunddaten › Einstellungen; 33 (1.803): Rechtsklick nur in einer Spalte, Ort-Link-Vorschlag; 32 (1.798): Rechtsklick am My-Planer-Tag; 31 (1.781): Punkt oben im Rechtsklick; 30 (1.780): Hilfe-Zeile mit Kapitel, Spalten-Erklärsatz; 29 (1.775): Hilfebuch; 28 (1.748): Pool-Liste für Plugins; 27 (1.745): eigene Report-Karte; 24 (1.733): Org nur in leere Zeile; 23 (1.723): Hilfe F1; 1.495: F5; 1.551: Rechtsklick am Eintrag, Pool-Knopf rechts; 11: Liste bedienen, EintragZeigen; 13 (1.589): Pool-Spalte; 14 (1.628): Pool-Spalte mit Tooltip; 15 (1.633): Pool-Rechtsklick; 16 (1.637): Plugin-Tabellen; 17 (1.671): Rückmeldung in Erledigt; 18 (1.672): DarfPlanen; 19 (1.680): Nachweis fehlt; 20 (1.692): Test-Knopf im Strg + X-Fenster

    [TestMethod]
    public void F5_fuehrt_alle_Plugin_Aktionen_aus_auch_wenn_eine_scheitert()
    {
        NeuLaden.Leeren();
        int n = 0;
        NeuLaden.Hinzufuegen("A", () => throw new InvalidOperationException("kaputt"));
        NeuLaden.Hinzufuegen("B", () => n++);
        NeuLaden.Ausfuehren();
        Assert.AreEqual(1, n);
        NeuLaden.Leeren();
        Assert.AreEqual(0, NeuLaden.Anzahl);
    }
}
