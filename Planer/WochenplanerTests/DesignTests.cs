// =====================================================================
//  DesignTests.cs – Designs als Daten (Umbau-Konzept Etappe 2b)
// =====================================================================
//  Die Umfärbe-Regeln der Komplett-Designs waren Formeln im Code und sind
//  jetzt Daten (TonRegel). Diese Tests rechnen die alten Formeln für viele
//  Farbtöne nach und vergleichen. Außerdem: Design-Pakete in der Datenbank
//  getrennt von Plugins.
// =====================================================================

using System.Text.Json;
using Wochenplaner.Daten;
using Wochenplaner.Oberflaeche;

namespace Wochenplaner.Tests;

[TestClass]
public class DesignTests
{
    private static double Zu(double h, params double[] t) =>
        t.OrderBy(x => Math.Min(Math.Abs(x - h), 360 - Math.Abs(x - h))).First();

    private static readonly double[] Toene6 = { 226, 345, 49, 35, 149, 303 };
    private const double Gruen = 149, Rot = 4;

    private static void Gleich(Func<double, double, (double H, double S)> alt, TonRegel neu, string name)
    {
        // auch über JSON, wie aus einer Datei
        var gelesen = JsonSerializer.Deserialize<TonRegel>(JsonSerializer.Serialize(neu))!;
        for (double h = 0; h < 360; h += 0.5)
            foreach (double s in new[] { 0.0, 0.05, 0.079, 0.08, 0.3, 0.7, 1.0 })
            {
                var a = alt(h, s);
                foreach (var b in new[] { neu.Anwenden(h, s), gelesen.Anwenden(h, s) })
                {
                    Assert.AreEqual(a.H, b.H, 1e-9, $"{name}: Ton bei h={h}, s={s}");
                    Assert.AreEqual(a.S, b.S, 1e-9, $"{name}: Sättigung bei h={h}, s={s}");
                }
            }
    }

    [TestMethod]
    public void Regeln_rechnen_wie_die_alten_Formeln()
    {
        Gleich((h, s) => s < 0.08 ? (225, 0.18) : (h >= 70 && h <= 175 ? Gruen : Zu(h, Toene6), Math.Min(1, s * 0.95)),
               new TonRegel { GrauH = 225, GrauS = 0.18, Bereiche = new() { new TonBereich(70, 175, Gruen) }, Toene = Toene6, Faktor = 0.95 }, "Sechs Töne");
        Gleich((h, s) => s < 0.08 ? (0, 0) : (h <= 20 || h >= 340) ? (Rot, Math.Min(1, s * 0.85)) : (h, s * 0.22),
               new TonRegel { GrauH = 0, GrauS = 0, Bereiche = new() { new TonBereich(340, 20, Rot, 0.85) }, Faktor = 0.22 }, "Rot");
        Gleich((h, s) => s < 0.08 ? (h, s) : (Zu(h, 0, 42, 120, 220), Math.Min(1, s * 1.25)),
               new TonRegel { Toene = new double[] { 0, 42, 120, 220 }, Faktor = 1.25 }, "Töne");
        Gleich((h, s) => s < 0.08 ? (135, 0.25) : (135, Math.Min(1, s * 0.9)),
               new TonRegel { GrauH = 135, GrauS = 0.25, FesterTon = 135, Faktor = 0.9 }, "fester Ton");
        Gleich((h, s) => s < 0.08 ? (h, s) : (Math.Round(h / 60) * 60 % 360, Math.Min(1, s * 1.3)),
               new TonRegel { Raster = 60, Faktor = 1.3 }, "Raster");
        Gleich((h, s) => s < 0.08 ? (h, s) : (h, s * 0.6), new TonRegel { Faktor = 0.6 }, "nur blasser");
        Gleich((h, s) => s < 0.08 ? (h, s) : (Zu(h, 50, 212), s), new TonRegel { Toene = new double[] { 50, 212 } }, "Faktor 1");
    }

    [TestMethod]
    public void Designpakete_stehen_getrennt_von_Plugins()
    {
        using var t = new Testdatenbank();
        var db = t.Db;
        byte[] paket = System.Text.Encoding.UTF8.GetBytes("{\"Name\":\"Test\"}");
        db.ErweiterungEinspielen("plugin", "P", "1", null, null, "P.dll", new byte[] { 1 }, true, Testdatenbank.Steuerer);
        db.ErweiterungEinspielen("design", "Test", "2026-12-02", null, null, "Test.planpaket", paket, true, Testdatenbank.Steuerer);
        Assert.AreEqual(1, db.LadeFreigegebenePlugins().Count);
        var d = db.LadeFreigegebene("design").Single();
        Assert.AreEqual("Test", d.Eintrag.Name);
        CollectionAssert.AreEqual(paket, d.Inhalt);
        db.ErweiterungFreigeben(d.Eintrag.Id, false);
        Assert.AreEqual(0, db.LadeFreigegebene("design").Count);
        Assert.AreEqual(1, db.LadeFreigegebenePlugins().Count, "Plugin bleibt");
    }
}
