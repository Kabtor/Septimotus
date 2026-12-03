// =====================================================================
//  PluginTests.cs – Plugins laden (1.256, Umbau-Konzept Etappe 1)
// =====================================================================
//  Prüft den Lader ohne echtes Plugin: leere/fehlende Ordner, kaputte
//  Datei, ausgeschaltetes Plugin, Unterordner-Regel. Ob eine echte
//  Plugin-DLL lädt, prüft das Test-Plugin auf dem Firmenrechner.
// =====================================================================

using Wochenplaner.Daten;
using Wochenplaner.Erweiterungen;

namespace Wochenplaner.Tests;

[TestClass]
public class PluginTests
{
    private static string NeuerOrdner()
    {
        string o = Path.Combine(Path.GetTempPath(), "plugintest_" + Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(o);
        return o;
    }

    [TestMethod]
    public void FehlenderOrdnerGibtKeinePlugins()
    {
        PluginLader.LadenAus(new[] { Path.Combine(Path.GetTempPath(), "gibtsnicht_" + Guid.NewGuid()) }, new HashSet<string>());
        Assert.AreEqual(0, PluginLader.Alle.Count);
    }

    [TestMethod]
    public void KaputteDateiHaeltDenPlanerNichtAuf()
    {
        string o = NeuerOrdner();
        File.WriteAllBytes(Path.Combine(o, "Kaputt.dll"), new byte[] { 1, 2, 3, 4 });
        PluginLader.LadenAus(new[] { o }, new HashSet<string>());
        Assert.AreEqual(1, PluginLader.Alle.Count);
        Assert.IsNull(PluginLader.Alle[0].Plugin);
        Assert.IsNotNull(PluginLader.Alle[0].Fehler);
        StringAssert.StartsWith(PluginLader.Alle[0].Zustand, "Fehler");
    }

    [TestMethod]
    public void AusgeschaltetesPluginWirdNichtGeladen()
    {
        string o = NeuerOrdner();
        File.WriteAllBytes(Path.Combine(o, "Aus.dll"), new byte[] { 1, 2, 3 });
        PluginLader.LadenAus(new[] { o }, new HashSet<string>(StringComparer.OrdinalIgnoreCase) { "aus.dll" });
        Assert.AreEqual(1, PluginLader.Alle.Count);
        Assert.IsTrue(PluginLader.Alle[0].Aus);
        Assert.IsNull(PluginLader.Alle[0].Fehler);
        Assert.AreEqual("ausgeschaltet", PluginLader.Alle[0].Zustand);
    }

    [TestMethod]
    public void UnterordnerNurMitGleichnamigerDll()
    {
        string o = NeuerOrdner();
        Directory.CreateDirectory(Path.Combine(o, "Team"));
        File.WriteAllBytes(Path.Combine(o, "Team", "Team.dll"), new byte[] { 1 });
        File.WriteAllBytes(Path.Combine(o, "Team", "Hilfsbibliothek.dll"), new byte[] { 1 });
        PluginLader.LadenAus(new[] { o }, new HashSet<string>());
        Assert.AreEqual(1, PluginLader.Alle.Count);
        Assert.AreEqual("Team.dll", PluginLader.Alle[0].Dateiname);
    }

    [TestMethod]
    public void DllOhnePluginKlasseIstKeinFehler()
    {
        // Eine echte .NET-DLL ohne IPlanerPlugin: MSTest selbst
        string o = NeuerOrdner();
        string quelle = typeof(TestClassAttribute).Assembly.Location;
        File.Copy(quelle, Path.Combine(o, Path.GetFileName(quelle)));
        PluginLader.LadenAus(new[] { o }, new HashSet<string>());
        Assert.AreEqual(1, PluginLader.Alle.Count);
        Assert.IsNull(PluginLader.Alle[0].Fehler);
        Assert.AreEqual("kein Plugin gefunden", PluginLader.Alle[0].Zustand);
    }
}

// 1.257 (Etappe 2): Plugins in der Datenbank
[TestClass]
public class PluginDatenbankTests
{
    [TestMethod]
    public void Tabelle_und_Recht_werden_nachgeruestet()
    {
        Testdatenbank.NurMitEchtenDaten();
        using var t = new Testdatenbank();
        Assert.IsTrue(t.Db.HatErweiterungen);
        // 1.268: Plugins/Designs für alle nur noch Administratoren
        Assert.IsFalse(t.Db.HatRecht(Testdatenbank.Steuerer, "erweiterungen"), "Steuerer nicht mehr");
        Assert.IsFalse(t.Db.HatRecht(Testdatenbank.Monteur, "erweiterungen"), "Monteur nicht");
        // 1.268: Strg + X nur für Administratoren, Steuerer haben es nicht
        Assert.IsFalse(t.Db.HatRecht(Testdatenbank.Steuerer, "benutzer_wechseln"), "Steuerer kein Strg + X");
        // 1.274: Stresstest/Messprotokoll für Steuerer, nicht für Monteure
        Assert.IsTrue(t.Db.HatRecht(Testdatenbank.Steuerer, "stresstest"), "Steuerer darf Stresstest");
        Assert.IsFalse(t.Db.HatRecht(Testdatenbank.Monteur, "stresstest"), "Monteur kein Stresstest");
        Assert.IsFalse(t.Db.GibtEsAdministrator(), "noch kein Administrator: der erste darf von einem Steuerer kommen");
        t.Db.SchemaErgaenzen();   // zweimal geht
    }

    [TestMethod]
    public void Einspielen_ersetzen_sperren_entfernen()
    {
        using var t = new Testdatenbank();
        var db = t.Db;
        byte[] v1 = { 1, 2, 3 }, v2 = { 4, 5, 6, 7 };
        int id = db.ErweiterungEinspielen("plugin", "Test", "1.0", "Ich", "Nur ein Test", "Test.dll", v1, true, Testdatenbank.Steuerer);
        var e = db.LadeErweiterungen().Single();
        Assert.AreEqual("Test", e.Name);
        Assert.AreEqual(PlanerDatenbank.Pruefsumme(v1), e.Pruefsumme);
        Assert.IsNotNull(e.EingespieltVon);
        CollectionAssert.AreEqual(v1, db.LadeFreigegebenePlugins().Single().Inhalt);

        // gleicher Dateiname = neue Version, keine zweite Zeile
        int id2 = db.ErweiterungEinspielen("plugin", "Test", "1.1", "Ich", null, "Test.dll", v2, true, Testdatenbank.Steuerer);
        Assert.AreEqual(id, id2);
        Assert.AreEqual("1.1", db.LadeErweiterungen().Single().Version);
        CollectionAssert.AreEqual(v2, db.ErweiterungInhalt(id));

        // ein anderer Rechner sieht es auch
        Assert.AreEqual(1, t.Oeffnen().LadeFreigegebenePlugins().Count);

        db.ErweiterungFreigeben(id, false);
        Assert.AreEqual(0, db.LadeFreigegebenePlugins().Count, "gesperrt = wird nicht geladen");
        Assert.AreEqual(1, db.LadeErweiterungen().Count, "steht aber noch in der Liste");

        db.ErweiterungEntfernen(id);
        Assert.AreEqual(0, db.LadeErweiterungen().Count);
    }

    [TestMethod]
    public void Kaputtes_Plugin_aus_der_Datenbank_haelt_den_Start_nicht_auf()
    {
        using var t = new Testdatenbank();
        t.Db.ErweiterungEinspielen("plugin", "Kaputt", null, null, null, "Kaputt257.dll", new byte[] { 9, 9, 9 }, true, null);
        PluginLader.Laden(t.Db);
        var p = PluginLader.Alle.Single(x => x.AusDatenbank);
        Assert.IsNotNull(p.Fehler);
        Assert.IsTrue(File.Exists(p.Datei), "im Zwischenordner abgelegt");
        StringAssert.Contains(p.Datei, PlanerDatenbank.Pruefsumme(new byte[] { 9, 9, 9 })[..16]);
    }

    [TestMethod]
    public void Pruefen_erkennt_Datei_ohne_Plugin()
    {
        byte[] mstest = File.ReadAllBytes(typeof(TestClassAttribute).Assembly.Location);
        Assert.IsNull(PluginLader.Pruefen(mstest));
        Assert.ThrowsException<BadImageFormatException>(() => PluginLader.Pruefen(new byte[] { 1, 2, 3 }));
    }
}
