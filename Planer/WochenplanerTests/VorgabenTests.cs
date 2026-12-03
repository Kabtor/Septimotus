// 1.277: planer.vorgaben.json liefert die Netzlaufwerk-Pfade, wenn die eigene Einstellungsdatei sie nicht hat.
using System.IO;
using Wochenplaner.Daten;

namespace Wochenplaner.Tests;

[TestClass]
public class VorgabenTests
{
    private static Einstellungen LadenIn(string einstellungen, string? vorgaben)
    {
        string ordner = Path.Combine(Path.GetTempPath(), "wp_vorgaben_" + Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(ordner);
        File.WriteAllText(Path.Combine(ordner, "planer.einstellungen.json"), einstellungen);
        if (vorgaben != null) File.WriteAllText(Path.Combine(ordner, Einstellungen.VorgabenDateiname), vorgaben);
        string vorher = Environment.CurrentDirectory;
        try { Environment.CurrentDirectory = ordner; return Einstellungen.Laden(); }
        finally { Environment.CurrentDirectory = vorher; }
    }

    [TestMethod]
    public void Fehlender_Eintrag_kommt_aus_den_Vorgaben_und_stellt_um()
    {
        var e = LadenIn("""{ "Datenbanktyp": "SQLite", "SqliteDatei": "x.db" }""",
                        """{ "NetzlaufwerkVorschlaege": "Q:/gibtsnicht/a.db;Q:/gibtsnicht2/b.db" }""");
        Assert.IsTrue(e.Testdatenbank, "auf gemeinsame Datenbank umgestellt");
        Assert.AreEqual("Q:/gibtsnicht2/b.db", e.TestSqliteDatei, "kein Ordner da: der letzte Vorschlag");
        // Merker steht in der Datei: beim nächsten Laden bleibt es so
        Assert.AreEqual(3, LadenIn(File.ReadAllText(Path.Combine(e.Ordner, "planer.einstellungen.json")), null).NetzlaufwerkVorgabe);
    }

    [TestMethod]
    public void Falscher_Ordner_wird_durch_erreichbaren_Vorschlag_ersetzt()
    {
        string da = Path.Combine(Path.GetTempPath(), "wp_da_" + Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(da);
        string gut = Path.Combine(da, "gemeinsam.db");
        string json = System.Text.Json.JsonSerializer.Serialize(new
        {
            Datenbanktyp = "SQLite", SqliteDatei = "x.db", Testdatenbank = true,
            TestSqliteDatei = "Q:/falsch/gemeinsam.db", NetzlaufwerkVorgabe = 2, NetzlaufwerkVorschlaege = gut
        });
        var e = LadenIn(json, null);
        Assert.AreEqual(gut, e.TestSqliteDatei);
        Assert.IsTrue(e.Testdatenbank);
    }

    [TestMethod]
    public void Eigener_leerer_Eintrag_schaltet_die_Vorgabe_aus()
    {
        var e = LadenIn("""{ "Datenbanktyp": "SQLite", "SqliteDatei": "x.db", "NetzlaufwerkVorschlaege": "" }""",
                        """{ "NetzlaufwerkVorschlaege": "Q:/gibtsnicht/a.db" }""");
        Assert.IsFalse(e.Testdatenbank);
        Assert.AreEqual("", e.TestSqliteDatei);
    }

    [TestMethod]
    public void Ohne_Vorgaben_bleibt_es_lokal()
    {
        var e = LadenIn("""{ "Datenbanktyp": "SQLite", "SqliteDatei": "x.db" }""", null);
        Assert.IsFalse(e.Testdatenbank);
    }
}
