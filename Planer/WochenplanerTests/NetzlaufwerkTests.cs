// 1.232: Gemeinsame Testdatenbank beim ersten Start auf das Netzlaufwerk kopieren.
// Hier mit einem Temp-Ordner statt dem echten Laufwerk.
using Microsoft.VisualStudio.TestTools.UnitTesting;
using Wochenplaner.Daten;

namespace WochenplanerTests;

[TestClass]
public class NetzlaufwerkTests
{
    [TestMethod]
    public void TestdatenbankWirdEinmalKopiert()
    {
        string ordner = Path.Combine(Path.GetTempPath(), "wp_netz_" + Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(ordner);
        try
        {
            string quelle = Path.Combine(ordner, "quelle.db");
            File.WriteAllText(quelle, "x");
            string ziel = Path.Combine(ordner, "Laufwerk", "Wochenplaner", "gemeinsam.db");
            var e = new Einstellungen { Ordner = ordner, SqliteDatei = "quelle.db", Testdatenbank = true, TestSqliteDatei = ziel };

            Assert.IsTrue(e.MitTestdatenbank);
            Assert.IsTrue(e.TestdatenbankAnlegen(), "erster Start legt an");
            Assert.IsTrue(File.Exists(ziel));
            Assert.IsFalse(e.TestdatenbankAnlegen(), "zweiter Start kopiert nicht noch einmal");
            Assert.AreEqual(1, Directory.GetFiles(Path.GetDirectoryName(ziel)!).Length, "kein Zwischenstand übrig");

            e.TestdatenbankAusgesetzt = true;
            Assert.IsFalse(e.MitTestdatenbank);
            Assert.AreEqual(quelle, e.SqliteDateiVollstaendig());
        }
        finally { Directory.Delete(ordner, true); }
    }

    [TestMethod]
    public void AlteEinstellungenWerdenEinmalUmgestellt()
    {
        string ordner = Path.Combine(Path.GetTempPath(), "wp_netz_" + Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(ordner);
        try
        {
            string json = Path.Combine(ordner, Einstellungen.Dateiname);
            File.WriteAllText(json, "{\n  \"Datenbanktyp\": \"SQLite\",\n  \"Testdatenbank\": false\n}");

            // 1.270: ohne Vorschläge bleibt alles lokal (neutraler Planer)
            var ohne = new Einstellungen { Ordner = ordner };
            ohne.NetzlaufwerkVorgeben();
            Assert.IsFalse(ohne.MitTestdatenbank);
            Assert.AreEqual("", ohne.TestSqliteDatei);

            // mit Vorschlägen: der erste, dessen Ordner es gibt (hier der zweite)
            string fehlt = Path.Combine(ordner, "gibtsnicht", "gemeinsam.db");
            string da = Path.Combine(ordner, "gemeinsam.db");
            var e = new Einstellungen { Ordner = ordner, NetzlaufwerkVorschlaege = fehlt + ";" + da };
            e.NetzlaufwerkVorgeben();
            Assert.IsTrue(e.MitTestdatenbank);
            Assert.AreEqual(da, e.TestSqliteDatei);
            string text = File.ReadAllText(json);
            StringAssert.Contains(text, "\"Testdatenbank\": true");
            StringAssert.Contains(text, "\"NetzlaufwerkVorgabe\": 3");

            // Später "Lokal" gewählt: bleibt lokal
            var spaeter = new Einstellungen { Ordner = ordner, NetzlaufwerkVorgabe = 1, Testdatenbank = false, TestSqliteDatei = "x.db" };
            spaeter.NetzlaufwerkVorgeben();
            Assert.IsFalse(spaeter.MitTestdatenbank);
        }
        finally { Directory.Delete(ordner, true); }
    }
}
