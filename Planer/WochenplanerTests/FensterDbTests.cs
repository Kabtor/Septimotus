// 1.250: Datenbank-Zugriffe im Fenster-Thread werden fürs Messprotokoll mit Aufrufer gesammelt.
using Wochenplaner.Daten;

namespace Wochenplaner.Tests;

[TestClass]
[DoNotParallelize]
public class FensterDbTests
{
    [TestMethod]
    public void Abfrage_im_Fenster_Thread_wird_mit_Namen_gesammelt()
    {
        using var t = new Testdatenbank();
        var db = t.Db;
        var protokoll = new List<string>();
        PlanerDatenbank.Messprotokoll = protokoll.Add;
        PlanerDatenbank.FensterThreadId = Environment.CurrentManagedThreadId;
        try
        {
            PlanerDatenbank.FensterDbAbholen();
            db.LadeLagernummern();
            string? text = PlanerDatenbank.FensterDbAbholen();
            Assert.IsNotNull(text);
            StringAssert.Contains(text, "LadeLagernummern");
            StringAssert.Contains(text, "1×");
            Assert.IsNull(PlanerDatenbank.FensterDbAbholen(), "Abholen leert die Liste");

            // anderer Thread: zählt nicht
            Task.Run(() => db.LadeEinstellungswerte()).Wait();
            Assert.IsNull(PlanerDatenbank.FensterDbAbholen());
        }
        finally
        {
            PlanerDatenbank.Messprotokoll = null;
            PlanerDatenbank.FensterThreadId = -1;
        }
    }

    [TestMethod]
    public void Lagernummern_gleich_wie_vorher_auch_gemerkt()
    {
        using var t = new Testdatenbank();
        var db = t.Db;
        var erst = db.LadeLagernummern();
        db.WochendatenLaden(new DateOnly(2026, 11, 30));   // merkt den Grunddaten-Stand
        var zwei = db.LadeLagernummern();
        var drei = db.LadeLagernummern();
        CollectionAssert.AreEquivalent(erst.ToList(), zwei.ToList());
        CollectionAssert.AreEquivalent(erst.ToList(), drei.ToList());
    }
}
