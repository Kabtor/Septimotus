// Qualifikationen anlegen, umbenennen und löschen (1.282): geht ohne SQL direkt im Programm
using Wochenplaner.Daten;

namespace Wochenplaner.Tests;

[TestClass]
public class QualifikationTests
{
    [TestMethod]
    public void Neue_Qualifikation_umbenennen_und_loeschen()
    {
        using var t = new Testdatenbank();
        int id = t.Db.QualifikationAnlegen("Testfähigkeit");
        t.Db.QualifikationUmbenennen(id, "  Testfähigkeit neu ");
        Assert.IsTrue(t.Db.LadeQualifikationWahl().Any(q => q.Id == id && q.Text == "Testfähigkeit neu"));
        Assert.AreEqual(0, t.Db.QualifikationBenutzt(id).Count);
        t.Db.QualifikationLoeschen(id);
        Assert.IsFalse(t.Db.LadeQualifikationWahl(auchInaktive: true).Any(q => q.Id == id));
    }

    [TestMethod]
    public void Benutzte_Qualifikation_wird_nicht_geloescht()
    {
        using var t = new Testdatenbank();
        int id = t.Db.QualifikationAnlegen("Testfähigkeit");
        t.Db.QualifikationenSetzen(Testdatenbank.Monteur, new Dictionary<int, string?> { [id] = null });
        Assert.AreEqual(1, t.Db.QualifikationBenutzt(id).Count);
        Assert.ThrowsException<InvalidOperationException>(() => t.Db.QualifikationLoeschen(id));
        Assert.IsTrue(t.Db.LadeQualifikationWahl(auchInaktive: true).Any(q => q.Id == id));
    }

    [TestMethod]
    public void Doppelter_Name_geht_nicht_und_Team_Einstellung_zieht_mit()
    {
        using var t = new Testdatenbank();
        int a = t.Db.QualifikationAnlegen("Fähigkeit A");
        t.Db.QualifikationAnlegen("Fähigkeit B");
        Assert.ThrowsException<InvalidOperationException>(() => t.Db.QualifikationUmbenennen(a, "fähigkeit b"));
        t.Db.EinstellungenSpeichern(new[] { ("team_qualifikation", (string?)"Fähigkeit A") });
        Assert.IsTrue(t.Db.QualifikationBenutzt(a).Any(w => w.Contains("Team")));
        t.Db.QualifikationUmbenennen(a, "Fähigkeit C");
        Assert.AreEqual("Fähigkeit C", t.Db.TeamQualifikation);
    }
}
