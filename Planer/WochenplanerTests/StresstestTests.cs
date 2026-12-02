// 1.240: Was der Stresstest braucht: fremden Eintrag ändern (auch nach Konflikt überschreiben)
// und beim Stoppen gegen den JETZIGEN Stand wieder auf den alten Stand bzw. löschen.
using Microsoft.VisualStudio.TestTools.UnitTesting;
using Wochenplaner.Daten;

namespace Wochenplaner.Tests;

[TestClass]
public class StresstestTests
{
    [TestMethod]
    public void UeberschreibenUndZuruecknehmen()
    {
        using var t = new Testdatenbank();
        var db = t.Db;
        var anderer = t.Oeffnen();
        var tag = DateOnly.FromDateTime(DateTime.Today).AddMonths(6);

        // fremder Eintrag (vom "Kollegen")
        var neu = anderer.Handeln(Testdatenbank.Steuerer, h => h.Neu(tag, Testdatenbank.Monteur, null, ("taetigkeit", "Echt"), ("hinweis", "alt")));
        int fremd = neu.NeueId!.Value;
        CollectionAssert.Contains(db.EinsatzIdsImZeitraum(tag, tag), fremd);

        // Test merkt den Stand, Kollege ändert dazwischen -> Konflikt -> überschreiben
        var ursprung = db.Sichern(fremd);
        long? alteVersion = PlanerDatenbank.VersionVon(ursprung);
        anderer.Handeln(Testdatenbank.Steuerer, h => h.Aendern(fremd, alteVersion, ("ort", "Kollege")));
        var e = db.Handeln(Testdatenbank.Steuerer, h => h.Aendern(fremd, alteVersion, ("hinweis", "Stress")));
        Assert.AreEqual(Speicherergebnis.Veraltet, e.Ergebnis);
        var jetzt = db.Sichern(fremd);
        e = db.Handeln(Testdatenbank.Steuerer, h => h.Aendern(fremd, PlanerDatenbank.VersionVon(jetzt), ("hinweis", "Stress")));
        Assert.IsTrue(e.Gespeichert);

        // eigener Testeintrag
        int eigen = db.Handeln(Testdatenbank.Steuerer, h => h.Neu(tag, Testdatenbank.Monteur, null, ("taetigkeit", "Stresstest"))).NeueId!.Value;

        // Zurücknehmen gegen den jetzigen Stand
        Assert.IsTrue(db.ZustaendeSetzen(new[] { new Zustandsschritt(fremd, db.Sichern(fremd), ursprung) }, Testdatenbank.Steuerer).Gespeichert);
        Assert.IsTrue(db.ZustaendeSetzen(new[] { new Zustandsschritt(eigen, db.Sichern(eigen), null) }, Testdatenbank.Steuerer).Gespeichert);

        Assert.IsNull(db.Sichern(eigen), "Testeintrag gelöscht");
        var zurueck = db.Sichern(fremd)!.Einsatz;
        Assert.AreEqual("alt", zurueck["hinweis"]);
        Assert.IsTrue(zurueck["ort"] is null or DBNull, "Stand von vor dem Test (auch Kollegen-Änderung danach weg)");
    }

    [TestMethod]
    public void MesswerteFuerAuswertung()
    {
        using var t = new Testdatenbank();
        var db = t.Db;
        var tag = new DateOnly(2031, 1, 6);   // Tag ohne andere Einträge
        db.Ping();
        var e = db.Handeln(Testdatenbank.Monteur, h => h.Neu(tag, Testdatenbank.Monteur, null, ("taetigkeit", "x")));
        Assert.IsTrue(e.Gespeichert);
        Assert.IsTrue(db.LetzteHandlung.Warten >= 0 && db.LetzteHandlung.Schreiben >= 0);
        var zeit = db.LetzteFremdeAenderung(tag, tag.AddDays(1), Testdatenbank.Steuerer);
        Assert.IsNotNull(zeit, "Änderung des Monteurs ist für den Steuerer fremd");
        Assert.IsTrue((DateTime.Now - zeit!.Value).TotalSeconds < 30);
        Assert.IsNull(db.LetzteFremdeAenderung(tag, tag.AddDays(1), Testdatenbank.Monteur), "eigene zählt nicht");
    }

    [TestMethod]
    public void ResteWerdenGefundenUndNichtAlsFremdGezaehlt()
    {
        using var t = new Testdatenbank();
        var tag = new DateOnly(2031, 1, 7);
        int rest = t.Db.Handeln(Testdatenbank.Steuerer, h => h.Neu(tag, Testdatenbank.Monteur, null, ("taetigkeit", "Stresstest PC #1"))).NeueId!.Value;
        int echt = t.Db.Handeln(Testdatenbank.Steuerer, h => h.Neu(tag, Testdatenbank.Monteur, null, ("taetigkeit", "Kabel verlegen"))).NeueId!.Value;
        CollectionAssert.Contains(t.Db.StresstestReste(), rest);
        CollectionAssert.DoesNotContain(t.Db.StresstestReste(), echt);
        var ids = t.Db.EinsatzIdsImZeitraum(tag, tag);
        CollectionAssert.DoesNotContain(ids, rest);
        CollectionAssert.Contains(ids, echt);
    }
}
