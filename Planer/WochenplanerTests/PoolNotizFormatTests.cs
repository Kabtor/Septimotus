// =====================================================================
//  PoolNotizFormatTests.cs – formatierte Planungsnotiz im Auftragspool (1.623)
// =====================================================================

using Wochenplaner.Daten;

namespace Wochenplaner.Tests;

[TestClass]
public class PoolNotizFormatTests
{
    [TestMethod]
    public void Notiz_mit_Formatierung_wird_gespeichert_und_gelesen()
    {
        using var t = new Testdatenbank();
        var db = t.Db;
        if (!db.HatAuftragspool) Assert.Inconclusive("Testdatenbank ohne Auftragspool");
        db.PoolListeAbgleichen("liste", new() { new PoolAuftrag { ListenNr = "8-8", Taetigkeit = "acht", Bereich = "Liste" } }, a => a.ListenNr);
        var a = db.PoolLaden(mitPlan: false).Single(x => x.ListenNr == "8-8");

        string html = "<b>mit Kran</b> bestellen";
        db.PoolNotizMitFormatSpeichern(a.Id, " mit Kran bestellen ", html);
        a = db.PoolLaden(mitPlan: false).Single(x => x.Id == a.Id);
        Assert.AreEqual("mit Kran bestellen", a.Planungsnotiz);
        Assert.AreEqual(html, a.PlanungsnotizHtml, "Spalte planungsnotiz_html legt die Schema-Prüfung an");

        // leer = Notiz und Formatierung weg
        db.PoolNotizMitFormatSpeichern(a.Id, "  ", html);
        a = db.PoolLaden(mitPlan: false).Single(x => x.Id == a.Id);
        Assert.IsNull(a.Planungsnotiz);
        Assert.IsNull(a.PlanungsnotizHtml);

        // alte Fassung (für Plugins) speichert weiter nur den Text
        db.PoolNotizSpeichern(a.Id, "nur Text");
        Assert.AreEqual("nur Text", db.PoolLaden(mitPlan: false).Single(x => x.Id == a.Id).Planungsnotiz);
    }
}
