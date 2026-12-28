// Faire Verteilung Spezialteam / Sonderdienst / Bereitschaft (Daten/Verteilung.cs, Daten/PlanerDatenbank.Verteilung.cs)
// Regeln: Regeln/ROTATION_REGELN.md
using Wochenplaner.Daten;

namespace Wochenplaner.Tests;

[TestClass]
public class VerteilungTests
{
    // Tage ab Februar 2028: dort hat die Testdatenbank keine Spezialteam-Einträge mehr
    private static readonly DateOnly Heute = new(2028, 2, 2);
    private Testdatenbank _t = null!;
    [TestInitialize] public void Start() => _t = new Testdatenbank();
    [TestCleanup] public void Ende() => _t.Dispose();

    [TestMethod]
    public void Ab_Werk_ist_alles_aus()
    {
        foreach (var art in new[] { VerteilungsArt.Team, VerteilungsArt.Sonderdienst, VerteilungsArt.Dienst })
            Assert.IsFalse(_t.Db.LadeVerteilungsEinstellung(art).An, art.ToString());
        Assert.AreEqual(0, _t.Db.VerteilungAutomatik(Heute).Eintraege);
    }

    [TestMethod]
    public void Team_traegt_sechs_Wochen_ein_und_Rueckgaengig_nimmt_alles_zurueck()
    {
        Testdatenbank.NurMitEchtenDaten();
        _t.Db.VerteilungEinschalten(VerteilungsArt.Team, Heute);
        var d = _t.Db.LadeVerteilung(VerteilungsArt.Team, Heute);
        Assert.IsTrue(d.Mitglieder.Count >= 3, "Spezialteam gefunden");
        var (plan, _) = VerteilungsRechner.Planen(d);
        Assert.AreEqual(20, plan.Count);
        Assert.AreEqual(6, plan.Count(w => w.Fest));
        var r = _t.Db.VerteilungEintragen(d, plan, Testdatenbank.Steuerer);
        Assert.AreEqual(6, r.Wochen);
        Assert.IsTrue(r.Eintraege >= 6 * 3 * 4, $"Einträge: {r.Eintraege}");

        // Zweites Mal: die Wochen sind schon verteilt, nichts Neues
        var d2 = _t.Db.LadeVerteilung(VerteilungsArt.Team, Heute);
        var (plan2, _) = VerteilungsRechner.Planen(d2);
        Assert.IsTrue(plan2.Where(w => w.Fest).All(w => w.Vorhanden), "feste Wochen gelten als vorhanden");
        Assert.AreEqual(0, _t.Db.VerteilungEintragen(d2, plan2, Testdatenbank.Steuerer).Wochen);

        Assert.IsTrue(_t.Db.VerteilungRueckgaengig(VerteilungsArt.Team, r, Testdatenbank.Steuerer));
        Assert.AreEqual(0, _t.Db.VerteilungZuruecksetzenVorschau(VerteilungsArt.Team, Heute, Heute).Eintraege);
        // Wochen wieder frei: neu eintragen geht
        var d3 = _t.Db.LadeVerteilung(VerteilungsArt.Team, Heute);
        var (plan3, _) = VerteilungsRechner.Planen(d3);
        Assert.AreEqual(6, _t.Db.VerteilungEintragen(d3, plan3, Testdatenbank.Steuerer).Wochen);
    }

    [TestMethod]
    public void Zuruecksetzen_ab_Tag_und_Rueckgaengig()
    {
        Testdatenbank.NurMitEchtenDaten();
        _t.Db.VerteilungEinschalten(VerteilungsArt.Team, Heute);
        var d = _t.Db.LadeVerteilung(VerteilungsArt.Team, Heute);
        var (plan, _) = VerteilungsRechner.Planen(d);
        var r = _t.Db.VerteilungEintragen(d, plan, Testdatenbank.Steuerer);
        var vorher = _t.Db.VerteilungZuruecksetzenVorschau(VerteilungsArt.Team, Heute, Heute);
        Assert.AreEqual(r.Eintraege, vorher.Eintraege);
        var z = _t.Db.VerteilungZuruecksetzen(VerteilungsArt.Team, Heute, true, Testdatenbank.Steuerer, Heute);
        Assert.AreEqual(0, _t.Db.VerteilungZuruecksetzenVorschau(VerteilungsArt.Team, Heute, Heute).Eintraege);
        Assert.AreEqual(Heute, _t.Db.LadeVerteilungsEinstellung(VerteilungsArt.Team).Start);
        Assert.IsTrue(_t.Db.VerteilungRueckgaengig(VerteilungsArt.Team, z, Testdatenbank.Steuerer));
        Assert.AreEqual(vorher.Eintraege, _t.Db.VerteilungZuruecksetzenVorschau(VerteilungsArt.Team, Heute, Heute).Eintraege);
    }

    [TestMethod]
    public void Verbotenes_Team_kommt_nicht_vor_und_Faktor_wirkt()
    {
        Testdatenbank.NurMitEchtenDaten();
        _t.Db.VerteilungEinschalten(VerteilungsArt.Team, Heute);
        var d = _t.Db.LadeVerteilung(VerteilungsArt.Team, Heute);
        var fest = d.Mitglieder.Where(m => !m.Springer).Take(3).Select(m => m.Id).ToList();
        _t.Db.VerteilungsRegelHinzufuegen(VerteilungsArt.Team, fest[0], fest[1], fest[2], "verboten");
        d = _t.Db.LadeVerteilung(VerteilungsArt.Team, Heute);
        var (plan, _) = VerteilungsRechner.Planen(d);
        foreach (var w in plan.Where(w => !w.Vorhanden))
            Assert.IsFalse(fest.All(w.Personen.Contains), $"verbotenes Team in {w.Montag}");
    }

    [TestMethod]
    public void Sonderdienst_eine_Person_je_Region_und_Dienst_Fr_bis_So()
    {
        Testdatenbank.NurMitEchtenDaten();
        _t.Db.VerteilungEinschalten(VerteilungsArt.Sonderdienst, Heute);
        var s = _t.Db.LadeVerteilung(VerteilungsArt.Sonderdienst, Heute);
        var (plan, _) = VerteilungsRechner.Planen(s);
        foreach (var w in plan.Where(w => !w.Vorhanden && w.Personen.Count > 0))
            Assert.AreEqual(w.Personen.Count, w.Personen.Select(id => s.Mitglieder.First(m => m.Id == id).Region).Distinct().Count());

        // Ohne Firma-Plugin heißt der Dienst "Dienst"; die Fähigkeit stellt man im Fenster ein
        var ed = _t.Db.LadeVerteilungsEinstellung(VerteilungsArt.Dienst);
        ed.Faehigkeit = "Bereitschaft";
        _t.Db.SpeichereVerteilungsEinstellung(ed);
        _t.Db.VerteilungEinschalten(VerteilungsArt.Dienst, Heute);
        var d = _t.Db.LadeVerteilung(VerteilungsArt.Dienst, Heute);
        var (dienst, _) = VerteilungsRechner.Planen(d);
        Assert.AreEqual(52, dienst.Count(w => w.Fest));
        foreach (var w in dienst.Where(w => w.Tage.Count > 0))
            Assert.IsTrue(w.Tage.Contains(w.Montag.AddDays(4)) && w.Tage.Contains(w.Montag.AddDays(6)), $"Fr bis So in {w.Montag}");
        var r = _t.Db.VerteilungEintragen(d, dienst, Testdatenbank.Steuerer);
        Assert.IsTrue(r.Eintraege > 0, $"Mitglieder {d.Mitglieder.Count}, Personen {dienst.Sum(w => w.Personen.Count)}, vorhanden {dienst.Count(w => w.Vorhanden)}, {string.Join(" | ", r.Warnungen.Take(3))}");
        Assert.IsTrue(_t.Db.VerteilungRueckgaengig(VerteilungsArt.Dienst, r, Testdatenbank.Steuerer));
        Assert.AreEqual(0, _t.Db.VerteilungZuruecksetzenVorschau(VerteilungsArt.Dienst, Heute, Heute).Eintraege);
    }

    [TestMethod]
    public void Urlaub_zeigt_Engpass_und_Bereitschaft()
    {
        Testdatenbank.NurMitEchtenDaten();
        var e = _t.Db.LadeVerteilungsEinstellung(VerteilungsArt.Team);
        e.Teamgroesse = 50;   // so groß, dass jeder Tag knapp ist
        _t.Db.SpeichereVerteilungsEinstellung(e);
        Assert.AreEqual(0, _t.Db.TeamEngpassDurchUrlaub(1, new[] { Heute }, Heute).Count, "aus: keine Warnung");
        _t.Db.VerteilungEinschalten(VerteilungsArt.Team, Heute);
        var person = _t.Db.LadeVerteilung(VerteilungsArt.Team, Heute).Mitglieder.First(m => !m.Springer).Id;
        var montag = new DateOnly(2028, 3, 6);
        var tage = Enumerable.Range(0, 5).Select(montag.AddDays).ToList();
        Assert.AreEqual(5, _t.Db.TeamEngpassDurchUrlaub(person, tage, Heute).Count);
        Assert.IsNotNull(_t.Db.TeamVerfuegbarkeit(montag, montag.AddDays(6), Heute));

        // Bereitschaft am Samstag derselben Woche: Hinweis beim Genehmigen
        _t.Db.SetzeBereitschaft(montag.AddDays(5), person, true, Testdatenbank.Steuerer);
        CollectionAssert.AreEqual(new[] { montag.AddDays(5) }, _t.Db.DienstInUrlaubswochen(person, tage));
        StringAssert.Contains(_t.Db.UrlaubVerteilungsHinweis(person, "X", tage, Heute, mitDienst: true), "Ersatz");
    }
}
