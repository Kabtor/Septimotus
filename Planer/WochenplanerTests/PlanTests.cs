// Wochenansicht: wer steht wo im Plan (Daten/PlanerDatenbank.cs, Plan/Wochenplan.cs)
using Wochenplaner.Daten;
using Wochenplaner.Plan;

namespace Wochenplaner.Tests;

[TestClass]
public class PlanTests
{
    private static Testdatenbank _t = null!;
    [ClassInitialize] public static void Start(TestContext _) => _t = new Testdatenbank();
    [ClassCleanup] public static void Ende() => _t.Dispose();

    [TestMethod]
    public void Jeder_Eintrag_erscheint_genau_einmal_und_niemand_fehlt()
    {
        // Ein Vierteljahr Woche für Woche durchgehen (wie das alte Prüfprogramm, nur kürzer)
        for (var montag = new DateOnly(2026, 9, 7); montag < new DateOnly(2026, 12, 7); montag = montag.AddDays(7))
        {
            var woche = Wochenplan.Laden(_t.Db, montag);
            var ids = woche.Zeilen.Where(z => z.EinsatzId != null).Select(z => z.EinsatzId).ToList();
            Assert.AreEqual(woche.AnzahlEinsaetze, ids.Count, $"KW ab {montag}: Anzahl Einträge");
            Assert.AreEqual(ids.Count, ids.Distinct().Count(), $"KW ab {montag}: kein Eintrag doppelt");
            Assert.IsFalse(woche.Zeilen.Any(z => z.Art == Zeilenart.NichtImPlan), $"KW ab {montag}: niemand 'nicht im Plan'");
        }
    }

    [TestMethod]
    public void Berechtigungswarnungen_sind_bei_jedem_Laden_gleich()
    {
        var mo = new DateOnly(2026, 11, 23);
        string Text() => string.Join("\n", _t.Db.LadeBerechtigungswarnungen(mo, mo.AddDays(6))
                                         .OrderBy(k => k.Key).Select(k => k.Key + ":" + string.Join("|", k.Value)));
        Assert.AreEqual(Text(), Text());
    }

    [TestMethod]
    public void Plangruppe_mit_Personen_laesst_sich_nicht_ausblenden_Pruefbericht_M1()
    {
        var heute = DateOnly.FromDateTime(DateTime.Today);
        var personen = _t.Db.LadePersonen(heute);
        int gruppe = personen.GroupBy(p => p.PlangruppeId).OrderByDescending(g => g.Count()).First().Key;
        Assert.ThrowsException<InvalidOperationException>(() => _t.Db.ListenZeileAktiv("plangruppe", gruppe, false));
        Assert.IsTrue(_t.Db.LadePlangruppen().Any(g => g.Id == gruppe));
    }

    [TestMethod]
    public void Leere_Plangruppe_ausblenden_aendert_den_Plan_nicht()
    {
        var heute = DateOnly.FromDateTime(DateTime.Today);
        int vorher = _t.Db.LadePersonen(heute).Count;
        int leer = _t.Db.ListenZeileSpeichern("plangruppe", 0, new Dictionary<string, object?> { ["name"] = "Leer (Test)", ["sortierung"] = 999 });
        _t.Db.ListenZeileAktiv("plangruppe", leer, false);
        Assert.IsFalse(_t.Db.LadePlangruppen().Any(g => g.Id == leer));
        Assert.AreEqual(vorher, _t.Db.LadePersonen(heute).Count);
    }
}
